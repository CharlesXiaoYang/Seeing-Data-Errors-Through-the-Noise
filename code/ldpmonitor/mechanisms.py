"""LDP frequency oracles, simulated exactly at the level of counts.

Every user sends one report. Because reports are independent given the users' true values, the reported counts can be
drawn directly from their exact distribution instead of simulating each user, which makes thousands of repetitions
cheap. For a cell holding c of the m reporting users, the reported count is exactly

    Bin(c, p_star) + Bin(m - c, q)

for both GRR (p_star = p) and OUE (p_star = 1/2). Under OUE the cell counts are independent of each other; under GRR
they are multinomial and therefore negatively dependent. Tests in `detect.py` rely on this.
"""
import numpy as np
from scipy.stats import binom


class FrequencyOracle:
    name = "base"

    def __init__(self, k, eps):
        self.k, self.eps = int(k), float(eps)

    # p_star: chance a user's own cell is counted; q: chance any other given cell is counted
    p_star = q = None

    def simulate(self, counts, rng):
        raise NotImplementedError

    def estimate(self, reported, m):
        """Unbiased frequency estimate of every cell among the m reporting users."""
        return (np.asarray(reported) / m - self.q) / (self.p_star - self.q)

    def var(self, f, m):
        """Variance of the frequency estimate of a cell with true frequency f (exact for both mechanisms)."""
        f = np.asarray(f, dtype=float)
        count_var = m * (f * self.p_star * (1 - self.p_star) + (1 - f) * self.q * (1 - self.q))
        return count_var / (m * (self.p_star - self.q)) ** 2

    def null_sigma(self, m):
        return float(np.sqrt(self.var(0.0, m)))

    def cell_count_params(self, c, m):
        """Reported count of a cell with c true users is Bin(n1, p1) + Bin(n2, p2)."""
        return c, self.p_star, m - c, self.q

    def set_count_params(self, v, m, size):
        """Reported count summed over a set of `size` cells holding v true users in total."""
        raise NotImplementedError


class GRR(FrequencyOracle):
    name = "GRR"

    def __init__(self, k, eps):
        super().__init__(k, eps)
        e = np.exp(self.eps)
        self.p_star = e / (e + self.k - 1)
        self.q = 1.0 / (e + self.k - 1)

    def simulate(self, counts, rng):
        # each user is truthful with prob (p - q), otherwise reports a uniform value over all k cells
        counts = np.asarray(counts, dtype=np.int64)
        truthful = rng.binomial(counts, self.p_star - self.q)
        uniform = int(counts.sum() - truthful.sum())
        return truthful + rng.multinomial(uniform, np.full(self.k, 1.0 / self.k))

    def set_count_params(self, v, m, size):
        return v, self.p_star + (size - 1) * self.q, m - v, size * self.q


class OUE(FrequencyOracle):
    name = "OUE"

    def __init__(self, k, eps):
        super().__init__(k, eps)
        self.p_star = 0.5
        self.q = 1.0 / (np.exp(self.eps) + 1)

    def simulate(self, counts, rng):
        counts = np.asarray(counts, dtype=np.int64)
        m = int(counts.sum())
        return rng.binomial(counts, 0.5) + rng.binomial(m - counts, self.q)

    def set_count_params(self, v, m, size):
        # bits are independent: v users hit their own bit with 1/2, all other (size*m - v) bits fire with q
        return v, 0.5, size * m - v, self.q


def adaptive_oracle(k, eps):
    """Pick the lower-variance oracle (Wang et al., USENIX Security 2017): GRR when k < 3e^eps + 2."""
    return GRR(k, eps) if k < 3 * np.exp(eps) + 2 else OUE(k, eps)


def make_oracle(name, k, eps):
    if name == "adaptive":
        return adaptive_oracle(k, eps)
    return {"GRR": GRR, "OUE": OUE}[name](k, eps)


def two_binom_sf(t, n1, p1, n2, p2):
    """P(Bin(n1, p1) + Bin(n2, p2) >= t), exact, vectorised over t. Convolves over the smaller binomial."""
    t = np.atleast_1d(np.asarray(t, dtype=np.int64))
    n1, n2 = int(n1), int(n2)
    if n1 > n2:
        n1, p1, n2, p2 = n2, p2, n1, p1
    if n1 == 0:
        return binom.sf(t - 1, n2, p2)
    j = np.arange(n1 + 1)
    w = binom.pmf(j, n1, p1)
    keep = w > 1e-300
    j, w = j[keep], w[keep]
    return (binom.sf(t[:, None] - 1 - j[None, :], n2, p2) * w[None, :]).sum(axis=1)


# ---------------------------------------------------------------------------------------------------------------
# PrivateClean-style encoding: each attribute is randomized on its own with GRR and the budget is split, as in
# PrivateClean's Generalized Randomized Response (Krishnan et al., SIGMOD 2016). The joint table is recovered by
# inverting the Kronecker product of the two GRR transition matrices.
# ---------------------------------------------------------------------------------------------------------------
class AttributeGRR:
    name = "AttrGRR"

    def __init__(self, kx, ky, eps, split=0.5):
        self.kx, self.ky, self.eps = kx, ky, float(eps)
        self.gx, self.gy = GRR(kx, eps * split), GRR(ky, eps * (1 - split))

    def simulate(self, table, rng):
        table = np.asarray(table, dtype=np.int64)
        ax, ay = self.gx.p_star - self.gx.q, self.gy.p_star - self.gy.q
        probs = [ax * ay, ax * (1 - ay), (1 - ax) * ay, (1 - ax) * (1 - ay)]
        out = np.zeros_like(table)
        uu = 0
        for (i, j), c in np.ndenumerate(table):
            if c == 0:
                continue
            kk, ku, uk, both = rng.multinomial(c, probs)
            out[i, j] += kk
            if ku:
                out[i, :] += rng.multinomial(ku, np.full(self.ky, 1.0 / self.ky))
            if uk:
                out[:, j] += rng.multinomial(uk, np.full(self.kx, 1.0 / self.kx))
            uu += both
        if uu:
            out += rng.multinomial(uu, np.full(self.kx * self.ky, 1.0 / (self.kx * self.ky))).reshape(out.shape)
        return out

    def estimate(self, reported, m):
        f = np.asarray(reported, dtype=float) / m
        gx, gy = self.gx, self.gy
        f = (f - gx.q * f.sum(axis=0, keepdims=True)) / (gx.p_star - gx.q)
        return (f - gy.q * f.sum(axis=1, keepdims=True)) / (gy.p_star - gy.q)

    def var(self, reported, m):
        """Plug-in variance of every cell estimate (the estimator is linear in multinomial counts)."""
        pi = np.asarray(reported, dtype=float) / m
        gx, gy = self.gx, self.gy
        ax, ay, qx, qy = gx.p_star - gx.q, gy.p_star - gy.q, gx.q, gy.q
        second = ((1 - 2 * qx) * (1 - 2 * qy) * pi + (1 - 2 * qx) * qy ** 2 * pi.sum(axis=1, keepdims=True)
                  + qx ** 2 * (1 - 2 * qy) * pi.sum(axis=0, keepdims=True) + qx ** 2 * qy ** 2) / (ax * ay) ** 2
        f = self.estimate(reported, m)
        return np.maximum(second - f ** 2, 1e-18) / m
