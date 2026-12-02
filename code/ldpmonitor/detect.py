"""Step 2: locating violation patterns.

A violation pattern is a rule-violating cell (cell level) or an x value (row level) that holds more than tau users.
For each candidate we test the composite null H0: c <= tau with an exact p-value. The reported count is stochastically
increasing in c, so the worst case of the null is c = tau:

    p = P(Bin(tau, p1) + Bin(m - tau, p2) >= observed)

Multiplicity is controlled with Benjamini-Hochberg under OUE (cell counts are independent) and Benjamini-Yekutieli
under GRR (multinomial counts are negatively dependent, so BH's PRDS condition does not hold).
"""
import numpy as np
from scipy.stats import norm

from .mechanisms import GRR, OUE, two_binom_sf


def cell_pvalues(reported, m, oracle, tau, mask):
    """Exact p-values for the cells in `mask` (flattened boolean)."""
    obs = np.asarray(reported).ravel()[np.asarray(mask).ravel()]
    tau = int(tau)
    n1, p1, n2, p2 = oracle.cell_count_params(tau, m)
    return two_binom_sf(obs, n1, p1, n2, p2)


def row_pvalues(reported, m, oracle, tau, domain):
    """Exact p-values for every x: is the violating mass of row x above tau?"""
    rep = np.asarray(reported).reshape(domain.kx, domain.ky)
    sizes = domain.violating.sum(axis=1)
    obs = np.where(domain.violating, rep, 0).sum(axis=1)
    out = np.ones(domain.kx)
    for size in np.unique(sizes[sizes > 0]):
        rows = sizes == size
        n1, p1, n2, p2 = oracle.set_count_params(int(tau), m, int(size))
        out[rows] = two_binom_sf(obs[rows], n1, p1, n2, p2)
    return out


def normal_pvalues(f_hat, sigma, tau_freq):
    """Normal-approximation p-values (what a 3-sigma rule or Base-Cut implicitly uses)."""
    return norm.sf((np.asarray(f_hat) - tau_freq) / sigma)


# ---------------------------------------------------------------------------------------------------------------
# Multiplicity corrections. Each returns a boolean array of rejections.
# ---------------------------------------------------------------------------------------------------------------
def bonferroni(p, alpha):
    p = np.asarray(p)
    return p <= alpha / max(len(p), 1)


def bh(p, alpha):
    p = np.asarray(p)
    k = len(p)
    if k == 0:
        return np.zeros(0, bool)
    order = np.argsort(p)
    ok = p[order] <= alpha * np.arange(1, k + 1) / k
    rej = np.zeros(k, bool)
    if ok.any():
        rej[order[: np.max(np.nonzero(ok)) + 1]] = True
    return rej


def by(p, alpha):
    k = len(p)
    return bh(p, alpha / max(np.sum(1.0 / np.arange(1, k + 1)), 1.0))


def three_sigma(p, alpha=None):
    return np.asarray(p) <= norm.sf(3.0)


CORRECTIONS = {"bonferroni": bonferroni, "bh": bh, "by": by, "3sigma": three_sigma}


def default_correction(oracle):
    return "bh" if isinstance(oracle, OUE) else "by"


def detect_cells(reported, m, oracle, domain, tau, alpha=0.05, correction=None):
    """Boolean (kx, ky) mask of detected violating cells."""
    correction = correction or default_correction(oracle)
    mask = domain.violating.ravel()
    p = cell_pvalues(reported, m, oracle, tau, mask)
    rej = CORRECTIONS[correction](p, alpha)
    out = np.zeros(domain.k, bool)
    out[np.flatnonzero(mask)[rej]] = True
    return out.reshape(domain.kx, domain.ky)


def detect_rows(reported, m, oracle, domain, tau, alpha=0.05, correction=None):
    """Boolean (kx,) mask of x values whose violating mass is detected above tau."""
    correction = correction or default_correction(oracle)
    rows = domain.violating.any(axis=1)
    p = row_pvalues(reported, m, oracle, tau, domain)[rows]
    out = np.zeros(domain.kx, bool)
    out[np.flatnonzero(rows)[CORRECTIONS[correction](p, alpha)]] = True
    return out


def score(detected, pattern, null=None):
    """Score detections with an indifference zone.

    `pattern`: candidates that must be found (more than rho * n users). `null`: candidates that hold no violating
    user at all; detecting one is a false alarm. Detections in between (a few scattered users) are reported as
    `gray` and count neither way, so small scattered cells cannot inflate precision.
    """
    detected, pattern = np.asarray(detected, bool), np.asarray(pattern, bool)
    null = ~pattern if null is None else np.asarray(null, bool)
    tp = int((detected & pattern).sum())
    fp = int((detected & null).sum())
    fn = int((~detected & pattern).sum())
    gray = int((detected & ~pattern & ~null).sum())
    return {"tp": tp, "fp": fp, "fn": fn, "gray": gray,
            "precision": tp / (tp + fp) if tp + fp else 1.0,
            "recall": tp / (tp + fn) if tp + fn else 1.0,
            "fdp": fp / max(tp + fp + gray, 1)}
