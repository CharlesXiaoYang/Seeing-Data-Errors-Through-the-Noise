"""
Where should a public functional dependency (FD) X -> Y be used in LDP data collection?

Each of n users holds a tuple (x, y). The schema says y = f(x), but the data is dirty:
a fraction p of tuples violate the FD. The collector wants the joint distribution of
(x, y) as the users actually hold it, under eps-LDP.

Methods
  baseline  : user perturbs the joint value (x, y); collector applies generic
              post-processing (Euclidean projection onto the simplex, a.k.a. Norm-Sub)
  post_hard : same reports as baseline; collector zeroes every FD-violating cell, then projects
  post_soft : same reports; a violating cell survives only if its estimate exceeds z * sigma
  pre       : user encodes x only (y is implied by the FD), shrinking the domain
              from kx*ky to kx; violations are erased at the source
  pre_audit : pre on (1 - a) of the users; the other a answer one randomized-response bit
              "does my tuple violate the FD?" so the collector can still measure dirtiness
"""
import numpy as np


# ---------- frequency oracles ----------

def fo_params(k, eps):
    """Pick GRR or OUE by variance (Wang et al., USENIX Security 2017)."""
    e = np.exp(eps)
    if k - 2 < 3 * e:
        return "grr", e / (e + k - 1), 1 / (e + k - 1)
    return "oue", 0.5, 1 / (e + 1)


def fo_estimate(values, k, eps, rng):
    """Simulate users reporting `values` under eps-LDP; return unbiased estimates and per-cell std."""
    n = len(values)
    kind, p, q = fo_params(k, eps)
    if kind == "grr":
        keep = rng.random(n) < p
        shift = rng.integers(1, k, size=n)
        reports = np.where(keep, values, (values + shift) % k)
        support = np.bincount(reports, minlength=k)
    else:
        # OUE bits are independent given the true value, so per-bit counts are exact binomials
        c = np.bincount(values, minlength=k)
        support = rng.binomial(c, 0.5) + rng.binomial(n - c, q)
    est = (support / n - q) / (p - q)
    sigma = np.sqrt(q * (1 - q) / n) / (p - q)
    return est, sigma


def project_simplex(v):
    """Euclidean projection onto the probability simplex (equivalent to Norm-Sub)."""
    u = np.sort(v)[::-1]
    css = np.cumsum(u) - 1
    idx = np.arange(1, len(v) + 1)
    rho = idx[u - css / idx > 0][-1]
    return np.maximum(v - css[rho - 1] / rho, 0)


def project_on(v, support):
    out = np.zeros_like(v)
    out[support] = project_simplex(v[support])
    return out


# ---------- data ----------

def make_schema(kx, ky, zipf_s, rng):
    f = np.concatenate([np.arange(ky), rng.integers(0, ky, kx - ky)])
    rng.shuffle(f)
    w = 1 / np.arange(1, kx + 1) ** zipf_s
    w /= w.sum()
    g = (f + rng.integers(1, ky, kx)) % ky  # one fixed wrong value per x (systematic errors)
    return {"f": f, "w": w, "g": g, "kx": kx, "ky": ky}


def make_data(n, s, p, err, rng):
    x = rng.choice(s["kx"], size=n, p=s["w"])
    y = s["f"][x].copy()
    dirty = rng.random(n) < p
    if err == "random":      # typo-like: any wrong value
        y[dirty] = (y[dirty] + rng.integers(1, s["ky"], dirty.sum())) % s["ky"]
    elif err == "systematic":  # e.g. an outdated lookup table: always the same wrong value
        y[dirty] = s["g"][x[dirty]]
    return x, y


# ---------- one trial ----------

def run_trial(n, s, p, err, eps, rng, z=3.0, audit_frac=0.1):
    kx, ky, f = s["kx"], s["ky"], s["f"]
    k = kx * ky
    x, y = make_data(n, s, p, err, rng)
    cell = x * ky + y
    truth = np.bincount(cell, minlength=k) / n
    valid = np.zeros(k, bool)
    valid[np.arange(kx) * ky + f] = True
    true_viol = truth[~valid].sum()

    est, sig = fo_estimate(cell, k, eps, rng)
    out = {
        "baseline": project_simplex(est),
        "post_hard": project_on(est, valid),
        "post_soft": project_on(est, valid | (est > z * sig)),
    }

    def pre_from(xs):
        px = project_simplex(fo_estimate(xs, kx, eps, rng)[0])
        joint = np.zeros(k)
        joint[np.arange(kx) * ky + f] = px
        return joint

    out["pre"] = pre_from(x)

    m = int(audit_frac * n)
    perm = rng.permutation(n)
    a_idx, p_idx = perm[:m], perm[m:]
    out["pre_audit"] = pre_from(x[p_idx])
    flag = (y[a_idx] != f[x[a_idx]]).astype(int)
    flag_est = fo_estimate(flag, 2, eps, rng)[0]
    audit_viol = float(np.clip(flag_est[1], 0, 1))

    tv = {name: 0.5 * np.abs(v - truth).sum() for name, v in out.items()}
    viol = {name: v[~valid].sum() for name, v in out.items()}
    viol["baseline_raw"] = est[~valid].sum()  # unbiased but noisy
    viol["pre_audit"] = audit_viol
    viol_err = {name: abs(v - true_viol) for name, v in viol.items()}
    return tv, viol_err, true_viol
