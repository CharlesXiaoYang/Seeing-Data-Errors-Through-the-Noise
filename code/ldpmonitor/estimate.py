"""Step 3: the count table as the users hold it, and the baselines it is compared with.

All estimators are post-processing of LDP reports and cost no extra privacy. Each returns a (kx, ky) array of
proportions that sums to 1.
"""
import numpy as np
from scipy.stats import norm


def project_simplex(v):
    """Euclidean projection onto the probability simplex (Norm-Sub, Wang et al. NDSS 2020)."""
    v = np.asarray(v, dtype=float)
    u = np.sort(v)[::-1]
    css = np.cumsum(u) - 1
    idx = np.arange(1, len(v) + 1)
    rho = idx[u - css / idx > 0][-1]
    return np.maximum(v - css[rho - 1] / rho, 0)


def norm_sub(f_hat, support=None):
    f = np.asarray(f_hat, dtype=float)
    support = np.ones(f.shape, bool) if support is None else np.asarray(support, bool)
    out = np.zeros(f.shape)
    out[support] = project_simplex(f[support])
    return out


def base_cut(f_hat, sigma, alpha=0.05):
    """Full-domain Base-Cut (NDSS 2020): drop every cell below Phi^-1(1 - alpha/k) * sigma, then Norm-Sub."""
    f = np.asarray(f_hat, dtype=float)
    keep = f > norm.isf(alpha / f.size) * np.asarray(sigma)
    if not keep.any():
        keep = f >= f.max()
    return norm_sub(f, keep), keep


def constraint_aware(f_hat, allowed, detected):
    """Ours: never cut cells the rule allows; keep only the violating cells that Step 2 detected."""
    return norm_sub(f_hat, np.asarray(allowed) | np.asarray(detected))


def enforce_collector(f_hat, allowed):
    """Zero every violating cell (what a rule-based repair on the randomized data amounts to for counts)."""
    return norm_sub(f_hat, allowed)


def embed_allowed(f_allowed, allowed):
    """Place estimates made over the allowed cells only back into the full (kx, ky) grid."""
    out = np.zeros(np.asarray(allowed).shape)
    out[np.asarray(allowed)] = f_allowed
    return out


def errors(est, truth_prop):
    d = np.asarray(est) - np.asarray(truth_prop)
    return {"l1": float(np.abs(d).sum()), "l2": float(np.sqrt((d ** 2).sum()))}
