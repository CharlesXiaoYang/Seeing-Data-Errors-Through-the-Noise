"""Detectability floor: how many users must share a violation pattern before Step 2 can see it.

This is a power calculation for the test in `detect.py`, with Bonferroni over K candidates as a conservative proxy
for BH. A pattern holding c users is detected with probability at least 1 - beta when

    P( Bin(c, p_star) + Bin(m - c, q) >= t_crit ) >= 1 - beta,

where t_crit is the (1 - alpha/K) quantile of the null count at c = tau. In the normal approximation this gives

    c* - tau  ~=  ( z_{1-alpha/K} * s0 + z_{1-beta} * s1 ) / (p_star - q),

with s0, s1 the count standard deviations under the null and at c*, i.e. a share of users that shrinks like
sqrt(log K / m) * e^{eps/2} / (e^eps - 1), the familiar rate of LDP heavy-hitter detection.
"""
import numpy as np
from scipy.stats import norm

from .mechanisms import make_oracle, two_binom_sf


def critical_count(oracle, m, tau, level):
    """Smallest count t with P(null count >= t) <= level, null at c = tau (exact)."""
    n1, p1, n2, p2 = oracle.cell_count_params(int(tau), m)
    mean = n1 * p1 + n2 * p2
    sd = np.sqrt(n1 * p1 * (1 - p1) + n2 * p2 * (1 - p2))
    lo, hi = int(mean), int(mean + 12 * sd + 20)
    while lo < hi:
        mid = (lo + hi) // 2
        if two_binom_sf(mid, n1, p1, n2, p2)[0] <= level:
            hi = mid
        else:
            lo = mid + 1
    return lo


def power(oracle, m, c, t_crit):
    n1, p1, n2, p2 = oracle.cell_count_params(int(c), m)
    return float(two_binom_sf(t_crit, n1, p1, n2, p2)[0])


def floor_count(m, eps, k, n_tests, mech="OUE", alpha=0.05, beta=0.2, tau=0):
    """Smallest pattern size (users among the m reporters) detected with probability >= 1 - beta (exact)."""
    oracle = make_oracle(mech, k, eps)
    t_crit = critical_count(oracle, m, tau, alpha / max(n_tests, 1))
    lo, hi = int(tau), int(tau) + 1
    while power(oracle, m, hi, t_crit) < 1 - beta:
        lo, hi = hi, min(m, hi * 2)
        if hi == m:
            break
    while lo < hi:
        mid = (lo + hi) // 2
        if power(oracle, m, mid, t_crit) >= 1 - beta:
            hi = mid
        else:
            lo = mid + 1
    return lo


def floor_count_normal(m, eps, k, n_tests, mech="OUE", alpha=0.05, beta=0.2, tau=0):
    """Closed-form normal approximation of `floor_count` (fixed point in c)."""
    oracle = make_oracle(mech, k, eps)
    ps, q = oracle.p_star, oracle.q
    za, zb = norm.isf(alpha / max(n_tests, 1)), norm.isf(beta)
    s0 = np.sqrt(tau * ps * (1 - ps) + (m - tau) * q * (1 - q))
    c = tau + (za + zb) * s0 / (ps - q)
    for _ in range(50):
        s1 = np.sqrt(c * ps * (1 - ps) + (m - c) * q * (1 - q))
        c = tau + (za * s0 + zb * s1) / (ps - q)
    return float(c)


def floor_share(n, eps, k, n_tests, mech="OUE", report_fraction=0.9, **kw):
    """Floor expressed as a share of all users, accounting for the users kept back for the audit."""
    m = int(n * report_fraction)
    return floor_count(m, eps, k, n_tests, mech, **kw) / m


def eps_needed(c, m, k, n_tests, mech="OUE", grid=None, **kw):
    """Smallest eps on a grid at which a pattern of c users (among m reporters) reaches the target power."""
    grid = np.round(np.arange(0.5, 12.01, 0.25), 2) if grid is None else grid
    for eps in grid:
        if floor_count(m, eps, k, n_tests, mech, **kw) <= c:
            return float(eps)
    return float("inf")
