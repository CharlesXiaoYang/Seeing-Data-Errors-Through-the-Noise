"""Step 1: the audit bit.

An auditing user checks her own record against the public reference table and sends one bit,
"does my record violate the table?", with binary randomized response at budget eps. Randomized response on any
function of the record is eps-LDP. The collector removes the known noise to estimate the violation rate.
"""
import numpy as np
from scipy.stats import norm


def keep_prob(eps):
    e = np.exp(eps)
    return e / (e + 1)


def simulate(violators, m, eps, rng):
    """Number of 'yes' answers from m auditing users, `violators` of whom truly violate the table."""
    p = keep_prob(eps)
    return rng.binomial(violators, p) + rng.binomial(m - violators, 1 - p)


def estimate(yes, m, eps, conf=0.95):
    """Unbiased violation-rate estimate and a Wilson interval mapped through the debiasing map."""
    p = keep_prob(eps)
    pi = yes / m
    z = norm.isf((1 - conf) / 2)
    centre = (pi + z * z / (2 * m)) / (1 + z * z / m)
    half = z * np.sqrt(pi * (1 - pi) / m + z * z / (4 * m * m)) / (1 + z * z / m)
    lo, hi = [(v - (1 - p)) / (2 * p - 1) for v in (centre - half, centre + half)]
    return (pi - (1 - p)) / (2 * p - 1), max(lo, 0.0), min(hi, 1.0)


def variance(rate, m, eps):
    """Exact variance of the debiased estimate."""
    p = keep_prob(eps)
    pi = rate * p + (1 - rate) * (1 - p)
    return pi * (1 - pi) / (m * (2 * p - 1) ** 2)


def fraction_for_width(n, eps, rate_guess, half_width, conf=0.95):
    """Share of users the audit needs so that the 95% interval has the requested half-width."""
    p = keep_prob(eps)
    pi = rate_guess * p + (1 - rate_guess) * (1 - p)
    z = norm.isf((1 - conf) / 2)
    return min(1.0, z * z * pi * (1 - pi) / (n * half_width ** 2 * (2 * p - 1) ** 2))


# ---------------------------------------------------------------------------------------------------------------
# Two ways to estimate the violation rate without an audit, from the joint (x, y) reports of all users.
# ---------------------------------------------------------------------------------------------------------------
def from_violating_cells(f_hat, domain):
    return float(np.asarray(f_hat)[domain.violating].sum())


def from_allowed_cells(f_hat, domain):
    return float(1 - np.asarray(f_hat)[domain.allowed].sum())


def variance_ratio_oue(n_cells, audit_fraction):
    """Var(sum of n_cells OUE cell estimates over all users) / Var(audit over a share of users), near rate 0.

    Each OUE cell estimate has variance 4e^eps/(n (e^eps-1)^2) near zero; the audit has e^eps/(a n (e^eps-1)^2).
    """
    return 4 * n_cells * audit_fraction
