"""Correctness checks for the estimators, tests and privacy parameters."""
import numpy as np
import pytest

from ldpmonitor import audit, data, detect, estimate, pipeline, theory
from ldpmonitor.mechanisms import GRR, OUE, AttributeGRR, two_binom_sf

RNG = np.random.default_rng(12345)


# ------------------------------------------------------------------ privacy parameters
@pytest.mark.parametrize("eps", [0.5, 1.0, 4.0])
def test_ldp_ratios(eps):
    g = GRR(20, eps)
    assert np.isclose(g.p_star / g.q, np.exp(eps))
    assert np.isclose(g.p_star + 19 * g.q, 1.0)
    o = OUE(20, eps)
    # OUE: changing the input flips which bit has 1/2; worst-case ratio is (1/2 / q) * ((1 - q) / (1/2))
    assert np.isclose((0.5 / o.q) * ((1 - o.q) / 0.5), np.exp(eps))
    p = audit.keep_prob(eps)
    assert np.isclose(p / (1 - p), np.exp(eps))
    a = AttributeGRR(10, 6, eps)
    assert np.isclose((a.gx.p_star / a.gx.q) * (a.gy.p_star / a.gy.q), np.exp(eps))


# ------------------------------------------------------------------ unbiasedness and variance
@pytest.mark.parametrize("cls", [GRR, OUE])
def test_oracle_unbiased_and_variance(cls):
    k, eps, reps = 20, 1.0, 600
    counts = RNG.multinomial(20_000, RNG.dirichlet(np.ones(k)))
    o = cls(k, eps)
    est = np.array([o.estimate(o.simulate(counts, RNG), counts.sum()) for _ in range(reps)])
    f = counts / counts.sum()
    se = np.sqrt(o.var(f, counts.sum()) / reps)
    assert np.all(np.abs(est.mean(0) - f) < 5 * se)
    ratio = est.var(0) / o.var(f, counts.sum())
    assert 0.75 < np.median(ratio) < 1.3


def test_attribute_grr_inverse_and_unbiased():
    kx, ky = 6, 4
    t = RNG.multinomial(30_000, RNG.dirichlet(np.ones(kx * ky))).reshape(kx, ky)
    a = AttributeGRR(kx, ky, 2.0)
    # noise-free: apply the transition matrices to the true distribution, then invert
    px = (a.gx.p_star - a.gx.q) * np.eye(kx) + a.gx.q
    py = (a.gy.p_star - a.gy.q) * np.eye(ky) + a.gy.q
    expected = px @ (t / t.sum()) @ py.T
    assert np.allclose(a.estimate(expected * t.sum(), t.sum()), t / t.sum())
    est = np.array([a.estimate(a.simulate(t, RNG), t.sum()) for _ in range(300)])
    v = a.var(a.simulate(t, RNG), t.sum())
    assert np.all(np.abs(est.mean(0) - t / t.sum()) < 5 * np.sqrt(v / 300) + 1e-4)


# ------------------------------------------------------------------ exact null distributions
def test_two_binom_sf_matches_monte_carlo():
    n1, p1, n2, p2 = 40, 0.5, 5_000, 0.03
    draws = RNG.binomial(n1, p1, 200_000) + RNG.binomial(n2, p2, 200_000)
    for t in (150, 180, 210):
        assert abs(two_binom_sf(t, n1, p1, n2, p2)[0] - (draws >= t).mean()) < 0.004


@pytest.mark.parametrize("cls", [GRR, OUE])
@pytest.mark.parametrize("tau", [0, 30])
def test_cell_test_size(cls, tau):
    """At the boundary of the null (c = tau) the per-cell rejection rate must not exceed the level."""
    k, m, eps, reps, level = 50, 20_000, 2.0, 3_000, 0.01
    o = cls(k, eps)
    counts = np.zeros(k, np.int64)
    counts[0] = m - tau
    counts[1] = tau
    rej = 0
    for _ in range(reps):
        rep = o.simulate(counts, RNG)
        mask = np.zeros(k, bool)
        mask[1] = True
        rej += detect.cell_pvalues(rep, m, o, tau, mask)[0] <= level
    assert rej / reps <= level + 3 * np.sqrt(level / reps)


def test_bh_controls_fdr_under_global_null_oue():
    k, m, eps, reps = 200, 50_000, 1.0, 400
    o = OUE(k, eps)
    counts = np.zeros(k, np.int64)
    counts[0] = m
    mask = np.ones(k, bool)
    mask[0] = False
    any_rej = 0
    for _ in range(reps):
        p = detect.cell_pvalues(o.simulate(counts, RNG), m, o, 0, mask)
        any_rej += detect.bh(p, 0.05).any()
    assert any_rej / reps <= 0.05 + 3 * np.sqrt(0.05 / reps)


# ------------------------------------------------------------------ audit
def test_audit_unbiased_and_covers():
    m, eps, rate, reps = 20_000, 1.0, 0.02, 2_000
    v = int(rate * m)
    est, cover = [], 0
    for _ in range(reps):
        p_hat, lo, hi = audit.estimate(audit.simulate(v, m, eps, RNG), m, eps)
        est.append(p_hat)
        cover += lo <= rate <= hi
    assert abs(np.mean(est) - rate) < 4 * np.sqrt(audit.variance(rate, m, eps) / reps)
    assert 0.93 <= cover / reps <= 0.97


# ------------------------------------------------------------------ post-processing
def test_norm_sub_support():
    f = RNG.normal(0, 0.05, 30) + 1 / 30
    sup = RNG.random(30) < 0.5
    sup[0] = True
    out = estimate.norm_sub(f, sup)
    assert np.isclose(out.sum(), 1) and (out >= 0).all() and (out[~sup] == 0).all()


# ------------------------------------------------------------------ theory
def test_floor_monotone_and_normal_close():
    a = theory.floor_count(100_000, 1.0, 500, 450)
    b = theory.floor_count(100_000, 2.0, 500, 450)
    c = theory.floor_count(1_000_000, 1.0, 500, 450)
    assert b < a and c / 1_000_000 < a / 100_000
    approx = theory.floor_count_normal(100_000, 1.0, 500, 450)
    assert abs(approx - a) / a < 0.1


# ------------------------------------------------------------------ end to end
def test_pipeline_runs_and_detects_a_large_pattern():
    t, d, info = data.scenario("systematic", 200_000, 0.03, seed=1)
    out = pipeline.run_once(t, d, pipeline.Config(eps=4.0), np.random.default_rng(0))
    assert out["n_true_cells"] >= 1 and out["ours_cell_recall"] == 1.0
    assert abs(out["audit_est"] - out["true_rate"]) < 0.01
    for key in ("ours_l1", "B1_l1", "B2_l1", "B3_l1", "B4_l1", "B5_l1", "oracle_l1"):
        assert 0 <= out[key] <= 2
