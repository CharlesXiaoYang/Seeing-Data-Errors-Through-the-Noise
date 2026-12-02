"""X3 - How well can the collector measure the violation rate?

Compares the audit bit (a share `a` of users) with two estimators that need no audit and use the (x, y) reports of
all n users: the sum of the violating cells, and one minus the sum of the allowed cells. Reports error, Wilson
coverage, and the closed-form standard deviations. A second sweep varies the audit share.
"""
import numpy as np

from common import pmap, save, seeded
from ldpmonitor import audit
from ldpmonitor.data import scenario, synthetic_domain
from ldpmonitor.mechanisms import adaptive_oracle

DOMAIN = synthetic_domain()
RATES = [0.001, 0.005, 0.01, 0.02, 0.05]
EPS = [0.5, 1.0, 2.0, 4.0]
NS = [100_000, 1_000_000]
SHARES = [0.02, 0.05, 0.1, 0.2, 0.3]
REPS = 1_000


def job(args):
    n, eps, rate, a, rep = args
    rng = seeded(3, n, int(eps * 10), int(rate * 1e4), int(a * 100), rep)
    t, d, _ = scenario("mixed", n, rate, seed=int(rng.integers(1 << 30)), domain=DOMAIN)
    true = t[d.violating].sum() / n
    m_a = int(round(a * n))
    aud = rng.multivariate_hypergeometric(t.ravel(), m_a).reshape(t.shape)
    p_hat, lo, hi = audit.estimate(audit.simulate(int(aud[d.violating].sum()), m_a, eps, rng), m_a, eps)
    o = adaptive_oracle(d.k, eps)
    f = o.estimate(o.simulate(t.ravel(), rng), n).reshape(t.shape)
    return {"n": n, "eps": eps, "rate": rate, "a": a, "true": true, "audit": p_hat, "cover": lo <= true <= hi,
            "width": hi - lo, "violating": audit.from_violating_cells(f, d), "allowed": audit.from_allowed_cells(f, d),
            "mech": o.name}


def theory_sd(n, eps, rate, a):
    o = adaptive_oracle(DOMAIN.k, eps)
    n_viol, n_allow = DOMAIN.n_violating_cells, int(DOMAIN.allowed.sum())

    def set_sd(v_share, size):
        n1, p1, n2, p2 = o.set_count_params(int(v_share * n), n, size)
        return np.sqrt(n1 * p1 * (1 - p1) + n2 * p2 * (1 - p2)) / (n * (o.p_star - o.q))

    return {"audit": float(np.sqrt(audit.variance(rate, int(a * n), eps))),
            "violating": float(set_sd(rate, n_viol)), "allowed": float(set_sd(1 - rate, n_allow))}


def agg(rows):
    out = {}
    for k in ("audit", "violating", "allowed"):
        err = np.array([r[k] - r["true"] for r in rows])
        out[k] = {"rmse": float(np.sqrt((err ** 2).mean())), "bias": float(err.mean()),
                  "mae": float(np.abs(err).mean())}
    out["audit"]["coverage"] = float(np.mean([r["cover"] for r in rows]))
    out["audit"]["mean_width"] = float(np.mean([r["width"] for r in rows]))
    return out


def main():
    main_jobs = [(n, eps, rate, 0.1, r) for n in NS for eps in EPS for rate in RATES for r in range(REPS)]
    sweep_jobs = [(1_000_000, 1.0, 0.01, a, r) for a in SHARES for r in range(REPS)]
    res = pmap(job, main_jobs + sweep_jobs)
    grid, sweep = [], []
    for n in NS:
        for eps in EPS:
            for rate in RATES:
                rows = [r for r in res if (r["n"], r["eps"], r["rate"], r["a"]) == (n, eps, rate, 0.1)]
                grid.append({"n": n, "eps": eps, "rate": rate, "mech": rows[0]["mech"], **agg(rows),
                             "theory_sd": theory_sd(n, eps, rate, 0.1)})
    for a in SHARES:
        rows = [r for r in res if (r["n"], r["eps"], r["rate"], r["a"]) == (1_000_000, 1.0, 0.01, a)]
        sweep.append({"a": a, **agg(rows), "theory_sd": theory_sd(1_000_000, 1.0, 0.01, a),
                      "share_for_halfwidth_0.002": audit.fraction_for_width(1_000_000, 1.0, 0.01, 0.002)})
    save("x3_audit", {"reps": REPS, "grid": grid, "share_sweep": sweep,
                      "n_violating_cells": DOMAIN.n_violating_cells, "n_allowed_cells": int(DOMAIN.allowed.sum())})


if __name__ == "__main__":
    main()
