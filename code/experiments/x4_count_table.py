"""X4 - Count-table accuracy and detection quality across error kinds, rates and privacy levels.

Every method is charged the same n users; ours pays for its audit users. Methods: ours (constraint-aware cut with
exact BH/BY), B1 Norm-Sub, B2 full-domain Base-Cut, B3 zero every violating cell, B4 on-device enforcement,
B5 PrivateClean-style attribute-wise GRR, and an oracle that knows the true pattern set.
"""
import numpy as np

from common import pmap, save, seeded, summarize
from ldpmonitor import pipeline
from ldpmonitor.data import SCENARIOS, scenario, synthetic_domain

DOMAIN = synthetic_domain()
RATES = [0.005, 0.02, 0.05]
EPS = [1.0, 2.0, 4.0, 8.0]
REPS = 500
METHODS = ["ours", "B1", "B2", "B3", "B4", "B5", "oracle"]
KEYS = ([f"{m}_{e}" for m in METHODS for e in ("l1", "l2")]
        + [f"{p}_{s}" for p in ("ours_cell", "B2_cell", "B5_cell", "ours_row")
           for s in ("recall", "precision", "fp", "gray", "tp", "fdp")]
        + ["n_true_cells", "n_true_rows", "true_rate", "audit_est", "planted_recall", "planted_row_found"])


def job(args):
    name, n, rate, eps, rep = args
    rng = seeded(4, SCENARIOS.index(name), n, int(rate * 1e4), int(eps * 10), rep)
    t, d, info = scenario(name, n, rate, seed=int(rng.integers(1 << 30)), domain=DOMAIN)
    out = pipeline.run_once(t, d, pipeline.Config(eps=eps), rng)
    # the injected systematic errors themselves (repeated wrong pairs, drifted pairs, the default key), apart from
    # the scattered typos that some scenarios add on top
    planted = [(p[0], p[1]) for p in info.get("patterns", []) + info.get("drift", [])]
    if planted:
        found = set(out["detected_cells"])
        out["planted_recall"] = float(np.mean([np.ravel_multi_index(c, t.shape) in found for c in planted]))
    if "x0" in info:
        out["planted_row_found"] = float(info["x0"] in out["detected_rows"])
    return (name, n, rate, eps), out


def main():
    jobs = [(s, 1_000_000, rate, eps, r) for s in SCENARIOS for rate in RATES for eps in EPS for r in range(REPS)]
    jobs += [(s, 100_000, 0.02, eps, r) for s in SCENARIOS for eps in EPS for r in range(REPS)]
    res = pmap(job, jobs)
    groups = {}
    for key, out in res:
        groups.setdefault(key, []).append(out)
    rows = [{"scenario": s, "n": n, "rate": rate, "eps": eps, "mech": outs[0]["oracle"], **summarize(outs, KEYS)}
            for (s, n, rate, eps), outs in sorted(groups.items())]
    save("x4_count_table", {"reps": REPS, "methods": METHODS, "rows": rows})


if __name__ == "__main__":
    main()
