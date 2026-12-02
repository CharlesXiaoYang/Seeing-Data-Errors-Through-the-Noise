"""X4b - Is the false-discovery rate really at alpha in the setting where X4 measured the highest FDP?

X4 reports a mean false-discovery proportion of 0.071 +- 0.011 (500 runs) for systematic errors at n = 1e5, rate 2%,
eps = 1. This repeats that setting 20,000 times (our pipeline only, no baselines) to see whether it is a fluke.
"""
import numpy as np

from common import pmap, save, seeded
from ldpmonitor import pipeline
from ldpmonitor.data import scenario, synthetic_domain

DOMAIN = synthetic_domain()
REPS = 20_000
SETTING = {"scenario": "systematic", "n": 100_000, "rate": 0.02, "eps": 1.0}


def job(rep):
    rng = seeded(41, rep)
    t, d, _ = scenario(SETTING["scenario"], SETTING["n"], SETTING["rate"], seed=int(rng.integers(1 << 30)),
                       domain=DOMAIN)
    out = pipeline.run_once(t, d, pipeline.Config(eps=SETTING["eps"], baselines=False), rng)
    return out["ours_cell_fdp"], out["ours_cell_fp"] > 0


def main():
    res = pmap(job, list(range(REPS)))
    fdp = np.array([r[0] for r in res])
    any_fp = np.array([r[1] for r in res], dtype=float)
    save("x4_fdr_check", {**SETTING, "reps": REPS, "fdr": float(fdp.mean()),
                          "fdr_se": float(fdp.std(ddof=1) / np.sqrt(REPS)),
                          "runs_with_false_alarm": float(any_fp.mean())})
    print(f"FDR {fdp.mean():.4f} +- {fdp.std(ddof=1) / np.sqrt(REPS):.4f}")


if __name__ == "__main__":
    main()
