"""Run the preliminary synthetic grid and write results/prelim.json."""
import json
import os
import time
import zlib
from concurrent.futures import ProcessPoolExecutor

import numpy as np

from ldp_fd import make_schema, run_trial

KX, KY, ZIPF = 50, 10, 1.1
EPS = [0.5, 1, 2, 4]
PS = [0, 0.01, 0.02, 0.05, 0.1, 0.15, 0.2, 0.3]
NS = [10**4, 10**5, 10**6]
ERRS = ["random", "systematic"]
EPS_SWEEP = [0.5, 1, 1.5, 2, 2.5, 3, 3.5, 4, 5, 6]


def reps_for(n):
    return 30 if n >= 10**6 else 100


def run_config(cfg):
    n, eps, p, err = cfg["n"], cfg["eps"], cfg["p"], cfg["err"]
    schema = make_schema(KX, KY, ZIPF, np.random.default_rng(0))
    rng = np.random.default_rng(zlib.crc32(json.dumps(cfg, sort_keys=True).encode()))
    trials = [run_trial(n, schema, p, err, eps, rng) for _ in range(reps_for(n))]
    tv = {m: [t[0][m] for t in trials] for m in trials[0][0]}
    ve = {m: [t[1][m] for t in trials] for m in trials[0][1]}
    return {
        **cfg,
        "reps": len(trials),
        "tv_mean": {m: float(np.mean(v)) for m, v in tv.items()},
        "tv_std": {m: float(np.std(v)) for m, v in tv.items()},
        "viol_err_mean": {m: float(np.mean(v)) for m, v in ve.items()},
        "true_viol_mean": float(np.mean([t[2] for t in trials])),
    }


def main():
    grid = [{"n": n, "eps": e, "p": p, "err": err, "exp": "grid"}
            for n in NS for e in EPS for p in PS for err in ERRS]
    sweep = [{"n": 10**5, "eps": e, "p": 0.0, "err": "random", "exp": "eps_sweep"} for e in EPS_SWEEP]
    cfgs = grid + sweep
    t0 = time.time()
    with ProcessPoolExecutor(max_workers=max(1, (os.cpu_count() or 2) - 1)) as ex:
        results = list(ex.map(run_config, cfgs))
    os.makedirs("results", exist_ok=True)
    meta = {"kx": KX, "ky": KY, "zipf": ZIPF, "z": 3.0, "audit_frac": 0.1, "seconds": time.time() - t0}
    with open("results/prelim.json", "w") as fh:
        json.dump({"meta": meta, "results": results}, fh, indent=1)
    print(f"{len(results)} configs in {meta['seconds']:.0f}s")


if __name__ == "__main__":
    main()
