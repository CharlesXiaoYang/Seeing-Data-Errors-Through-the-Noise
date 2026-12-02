"""Shared helpers: parallel map over seeded jobs and result files."""
import json
import os
import sys
import time
from concurrent.futures import ProcessPoolExecutor

import numpy as np

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
RESULTS = os.path.join(os.path.dirname(HERE), "results")


def seeded(base, *keys):
    """A reproducible generator for a job identified by integer keys."""
    return np.random.default_rng(np.random.SeedSequence([base, *[int(k) for k in keys]]))


def pmap(fn, jobs, workers=None):
    workers = workers or max(1, (os.cpu_count() or 2) - 1)
    t0 = time.time()
    with ProcessPoolExecutor(max_workers=workers) as ex:
        out = list(ex.map(fn, jobs, chunksize=max(1, len(jobs) // (workers * 8))))
    print(f"  {len(jobs)} jobs in {time.time() - t0:.0f}s on {workers} workers", flush=True)
    return out


def save(name, payload):
    os.makedirs(RESULTS, exist_ok=True)
    path = os.path.join(RESULTS, f"{name}.json")
    with open(path, "w") as fh:
        json.dump(payload, fh, indent=1, default=lambda o: o.item() if hasattr(o, "item") else str(o))
    print("saved", path, flush=True)


def summarize(rows, keys):
    """Mean, standard error and count of each numeric key over a list of result dicts."""
    out = {}
    for k in keys:
        v = np.array([r[k] for r in rows if k in r], dtype=float)
        if len(v):
            out[k] = {"mean": float(v.mean()), "se": float(v.std(ddof=1) / np.sqrt(len(v))) if len(v) > 1 else 0.0,
                      "n": int(len(v))}
    return out
