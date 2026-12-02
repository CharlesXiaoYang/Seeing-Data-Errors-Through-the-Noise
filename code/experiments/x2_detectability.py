"""X2 - The detectability law (headline experiment).

One planted violation pattern of controlled size on top of 1% scattered typos. Its size is set in units of the
predicted floor (the size detected with 80% probability, Bonferroni proxy), so if the theory is right every panel
crosses 0.8 near 1.0. Also records false alarms, gray-zone detections and the upward bias of the size estimate of
detected patterns (winner's curse).
"""
import numpy as np

from common import pmap, save, seeded
from ldpmonitor import detect, theory
from ldpmonitor.data import add_random_y, clean_table, synthetic_domain
from ldpmonitor.mechanisms import adaptive_oracle

DOMAIN = synthetic_domain()
NS = [100_000, 1_000_000]
EPS = [0.5, 1.0, 2.0, 4.0]
MULTS = [0.25, 0.5, 0.75, 1.0, 1.25, 1.5, 2.0, 3.0]
REPS = 1_000
AUDIT = 0.1
K = DOMAIN.n_violating_cells


def plant_cell():
    """A violating cell in a mid-weight row, on a real (non-OTHER) y."""
    x = 0
    y = int(np.flatnonzero(DOMAIN.violating[x, :-1])[0])
    return x, y


X0, Y0 = plant_cell()


def floor_for(n, eps):
    m = int(n * (1 - AUDIT))
    o = adaptive_oracle(DOMAIN.k, eps)
    return theory.floor_count(m, eps, DOMAIN.k, K, o.name)


def job(args):
    n, eps, mult, rep = args
    rng = seeded(2, n, int(eps * 10), int(mult * 100), rep)
    m = int(n * (1 - AUDIT))
    size = int(round(mult * FLOORS[(n, eps)]))
    t = clean_table(m, DOMAIN, rng)
    t, _ = add_random_y(t, DOMAIN, 0.01, rng)
    src = np.flatnonzero(DOMAIN.allowed[X0])
    t[X0, src] -= rng.multivariate_hypergeometric(t[X0, src], size)
    t[X0, Y0] += size
    o = adaptive_oracle(DOMAIN.k, eps)
    rep_counts = o.simulate(t.ravel(), rng)
    det = detect.detect_cells(rep_counts, m, o, DOMAIN, 0, 0.05)
    null = DOMAIN.violating & (t == 0)
    f = o.estimate(rep_counts, m).reshape(t.shape)
    return {"n": n, "eps": eps, "mult": mult, "size": int(t[X0, Y0]), "hit": bool(det[X0, Y0]),
            "fp": int((det & null).sum()), "gray": int((det & ~null).sum()) - int(det[X0, Y0]),
            "est_size": float(f[X0, Y0] * m), "mech": o.name}


def power_curve(n, eps):
    m = int(n * (1 - AUDIT))
    o = adaptive_oracle(DOMAIN.k, eps)
    t_crit = theory.critical_count(o, m, 0, 0.05 / K)
    fl = FLOORS[(n, eps)]
    grid = np.linspace(0.05, 3.2, 64)
    return [{"mult": float(g), "power": theory.power(o, m, int(round(g * fl)), t_crit)} for g in grid]


FLOORS = {(n, eps): floor_for(n, eps) for n in NS for eps in EPS}


def main():
    jobs = [(n, eps, mult, r) for n in NS for eps in EPS for mult in MULTS for r in range(REPS)]
    res = pmap(job, jobs)
    points = []
    for n in NS:
        for eps in EPS:
            for mult in MULTS:
                rows = [r for r in res if r["n"] == n and r["eps"] == eps and r["mult"] == mult]
                hits = np.array([r["hit"] for r in rows])
                det_sizes = np.array([r["est_size"] - r["size"] for r in rows if r["hit"]])
                points.append({"n": n, "eps": eps, "mult": mult, "floor": FLOORS[(n, eps)], "mech": rows[0]["mech"],
                               "size": float(np.mean([r["size"] for r in rows])),
                               "detect_rate": float(hits.mean()), "detect_se": float(np.sqrt(hits.mean() * (1 - hits.mean()) / len(hits))),
                               "mean_fp": float(np.mean([r["fp"] for r in rows])),
                               "runs_with_fp": float(np.mean([r["fp"] > 0 for r in rows])),
                               "mean_gray": float(np.mean([r["gray"] for r in rows])),
                               "bias_if_detected": float(det_sizes.mean()) if len(det_sizes) else None})
    curves = {f"{n}_{eps}": power_curve(n, eps) for n in NS for eps in EPS}
    law = []
    for eps in [0.5, 1.0, 2.0, 4.0, 8.0]:
        for n in np.logspace(4, 8, 17):
            m = int(n * (1 - AUDIT))
            o = adaptive_oracle(DOMAIN.k, eps)
            law.append({"eps": eps, "n": float(n), "mech": o.name,
                        "floor_share": theory.floor_count(m, eps, DOMAIN.k, K, o.name) / m,
                        "floor_share_normal": theory.floor_count_normal(m, eps, DOMAIN.k, K, o.name) / m})
    save("x2_detectability", {"K": K, "reps": REPS, "points": points, "curves": curves, "law": law,
                              "floors": {f"{n}_{eps}": v for (n, eps), v in FLOORS.items()}})


if __name__ == "__main__":
    main()
