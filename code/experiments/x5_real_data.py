"""X5 - Real dirty data: what does monitoring cost in privacy?

Tax (area_code -> state, BART-injected errors, clean version as ground truth) and NYC 311 2024 (zip -> borough,
3.4M real records). For each dataset: the full pipeline over a range of eps; the eps each real violation pattern
needs (theory, 80% power); how many users a pattern of the same share would need at eps = 1; and a rule-drift check
where one legitimate pair is missing from the reference table.
"""
import numpy as np

from common import pmap, save, seeded, summarize
from ldpmonitor import pipeline, theory
from ldpmonitor.constraints import Domain
from ldpmonitor.data import load_nyc311, load_tax
from ldpmonitor.mechanisms import adaptive_oracle

EPS = [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0]
REPS = 500
AUDIT = 0.1
DATA = {"Tax": load_tax(), "NYC311": load_nyc311()}
KEYS = ([f"{m}_{e}" for m in ("ours", "B1", "B2", "B3", "B4", "B5", "oracle") for e in ("l1", "l2")]
        + [f"{p}_{s}" for p in ("ours_cell", "ours_row", "B2_cell", "B5_cell") for s in ("recall", "fp", "gray", "tp", "fdp")]
        + ["true_rate", "audit_est", "audit_cover", "audit_hi", "audit_lo", "noaudit_violating_est",
           "noaudit_allowed_est"])


def drifted_tax():
    """Tax with an outdated reference table: one mid-sized area code is listed under the wrong state (as after an
    area-code reassignment), so all of its correct records now violate the reference."""
    t, d, _ = DATA["Tax"]
    mass = t.sum(axis=1)
    x = int(np.argmin(np.abs(mass - 0.005 * t.sum())))
    allowed = d.allowed.copy()
    y_old = int(np.flatnonzero(allowed[x])[0])
    y_new = (y_old + 1) % (d.ky - 1)            # another real state (the last column is OTHER)
    allowed[x, y_old], allowed[x, y_new] = False, True
    return t, Domain(d.x_values, d.y_values, allowed, {"name": "Tax-drift"}), {
        "x": d.x_values[x], "true_state": d.y_values[y_old], "listed_state": d.y_values[y_new],
        "users": int(mass[x])}


DATA["Tax-drift"] = drifted_tax()


def job(args):
    name, eps, rep = args
    t, d, _ = DATA[name]
    rng = seeded(5, list(DATA).index(name), int(eps * 10), rep)
    return (name, eps), pipeline.run_once(t, d, pipeline.Config(eps=eps, audit_fraction=AUDIT), rng)


def pattern_costs(name, top=6):
    t, d, _ = DATA[name]
    n = int(t.sum())
    m = int(n * (1 - AUDIT))
    viol = np.where(d.violating, t, 0)
    order = np.argsort(-viol.ravel())[:top]
    rows = []
    for idx in order:
        i, j = np.unravel_index(idx, viol.shape)
        c = int(viol[i, j])
        c_m = int(round(c * (1 - AUDIT)))
        eps_star = theory.eps_needed(c_m, m, d.k, d.n_violating_cells, "OUE")
        # users needed at eps = 1 for a pattern holding the same share of users
        share = c / n
        n_needed = None
        for n_try in np.logspace(4, 11, 141):
            m_try = int(n_try * (1 - AUDIT))
            if theory.floor_count_normal(m_try, 1.0, d.k, d.n_violating_cells, "OUE") <= share * m_try:
                n_needed = float(n_try)
                break
        rows.append({"cell": d.cell_name(i, j), "users": c, "share": share, "eps_needed": eps_star,
                     "n_needed_at_eps1": n_needed})
    return rows


def tracked_patterns(name, top=2):
    """The largest violating cells of a dataset: (flat index, label, users)."""
    t, d, _ = DATA[name]
    viol = np.where(d.violating, t, 0).ravel()
    return [(int(i), d.cell_name(*np.unravel_index(i, t.shape)), int(viol[i])) for i in np.argsort(-viol)[:top]]


def theory_power(name, users, eps):
    """Probability (Bonferroni proxy, exact binomials) that a pattern of `users` is detected at eps."""
    t, d, _ = DATA[name]
    m = int(t.sum()) - int(round(AUDIT * t.sum()))
    o = adaptive_oracle(d.k, eps)
    t_crit = theory.critical_count(o, m, 0, 0.05 / d.n_violating_cells)
    return theory.power(o, m, int(round(users * (1 - AUDIT))), t_crit)


def main():
    jobs = [(name, eps, r) for name in DATA for eps in EPS for r in range(REPS)]
    res = pmap(job, jobs)
    groups = {}
    for key, out in res:
        groups.setdefault(key, []).append(out)
    rows = [{"dataset": name, "eps": eps, "mech": outs[0]["oracle"], **summarize(outs, KEYS),
             "audit_width": float(np.mean([o["audit_hi"] - o["audit_lo"] for o in outs]))}
            for (name, eps), outs in sorted(groups.items())]
    curves = []
    for name in DATA:
        for idx, label, users in tracked_patterns(name):
            for eps in EPS:
                outs = groups[(name, eps)]
                rate = float(np.mean([idx in o["detected_cells"] for o in outs]))
                curves.append({"dataset": name, "cell": label, "users": users, "eps": eps, "detect_rate": rate,
                               "detect_se": float(np.sqrt(rate * (1 - rate) / len(outs))),
                               "theory": theory_power(name, users, eps)})
    info = {name: {"info": DATA[name][2], "n": int(DATA[name][0].sum()), "kx": DATA[name][1].kx,
                   "ky": DATA[name][1].ky, "violating_cells": DATA[name][1].n_violating_cells,
                   "violating_users": int(DATA[name][0][DATA[name][1].violating].sum())} for name in DATA}
    costs = {name: pattern_costs(name) for name in ("Tax", "NYC311", "Tax-drift")}
    save("x5_real_data", {"reps": REPS, "audit_fraction": AUDIT, "datasets": info, "rows": rows,
                          "pattern_costs": costs, "pattern_curves": curves})


if __name__ == "__main__":
    main()
