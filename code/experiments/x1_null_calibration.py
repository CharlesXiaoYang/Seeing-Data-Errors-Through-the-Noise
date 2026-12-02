"""X1 - Are the tests valid? False alarms on clean data.

Clean populations (no violating user at all), so every detection is a false alarm. Compares the normal
approximation (what a 3-sigma rule or Base-Cut uses) with exact binomial p-values, and several multiplicity
procedures, under GRR and OUE. Also computes analytically how much the normal approximation inflates the per-test
false-alarm rate at a Bonferroni-level threshold.
"""
import numpy as np
from scipy.stats import binom, norm

from common import pmap, save, seeded
from ldpmonitor import detect
from ldpmonitor.data import clean_table, synthetic_domain
from ldpmonitor.mechanisms import make_oracle

DOMAIN = synthetic_domain()
EPS = [1.0, 2.0, 4.0, 6.0, 8.0]
MS = [20_000, 200_000]
MECHS = ["GRR", "OUE"]
REPS = 5_000
ALPHA = 0.05
PROCS = {
    "3sigma (normal)": ("normal", "3sigma"),
    "Bonferroni (normal)": ("normal", "bonferroni"),
    "Bonferroni (exact)": ("exact", "bonferroni"),
    "BH (exact)": ("exact", "bh"),
    "BY (exact)": ("exact", "by"),
}


def job(args):
    m, eps, mech, rep = args
    rng = seeded(1, m, int(eps * 10), MECHS.index(mech), rep)
    table = clean_table(m, DOMAIN, rng)
    o = make_oracle(mech, DOMAIN.k, eps)
    rep_counts = o.simulate(table.ravel(), rng)
    mask = DOMAIN.violating.ravel()
    p_exact = detect.cell_pvalues(rep_counts, m, o, 0, mask)
    f = o.estimate(rep_counts, m)[mask]
    p_norm = detect.normal_pvalues(f, o.null_sigma(m), 0.0)
    out = {}
    for name, (kind, corr) in PROCS.items():
        p = p_exact if kind == "exact" else p_norm
        out[name] = int(detect.CORRECTIONS[corr](p, ALPHA).sum())
    return (m, eps, mech), out


def analytic_inflation():
    """Actual / nominal per-test false-alarm rate of the normal test at the Bonferroni level alpha / K."""
    K = DOMAIN.n_violating_cells
    rows = []
    for mech in MECHS:
        for m in [20_000, 200_000, 2_000_000]:
            for eps in np.arange(0.5, 10.01, 0.5):
                o = make_oracle(mech, DOMAIN.k, eps)
                level = ALPHA / K
                t = m * (o.q + (o.p_star - o.q) * norm.isf(level) * o.null_sigma(m))
                actual = binom.sf(np.ceil(t) - 1, m, o.q)
                rows.append({"mech": mech, "m": m, "eps": float(eps), "nominal": level, "actual": float(actual),
                             "inflation": float(actual / level)})
    return rows


def main():
    jobs = [(m, eps, mech, r) for m in MS for eps in EPS for mech in MECHS for r in range(REPS)]
    res = pmap(job, jobs)
    agg = {}
    for key, out in res:
        a = agg.setdefault(key, {name: [] for name in PROCS})
        for name, v in out.items():
            a[name].append(v)
    table = []
    for (m, eps, mech), a in sorted(agg.items()):
        for name, v in a.items():
            v = np.array(v)
            table.append({"m": m, "eps": eps, "mech": mech, "procedure": name, "reps": len(v),
                          "fwer": float((v > 0).mean()), "fwer_se": float(np.sqrt((v > 0).mean() * (1 - (v > 0).mean()) / len(v))),
                          "mean_false_alarms": float(v.mean())})
    save("x1_null_calibration", {"K": DOMAIN.n_violating_cells, "alpha": ALPHA, "reps": REPS,
                                 "simulated": table, "analytic": analytic_inflation()})


if __name__ == "__main__":
    main()
