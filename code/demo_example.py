"""A small, named example that walks through the method step by step (for explaining, not for results).

5 postal codes, 4 cities, 100,000 users, epsilon = ln 3 (the coin scheme from the background slide).
Errors: 3% systematic (an old address database turns L8S into Toronto) + 2% random typos.
10% of users answer the 1-bit audit; 90% send a noisy (postal code, city) pair with GRR.
"""
import json
import os

import numpy as np

CODES = ["L8S", "L8P", "M5V", "M4C", "K1A"]
CITIES = ["Hamilton", "Toronto", "Ottawa", "Mississauga"]
RULE = {"L8S": "Hamilton", "L8P": "Hamilton", "M5V": "Toronto", "M4C": "Toronto", "K1A": "Ottawa"}
SHARE = [0.15, 0.15, 0.30, 0.25, 0.15]
N, EPS, AUDIT = 100_000, np.log(3), 0.10
rng = np.random.default_rng(7)

# ---- the users' real data ----
code = rng.choice(len(CODES), size=N, p=SHARE)
city = np.array([CITIES.index(RULE[CODES[c]]) for c in code])
l8s = np.flatnonzero(code == 0)
sys_err = rng.choice(l8s, size=3_000, replace=False)
city[sys_err] = CITIES.index("Toronto")
rest = np.setdiff1d(np.arange(N), sys_err)
typo = rng.choice(rest, size=2_000, replace=False)
city[typo] = (city[typo] + rng.integers(1, len(CITIES), size=typo.size)) % len(CITIES)
wrong = np.array([CITIES[city[i]] != RULE[CODES[code[i]]] for i in range(N)])
print(f"true error rate: {wrong.mean():.1%}")

perm = rng.permutation(N)
audit_ids, report_ids = perm[:int(AUDIT * N)], perm[int(AUDIT * N):]

# ---- step 1: 1-bit audit with the coin scheme (heads: truth; tails: random yes/no) ----
truth_bits = wrong[audit_ids]
heads = rng.random(truth_bits.size) < 0.5
answers = np.where(heads, truth_bits, rng.random(truth_bits.size) < 0.5)
seen_yes = answers.mean()
p_hat = (seen_yes - 0.25) / 0.5
se = np.sqrt(seen_yes * (1 - seen_yes) / answers.size) / 0.5
print(f"\nSTEP 1  audit: {answers.size:,} users, server sees {seen_yes:.1%} 'yes'"
      f" -> estimate ({seen_yes:.1%} - 25%) / 0.5 = {p_hat:.1%}  (+/- {2 * se:.1%})")

# ---- step 2: noisy (code, city) reports with GRR over 20 combinations ----
k = len(CODES) * len(CITIES)
cell = code[report_ids] * len(CITIES) + city[report_ids]
e = np.exp(EPS)
p_keep, q_other = e / (e + k - 1), 1 / (e + k - 1)
keep = rng.random(cell.size) < p_keep
reported = np.where(keep, cell, (cell + rng.integers(1, k, size=cell.size)) % k)
m = cell.size
true_cnt = np.bincount(cell, minlength=k)
seen_cnt = np.bincount(reported, minlength=k)
est_cnt = (seen_cnt - q_other * m) / (p_keep - q_other)
sigma = np.sqrt(q_other * (1 - q_other) * m) / (p_keep - q_other)
print(f"\nSTEP 2  {m:,} users send a noisy pair. Each keeps the true pair with prob {p_keep:.1%},"
      f" otherwise reports one of the other {k - 1} pairs ({q_other:.1%} each).")
print(f"        server estimate per pair = (seen - {q_other:.1%} x {m:,}) / ({p_keep:.1%} - {q_other:.1%});"
      f"  noise size sigma ~ {sigma:,.0f} people; threshold 3 sigma = {3 * sigma:,.0f}")
print(f"{'pair':<22}{'rule?':<8}{'true':>8}{'seen':>8}{'estimate':>10}  decision")
rows = []
for c in range(len(CODES)):
    for y in range(len(CITIES)):
        j = c * len(CITIES) + y
        allowed = RULE[CODES[c]] == CITIES[y]
        flag = "" if allowed else ("REAL ERROR" if est_cnt[j] > 3 * sigma else "noise -> 0")
        rows.append((CODES[c], CITIES[y], allowed, true_cnt[j], seen_cnt[j], est_cnt[j], flag))
for r in sorted(rows, key=lambda r: (not r[2], -r[5])):
    print(f"{r[0] + ', ' + r[1]:<22}{'ok' if r[2] else 'breaks':<8}{r[3]:>8,}{r[4]:>8,}{r[5]:>10,.0f}  {r[6]}")

# ---- step 3: final count table, three ways ----
allowed_mask = np.array([r[2] for r in sorted(rows, key=lambda r: (CODES.index(r[0]), CITIES.index(r[1])))])
flag_mask = np.array([r[6] == "REAL ERROR" for r in sorted(rows, key=lambda r: (CODES.index(r[0]), CITIES.index(r[1])))])


def tidy(v, support):
    """Keep cells in support, clip negatives, rescale to m users."""
    out = np.where(support, np.clip(v, 0, None), 0)
    return out / out.sum() * m


ignore = tidy(est_cnt, np.ones(k, bool))
ours = tidy(est_cnt, allowed_mask | flag_mask)
by_code = est_cnt.reshape(len(CODES), len(CITIES)).sum(axis=1)
enforce = np.zeros(k)
for c in range(len(CODES)):
    enforce[c * len(CITIES) + CITIES.index(RULE[CODES[c]])] = by_code[c]
enforce = tidy(enforce, allowed_mask)
print("\nSTEP 3  total miscount over all 20 pairs (lower is better):")
for name, v in [("ignore the rule", ignore), ("enforce the rule", enforce), ("ours: allowed + detected", ours)]:
    print(f"        {name:<26} {np.abs(v - true_cnt).sum() / 2:>8,.0f} people misplaced"
          f"   (L8S, Toronto) = {v[0 * 4 + 1]:,.0f} vs true {true_cnt[1]:,}")

os.makedirs("results", exist_ok=True)
with open("results/demo.json", "w") as fh:
    json.dump({
        "n": N, "eps": float(EPS), "true_error_rate": float(wrong.mean()),
        "audit": {"users": int(answers.size), "seen_yes": float(seen_yes), "estimate": float(p_hat),
                  "margin": float(2 * se)},
        "detect": {"users": int(m), "p_keep": float(p_keep), "q_other": float(q_other), "sigma": float(sigma),
                   "threshold": float(3 * sigma),
                   "rows": [{"code": r[0], "city": r[1], "allowed": bool(r[2]), "true": int(r[3]),
                             "seen": int(r[4]), "estimate": float(r[5]), "decision": r[6]} for r in rows]},
        "clean": {name: {"misplaced": float(np.abs(v - true_cnt).sum() / 2), "l8s_toronto": float(v[1])}
                  for name, v in [("ignore", ignore), ("enforce", enforce), ("ours", ours)]},
        "l8s_toronto_true": int(true_cnt[1]),
    }, fh, indent=1)
