"""Several kinds of errors at once: what can the server find? Writes results/demo_multi.json."""
import json
import os

import numpy as np

CODES = ["L8S", "L8P", "M5V", "M4C", "K1A"]
CITIES = ["Hamilton", "Toronto", "Ottawa", "Gatineau"]
RULE = {"L8S": "Hamilton", "L8P": "Hamilton", "M5V": "Toronto", "M4C": "Toronto", "K1A": "Ottawa"}
N, EPS = 100_000, np.log(3)
rng = np.random.default_rng(11)
ci, co = CITIES.index, CODES.index

code = rng.choice(len(CODES), size=N, p=[0.15, 0.15, 0.30, 0.25, 0.15])
city = np.array([ci(RULE[CODES[c]]) for c in code])
free = np.arange(N)


def take(mask, k):
    global free
    pool = free[mask[free]]
    pick = rng.choice(pool, size=k, replace=False)
    free = np.setdiff1d(free, pick)
    return pick


a = take(code == co("L8S"), 3_000); city[a] = ci("Toronto")      # old address database: city wrong
b = take(code == co("K1A"), 2_500); city[b] = ci("Gatineau")     # app bug: Ottawa -> Gatineau
c = take(code == co("L8S"), 1_200); code[c] = co("M5V")          # Hamilton people typed a Toronto postal code
d = take(np.ones(N, bool), 2_000)                                # scattered typos in the city
city[d] = (city[d] + rng.integers(1, len(CITIES), d.size)) % len(CITIES)
wrong = np.array([CITIES[city[i]] != RULE[CODES[code[i]]] for i in range(N)])

perm = rng.permutation(N)
aud, rep = perm[:10_000], perm[10_000:]
ans = np.where(rng.random(aud.size) < 0.5, wrong[aud], rng.random(aud.size) < 0.5)
p_hat = (ans.mean() - 0.25) / 0.5
print(f"true error rate {wrong.mean():.1%}   Step 1 estimate {p_hat:.1%}")

k = len(CODES) * len(CITIES)
cell = code[rep] * len(CITIES) + city[rep]
e = np.exp(EPS)
pk, qo = e / (e + k - 1), 1 / (e + k - 1)
noisy = np.where(rng.random(cell.size) < pk, cell, (cell + rng.integers(1, k, cell.size)) % k)
est = (np.bincount(noisy, minlength=k) - qo * cell.size) / (pk - qo)
true = np.bincount(cell, minlength=k)
sigma = np.sqrt(qo * (1 - qo) * cell.size) / (pk - qo)
print(f"line = 3 x {sigma:,.0f} = {3 * sigma:,.0f}")
rows = []
for j in range(k):
    x, y = CODES[j // len(CITIES)], CITIES[j % len(CITIES)]
    if RULE[x] != y:
        rows.append((est[j], x, y, true[j]))
for v, x, y, t in sorted(rows, reverse=True)[:6]:
    print(f"{x}, {y:<9} true {t:>5,}  estimate {v:>6,.0f}  {'FOUND' if v > 3 * sigma else 'below line'}")

patterns = [("old address database", "L8S", "Toronto", 3_000), ("app bug", "K1A", "Gatineau", 2_500),
            ("wrong postal code", "M5V", "Hamilton", 1_200)]
out = {"n": N, "eps": float(EPS), "true_error_rate": float(wrong.mean()), "audit_estimate": float(p_hat),
       "threshold": float(3 * sigma), "patterns": []}
for cause, x, y, size in patterns:
    j = CODES.index(x) * len(CITIES) + CITIES.index(y)
    out["patterns"].append({"cause": cause, "code": x, "city": y, "size": size, "true": int(true[j]),
                            "estimate": float(est[j]), "found": bool(est[j] > 3 * sigma)})
os.makedirs("results", exist_ok=True)
with open("results/demo_multi.json", "w") as fh:
    json.dump(out, fh, indent=1)
