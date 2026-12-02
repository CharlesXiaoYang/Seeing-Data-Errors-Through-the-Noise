"""Pilot for the midterm: can the server see how dirty the data is with the two naive options?

Rule on the device (Pre): the user reports x only, so the estimated error rate is always 0.
Rule ignored: sum the noisy joint estimates over rule-breaking cells (unbiased, clipped to [0, 1]).
Writes results/pilot.json with one estimate per run.
"""
import json
import os

import numpy as np

from ldp_fd import fo_estimate, make_data, make_schema

KX, KY, ZIPF = 50, 10, 1.1
EPS, N, RUNS = 1.0, 10**5, 8
PS = [0, 0.02, 0.05, 0.1, 0.15, 0.2, 0.3]


def main():
    s = make_schema(KX, KY, ZIPF, np.random.default_rng(0))
    rng = np.random.default_rng(2026)
    valid = np.zeros(KX * KY, bool)
    valid[np.arange(KX) * KY + s["f"]] = True
    points = []
    for p in PS:
        for _ in range(RUNS):
            x, y = make_data(N, s, p, "random", rng)
            true_rate = float(np.mean(y != s["f"][x]))
            est, _ = fo_estimate(x * KY + y, KX * KY, EPS, rng)
            points.append({"p": p, "true": true_rate,
                           "ignored": float(np.clip(est[~valid].sum(), 0, 1)),
                           "on_device": 0.0})
    mae = float(np.mean([abs(q["ignored"] - q["true"]) for q in points]))
    os.makedirs("results", exist_ok=True)
    with open("results/pilot.json", "w") as fh:
        json.dump({"eps": EPS, "n": N, "runs": RUNS, "mae_ignored": mae, "points": points}, fh, indent=1)
    print(f"{len(points)} runs, mean abs error when the rule is ignored: {mae:.3f}")


if __name__ == "__main__":
    main()
