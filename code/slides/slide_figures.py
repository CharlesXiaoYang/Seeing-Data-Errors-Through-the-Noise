"""Charts for the final presentation, drawn from results/*.json at slide size (large type, template colours)."""
import json
import os

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import matplotlib.ticker  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(os.path.dirname(HERE), "results")
OUT = os.path.join(HERE, "figures")

MAROON, BLUE, GOLD, BASE = "#79003C", "#0D5D78", "#B07800", "#8C96A0"
INK, GRAY, GRID, AXIS = "#222222", "#495965", "#E3E6EA", "#C9CED4"
RAMP = ["#9CC3D1", "#5E9AB0", "#0D5D78", "#06334A"]          # light -> dark blue, for ordered eps

plt.rcParams.update({
    "font.family": "Arial", "font.size": 20, "axes.labelsize": 20, "xtick.labelsize": 18, "ytick.labelsize": 18,
    "legend.fontsize": 18, "legend.frameon": False, "axes.edgecolor": AXIS, "axes.labelcolor": GRAY,
    "xtick.color": GRAY, "ytick.color": GRAY, "text.color": INK, "axes.grid": True, "grid.color": GRID,
    "grid.linewidth": 1.0, "axes.axisbelow": True, "axes.spines.top": False, "axes.spines.right": False,
    "lines.linewidth": 3.0, "lines.markersize": 11, "savefig.bbox": "tight", "savefig.pad_inches": 0.05,
    "savefig.transparent": True,
})


def load(name):
    return json.load(open(os.path.join(RES, f"{name}.json")))


def save(fig, name):
    os.makedirs(OUT, exist_ok=True)
    fig.savefig(os.path.join(OUT, f"{name}.png"), dpi=200)
    plt.close(fig)
    print("figure", name)


def dots(ax, x, y, color, label=None, marker="o"):
    ax.plot(x, y, color=color, marker=marker, markeredgecolor="white", markeredgewidth=1.5, label=label)


# ------------------------------------------------------------------ floor: smallest visible pattern vs users
def floor_vs_n():
    law = load("x2_detectability")["law"]
    x5 = load("x5_real_data")
    fig, ax = plt.subplots(figsize=(10.5, 6.6))
    for color, eps in zip(RAMP, [1.0, 2.0, 4.0, 8.0]):
        rows = [r for r in law if r["eps"] == eps]
        ax.plot([r["n"] for r in rows], [100 * r["floor_share"] for r in rows], color=color)
        ax.text(rows[0]["n"] / 1.25, 100 * rows[0]["floor_share"], f"ε = {eps:g}", color=GRAY, fontsize=18,
                va="center", ha="right")
    for share, label, va, dy in [(x5["pattern_costs"]["Tax"][0]["share"], "Tax: Alaska", "bottom", 1.12),
                                 (x5["pattern_costs"]["NYC311"][0]["share"], "NYC: Marble Hill", "top", 0.88)]:
        ax.axhline(100 * share, color=MAROON, linewidth=2.2, linestyle=(0, (5, 3)))
        ax.text(1.4e8, 100 * share * dy, label, color=MAROON, fontsize=17, va=va)
    ax.set_xscale("log")
    ax.set_yscale("log")
    ax.set_xlim(1.5e3, 6e9)
    ax.set_xticks([1e4, 1e5, 1e6, 1e7, 1e8])
    ax.set_xticklabels(["10K", "100K", "1M", "10M", "100M"])
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:g}%"))
    ax.set_xlabel("number of users")
    ax.set_ylabel("smallest visible pattern\n(share of users)")
    save(fig, "floor_vs_n")


def floor_check():
    d = load("x2_detectability")
    fig, ax = plt.subplots(figsize=(10.5, 6.0))
    grid = [c["mult"] for c in d["curves"]["1000000_1.0"]]
    ax.plot(grid, [c["power"] for c in d["curves"]["1000000_1.0"]], color=GRAY, linewidth=2.5, label="prediction",
            zorder=2)
    for color, eps in zip(RAMP, [0.5, 1.0, 2.0, 4.0]):
        pts = [p for p in d["points"] if p["eps"] == eps]
        ax.scatter([p["size"] / p["floor"] for p in pts], [p["detect_rate"] for p in pts], s=110, color=color,
                   edgecolor="white", linewidth=1.2, zorder=3, label=f"measured, ε = {eps:g}")
    ax.axvline(1, color=AXIS, linewidth=1.5)
    ax.set_xlim(0, 3.2)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
    ax.set_xlabel("pattern size ÷ predicted floor")
    ax.set_ylabel("detected")
    ax.legend(loc="lower right")
    save(fig, "floor_check")


# ------------------------------------------------------------------ X1: false alarms
def false_alarms():
    d = load("x1_null_calibration")["simulated"]
    procs = [("3sigma (normal)", "3σ rule"), ("Bonferroni (normal)", "standard\ncorrection"),
             ("BH (exact)", "ours:\nexact test")]
    vals = [next(r["fwer"] for r in d if r["m"] == 20_000 and r["eps"] == 8.0 and r["mech"] == "OUE"
                 and r["procedure"] == p) for p, _ in procs]
    fig, ax = plt.subplots(figsize=(10.5, 6.3))
    bars = ax.bar(range(3), vals, 0.6, color=[BASE, BASE, MAROON])
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.02, f"{v:.0%}", ha="center", va="bottom", fontsize=22,
                color=INK, fontweight="bold")
    ax.axhline(0.05, color=MAROON, linewidth=2.2, linestyle=(0, (5, 3)))
    ax.text(1.55, 0.075, "allowed: 5%", color=MAROON, fontsize=18, ha="center", va="bottom")
    ax.set_xticks(range(3))
    ax.set_xticklabels([lab for _, lab in procs])
    ax.set_ylim(0, 1.0)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
    ax.set_ylabel("runs with a false alarm\n(lower is better)")
    ax.grid(axis="x", visible=False)
    save(fig, "false_alarms")


# ------------------------------------------------------------------ X3: audit accuracy
def audit_bars():
    g = next(g for g in load("x3_audit")["grid"] if g["n"] == 1_000_000 and g["eps"] == 1.0 and g["rate"] == 0.01)
    labels = ["ours: one yes/no bit\n(10% of users)", "1 − allowed cells\n(all users)",
              "sum of rule-breaking\ncells (all users)"]
    vals = [100 * g[k]["rmse"] for k in ("audit", "allowed", "violating")]
    fig, ax = plt.subplots(figsize=(10.5, 6.3))
    bars = ax.bar(range(3), vals, 0.6, color=[MAROON, BASE, BASE])
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.08, f"±{v:.2f}", ha="center", va="bottom", fontsize=20,
                color=INK, fontweight="bold")
    ax.set_xticks(range(3))
    ax.set_xticklabels(labels)
    ax.set_ylabel("error, percentage points\n(lower is better)")
    ax.set_ylim(0, max(vals) * 1.18)
    ax.grid(axis="x", visible=False)
    save(fig, "audit_bars")


# ------------------------------------------------------------------ X4: what gets found
def recall_lines():
    rows = load("x4_count_table")["rows"]
    eps = [1.0, 2.0, 4.0, 8.0]

    def get(scen, key):
        return [next(r for r in rows if r["scenario"] == scen and r["n"] == 1_000_000 and r["rate"] == 0.02
                     and r["eps"] == e)[key]["mean"] for e in eps]

    fig, ax = plt.subplots(figsize=(10.5, 6.3))
    dots(ax, eps, get("systematic", "ours_cell_recall"), MAROON, "ours: repeated errors")
    dots(ax, eps, get("systematic", "B5_cell_recall"), GOLD, "PrivateClean-style: repeated", marker="s")
    dots(ax, eps, get("random", "ours_cell_recall"), BASE, "ours: scattered typos", marker="D")
    ax.set_xscale("log", base=2)
    ax.set_xticks(eps)
    ax.set_xticklabels(["1", "2", "4", "8"])
    ax.set_ylim(-0.04, 1.06)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
    ax.set_xlabel("privacy budget ε")
    ax.set_ylabel("patterns found")
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.02), ncol=3, fontsize=16, handlelength=1.6,
              columnspacing=1.2)
    save(fig, "recall_lines")


# ------------------------------------------------------------------ X5: real data
def real_patterns():
    d = load("x5_real_data")
    series = [("Tax-drift", "(228, MS)", "Tax: outdated table\n(0.5% of users)", BLUE, "s", (2.75, 0.62, "right")),
              ("NYC311", "(10463, MANHATTAN)", "NYC 311:\nMarble Hill\n(0.06%)", MAROON, "o", (3.85, 0.21, "left")),
              ("Tax", "(907, OTHER)", "Tax: Alaska\n“AK-*” (0.1%)", GOLD, "D", (6.4, 0.22, "left"))]
    fig, ax = plt.subplots(figsize=(10.5, 6.3))
    for ds, cell, label, color, marker, (lx, ly, ha) in series:
        rows = [c for c in d["pattern_curves"] if c["dataset"] == ds and c["cell"] == cell]
        dots(ax, [c["eps"] for c in rows], [c["detect_rate"] for c in rows], color, None, marker)
        ax.text(lx, ly, label, color=color, fontsize=17, ha=ha, va="center", fontweight="bold")
    ax.axvspan(0.6, 2.5, color="#F3E9EE", zorder=0)
    ax.text(1.55, 0.18, "strong\nprivacy", color=MAROON, fontsize=17, ha="center", va="center")
    ax.set_xlim(0.6, 8.4)
    ax.set_ylim(-0.04, 1.06)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
    ax.set_xlabel("privacy budget ε")
    ax.set_ylabel("pattern found")
    save(fig, "real_patterns")


if __name__ == "__main__":
    floor_vs_n()
    floor_check()
    false_alarms()
    audit_bars()
    recall_lines()
    real_patterns()
