"""Draw the paper figures from results/*.json into paper/figures/.

Palette: the dataviz reference palette (categorical slots in fixed order, at most three per chart; a single blue
ramp for ordered quantities such as eps or n). Thin lines, >= 8px markers with a white ring, hairline grid.
"""
import json
import os

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import matplotlib.ticker  # noqa: E402
import numpy as np  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(os.path.dirname(HERE), "results")
OUT = os.path.join(os.path.dirname(os.path.dirname(HERE)), "paper", "figures")

CAT = ["#2a78d6", "#eb6834", "#1baf7a"]                       # blue, orange, aqua
RAMP4 = ["#6da7ec", "#2a78d6", "#1c5cab", "#0d366b"]          # blue 300 / 450 / 550 / 700
RAMP5 = ["#86b6ef", "#5598e7", "#2a78d6", "#1c5cab", "#104281"]
INK, INK2, MUTED, GRID, AXIS = "#0b0b0b", "#52514e", "#898781", "#e1e0d9", "#c3c2b7"
COL, FULL = 3.33, 7.0

plt.rcParams.update({
    "font.family": "sans-serif", "font.size": 8, "axes.titlesize": 8.5, "axes.labelsize": 8,
    "xtick.labelsize": 7.5, "ytick.labelsize": 7.5, "legend.fontsize": 7, "legend.frameon": False,
    "axes.edgecolor": AXIS, "axes.labelcolor": INK2, "xtick.color": MUTED, "ytick.color": MUTED,
    "text.color": INK, "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.6, "axes.axisbelow": True,
    "axes.spines.top": False, "axes.spines.right": False, "lines.linewidth": 1.4, "lines.markersize": 5,
    "savefig.bbox": "tight", "savefig.pad_inches": 0.02, "pdf.fonttype": 42,
})


def load(name):
    return json.load(open(os.path.join(RES, f"{name}.json")))


def dot(ax, x, y, color, marker="o", label=None, size=22, z=3):
    ax.scatter(x, y, s=size, color=color, marker=marker, edgecolor="white", linewidth=0.8, label=label, zorder=z)


def save(fig, name):
    os.makedirs(OUT, exist_ok=True)
    fig.savefig(os.path.join(OUT, f"{name}.pdf"))
    fig.savefig(os.path.join(OUT, f"{name}.png"), dpi=200)
    plt.close(fig)
    print("figure", name)


# ------------------------------------------------------------------------------------------- X1
def fig_x1():
    d = load("x1_null_calibration")
    fig, axes = plt.subplots(1, 2, figsize=(COL, 1.55), sharey=True)
    for ax, mech in zip(axes, ["GRR", "OUE"]):
        for color, m in zip(RAMP4[1:], [20_000, 200_000, 2_000_000]):
            rows = [r for r in d["analytic"] if r["mech"] == mech and r["m"] == m]
            ax.plot([r["eps"] for r in rows], [r["inflation"] for r in rows], color=color,
                    label=f"m = {m:,}".replace(",000,000", "M").replace(",000", "k"))
        ax.axhline(1, color=INK2, linewidth=0.8)
        ax.set_yscale("log")
        ax.set_yticks([1, 2, 5, 10, 20])
        ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:g}x"))
        ax.yaxis.set_minor_formatter(matplotlib.ticker.NullFormatter())
        ax.set_title(mech, color=INK)
        ax.set_xlabel(r"privacy budget $\varepsilon$")
        ax.set_xticks([0, 2, 4, 6, 8, 10])
    axes[0].set_ylabel("actual / nominal\nfalse-alarm rate")
    axes[1].legend(loc="upper left", handlelength=1.2)
    save(fig, "x1_inflation")


# ------------------------------------------------------------------------------------------- X2
def fig_x2():
    d = load("x2_detectability")
    fig, axes = plt.subplots(1, 2, figsize=(FULL, 2.3), gridspec_kw={"width_ratios": [1, 1.05]})
    ax = axes[0]
    grid = np.array([c["mult"] for c in d["curves"]["100000_1.0"]])
    for key, curve in d["curves"].items():
        ax.plot(grid, [c["power"] for c in curve], color=GRID, linewidth=1.0, zorder=1)
    ax.plot(grid, [c["power"] for c in d["curves"]["1000000_1.0"]], color=INK2, linewidth=1.2, zorder=2,
            label="theory")
    eps_list = sorted({p["eps"] for p in d["points"]})
    for color, eps in zip(RAMP4, eps_list):
        for marker, n in (("o", 100_000), ("s", 1_000_000)):
            pts = [p for p in d["points"] if p["eps"] == eps and p["n"] == n]
            dot(ax, [p["size"] / p["floor"] for p in pts], [p["detect_rate"] for p in pts], color, marker,
                label=fr"$\varepsilon$={eps:g}" if n == 100_000 else None, size=18)
    ax.axvline(1, color=AXIS, linewidth=0.8)
    ax.set_xlim(0, 3.2)
    ax.set_xlabel("pattern size / predicted floor")
    ax.set_ylabel("detection probability")
    ax.set_title("(a) Detection follows the predicted floor", loc="left", color=INK)
    h, lab = ax.get_legend_handles_labels()
    order = [i for i, l in enumerate(lab) if l.startswith("$")] + [lab.index("theory")]
    h, lab = [h[i] for i in order], [lab[i] for i in order]
    h[-1:-1] = [ax.scatter([], [], s=18, color=MUTED, marker="o"), ax.scatter([], [], s=18, color=MUTED, marker="s")]
    lab[-1:-1] = ["n = 100k", "n = 1M"]
    ax.legend(h, lab, loc="lower right", bbox_to_anchor=(1.0, 0.02), ncol=2, handletextpad=0.3,
              columnspacing=0.9)

    ax = axes[1]
    law = d["law"]
    for color, eps in zip(RAMP5, sorted({r["eps"] for r in law})):
        rows = [r for r in law if r["eps"] == eps]
        ax.plot([r["n"] for r in rows], [100 * r["floor_share"] for r in rows], color=color)
        ax.text(rows[-1]["n"] * 1.25, 100 * rows[-1]["floor_share"], fr"$\varepsilon$ = {eps:g}", color=INK2,
                fontsize=6.5, va="center", ha="left")
    x5 = load("x5_real_data")
    refs = {"NYC 311: Marble Hill": x5["pattern_costs"]["NYC311"][0]["share"],
            "Tax: Alaska format error": x5["pattern_costs"]["Tax"][0]["share"]}
    for (label, share), (dy, va) in zip(refs.items(), [(0.82, "top"), (1.18, "bottom")]):
        ax.axhline(100 * share, color=CAT[1], linewidth=0.9)
        ax.text(2.4e1, 100 * share * dy, label, color=INK2, fontsize=6.5, va=va, ha="left")
    ax.set_xscale("log")
    ax.set_xlim(2e1, 1.5e9)
    ax.set_xticks([1e4, 1e5, 1e6, 1e7, 1e8])
    ax.set_yscale("log")
    ax.set_xlabel("number of users n")
    ax.set_ylabel("smallest detectable pattern\n(% of users, 80% power)")
    ax.set_title(r"(b) The floor shrinks like $1/\sqrt{n}$", loc="left", color=INK)
    fig.tight_layout(w_pad=2.0)
    save(fig, "x2_detectability")


# ------------------------------------------------------------------------------------------- X3
def fig_x3():
    d = load("x3_audit")
    fig, axes = plt.subplots(1, 2, figsize=(COL, 2.35), sharey=True)
    names = {"audit": "audit bit (10% of users)", "allowed": "1 - allowed cells (all users)",
             "violating": "sum of violating cells (all users)"}
    for ax, n in zip(axes, [100_000, 1_000_000]):
        rows = [g for g in d["grid"] if g["n"] == n and g["rate"] == 0.01]
        eps = [g["eps"] for g in rows]
        for color, key in zip(CAT, ["audit", "allowed", "violating"]):
            ax.plot(eps, [100 * g["theory_sd"][key] for g in rows], color=color, linewidth=1.0, zorder=1)
            dot(ax, eps, [100 * g[key]["rmse"] for g in rows], color, label=names[key], size=16)
        ax.set_yscale("log")
        ax.set_xscale("log", base=2)
        ax.set_xticks([0.5, 1, 2, 4])
        ax.set_xticklabels(["0.5", "1", "2", "4"])
        ax.set_xlabel(r"$\varepsilon$")
        ax.set_title(f"n = {n:,}".replace(",000,000", " million").replace(",000", ",000"), color=INK)
    axes[0].set_ylabel("RMSE of violation rate\n(percentage points)")
    fig.tight_layout(rect=(0, 0.22, 1, 1))
    fig.legend(*axes[0].get_legend_handles_labels(), loc="lower center", bbox_to_anchor=(0.55, 0.0), ncol=1)
    save(fig, "x3_audit")


# ------------------------------------------------------------------------------------------- X5
def fig_x5():
    d = load("x5_real_data")
    fig, axes = plt.subplots(1, 2, figsize=(FULL, 2.45))
    ax = axes[0]
    series = [("NYC311", "(10463, MANHATTAN)", "NYC 311: Marble Hill"),
              ("Tax", "(907, OTHER)", "Tax: Alaska format error"),
              ("Tax-drift", "(228, MS)", "Tax-drift: outdated table")]
    for color, (ds, cell, label) in zip(CAT, series):
        rows = [c for c in d["pattern_curves"] if c["dataset"] == ds and c["cell"] == cell]
        eps = [c["eps"] for c in rows]
        ax.plot(eps, [c["theory"] for c in rows], color=color, linewidth=1.0, zorder=1)
        dot(ax, eps, [c["detect_rate"] for c in rows], color, label=label, size=18)
    ax.set_xlabel(r"privacy budget $\varepsilon$")
    ax.set_ylabel("detection probability")
    ax.set_title("(a) When each violation pattern becomes visible", loc="left", color=INK)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.3), ncol=3, handletextpad=0.2, columnspacing=1.0)
    ax = axes[1]
    for color, ds, label in [(CAT[0], "NYC311", "NYC 311 (0.065%)"), (CAT[1], "Tax", "Tax (0.30%)")]:
        rows = [r for r in d["rows"] if r["dataset"] == ds]
        eps = [r["eps"] for r in rows]
        ratio = [r["audit_width"] / r["true_rate"]["mean"] for r in rows]
        ax.plot(eps, ratio, color=color, linewidth=1.0, zorder=1)
        dot(ax, eps, ratio, color, label=label, size=18)
    ax.axhline(1, color=INK2, linewidth=0.8)
    ax.text(1.05, 0.93, "interval width = rate", color=INK2, fontsize=6.5, va="top")
    ax.set_yscale("log")
    ax.set_yticks([0.3, 0.5, 1, 2, 4, 6])
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:g}"))
    ax.yaxis.set_minor_formatter(matplotlib.ticker.NullFormatter())
    ax.set_xlabel(r"privacy budget $\varepsilon$")
    ax.set_ylabel("audit 95% interval width\n/ true violation rate")
    ax.set_title("(b) When the violation rate becomes measurable", loc="left", color=INK)
    ax.legend(loc="upper right", title="true violation rate", title_fontsize=6.5)
    fig.tight_layout(w_pad=2.0)
    save(fig, "x5_real")


if __name__ == "__main__":
    fig_x1()
    fig_x2()
    fig_x3()
    fig_x5()
