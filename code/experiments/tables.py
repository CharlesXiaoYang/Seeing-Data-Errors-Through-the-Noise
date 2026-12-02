"""Write the paper's LaTeX tables from results/*.json into paper/tables/."""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(os.path.dirname(HERE), "results")
OUT = os.path.join(os.path.dirname(os.path.dirname(HERE)), "paper", "tables")


def load(name):
    return json.load(open(os.path.join(RES, f"{name}.json")))


def write(name, lines):
    os.makedirs(OUT, exist_ok=True)
    with open(os.path.join(OUT, f"{name}.tex"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    print("table", name)


def bold_min(values, fmt):
    best = min(values)
    return [rf"\textbf{{{fmt(v)}}}" if v == best else fmt(v) for v in values]


# ------------------------------------------------------------------------------------------- X1
def table_x1():
    d = load("x1_null_calibration")
    procs = ["3sigma (normal)", "Bonferroni (normal)", "Bonferroni (exact)", "BH (exact)", "BY (exact)"]
    names = {"3sigma (normal)": r"$3\sigma$ rule (normal)", "Bonferroni (normal)": "Bonferroni (normal)",
             "Bonferroni (exact)": "Bonferroni (exact)", "BH (exact)": "BH (exact)", "BY (exact)": "BY (exact)"}
    eps = [1.0, 4.0, 8.0]
    cols = [(mech, e) for mech in ("GRR", "OUE") for e in eps]
    lines = [r"\begin{tabular}{@{}l" + "r" * len(cols) + "@{}}", r"\toprule",
             r" & \multicolumn{3}{c}{GRR} & \multicolumn{3}{c@{}}{OUE} \\",
             r"\cmidrule(lr){2-4}\cmidrule(l){5-7}",
             "Procedure & " + " & ".join(rf"$\varepsilon{{=}}{e:g}$" for _, e in cols) + r" \\", r"\midrule"]
    for m in (20_000, 200_000):
        lines.append(rf"\multicolumn{{7}}{{@{{}}l}}{{\emph{{$m$ = {m:,} reporting users}}}} \\")
        for p in procs:
            vals = []
            for mech, e in cols:
                r = next(r for r in d["simulated"] if r["m"] == m and r["mech"] == mech and r["eps"] == e
                         and r["procedure"] == p)
                v = r["fwer"]
                vals.append(rf"\textbf{{{v:.3f}}}" if v > 0.05 + 2 * r["fwer_se"] else f"{v:.3f}")
            lines.append(rf"\quad {names[p]} & " + " & ".join(vals) + r" \\")
    lines += [r"\bottomrule", r"\end{tabular}"]
    write("x1_fwer", lines)


# ------------------------------------------------------------------------------------------- X4
SCEN = {"systematic": "Systematic", "random": "Scattered", "mixed": "Mixed", "x_default": "Default $x$",
        "rule_drift": "Outdated rule"}
METHODS = ["ours", "oracle", "B1", "B2", "B3", "B4", "B5"]


def table_x4(n=1_000_000, rate=0.02, eps_list=(1.0, 4.0, 8.0)):
    d = load("x4_count_table")
    head = ["Errors", r"$\varepsilon$", "Ours", "Oracle", "B1", "B2", "B3", "B4", "B5", "cell", "row", "injected",
            "FDP"]
    lines = [r"\begin{tabular}{@{}ll" + "r" * 7 + "rrrr@{}}", r"\toprule",
             r" & & \multicolumn{7}{c}{Count-table error, $L_1 \times 100$} & \multicolumn{4}{c@{}}{Ours: detection} \\",
             r"\cmidrule(lr){3-9}\cmidrule(l){10-13}",
             r" & & & & & & & & & \multicolumn{3}{c}{recall} & \\",
             " & ".join(head) + r" \\", r"\midrule"]
    for s in SCEN:
        for i, e in enumerate(eps_list):
            r = next(r for r in d["rows"] if r["scenario"] == s and r["n"] == n and r["rate"] == rate
                     and r["eps"] == e)
            l1 = [100 * r[f"{m}_l1"]["mean"] for m in METHODS]
            cells = [l1[0], l1[1]] + l1[2:]
            vals = bold_min([round(v, 1) for v in cells[:1] + cells[2:]], lambda v: f"{v:.1f}")
            vals = vals[:1] + [f"{cells[1]:.1f}"] + vals[1:]
            injected = r.get("planted_recall", r.get("planted_row_found"))
            det = [f'{r["ours_cell_recall"]["mean"]:.2f}', f'{r["ours_row_recall"]["mean"]:.2f}',
                   f'{injected["mean"]:.2f}' if injected else "--", f'{r["ours_cell_fdp"]["mean"]:.3f}']
            label = SCEN[s] if i == 0 else ""
            lines.append(f"{label} & {e:g} & " + " & ".join(vals + det) + r" \\")
        if s != list(SCEN)[-1]:
            lines.append(r"\addlinespace[2pt]")
    lines += [r"\bottomrule", r"\end{tabular}"]
    write("x4_count_table", lines)


# ------------------------------------------------------------------------------------------- X5
def table_x5_patterns():
    d = load("x5_real_data")
    what = {("NYC311", "(10463, MANHATTAN)"): ("NYC 311", "(10463, Manhattan)", "Marble Hill: legal exception"),
            ("NYC311", "(11237, OTHER)"): ("NYC 311", "(11237, Unspecified)", "placeholder borough"),
            ("Tax", "(907, OTHER)"): ("Tax", "(907, AK-*)", "Alaska format error"),
            ("Tax", "(401, NJ)"): ("Tax", "(401, NJ)", "largest scattered error"),
            ("Tax-drift", "(228, MS)"): ("Tax-drift", "(228, MS)", "rule outdated")}
    lines = [r"\begin{tabular}{@{}llrrrr@{}}", r"\toprule",
             r"Pattern & What it is & Users & Share & $\varepsilon$ needed & $n$ at $\varepsilon{=}1$ \\",
             r"\midrule"]
    for (ds, cell), (dname, label, desc) in what.items():
        r = next(r for r in d["pattern_costs"][ds] if r["cell"] == cell)
        eps = "never" if r["eps_needed"] == float("inf") else f'{r["eps_needed"]:g}'
        if r["eps_needed"] > 12:
            eps = r"$>12$"
        nn = r["n_needed_at_eps1"]
        nn = r"$\ge 10^{11}$" if nn is None or nn >= 1e11 else rf"${nn / 10 ** int(f'{nn:e}'.split('e')[1]):.1f}\times 10^{{{int(f'{nn:e}'.split('e')[1])}}}$"
        lines.append(rf"{dname} {label} & {desc} & {r['users']:,} & {100 * r['share']:.3f}\% & {eps} & {nn} \\")
    lines += [r"\bottomrule", r"\end{tabular}"]
    write("x5_patterns", lines)


def table_x5_counts(eps_list=(2.0, 4.0, 6.0, 8.0)):
    d = load("x5_real_data")
    lines = [r"\begin{tabular}{@{}lr" + "r" * 7 + "@{}}", r"\toprule",
             r"Data & $\varepsilon$ & Ours & Oracle & B1 & B2 & B3 & B4 & B5 \\", r"\midrule"]
    for ds, name in (("NYC311", "NYC 311"), ("Tax", "Tax")):
        for i, e in enumerate(eps_list):
            r = next(r for r in d["rows"] if r["dataset"] == ds and r["eps"] == e)
            l1 = [100 * r[f"{m}_l1"]["mean"] for m in METHODS]
            vals = bold_min([round(v, 1) for v in l1[:1] + l1[2:]], lambda v: f"{v:.1f}")
            vals = vals[:1] + [f"{l1[1]:.1f}"] + vals[1:]
            lines.append(f"{name if i == 0 else ''} & {e:g} & " + " & ".join(vals) + r" \\")
        if ds == "NYC311":
            lines.append(r"\addlinespace[2pt]")
    lines += [r"\bottomrule", r"\end{tabular}"]
    write("x5_counts", lines)


if __name__ == "__main__":
    table_x1()
    table_x4()
    table_x5_patterns()
    table_x5_counts()
