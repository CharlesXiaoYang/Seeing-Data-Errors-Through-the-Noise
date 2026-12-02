"""Reproduce everything: data, tests, experiments X1-X5, and the paper figures and tables.

    python run_all.py            # all steps
    python run_all.py figures    # only redraw figures and tables from saved results
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable
EXPERIMENTS = ["x1_null_calibration", "x2_detectability", "x3_audit", "x4_count_table", "x4_fdr_check",
               "x5_real_data"]


def run(args, cwd=HERE):
    print(">>", " ".join(args), flush=True)
    subprocess.run([PY, *args], cwd=cwd, check=True)


def main(steps):
    if "data" in steps:
        run(["scripts/fetch_data.py"])
    if "tests" in steps:
        run(["-m", "pytest", "tests", "-q"])
    if "experiments" in steps:
        for x in EXPERIMENTS:
            run([f"{x}.py"], cwd=os.path.join(HERE, "experiments"))
    if "figures" in steps:
        run(["figures.py"], cwd=os.path.join(HERE, "experiments"))
        run(["tables.py"], cwd=os.path.join(HERE, "experiments"))


if __name__ == "__main__":
    main(sys.argv[1:] or ["data", "tests", "experiments", "figures"])
