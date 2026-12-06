#!/usr/bin/env python3
"""Compare the TSV exports of three runs to measure repeatability."""
import csv, pathlib, sys


def load(run_dir):
    tables = {}
    for p in pathlib.Path(run_dir).rglob("*.tsv"):
        rows = p.read_text(encoding="utf-8", errors="replace").splitlines()
        tables[p.name] = sorted(rows)
    return tables


def main():
    if len(sys.argv) != 4:
        sys.exit("Usage: python3 compare_runs.py RUN1_DIR RUN2_DIR RUN3_DIR")
    runs = [load(d) for d in sys.argv[1:]]
    names = sorted(set().union(*runs))
    same = 0
    with open("repeatability.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["tsv_file", "rows_run1", "rows_run2", "rows_run3", "identical"])
        for n in names:
            versions = [r.get(n) for r in runs]
            ok = all(v is not None for v in versions) and versions[0] == versions[1] == versions[2]
            same += ok
            w.writerow([n] + [len(v) if v is not None else "missing" for v in versions] + ["yes" if ok else "no"])
    print(f"{same} of {len(names)} artefact tables identical across three runs")
    print("Details saved to repeatability.csv")


if __name__ == "__main__":
    main()
