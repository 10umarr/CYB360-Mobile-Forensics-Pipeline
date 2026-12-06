#!/usr/bin/env python3
"""Collect the lab results into tables for the write-ups and the final presentation.
Run from ~/cases. Reads custody_log.csv, repeat_*.csv, out/ and gt_search_*.csv (if present)."""
import csv, glob, pathlib
from datetime import datetime


def ts(s):
    return datetime.fromisoformat(s.replace("Z", "+00:00"))


def main():
    log = list(csv.DictReader(open("custody_log.csv", encoding="utf-8")))
    runs = {}
    for r in log:
        if r["run_id"] != "MANUAL":
            runs.setdefault(r["run_id"], []).append(r)
    md = ["# Lab results summary", ""]
    # ---- runs table
    rows = []
    for rid, lines in runs.items():
        step = {l["step"]: l for l in lines}
        start, end = step.get("start"), step.get("end")
        dur = (ts(end["timestamp_utc"]) - ts(start["timestamp_utc"])).total_seconds() / 60 if start and end else None
        info = dict(kv.split("=", 1) for kv in start["detail"].split() if "=" in kv) if start else {}
        before, after = step.get("hash_before", {}).get("sha256", ""), step.get("hash_after", {}).get("sha256", "")
        folder = pathlib.Path("out") / rid
        tsv = len(list(folder.rglob("*.tsv"))) if folder.exists() else 0
        html = "yes" if folder.exists() and any(folder.rglob("index.html")) else "no"
        rows.append([rid, info.get("tool", ""), info.get("version", ""), start["timestamp_utc"] if start else "",
                     f"{dur:.1f}" if dur is not None else "", step.get("tool_finished", {}).get("detail", ""),
                     "yes" if before and before == after else "no", step.get("integrity_check", {}).get("detail", ""),
                     len(lines), tsv, html])
    head = ["run_id", "tool", "version", "start_utc", "minutes", "exit", "hash_same", "integrity", "log_lines", "tsv_tables", "html_report"]
    with open("runs_table.csv", "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows([head] + rows)
    md += ["## Runs", "", "| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    md += ["| " + " | ".join(str(x) for x in r) + " |" for r in rows]
    ok = sum(1 for r in rows if r[7] == "MATCH")
    md += ["", f"Runs: {len(rows)}; integrity MATCH: {ok}; exit_code=0: {sum(1 for r in rows if r[5] == 'exit_code=0')}", ""]
    # ---- evidence hash consistency
    md += ["## Evidence hash consistency", ""]
    for name in ("pixel3.zip", "13-3-1.tar"):
        vals = {l["sha256"] for l in log if l["sha256"] and l["detail"].endswith(name)}
        md.append(f"- {name}: {len(vals)} distinct SHA-256 value(s) across the log " + ("(consistent)" if len(vals) == 1 else "(CHECK)"))
    # ---- manual events
    md += ["", "## Manual custody events", "", "| time_utc | step | file | sha256 (first 12) |", "|---|---|---|---|"]
    for l in log:
        if l["run_id"] == "MANUAL":
            md.append(f"| {l['timestamp_utc']} | {l['step']} | {l['detail']} | {l['sha256'][:12]} |")
    # ---- repeatability
    md += ["", "## Repeatability (three runs per image)", ""]
    for p in sorted(glob.glob("repeat_*.csv")):
        rr = list(csv.DictReader(open(p, encoding="utf-8")))
        same = sum(1 for x in rr if x["identical"] == "yes")
        md.append(f"- {p}: {same} of {len(rr)} artefact tables identical ({100 * same / len(rr):.1f}%)" if rr else f"- {p}: empty")
    # ---- outputs
    md += ["", "## Outputs", ""]
    if pathlib.Path("output_hashes.txt").exists():
        md.append(f"- Report files hashed (output_hashes.txt): {sum(1 for _ in open('output_hashes.txt', encoding='utf-8', errors='replace'))}")
    md.append(f"- Custody-log lines (without header): {len(log)}")
    # ---- ground-truth pre-screen
    gs = sorted(p for p in glob.glob("gt_search_*.csv") if p != "gt_search_terms.csv")
    if gs:
        md += ["", "## Ground-truth text pre-screen (helper, not final coding)", ""]
        for p in gs:
            rr = list(csv.DictReader(open(p, encoding="utf-8")))
            c = {k: sum(1 for x in rr if x["result"] == k) for k in ("FOUND", "NOT FOUND", "MANUAL CHECK")}
            md.append(f"- {p}: FOUND {c['FOUND']}, NOT FOUND {c['NOT FOUND']}, MANUAL CHECK {c['MANUAL CHECK']} (of {len(rr)})")
    open("presentation_results.md", "w", encoding="utf-8").write("\n".join(md) + "\n")
    print(f"{len(rows)} runs summarised; {ok} MATCH")
    print("Saved: presentation_results.md and runs_table.csv")


if __name__ == "__main__":
    main()
