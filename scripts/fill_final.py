#!/usr/bin/env python3
"""
fill_final.py  -  CYB360 lab helper for Part J (results workbook)
Fills Mobile_Forensics_Lab_Results_FINAL.xlsx from ~/cases, so nothing has to be typed by hand.

ONE-TIME SET-UP: python3-openpyxl is already installed if fill_workbook.py worked.

HOW TO RUN (inside Kali, from ~/cases, with the SYSTEM Python):
    cd ~/cases
    /usr/bin/python3 fill_final.py Mobile_Forensics_Lab_Results_FINAL.xlsx

WHEN: after the pre-screen (Steps 25-26), again after coding (Step 27), and last of all
      after `logevent workbook_updated ...` so the full custody log is pasted.

READS (never changes): custody_log.csv, repeat_*.csv, gt_search_A10.csv, gt_search_I13.csv,
      out/<run ID>/, output_hashes.txt, images/image_md5.txt, the evidence files (sizes only),
      evidence_package.zip (encryption check only) and CYB360_Lab_Data_Template.xlsx
      (sheet 1 Tools for the versions; sheet Coding for the agreed codes).
WRITES: the FINAL workbook (previous version kept as <name>.bak.xlsx) and, once the pre-screen
      exists, three helper columns (J-L) in the template's Coding sheet. Close both workbooks
      in Excel/LibreOffice before running.
"""

import argparse
import csv
import glob
import re
import shutil
import subprocess
import sys
import zipfile
from copy import copy
from datetime import datetime, timezone
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.workbook.properties import CalcProperties
except ImportError:
    sys.exit("openpyxl is missing: sudo apt install -y python3-openpyxl, then use /usr/bin/python3")

# ----------------------------------------------------------------------------------
# ANSWER THESE (they cannot be read from the files).
# ----------------------------------------------------------------------------------
ANDROID_DOWNLOAD_CORRUPTED = None   # True or False: was YOUR first Android_10.zip download corrupted
                                    # (18 GB, wrong MD5)? None = leave the row as "Pending".
BACKUP_LOCATION = "Google Drive, team folder"
EXTRA_DEVIATIONS = [   # findings made while coding: (what happened, effect, how it was handled)
    ("Answer-key error: A10-CALL-08 (+1 575-586-3247) was given the time of the row above (10:37 EST); "
     "Hickman's PDF (p. 23) gives no time for this call",
     "The time of this item cannot be checked",
     "Checked against the PDF; coded on number, call type and date. Report shows 2020-02-12 19:52 EST "
     "(2020-02-13 00:52 UTC)"),
    ("The Android extraction used (Non-Cellebrite Pixel 3.zip) holds no data for the phone's second user: "
     "its file list has only data/user/0",
     "The four User 2 items (A10-WEB-05 to A10-WEB-08) cannot be recovered from this file by any tool",
     "Coded Missed as the method requires; reported as an extraction limitation, not a tool error, "
     "with the Android rate also given out of 44"),
    ("Coder B coded from his own Run 1 reports of the same evidence (ALEAPP 11da4824, iLEAPP 5d284643), "
     "not from the main dataset's reports",
     "Some of the 27 first-pass disagreements (69 of 96 agreed, 71.9%; Cohen's kappa 0.49) may reflect "
     "tool-version differences rather than judgement",
     "Disagreements settled by discussion; evidence cited by Coder B was checked in the main dataset's "
     "reports before an agreed code was set"),
]
TEMPLATE = "CYB360_Lab_Data_Template.xlsx"   # the coding workbook, in ~/cases
GUIDE_COMMITS = {"ALEAPP": "b803da7f", "iLEAPP": "59460551"}   # commits printed in the lab guide
# ----------------------------------------------------------------------------------

PUBLISHED = {  # published reference values (Digital Corpora list 2020; Hickman image-creation PDF)
    "images/Android_10.zip": {"md5": "32ba185a08b7c6abf1dab9a06e939cae"},
    "images/ios_13_3_1.zip": {"md5": "6641ce1395d392661921cb0ca321e4b7",
                              "sha": "f194e8bbfb950a5a31d5308e8131a14ec602f12d6a3d9f2841d15f47d34b2643"},
    "evidence/ios13/13-3-1.tar": {"md5": "0806f1105231f12108838de2c3142600",
                                  "sha": "14852c9b0bda8f1a1efdb014a10aab0266cfdac2deec2629b2faa88154e3a6f5"},
}
CATEGORY = {"SMS": "SMS", "CALL": "Call log", "WEB": "Web & search", "WA": "WhatsApp",
            "LOC": "Location", "DEV": "Device & connections", "DEL": "Deleted & uninstalled"}
CODES = ["Recovered", "Partial", "Missed", "Misreported"]
YELLOW, GREEN = "FFF2CC", "E2EFDA"
DT = "yyyy-mm-dd hh:mm:ss"
notes, done = [], []


def warn(msg):
    notes.append(msg)


def put(ws, ref, value, number_format=None):
    """Write a cell; a yellow 'still to fill' cell turns green once filled."""
    cell = ws[ref]
    cell.value = value
    if number_format:
        cell.number_format = number_format
    if value not in (None, "") and cell.fill.fill_type and cell.fill.fgColor.rgb[-6:] == YELLOW:
        cell.fill = PatternFill("solid", fgColor=GREEN)


def ts(text):
    """Custody-log time -> naive UTC datetime for Excel."""
    t = datetime.fromisoformat(text.strip().replace("Z", "+00:00"))
    return t.astimezone(timezone.utc).replace(tzinfo=None) if t.tzinfo else t


def read_csv(path):
    with open(path, newline="", encoding="utf-8", errors="replace") as fh:
        return [r for r in csv.reader(fh) if any(c.strip() for c in r)]


def as_number(v):
    return int(v) if re.fullmatch(r"-?\d+", v.strip()) else v.strip()


def sh(cmd):
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        return r.stdout.strip() if r.returncode == 0 else ""
    except (OSError, subprocess.SubprocessError):
        return ""


# ---------------------------------------------------------------- collect
def load_log(cases):
    rows = read_csv(cases / "custody_log.csv")
    out = []
    for r in rows[1:]:
        if len(r) > 6:
            r = r[:4] + [",".join(r[4:-1]), r[-1]]
        out.append((r + [""] * 6)[:6])
    return rows[0], out


def collect_runs(log):
    order = []
    for row in log:
        if row[1] != "MANUAL" and row[1] not in order:
            order.append(row[1])
    runs = {}
    for rid in order:
        mine = [r for r in log if r[1] == rid]
        starts = [i for i, r in enumerate(mine) if r[3] == "start"]
        last = mine[starts[-1]:] if starts else mine          # the last attempt of this run ID
        step = {r[3]: r for r in last}
        m = re.search(r"version=(\S+)", step.get("start", [""] * 6)[4])
        runs[rid] = {"lines": len(mine), "attempts": len(starts), "step": step,
                     "logged_version": m.group(1) if m else ""}
    return runs


def template_values(path):
    info = {"tools": {}, "md5": {}, "size": {}, "codes": [], "enc": ""}
    if not path.exists():
        warn(f"{path.name} not found: versions and coding counts were not filled.")
        return info
    wb = openpyxl.load_workbook(path, data_only=True)
    t = wb["1 Tools"]
    for r in range(5, 19):
        if t.cell(r, 1).value:
            info["tools"][str(t.cell(r, 1).value)] = t.cell(r, 2).value
    img = wb["2 Images"]
    for r in range(6, 10):
        name = img.cell(r, 1).value
        if name:
            info["md5"][name], info["size"][name] = img.cell(r, 7).value, img.cell(r, 4).value
    info["enc"] = wb["6 Outputs"]["B11"].value or ""
    c = wb["Coding"]
    for r in range(5, 401):
        iid = c.cell(r, 1).value
        if iid:
            info["codes"].append({"id": iid, "a": c.cell(r, 5).value, "b": c.cell(r, 6).value,
                                  "agreed": c.cell(r, 7).value})
    return info


def tool_value(info, label_start):
    for k, v in info["tools"].items():
        if k.lower().startswith(label_start.lower()):
            return v
    return None


def encrypted(path):
    if not path.is_file():
        return ""
    if path.suffix.lower() == ".zip":
        try:
            with zipfile.ZipFile(path) as z:
                files = [i for i in z.infolist() if not i.is_dir()]
                return "Yes" if files and all(i.flag_bits & 1 for i in files) else "No"
        except zipfile.BadZipFile:
            return ""
    return ""


# ---------------------------------------------------------------- write
def fill_runs(wb, cases, runs, installed):
    ws = wb["Runs"]
    ids = list(runs)[:6]
    if len(runs) != 6:
        warn(f"The custody log has {len(runs)} run IDs (expected 6): {', '.join(runs)}.")
    for i, rid in enumerate(ids):
        r = 2 + i
        run, step = runs[rid], runs[rid]["step"]
        android = rid.upper().startswith("A10")
        tool = "ALEAPP" if android else "iLEAPP"
        out = cases / "out" / rid
        pages = sorted(out.glob("*/index.html")) if out.is_dir() else []
        report = pages[-1].parent if pages else None
        tsv = sum(1 for _ in out.rglob("*.tsv")) if out.is_dir() else None
        before, after = step.get("hash_before", [""] * 6)[5], step.get("hash_after", [""] * 6)[5]
        exit_code = step.get("tool_finished", [""] * 6)[4].replace("exit_code=", "")
        integrity = step.get("integrity_check", [""] * 6)[4]
        put(ws, f"A{r}", rid)
        put(ws, f"B{r}", "Android 10" if android else "iOS 13.3.1")
        put(ws, f"C{r}", tool)
        if tsv is not None:
            put(ws, f"D{r}", tsv)
        if "tool_finished" in step:
            put(ws, f"E{r}", ts(step["tool_finished"][0]), DT)
        if "integrity_check" in step:
            put(ws, f"F{r}", ts(step["integrity_check"][0]), DT)
        put(ws, f"G{r}", int(exit_code) if exit_code.lstrip("-").isdigit() else exit_code)
        put(ws, f"H{r}", "MATCH" if integrity == "MATCH" else integrity)
        put(ws, f"I{r}", run["lines"])
        put(ws, f"J{r}", f"out/{rid}")
        if "start" in step:
            put(ws, f"K{r}", ts(step["start"][0]), DT)
        put(ws, f"M{r}", installed.get(tool) or run["logged_version"])
        put(ws, f"N{r}", "Yes" if before and before == after else "No")
        if report:
            put(ws, f"O{r}", str(report.relative_to(cases)))
        text = []
        if rid.upper().endswith("R1"):
            text.append("Run 1 also served as the pilot")
        real = installed.get(tool)
        if real and run["logged_version"] and not real.startswith(run["logged_version"]) \
                and not run["logged_version"].startswith(real):
            text.append(f"Start line says version={run['logged_version']} (guide command used unchanged); "
                        f"installed {tool} is {real} (git); correction note in the custody log")
        if run["attempts"] > 1:
            text.append(f"Started {run['attempts']} times; values are from the last attempt")
        put(ws, f"P{r}", "; ".join(text) or None)
    for r in range(2 + len(ids), 8):
        warn(f"Runs row {r} has no run in the custody log.")
    done.append(f"Runs: {len(ids)} runs (times, exit codes, hashes, report folders, TSV counts)")
    return ids


def fill_evidence(wb, cases, log, info, runs):
    ws = wb["Evidence Hashes"]
    md5_file = {}
    f = cases / "images" / "image_md5.txt"
    if f.exists():
        for line in f.read_text(errors="replace").splitlines():
            m = re.match(r"^([0-9a-fA-F]{32})\s+\*?(.+)$", line.strip())
            if m:
                md5_file[m.group(2).strip().lstrip("./")] = m.group(1).lower()
    rows = {ws.cell(r, 1).value: r for r in range(2, 8) if ws.cell(r, 1).value}
    for name in ("images/Android_10.zip", "images/ios_13_3_1.zip",
                 "evidence/android10/pixel3.zip", "evidence/ios13/13-3-1.tar"):
        r = rows.get(name)
        if not r:
            warn(f"Evidence Hashes: no row for {name}.")
            continue
        path = cases / name
        size = path.stat().st_size if path.is_file() else info["size"].get(name)
        md5 = md5_file.get(name) or info["md5"].get(name)
        hits = [x for x in log if x[1] == "MANUAL" and x[3] in ("acquired", "extracted")
                and x[4].strip().lstrip("./") == name]
        sha = hits[-1][5] if hits else ""
        when = ts(hits[-1][0]).strftime("%Y-%m-%d %H:%M:%S") if hits else ""
        pub = PUBLISHED.get(name, {})
        if size:
            put(ws, f"B{r}", int(size))
        if md5:
            put(ws, f"C{r}", md5)
        if sha:
            put(ws, f"D{r}", sha)
        if when:
            put(ws, f"G{r}", when)
        else:
            warn(f"{name} has no acquired/extracted line in the custody log.")
        checks = []
        if pub.get("md5") and md5:
            checks.append("MD5 matches published" if md5 == pub["md5"] else "MD5 DOES NOT MATCH")
        if pub.get("sha") and sha:
            checks.append("SHA-256 matches published" if sha == pub["sha"] else "SHA-256 DOES NOT MATCH")
        base = Path(name).name
        same = [rid for rid, run in runs.items()
                if run["step"].get("hash_before", [""] * 6)[4] == base]
        if same and sha:
            ok = all(runs[x]["step"].get("hash_before", [""] * 6)[5] == sha ==
                     runs[x]["step"].get("hash_after", [""] * 6)[5] for x in same)
            checks.append(f"all {len(same)} runs match" if ok else "A RUN HASH DIFFERS")
        if checks:
            put(ws, f"E{r}", "; ".join(checks))
        if name.startswith("evidence/"):
            put(ws, f"H{r}", "Size from stat; " + ("no published hash, so the SHA-256 at extraction is the baseline"
                                                   if "pixel3" in name else
                                                   "MD5 and SHA-256 published in the Hickman PDF; "
                                                   "extraction logged at the time"))
    for step_name, label in (("outputs_hashed", "output_hashes.txt"), ("backup", None)):
        hits = [x for x in log if x[1] == "MANUAL" and x[3] == step_name]
        if not hits:
            continue
        name = label or Path(hits[-1][4]).name
        r = rows.get(label) if label else 7
        if not r:
            continue
        put(ws, f"A{r}", name)
        put(ws, f"D{r}", hits[-1][5])
        put(ws, f"G{r}", ts(hits[-1][0]).strftime("%Y-%m-%d %H:%M:%S"))
    done.append("Evidence Hashes: sizes, MD5, SHA-256 and custody times")


def fill_repeat(wb, cases, runs, log):
    rep = wb["Repeatability"]
    lines = {}
    for prefix, row, sheet in (("A10", 2, "Repeat A10 detail"), ("I13", 3, "Repeat I13 detail")):
        files = sorted(glob.glob(str(cases / f"repeat_{prefix}_*.csv")))
        if not files:
            warn(f"No repeat_{prefix}_*.csv in {cases}.")
            continue
        rows = read_csv(files[0])
        header, data = rows[0], rows[1:]
        same = sum(1 for x in data if len(x) > 4 and x[4].strip().lower() == "yes")
        put(rep, f"C{row}", same)
        put(rep, f"D{row}", len(data))
        put(rep, f"F{row}", Path(files[0]).name)
        put(rep, f"H{row}", f"{same} of {len(data)} artefact tables identical across three runs")
        mine = [rid for rid in runs if rid.upper().startswith(prefix)]
        base = [x[5] for x in log if x[3] == "extracted" and x[4].endswith(
            "pixel3.zip" if prefix == "A10" else "13-3-1.tar")]
        ok = sum(1 for rid in mine if base and runs[rid]["step"].get("hash_before", [""] * 6)[5] == base[-1]
                 == runs[rid]["step"].get("hash_after", [""] * 6)[5])
        put(rep, f"G{row}", f"{ok} of {len(mine)}")
        ws = wb[sheet]
        for r in range(1, 1001):
            for c in range(1, 6):
                ws.cell(r, c).value = None
        for c, v in enumerate(header[:5], start=1):
            ws.cell(1, c).value = v
        for i, x in enumerate(data[:999], start=2):
            for c, v in enumerate(x[:5], start=1):
                ws.cell(i, c).value = as_number(v)
        lines[prefix] = len(data)
        done.append(f"{sheet}: pasted {Path(files[0]).name} ({same} of {len(data)} identical)")
    if lines:
        put(wb["Presentation Numbers"], "B7", f"{lines.get('A10', '?')} (Android) · {lines.get('I13', '?')} (iOS)")


def fill_custody(wb, header, log):
    ws = wb["Custody Log (full)"]
    for r in range(2, 2001):
        for c in range(1, 7):
            ws.cell(r, c).value = None
    for i, row in enumerate(log[:1999], start=2):
        for c, v in enumerate(row, start=1):
            ws.cell(i, c).value = v
    done.append(f"Custody Log (full): pasted all {len(log)} lines")

    ex = wb["Custody Excerpts"]
    keep = [r for r in log if (r[1] == "MANUAL" and r[3] in ("acquired", "extracted", "note", "outputs_hashed",
                                                                "backup"))
            or r[3] in ("tool_finished", "hash_after", "integrity_check", "end")]
    keep.sort(key=lambda r: ts(r[0]))
    band, plain = [copy(ex.cell(2, c)._style) for c in range(1, 7)], [copy(ex.cell(3, c)._style) for c in range(1, 7)]
    for r in range(2, 80):
        for c in range(1, 7):
            ex.cell(r, c).value = None
            ex.cell(r, c)._style = copy(plain[c - 1])
    for i, row in enumerate(keep, start=2):
        for c, v in enumerate(row, start=1):
            cell = ex.cell(i, c)
            cell._style = copy((band if i % 2 == 0 else plain)[c - 1])
            if c == 1:
                cell.value, cell.number_format = ts(v), DT
            else:
                cell.value = v
    done.append(f"Custody Excerpts: rebuilt with {len(keep)} lines")


def fill_summary(wb, cases, header, log, runs, info, installed):
    ws = wb["Lab Summary"]
    pages = sum(1 for rid in runs if any((cases / "out" / rid).glob("*/index.html")))
    if pages:
        put(ws, "B2", pages)
    oh = cases / "output_hashes.txt"
    if oh.exists():
        with open(oh, encoding="utf-8", errors="replace") as fh:
            put(ws, "B6", sum(1 for line in fh if line.strip()))
    backup_at = next((i for i, r in enumerate(log) if r[1] == "MANUAL" and r[3] == "backup"), None)
    if backup_at is not None:
        put(ws, "B7", backup_at + 1)
    put(ws, "B8", sum(1 for r in log if r[3] == "integrity_check" and r[4].startswith("MISMATCH")))
    if str(tool_value(info, "Network disabled")).lower() == "yes":
        put(ws, "B9", "Offline")
        put(ws, "C9", "nmcli networking reported disabled before the runs (lab workbook sheet 1)")
        put(ws, "B27", "Offline (nmcli networking: disabled)")
    put(ws, "B10", "Full custody log")
    put(ws, "C10", "Complete log in sheet Custody Log (full); Appendix A.")
    tsk = tool_value(info, "The Sleuth Kit")
    put(ws, "B12", f"The Sleuth Kit {tsk or '?'}; ALEAPP {installed.get('ALEAPP', '?')}; "
                   f"iLEAPP {installed.get('iLEAPP', '?')}")
    put(ws, "C12", "Lab workbook sheet 1 (git rev-parse, mmls -V); the Android start lines carry the "
                   "guide's example version (see Deviations)")
    kali = tool_value(info, "Kali")
    if kali:
        put(ws, "B13", kali)
    op = next((r[2] for r in log if r[2]), "")
    if op:
        put(ws, "B14", op)
    days = sorted({ts(r[0]).strftime("%Y-%m-%d") for r in log})
    if days:
        put(ws, "B15", days[0] if len(days) == 1 else f"{days[0]} to {days[-1]}")
    put(ws, "B22", len(log) + 1)
    backups = [r for r in log if r[1] == "MANUAL" and r[3] == "backup"]
    enc = encrypted(cases / backups[-1][4]) if backups else ""
    enc = enc or (info["enc"] if info["enc"] in ("Yes", "No") else "")
    if enc:
        put(ws, "B23", enc)
    done.append("Lab Summary: versions, operator, dates, line counts, backup encryption")
    return enc, backups


def fill_deviations(wb, runs, installed, enc, backups):
    ws = wb["Deviations and Limitations"]
    rows = [("Two images used instead of the planned 3–4", "Smaller sample", "Stated as a limitation"),
            ("No separate pilot image", "Run 1 served as the pilot", "Stated in the method")]
    if ANDROID_DOWNLOAD_CORRUPTED is True:
        rows.append(("First Android download corrupted (two downloads into one file; 18 GB; MD5 mismatch)",
                     "File unusable", "Deleted and downloaded again; final MD5 matches the published value"))
    elif ANDROID_DOWNLOAD_CORRUPTED is None:
        rows.append(("Pending – was the first Android download corrupted? Set ANDROID_DOWNLOAD_CORRUPTED "
                     "in fill_final.py", "Pending", "Pending"))
    labels = {r["logged_version"] for rid, r in runs.items() if rid.upper().startswith("A10")}
    if installed.get("ALEAPP") and labels and installed["ALEAPP"] not in labels:
        rows.append((f"Android run commands recorded version={', '.join(sorted(labels))} (the guide's example) "
                     f"although ALEAPP {installed['ALEAPP']} was installed",
                     "Wrong version label in 3 start lines of the custody log",
                     "Correction note appended to the log (version_note.txt); real commit taken from git "
                     "and used in every table"))
    if installed and any(installed.get(t) and installed[t] != c for t, c in GUIDE_COMMITS.items()):
        rows.append(("Tool versions differ from the guide's commits "
                     f"({GUIDE_COMMITS['ALEAPP']}, {GUIDE_COMMITS['iLEAPP']})",
                     f"Results come from ALEAPP {installed.get('ALEAPP')} and iLEAPP {installed.get('iLEAPP')}",
                     "Own commits used and recorded, as the guide allows; tool code unmodified (git status)"))
    rows.extend(EXTRA_DEVIATIONS)
    rows.append(("Report folder names use local time (UTC+11); custody log uses UTC", "Two time bases",
                 "All custody times reported in UTC"))
    rows.append(("48 sampled artefacts per image; category sizes differ between images",
                 "Not every artefact tested", "Stated as a limitation; images compared by overall rate"))
    name = Path(backups[-1][4]).name if backups else "evidence_package.zip"
    if enc == "Yes" and name.endswith(".zip"):
        rows.append((f"Backup {name} made with zip -e (ZipCrypto)",
                     "Encrypted, but ZipCrypto is weak against known-plaintext attacks",
                     f"Encryption confirmed; kept in {BACKUP_LOCATION} with team-only access; "
                     "7-Zip AES-256 recommended for future work"))
    elif enc == "No":
        rows.append((f"Backup {name} is NOT encrypted", "Ethics promise not met",
                     "Re-create it encrypted (Step 23) and log it"))
    style = [copy(ws.cell(3, c)._style) for c in range(1, 5)]
    for r in range(2, 30):
        for c in range(1, 5):
            ws.cell(r, c).value = None
    for i, (what, effect, how) in enumerate(rows, start=2):
        for c, v in enumerate((i - 1, what, effect, how), start=1):
            cell = ws.cell(i, c, v)
            cell._style = copy(style[c - 1])
            if str(v).startswith("Pending"):
                cell.fill = PatternFill("solid", fgColor=YELLOW)
    done.append(f"Deviations and Limitations: {len(rows)} rows for this dataset")


def fill_prescreen(wb, cases, template_path):
    ws = wb["Pre-screen"]
    found = {}
    for prefix, col in (("A10", 1), ("I13", 8)):
        f = cases / f"gt_search_{prefix}.csv"
        if not f.exists():
            continue
        rows = read_csv(f)
        for r in range(4, 54):
            for c in range(col, col + 6):
                ws.cell(r, c).value = None
        for i, row in enumerate(rows[:50], start=4):
            for c, v in enumerate(row[:6]):
                ws.cell(i, col + c).value = as_number(v) if i > 4 else v
        found.update({row[0]: row for row in rows[1:]})
        done.append(f"Pre-screen: pasted {f.name} ({sum(1 for x in rows[1:] if x[3] == 'FOUND')} FOUND)")
    if not found or not template_path.exists():
        return
    # Helper columns in the template's Coding sheet, so coders see the pre-screen next to each item.
    first_copy = template_path.with_name(template_path.stem + ".before_prescreen.xlsx")
    if not first_copy.exists():
        shutil.copy2(template_path, first_copy)
    tw = openpyxl.load_workbook(template_path)
    c = tw["Coding"]
    for col, title in ((10, "Pre-screen (helper only)"), (11, "Tables with hit"), (12, "First table")):
        c.cell(4, col).value = title
        c.cell(4, col)._style = copy(c.cell(4, 9)._style)
        c.column_dimensions[get_column_letter(col)].width = 22 if col != 12 else 40
    for r in range(5, 401):
        iid = c.cell(r, 1).value
        if iid in found:
            row = found[iid]
            c.cell(r, 10).value, c.cell(r, 11).value, c.cell(r, 12).value = row[3], as_number(row[4]), row[5]
    tw.calculation = CalcProperties(fullCalcOnLoad=True)
    tw.save(template_path)
    done.append(f"{template_path.name} Coding sheet: pre-screen helper columns J-L filled "
                f"(first version kept as {first_copy.name})")


def fill_accuracy(wb, info):
    ws = wb["Accuracy (RQ1)"]
    coded = [x for x in info["codes"] if x["agreed"]]
    if not coded:
        warn("No agreed codes yet in the template's Coding sheet: Accuracy (RQ1) left for after coding.")
        return
    bad = [x["id"] for x in coded if str(x["agreed"]).strip().capitalize() not in CODES]
    if bad:
        warn(f"Agreed codes not in {CODES}: {', '.join(bad[:5])}")
    for prefix, first, last in (("A10", 5, 11), ("I13", 16, 22)):
        mine = [x for x in coded if x["id"].startswith(prefix + "-")]
        if not mine:
            continue
        for r in range(first, last + 1):
            cat = ws.cell(r, 2).value
            items = [x for x in mine if CATEGORY.get(x["id"].split("-")[1]) == cat]
            for i, code in enumerate(CODES):
                put(ws, f"{'EFGH'[i]}{r}", sum(1 for x in items if str(x["agreed"]).strip().capitalize() == code))
        total = sum(1 for x in info["codes"] if x["id"].startswith(prefix + "-"))
        if len(mine) < total:
            warn(f"{prefix}: {len(mine)} of {total} items have an agreed code; the Check column will say CHECK.")
        done.append(f"Accuracy (RQ1): {prefix} counts from {len(mine)} agreed codes")
    both = [x for x in info["codes"] if x["a"] and x["b"]]
    if both:
        agree = sum(1 for x in both if str(x["a"]).strip().lower() == str(x["b"]).strip().lower())
        put(ws, "C27", agree / len(both), "0.0%")
        done.append(f"Accuracy (RQ1): coder agreement {agree} of {len(both)} items")


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Fill Mobile_Forensics_Lab_Results_FINAL.xlsx from ~/cases.")
    ap.add_argument("workbook", help="e.g. Mobile_Forensics_Lab_Results_FINAL.xlsx")
    ap.add_argument("--cases", default=str(Path.home() / "cases"), help="case folder (default ~/cases)")
    args = ap.parse_args()
    cases = Path(args.cases).expanduser().resolve()
    book = Path(args.workbook).expanduser().resolve()
    if not book.exists():
        sys.exit(f"Workbook not found: {book}")
    wb = openpyxl.load_workbook(book)
    needed = {"Lab Summary", "Runs", "Evidence Hashes", "Custody Log (full)", "Accuracy (RQ1)", "Pre-screen"}
    if needed - set(wb.sheetnames):
        sys.exit("This does not look like Mobile_Forensics_Lab_Results_FINAL.xlsx.")
    if not (cases / "custody_log.csv").exists():
        sys.exit(f"custody_log.csv not found in {cases}")

    header, log = load_log(cases)
    runs = collect_runs(log)
    template_path = cases / TEMPLATE
    info = template_values(template_path)
    installed = {"ALEAPP": tool_value(info, "ALEAPP commit"), "iLEAPP": tool_value(info, "iLEAPP commit")}
    for tool in ("ALEAPP", "iLEAPP"):
        installed[tool] = installed[tool] or sh(["git", "-C", str(Path.home() / "tools" / tool),
                                                 "rev-parse", "--short=8", "HEAD"]) or None
    installed = {k: v for k, v in installed.items() if v}

    fill_runs(wb, cases, runs, installed)
    fill_evidence(wb, cases, log, info, runs)
    fill_repeat(wb, cases, runs, log)
    fill_custody(wb, header, log)
    enc, backups = fill_summary(wb, cases, header, log, runs, info, installed)
    fill_deviations(wb, runs, installed, enc, backups)
    fill_prescreen(wb, cases, template_path)
    fill_accuracy(wb, info)
    readme = wb["Read me first"]
    readme["A3"] = (f"Data in this copy: Kali user {next((r[2] for r in log if r[2]), '?')}, "
                    f"custody log {log[0][0][:10]} to {log[-1][0][:10]} (UTC). Filled by fill_final.py.")

    shutil.copy2(book, book.with_name(book.stem + ".bak.xlsx"))
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(book)
    print("FILLED")
    for line in done:
        print("  -", line)
    if notes:
        print("\nCHECK THESE")
        for line in notes:
            print("  !", line)
    print(f"\nSaved {book.name} (previous version kept as {book.stem}.bak.xlsx).")


if __name__ == "__main__":
    main()
