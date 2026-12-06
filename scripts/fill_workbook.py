#!/usr/bin/env python3
"""
fill_workbook.py  -  CYB360 Week 10 lab helper
Fills the yellow cells of CYB360_Lab_Data_Template.xlsx from what is already in ~/cases.

ONE-TIME SET-UP (while the VM network is still on):
    sudo apt install -y python3-openpyxl

HOW TO RUN (inside Kali, with the SYSTEM Python, not the tools venv):
    cd ~/cases
    /usr/bin/python3 fill_workbook.py CYB360_Lab_Data_Template.xlsx

WHAT IT DOES
  * Reads only: the images and evidence files, the report folders, custody_log.csv,
    images/image_hashes.txt, output_hashes.txt, repeat_*.csv, pip_freeze.txt,
    and version commands (mmls -V, git, python, nmcli).
  * Writes only: the workbook (the previous version is kept as <name>.bak.xlsx)
    and images/image_md5.txt (MD5 values are slow, so they are saved and reused).
  * Fills yellow cells only. Formulas and reference values are not touched.
  * Safe to run again at any time: before Part C, after the six runs, and at the end.
"""

import argparse
import csv
import getpass
import hashlib
import os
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
    from openpyxl.workbook.properties import CalcProperties
except ImportError:
    sys.exit("openpyxl is missing. Install it with:  sudo apt install -y python3-openpyxl\n"
             "Then run this script with /usr/bin/python3 (not the venv python).")

# ----------------------------------------------------------------------------------
# TYPE THESE BY HAND: Kali cannot see them from inside the VM. Leave "" to skip.
# ----------------------------------------------------------------------------------
SETUP_DATE = ""        # day you did Step 1, e.g. "2026-11-20" (blank = day ALEAPP was cloned)
VIRTUALBOX_VER = ""    # only needed if the script says it could not read it
SNAPSHOT_NAME = "Clean_baseline"   # the snapshot taken in Step 12 (shown in the VirtualBox title bar)
BACKUP_LOCATION = "Team Folder"   # where the team keeps the backup, e.g. "University OneDrive (MFA)"

IMAGE_NOTES = {        # sheet "2 Images", column N
    "images/Android_10.zip": "First download corrupted (two downloads wrote into one file: "
                             "18 GB, MD5 mismatch). Deleted and downloaded again on its own.",
    "evidence/android10/pixel3.zip": "From 'Non-Cellebrite Extraction/Pixel 3.zip'. No published "
                                     "hash, so our SHA-256 is the baseline.",
}
RUN_NOTES = {          # sheet "3 Runs", column Q, e.g. "A10-ALEAPP-R1": "Also used as the pilot run"
}
GUIDE_COMMITS = {"ALEAPP": "36a30cf4", "iLEAPP": "62731d27"}   # the commits used for the six runs
# ----------------------------------------------------------------------------------

HOME = Path.home()
TOOLS = HOME / "tools"
notes = []    # things the user should look at
done = []     # what was filled


def warn(msg):
    notes.append(msg)


def sh(cmd):
    """Run a command. Returns its output, or None if it failed or does not exist."""
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    except (OSError, subprocess.SubprocessError):
        return None
    if r.returncode != 0:
        return None
    return r.stdout.strip() or r.stderr.strip()


def norm(p, cases):
    """Turn a path from a log or hash list into the form the workbook uses (images/x.zip)."""
    p = p.strip().strip('"').replace("\\", "/")
    if p.startswith("~/"):
        p = str(HOME / p[2:])
    if p.startswith("/"):
        p = os.path.relpath(p, cases)
    while p.startswith("./"):
        p = p[2:]
    return p


def hash_file(path, algo):
    """Hash a large file in 8 MB pieces and show progress."""
    h = hashlib.new(algo)
    size = path.stat().st_size or 1
    step = max(size // 20, 1)
    mark, read = step, 0
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(8 * 1024 * 1024), b""):
            h.update(chunk)
            read += len(chunk)
            if read >= mark:
                print(f"\r   {algo.upper()} of {path.name}: {read * 100 // size}%", end="", flush=True)
                mark += step
    print(f"\r   {algo.upper()} of {path.name}: done      ")
    return h.hexdigest()


def read_hash_list(path, length, cases):
    """Read a sha256sum/md5sum style file into {relative path: hash}."""
    found = {}
    if path.exists():
        for line in path.read_text(errors="replace").splitlines():
            m = re.match(r"^([0-9a-fA-F]{%d})\s+\*?(.+)$" % length, line.strip())
            if m:
                found[norm(m.group(2), cases)] = m.group(1).lower()
    return found


def lookup(table, rel):
    """Find a file in a hash list by full path, then by file name."""
    if rel in table:
        return table[rel]
    name = Path(rel).name
    hits = [v for k, v in table.items() if Path(k).name == name]
    return hits[-1] if hits else ""


def set_cell(ws, ref, value, label=None):
    if value is None or value == "":
        return
    ws[ref] = value
    if label:
        done.append(f"{ws.title} {ref}: {label} = {str(value)[:70]}")


# ---------------------------------------------------------------- custody log
def read_log(cases):
    f = cases / "custody_log.csv"
    if not f.exists():
        warn(f"custody_log.csv not found in {cases}.")
        return [], []
    with open(f, newline="", errors="replace") as fh:
        rows = [r for r in csv.reader(fh) if any(c.strip() for c in r)]
    if not rows:
        return [], []
    fixed = []
    for r in rows[1:]:
        if len(r) > 6:                      # a detail that contained commas
            r = r[:4] + [",".join(r[4:-1]), r[-1]]
        fixed.append((r + [""] * 6)[:6])
    return rows[0], fixed


def fill_custody_log(wb, header, log):
    ws = wb["4 Custody log"]
    expected = [ws.cell(1, c).value for c in range(1, 7)]
    if header and [h.strip() for h in header[:6]] != expected:
        warn(f"custody_log.csv header is {header[:6]}, the workbook expects {expected}.")
    for r in range(2, 2001):
        for c in range(1, 7):
            ws.cell(r, c).value = None
    for i, row in enumerate(log[:1999], start=2):
        for c, v in enumerate(row, start=1):
            ws.cell(i, c).value = v
    if len(log) > 1999:
        warn("Custody log has more than 1999 lines; only the first 1999 were pasted.")
    if log:
        done.append(f"4 Custody log: pasted {min(len(log), 1999)} lines from custody_log.csv")


# ---------------------------------------------------------------- sheet 1
def virtualbox_version():
    text = ""
    for raw in sorted(Path("/sys/firmware/dmi/entries").glob("11-*/raw")):
        try:
            text += raw.read_bytes().decode("latin-1")
        except OSError:
            pass
    if "vboxVer_" not in text:
        text += sh(["sudo", "-n", "dmidecode", "-t", "11"]) or ""
    m = re.search(r"vboxVer_([0-9][0-9.]*)", text)
    return m.group(1) if m else ""


def clone_date(repo):
    """The day the repository was cloned, from git's own log of HEAD."""
    try:
        first = (repo / ".git" / "logs" / "HEAD").read_text().splitlines()[0]
        stamp = int(re.search(r"> (\d{9,11}) [+-]\d{4}", first).group(1))
        return datetime.fromtimestamp(stamp, timezone.utc).strftime("%Y-%m-%d")
    except (OSError, IndexError, AttributeError, ValueError):
        return ""


def add_row(ws, r, values, style_row):
    for c, v in enumerate(values, start=1):
        cell, src = ws.cell(r, c), ws.cell(style_row, c)
        cell.value = v
        if src.has_style:
            cell._style = copy(src._style)


def fill_tools(wb, cases, log):
    ws = wb["1 Tools"]
    operator = next((row[2] for row in log if row[2]), "") or getpass.getuser()
    set_cell(ws, "B5", operator, "operator")

    if SETUP_DATE:
        set_cell(ws, "B6", SETUP_DATE, "set-up date")
    elif not ws["B6"].value:
        setup = clone_date(TOOLS / "ALEAPP")
        set_cell(ws, "B6", setup, "set-up date (day ALEAPP was cloned)")
        if setup:
            warn(f"Set-up date {setup} is the day ALEAPP was cloned. If Step 1 was another day, "
                 "type it in SETUP_DATE at the top of this script.")

    vbox = VIRTUALBOX_VER or virtualbox_version()
    if vbox:
        set_cell(ws, "B7", vbox, "VirtualBox version")
    elif not ws["B7"].value:
        warn("VirtualBox version not readable. Run  sudo -v  first and run this script again, "
             "or type it in VIRTUALBOX_VER (VirtualBox > Help > About).")

    try:
        kb = int(re.search(r"MemTotal:\s+(\d+)", Path("/proc/meminfo").read_text()).group(1))
        set_cell(ws, "B8", round(kb / 1024 / 1024), "VM memory (GB, as Kali sees it)")
    except (OSError, AttributeError):
        pass

    disks = []
    for line in (sh(["lsblk", "-b", "-d", "-n", "-o", "SIZE,TYPE"]) or "").splitlines():
        parts = line.split()
        if len(parts) == 2 and parts[1] == "disk" and parts[0].isdigit():
            disks.append(int(parts[0]))
    if disks:
        set_cell(ws, "B9", round(max(disks) / 1024 ** 3), "VM disk (GB)")

    try:
        osr = dict(re.findall(r'^(\w+)="?([^"\n]*)"?$', Path("/etc/os-release").read_text(), re.M))
        kali = osr.get("PRETTY_NAME", "")
        if osr.get("VERSION") and osr["VERSION"].split()[0] not in kali:
            kali = f"{kali} {osr['VERSION']}"
        set_cell(ws, "B10", kali.strip(), "Kali version")
    except OSError:
        pass

    tsk = re.search(r"\d+\.\d+(\.\d+)?", sh(["mmls", "-V"]) or "")
    if tsk:
        set_cell(ws, "B11", tsk.group(0), "Sleuth Kit")
    else:
        warn("mmls -V gave no version. Is sleuthkit installed (Step 2)?")

    venv_py = TOOLS / "venv" / "bin" / "python"
    py = sh([str(venv_py), "--version"]) if venv_py.exists() else None
    set_cell(ws, "B12", py or sh(["python3", "--version"]), "Python (tools venv)")

    unmodified = []
    for tool, ref in (("ALEAPP", "B13"), ("iLEAPP", "B14")):
        repo = TOOLS / tool
        commit = sh(["git", "-C", str(repo), "rev-parse", "--short=8", "HEAD"])
        if not commit:
            warn(f"Could not read the {tool} commit from {repo}.")
            continue
        set_cell(ws, ref, commit, f"{tool} commit")
        if commit != GUIDE_COMMITS[tool]:
            warn(f"{tool} is at commit {commit}, but GUIDE_COMMITS at the top of this script expects "
                 f"{GUIDE_COMMITS[tool]}. Did the tool change? Check before using the results.")
        changes = sh(["git", "-C", str(repo), "status", "--porcelain", "--untracked-files=no"])
        if changes is not None:
            unmodified.append((tool, changes == ""))

    net = sh(["nmcli", "networking"])
    if net == "disabled":
        set_cell(ws, "B15", "Yes", "network disabled")
    elif net == "enabled" and ws["B15"].value != "Yes":
        warn("Network is ON, so B15 was left empty. Run this script again after Step 12 "
             "(sudo nmcli networking off) and before the runs.")
    set_cell(ws, "B16", SNAPSHOT_NAME, "snapshot name")
    if not SNAPSHOT_NAME and not ws["B16"].value:
        warn("Snapshot name is empty: type it in SNAPSHOT_NAME at the top of this script after Step 12.")

    # Two extra rows the template does not have: Python packages and unmodified tool code.
    freeze = cases / "pip_freeze.txt"
    if freeze.exists():
        pkgs = [l for l in freeze.read_text(errors="replace").splitlines()
                if l.strip() and not l.startswith("#")]
        add_row(ws, 17, ["Python packages recorded (pip freeze)", f"{len(pkgs)} packages in pip_freeze.txt",
                         "Before Step 12", "pip freeze > ~/cases/pip_freeze.txt",
                         "61 packages in pip_freeze.txt"], 16)
        done.append(f"1 Tools B17: {len(pkgs)} Python packages")
    else:
        warn("pip_freeze.txt not found. Run: source ~/tools/venv/bin/activate && "
             "pip freeze > ~/cases/pip_freeze.txt")
    if unmodified:
        clean = all(ok for _, ok in unmodified)
        text = "Yes" if clean else "No: " + ", ".join(t for t, ok in unmodified if not ok) + " has local changes"
        add_row(ws, 18, ["Tool code unmodified (git status)", text, "Step 5",
                         "git -C ~/tools/ALEAPP status --porcelain --untracked-files=no", "Yes"], 16)
        done.append(f"1 Tools B18: tool code unmodified = {text}")
        if not clean:
            warn("A tool folder has changed files. Run  git -C ~/tools/<tool> status  to see what changed.")


# ---------------------------------------------------------------- sheet 2 + Published hashes
def fill_images(wb, cases, log, no_md5):
    ws = wb["2 Images"]
    listed = read_hash_list(cases / "images" / "image_hashes.txt", 64, cases)
    md5_file = cases / "images" / "image_md5.txt"
    md5s = read_hash_list(md5_file, 32, cases)
    shas = {}
    for r in range(6, 10):
        rel = ws.cell(r, 1).value
        if not rel:
            continue
        path = cases / rel
        exists = path.is_file()
        if exists:
            set_cell(ws, f"D{r}", path.stat().st_size, f"size of {rel}")
        else:
            warn(f"{rel} not found, so its size and MD5 were not filled.")

        hits = [row for row in log if row[3] in ("acquired", "extracted") and norm(row[4], cases) == rel]
        if not hits:
            hits = [row for row in log if row[3] in ("acquired", "extracted")
                    and Path(norm(row[4], cases)).name == Path(rel).name]
            if hits:
                warn(f"The custody log names {rel} as '{hits[-1][4]}', so sheet 2 column L "
                     f"(looks for '{rel}') will say No.")
        if len(hits) > 1:
            warn(f"{rel} has {len(hits)} '{hits[-1][3]}' lines in the custody log. The last one is used; "
                 "explain the extra line in the notes (sheet 4 expects 2 acquired and 2 extracted).")

        sha = hits[-1][5].lower() if hits else ""
        listed_sha = lookup(listed, rel)
        if sha and listed_sha and sha != listed_sha:
            warn(f"{rel}: SHA-256 in custody log and image_hashes.txt DIFFER. Check before going on.")
        sha = sha or listed_sha
        if not sha and exists:
            print(f"No SHA-256 recorded for {rel}; calculating it now.")
            sha = hash_file(path, "sha256")
            warn(f"{rel}: SHA-256 was calculated now (no earlier record), so it is not a custody record.")
        set_cell(ws, f"J{r}", sha, f"SHA-256 of {rel}")
        if hits:
            set_cell(ws, f"M{r}", hits[-1][0], "time (UTC)")
        shas[rel] = sha

        md5 = lookup(md5s, rel)
        if not md5 and exists and not no_md5:
            print(f"Calculating MD5 of {rel} (only once; saved to images/image_md5.txt)")
            md5 = hash_file(path, "md5")
            with open(md5_file, "a") as fh:
                fh.write(f"{md5}  {rel}\n")
        set_cell(ws, f"G{r}", md5, f"MD5 of {rel}")
        set_cell(ws, f"N{r}", IMAGE_NOTES.get(rel, ""))

    pub = wb["Published hashes"]
    tar = shas.get("evidence/ios13/13-3-1.tar")
    set_cell(pub, "D22", tar, "13-3-1.tar SHA-256")
    pixel = shas.get("evidence/android10/pixel3.zip")
    if pixel:
        pub["A18"] = ("pixel3.zip (from 'Non-Cellebrite Extraction/Pixel 3.zip', used for ALEAPP): no published "
                      f"hash. Team baseline SHA-256 taken at extraction: {pixel}")
        done.append("Published hashes A18: pixel3.zip baseline note")


# ---------------------------------------------------------------- sheet 3
def fill_runs(wb, cases, log):
    ws = wb["3 Runs"]
    planned = {}
    for r in range(6, 12):
        rid = ws.cell(r, 1).value
        if not rid:
            continue
        planned[rid] = r
        out = cases / "out" / rid
        if not out.is_dir():
            continue
        pages = sorted(out.glob("*/index.html")) or sorted(out.glob("index.html"))
        if pages:
            report = pages[-1].parent
            if len(pages) > 1:
                warn(f"{rid}: {len(pages)} report folders in out/{rid}; the newest was used.")
        else:
            subs = sorted(d for d in out.iterdir() if d.is_dir())
            report = subs[-1] if subs else out
        ws.cell(r, 14).value = os.path.relpath(report, cases)
        ws.cell(r, 15).value = "Yes" if (report / "index.html").exists() else "No"
        ws.cell(r, 16).value = sum(1 for _ in report.rglob("*.tsv"))
        done.append(f"3 Runs row {r}: {rid} report folder, index.html, {ws.cell(r, 16).value} TSV files")
        if ws.cell(r, 16).value == 0:
            warn(f"{rid}: no .tsv files in its report folder, so compare_runs.py has nothing to compare.")

    starts = {}
    for row in log:
        if row[3] == "start":
            starts[row[1]] = starts.get(row[1], 0) + 1
    tools = wb["1 Tools"]
    installed = {"ALEAPP": tools["B13"].value, "iLEAPP": tools["B14"].value}

    for rid, r in planned.items():
        notes_q = [RUN_NOTES.get(rid, "")]
        mine = [row for row in log if row[1] == rid]
        first_start = next((row for row in mine if row[3] == "start"), None)
        # 1. The version typed in the run command versus the commit git reports.
        tool, real = ws.cell(r, 3).value, installed.get(ws.cell(r, 3).value)
        m = re.search(r"version=(\S+)", first_start[4]) if first_start else None
        if m and real and not (real.startswith(m.group(1)) or m.group(1).startswith(real)):
            notes_q.append(f"Start line says version={m.group(1)} (typed in the run command); "
                           f"installed {tool} commit is {real} (read from git).")
            warn(f"{rid}: the custody log says version={m.group(1)} but {tool} is at {real}. "
                 "A note was added in column Q; mention it in the write-up.")
        # 2. A run ID started more than once: the sheet's formulas read the FIRST attempt.
        n = starts.get(rid, 0)
        if n > 1:
            begin = max(i for i, row in enumerate(mine) if row[3] == "start")
            last = {row[3]: row for row in mine[begin:]}
            notes_q.append(
                f"Started {n} times. Columns F-M show attempt 1. Last attempt: "
                f"start {last['start'][0]}, {last.get('tool_finished', ['', '', '', '', 'no exit code'])[4]}, "
                f"{last.get('integrity_check', ['', '', '', '', 'no integrity line'])[4]}.")
            warn(f"{rid} was started {n} times. Sheet 3 columns F-M show the first attempt; "
                 "column Q now describes the last one. Explain the repeat in the write-up.")
        text = " ".join(x for x in notes_q if x)
        if text:
            ws.cell(r, 17).value = text

    # Rows 12-15: attempts whose run ID is not one of the six planned runs.
    for rid in [k for k in starts if k not in planned and k != "MANUAL"]:
        rows = list(range(12, 16))
        target = next((r for r in rows if ws.cell(r, 1).value == rid), None) or \
            next((r for r in rows if not ws.cell(r, 1).value), None)
        if target is None:
            warn(f"No free row for extra attempt {rid}; add it by hand.")
            continue

        def last(step, col):
            vals = [row[col] for row in log if row[1] == rid and row[3] == step]
            return vals[-1] if vals else ""
        before, after = last("hash_before", 5), last("hash_after", 5)
        values = {1: rid, 6: last("start", 0), 7: last("end", 0), 8: before, 9: after,
                  10: ("MATCH" if before == after else "MISMATCH") if before and after else "",
                  11: last("integrity_check", 4), 12: last("tool_finished", 4), 13: starts[rid]}
        for col, v in values.items():
            ws.cell(target, col).value = v
        if not ws.cell(target, 17).value:
            ws.cell(target, 17).value = "Extra attempt (filled from the custody log)"
        done.append(f"3 Runs row {target}: extra attempt {rid}")


# ---------------------------------------------------------------- sheet 5
YES = {"yes", "y", "true", "1", "identical", "same"}
NO = {"no", "n", "false", "0", "different"}


def fill_repeatability(wb, cases):
    ws = wb["5 Repeatability"]
    for fname, col0, line_row in (("repeat_A10_ALEAPP.csv", 1, 6), ("repeat_I13_ILEAPP.csv", 7, 7)):
        f = cases / fname
        if not f.exists():
            continue
        with open(f, newline="", errors="replace") as fh:
            rows = [r for r in csv.reader(fh) if any(x.strip() for x in r)]
        if not rows:
            continue
        header, data = rows[0], rows[1:]
        expected = [ws.cell(11, col0 + i).value for i in range(5)]
        if [h.strip() for h in header[:5]] != expected:
            warn(f"{fname} columns are {header}, the workbook expects {expected}. Check sheet 5 by eye.")
        for r in range(12, 601):
            for c in range(col0, col0 + 5):
                ws.cell(r, c).value = None
        converted = 0
        for i, row in enumerate(data[:589], start=12):
            for j, v in enumerate(row[:5]):
                v = v.strip()
                if j == 4 and v.lower() in YES | NO and v.lower() not in ("yes", "no"):
                    v, converted = ("yes" if v.lower() in YES else "no"), converted + 1
                elif j in (1, 2, 3) and re.fullmatch(r"-?\d+", v):
                    v = int(v)
                ws.cell(i, col0 + j).value = v
        if converted:
            warn(f"{fname}: the 'identical' column used words like True/False; written as yes/no "
                 "so sheet 5 can count them.")
        same = sum(1 for row in data if len(row) > 4 and row[4].strip().lower() in YES)
        ws.cell(line_row, 2).value = f"{same} of {len(data)} artefact tables identical across three runs"
        done.append(f"5 Repeatability: pasted {fname} ({same} of {len(data)} identical)")


# ---------------------------------------------------------------- sheet 6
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
    if path.suffix.lower() == ".7z" and shutil.which("7z"):
        r = subprocess.run(["7z", "l", "-slt", "-pnot-the-real-password", str(path)],
                           capture_output=True, text=True)
        out = r.stdout + r.stderr
        return "Yes" if ("Encrypted = +" in out or "Wrong password" in out
                         or "Can not open encrypted archive" in out) else "No"
    return ""


def fill_outputs(wb, cases, log):
    ws = wb["6 Outputs"]
    hashes = cases / "output_hashes.txt"
    if hashes.exists():
        n = sum(1 for l in hashes.read_text(errors="replace").splitlines() if l.strip())
        set_cell(ws, "B7", n, "files in output_hashes.txt")
    backups = [row for row in log if row[1] == "MANUAL" and row[3] == "backup"]
    if backups:
        name = norm(backups[-1][4], cases)
        set_cell(ws, "B9", name, "backup file")
        enc = encrypted(cases / name)
        set_cell(ws, "B11", enc, "backup encrypted")
        if name.lower().endswith(".zip") and enc == "Yes":
            warn("The backup uses zip -e (ZipCrypto), which is weak. 7-Zip AES (7z a -p -mhe=on) is stronger.")
    set_cell(ws, "B12", BACKUP_LOCATION, "backup location")


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Fill the CYB360 lab workbook from the case folder.")
    ap.add_argument("workbook", help="the .xlsx to fill, e.g. CYB360_Lab_Data_Template.xlsx")
    ap.add_argument("--cases", default=str(HOME / "cases"), help="case folder (default: ~/cases)")
    ap.add_argument("--no-md5", action="store_true", help="skip MD5 (it takes a few minutes the first time)")
    args = ap.parse_args()

    cases = Path(args.cases).expanduser().resolve()
    book = Path(args.workbook).expanduser().resolve()
    if not book.exists():
        sys.exit(f"Workbook not found: {book}")
    wb = openpyxl.load_workbook(book)
    missing = {"1 Tools", "2 Images", "3 Runs", "4 Custody log", "5 Repeatability",
               "6 Outputs", "Published hashes"} - set(wb.sheetnames)
    if missing:
        sys.exit(f"This does not look like the lab template (missing sheets: {', '.join(sorted(missing))}).")

    header, log = read_log(cases)
    fill_tools(wb, cases, log)
    fill_images(wb, cases, log, args.no_md5)
    fill_custody_log(wb, header, log)
    fill_runs(wb, cases, log)
    fill_repeatability(wb, cases)
    fill_outputs(wb, cases, log)

    shutil.copy2(book, book.with_name(book.stem + ".bak.xlsx"))
    wb.calculation = CalcProperties(fullCalcOnLoad=True)   # Excel recalculates every check on opening
    wb.save(book)

    print("\nFILLED")
    for line in done:
        print("  -", line)
    if notes:
        print("\nCHECK THESE")
        for line in notes:
            print("  !", line)
    print(f"\nSaved {book.name} (previous version kept as {book.stem}.bak.xlsx).")
    print("Still by hand: sheet 8 'Done?' column, and the Coding sheet.")


if __name__ == "__main__":
    main()
