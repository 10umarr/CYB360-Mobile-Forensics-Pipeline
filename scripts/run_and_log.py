#!/usr/bin/env python3
"""Run one forensic tool on one image and record a chain-of-custody log."""
import argparse, csv, datetime, getpass, hashlib, os, platform, shlex, subprocess, sys


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def log(writer, run_id, step, detail="", digest=""):
    row = [datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds"),
           run_id, getpass.getuser(), step, detail, digest]
    writer.writerow(row)
    print(" | ".join(row))


def main():
    p = argparse.ArgumentParser(description="Run a tool and log chain of custody.")
    p.add_argument("--run-id", required=True, help="e.g. A12-ALEAPP-R1")
    p.add_argument("--image", required=True, help="path to the evidence image")
    p.add_argument("--tool", required=True, help="e.g. ALEAPP")
    p.add_argument("--version", required=True, help="tool version or git commit")
    p.add_argument("--out", required=True, help="output folder for this run")
    p.add_argument("--log", default="custody_log.csv", help="custody log file")
    p.add_argument("cmd", nargs=argparse.REMAINDER, help="tool command after --")
    a = p.parse_args()
    cmd = a.cmd[1:] if a.cmd and a.cmd[0] == "--" else a.cmd
    if not cmd:
        sys.exit("Give the tool command after --")
    os.makedirs(a.out, exist_ok=True)
    new_file = not os.path.exists(a.log)
    with open(a.log, "a", newline="") as f:
        w = csv.writer(f)
        if new_file:
            w.writerow(["timestamp_utc", "run_id", "operator", "step", "detail", "sha256"])
        log(w, a.run_id, "start", f"tool={a.tool} version={a.version} host={platform.node()}")
        before = sha256(a.image)
        log(w, a.run_id, "hash_before", os.path.basename(a.image), before)
        log(w, a.run_id, "run_tool", " ".join(shlex.quote(c) for c in cmd))
        code = subprocess.run(cmd).returncode
        log(w, a.run_id, "tool_finished", f"exit_code={code}")
        after = sha256(a.image)
        log(w, a.run_id, "hash_after", os.path.basename(a.image), after)
        status = "MATCH" if before == after else "MISMATCH - flag and repeat this run"
        log(w, a.run_id, "integrity_check", status)
        log(w, a.run_id, "end", f"output={a.out}")
    print("\nIntegrity:", status)


if __name__ == "__main__":
    main()
