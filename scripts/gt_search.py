#!/usr/bin/env python3
"""Pre-screen ground-truth items in one run's TSV exports.
This is a helper for coding: every result must still be confirmed in the HTML report."""
import csv, pathlib, re, sys


def norm(s):
    s = s.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')
    return re.sub(r"\s+", " ", s).lower().strip()


def digits(s):
    return re.sub(r"\D", "", s)


def main():
    if len(sys.argv) != 4:
        sys.exit("Usage: python3 gt_search.py gt_search_terms.csv A10 out/A10-ALEAPP-R1")
    terms, prefix, run = sys.argv[1:]
    items = [r for r in csv.DictReader(open(terms, encoding="utf-8")) if r["item_id"].startswith(prefix + "-")]
    files = sorted(pathlib.Path(run).rglob("*.tsv"))
    tables = []
    for p in files:
        text = p.read_text(encoding="utf-8", errors="replace")
        tables.append((p, norm(text), [digits(line) for line in text.splitlines()]))
    out = f"gt_search_{prefix}.csv"
    found = manual = 0
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["item_id", "category", "search_term", "result", "tsv_tables_with_hit", "first_table"])
        for r in items:
            term = r["search"].strip()
            if not term:
                manual += 1
                w.writerow([r["item_id"], r["category"], "", "MANUAL CHECK", 0, ""])
                continue
            if r["kind"] == "digits":
                d = digits(term)[-10:]
                hits = [p for p, _, lines in tables if any(d in x for x in lines)]
            else:
                t = norm(term)
                hits = [p for p, body, _ in tables if t in body]
            found += bool(hits)
            w.writerow([r["item_id"], r["category"], term, "FOUND" if hits else "NOT FOUND",
                        len(hits), hits[0].name if hits else ""])
    print(f"{len(files)} TSV tables searched in {run}")
    print(f"{found} of {len(items) - manual} searchable items found; {manual} need a manual check")
    print(f"Saved to {out} (helper only: confirm each item in the HTML report before coding)")


if __name__ == "__main__":
    main()
