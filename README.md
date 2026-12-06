# Validating an Automated Open-Source Forensic Pipeline for Mobile Incident Response

CYB360 Capstone · AIBI Higher Education · 2026
Team: Umar, Tasfique, Sultan

This project tests whether free, open-source tools can be trusted with phone evidence during a cyber incident. We ran ALEAPP (Android) and iLEAPP (iOS) three times each on two public reference phone images, logged every step in a chain-of-custody log, and compared the tools' output with a documented answer key.

## Research questions and results

| Question | What we checked | Result |
|---|---|---|
| RQ1 · Accuracy | 48 documented events per phone, coded Recovered, Partial, Missed or Misreported by two coders | Provisional, until 27 coding disagreements are reconciled: Android 54.2–64.6% recovered, iOS 60.4–72.9%. Error rate 0–5.3%. Coder agreement 69 of 96 (71.9%), Cohen's kappa 0.49 |
| RQ2 · Repeatability | Three runs per image, every table compared row by row | 230 of 230 Android tables and 367 of 367 iOS tables identical (100%), on both machines |
| RQ3 · Chain of custody | SHA-256 of the evidence before and after every run, every step logged | 12 of 12 runs MATCH, 0 mismatches. All 220,224 report files fingerprinted |

## Lab setup

| Item | VM 2 (Umar) | VM 1 (Tasfique) |
|---|---|---|
| Operating system | Kali GNU/Linux Rolling 2026.3 in VirtualBox 7.2.22 | Kali GNU/Linux Rolling |
| ALEAPP | commit 36a30cf4 | commit 11da4824 |
| iLEAPP | commit 62731d27 | commit 5d284643 |
| Python | 3.14.10 (virtual environment, versions in `data/pip_freeze.txt`) | |
| Network during runs | Off | Off |

Tools: [ALEAPP](https://github.com/abrignoni/ALEAPP) and [iLEAPP](https://github.com/abrignoni/iLEAPP) by Alexis Brignoni.

## Evidence

Josh Hickman's public test images, from Digital Corpora (digitalcorpora.org): Android 10 on a Google Pixel 3, and iOS 13.3.1 on an iPhone SE. They hold no real person's data. The images are not included here because of their size (about 19 GB), and anyone can download them. Their hashes are in `data/image_hashes.txt` and `data/image_md5.txt`.

## What's in this repository

```
docs/      Final report and presentation
data/      Results workbooks, custody log, hash lists, repeatability results, pre-screen results, summary
scripts/   Python scripts used to run, log, compare and summarise
```

| File | What it is |
|---|---|
| `scripts/run_and_log.py` | Runs a tool on an image: hashes the evidence before and after, writes 7 custody-log lines |
| `scripts/compare_runs.py` | Compares the TSV tables of three runs, row by row |
| `scripts/gt_search.py`, `scripts/gt_search_terms.csv` | Keyword pre-screen of the reports for the answer-key items |
| `scripts/summarise_results.py` | Collects the final numbers for the write-up |
| `scripts/fill_workbook.py`, `scripts/fill_final.py` | Fill the lab and results workbooks from the custody log and run folders |
| `scripts/gt_evidence.py` | Coding helper: lists report rows near each answer-key item (it never chooses a code) |
| `data/custody_log.csv` | Full chain-of-custody log (UTC times) |
| `data/repeat_A10_ALEAPP.csv`, `data/repeat_I13_ILEAPP.csv` | Per-table repeatability results |
| `data/output_hashes.zip` | SHA-256 of all 220,224 report files (zipped to fit GitHub's upload limit) |
| `data/Mobile_Forensics_Lab_Results_FINAL.xlsx` | Final results from VM 2 (Umar): summary, runs, repeatability, accuracy counts, deviations, presentation numbers |
| `data/CYB360_Lab_Data_Template.xlsx` | Raw lab data behind those results: environment, image checks, the answer keys and the item-by-item coding of all 96 items by both coders |
| `data/Mobile_Forensics_Lab_Results_FINAL_TASFIQ.xlsx` | Results from the replication on VM 1 (Tasfique). Its accuracy sheet holds his first coding (93.3% agreement on 30 items); the agreed comparison of all 96 items is in the lab data workbook |

## How a run works

```
python3 run_and_log.py --run-id A10-ALEAPP-R1 --image evidence/android10/pixel3.zip --tool ALEAPP --version 36a30cf4 --out out/A10-ALEAPP-R1 -- python3 ~/tools/ALEAPP/aleapp.py -t zip -i evidence/android10/pixel3.zip -o out/A10-ALEAPP-R1
python3 compare_runs.py out/A10-ALEAPP-R1 out/A10-ALEAPP-R2 out/A10-ALEAPP-R3
```

## Not included

The tool reports (about 1.5 GB per run, 220,224 files in total) and the evidence images are too large for GitHub. The reports, custody log and hash lists are kept in a password-protected backup in the team's access-controlled storage.

## Disclosed issues

- On VM 2, the three Android start lines in the custody log say `version=b803da7f`, copied from the lab guide by mistake. The installed version was 36a30cf4. The log was not edited; a correction note was added (`data/version_note.txt`).
- On VM 1, the iOS extraction was logged late (29 Nov 2026). Its hash matches the published value.

## AI use

Parts of the helper scripts and write-ups were drafted with help from Claude (Anthropic). The team ran every command, made every coding decision and checked every number against the custody log and workbooks.
