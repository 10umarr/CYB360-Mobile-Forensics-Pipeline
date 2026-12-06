# Lab results summary

## Runs

| run_id | tool | version | start_utc | minutes | exit | hash_same | integrity | log_lines | tsv_tables | html_report |
|---|---|---|---|---|---|---|---|---|---|---|
| A10-ALEAPP-R1 | ALEAPP | b803da7f | 2026-11-25T10:25:50+00:00 | 2.1 | exit_code=0 | yes | MATCH | 7 | 230 | yes |
| A10-ALEAPP-R2 | ALEAPP | b803da7f | 2026-11-25T10:27:56+00:00 | 1.8 | exit_code=0 | yes | MATCH | 7 | 230 | yes |
| A10-ALEAPP-R3 | ALEAPP | b803da7f | 2026-11-25T10:29:42+00:00 | 1.3 | exit_code=0 | yes | MATCH | 7 | 230 | yes |
| I13-ILEAPP-R1 | iLEAPP | 62731d27 | 2026-11-25T10:52:22+00:00 | 9.3 | exit_code=0 | yes | MATCH | 7 | 367 | yes |
| I13-ILEAPP-R2 | iLEAPP | 62731d27 | 2026-11-25T11:01:40+00:00 | 9.0 | exit_code=0 | yes | MATCH | 7 | 367 | yes |
| I13-ILEAPP-R3 | iLEAPP | 62731d27 | 2026-11-25T11:10:40+00:00 | 9.2 | exit_code=0 | yes | MATCH | 7 | 367 | yes |

Runs: 6; integrity MATCH: 6; exit_code=0: 6

## Evidence hash consistency

- pixel3.zip: 1 distinct SHA-256 value(s) across the log (consistent)
- 13-3-1.tar: 1 distinct SHA-256 value(s) across the log (consistent)

## Manual custody events

| time_utc | step | file | sha256 (first 12) |
|---|---|---|---|
| 2026-11-24T12:51:29Z | acquired | images/Android_10.zip | fc123698689d |
| 2026-11-24T12:52:00Z | acquired | images/ios_13_3_1.zip | f194e8bbfb95 |
| 2026-11-24T13:03:31Z | extracted | evidence/android10/pixel3.zip | ca6918ef8b20 |
| 2026-11-24T13:03:58Z | extracted | evidence/ios13/13-3-1.tar | 14852c9b0bda |
| 2026-11-25T10:48:48Z | note | version_note.txt | 4ca5a3150f61 |
| 2026-11-25T11:32:20Z | outputs_hashed | output_hashes.txt | 74b28343cc49 |
| 2026-11-25T11:56:53Z | backup | evidence_package.zip | e86c0bba42aa |
| 2026-11-25T12:02:33Z | workbook_updated | CYB360_Lab_Data_Template.xlsx | 42fb28552902 |
| 2026-11-30T06:29:08Z | gt_prescreen | gt_search_A10.csv | 385d3d939c8d |
| 2026-11-30T06:32:16Z | gt_prescreen | gt_search_I13.csv | 4cd3ad2c9a6a |

## Repeatability (three runs per image)

- repeat_A10_ALEAPP.csv: 230 of 230 artefact tables identical (100.0%)
- repeat_I13_ILEAPP.csv: 367 of 367 artefact tables identical (100.0%)

## Outputs

- Report files hashed (output_hashes.txt): 220224
- Custody-log lines (without header): 52

## Ground-truth text pre-screen (helper, not final coding)

- gt_search_A10.csv: FOUND 28, NOT FOUND 8, MANUAL CHECK 12 (of 48)
- gt_search_I13.csv: FOUND 32, NOT FOUND 2, MANUAL CHECK 14 (of 48)
