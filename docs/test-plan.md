# Test plan: incremental load and monthly report

The ANP publishes one cumulative file per dataset and replaces it every month, so a real "previous version" is not available for testing. The incremental load (D6) is tested with two declared variants of the production file downloaded on 2026-12-19 (`producao-derivados-petroleo-por-refinaria-m3-1990-2025.csv`, SHA-256 in D2). The variants are kept in `data/test/` and are not versioned; they can be rebuilt from the original file with the changes listed below.

## Test files

| File | Changes from the original file |
| --- | --- |
| `production_test_a_two_months_less.csv` | All rows of September and October 2026 removed (525 rows). Simulates the version published two months earlier. |
| `production_test_b_revised.csv` | Four values changed and two rows removed (see below). Simulates revisions in a later version. |

Changes in `production_test_b_revised.csv` (key: year, month, refinery, product):

| Key | Original | Test file | Expected classification |
| --- | --- | --- | --- |
| 2020, JUN, REPLAN, ÓLEO DIESEL | 663178,541 | 663178,542 | updated (+0.001, above the tolerance) |
| 2024, MAR, REDUC, GASOLINA A | 212962,73 | 213962,73 | updated (+1,000) |
| 2019, JAN, UNIVEN, ÓLEO DIESEL | 0 | 15 | updated (zero to non-zero) |
| 2025, JAN, REPAR, COQUE | 43673,44633 | 43673,4463301 | unchanged (+0.0000001, below the 0.000001 tolerance) |
| 2022, MAI, SSOIL, SOLVENTE | 0,054 | row removed | removed |
| 2018, AGO, REVAP, NAFTA | 117223,2485 | row removed | removed |

## Test sequence and expected results

All counts refer to rows from January 2016 onward (34,931 rows in the original file).

| Step | History before the step | File staged | Inserted | Updated | Removed | Unchanged |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | none | test A | 34,406 | 0 | 0 | 0 |
| 2 | test A | original | 525 | 0 | 0 | 34,406 |
| 3 | original | test B | 0 | 3 | 2 | 34,926 |
| 4 | test B | original | 2 | 3 | 0 | 34,926 |

Step 4 restores the history to the original file: the two removed rows come back as inserted, and the three revised values return to the original as updated.

## Full load: sequence and expected results (D7)

Run with `RunProductionLoad`, except step 7. Before step 1, delete `history_production.csv`, `load_log.csv` and `change_log.csv` from `data/processed/`.

| Step | File | Status | Staged | Inserted | Updated | Removed | Unchanged | Lines added to `change_log.csv` |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | test A | SUCCESS | 34,406 | 34,406 | 0 | 0 | 0 | 0 (first load) |
| 2 | original | SUCCESS | 34,931 | 525 | 0 | 0 | 34,406 | 525 |
| 3 | test B | SUCCESS | 34,929 | 0 | 3 | 2 | 34,926 | 5 |
| 4 | test A | FAILED (removal limit, 1.50%) | 34,406 | 2 | 3 | 525 | 34,401 | 0 |
| 5 | original processing file | FAILED (not a production file) | 0 | 0 | 0 | 0 | 0 | 0 |
| 6 | original | SUCCESS | 34,931 | 2 | 3 | 0 | 34,926 | 5 |
| 7 | original processing file, with `RunProcessingLoad` | SUCCESS | 7,011 | 0 | 0 | 0 | 7,011 | 0 |

Step 6 also proves that steps 4 and 5 did not touch the history: its counts are only possible if the history is still the one saved in step 3. Step 7 assumes that `history_processing.csv` already holds the original file.

At the end, `load_log.csv` has 7 runs and `change_log.csv` has 535 changes, plus one header line in each file.

## Monthly report: expected results (D8)

Run `BuildReport` with both histories holding the original files. The expected values come from an independent calculation in Python over the same two history files.

| Reference month | Refineries | Total output (m3) | Change vs last year | Total processed (m3) | Total yield YTD | What the case covers |
| --- | --- | --- | --- | --- | --- | --- |
| 2026-10 | 16 | 10,624,405.91 | +3.32% | 10,241,434 | 1.0417 | latest month; blank yield for REAM, DAX OIL and RIOGRANDENSE |
| 2020-06 | 16 | 8,612,466.58 | +1.02% | 8,312,010 | 1.0521 | month in the middle of the history; blank yield for RIOGRANDENSE and DAX OIL |
| 2016-01 | 16 | 9,932,057.09 | blank | 9,556,643 | 1.0353 | first month: no previous year, so every change is blank; blank yield for 3R POTIGUAR |
| 2026-11 | none | none | none | none | none | month not published: stops with "No output in the history for 2026-11" and keeps the previous table |

### Mix table

| Reference month | Products | ÓLEO DIESEL (share, change) | GASOLINA A (share, change) | QUEROSENE DE AVIAÇÃO (share, change) | What the case covers |
| --- | --- | --- | --- | --- | --- |
| 2026-10 | 14 | 40.8%, +1.70 pp | 21.7%, -2.27 pp | 4.7%, +0.47 pp | latest month |
| 2020-06 | 13 | 41.7%, +0.84 pp | 19.8%, -3.50 pp | 1.5%, -4.22 pp | large shift between products |
| 2016-01 | 14 | 43.7%, blank | 22.6%, blank | 5.1%, blank | first month: no previous year |

In every case, the total output of the mix table must equal the total output of the refinery table (same rows, grouped in two different ways), and the shares must add up to 100%.

### Refinery PDFs (2026-10)

`ExportRefineryPdfs` creates 16 files of one page each.

| File | First line of the table (output, change, yield YTD) | Products | Mix check | What the case covers |
| --- | --- | --- | --- | --- |
| `REPLAN.pdf` | 2,268,398, +1.3%, 1.092 | 9 | ÓLEO DIESEL 46.6%, last year 44.6%, +2.02 pp | largest refinery |
| `SSOIL.pdf` | 28,177, -27.4%, 1.192 | 4 | GASOLINA A 93.4%, last year 95.2%, -1.71 pp | output concentrated in one product |
| `RIOGRANDENSE.pdf` | 0, -100.0%, blank | 6 | share and change blank; GASOLINA A 42.3% of the YTD | no output in the month (no division by zero) |

In every file, the first line must equal the line of the refinery in the general report, and the total output of the mix must equal the output of that line.
