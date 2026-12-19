# Decisions

Data treatment and scope decisions for this project, in the order they were made. Each decision is written before the result it governs.

## D1 - Business question and scope (2026-12-19)

**Question:** how much of each refined product does each Brazilian refinery obtain from the crude oil it processes, and how has the product mix changed over time?

**Data:** two monthly ANP open-data files, joined by refinery and month: refined product output by refinery and crude oil processing by refinery (both in cubic meters).

**Window:** January 2016 onward, fixed start. The end of the window is the latest month in the file being loaded (October 2026 in the files downloaded on 2026-12-19, 130 months). The start was chosen to cover about ten years and keep the refinery list stable; the change of data source in 2021 (ANP Resolution 729/2018) falls inside the window and will be tested, not assumed.

**Workflow:** the ANP publishes one cumulative file per dataset, replaced every month. An Excel VBA routine loads each new version incrementally (new months only, revised values flagged, run log), exports the validated history to CSV, and generates a monthly PDF report. Power BI reads the exported CSV.

**Not in scope:** other ANP producers (petrochemical plants, shale, other producers), natural gas processing, prices, capacity utilization.

**Yield caveat:** output volume can exceed processed crude volume (lighter products occupy more volume, and some feedstocks are not crude oil). The yield metric is defined in a later decision and is never presented as an efficiency capped at 100%.

## D2 - Source files, terms and license (2026-12-19)

**Files (downloaded 2026-12-19, kept in `data/raw/`, not versioned):**

| File | Bytes | SHA-256 |
| --- | --- | --- |
| `producao-derivados-petroleo-por-refinaria-m3-1990-2025.csv` | 5,633,078 | `89468d618995a473a090e6e4878b3d8e25272ce5411d67cc99fdd9a051dae25b` |
| `processamento-petroleo-m3-1990-2025.csv` | 1,212,796 | `effc18c4efd8b5d4133e49a459f14916e2ded24f3d5171b358698cfd207cf855` |

Both are UTF-8 with BOM, semicolon-separated, CRLF line endings. The file names say 1990-2025, but the data runs from January 1990 to October 2026.

**Terms kept as published:** column names (`ANO`, `MÊS`, `PRODUÇÃO`, ...) and values (months `JAN` to `DEZ`, product, state and refinery names) stay in Portuguese, exactly as in the source. The only addition is a month number column (`JAN` = 1 ... `DEZ` = 12), used to build dates and sort months. All other project text is in English.

**License:** the ANP publishes these files under Brazil's open data policy (Decree 8,777/2016). The ANP page does not state a license. On dados.gov.br, an older resource of the same dataset (crude processing in barrels, 1990-2019) lists Creative Commons Attribution; the record for the current files was not verified. Until it is, raw and processed data files are not redistributed in the repository or in a release; the README links to the ANP download page and credits the source.