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

## D3 - Reading rules and refinery table (2026-12-19)

**Parsing:** files are read as UTF-8 with BOM, semicolon-separated. Values use a comma as decimal separator (up to 9 decimal places, no thousands separator); processing values are integers. Values are converted without depending on the Windows regional settings. The exported history uses a dot as decimal separator, UTF-8 with BOM.

**Month:** `MÊS` is kept as published (`JAN` ... `DEZ`) and a month number column is added (`JAN` = 1 ... `DEZ` = 12). Any other month text stops the load.

**Keys:** one row per `ANO`, `MÊS`, `REFINARIA`, `PRODUTO` (output) and per `ANO`, `MÊS`, `REFINARIA`, `MATÉRIA PRIMA` (processing). A duplicated key stops the load. No duplicates exist from 2016 onward.

**Refinery table:** the same refinery can be published under different names in the two files (`3R POTIGUAR (ex-3R POTIGUAR (ex-RPCC))` in output, `3R POTIGUAR (ex-RPCC)` in processing; the only mismatch among 18 refineries from 2016 onward). A separate lookup table maps each published name to one refinery key. The fact tables keep the names as published (D2). A refinery name not found in the lookup table stops the load. The lookup table is versioned in `data/reference/refinery_lookup.csv`. Rows before January 2016 are dropped before the lookup, so names used only before the window (such as `RLAM`, `REMAN`, `RPCC`) are not in the table.

## D4 - Zeros, missing rows and series checks (2026-12-19)

**Zeros** are kept as published and read as "reported as zero". From 2016 onward, 20,038 of 34,931 output rows and 2,317 of 7,011 processing rows are zero. UNIVEN is zero in both files in all 130 months and has no yield or mix; it stays in the data.

**Missing rows** are not filled in. 169 output rows and 9 processing rows are absent from the files (for example, 17 in May 2025 and 15 in September 2026). In totals, a missing row counts as zero.

**Incremental load:** each new ANP version is the reference. New months are appended; a changed value replaces the old one; a key present in the history and absent from the new version is removed. Every change is written to the run log with the old and new values.

**Series checks:** no level break was found in 2021: the national yield stays between 1.03 and 1.09 per year. In January 2020 the share of output rows with decimal places rises from 26% to 42% (more precision, not a level change). `OUTROS ENERGÉTICOS` has no output after 2017.

## D5 - Yield and mix metrics (2026-12-19)

**Yield** = output volume / processed volume, both in cubic meters, with processed volume summed over all feedstocks (`PETRÓLEO NACIONAL`, `PETRÓLEO IMPORTADO`, `OUTRAS CARGAS`). It is always a ratio of sums, never an average of monthly ratios.

**Yield band:** yield is shown for a refinery-year only if its annual yield is between 0.75 and 1.25 (inclusive) and its processed volume is above zero. Outside the band, the refinery-year shows mix only. Measured from 2016 onward, 150 of 180 refinery-years are in the band; the 10 largest refineries stay between 0.94 and 1.15 in every year. Out of band: Manguinhos (up to 4.43), DAX OIL from 2020, Riograndense from 2018, SSOIL in 2023-2024, REAM from 2024 (10.64 in 2025). The likely cause, not verified, is output from purchased intermediate feedstocks that are not reported as processed. Edge cases just inside the upper limit: 3R POTIGUAR 2016 (1.249), DAX OIL 2019 (1.246), RIOGRANDENSE 2017 (1.246). The current year is classified on year-to-date volumes and is reclassified at every load; a change of class is logged.

**National yield** sums only in-band refinery-years (1.047 for 2016 to October 2026, against 1.056 with all refineries).

**Mix** = output of a product / total output of the refinery (or group) in the period. It is defined whenever total output is above zero, in or out of the yield band.

## D6 - Incremental load design (2026-12-21)

**Where the history lives:** outside the workbook, in `data/processed/` (not versioned): `history_production.csv` and `history_processing.csv`, with the same columns as the staging sheets. The workbook holds code only and is committed with empty data sheets, so the binary stays small in the Git history.

**What a load does:** stage the new ANP file, validate it (D3), compare it with the current history by key (D3) and classify every key as inserted (new key), updated (same key, different value), removed (key in history, absent from the new file) or unchanged. Because the new ANP version is the reference (D4), the new history equals the validated staging; the value of the routine is the comparison and the audit trail, not the merge itself.

**Comparison tolerance:** volumes are compared with an absolute tolerance of 0.000001 cubic meters, so floating-point noise from writing and reading the CSV is not reported as a revision.

**Logs (in `data/processed/`, appended at every run):** `load_log.csv` with one line per run (timestamp, dataset, source file, rows staged, inserted, updated, removed, unchanged, status) and `change_log.csv` with one line per inserted, updated or removed key (timestamp, dataset, key, change type, old value, new value). A failed validation writes a run line with status `FAILED` and does not touch the history.

**First load:** with no history file, every key is logged as inserted in `load_log.csv`; individual keys are not written to `change_log.csv` (about 42,000 lines with no audit value).

**Exported files for Power BI:** the history CSVs are the files Power BI reads (D1). They use a dot as decimal separator and UTF-8 with BOM (D3).

## D7 - Load order and safeguards (2026-12-26)

**One entry point:** each dataset has a single load macro (`RunProductionLoad`, `RunProcessingLoad`). The history is written only by these macros, always after validation and comparison.

**Order of a run:** check that the run log can be written, load the refinery table, stage, check the file type, validate, compare, check the removal limit, append to `change_log.csv`, save the history, write the run line in `load_log.csv`. The change log is written before the history: if saving the history fails, the next run finds the same changes again, whereas the opposite order could update the history and lose the record of what changed. Both logs share the run timestamp, and change lines count only if the run with that timestamp and dataset has status `SUCCESS`.

**File type check:** the two ANP files have the same layout, so a processing file would pass the D3 validation inside a production load and replace the production history. The name of the volume column must match the dataset (`PRODUÇÃO` or `PROCESSADO`).

**Removal limit:** a load that would remove more than 0.5% of the keys in the history stops with status `FAILED`. Removing keys is legitimate (D4), but a large removal points to an incomplete or outdated file. One month is at least 0.72% of the history in both files, so loading a version one month older than the history is blocked. This share shrinks as the history grows, so the limit must be reviewed by 2032 (about 200 months of data).

**Failed runs:** the history is not touched and the run line has status `FAILED`. `load_log.csv` has one more column than listed in D6, `message`, with the reason. Counts of steps that were not reached are zero.

## D8 - Monthly report rules (2026-12-26)

**Source:** the report reads the two history files (D6), never the staging sheets, so it only shows data that went through a successful load.

**Reference month:** typed by the user in the `Panel` sheet (year and month). A month with no output in the history stops the report with an error.

**Refinery table:** one line per refinery with any output or processing in the year to date, sorted by output in the month: output and processed volume in the month, change in output against the same month of the previous year, output and processed volume year to date, and yield year to date. Refineries are grouped by the key of the lookup table (D3). The change is blank when there was no output a year earlier.

**Yield:** follows D5 (ratio of sums, band from 0.75 to 1.25), applied from January to the reference month. Outside the band the cell is blank. For a month before December, the value and the class can differ from the full-year ones shown in Power BI, which use all months available in the year.

**Total line:** volumes add up all refineries. The yield of the total adds up only the refineries in the band, as in D5, so it is not the ratio of the two volumes shown in the same line.

**Mix table (added 2026-12-26):** one line per product with output in the year to date or in the same month of the previous year, sorted by output in the month: output in the month, share of total output (D5), share in the same month of the previous year, change in percentage points, output and share year to date. It covers all refineries, in or out of the yield band.

**PDF:** saved in `reports/` as `refinery_report_YYYY-MM.pdf`. The month in the file name comes from the report itself, not from the `Panel`, so the name always matches the content. Numbers use a dot for decimals and a comma for thousands on any computer. The notes under the tables explain the yield band, why the total yield is not the ratio of the two totals, and the data source.

**Refinery PDFs (added 2026-12-27):** one PDF per refinery with output in the year to date, saved in `reports/YYYY-MM/`. Each one has the line of the refinery, the line of all refineries as a reference, and the product mix of the refinery. The refinery line is copied from the general report, so both reports always show the same figures. When the refinery has no output in the month, the shares of the month are blank.

**Versioning:** generated PDFs are not versioned, except two samples of 2026-10: the general report and the report of REPLAN, the refinery with the largest output.

## D9 - Data license confirmed (2026-12-27)

**License:** checked on 2026-12-19. The dados.gov.br record of the dataset *Processamento de petróleo e produção de derivados* lists Creative Commons Attribution (no version stated), and both files used here are resources of that record. Decree 8,777/2016 makes federal open data free to use, requiring only credit to the source. Two general notices of the ANP website are more restrictive (a CC BY-ND 3.0 footer for site content, and terms that allow non-profit reproduction with source citation and no use of the ANP mark); the license of the dataset is taken as the one that applies to the files. This is a reading of public sources, not legal advice.

**Impact:** replaces the license paragraph of D2. Raw and processed data can be redistributed with credit to the ANP, a link, the download date and the list of changes. They stay out of the Git history because of their size and monthly replacement; whether the raw files are also published as release assets is decided at the release. Derived data is shared under CC BY 4.0. No ANP logo or visual identity is used, and the project states that it is not affiliated with the ANP.

## D10 - Power BI file format (2026-12-27)

**Format:** the report is developed and versioned as a Power BI project (`.pbip`, Power BI Desktop 2.161.851.0, December 2026). Queries, tables, relationships and measures are stored as text (TMDL) and pages as JSON, so each commit shows what changed. A `.pbix` with the data included is published only as a release asset, for readers who just want to open the report.

**Data in the project folder:** the `.pbip` keeps a local copy of the data in `.pbi/cache.abf`. This file and `localSettings.json` are listed in `.gitignore`, so the repository holds the model without data. After cloning, the reader sets the `DataFolder` parameter to the local `data\` folder and refreshes.

**File settings:** model language and import locale English (United States), automatic date/time off, automatic detection of relationships off.

## D11 - Power BI data model (2026-12-27)

**Sources:** the two history files (D6) and the refinery lookup table (D3), read through the `DataFolder` parameter with explicit column types.

**Tables:**

| Table | Rows | Content |
| --- | --- | --- |
| `fact_production` | 34,931 | One row per month, refinery and product: `month_start`, `refinery_key`, `PRODUTO`, `PRODUÇÃO` |
| `fact_processing` | 7,011 | One row per month, refinery and feedstock: `month_start`, `refinery_key`, `MATÉRIA PRIMA`, `PROCESSADO` |
| `dim_refinery` | 18 | Refinery key and state, from the lookup table |
| `dim_product` | 15 | Product names found in `fact_production` |
| `dim_calendar` | 4,018 | One row per day from 2016-01-01 to the last day of the latest year with data (2026-12-31) |

**Refinery key:** each fact table is merged with the lookup rows of its own source file (`source_file`). Without this filter, the 17 refineries with the same name in both files would match twice and their rows would be duplicated. The published name is not kept in the fact tables of the model, because it differs between the two files for one refinery (D3) and would filter only one of them. It stays in the history files.

**Dates:** `month_start` is the first day of the month, built from `ANO` and `MONTH_NUM`. The calendar has complete years because time intelligence functions need them, so it contains November and December 2026, which have no data. The column `in_data_window` is true up to the last day of the latest month with data and is used to compare equal periods. Month labels follow the source (`JAN` to `DEZ`, D2).

**Relationships:** one-to-many, single direction: `dim_calendar` and `dim_refinery` filter both fact tables, `dim_product` filters `fact_production` only. The two fact tables are not related to each other. Feedstock stays in `fact_processing`, since it has no counterpart in output.

**Not loaded:** the lookup table and the import check query exist only in Power Query.

## D12 - Power BI base measures (2026-12-28)

All measures are explicit and stored in the table `_measures`, which holds no data. The volume columns of the fact tables are hidden, so visuals use the measures only.

| Measure | Definition | Format |
| --- | --- | --- |
| `Output volume` | Sum of `PRODUÇÃO` (m³) | `#,0` |
| `Processed volume` | Sum of `PROCESSADO` over all feedstocks (m³) | `#,0` |
| `Output/processed ratio` | `Output volume` / `Processed volume`, no band applied | `0.000` |
| `Annual ratio` | The same ratio for the full year and all products, whatever month or product is selected. Used only to classify refinery-years | `0.000` |
| `Yield` | Output of the in-band refinery-years / processed volume of the same refinery-years (D5) | `0.000` |
| `Refinery-years in band` | Number of refinery-year pairs with an annual ratio from 0.75 to 1.25 | `0` |
| `Mix share` | Output of the selected products / output of all products, in or out of the band (D5) | `0.0%` |

**Classification:** the band is tested for each refinery-year, never on a total. A total that is in the band can include refineries that are not. The class of a month is the class of its full year, so a month is not excluded for a single unusual value. For the current year the class uses the months available (D5) and can change at the next load.

**Reading `Yield`:** it is shown as a ratio, not as a percentage, because it is not an efficiency limited to 100% (D1). It is blank when no selected refinery-year is in the band. For a refinery over several years, it covers only its in-band years. With a product selected, it is the volume of that product per volume processed in the in-band refinery-years.

## D13 - Power BI time intelligence (2026-12-28)

**Reference month:** the last month with data in the selection. With nothing selected, or with the current year selected, it is the latest month loaded. Months after it (November and December 2026) are blank in every time measure.

**Equal periods:** comparisons with the previous year shift only the dates that have data (`in_data_window`, D11). The first ten months of 2026 are compared with the first ten months of 2025 (+2.1%), not with the whole of 2025, which would show a fall of 14.4%.

| Measure | Definition |
| --- | --- |
| `Output YTD`, `Processed YTD` | Volume from January to the reference month |
| `Output PY`, `Output vs PY %` | Same period of the previous year, and change. The change is blank when more than one year is selected |
| `Output YTD PY`, `Output YTD vs PY %` | January to the same month of the previous year, and change |
| `Output 12M`, `Output 12M vs PY %` | Twelve months ending in the reference month, and change against the twelve months before them. Blank until December 2016, when the first full window is available |
| `Yield YTD`, `Yield YTD PY` | Yield from January to the reference month, and the same for the previous year |
| `Mix share PY`, `Mix share change (pp)` | Share in the same period of the previous year, and difference in percentage points. The difference is blank when more than one year is selected |

**Two yields:** `Yield` (D12) covers the selected period and takes the class of each refinery from its full year. `Yield YTD` classifies each refinery on its volumes from January to the reference month, as the monthly PDF does (D8), so both documents show the same figure for the same month. In December, and in the latest month loaded, the YTD figure equals the annual yield. In other months the two can differ, and each visual states which one it shows.

## D14 - Power BI pages (2026-12-29)

The report has seven pages, designed for 1920 x 1080 except the tooltip. Titles and labels are in English and source terms stay as published (D2).

| Page | Question it answers | Main content |
| --- | --- | --- |
| `Overview` | How much is produced, and at what yield? | Four cards, output by month, yield by year, output by refinery |
| `Yield` | Which refineries yield more, and since when? | Refinery by year table, `Yield` and `Yield YTD` by month, reading notes |
| `Yield breakdown` | Where does the yield come from? | Decomposition from the total to refinery, product and month |
| `Product mix` | How is output divided among products? | Mix by year (share or volume), change in percentage points, monthly share of one product |
| `Refinery detail` | What does one refinery look like? | Drill-through page, hidden from the page menu |
| `Refinery tooltip` | What is behind one cell of the yield table? | Tooltip page (480 x 396), hidden from the page menu |
| `Data checks` | Do the numbers match the source? | Totals and checks against the published files |

**Yield wording:** pages that show yield define it as "m³ produced per m³ processed". It compares volumes and can exceed 1, so it is not presented as an efficiency (D1).

**Yield by product:** the volume of one product per volume processed in the refinery. The products of a refinery add up to its yield. The source does not link a product to a type of crude oil, so the lowest level is one product, in one refinery, in one month. This is different from `Mix share`, which divides by total output.

**Trend:** monthly charts open with the monthly values only, and a button adds the 12-month trend. The trend is a rolling 12-month figure, not a straight line: a straight line would suggest steady growth, while output has been flat since late 2023.

**Partial year:** 2026 has data through October. It is marked with an asterisk where it appears next to full years, and it is compared only with the same months of 2025 (D13).

**Color:** blue is the main color. Copper marks the lowest and highest values, falls, and yields below 1. In the yield table, blue and copper mean above and below 1, not good and bad, and the legend says so. The colors, fonts, borders and shadows come from the theme file `powerbi/theme/anp_dark_theme.json`.

**Source note:** every main page names the ANP as the source and states that the project is not affiliated with it (D9). No ANP logo is used.

## D15 - Measures for the pages (2026-12-31)

These measures support the pages in D14. The base definitions (D12, D13) do not change.

**Product groups:** `dim_product` has a column `product_group` with the six largest products and `OTHER` for the remaining nine (8.3% of output in 2026). It is used only where all products share one chart. The published product names are kept in `PRODUTO`.

| Measure | Definition |
| --- | --- |
| `Output trend`, `Mix share trend` | Rolling 12-month monthly average of output, and rolling 12-month share. Blank unless the trend button is on (`trend_button`, a table with no relationships) |
| `Mix share 12M` | Product output over 12 months / total output over the same 12 months. It is not the average of 12 monthly shares |
| `Output low`, `Output high`, `Mix share low`, `Mix share high` | The value of the month with the lowest or highest figure among the months shown. Blank in all other months |
| `Yield low or high` | The same for the years with the lowest and highest yield |
| `Yield all years` | Yield of the whole period, used as a reference line |
| `Yield all refineries`, `Mix share all refineries` | The same measure without the refinery filter, used to compare one refinery with the total |
| `Refinery share YTD`, `Refinery rank YTD` | Share of national output from January to the reference month, and position among all refineries |
| `Refineries with output` | Refineries with output above zero in the selection |
| `Selected refinery`, `Data through` | Texts for titles |

**Lowest and highest:** when several months share the lowest or highest value, the first one is marked. For refineries that stopped producing, the lowest month can be zero.
