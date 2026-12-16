# Data Quality Studio

**Live app:** [Open Data Quality Studio](https://dataqualitystudio.streamlit.app/)

A local-first data-quality dashboard for analysts and data stewards. Upload an Excel workbook or CSV file from your browser and get immediate quality scores, table summaries, issue diagnostics, rule evidence, data previews, and an Excel report. Analysis does **not** use an external AI model or external data API. The hosted app processes uploaded files on Streamlit's server; run it locally and follow your organization's data-handling rules for sensitive data.

## Quick start

**Windows:** Install Python 3.10+ from python.org (enable *Add Python to PATH*), then double-click `start_windows.bat`.

**macOS/Linux:** Install Python 3.10+, unzip the folder, then run in Terminal:

```bash
cd data_quality_studio
./start_mac_linux.sh
```

Both scripts create a local `.venv`, install dependencies (requires internet **once** to download packages), and launch a browser at **http://127.0.0.1:8501**. Alternatively, run `pip install -r requirements.txt` and `python -m streamlit run app.py` from this folder.

Use **Load synthetic demo** to try the dashboard without uploading a file. Stop the server with Ctrl+C in the terminal.

## Quality checks

| Dimension | Check | Rule score interpretation |
| --- | --- | --- |
| Completeness | Empty, null, whitespace-only values per column | Nonblank rows / total rows |
| Uniqueness | Exact duplicate rows (first occurrence allowed) | Unique records / total records |
| Uniqueness | Optional user-selected single or composite key: present and unique | Key-valid rows / total rows |
| Consistency | Excel cell type differs from dominant type in each column | Dominant-type cells / populated cells |
| Consistency | Leading/trailing spaces in text | Trimmed text cells / text cells |
| Validity | Basic syntax of columns with email-like names | Well-formed emails / populated emails |
| Review only | Placeholder-like values (`N/A`, `unknown`, etc.), auto-generated column names | Listed as issues, not scored |

Rules with zero eligible observations are not scored. A score of 100% indicates the **applicable built-in tests passed**, not that the data are accurate, suitable for a particular use, or complete against an external source.

- **Sheet score:** simple arithmetic mean of its applicable rule-level pass rates (0–100%).
- **Workbook score:** simple arithmetic mean of scored sheet scores. All scored worksheets contribute equally, not proportionally to size or rule count.
- The scoring structure is compatible with the table-then-product aggregation method described in the Government of Alberta *Data Quality Scoring Framework*. These default detection rules, thresholds, and checks are **prototype choices, not approved organizational standards**.
- Status of a column or worksheet with no eligible rules: **Not evaluated**. Empty workbooks never receive an invented perfect score.

## Supported files and constraints

- `.csv`, `.xlsx`, `.xls` and `.xlsm` files; up to 100 MB. CSV files are streamed up to 500,000 data rows and 150 columns. Excel workbooks support up to 20 sheets, with 100,000 data rows and 150 columns per sheet. The hosting platform may impose a lower upload or memory limit.
- For Excel workbooks, choose which worksheets to analyze. Dashboard, overview, comparison, chart, report, and summary tabs are excluded from the initial selection when their names match; review the selection because sheet names alone cannot determine whether a tab contains source data. Header rows are suggested from the first 10 rows of each selected sheet and can be adjusted. CSV files use the first row as headers and must use UTF-8 text. Multi-row tables, embedded subtotals, hidden metadata, and merged headers may need preparation.
- Only the parsed value table is checked; cell formulas, styles, charts, comments, sheet protection, hidden rows, external connections, relationships between sheets, and macros are **not validated**. For formulas, pandas/openpyxl may read only cached results; missing cached results may appear blank. **No macros are executed.**
- Exact duplicates use a strict same-value, same-type check; case and whitespace differences are meaningful. Unexpected repeats are diagnostic, not automatic deletion requests.
- Excel email syntax check is intentionally simple and does not verify deliverability.
- A high score is not proof of compliance or of privacy, accuracy, timeliness, referential integrity or business rule satisfaction. More checks require schema or domain-specific definitions.
- File uploader and report are processed inside the Streamlit Python server. Large CSVs use a temporary index of keyed fingerprints for duplicate and distinct-value checks; the index is removed after analysis, and source rows are not written to disk. A local server binds only to `127.0.0.1` by default; never expose it publicly. Hosted deployments process uploaded data on the hosting server. Respect applicable information classification and endpoint rules, and do not upload protected data to a hosted app without authorization.

## Report

The **Download complete Excel quality report** button returns a new workbook with Overview, Sheet scores, Issues, Column profiles, and Rule results. It does not include the underlying uploaded rows. Examples of rows with issues use 1-based Excel row numbers based on each worksheet's selected header row. One row may be affected by multiple checks. Exported text is escaped from formula execution by the Excel writer.

## Automated checks

```bash
python -m pytest -q
```

The included `sample_data_quality.xlsx` contains **synthetic data only**, including deliberate missing data, duplicates, inconsistent types, whitespace and invalid emails. Uploaded files are not written to disk by the app.
