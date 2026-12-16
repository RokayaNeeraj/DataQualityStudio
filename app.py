"""Data Quality Studio — run with `streamlit run app.py`."""
from __future__ import annotations

from pathlib import Path
import pandas as pd
import streamlit as st
from quality_engine import (
    MAX_FILE_BYTES,
    MAX_CSV_ROWS,
    MAX_ROWS,
    analyze_csv,
    analyze_frames,
    excel_sheet_names,
    export_report,
    read_csv_preview,
    read_excel,
    suggest_data_sheets,
    suggest_header_rows,
)

st.set_page_config(page_title="Data Quality Studio", page_icon="📊", layout="wide", initial_sidebar_state="expanded")


@st.cache_data(show_spinner=False)
def _csv_preview(data: bytes) -> pd.DataFrame:
    return read_csv_preview(data)


@st.cache_data(show_spinner=False)
def _csv_analysis(data: bytes, selected_keys: tuple[str, ...]) -> dict:
    return analyze_csv(data, {"CSV": list(selected_keys)})


@st.cache_data(show_spinner=False)
def _excel_sheet_names(data: bytes, filename: str) -> list[str]:
    return excel_sheet_names(data, filename)


@st.cache_data(show_spinner=False)
def _excel_header_rows(data: bytes, filename: str, sheet_names: tuple[str, ...]) -> dict[str, int]:
    return suggest_header_rows(data, filename, list(sheet_names))


@st.cache_data(show_spinner=False)
def _workbook_data(
    data: bytes,
    filename: str,
    sheet_names: tuple[str, ...] | None = None,
    header_rows: tuple[tuple[str, int], ...] = (),
) -> dict[str, pd.DataFrame]:
    selected = list(sheet_names) if sheet_names is not None else None
    return read_excel(data, filename, selected, dict(header_rows))

st.markdown("""
<style>
  :root { color-scheme: light; }
  .stApp {background: #f6f8fc;}
  .block-container {max-width: 1380px; padding-top: 2rem; padding-bottom: 3rem;}
  section[data-testid="stSidebar"] {background: #10263d;}
  section[data-testid="stSidebar"] * {color: #f2f7fb !important;}
  section[data-testid="stSidebar"] input, section[data-testid="stSidebar"] select {color: #163047 !important;}
  section[data-testid="stSidebar"] [data-testid="stFileUploader"] *,
  section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"],
  section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"] * {color: #163047 !important;}
  .hero {background: linear-gradient(112deg,#0e2a45,#175a67); border-radius: 18px;
    padding: 28px 36px; color: white; margin-bottom: 24px; box-shadow: 0 10px 26px rgba(12,45,69,.12);}
  .eyebrow {letter-spacing:.16em; text-transform:uppercase; font-weight:700; color:#8cdbcc; font-size:.8rem;}
  .hero h1 {margin:7px 0 4px;color: #fff; font-size: 2.5rem; letter-spacing: -.03em;}
  .hero p {color:#d5e6ec; font-size:1.07rem; margin: 0;}
  .tiny {font-size:.86rem; color:#667b90;}
  .stMetric {background:#fff; border:1px solid #e4ebf1; border-radius:14px; padding:18px 20px; min-height:140px;}
  div[data-testid="stMetricValue"] {font-size: 2rem; color:#133f50;}
  [data-testid="stTabs"] button {font-weight:700;}
</style>
""", unsafe_allow_html=True)

st.markdown('''<div class="hero"><div class="eyebrow">LOCAL-FIRST · EXCEL + CSV PROFILING</div>
<h1>Data Quality Studio</h1><p>Find the data issues hiding in your spreadsheets — with transparent, repeatable checks.</p></div>''', unsafe_allow_html=True)

with st.sidebar:
    st.markdown("## 🗂️ Workbook setup")
    st.caption("Analysis runs in this app's Python process; no cloud AI or external API calls are used.")
    st.caption("CSV analysis streams rows and uses temporary keyed fingerprints for duplicate checks; the source CSV is not stored on disk.")
    upload = st.file_uploader("Choose an Excel workbook or CSV file", type=["xlsx", "xlsm", "xls", "csv"], help=f"Up to 100 MB; CSVs stream up to {MAX_CSV_ROWS:,} rows; Excel files support up to 20 sheets and 100,000 rows per sheet; 150 columns")
    use_demo = st.button("✨ Load synthetic demo", width="stretch")
    if use_demo:
        st.session_state["demo"] = True
    if upload is not None:
        st.session_state["demo"] = False
    st.divider()
    st.markdown("**Scoring method**")
    st.caption("Each rule earns a pass rate. The sheet score averages its applicable rule scores; the workbook score equally averages scored sheets. Sheets without rules are excluded.")
    st.caption("Rules check nonblank values, data type consistency, edge whitespace, exact duplicate records and basic email format. Optional key checks can be added below.")
    st.divider()
    st.caption("🔒 Run on your own device for local processing; hosted deployments process data on their server. Follow your organization's data-handling rules.")

if upload is None and not st.session_state.get("demo", False):
    a,b,c=st.columns(3)
    with a:        st.info("**01 · Upload**\n\nSelect an Excel workbook or CSV file to assess its data.")
    with b:
        st.info("**02 · Inspect**\n\nView a quality score and column-level evidence.")
    with c:
        st.info("**03 · Export**\n\nDownload an Excel report of rules and findings.")
    st.markdown("#### What this tool checks")
    st.markdown("Missing and whitespace-only cells · exact duplicate rows · inconsistent cell types · leading/trailing spaces · email syntax · missing/duplicated optional business keys · placeholder values such as `N/A` (review only).")
    st.stop()

try:
    csv_data: bytes | None = None
    row_offsets: dict[str, int] = {}
    if upload is not None:
        raw = upload.getvalue()
        if len(raw) > MAX_FILE_BYTES:
            raise ValueError("File exceeds the 100 MB limit.")
        if upload.name.lower().endswith(".csv"):
            csv_data = raw
            frames = {"CSV": _csv_preview(raw)}
        else:
            available_sheets = _excel_sheet_names(raw, upload.name)
            selected_sheets = st.multiselect(
                "Worksheets to analyze",
                available_sheets,
                default=suggest_data_sheets(available_sheets),
                help="Dashboard and chart tabs are excluded by default when their names suggest they are reports. Change the selection to include any worksheet.",
            )
            if not selected_sheets:
                st.warning("Select at least one worksheet to analyze.")
                st.stop()
            suggested_headers = _excel_header_rows(raw, upload.name, tuple(selected_sheets))
            header_rows = {}
            with st.expander("Header row settings", expanded=False):
                st.caption("Header rows are suggested from the first 10 rows of each selected worksheet. Adjust if the column names are elsewhere.")
                for sheet_name in selected_sheets:
                    header_rows[sheet_name] = st.number_input(
                        f"Header row — {sheet_name}",
                        min_value=1,
                        max_value=MAX_ROWS + 1,
                        value=suggested_headers[sheet_name],
                        step=1,
                        key=f"header_row_{upload.name}_{sheet_name}",
                    )
            frames = _workbook_data(raw, upload.name, tuple(selected_sheets), tuple(header_rows.items()))
            row_offsets = {name: row - 1 for name, row in header_rows.items()}
        label = upload.name
    else:
        demo_path = Path(__file__).with_name("sample_data_quality.xlsx")
        frames = read_excel(demo_path.read_bytes(), demo_path.name)
        label = "Synthetic example — no real person or organization data"
except ValueError as exc:
    st.error(str(exc))
    st.stop()

st.markdown(f"#### 📁 {label}")
st.caption(f"{len(frames)} data table(s). Row examples use the selected header row; findings are heuristics and do not establish fitness for use.")
with st.expander("⚙️ Optional: choose business-key columns", expanded=False):
    st.caption("Use key fields to check that a record identifier is present and unique; duplicate-looking values may be legitimate in other columns.")
    keys = {}
    for sheet_name, df in frames.items():
        possible = list(dict.fromkeys(map(str, df.columns)))
        if possible:
            keys[sheet_name] = st.multiselect(f"Unique key for {sheet_name}", possible, key=f"keys_{label}_{sheet_name}")

try:
    with st.spinner("Streaming and profiling CSV..." if csv_data is not None else "Profiling workbook..."):
        if csv_data is not None:
            result = _csv_analysis(csv_data, tuple(keys.get("CSV", [])))
        else:
            result = analyze_frames(frames, keys, row_offsets)
except ValueError as exc:
    st.error(str(exc))
    st.stop()

score = result["score"]
issue_frame = result["issues"]
sheet_frame = result["sheets"]
score_display = f"{score:.1f}%" if score is not None else "N/A"
metric_cols = st.columns(5)
values = [("Overall quality", score_display), ("Sheets", str(len(frames))),
          ("Rows", f"{int(sheet_frame['Rows'].sum()):,}"),
          ("Missing cells", f"{int(sheet_frame['Missing cells'].sum()):,}"),
          ("Flags found", str(len(issue_frame)))]
for col, (title, val) in zip(metric_cols, values):
    with col:
        st.metric(title, val)
if score is None:
    st.warning("No applicable scoring rules found. Add data to calculate a score.")
else:
    st.progress(min(1.0, score / 100), text=f"Workbook rule-based pass rate: {score:.2f}%")

names = ["Overview", "Issues", "Column profiles", "Rules & scoring", "Data preview"]
tabs = st.tabs(names)
with tabs[0]:
    x, y = st.columns([1.25, 1])
    with x:
        st.subheader("Worksheet scorecard")
        st.dataframe(sheet_frame, width="stretch", hide_index=True)
    with y:
        st.subheader("Issue breakdown")
        if issue_frame.empty:
            st.success("No heuristic issues detected in the selected workbook.")
        else:
            counts = issue_frame.groupby("Dimension").size().sort_values(ascending=False)
            st.bar_chart(counts, color="#177b8b", horizontal=True)
    st.caption("⚠️ A high score is not proof of accuracy, completeness of expected records, regulatory compliance, or correct business meaning. Scores are based only on the rules that applied.")
with tabs[1]:
    st.subheader("Findings & suggested corrections")
    if issue_frame.empty:
        st.success("No issues flagged by the implemented checks.")
    else:
        a, b = st.columns(2)
        with a:
            by_severity = st.multiselect("Severity", ["High", "Medium", "Low"], default=["High", "Medium", "Low"])
        with b:
            by_sheet = st.multiselect("Worksheet", list(frames), default=list(frames))
        filtered = issue_frame[issue_frame["Severity"].isin(by_severity) & issue_frame["Sheet"].isin(by_sheet)]
        st.dataframe(filtered, width="stretch", hide_index=True, height=430)
        st.caption("Rows affected counts failing records for each check; one record may appear in multiple findings.")
with tabs[2]:
    st.subheader("Field-level diagnostics")
    st.dataframe(result["columns"], width="stretch", hide_index=True, height=460)
with tabs[3]:
    st.subheader("Every scored rule")
    st.dataframe(result["rules"], width="stretch", hide_index=True, height=450)
    st.caption("Rule score = passing eligible checks ÷ eligible checks × 100. Sheet score = unweighted mean of its rule scores. Workbook score = unweighted mean of scored sheet scores. These are baseline heuristic rules, not the organization's approved business validations.")
with tabs[4]:
    selected = st.selectbox("View worksheet", list(frames))
    preview = frames[selected].head(100).copy()
    for column in preview.columns:
        if preview[column].dtype == object:
            preview[column] = preview[column].map(lambda x: "" if pd.isna(x) else str(x))
    st.dataframe(preview, width="stretch", hide_index=False, height=430)
    st.caption("Preview limited to the first 100 data rows. Original spreadsheets are not modified.")

st.divider()
st.subheader("Export results")
report_bytes = export_report(result)
st.download_button("⬇ Download complete Excel quality report", data=report_bytes,
                   file_name="data_quality_report.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                   type="primary", width="stretch")
st.caption("Report includes Overview, Sheet scores, Issues, Column profiles and Rule results. No source data is embedded in the export.")
