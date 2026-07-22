# -*- coding: utf-8 -*-
"""Streamlit interface for the existing BOE PDF extraction engine.

The original Extract_BoE_2026.py file is imported and used without modification.
This file adds only the web interface, upload/download workflow, and validation.
"""

from __future__ import annotations

import contextlib
import hashlib
import io
import re
import tempfile
import threading
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl import load_workbook

import Extract_BoE_2026 as extractor


APP_TITLE = "BOE Intelligence Studio"
MAX_FILE_SIZE_MB = 50
_EXTRACTOR_LOCK = threading.Lock()


@dataclass
class CheckResult:
    label: str
    status: str
    detail: str


@dataclass
class ExtractionResult:
    source_name: str
    source_size: int
    source_hash: str
    output_name: str
    output_bytes: bytes
    page_count: int
    pages_with_text: int
    table_count: int
    port_code: Optional[str]
    be_no: Optional[str]
    be_date: Optional[str]
    exchange_rate: Optional[float]
    document_be_id: Optional[str]
    header_item_count: Optional[int]
    extracted_item_count: int
    invoice_complete_count: int
    duty_complete_count: int
    complete_join_count: int
    checks: List[CheckResult] = field(default_factory=list)
    preview: pd.DataFrame = field(default_factory=pd.DataFrame)
    summary: pd.DataFrame = field(default_factory=pd.DataFrame)
    mapping_sheet: Optional[str] = None
    technical_log: str = ""
    error: Optional[str] = None

    @property
    def warning_count(self) -> int:
        return sum(1 for c in self.checks if c.status == "warning")

    @property
    def fail_count(self) -> int:
        return sum(1 for c in self.checks if c.status == "fail")

    @property
    def pass_count(self) -> int:
        return sum(1 for c in self.checks if c.status == "pass")

    @property
    def quality_score(self) -> int:
        if not self.checks:
            return 0
        weights = {"pass": 1.0, "warning": 0.45, "fail": 0.0}
        score = sum(weights.get(c.status, 0.0) for c in self.checks) / len(self.checks)
        return round(score * 100)


st.set_page_config(
    page_title=APP_TITLE,
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)


CUSTOM_CSS = """
<style>
    .stApp {
        background: radial-gradient(circle at 15% 0%, rgba(45, 212, 191, 0.10), transparent 26%),
                    radial-gradient(circle at 90% 10%, rgba(59, 130, 246, 0.11), transparent 30%);
    }
    .block-container {
        max-width: 1500px;
        padding-top: 1.4rem;
        padding-bottom: 3rem;
    }
    .hero {
        padding: 1.45rem 1.55rem;
        border: 1px solid rgba(148, 163, 184, 0.28);
        border-radius: 22px;
        background: linear-gradient(135deg, rgba(15, 23, 42, 0.96), rgba(30, 64, 175, 0.90));
        box-shadow: 0 18px 45px rgba(15, 23, 42, 0.18);
        margin-bottom: 1.15rem;
    }
    .hero h1 {
        color: white;
        margin: 0;
        font-size: 2.05rem;
        letter-spacing: -0.03em;
    }
    .hero p {
        color: rgba(226, 232, 240, 0.92);
        margin: 0.55rem 0 0 0;
        max-width: 920px;
        font-size: 1.02rem;
    }
    .hero-badge {
        display: inline-block;
        margin-top: 0.8rem;
        padding: 0.35rem 0.65rem;
        border-radius: 999px;
        color: #d1fae5;
        background: rgba(16, 185, 129, 0.17);
        border: 1px solid rgba(110, 231, 183, 0.28);
        font-size: 0.82rem;
        font-weight: 700;
    }
    .info-card {
        border: 1px solid rgba(148, 163, 184, 0.25);
        border-radius: 16px;
        padding: 1rem 1.05rem;
        background: rgba(255, 255, 255, 0.72);
        box-shadow: 0 8px 22px rgba(15, 23, 42, 0.05);
        min-height: 116px;
    }
    @media (prefers-color-scheme: dark) {
        .info-card { background: rgba(15, 23, 42, 0.55); }
    }
    .info-card .eyebrow {
        text-transform: uppercase;
        letter-spacing: 0.08em;
        font-size: 0.70rem;
        font-weight: 800;
        opacity: 0.64;
        margin-bottom: 0.35rem;
    }
    .info-card .value {
        font-size: 1.18rem;
        font-weight: 800;
        margin-bottom: 0.25rem;
    }
    .info-card .note {
        opacity: 0.72;
        font-size: 0.88rem;
        line-height: 1.35;
    }
    .result-title {
        padding: 0.85rem 1rem;
        border-radius: 14px;
        border: 1px solid rgba(148, 163, 184, 0.24);
        background: rgba(148, 163, 184, 0.08);
        margin-top: 0.4rem;
        margin-bottom: 0.7rem;
    }
    .status-pass, .status-warning, .status-fail {
        display: inline-block;
        padding: 0.18rem 0.48rem;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.74rem;
        letter-spacing: 0.03em;
    }
    .status-pass { color: #047857; background: rgba(16, 185, 129, 0.14); }
    .status-warning { color: #b45309; background: rgba(245, 158, 11, 0.16); }
    .status-fail { color: #b91c1c; background: rgba(239, 68, 68, 0.14); }
    div[data-testid="stFileUploader"] {
        border: 1px dashed rgba(59, 130, 246, 0.48);
        border-radius: 18px;
        padding: 0.4rem 0.7rem;
        background: rgba(59, 130, 246, 0.035);
    }
    div.stButton > button, div.stDownloadButton > button {
        border-radius: 12px;
        font-weight: 750;
        min-height: 2.75rem;
    }
    [data-testid="stMetric"] {
        border: 1px solid rgba(148, 163, 184, 0.20);
        border-radius: 14px;
        padding: 0.75rem 0.85rem;
        background: rgba(148, 163, 184, 0.05);
    }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


def human_size(size_bytes: int) -> str:
    value = float(size_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024 or unit == "GB":
            return f"{value:.1f} {unit}" if unit != "B" else f"{int(value)} B"
        value /= 1024
    return f"{size_bytes} B"


def safe_uploaded_name(name: str) -> str:
    base = Path(name).name
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", base)
    return cleaned or "uploaded_boe.pdf"


def inspect_pdf(pdf_path: Path) -> Tuple[int, int, int]:
    page_count = 0
    pages_with_text = 0
    table_count = 0
    with pdfplumber.open(str(pdf_path)) as pdf:
        page_count = len(pdf.pages)
        for page in pdf.pages:
            text = extractor.safe_text_from_page(page)
            if len(re.sub(r"\s+", "", text)) >= 60:
                pages_with_text += 1
            table_count += len(extractor.safe_tables_from_page(page))
    return page_count, pages_with_text, table_count


def cell_value(ws, row: int, column: int) -> Any:
    return ws.cell(row=row, column=column).value


def workbook_to_frames(output_bytes: bytes) -> Tuple[pd.DataFrame, pd.DataFrame, Optional[str]]:
    wb = load_workbook(io.BytesIO(output_bytes), data_only=False, read_only=True)
    try:
        item_ws = wb["Item_Wise_Duty"]
        headers = [cell_value(item_ws, 3, col) for col in range(1, item_ws.max_column + 1)]
        item_rows: List[List[Any]] = []
        for row_no in range(4, item_ws.max_row + 1):
            row = [cell_value(item_ws, row_no, col) for col in range(1, item_ws.max_column + 1)]
            if any(value not in (None, "") for value in row):
                item_rows.append(row)
        preview = pd.DataFrame(item_rows, columns=headers)

        summary_ws = wb["Summary"]
        summary_rows: List[Dict[str, Any]] = []
        for row_no in range(4, summary_ws.max_row + 1):
            field_name = cell_value(summary_ws, row_no, 1)
            field_value = cell_value(summary_ws, row_no, 2)
            if field_name not in (None, ""):
                summary_rows.append({"Field": field_name, "Value": field_value})
        summary = pd.DataFrame(summary_rows)

        mapping_sheets = [name for name in wb.sheetnames if re.fullmatch(r"Mapping_v\d+", name, re.I)]
        mapping_sheet = mapping_sheets[-1] if mapping_sheets else None
        return preview, summary, mapping_sheet
    finally:
        wb.close()


def get_nonempty_count(df: pd.DataFrame, columns: List[str]) -> int:
    if df.empty or not all(col in df.columns for col in columns):
        return 0
    mask = pd.Series(True, index=df.index)
    for col in columns:
        mask &= df[col].notna() & (df[col].astype(str).str.strip() != "")
    return int(mask.sum())


def values_close(left: Any, right: Any, tolerance: float = 1.0) -> bool:
    try:
        return abs(float(left) - float(right)) <= tolerance
    except (TypeError, ValueError):
        return False


def build_checks(
    result: ExtractionResult,
    preview: pd.DataFrame,
) -> List[CheckResult]:
    checks: List[CheckResult] = []

    if result.page_count > 0:
        checks.append(CheckResult("PDF opened", "pass", f"{result.page_count} page(s) read successfully."))
    else:
        checks.append(CheckResult("PDF opened", "fail", "No readable pages were found."))

    text_ratio = result.pages_with_text / result.page_count if result.page_count else 0
    if text_ratio >= 0.75:
        checks.append(CheckResult("Text layer", "pass", f"Readable text detected on {result.pages_with_text}/{result.page_count} pages."))
    elif text_ratio > 0:
        checks.append(CheckResult("Text layer", "warning", f"Readable text detected on only {result.pages_with_text}/{result.page_count} pages. Some pages may be scanned."))
    else:
        checks.append(CheckResult("Text layer", "fail", "No usable text layer detected. The original extractor does not perform OCR."))

    if result.table_count > 0:
        checks.append(CheckResult("PDF tables", "pass", f"Detected {result.table_count} table structure(s)."))
    else:
        checks.append(CheckResult("PDF tables", "fail", "No table structures were detected for the fixed-layout extractor."))

    header_fields = {
        "Port Code": result.port_code,
        "BE No": result.be_no,
        "BE Date": result.be_date,
        "Document BE ID": result.document_be_id,
    }
    missing_header = [name for name, value in header_fields.items() if value in (None, "")]
    if not missing_header:
        checks.append(CheckResult("Header identification", "pass", "All principal BOE header fields were found."))
    elif len(missing_header) <= 2:
        checks.append(CheckResult("Header identification", "warning", "Missing: " + ", ".join(missing_header) + "."))
    else:
        checks.append(CheckResult("Header identification", "fail", "Missing: " + ", ".join(missing_header) + "."))

    if result.exchange_rate is not None:
        checks.append(CheckResult("Exchange rate", "pass", f"Exchange rate extracted: {result.exchange_rate:,.4f}."))
    else:
        checks.append(CheckResult("Exchange rate", "warning", "Exchange rate was not found; Amount INR may remain blank."))

    if result.extracted_item_count > 0:
        checks.append(CheckResult("Item extraction", "pass", f"Extracted {result.extracted_item_count} item(s)."))
    else:
        checks.append(CheckResult("Item extraction", "fail", "No item rows were extracted."))

    if result.header_item_count is None:
        checks.append(CheckResult("Header item count", "warning", "The item total stated in the BOE header was not found."))
    elif result.header_item_count == result.extracted_item_count:
        checks.append(CheckResult("Item-count reconciliation", "pass", f"Header and extracted counts both equal {result.extracted_item_count}."))
    else:
        checks.append(CheckResult("Item-count reconciliation", "fail", f"Header count is {result.header_item_count}, but {result.extracted_item_count} item(s) were extracted."))

    if result.extracted_item_count:
        join_ratio = result.complete_join_count / result.extracted_item_count
        if join_ratio >= 0.95:
            checks.append(CheckResult("Invoice-duty join", "pass", f"Complete invoice and duty values found for {result.complete_join_count}/{result.extracted_item_count} items."))
        elif join_ratio >= 0.70:
            checks.append(CheckResult("Invoice-duty join", "warning", f"Complete invoice and duty values found for {result.complete_join_count}/{result.extracted_item_count} items."))
        else:
            checks.append(CheckResult("Invoice-duty join", "fail", f"Only {result.complete_join_count}/{result.extracted_item_count} items contain both invoice and duty values."))

    critical_columns = ["Item SNo", "CTH", "Description", "Quantity", "Amount"]
    available_critical = [col for col in critical_columns if col in preview.columns]
    missing_cells = 0
    if not preview.empty and available_critical:
        missing_cells = int(preview[available_critical].isna().sum().sum())
        blank_strings = int((preview[available_critical].astype(str).apply(lambda s: s.str.strip()) == "").sum().sum())
        missing_cells += blank_strings
    if preview.empty:
        checks.append(CheckResult("Critical item fields", "fail", "No item data is available for field validation."))
    elif missing_cells == 0 and len(available_critical) == len(critical_columns):
        checks.append(CheckResult("Critical item fields", "pass", "Item serial, CTH, description, quantity, and amount are populated."))
    else:
        checks.append(CheckResult("Critical item fields", "warning", f"Detected {missing_cells} missing or blank values across critical item fields."))

    calculation_mismatches = 0
    if not preview.empty and {"Amount", "Exchange Rate", "Amount INR"}.issubset(preview.columns):
        for _, row in preview.iterrows():
            amount = row.get("Amount")
            rate = row.get("Exchange Rate")
            amount_inr = row.get("Amount INR")
            if pd.notna(amount) and pd.notna(rate) and pd.notna(amount_inr):
                expected = float(amount) * float(rate)
                if not values_close(expected, amount_inr, tolerance=max(1.0, abs(expected) * 0.0001)):
                    calculation_mismatches += 1
    if calculation_mismatches == 0:
        checks.append(CheckResult("Amount conversion", "pass", "No mismatch detected in Amount × Exchange Rate calculations."))
    else:
        checks.append(CheckResult("Amount conversion", "warning", f"Detected {calculation_mismatches} Amount INR calculation mismatch(es)."))

    if result.mapping_sheet:
        checks.append(CheckResult("Mapping template", "pass", f"Created {result.mapping_sheet} with the original dropdown rules."))
    else:
        checks.append(CheckResult("Mapping template", "fail", "No Mapping_v sheet was created."))

    return checks


def process_uploaded_pdf(uploaded_name: str, uploaded_bytes: bytes) -> ExtractionResult:
    source_name = safe_uploaded_name(uploaded_name)
    source_hash = hashlib.sha256(uploaded_bytes).hexdigest()

    empty_result = ExtractionResult(
        source_name=source_name,
        source_size=len(uploaded_bytes),
        source_hash=source_hash,
        output_name="BOE.xlsx",
        output_bytes=b"",
        page_count=0,
        pages_with_text=0,
        table_count=0,
        port_code=None,
        be_no=None,
        be_date=None,
        exchange_rate=None,
        document_be_id=None,
        header_item_count=None,
        extracted_item_count=0,
        invoice_complete_count=0,
        duty_complete_count=0,
        complete_join_count=0,
    )

    if not uploaded_bytes.startswith(b"%PDF"):
        empty_result.error = "The uploaded file does not have a valid PDF signature."
        return empty_result

    if len(uploaded_bytes) > MAX_FILE_SIZE_MB * 1024 * 1024:
        empty_result.error = f"The file exceeds the {MAX_FILE_SIZE_MB} MB application limit."
        return empty_result

    try:
        with tempfile.TemporaryDirectory(prefix="boe_streamlit_") as tmp:
            work_dir = Path(tmp)
            input_dir = work_dir / "input"
            output_dir = work_dir / "output"
            input_dir.mkdir(parents=True, exist_ok=True)
            output_dir.mkdir(parents=True, exist_ok=True)
            pdf_path = input_dir / source_name
            pdf_path.write_bytes(uploaded_bytes)

            page_count, pages_with_text, table_count = inspect_pdf(pdf_path)
            port_code, be_no, be_date, document_be_id, header_item_count = extractor.extract_header_from_first_page_table(pdf_path)
            exchange_rate = extractor.extract_exchange_rate(pdf_path)

            log_buffer = io.StringIO()
            with _EXTRACTOR_LOCK:
                old_output_folder = extractor.OUTPUT_FOLDER
                try:
                    extractor.OUTPUT_FOLDER = output_dir
                    with contextlib.redirect_stdout(log_buffer), contextlib.redirect_stderr(log_buffer):
                        output_path = extractor.process_one_pdf(pdf_path)
                finally:
                    extractor.OUTPUT_FOLDER = old_output_folder

            if output_path is None or not output_path.exists():
                raise RuntimeError("The original extraction engine did not create an Excel file.")

            output_bytes = output_path.read_bytes()
            preview, summary, mapping_sheet = workbook_to_frames(output_bytes)
            extracted_item_count = len(preview)

            invoice_complete_count = get_nonempty_count(preview, ["Unit Price", "Quantity", "Amount"])
            duty_complete_count = get_nonempty_count(preview, ["Assessable Value", "Total Customs Duty"])
            complete_join_count = get_nonempty_count(
                preview,
                ["Unit Price", "Quantity", "Amount", "Assessable Value", "Total Customs Duty"],
            )

            result = ExtractionResult(
                source_name=source_name,
                source_size=len(uploaded_bytes),
                source_hash=source_hash,
                output_name="BOE.xlsx",
                output_bytes=output_bytes,
                page_count=page_count,
                pages_with_text=pages_with_text,
                table_count=table_count,
                port_code=port_code,
                be_no=be_no,
                be_date=be_date,
                exchange_rate=exchange_rate,
                document_be_id=document_be_id,
                header_item_count=header_item_count,
                extracted_item_count=extracted_item_count,
                invoice_complete_count=invoice_complete_count,
                duty_complete_count=duty_complete_count,
                complete_join_count=complete_join_count,
                preview=preview,
                summary=summary,
                mapping_sheet=mapping_sheet,
                technical_log=log_buffer.getvalue(),
            )
            result.checks = build_checks(result, preview)
            return result

    except Exception as exc:
        empty_result.error = f"{type(exc).__name__}: {exc}"
        return empty_result


def make_zip(results: List[ExtractionResult]) -> bytes:
    buffer = io.BytesIO()
    used_names: set[str] = set()
    with zipfile.ZipFile(buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        for result in results:
            stem = Path(result.source_name).stem
            base_name = f"{stem}_BOE.xlsx"
            output_name = base_name
            counter = 2
            while output_name.lower() in used_names:
                output_name = f"{stem}_BOE_{counter}.xlsx"
                counter += 1
            used_names.add(output_name.lower())
            archive.writestr(output_name, result.output_bytes)
    return buffer.getvalue()


def status_badge(status: str) -> str:
    labels = {"pass": "PASS", "warning": "CHECK", "fail": "FAIL"}
    return f'<span class="status-{status}">{labels.get(status, status.upper())}</span>'


def render_check_table(checks: List[CheckResult]) -> None:
    for check in checks:
        left, right = st.columns([1.2, 5])
        with left:
            st.markdown(status_badge(check.status), unsafe_allow_html=True)
            st.caption(check.label)
        with right:
            st.write(check.detail)
        st.divider()


def render_result(result: ExtractionResult, result_index: int, total_results: int) -> None:
    if result.error:
        st.error(f"{result.source_name}: {result.error}")
        return

    st.markdown(
        f"<div class='result-title'><strong>{result.source_name}</strong> &nbsp;·&nbsp; "
        f"{human_size(result.source_size)} &nbsp;·&nbsp; Quality score: <strong>{result.quality_score}%</strong></div>",
        unsafe_allow_html=True,
    )

    overview_tab, validation_tab, preview_tab, download_tab, log_tab = st.tabs(
        ["Overview", "Validation", "Excel preview", "Download", "Technical log"]
    )

    with overview_tab:
        row1 = st.columns(5)
        row1[0].metric("Quality score", f"{result.quality_score}%")
        row1[1].metric("PDF pages", result.page_count)
        row1[2].metric("Items extracted", result.extracted_item_count)
        row1[3].metric("Header items", result.header_item_count if result.header_item_count is not None else "—")
        row1[4].metric("Complete joins", result.complete_join_count)

        row2 = st.columns(5)
        row2[0].metric("Port code", result.port_code or "—")
        row2[1].metric("BE number", result.be_no or "—")
        row2[2].metric("BE date", result.be_date or "—")
        row2[3].metric("Exchange rate", f"{result.exchange_rate:,.4f}" if result.exchange_rate is not None else "—")
        row2[4].metric("Tables detected", result.table_count)

        st.subheader("Extraction coverage")
        if result.extracted_item_count:
            coverage_df = pd.DataFrame(
                {
                    "Coverage": ["Invoice fields", "Duty fields", "Invoice + duty join"],
                    "Items": [result.invoice_complete_count, result.duty_complete_count, result.complete_join_count],
                    "Total extracted": [result.extracted_item_count] * 3,
                }
            )
            coverage_df["Coverage %"] = (
                coverage_df["Items"] / coverage_df["Total extracted"] * 100
            ).round(1)
            st.dataframe(coverage_df, hide_index=True, use_container_width=True)
        else:
            st.info("No item rows are available for coverage analysis.")

        st.caption(f"SHA-256: {result.source_hash}")

    with validation_tab:
        summary_cols = st.columns(3)
        summary_cols[0].metric("Passed", result.pass_count)
        summary_cols[1].metric("Needs checking", result.warning_count)
        summary_cols[2].metric("Failed", result.fail_count)
        render_check_table(result.checks)

    with preview_tab:
        st.subheader("Item_Wise_Duty")
        if result.preview.empty:
            st.warning("The workbook contains no extracted item rows.")
        else:
            st.dataframe(result.preview, use_container_width=True, height=480)

        st.subheader("Summary")
        if result.summary.empty:
            st.info("No summary rows were found.")
        else:
            st.dataframe(result.summary, hide_index=True, use_container_width=True)

        st.caption(
            "The preview is read from the generated workbook. Excel formulas are preserved in the downloaded file and calculate when opened in Excel."
        )

    with download_tab:
        st.success("Excel workbook generated using the original BOE extraction and formatting functions.")
        file_name = "BOE.xlsx" if total_results == 1 else f"{Path(result.source_name).stem}_BOE.xlsx"
        st.download_button(
            label="Download generated Excel",
            data=result.output_bytes,
            file_name=file_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"download_{result_index}_{result.source_hash[:10]}",
            use_container_width=True,
        )
        st.write("Workbook structure:")
        st.code("Item_Wise_Duty\nSummary\nMapping_v1", language=None)

    with log_tab:
        st.caption("Messages emitted by the unchanged extraction engine.")
        st.code(result.technical_log or "No log output was produced.", language="text")


with st.sidebar:
    st.markdown("## 📦 BOE Studio")
    st.caption("Streamlit presentation layer")
    st.success("Original engine: connected")
    st.markdown("### Processing model")
    st.write("• One Excel workbook per uploaded PDF")
    st.write("• Original sheets and formulas retained")
    st.write("• No OCR or AI guessing")
    st.write("• Validation shown separately")
    st.markdown("### Best results")
    st.write("Use searchable ICEGATE/BOE PDFs with a selectable text layer and visible tables.")
    st.markdown("### File limit")
    st.write(f"Up to {MAX_FILE_SIZE_MB} MB per PDF")


st.markdown(
    """
    <div class="hero">
        <h1>BOE Intelligence Studio</h1>
        <p>Upload Bill of Entry PDFs, run the existing extraction logic, review extraction quality, preview the workbook, and download the final Excel file.</p>
        <span class="hero-badge">Original extractor preserved · Validation added</span>
    </div>
    """,
    unsafe_allow_html=True,
)

card_cols = st.columns(3)
with card_cols[0]:
    st.markdown(
        "<div class='info-card'><div class='eyebrow'>Original logic</div><div class='value'>Unchanged engine</div><div class='note'>The existing extraction, calculation, sheet-writing, and dropdown functions are imported directly.</div></div>",
        unsafe_allow_html=True,
    )
with card_cols[1]:
    st.markdown(
        "<div class='info-card'><div class='eyebrow'>Safer processing</div><div class='value'>Isolated workspaces</div><div class='note'>Each PDF is processed in its own temporary folder to prevent one upload from overwriting another.</div></div>",
        unsafe_allow_html=True,
    )
with card_cols[2]:
    st.markdown(
        "<div class='info-card'><div class='eyebrow'>Advanced checks</div><div class='value'>Visible quality report</div><div class='note'>Header, tables, item count, invoice-duty joins, critical fields, and calculations are checked after extraction.</div></div>",
        unsafe_allow_html=True,
    )

st.write("")
uploaded_files = st.file_uploader(
    "Upload one or more BOE PDF files",
    type=["pdf"],
    accept_multiple_files=True,
    help="Each PDF will produce a separate Excel workbook.",
)

if uploaded_files:
    total_size = sum(len(file.getvalue()) for file in uploaded_files)
    upload_cols = st.columns(3)
    upload_cols[0].metric("Files selected", len(uploaded_files))
    upload_cols[1].metric("Combined size", human_size(total_size))
    upload_cols[2].metric("Output type", "Excel .xlsx")

    with st.expander("Selected files", expanded=False):
        selected_df = pd.DataFrame(
            {
                "File": [file.name for file in uploaded_files],
                "Size": [human_size(len(file.getvalue())) for file in uploaded_files],
                "Type": [file.type or "application/pdf" for file in uploaded_files],
            }
        )
        st.dataframe(selected_df, hide_index=True, use_container_width=True)

    generate_clicked = st.button(
        "Generate BOE Excel file" if len(uploaded_files) == 1 else "Generate BOE Excel files",
        type="primary",
        use_container_width=True,
    )

    if generate_clicked:
        results: List[ExtractionResult] = []
        progress = st.progress(0, text="Preparing extraction…")
        status = st.empty()

        for index, uploaded_file in enumerate(uploaded_files, start=1):
            status.info(f"Processing {index} of {len(uploaded_files)}: {uploaded_file.name}")
            result = process_uploaded_pdf(uploaded_file.name, uploaded_file.getvalue())
            results.append(result)
            progress.progress(index / len(uploaded_files), text=f"Processed {index} of {len(uploaded_files)} file(s)")

        st.session_state["boe_results"] = results
        progress.empty()
        status.empty()

        success_count = sum(1 for result in results if not result.error)
        if success_count == len(results):
            st.success(f"Completed {success_count} file(s). Review validation before using the Excel output.")
        elif success_count:
            st.warning(f"Generated {success_count} of {len(results)} file(s). Some files could not be processed.")
        else:
            st.error("No Excel files were generated.")

elif "boe_results" not in st.session_state:
    st.info("Upload a BOE PDF to begin.")

results_from_state: List[ExtractionResult] = st.session_state.get("boe_results", [])
if results_from_state:
    st.divider()
    st.header("Generated results")

    successful_results = [result for result in results_from_state if not result.error]
    if len(successful_results) > 1:
        st.download_button(
            label="Download all Excel files as ZIP",
            data=make_zip(successful_results),
            file_name="BOE_Excel_Files.zip",
            mime="application/zip",
            use_container_width=True,
        )

    for result_index, result in enumerate(results_from_state):
        render_result(result, result_index, len(successful_results))
        if result_index < len(results_from_state) - 1:
            st.divider()

st.caption(
    "Validation identifies likely extraction issues but does not alter values produced by the original script. Always reconcile critical customs values with the source BOE before posting or filing."
)
