# -*- coding: utf-8 -*-
"""
BOE PDF Extractor + Mapping Sheet
- Keep this .py file, the .bat file, and BOE PDFs in the same folder
- Run the .bat file
- It will process every PDF in that folder
- It will create/update one Excel file per PDF in the format:
  YYYY_MM_DD_<Actual_BE_No>.xlsx
  
Sheets:
1. Item_Wise_Duty   -> refreshed every run
2. Summary          -> refreshed every run
3. Mapping_v1/v2... -> new version sheet added every run
"""

from __future__ import annotations

import re
import sys
import traceback
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pdfplumber
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


SCRIPT_DIR = Path(__file__).resolve().parent
PDF_FOLDER = SCRIPT_DIR
OUTPUT_FOLDER = SCRIPT_DIR

TITLE_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
ZEBRA_FILL = PatternFill("solid", fgColor="F7FBFF")
NOTE_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN_GRAY = Side(style="thin", color="D0D7DE")


def banner(text: str) -> None:
    line = "=" * max(20, len(text) + 8)
    print("\n" + line)
    print(f"   {text}")
    print(line)


def info(text: str) -> None:
    print(f"[INFO] {text}")


def ok(text: str) -> None:
    print(f"[OK]   {text}")


def warn(text: str) -> None:
    print(f"[WARN] {text}")


def err(text: str) -> None:
    print(f"[ERR]  {text}")


def clean(val) -> str:
    if val is None:
        return ""
    return str(val).replace("\n", " ").replace("\r", " ").strip()


def txt(val) -> str:
    return re.sub(r"^[A-Z]\s+", "", clean(val))


def num(val) -> Optional[float]:
    s = clean(val).replace(",", "")
    s = re.sub(r"^[A-Z]\s+", "", s)
    m = re.search(r"-?(?:\d+\.\d+|\.\d+|\d+)", s)
    return float(m.group(0)) if m else None


def safe_text_from_page(page) -> str:
    try:
        return page.extract_text() or ""
    except Exception:
        return ""


def safe_tables_from_page(page):
    try:
        return page.extract_tables() or []
    except Exception:
        return []


def find_row_index(tbl, start_idx: int, label: str) -> Optional[int]:
    for j in range(start_idx, min(start_idx + 20, len(tbl))):
        row = [clean(c) for c in tbl[j]]
        if label in row:
            return j
    return None


def sanitize_filename(name: str) -> str:
    invalid = '<>:"/\\|?*'
    for ch in invalid:
        name = name.replace(ch, "_")
    return name.strip()


def format_output_name(be_date: Optional[str], be_no_actual: Optional[str], fallback_stem: str) -> str:
    if be_date and be_no_actual:
        m = re.match(r"(\d{2})/(\d{2})/(\d{4})", be_date)
        if m:
            dd, mm, yyyy = m.group(1), m.group(2), m.group(3)
            return sanitize_filename(f"{yyyy}_{mm}_{dd}_{be_no_actual}.xlsx")
    if be_no_actual:
        return sanitize_filename(f"{be_no_actual}.xlsx")
    return sanitize_filename(f"{fallback_stem}.xlsx")


def extract_header_from_first_page_table(pdf_file: Path) -> Tuple[Optional[str], Optional[str], Optional[str], Optional[str], Optional[int]]:
    port_code = None
    actual_be_no = None
    be_date = None
    document_be_id = None
    header_item_count = None

    with pdfplumber.open(str(pdf_file)) as pdf:
        if not pdf.pages:
            return port_code, actual_be_no, be_date, document_be_id, header_item_count

        page = pdf.pages[0]
        tables = safe_tables_from_page(page)
        text = safe_text_from_page(page)

        m = re.search(r"\b(BE\d{10,20})\b", text, flags=re.IGNORECASE)
        if m:
            document_be_id = m.group(1)

        for tbl in tables:
            rows = [[clean(c) for c in row] for row in tbl if row]

            for i in range(len(rows) - 1):
                r1 = rows[i]
                r2 = rows[i + 1]

                if len(r1) >= 4 and len(r2) >= 4:
                    if (
                        clean(r1[0]).upper() == "PORT CODE"
                        and clean(r1[1]).upper() == "BE NO"
                        and clean(r1[2]).upper() == "BE DATE"
                    ):
                        port_code = clean(r2[0]) or port_code
                        actual_be_no = clean(r2[1]) or actual_be_no
                        be_date = clean(r2[2]) or be_date

                        if len(r2) >= 5 and r2[4]:
                            m2 = re.search(r"\b(BE\d{10,20})\b", clean(r2[4]), flags=re.IGNORECASE)
                            if m2:
                                document_be_id = m2.group(1)

                if len(r1) >= 4 and len(r2) >= 4:
                    joined1 = " ".join(r1).upper()
                    if "TYPE" in joined1 and "INV" in joined1 and "ITEM" in joined1 and "CONT" in joined1:
                        nums = [num(x) for x in r2]
                        nums = [int(x) for x in nums if x is not None]
                        if len(nums) >= 2:
                            header_item_count = nums[1]

        text_one = re.sub(r"\s+", " ", text)

        if not actual_be_no:
            m = re.search(
                r"Port Code\s+BE No\s+BE Date\s+BE Type\s+[A-Z0-9]+\s+(\d{6,10})\s+\d{2}/\d{2}/\d{4}",
                text_one,
                flags=re.IGNORECASE,
            )
            if m:
                actual_be_no = m.group(1)

        if not be_date:
            m = re.search(
                r"Port Code\s+BE No\s+BE Date\s+BE Type\s+[A-Z0-9]+\s+\d{6,10}\s+(\d{2}/\d{2}/\d{4})",
                text_one,
                flags=re.IGNORECASE,
            )
            if m:
                be_date = m.group(1)

        if not port_code:
            m = re.search(
                r"Port Code\s+BE No\s+BE Date\s+BE Type\s+([A-Z0-9]+)\s+\d{6,10}\s+\d{2}/\d{2}/\d{4}",
                text_one,
                flags=re.IGNORECASE,
            )
            if m:
                port_code = m.group(1)

        if header_item_count is None:
            m = re.search(r"\b(\d+)\s+(\d+)\s+(\d+)\b\s+\d+(?:\.\d+)?\s+\d+(?:\.\d+)?", text)
            if m:
                header_item_count = int(m.group(2))

    return port_code, actual_be_no, be_date, document_be_id, header_item_count


def extract_exchange_rate(pdf_file: Path) -> Optional[float]:
    with pdfplumber.open(str(pdf_file)) as pdf:
        for page in pdf.pages[:3]:
            text = safe_text_from_page(page)
            for pat in [
                r"1\s*USD\s*=\s*([0-9]+(?:\.[0-9]+)?)\s*INR",
                r"EXCHANGE\s+RATE.*?1\s*USD\s*=\s*([0-9]+(?:\.[0-9]+)?)\s*INR",
                r"Exchange\s+Rate.*?([0-9]+(?:\.[0-9]+)?)\s*INR",
            ]:
                m = re.search(pat, text, flags=re.IGNORECASE | re.DOTALL)
                if m:
                    return float(m.group(1))
    return None


def extract_invoice_items(
    pdf_file: Path,
    port_code: Optional[str],
    actual_be_no: Optional[str],
    be_date: Optional[str],
    exchange_rate: Optional[float],
    document_be_id: Optional[str],
):
    rows: List[Dict] = []

    with pdfplumber.open(str(pdf_file)) as pdf:
        for pno, page in enumerate(pdf.pages, start=1):
            tables = safe_tables_from_page(page)
            if not tables:
                continue

            tbl = max(tables, key=lambda t: len(t) if t else 0)

            for row in tbl:
                cells = [clean(c) for c in row]

                layouts = [
                    dict(idx_sno=2, idx_cth=3, idx_desc=5, idx_upi=9, idx_qty=14, idx_uqc=21, idx_amt=23),
                    dict(idx_sno=2, idx_cth=3, idx_desc=4, idx_upi=6, idx_qty=9, idx_uqc=14, idx_amt=16),
                ]

                for layout in layouts:
                    if layout["idx_sno"] >= len(cells):
                        continue

                    sno = cells[layout["idx_sno"]]
                    cth = cells[layout["idx_cth"]] if layout["idx_cth"] < len(cells) else ""
                    desc = cells[layout["idx_desc"]] if layout["idx_desc"] < len(cells) else ""
                    upi = num(cells[layout["idx_upi"]]) if layout["idx_upi"] < len(cells) else None
                    qty = num(cells[layout["idx_qty"]]) if layout["idx_qty"] < len(cells) else None
                    uqc = cells[layout["idx_uqc"]] if layout["idx_uqc"] < len(cells) else ""
                    amt = num(cells[layout["idx_amt"]]) if layout["idx_amt"] < len(cells) else None

                    if (
                        re.fullmatch(r"\d+", sno or "")
                        and re.fullmatch(r"\d{6,10}", cth or "")
                        and desc
                        and upi is not None
                        and qty is not None
                        and uqc
                        and amt is not None
                    ):
                        rows.append({
                            "Port Code": port_code,
                            "BE No": actual_be_no,
                            "BE Date": be_date,
                            "Exchange Rate": exchange_rate,
                            "Document BE ID": document_be_id,
                            "Item SNo": int(sno),
                            "CTH": cth,
                            "Description": txt(desc),
                            "Unit Price": upi,
                            "Quantity": qty,
                            "UQC": uqc,
                            "Amount": amt,
                            "Amount INR": (amt * exchange_rate) if (amt is not None and exchange_rate is not None) else None,
                            "Invoice Page": pno,
                        })
                        break

    deduped = {r["Item SNo"]: r for r in rows}
    return [deduped[k] for k in sorted(deduped)]


def extract_duty_items(
    pdf_file: Path,
    port_code: Optional[str],
    actual_be_no: Optional[str],
    be_date: Optional[str],
    exchange_rate: Optional[float],
    document_be_id: Optional[str],
):
    rows: List[Dict] = []

    with pdfplumber.open(str(pdf_file)) as pdf:
        for pno, page in enumerate(pdf.pages, start=1):
            tables = safe_tables_from_page(page)
            if not tables:
                continue

            for tbl in tables:
                for i, row in enumerate(tbl):
                    cells = [clean(c) for c in row]

                    if len(cells) > 4 and "1.INVSNO" in cells and "2.ITEMSN" in cells:
                        item_row_idx = i + 1
                        qty_row_idx = find_row_index(tbl, i + 1, "11.UPI")
                        assess_label_idx = find_row_index(tbl, i + 1, "29.ASSESS VALUE")
                        rate_row_idx = find_row_index(tbl, i + 1, "Rate")
                        amount_row_idx = find_row_index(tbl, i + 1, "Amount")

                        if None in (qty_row_idx, assess_label_idx, rate_row_idx, amount_row_idx):
                            continue

                        if item_row_idx >= len(tbl) or qty_row_idx + 1 >= len(tbl) or assess_label_idx + 1 >= len(tbl):
                            continue

                        item_row = [clean(c) for c in tbl[item_row_idx]]
                        assess_data = [clean(c) for c in tbl[assess_label_idx + 1]]
                        rate_row = [clean(c) for c in tbl[rate_row_idx]]
                        amount_row = [clean(c) for c in tbl[amount_row_idx]]

                        item_sno = item_row[3] if len(item_row) > 3 else ""
                        if not re.fullmatch(r"\d+", item_sno or ""):
                            continue

                        rows.append({
                            "Port Code": port_code,
                            "BE No": actual_be_no,
                            "BE Date": be_date,
                            "Exchange Rate": exchange_rate,
                            "Document BE ID": document_be_id,
                            "Item SNo": int(item_sno),
                            "CTH": item_row[4] if len(item_row) > 4 else "",
                            "Description": txt(item_row[6] if len(item_row) > 6 else ""),
                            "Assessable Value": num(assess_data[14] if len(assess_data) > 14 else ""),
                            "Total Customs Duty": num(assess_data[22] if len(assess_data) > 22 else ""),
                            "BCD Rate %": num(rate_row[3] if len(rate_row) > 3 else ""),
                            "BCD Amount": num(amount_row[3] if len(amount_row) > 3 else ""),
                            "SWS Rate %": num(rate_row[5] if len(rate_row) > 5 else ""),
                            "SWS Amount": num(amount_row[5] if len(amount_row) > 5 else ""),
                            "IGST Rate %": num(rate_row[8] if len(rate_row) > 8 else ""),
                            "IGST Amount": num(amount_row[8] if len(amount_row) > 8 else ""),
                            "Duty Page": pno,
                        })

    deduped = {r["Item SNo"]: r for r in rows}
    return [deduped[k] for k in sorted(deduped)]


def style_title(ws, title: str, end_col: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    c = ws["A1"]
    c.value = title
    c.font = Font(bold=True, color="FFFFFF", size=13)
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")


def style_header_row(ws, row_no: int, headers: List[str]):
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=row_no, column=col_idx, value=header)
        cell.font = Font(bold=True, color="000000")
        cell.fill = HEADER_FILL
        cell.border = Border(bottom=THIN_GRAY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def apply_zebra(ws, start_row: int, end_row: int, end_col: int):
    for r_idx in range(start_row, end_row + 1):
        if r_idx % 2 == 0:
            for c_idx in range(1, end_col + 1):
                ws.cell(row=r_idx, column=c_idx).fill = ZEBRA_FILL


def get_next_mapping_version(wb) -> int:
    versions = []
    pat = re.compile(r"^Mapping_v(\d+)$", flags=re.IGNORECASE)
    for s in wb.sheetnames:
        m = pat.match(s)
        if m:
            versions.append(int(m.group(1)))
    return max(versions) + 1 if versions else 1


def write_item_wise_sheet(wb, combined_rows: List[Dict], pdf_name: str):
    if "Item_Wise_Duty" in wb.sheetnames:
        del wb["Item_Wise_Duty"]
    ws = wb.create_sheet("Item_Wise_Duty", 0)

    headers = [
        "Port Code", "BE No", "BE Date", "Exchange Rate", "Document BE ID",
        "Item SNo", "CTH", "Description", "Unit Price", "Quantity", "UQC",
        "Amount", "Amount INR", "Assessable Value", "Total Customs Duty",
        "BCD Rate %", "BCD Amount", "SWS Rate %", "SWS Amount", "IGST Rate %",
        "IGST Amount", "Total Shipment Value", "Per Piece Cost", "Invoice Page",
        "Duty Page",
    ]

    style_title(ws, f"Bill of Entry - Item Wise Extraction | {pdf_name}", len(headers))
    ws.row_dimensions[1].height = 22

    style_header_row(ws, 3, headers)

    for r_idx, row in enumerate(combined_rows, start=4):
        total_shipment_value = None
        per_piece_cost = None

        amount_inr = row.get("Amount INR")
        bcd_amount = row.get("BCD Amount")
        sws_amount = row.get("SWS Amount")
        qty = row.get("Quantity")

        if amount_inr is not None or bcd_amount is not None or sws_amount is not None:
            total_shipment_value = (amount_inr or 0) + (bcd_amount or 0) + (sws_amount or 0)

        if total_shipment_value is not None and qty not in (None, 0):
            per_piece_cost = total_shipment_value / qty

        row_to_write = {
            **row,
            "Total Shipment Value": total_shipment_value,
            "Per Piece Cost": per_piece_cost,
        }

        for c_idx, header in enumerate(headers, start=1):
            ws.cell(row=r_idx, column=c_idx, value=row_to_write.get(header))

    if combined_rows:
        apply_zebra(ws, 4, 3 + len(combined_rows), len(headers))

    num_cols = {"D", "I", "J", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W"}
    for col_letter in num_cols:
        for row_no in range(4, 4 + len(combined_rows)):
            ws[f"{col_letter}{row_no}"].number_format = '#,##0.00'

    widths = {
        "A": 12, "B": 12, "C": 12, "D": 13, "E": 18, "F": 10, "G": 12,
        "H": 52, "I": 12, "J": 12, "K": 10, "L": 14, "M": 14, "N": 15,
        "O": 16, "P": 11, "Q": 13, "R": 11, "S": 13, "T": 11, "U": 13,
        "V": 16, "W": 14, "X": 11, "Y": 10
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:Y{max(3, 3 + len(combined_rows))}"
    ws.sheet_view.showGridLines = False


def write_summary_sheet(
    wb,
    pdf_file: Path,
    combined_rows: List[Dict],
    actual_be_no: Optional[str],
    be_date: Optional[str],
    port_code: Optional[str],
    exchange_rate: Optional[float],
    document_be_id: Optional[str],
    header_item_count: Optional[int],
):
    if "Summary" in wb.sheetnames:
        del wb["Summary"]
    summary = wb.create_sheet("Summary", 1)

    style_title(summary, "Bill of Entry Summary", 4)

    for idx, h in enumerate(["Field", "Value"], start=1):
        c = summary.cell(row=3, column=idx, value=h)
        c.font = Font(bold=True)
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center")

    last_row = 3 + len(combined_rows)
    extracted_items = len(combined_rows)
    match_status = "PASS" if (header_item_count is not None and header_item_count == extracted_items) else "CHECK"

    summary_rows = [
        ("Source PDF", pdf_file.name),
        ("Port Code", port_code),
        ("BE No", actual_be_no),
        ("BE Date", be_date),
        ("Exchange Rate", exchange_rate),
        ("Document BE ID", document_be_id),
        ("Header Total Item Number", header_item_count),
        ("Total Items Extracted", extracted_items),
        ("Item Count Status", match_status),
        ("Total Amount (Foreign Currency)", f"=SUM(Item_Wise_Duty!L4:L{last_row})" if combined_rows else 0),
        ("Total Amount (INR)", f"=SUM(Item_Wise_Duty!M4:M{last_row})" if combined_rows else 0),
        ("Total Assessable Value", f"=SUM(Item_Wise_Duty!N4:N{last_row})" if combined_rows else 0),
        ("Total Customs Duty", f"=SUM(Item_Wise_Duty!O4:O{last_row})" if combined_rows else 0),
        ("Total BCD Amount", f"=SUM(Item_Wise_Duty!Q4:Q{last_row})" if combined_rows else 0),
        ("Total SWS Amount", f"=SUM(Item_Wise_Duty!S4:S{last_row})" if combined_rows else 0),
        ("Total IGST Amount", f"=SUM(Item_Wise_Duty!U4:U{last_row})" if combined_rows else 0),
        ("Total Shipment Value", f"=SUM(Item_Wise_Duty!V4:V{last_row})" if combined_rows else 0),
    ]

    for r_idx, (field, value) in enumerate(summary_rows, start=4):
        summary.cell(row=r_idx, column=1, value=field)
        summary.cell(row=r_idx, column=2, value=value)
        if r_idx % 2 == 0:
            summary.cell(row=r_idx, column=1).fill = ZEBRA_FILL
            summary.cell(row=r_idx, column=2).fill = ZEBRA_FILL

    for r_idx, (field, _) in enumerate(summary_rows, start=4):
        if field in {"Header Total Item Number", "Total Items Extracted", "Item Count Status"}:
            summary.cell(row=r_idx, column=1).fill = NOTE_FILL
            summary.cell(row=r_idx, column=2).fill = NOTE_FILL
            summary.cell(row=r_idx, column=1).font = Font(bold=True)
            summary.cell(row=r_idx, column=2).font = Font(bold=True)

    summary.column_dimensions["A"].width = 30
    summary.column_dimensions["B"].width = 20
    summary.freeze_panes = "A4"
    summary.sheet_view.showGridLines = False


def write_mapping_sheet(wb, combined_rows: List[Dict]):
    version_no = get_next_mapping_version(wb)
    sheet_name = f"Mapping_v{version_no}"
    ws = wb.create_sheet(sheet_name)

    headers = [
        "Item SNo",
        "Description (Auto from BOE)",
        "Shipment Type",
        "Sub Assembly",
        "Allocation Block",
        "Allocation Type",
        "Supplier Code",
        "Sap Code_FG",
        "Sap Code_Others",
        "Sap Name_FG",
        "Sap Name_Others",
        "Set Qty Override",
        "Remarks",
    ]

    instructions = [
        "Auto", "Auto", "Select", "Optional (SB1/SB2 etc.)", "Optional (Block1/2/3)",
        "Select", "Manual", "Manual", "Manual", "Manual", "Manual", "Optional", "Optional",
    ]

    style_title(ws, f"BOE Mapping Template - Version {version_no}", len(headers))

    for col_idx, val in enumerate(instructions, start=1):
        cell = ws.cell(row=2, column=col_idx, value=val)
        cell.font = Font(bold=True, italic=True, color="7F6000")
        cell.fill = NOTE_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    style_header_row(ws, 3, headers)

    for r_idx, row in enumerate(combined_rows, start=4):
        ws.cell(r_idx, 1, row.get("Item SNo"))
        ws.cell(r_idx, 2, row.get("Description"))
        for c in range(3, 14):
            ws.cell(r_idx, c, "")

    for r in ws.iter_rows(min_row=2, max_row=3 + len(combined_rows), min_col=1, max_col=len(headers)):
        for cell in r:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r in range(1, 4 + len(combined_rows)):
        ws.row_dimensions[r].height = 18

    if combined_rows:
        apply_zebra(ws, 4, 3 + len(combined_rows), len(headers))

    widths = {
        "A": 10, "B": 55, "C": 16, "D": 16, "E": 16, "F": 18,
        "G": 16, "H": 18, "I": 20, "J": 22, "K": 22, "L": 16, "M": 22,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:M{max(3, 3 + len(combined_rows))}"
    ws.sheet_view.showGridLines = False

    last_row = 3 + len(combined_rows)

    dv_shipment = DataValidation(type="list", formula1='"CBU,SKD,Comp,Spares"', allow_blank=True)
    ws.add_data_validation(dv_shipment)
    dv_shipment.add(f"C4:C{last_row}")

    dv_alloc = DataValidation(type="list", formula1='"BLCBM+AV,CBM,No Alloc"', allow_blank=True)
    ws.add_data_validation(dv_alloc)
    dv_alloc.add(f"F4:F{last_row}")


def write_excel(
    pdf_file: Path,
    combined_rows: List[Dict],
    actual_be_no: Optional[str],
    be_date: Optional[str],
    port_code: Optional[str],
    exchange_rate: Optional[float],
    document_be_id: Optional[str],
    header_item_count: Optional[int],
) -> Path:
    
    # --- CHANGED HERE: Hardcoded the output file name to exactly BOE.xlsx ---
    out_name = "BOE.xlsx"
    out_path = OUTPUT_FOLDER / out_name

    if out_path.exists():
        wb = load_workbook(out_path)
    else:
        wb = Workbook()
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]

    write_item_wise_sheet(wb, combined_rows, pdf_file.name)
    write_summary_sheet(
        wb=wb,
        pdf_file=pdf_file,
        combined_rows=combined_rows,
        actual_be_no=actual_be_no,
        be_date=be_date,
        port_code=port_code,
        exchange_rate=exchange_rate,
        document_be_id=document_be_id,
        header_item_count=header_item_count,
    )
    write_mapping_sheet(wb, combined_rows)

    wb.save(out_path)
    return out_path

def process_one_pdf(pdf_file: Path) -> Optional[Path]:
    info(f"Processing: {pdf_file.name}")

    port_code, actual_be_no, be_date, document_be_id, header_item_count = extract_header_from_first_page_table(pdf_file)
    exchange_rate = extract_exchange_rate(pdf_file)

    if not actual_be_no:
        warn(f"Actual BE No not found in {pdf_file.name}. File name fallback will be used.")

    invoice_items = extract_invoice_items(pdf_file, port_code, actual_be_no, be_date, exchange_rate, document_be_id)
    duty_items = extract_duty_items(pdf_file, port_code, actual_be_no, be_date, exchange_rate, document_be_id)

    invoice_map = {r["Item SNo"]: r for r in invoice_items}
    duty_map = {r["Item SNo"]: r for r in duty_items}
    all_item_nos = sorted(set(invoice_map) | set(duty_map))

    combined_rows: List[Dict] = []
    for sno in all_item_nos:
        inv = invoice_map.get(sno, {})
        dut = duty_map.get(sno, {})
        amount = inv.get("Amount")
        qty = inv.get("Quantity")
        amount_inr = (amount * exchange_rate) if (amount is not None and exchange_rate is not None) else None
        bcd_amount = dut.get("BCD Amount")
        sws_amount = dut.get("SWS Amount")

        total_shipment_value = None
        per_piece_cost = None

        if amount_inr is not None or bcd_amount is not None or sws_amount is not None:
            total_shipment_value = (amount_inr or 0) + (bcd_amount or 0) + (sws_amount or 0)

        if total_shipment_value is not None and qty not in (None, 0):
            per_piece_cost = total_shipment_value / qty

        combined_rows.append({
            "Port Code": port_code,
            "BE No": actual_be_no,
            "BE Date": be_date,
            "Exchange Rate": exchange_rate,
            "Document BE ID": document_be_id,
            "Item SNo": sno,
            "CTH": inv.get("CTH") or dut.get("CTH"),
            "Description": inv.get("Description") or dut.get("Description"),
            "Unit Price": inv.get("Unit Price"),
            "Quantity": qty,
            "UQC": inv.get("UQC"),
            "Amount": amount,
            "Amount INR": amount_inr,
            "Assessable Value": dut.get("Assessable Value"),
            "Total Customs Duty": dut.get("Total Customs Duty"),
            "BCD Rate %": dut.get("BCD Rate %"),
            "BCD Amount": bcd_amount,
            "SWS Rate %": dut.get("SWS Rate %"),
            "SWS Amount": sws_amount,
            "IGST Rate %": dut.get("IGST Rate %"),
            "IGST Amount": dut.get("IGST Amount"),
            "Total Shipment Value": total_shipment_value,
            "Per Piece Cost": per_piece_cost,
            "Invoice Page": inv.get("Invoice Page"),
            "Duty Page": dut.get("Duty Page"),
        })

    out_path = write_excel(
        pdf_file=pdf_file,
        combined_rows=combined_rows,
        actual_be_no=actual_be_no,
        be_date=be_date,
        port_code=port_code,
        exchange_rate=exchange_rate,
        document_be_id=document_be_id,
        header_item_count=header_item_count,
    )

    ok(
        f"Done: {pdf_file.name} | Port: {port_code or '-'} | BE No: {actual_be_no or '-'} | "
        f"Date: {be_date or '-'} | Items: {len(combined_rows)} | Header Items: {header_item_count or '-'} | Output: {out_path.name}"
    )
    return out_path


def main() -> int:
    banner("BOE PDF EXTRACTION STARTED")

    pdf_files = sorted([p for p in PDF_FOLDER.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"])

    if not pdf_files:
        err(f"No PDF files found in folder: {PDF_FOLDER}")
        input("\nPress Enter to exit...")
        return 1

    info(f"Folder: {PDF_FOLDER}")
    info(f"PDF files found: {len(pdf_files)}")

    success_count = 0
    failed_count = 0
    failed_files: List[str] = []

    for idx, pdf_file in enumerate(pdf_files, start=1):
        print(f"\n----- File {idx} of {len(pdf_files)} -----")
        try:
            result = process_one_pdf(pdf_file)
            if result:
                success_count += 1
            else:
                failed_count += 1
                failed_files.append(pdf_file.name)
        except Exception as e:
            failed_count += 1
            failed_files.append(pdf_file.name)
            err(f"Failed: {pdf_file.name}")
            err(str(e))
            traceback.print_exc()

    banner("PROCESS COMPLETED")
    ok(f"Successful: {success_count}")
    if failed_count:
        warn(f"Failed: {failed_count}")
        for f in failed_files:
            warn(f" - {f}")
    else:
        ok("Failed: 0")

    print("\nOutput folder:")
    print(OUTPUT_FOLDER)

    input("\nPress Enter to close...")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:
        print("\n[FATAL ERROR] The script crashed!")
        traceback.print_exc()
        input("\nPress Enter to close this window...")
        sys.exit(1)