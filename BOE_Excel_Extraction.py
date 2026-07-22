# -*- coding: utf-8 -*-
"""Streamlit interface for the existing BOE PDF extraction engine.

The original Extract_BoE_2026.py logic is loaded unchanged.
This file adds only the web interface, upload/download workflow, and validation.
It can run as a single-file Streamlit deployment or with the original sibling file.
"""

from __future__ import annotations

import contextlib
import hashlib
import io
import importlib.util
import re
import types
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

# Robust extractor loading:
# 1) Use the unchanged sibling Extract_BoE_2026.py when present.
# 2) Fall back to an exact embedded copy so this app also works as a single-file deployment.
_ORIGINAL_EXTRACTOR_SOURCE = '# -*- coding: utf-8 -*-\r\n"""\r\nBOE PDF Extractor + Mapping Sheet\r\n- Keep this .py file, the .bat file, and BOE PDFs in the same folder\r\n- Run the .bat file\r\n- It will process every PDF in that folder\r\n- It will create/update one Excel file per PDF in the format:\r\n  YYYY_MM_DD_<Actual_BE_No>.xlsx\r\n  \r\nSheets:\r\n1. Item_Wise_Duty   -> refreshed every run\r\n2. Summary          -> refreshed every run\r\n3. Mapping_v1/v2... -> new version sheet added every run\r\n"""\r\n\r\nfrom __future__ import annotations\r\n\r\nimport re\r\nimport sys\r\nimport traceback\r\nfrom pathlib import Path\r\nfrom typing import Dict, List, Optional, Tuple\r\n\r\nimport pdfplumber\r\nfrom openpyxl import Workbook, load_workbook\r\nfrom openpyxl.styles import Alignment, Border, Font, PatternFill, Side\r\nfrom openpyxl.utils import get_column_letter\r\nfrom openpyxl.worksheet.datavalidation import DataValidation\r\n\r\n\r\nSCRIPT_DIR = Path(__file__).resolve().parent\r\nPDF_FOLDER = SCRIPT_DIR\r\nOUTPUT_FOLDER = SCRIPT_DIR\r\n\r\nTITLE_FILL = PatternFill("solid", fgColor="1F4E78")\r\nHEADER_FILL = PatternFill("solid", fgColor="D9EAF7")\r\nZEBRA_FILL = PatternFill("solid", fgColor="F7FBFF")\r\nNOTE_FILL = PatternFill("solid", fgColor="FFF2CC")\r\nTHIN_GRAY = Side(style="thin", color="D0D7DE")\r\n\r\n\r\ndef banner(text: str) -> None:\r\n    line = "=" * max(20, len(text) + 8)\r\n    print("\\n" + line)\r\n    print(f"   {text}")\r\n    print(line)\r\n\r\n\r\ndef info(text: str) -> None:\r\n    print(f"[INFO] {text}")\r\n\r\n\r\ndef ok(text: str) -> None:\r\n    print(f"[OK]   {text}")\r\n\r\n\r\ndef warn(text: str) -> None:\r\n    print(f"[WARN] {text}")\r\n\r\n\r\ndef err(text: str) -> None:\r\n    print(f"[ERR]  {text}")\r\n\r\n\r\ndef clean(val) -> str:\r\n    if val is None:\r\n        return ""\r\n    return str(val).replace("\\n", " ").replace("\\r", " ").strip()\r\n\r\n\r\ndef txt(val) -> str:\r\n    return re.sub(r"^[A-Z]\\s+", "", clean(val))\r\n\r\n\r\ndef num(val) -> Optional[float]:\r\n    s = clean(val).replace(",", "")\r\n    s = re.sub(r"^[A-Z]\\s+", "", s)\r\n    m = re.search(r"-?(?:\\d+\\.\\d+|\\.\\d+|\\d+)", s)\r\n    return float(m.group(0)) if m else None\r\n\r\n\r\ndef safe_text_from_page(page) -> str:\r\n    try:\r\n        return page.extract_text() or ""\r\n    except Exception:\r\n        return ""\r\n\r\n\r\ndef safe_tables_from_page(page):\r\n    try:\r\n        return page.extract_tables() or []\r\n    except Exception:\r\n        return []\r\n\r\n\r\ndef find_row_index(tbl, start_idx: int, label: str) -> Optional[int]:\r\n    for j in range(start_idx, min(start_idx + 20, len(tbl))):\r\n        row = [clean(c) for c in tbl[j]]\r\n        if label in row:\r\n            return j\r\n    return None\r\n\r\n\r\ndef sanitize_filename(name: str) -> str:\r\n    invalid = \'<>:"/\\\\|?*\'\r\n    for ch in invalid:\r\n        name = name.replace(ch, "_")\r\n    return name.strip()\r\n\r\n\r\ndef format_output_name(be_date: Optional[str], be_no_actual: Optional[str], fallback_stem: str) -> str:\r\n    if be_date and be_no_actual:\r\n        m = re.match(r"(\\d{2})/(\\d{2})/(\\d{4})", be_date)\r\n        if m:\r\n            dd, mm, yyyy = m.group(1), m.group(2), m.group(3)\r\n            return sanitize_filename(f"{yyyy}_{mm}_{dd}_{be_no_actual}.xlsx")\r\n    if be_no_actual:\r\n        return sanitize_filename(f"{be_no_actual}.xlsx")\r\n    return sanitize_filename(f"{fallback_stem}.xlsx")\r\n\r\n\r\ndef extract_header_from_first_page_table(pdf_file: Path) -> Tuple[Optional[str], Optional[str], Optional[str], Optional[str], Optional[int]]:\r\n    port_code = None\r\n    actual_be_no = None\r\n    be_date = None\r\n    document_be_id = None\r\n    header_item_count = None\r\n\r\n    with pdfplumber.open(str(pdf_file)) as pdf:\r\n        if not pdf.pages:\r\n            return port_code, actual_be_no, be_date, document_be_id, header_item_count\r\n\r\n        page = pdf.pages[0]\r\n        tables = safe_tables_from_page(page)\r\n        text = safe_text_from_page(page)\r\n\r\n        m = re.search(r"\\b(BE\\d{10,20})\\b", text, flags=re.IGNORECASE)\r\n        if m:\r\n            document_be_id = m.group(1)\r\n\r\n        for tbl in tables:\r\n            rows = [[clean(c) for c in row] for row in tbl if row]\r\n\r\n            for i in range(len(rows) - 1):\r\n                r1 = rows[i]\r\n                r2 = rows[i + 1]\r\n\r\n                if len(r1) >= 4 and len(r2) >= 4:\r\n                    if (\r\n                        clean(r1[0]).upper() == "PORT CODE"\r\n                        and clean(r1[1]).upper() == "BE NO"\r\n                        and clean(r1[2]).upper() == "BE DATE"\r\n                    ):\r\n                        port_code = clean(r2[0]) or port_code\r\n                        actual_be_no = clean(r2[1]) or actual_be_no\r\n                        be_date = clean(r2[2]) or be_date\r\n\r\n                        if len(r2) >= 5 and r2[4]:\r\n                            m2 = re.search(r"\\b(BE\\d{10,20})\\b", clean(r2[4]), flags=re.IGNORECASE)\r\n                            if m2:\r\n                                document_be_id = m2.group(1)\r\n\r\n                if len(r1) >= 4 and len(r2) >= 4:\r\n                    joined1 = " ".join(r1).upper()\r\n                    if "TYPE" in joined1 and "INV" in joined1 and "ITEM" in joined1 and "CONT" in joined1:\r\n                        nums = [num(x) for x in r2]\r\n                        nums = [int(x) for x in nums if x is not None]\r\n                        if len(nums) >= 2:\r\n                            header_item_count = nums[1]\r\n\r\n        text_one = re.sub(r"\\s+", " ", text)\r\n\r\n        if not actual_be_no:\r\n            m = re.search(\r\n                r"Port Code\\s+BE No\\s+BE Date\\s+BE Type\\s+[A-Z0-9]+\\s+(\\d{6,10})\\s+\\d{2}/\\d{2}/\\d{4}",\r\n                text_one,\r\n                flags=re.IGNORECASE,\r\n            )\r\n            if m:\r\n                actual_be_no = m.group(1)\r\n\r\n        if not be_date:\r\n            m = re.search(\r\n                r"Port Code\\s+BE No\\s+BE Date\\s+BE Type\\s+[A-Z0-9]+\\s+\\d{6,10}\\s+(\\d{2}/\\d{2}/\\d{4})",\r\n                text_one,\r\n                flags=re.IGNORECASE,\r\n            )\r\n            if m:\r\n                be_date = m.group(1)\r\n\r\n        if not port_code:\r\n            m = re.search(\r\n                r"Port Code\\s+BE No\\s+BE Date\\s+BE Type\\s+([A-Z0-9]+)\\s+\\d{6,10}\\s+\\d{2}/\\d{2}/\\d{4}",\r\n                text_one,\r\n                flags=re.IGNORECASE,\r\n            )\r\n            if m:\r\n                port_code = m.group(1)\r\n\r\n        if header_item_count is None:\r\n            m = re.search(r"\\b(\\d+)\\s+(\\d+)\\s+(\\d+)\\b\\s+\\d+(?:\\.\\d+)?\\s+\\d+(?:\\.\\d+)?", text)\r\n            if m:\r\n                header_item_count = int(m.group(2))\r\n\r\n    return port_code, actual_be_no, be_date, document_be_id, header_item_count\r\n\r\n\r\ndef extract_exchange_rate(pdf_file: Path) -> Optional[float]:\r\n    with pdfplumber.open(str(pdf_file)) as pdf:\r\n        for page in pdf.pages[:3]:\r\n            text = safe_text_from_page(page)\r\n            for pat in [\r\n                r"1\\s*USD\\s*=\\s*([0-9]+(?:\\.[0-9]+)?)\\s*INR",\r\n                r"EXCHANGE\\s+RATE.*?1\\s*USD\\s*=\\s*([0-9]+(?:\\.[0-9]+)?)\\s*INR",\r\n                r"Exchange\\s+Rate.*?([0-9]+(?:\\.[0-9]+)?)\\s*INR",\r\n            ]:\r\n                m = re.search(pat, text, flags=re.IGNORECASE | re.DOTALL)\r\n                if m:\r\n                    return float(m.group(1))\r\n    return None\r\n\r\n\r\ndef extract_invoice_items(\r\n    pdf_file: Path,\r\n    port_code: Optional[str],\r\n    actual_be_no: Optional[str],\r\n    be_date: Optional[str],\r\n    exchange_rate: Optional[float],\r\n    document_be_id: Optional[str],\r\n):\r\n    rows: List[Dict] = []\r\n\r\n    with pdfplumber.open(str(pdf_file)) as pdf:\r\n        for pno, page in enumerate(pdf.pages, start=1):\r\n            tables = safe_tables_from_page(page)\r\n            if not tables:\r\n                continue\r\n\r\n            tbl = max(tables, key=lambda t: len(t) if t else 0)\r\n\r\n            for row in tbl:\r\n                cells = [clean(c) for c in row]\r\n\r\n                layouts = [\r\n                    dict(idx_sno=2, idx_cth=3, idx_desc=5, idx_upi=9, idx_qty=14, idx_uqc=21, idx_amt=23),\r\n                    dict(idx_sno=2, idx_cth=3, idx_desc=4, idx_upi=6, idx_qty=9, idx_uqc=14, idx_amt=16),\r\n                ]\r\n\r\n                for layout in layouts:\r\n                    if layout["idx_sno"] >= len(cells):\r\n                        continue\r\n\r\n                    sno = cells[layout["idx_sno"]]\r\n                    cth = cells[layout["idx_cth"]] if layout["idx_cth"] < len(cells) else ""\r\n                    desc = cells[layout["idx_desc"]] if layout["idx_desc"] < len(cells) else ""\r\n                    upi = num(cells[layout["idx_upi"]]) if layout["idx_upi"] < len(cells) else None\r\n                    qty = num(cells[layout["idx_qty"]]) if layout["idx_qty"] < len(cells) else None\r\n                    uqc = cells[layout["idx_uqc"]] if layout["idx_uqc"] < len(cells) else ""\r\n                    amt = num(cells[layout["idx_amt"]]) if layout["idx_amt"] < len(cells) else None\r\n\r\n                    if (\r\n                        re.fullmatch(r"\\d+", sno or "")\r\n                        and re.fullmatch(r"\\d{6,10}", cth or "")\r\n                        and desc\r\n                        and upi is not None\r\n                        and qty is not None\r\n                        and uqc\r\n                        and amt is not None\r\n                    ):\r\n                        rows.append({\r\n                            "Port Code": port_code,\r\n                            "BE No": actual_be_no,\r\n                            "BE Date": be_date,\r\n                            "Exchange Rate": exchange_rate,\r\n                            "Document BE ID": document_be_id,\r\n                            "Item SNo": int(sno),\r\n                            "CTH": cth,\r\n                            "Description": txt(desc),\r\n                            "Unit Price": upi,\r\n                            "Quantity": qty,\r\n                            "UQC": uqc,\r\n                            "Amount": amt,\r\n                            "Amount INR": (amt * exchange_rate) if (amt is not None and exchange_rate is not None) else None,\r\n                            "Invoice Page": pno,\r\n                        })\r\n                        break\r\n\r\n    deduped = {r["Item SNo"]: r for r in rows}\r\n    return [deduped[k] for k in sorted(deduped)]\r\n\r\n\r\ndef extract_duty_items(\r\n    pdf_file: Path,\r\n    port_code: Optional[str],\r\n    actual_be_no: Optional[str],\r\n    be_date: Optional[str],\r\n    exchange_rate: Optional[float],\r\n    document_be_id: Optional[str],\r\n):\r\n    rows: List[Dict] = []\r\n\r\n    with pdfplumber.open(str(pdf_file)) as pdf:\r\n        for pno, page in enumerate(pdf.pages, start=1):\r\n            tables = safe_tables_from_page(page)\r\n            if not tables:\r\n                continue\r\n\r\n            for tbl in tables:\r\n                for i, row in enumerate(tbl):\r\n                    cells = [clean(c) for c in row]\r\n\r\n                    if len(cells) > 4 and "1.INVSNO" in cells and "2.ITEMSN" in cells:\r\n                        item_row_idx = i + 1\r\n                        qty_row_idx = find_row_index(tbl, i + 1, "11.UPI")\r\n                        assess_label_idx = find_row_index(tbl, i + 1, "29.ASSESS VALUE")\r\n                        rate_row_idx = find_row_index(tbl, i + 1, "Rate")\r\n                        amount_row_idx = find_row_index(tbl, i + 1, "Amount")\r\n\r\n                        if None in (qty_row_idx, assess_label_idx, rate_row_idx, amount_row_idx):\r\n                            continue\r\n\r\n                        if item_row_idx >= len(tbl) or qty_row_idx + 1 >= len(tbl) or assess_label_idx + 1 >= len(tbl):\r\n                            continue\r\n\r\n                        item_row = [clean(c) for c in tbl[item_row_idx]]\r\n                        assess_data = [clean(c) for c in tbl[assess_label_idx + 1]]\r\n                        rate_row = [clean(c) for c in tbl[rate_row_idx]]\r\n                        amount_row = [clean(c) for c in tbl[amount_row_idx]]\r\n\r\n                        item_sno = item_row[3] if len(item_row) > 3 else ""\r\n                        if not re.fullmatch(r"\\d+", item_sno or ""):\r\n                            continue\r\n\r\n                        rows.append({\r\n                            "Port Code": port_code,\r\n                            "BE No": actual_be_no,\r\n                            "BE Date": be_date,\r\n                            "Exchange Rate": exchange_rate,\r\n                            "Document BE ID": document_be_id,\r\n                            "Item SNo": int(item_sno),\r\n                            "CTH": item_row[4] if len(item_row) > 4 else "",\r\n                            "Description": txt(item_row[6] if len(item_row) > 6 else ""),\r\n                            "Assessable Value": num(assess_data[14] if len(assess_data) > 14 else ""),\r\n                            "Total Customs Duty": num(assess_data[22] if len(assess_data) > 22 else ""),\r\n                            "BCD Rate %": num(rate_row[3] if len(rate_row) > 3 else ""),\r\n                            "BCD Amount": num(amount_row[3] if len(amount_row) > 3 else ""),\r\n                            "SWS Rate %": num(rate_row[5] if len(rate_row) > 5 else ""),\r\n                            "SWS Amount": num(amount_row[5] if len(amount_row) > 5 else ""),\r\n                            "IGST Rate %": num(rate_row[8] if len(rate_row) > 8 else ""),\r\n                            "IGST Amount": num(amount_row[8] if len(amount_row) > 8 else ""),\r\n                            "Duty Page": pno,\r\n                        })\r\n\r\n    deduped = {r["Item SNo"]: r for r in rows}\r\n    return [deduped[k] for k in sorted(deduped)]\r\n\r\n\r\ndef style_title(ws, title: str, end_col: int):\r\n    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)\r\n    c = ws["A1"]\r\n    c.value = title\r\n    c.font = Font(bold=True, color="FFFFFF", size=13)\r\n    c.fill = TITLE_FILL\r\n    c.alignment = Alignment(horizontal="center", vertical="center")\r\n\r\n\r\ndef style_header_row(ws, row_no: int, headers: List[str]):\r\n    for col_idx, header in enumerate(headers, start=1):\r\n        cell = ws.cell(row=row_no, column=col_idx, value=header)\r\n        cell.font = Font(bold=True, color="000000")\r\n        cell.fill = HEADER_FILL\r\n        cell.border = Border(bottom=THIN_GRAY)\r\n        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)\r\n\r\n\r\ndef apply_zebra(ws, start_row: int, end_row: int, end_col: int):\r\n    for r_idx in range(start_row, end_row + 1):\r\n        if r_idx % 2 == 0:\r\n            for c_idx in range(1, end_col + 1):\r\n                ws.cell(row=r_idx, column=c_idx).fill = ZEBRA_FILL\r\n\r\n\r\ndef get_next_mapping_version(wb) -> int:\r\n    versions = []\r\n    pat = re.compile(r"^Mapping_v(\\d+)$", flags=re.IGNORECASE)\r\n    for s in wb.sheetnames:\r\n        m = pat.match(s)\r\n        if m:\r\n            versions.append(int(m.group(1)))\r\n    return max(versions) + 1 if versions else 1\r\n\r\n\r\ndef write_item_wise_sheet(wb, combined_rows: List[Dict], pdf_name: str):\r\n    if "Item_Wise_Duty" in wb.sheetnames:\r\n        del wb["Item_Wise_Duty"]\r\n    ws = wb.create_sheet("Item_Wise_Duty", 0)\r\n\r\n    headers = [\r\n        "Port Code", "BE No", "BE Date", "Exchange Rate", "Document BE ID",\r\n        "Item SNo", "CTH", "Description", "Unit Price", "Quantity", "UQC",\r\n        "Amount", "Amount INR", "Assessable Value", "Total Customs Duty",\r\n        "BCD Rate %", "BCD Amount", "SWS Rate %", "SWS Amount", "IGST Rate %",\r\n        "IGST Amount", "Total Shipment Value", "Per Piece Cost", "Invoice Page",\r\n        "Duty Page",\r\n    ]\r\n\r\n    style_title(ws, f"Bill of Entry - Item Wise Extraction | {pdf_name}", len(headers))\r\n    ws.row_dimensions[1].height = 22\r\n\r\n    style_header_row(ws, 3, headers)\r\n\r\n    for r_idx, row in enumerate(combined_rows, start=4):\r\n        total_shipment_value = None\r\n        per_piece_cost = None\r\n\r\n        amount_inr = row.get("Amount INR")\r\n        bcd_amount = row.get("BCD Amount")\r\n        sws_amount = row.get("SWS Amount")\r\n        qty = row.get("Quantity")\r\n\r\n        if amount_inr is not None or bcd_amount is not None or sws_amount is not None:\r\n            total_shipment_value = (amount_inr or 0) + (bcd_amount or 0) + (sws_amount or 0)\r\n\r\n        if total_shipment_value is not None and qty not in (None, 0):\r\n            per_piece_cost = total_shipment_value / qty\r\n\r\n        row_to_write = {\r\n            **row,\r\n            "Total Shipment Value": total_shipment_value,\r\n            "Per Piece Cost": per_piece_cost,\r\n        }\r\n\r\n        for c_idx, header in enumerate(headers, start=1):\r\n            ws.cell(row=r_idx, column=c_idx, value=row_to_write.get(header))\r\n\r\n    if combined_rows:\r\n        apply_zebra(ws, 4, 3 + len(combined_rows), len(headers))\r\n\r\n    num_cols = {"D", "I", "J", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W"}\r\n    for col_letter in num_cols:\r\n        for row_no in range(4, 4 + len(combined_rows)):\r\n            ws[f"{col_letter}{row_no}"].number_format = \'#,##0.00\'\r\n\r\n    widths = {\r\n        "A": 12, "B": 12, "C": 12, "D": 13, "E": 18, "F": 10, "G": 12,\r\n        "H": 52, "I": 12, "J": 12, "K": 10, "L": 14, "M": 14, "N": 15,\r\n        "O": 16, "P": 11, "Q": 13, "R": 11, "S": 13, "T": 11, "U": 13,\r\n        "V": 16, "W": 14, "X": 11, "Y": 10\r\n    }\r\n    for col, width in widths.items():\r\n        ws.column_dimensions[col].width = width\r\n\r\n    ws.freeze_panes = "A4"\r\n    ws.auto_filter.ref = f"A3:Y{max(3, 3 + len(combined_rows))}"\r\n    ws.sheet_view.showGridLines = False\r\n\r\n\r\ndef write_summary_sheet(\r\n    wb,\r\n    pdf_file: Path,\r\n    combined_rows: List[Dict],\r\n    actual_be_no: Optional[str],\r\n    be_date: Optional[str],\r\n    port_code: Optional[str],\r\n    exchange_rate: Optional[float],\r\n    document_be_id: Optional[str],\r\n    header_item_count: Optional[int],\r\n):\r\n    if "Summary" in wb.sheetnames:\r\n        del wb["Summary"]\r\n    summary = wb.create_sheet("Summary", 1)\r\n\r\n    style_title(summary, "Bill of Entry Summary", 4)\r\n\r\n    for idx, h in enumerate(["Field", "Value"], start=1):\r\n        c = summary.cell(row=3, column=idx, value=h)\r\n        c.font = Font(bold=True)\r\n        c.fill = HEADER_FILL\r\n        c.alignment = Alignment(horizontal="center")\r\n\r\n    last_row = 3 + len(combined_rows)\r\n    extracted_items = len(combined_rows)\r\n    match_status = "PASS" if (header_item_count is not None and header_item_count == extracted_items) else "CHECK"\r\n\r\n    summary_rows = [\r\n        ("Source PDF", pdf_file.name),\r\n        ("Port Code", port_code),\r\n        ("BE No", actual_be_no),\r\n        ("BE Date", be_date),\r\n        ("Exchange Rate", exchange_rate),\r\n        ("Document BE ID", document_be_id),\r\n        ("Header Total Item Number", header_item_count),\r\n        ("Total Items Extracted", extracted_items),\r\n        ("Item Count Status", match_status),\r\n        ("Total Amount (Foreign Currency)", f"=SUM(Item_Wise_Duty!L4:L{last_row})" if combined_rows else 0),\r\n        ("Total Amount (INR)", f"=SUM(Item_Wise_Duty!M4:M{last_row})" if combined_rows else 0),\r\n        ("Total Assessable Value", f"=SUM(Item_Wise_Duty!N4:N{last_row})" if combined_rows else 0),\r\n        ("Total Customs Duty", f"=SUM(Item_Wise_Duty!O4:O{last_row})" if combined_rows else 0),\r\n        ("Total BCD Amount", f"=SUM(Item_Wise_Duty!Q4:Q{last_row})" if combined_rows else 0),\r\n        ("Total SWS Amount", f"=SUM(Item_Wise_Duty!S4:S{last_row})" if combined_rows else 0),\r\n        ("Total IGST Amount", f"=SUM(Item_Wise_Duty!U4:U{last_row})" if combined_rows else 0),\r\n        ("Total Shipment Value", f"=SUM(Item_Wise_Duty!V4:V{last_row})" if combined_rows else 0),\r\n    ]\r\n\r\n    for r_idx, (field, value) in enumerate(summary_rows, start=4):\r\n        summary.cell(row=r_idx, column=1, value=field)\r\n        summary.cell(row=r_idx, column=2, value=value)\r\n        if r_idx % 2 == 0:\r\n            summary.cell(row=r_idx, column=1).fill = ZEBRA_FILL\r\n            summary.cell(row=r_idx, column=2).fill = ZEBRA_FILL\r\n\r\n    for r_idx, (field, _) in enumerate(summary_rows, start=4):\r\n        if field in {"Header Total Item Number", "Total Items Extracted", "Item Count Status"}:\r\n            summary.cell(row=r_idx, column=1).fill = NOTE_FILL\r\n            summary.cell(row=r_idx, column=2).fill = NOTE_FILL\r\n            summary.cell(row=r_idx, column=1).font = Font(bold=True)\r\n            summary.cell(row=r_idx, column=2).font = Font(bold=True)\r\n\r\n    summary.column_dimensions["A"].width = 30\r\n    summary.column_dimensions["B"].width = 20\r\n    summary.freeze_panes = "A4"\r\n    summary.sheet_view.showGridLines = False\r\n\r\n\r\ndef write_mapping_sheet(wb, combined_rows: List[Dict]):\r\n    version_no = get_next_mapping_version(wb)\r\n    sheet_name = f"Mapping_v{version_no}"\r\n    ws = wb.create_sheet(sheet_name)\r\n\r\n    headers = [\r\n        "Item SNo",\r\n        "Description (Auto from BOE)",\r\n        "Shipment Type",\r\n        "Sub Assembly",\r\n        "Allocation Block",\r\n        "Allocation Type",\r\n        "Supplier Code",\r\n        "Sap Code_FG",\r\n        "Sap Code_Others",\r\n        "Sap Name_FG",\r\n        "Sap Name_Others",\r\n        "Set Qty Override",\r\n        "Remarks",\r\n    ]\r\n\r\n    instructions = [\r\n        "Auto", "Auto", "Select", "Optional (SB1/SB2 etc.)", "Optional (Block1/2/3)",\r\n        "Select", "Manual", "Manual", "Manual", "Manual", "Manual", "Optional", "Optional",\r\n    ]\r\n\r\n    style_title(ws, f"BOE Mapping Template - Version {version_no}", len(headers))\r\n\r\n    for col_idx, val in enumerate(instructions, start=1):\r\n        cell = ws.cell(row=2, column=col_idx, value=val)\r\n        cell.font = Font(bold=True, italic=True, color="7F6000")\r\n        cell.fill = NOTE_FILL\r\n        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)\r\n\r\n    style_header_row(ws, 3, headers)\r\n\r\n    for r_idx, row in enumerate(combined_rows, start=4):\r\n        ws.cell(r_idx, 1, row.get("Item SNo"))\r\n        ws.cell(r_idx, 2, row.get("Description"))\r\n        for c in range(3, 14):\r\n            ws.cell(r_idx, c, "")\r\n\r\n    for r in ws.iter_rows(min_row=2, max_row=3 + len(combined_rows), min_col=1, max_col=len(headers)):\r\n        for cell in r:\r\n            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)\r\n\r\n    for r in range(1, 4 + len(combined_rows)):\r\n        ws.row_dimensions[r].height = 18\r\n\r\n    if combined_rows:\r\n        apply_zebra(ws, 4, 3 + len(combined_rows), len(headers))\r\n\r\n    widths = {\r\n        "A": 10, "B": 55, "C": 16, "D": 16, "E": 16, "F": 18,\r\n        "G": 16, "H": 18, "I": 20, "J": 22, "K": 22, "L": 16, "M": 22,\r\n    }\r\n    for col, width in widths.items():\r\n        ws.column_dimensions[col].width = width\r\n\r\n    ws.freeze_panes = "A4"\r\n    ws.auto_filter.ref = f"A3:M{max(3, 3 + len(combined_rows))}"\r\n    ws.sheet_view.showGridLines = False\r\n\r\n    last_row = 3 + len(combined_rows)\r\n\r\n    dv_shipment = DataValidation(type="list", formula1=\'"CBU,SKD,Comp,Spares"\', allow_blank=True)\r\n    ws.add_data_validation(dv_shipment)\r\n    dv_shipment.add(f"C4:C{last_row}")\r\n\r\n    dv_alloc = DataValidation(type="list", formula1=\'"BLCBM+AV,CBM,No Alloc"\', allow_blank=True)\r\n    ws.add_data_validation(dv_alloc)\r\n    dv_alloc.add(f"F4:F{last_row}")\r\n\r\n\r\ndef write_excel(\r\n    pdf_file: Path,\r\n    combined_rows: List[Dict],\r\n    actual_be_no: Optional[str],\r\n    be_date: Optional[str],\r\n    port_code: Optional[str],\r\n    exchange_rate: Optional[float],\r\n    document_be_id: Optional[str],\r\n    header_item_count: Optional[int],\r\n) -> Path:\r\n    \r\n    # --- CHANGED HERE: Hardcoded the output file name to exactly BOE.xlsx ---\r\n    out_name = "BOE.xlsx"\r\n    out_path = OUTPUT_FOLDER / out_name\r\n\r\n    if out_path.exists():\r\n        wb = load_workbook(out_path)\r\n    else:\r\n        wb = Workbook()\r\n        if "Sheet" in wb.sheetnames:\r\n            del wb["Sheet"]\r\n\r\n    write_item_wise_sheet(wb, combined_rows, pdf_file.name)\r\n    write_summary_sheet(\r\n        wb=wb,\r\n        pdf_file=pdf_file,\r\n        combined_rows=combined_rows,\r\n        actual_be_no=actual_be_no,\r\n        be_date=be_date,\r\n        port_code=port_code,\r\n        exchange_rate=exchange_rate,\r\n        document_be_id=document_be_id,\r\n        header_item_count=header_item_count,\r\n    )\r\n    write_mapping_sheet(wb, combined_rows)\r\n\r\n    wb.save(out_path)\r\n    return out_path\r\n\r\ndef process_one_pdf(pdf_file: Path) -> Optional[Path]:\r\n    info(f"Processing: {pdf_file.name}")\r\n\r\n    port_code, actual_be_no, be_date, document_be_id, header_item_count = extract_header_from_first_page_table(pdf_file)\r\n    exchange_rate = extract_exchange_rate(pdf_file)\r\n\r\n    if not actual_be_no:\r\n        warn(f"Actual BE No not found in {pdf_file.name}. File name fallback will be used.")\r\n\r\n    invoice_items = extract_invoice_items(pdf_file, port_code, actual_be_no, be_date, exchange_rate, document_be_id)\r\n    duty_items = extract_duty_items(pdf_file, port_code, actual_be_no, be_date, exchange_rate, document_be_id)\r\n\r\n    invoice_map = {r["Item SNo"]: r for r in invoice_items}\r\n    duty_map = {r["Item SNo"]: r for r in duty_items}\r\n    all_item_nos = sorted(set(invoice_map) | set(duty_map))\r\n\r\n    combined_rows: List[Dict] = []\r\n    for sno in all_item_nos:\r\n        inv = invoice_map.get(sno, {})\r\n        dut = duty_map.get(sno, {})\r\n        amount = inv.get("Amount")\r\n        qty = inv.get("Quantity")\r\n        amount_inr = (amount * exchange_rate) if (amount is not None and exchange_rate is not None) else None\r\n        bcd_amount = dut.get("BCD Amount")\r\n        sws_amount = dut.get("SWS Amount")\r\n\r\n        total_shipment_value = None\r\n        per_piece_cost = None\r\n\r\n        if amount_inr is not None or bcd_amount is not None or sws_amount is not None:\r\n            total_shipment_value = (amount_inr or 0) + (bcd_amount or 0) + (sws_amount or 0)\r\n\r\n        if total_shipment_value is not None and qty not in (None, 0):\r\n            per_piece_cost = total_shipment_value / qty\r\n\r\n        combined_rows.append({\r\n            "Port Code": port_code,\r\n            "BE No": actual_be_no,\r\n            "BE Date": be_date,\r\n            "Exchange Rate": exchange_rate,\r\n            "Document BE ID": document_be_id,\r\n            "Item SNo": sno,\r\n            "CTH": inv.get("CTH") or dut.get("CTH"),\r\n            "Description": inv.get("Description") or dut.get("Description"),\r\n            "Unit Price": inv.get("Unit Price"),\r\n            "Quantity": qty,\r\n            "UQC": inv.get("UQC"),\r\n            "Amount": amount,\r\n            "Amount INR": amount_inr,\r\n            "Assessable Value": dut.get("Assessable Value"),\r\n            "Total Customs Duty": dut.get("Total Customs Duty"),\r\n            "BCD Rate %": dut.get("BCD Rate %"),\r\n            "BCD Amount": bcd_amount,\r\n            "SWS Rate %": dut.get("SWS Rate %"),\r\n            "SWS Amount": sws_amount,\r\n            "IGST Rate %": dut.get("IGST Rate %"),\r\n            "IGST Amount": dut.get("IGST Amount"),\r\n            "Total Shipment Value": total_shipment_value,\r\n            "Per Piece Cost": per_piece_cost,\r\n            "Invoice Page": inv.get("Invoice Page"),\r\n            "Duty Page": dut.get("Duty Page"),\r\n        })\r\n\r\n    out_path = write_excel(\r\n        pdf_file=pdf_file,\r\n        combined_rows=combined_rows,\r\n        actual_be_no=actual_be_no,\r\n        be_date=be_date,\r\n        port_code=port_code,\r\n        exchange_rate=exchange_rate,\r\n        document_be_id=document_be_id,\r\n        header_item_count=header_item_count,\r\n    )\r\n\r\n    ok(\r\n        f"Done: {pdf_file.name} | Port: {port_code or \'-\'} | BE No: {actual_be_no or \'-\'} | "\r\n        f"Date: {be_date or \'-\'} | Items: {len(combined_rows)} | Header Items: {header_item_count or \'-\'} | Output: {out_path.name}"\r\n    )\r\n    return out_path\r\n\r\n\r\ndef main() -> int:\r\n    banner("BOE PDF EXTRACTION STARTED")\r\n\r\n    pdf_files = sorted([p for p in PDF_FOLDER.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"])\r\n\r\n    if not pdf_files:\r\n        err(f"No PDF files found in folder: {PDF_FOLDER}")\r\n        input("\\nPress Enter to exit...")\r\n        return 1\r\n\r\n    info(f"Folder: {PDF_FOLDER}")\r\n    info(f"PDF files found: {len(pdf_files)}")\r\n\r\n    success_count = 0\r\n    failed_count = 0\r\n    failed_files: List[str] = []\r\n\r\n    for idx, pdf_file in enumerate(pdf_files, start=1):\r\n        print(f"\\n----- File {idx} of {len(pdf_files)} -----")\r\n        try:\r\n            result = process_one_pdf(pdf_file)\r\n            if result:\r\n                success_count += 1\r\n            else:\r\n                failed_count += 1\r\n                failed_files.append(pdf_file.name)\r\n        except Exception as e:\r\n            failed_count += 1\r\n            failed_files.append(pdf_file.name)\r\n            err(f"Failed: {pdf_file.name}")\r\n            err(str(e))\r\n            traceback.print_exc()\r\n\r\n    banner("PROCESS COMPLETED")\r\n    ok(f"Successful: {success_count}")\r\n    if failed_count:\r\n        warn(f"Failed: {failed_count}")\r\n        for f in failed_files:\r\n            warn(f" - {f}")\r\n    else:\r\n        ok("Failed: 0")\r\n\r\n    print("\\nOutput folder:")\r\n    print(OUTPUT_FOLDER)\r\n\r\n    input("\\nPress Enter to close...")\r\n    return 0\r\n\r\n\r\nif __name__ == "__main__":\r\n    try:\r\n        sys.exit(main())\r\n    except Exception as e:\r\n        print("\\n[FATAL ERROR] The script crashed!")\r\n        traceback.print_exc()\r\n        input("\\nPress Enter to close this window...")\r\n        sys.exit(1)'


def _load_extractor_engine():
    sibling = Path(__file__).resolve().with_name("Extract_BoE_2026.py")
    if sibling.exists():
        spec = importlib.util.spec_from_file_location("boe_original_extractor", sibling)
        if spec is not None and spec.loader is not None:
            module = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(module)
            return module

    module = types.ModuleType("boe_embedded_extractor")
    module.__file__ = str(Path(__file__).resolve())
    module.__package__ = ""
    exec(
        compile(_ORIGINAL_EXTRACTOR_SOURCE, "Extract_BoE_2026.py", "exec"),
        module.__dict__,
    )
    return module


extractor = _load_extractor_engine()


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
    st.success("Original engine: connected (standalone-safe)")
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
        "<div class='info-card'><div class='eyebrow'>Original logic</div><div class='value'>Unchanged engine</div><div class='note'>The existing extraction, calculation, sheet-writing, and dropdown functions are loaded without changing their logic.</div></div>",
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
