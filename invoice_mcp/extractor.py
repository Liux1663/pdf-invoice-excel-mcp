# -*- coding: utf-8 -*-
"""
Core PDF Invoice / Customs / Statement -> Styled Excel (.xlsx) Extraction Engine.
Zero cloud API keys, 100% local privacy-first processing via PyMuPDF + OpenPyXL.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pymupdf

INVOICE_NO_PATTERNS = [
    re.compile(r"(?:发票号码|發票號碼|Invoice\s*(?:No\.?|Number|#)|Receipt\s*#|PO\s*#)\s*[:：#]?\s*([A-Z0-9][A-Z0-9\-/]{3,28})", re.I),
    re.compile(r"\b(INV[-_/]?\d{4,12})\b", re.I),
]
DATE_PATTERNS = [
    re.compile(r"(?:开票日期|日期|Invoice\s*Date|Date)\s*[:：]?\s*(\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}日?)", re.I),
    re.compile(r"\b(\d{4}-\d{2}-\d{2})\b"),
    re.compile(r"\b(\d{1,2}/\d{1,2}/\d{4})\b"),
]
AMOUNT_PATTERNS = [
    re.compile(r"(?:价税合计|總計|总计|Grand\s*Total|Total\s*Due|Amount\s*Due|Total\s*Amount|Balance\s*Due)\s*[:：]?\s*(?:USD|CNY|RMB|EUR|GBP|SGD|HKD|\$|¥|￥|€|£)?\s*([0-9][0-9,]*(?:\.[0-9]{1,2})?)", re.I),
    re.compile(r"(?:Total|合计|小计)\s*[:：]?\s*(?:USD|CNY|RMB|\$|¥|￥)?\s*([0-9][0-9,]*(?:\.[0-9]{1,2})?)", re.I),
]
TAX_PATTERNS = [
    re.compile(r"(?:税额|稅額|VAT|GST|Sales\s*Tax|Tax)\s*[:：]?\s*(?:USD|CNY|RMB|\$|¥|￥)?\s*([0-9][0-9,]*(?:\.[0-9]{1,2})?)", re.I),
]
EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
CURRENCY_RE = re.compile(r"\b(USD|CNY|RMB|EUR|GBP|SGD|HKD|JPY|KRW)\b|(\$|¥|￥|€|£)")


def _first_match(patterns: list[re.Pattern[str]], text: str) -> str:
    for pat in patterns:
        m = pat.search(text)
        if m:
            return m.group(1).strip()
    return ""


def _parse_float(raw: str) -> float | None:
    if not raw:
        return None
    try:
        return float(raw.replace(",", ""))
    except ValueError:
        return None


def _detect_currency(text: str) -> str:
    m = CURRENCY_RE.search(text)
    if not m:
        return ""
    tok = m.group(1) or m.group(2) or ""
    return {"$": "USD", "¥": "CNY", "￥": "CNY", "€": "EUR", "£": "GBP"}.get(tok, tok)


def list_pdfs_in_folder(input_dir: str | Path) -> list[dict[str, Any]]:
    """Inspect all .pdf files in a folder and return filename, size KB, and page count."""
    folder = Path(input_dir)
    if not folder.exists() or not folder.is_dir():
        raise FileNotFoundError(f"Directory not found: {folder}")
    out: list[dict[str, Any]] = []
    for pdf in sorted(folder.glob("*.pdf")):
        pages = 0
        try:
            doc = pymupdf.open(str(pdf))
            pages = len(doc)
            doc.close()
        except Exception:
            pages = -1
        out.append({
            "file": pdf.name,
            "path": str(pdf),
            "sizeKb": round(pdf.stat().st_size / 1024, 1),
            "pages": pages,
        })
    return out


def extract_single_pdf(pdf_path: str | Path) -> tuple[dict[str, Any], list[list[str]]]:
    """Extract summary fields and detected table rows from a single PDF file."""
    p = Path(pdf_path)
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"PDF file not found: {p}")

    doc = pymupdf.open(str(p))
    full_text_parts: list[str] = []
    line_items: list[list[str]] = []
    try:
        for page_idx, page in enumerate(doc, start=1):
            full_text_parts.append(page.get_text("text"))
            try:
                finder = page.find_tables()
                for tbl in finder.tables:
                    for row in tbl.extract():
                        cleaned = [re.sub(r"\s+", " ", str(cell or "")).strip() for cell in row]
                        if any(cleaned):
                            line_items.append([p.name, str(page_idx)] + cleaned)
            except Exception:
                pass
        page_count = len(doc)
    finally:
        doc.close()

    full_text = "\n".join(full_text_parts)
    inv_no = _first_match(INVOICE_NO_PATTERNS, full_text)
    inv_date = _first_match(DATE_PATTERNS, full_text)
    total_raw = _first_match(AMOUNT_PATTERNS, full_text)
    tax_raw = _first_match(TAX_PATTERNS, full_text)
    emails = sorted({e.lower() for e in EMAIL_RE.findall(full_text)})
    first_line = next((ln.strip() for ln in full_text.splitlines() if len(ln.strip()) >= 3), "")

    summary = {
        "File": p.name,
        "Pages": page_count,
        "Header / Vendor": first_line[:80],
        "Invoice / Ref #": inv_no,
        "Date": inv_date,
        "Currency": _detect_currency(full_text),
        "Total Amount": _parse_float(total_raw),
        "Tax / VAT": _parse_float(tax_raw),
        "Contact Email": emails[0] if emails else "",
        "Table Rows Found": len(line_items),
        "Text Preview": re.sub(r"\s+", " ", full_text).strip()[:180],
    }
    return summary, line_items


def _style_sheet(ws, header_fill_hex: str = "0F172A") -> None:
    header_fill = PatternFill(start_color=header_fill_hex, end_color=header_fill_hex, fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx in range(2, ws.max_row + 1):
        if row_idx % 2 == 0:
            for cell in ws[row_idx]:
                cell.fill = zebra_fill

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col_idx in range(1, ws.max_column + 1):
        max_len = 10
        for row_idx in range(1, min(ws.max_row + 1, 200)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, min(48, len(str(val)) + 3))
        ws.column_dimensions[get_column_letter(col_idx)].width = max_len


def batch_extract_pdfs(input_dir: str | Path, output_xlsx: str | Path) -> dict[str, Any]:
    """Batch convert all PDFs in input_dir into a styled multi-sheet Excel (.xlsx) workbook."""
    in_path = Path(input_dir)
    out_path = Path(output_xlsx)
    pdfs = sorted(in_path.glob("*.pdf"))
    if not pdfs:
        raise FileNotFoundError(f"No .pdf files found in {in_path}")

    summaries: list[dict[str, Any]] = []
    all_items: list[list[str]] = []
    errors: list[dict[str, str]] = []

    for pdf in pdfs:
        try:
            s, items = extract_single_pdf(pdf)
            summaries.append(s)
            all_items.extend(items)
        except Exception as exc:
            errors.append({"file": pdf.name, "error": str(exc)})

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    headers = [
        "File", "Pages", "Header / Vendor", "Invoice / Ref #", "Date",
        "Currency", "Total Amount", "Tax / VAT", "Contact Email",
        "Table Rows Found", "Text Preview",
    ]
    ws_sum.append(headers)
    for row in summaries:
        ws_sum.append([row[h] for h in headers])
    _style_sheet(ws_sum, "0F172A")

    if all_items:
        ws_tbl = wb.create_sheet("Line_Items")
        max_cols = max(len(r) for r in all_items)
        tbl_headers = ["File", "Page"] + [f"Col_{i}" for i in range(1, max_cols - 1)]
        ws_tbl.append(tbl_headers)
        for r in all_items:
            ws_tbl.append(r + [""] * (max_cols - len(r)))
        _style_sheet(ws_tbl, "1E3A8A")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))
    return {
        "filesProcessed": len(summaries),
        "tableRows": len(all_items),
        "errors": errors,
        "output": str(out_path),
        "sheets": wb.sheetnames,
    }
