# -*- coding: utf-8 -*-
from pathlib import Path
import openpyxl
import pymupdf

from invoice_mcp import batch_extract_pdfs, extract_single_pdf, list_pdfs_in_folder


def _make_sample_invoice(pdf_path: Path) -> None:
    doc = pymupdf.open()
    p = doc.new_page(width=595, height=842)
    p.insert_text((45, 55), "ACME GLOBAL FREIGHT LLC", fontsize=15)
    p.insert_text((45, 85), "Invoice No: INV-2026-4410", fontsize=10)
    p.insert_text((45, 102), "Invoice Date: 2026-12-14", fontsize=10)
    p.insert_text((45, 119), "Contact: ap@acmeglobal-demo.com", fontsize=10)

    # Simple 3-row bordered table
    x0, y0, col_w, rh = 45, 150, [100, 220, 80, 90], 24
    rows = [
        ["SKU", "Item", "Qty", "Amount"],
        ["A-101", "Thermal Label Printer", "10", "$1,200.00"],
        ["B-202", "Freight Handling Fee", "1", "$350.00"],
    ]
    tw = sum(col_w)
    th = rh * len(rows)
    for r in range(len(rows) + 1):
        p.draw_line((x0, y0 + r * rh), (x0 + tw, y0 + r * rh), color=(0.2, 0.2, 0.2), width=0.6)
    cx = x0
    for cw in col_w:
        p.draw_line((cx, y0), (cx, y0 + th), color=(0.2, 0.2, 0.2), width=0.6)
        cx += cw
    p.draw_line((x0 + tw, y0), (x0 + tw, y0 + th), color=(0.2, 0.2, 0.2), width=0.6)
    for ri, row in enumerate(rows):
        cx = x0
        for ci, val in enumerate(row):
            p.insert_textbox(pymupdf.Rect(cx + 4, y0 + ri * rh + 4, cx + col_w[ci] - 4, y0 + (ri + 1) * rh - 2), val, fontsize=9)
            cx += col_w[ci]

    p.insert_text((360, 250), "VAT: USD 124.00", fontsize=10)
    p.insert_text((360, 270), "Grand Total: USD 1,674.00", fontsize=11)
    doc.save(str(pdf_path))
    doc.close()


def test_end_to_end_extraction(tmp_path: Path) -> None:
    in_dir = tmp_path / "pdfs"
    in_dir.mkdir()
    pdf_file = in_dir / "inv_4410.pdf"
    _make_sample_invoice(pdf_file)

    listed = list_pdfs_in_folder(in_dir)
    assert len(listed) == 1 and listed[0]["pages"] == 1

    summary, items = extract_single_pdf(pdf_file)
    assert summary["Invoice / Ref #"] == "INV-2026-4410"
    assert summary["Date"] == "2026-12-14"
    assert summary["Currency"] == "USD"
    assert summary["Total Amount"] == 1674.0
    assert summary["Tax / VAT"] == 124.0
    assert summary["Contact Email"] == "ap@acmeglobal-demo.com"
    assert len(items) == 3

    out_xlsx = tmp_path / "out.xlsx"
    res = batch_extract_pdfs(in_dir, out_xlsx)
    assert res["filesProcessed"] == 1
    assert res["tableRows"] == 3
    assert out_xlsx.exists()

    wb = openpyxl.load_workbook(out_xlsx)
    assert wb.sheetnames == ["Summary", "Line_Items"]
    assert wb["Summary"].max_row == 2
    assert wb["Line_Items"].max_row == 4
