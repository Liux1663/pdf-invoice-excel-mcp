# -*- coding: utf-8 -*-
"""FastMCP server exposing local PDF Invoice / Customs -> Excel tools for Claude, Cursor & Windsurf."""
from __future__ import annotations

import json
from mcp.server.fastmcp import FastMCP

from invoice_mcp.extractor import batch_extract_pdfs, extract_single_pdf, list_pdfs_in_folder

mcp = FastMCP(
    "pdf-invoice-excel-mcp",
    instructions=(
        "Local zero-API-key PDF invoice, customs packing list, and bank statement extractor "
        "that parses structured fields and line-item tables directly into styled Excel (.xlsx) workbooks."
    ),
)


@mcp.tool()
def list_pdfs(input_dir: str) -> str:
    """List all .pdf files inside a local folder with file sizes (KB) and page counts."""
    return json.dumps({"files": list_pdfs_in_folder(input_dir)}, ensure_ascii=False, indent=2)


@mcp.tool()
def extract_pdf_invoice(pdf_path: str) -> str:
    """Extract header fields (vendor, invoice #, date, currency, total, VAT/tax, email) and table rows from a single PDF."""
    summary, line_items = extract_single_pdf(pdf_path)
    return json.dumps(
        {"summary": summary, "lineItems": line_items[:200], "totalLineItems": len(line_items)},
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool()
def batch_pdfs_to_excel(input_dir: str, output_xlsx: str) -> str:
    """Batch-extract every .pdf invoice or customs form in input_dir into a styled multi-sheet Excel (.xlsx) workbook."""
    result = batch_extract_pdfs(input_dir, output_xlsx)
    return json.dumps(result, ensure_ascii=False, indent=2)


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
