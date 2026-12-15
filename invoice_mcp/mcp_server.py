# -*- coding: utf-8 -*-
"""FastMCP server exposing local PDF Invoice / Customs -> Excel tools for Claude, Cursor & Windsurf."""
from __future__ import annotations

import json
from typing import Annotated

from mcp.server.fastmcp import FastMCP
from mcp.types import ToolAnnotations
from pydantic import Field

from invoice_mcp.extractor import batch_extract_pdfs, extract_single_pdf, list_pdfs_in_folder

mcp = FastMCP(
    "pdf-invoice-excel-mcp",
    instructions=(
        "Local privacy-first, zero-API-key PDF invoice, commercial customs packing list, and bank statement "
        "extractor that parses structured header fields and multi-row line-item tables directly into styled "
        "multi-sheet Excel (.xlsx) workbooks completely offline. Start with list_pdfs to inspect a directory, "
        "use extract_pdf_invoice to preview a single file's JSON structure, or run batch_pdfs_to_excel to "
        "convert an entire folder of PDFs into a formatted Summary + Line_Items Excel workbook."
    ),
)


@mcp.tool(
    title="List Local PDF Files",
    annotations=ToolAnnotations(
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
def list_pdfs(
    input_dir: Annotated[
        str,
        Field(
            description=(
                "Absolute or relative path to an existing local directory containing PDF invoices, "
                "customs packing lists, or bank statements (for example, '/data/invoices' or 'C:/invoices')."
            ),
            min_length=1,
        ),
    ],
) -> str:
    """List every .pdf file inside a local directory with filename, file size in KB, and page count.

    Use this read-only discovery tool first to inspect available PDF documents before running
    single-file extraction (`extract_pdf_invoice`) or batch Excel export (`batch_pdfs_to_excel`).

    Returns a JSON string with shape:
    `{"files": [{"file": "INV-001.pdf", "path": "...", "pages": 2, "size_kb": 148.5}]}`.
    Raises a descriptive error if `input_dir` does not exist or is not a directory.
    """
    return json.dumps({"files": list_pdfs_in_folder(input_dir)}, ensure_ascii=False, indent=2)


@mcp.tool(
    title="Extract Single PDF Invoice to JSON",
    annotations=ToolAnnotations(
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
def extract_pdf_invoice(
    pdf_path: Annotated[
        str,
        Field(
            description=(
                "Absolute or relative path to a single local .pdf file to inspect and parse "
                "(for example, '/data/invoices/INV-2026-001.pdf'). Must point to a readable PDF document."
            ),
            min_length=1,
        ),
    ],
    max_line_items: Annotated[
        int,
        Field(
            default=200,
            ge=1,
            le=2000,
            description=(
                "Maximum number of extracted table line-item rows to include in the returned JSON payload "
                "(default 200, allowed range 1-2000) to keep LLM context compact."
            ),
        ),
    ] = 200,
) -> str:
    """Parse structured invoice header fields and embedded table rows from a single local PDF file offline.

    Extracts key financial metadata — including vendor name, invoice/reference number, issue date,
    currency (USD/EUR/GBP/CNY/SGD), subtotal, VAT/tax amount, grand total, and vendor email — plus
    normalized table rows from embedded PDF tables without uploading files to external APIs.

    Returns a JSON string with shape:
    `{"summary": {...header fields...}, "lineItems": [...], "totalLineItems": <int>}`.
    Use this tool to validate field parsing on 1-2 sample files before running `batch_pdfs_to_excel`.
    """
    summary, line_items = extract_single_pdf(pdf_path)
    return json.dumps(
        {
            "summary": summary,
            "lineItems": line_items[:max_line_items],
            "totalLineItems": len(line_items),
        },
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(
    title="Batch Convert PDFs to Styled Excel Workbook",
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
def batch_pdfs_to_excel(
    input_dir: Annotated[
        str,
        Field(
            description=(
                "Absolute or relative path to a local folder containing one or more .pdf invoices, "
                "customs packing lists, or statements to convert in batch (for example, '/data/invoices')."
            ),
            min_length=1,
        ),
    ],
    output_xlsx: Annotated[
        str,
        Field(
            description=(
                "Destination file path for the generated multi-sheet Excel workbook ending in '.xlsx' "
                "(for example, '/data/out/invoices_summary.xlsx'). Parent directories are created if needed "
                "and any existing file at the exact path is overwritten."
            ),
            min_length=5,
        ),
    ],
) -> str:
    """Batch-extract every .pdf document in `input_dir` into a styled two-sheet Excel (.xlsx) workbook offline.

    Generates an auto-fitted, filter-enabled `.xlsx` file containing:
    - `Summary` sheet: one row per PDF with filename, page count, vendor, invoice number, date, currency, tax, total, and status.
    - `Line_Items` sheet: all extracted table rows linked back to their source PDF filename.

    Runs 100% locally with PyMuPDF + OpenPyXL so sensitive financial data never leaves the machine.
    Returns a JSON summary containing `processedFiles`, `totalLineItems`, `outputPath`, and any per-file warnings.
    """
    result = batch_extract_pdfs(input_dir, output_xlsx)
    return json.dumps(result, ensure_ascii=False, indent=2)


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
