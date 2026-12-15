# PDF Invoice & Customs to Excel — CLI, Desktop GUI & MCP Server (`pdf-invoice-excel-mcp`)

[![Glama MCP Server](https://glama.ai/mcp/servers/Liux1663/pdf-invoice-excel-mcp/badges/score.svg)](https://glama.ai/mcp/servers/Liux1663/pdf-invoice-excel-mcp)
[![PyPI version](https://img.shields.io/pypi/v/pdf-invoice-excel-mcp)](https://pypi.org/project/pdf-invoice-excel-mcp/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)

100% local, zero-API-key **Python CLI**, **Desktop GUI**, and **Model Context Protocol (MCP) Server** that batch-converts English & Chinese PDF invoices, commercial customs packing lists, and bank statements into clean, styled multi-sheet Excel (`.xlsx`) workbooks (`Summary` + `Line_Items`).

> **Need custom multi-template invoice parsers, scanned PDF OCR, Shopify/ERP auto-sync, or a 1-click Windows `.exe` for your accounting/ops team?**
> Built to your exact documents by the author (`$95–$495`, 24–72h delivery, free accuracy test on 2 redacted samples):
> **[Order via Fiverr Escrow ($95+)](https://www.fiverr.com/pulsedata_dev/build-a-custom-python-scraper-or-batch-pdf-to-excel-extractor)** · **[Direct Fixed Quote (`vulnpulse.asia/hire`)](https://vulnpulse.asia/hire)**

---

## Why Use This?
- **100% Local & Private**: Sensitive invoices, VAT IDs, and supplier prices never leave your machine (powered by `PyMuPDF` + `OpenPyXL`).
- **Dual-Sheet Styled Excel Output**:
  - `Summary` sheet: File, Pages, Header/Vendor, Invoice/Ref #, Date, Currency (`USD`/`CNY`/`EUR`/`GBP`/`SGD`), Total Amount, Tax/VAT, Contact Email, Table Row Count.
  - `Line_Items` sheet: Automatically detects embedded PDF tables and merges every line item across all PDFs with freeze panes, auto-filters, and column auto-sizing.
- **Works Three Ways**: Command-line batch script, built-in Desktop GUI (`--gui`), or **MCP Server** directly inside Claude Desktop / Cursor / Windsurf.

---

## 1. Quickstart (CLI & Desktop GUI)

```bash
pip install pdf-invoice-excel-mcp
```

### Batch Convert a Folder via CLI
```bash
pdf-invoice-excel -i ./invoices_folder -o ./monthly_summary.xlsx
```

### Launch the Built-in Desktop GUI
```bash
pdf-invoice-excel --gui
```

### Python Library Usage
```python
from invoice_mcp import batch_extract_pdfs, extract_single_pdf

summary, line_items = extract_single_pdf("./invoice_001.pdf")
print(summary["Invoice / Ref #"], summary["Currency"], summary["Total Amount"])

res = batch_extract_pdfs("./invoices_folder", "./output.xlsx")
print(res)  # {'filesProcessed': 12, 'tableRows': 84, 'sheets': ['Summary', 'Line_Items'], ...}
```

---

## 2. Claude Desktop / Cursor / Windsurf MCP Setup

Let your AI assistant inspect local invoice folders and generate Excel summaries directly on your machine:

```json
{
  "mcpServers": {
    "pdf-invoice-excel": {
      "command": "uvx",
      "args": ["pdf-invoice-excel-mcp"]
    }
  }
}
```

### Exposed MCP Tools
1. `list_pdfs(input_dir)` — List every `.pdf` file in a folder with file size (KB) and page count.
2. `extract_pdf_invoice(pdf_path)` — Parse header metadata (`Invoice #`, `Date`, `Currency`, `Total`, `Tax/VAT`, `Email`) and tabular line items from a single PDF as JSON.
3. `batch_pdfs_to_excel(input_dir, output_xlsx)` — Convert an entire folder of PDFs into a styled multi-sheet `.xlsx` workbook.

---

## 3. Custom Enterprise Templates & Turnkey Delivery

Standard regex/table rules work out of the box on clean text PDFs. If your team deals with complex multi-vendor layouts, scanned/OCR PDFs, customs HS-code mapping, ERP/Shopify sync, or wants a **standalone double-click Windows `.exe`** with zero Python installation:

| Package | Turnaround | Order / Quote |
| :--- | :--- | :--- |
| **Custom PDF / Scraper Script (`$95–$245`)** | 2–3 Days | [Order on Fiverr Escrow](https://www.fiverr.com/pulsedata_dev/build-a-custom-python-scraper-or-batch-pdf-to-excel-extractor) |
| **Turnkey Windows `.exe` Desktop App (`$495`)** | 3–5 Days | [Order on Fiverr Escrow](https://www.fiverr.com/pulsedata_dev/build-a-custom-python-scraper-or-batch-pdf-to-excel-extractor) |
| **Shopify API / ERP Sync / FastAPI Dashboard** | 3–10 Days | [vulnpulse.asia/hire](https://vulnpulse.asia/hire) · Email `support@vulnpulse.asia` |

<!-- mcp-name: io.github.Liux1663/pdf-invoice-excel-mcp -->
