# -*- coding: utf-8 -*-
"""CLI & optional desktop GUI entrypoint (`pdf-invoice-excel`)."""
from __future__ import annotations

import argparse
from pathlib import Path

from invoice_mcp.extractor import batch_extract_pdfs


def launch_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.title("PDF Invoice / Customs -> Excel Extractor")
    root.geometry("540x235")
    root.resizable(False, False)

    in_var = tk.StringVar()
    out_var = tk.StringVar(value=str(Path.home() / "Desktop" / "Extracted_Invoices.xlsx"))
    status_var = tk.StringVar(value="Select a folder containing PDF files and click Extract.")

    def pick_in() -> None:
        d = filedialog.askdirectory(title="Select PDF Folder")
        if d:
            in_var.set(d)

    def pick_out() -> None:
        f = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Workbook", "*.xlsx")])
        if f:
            out_var.set(f)

    def run_now() -> None:
        if not in_var.get().strip():
            messagebox.showwarning("Missing folder", "Please select a PDF folder first.")
            return
        try:
            res = batch_extract_pdfs(in_var.get().strip(), out_var.get().strip())
            status_var.set(f"Done: {res['filesProcessed']} PDFs, {res['tableRows']} table rows extracted.")
            messagebox.showinfo("Complete", f"Processed {res['filesProcessed']} PDFs!\nSaved to:\n{res['output']}")
        except Exception as exc:
            status_var.set(f"Error: {exc}")
            messagebox.showerror("Error", str(exc))

    tk.Label(root, text="PDF Folder:").place(x=20, y=24)
    tk.Entry(root, textvariable=in_var, width=48).place(x=105, y=24)
    tk.Button(root, text="Browse...", command=pick_in, width=9).place(x=452, y=20)

    tk.Label(root, text="Output .xlsx:").place(x=20, y=68)
    tk.Entry(root, textvariable=out_var, width=48).place(x=105, y=68)
    tk.Button(root, text="Save As...", command=pick_out, width=9).place(x=452, y=64)

    tk.Button(
        root, text="Extract All PDFs to Styled Excel (.xlsx)", command=run_now,
        bg="#10b981", fg="white", font=("Segoe UI", 10, "bold"), width=34, height=2,
    ).place(x=115, y=118)
    tk.Label(root, textvariable=status_var, fg="#475569").place(x=20, y=192)
    root.mainloop()


def main() -> None:
    parser = argparse.ArgumentParser(description="Batch extract PDF invoices/customs/statements into styled Excel.")
    parser.add_argument("--input", "-i", help="Input folder containing .pdf files")
    parser.add_argument("--output", "-o", default="extracted_invoices.xlsx", help="Output .xlsx file path")
    parser.add_argument("--gui", action="store_true", help="Launch desktop GUI window")
    args = parser.parse_args()

    if args.gui or not args.input:
        launch_gui()
        return

    res = batch_extract_pdfs(args.input, args.output)
    print(f"OK: processed={res['filesProcessed']} tableRows={res['tableRows']} errors={len(res['errors'])} -> {res['output']}")
    print("Need custom multi-template parsers, OCR, or 1-click Windows .exe? https://vulnpulse.asia/hire")


if __name__ == "__main__":
    main()
