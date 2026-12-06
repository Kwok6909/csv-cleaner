#!/usr/bin/env python3
"""
clean_csv.py — Clean a messy invoice CSV into a clean CSV + Excel file.

What it does:
  - Normalises headers: " Vendor Name " -> "vendor"
  - Trims whitespace, fixes case on names
  - Parses amounts like "$1,234.50", "1234.5", "  99 " -> 1234.5
  - Parses mixed dates ("2026/11/01", "01-11-2026", "Nov 2, 2026") -> ISO 2026-11-01
  - Removes exact duplicates (same invoice_no + vendor + amount)
  - Flags bad rows (missing invoice_no, bad amount, bad date) into a separate file
  - Writes a summary.json: rows in, rows out, duplicates removed, bad rows

Usage:
    python3 clean_csv.py sample_messy.csv -o output/
    python3 clean_csv.py input.csv -o output/ --excel

Only stdlib is required for CSV output. Excel output needs openpyxl:
    pip install openpyxl

Author: Lau (Kwok6909) — sample portfolio script for Upwork.
"""

import argparse
import csv
import json
import re
import sys
from datetime import datetime
from pathlib import Path

# Map messy header variants -> clean field name.
HEADER_MAP = {
    "vendor name": "vendor",
    "vendor": "vendor",
    "supplier": "vendor",
    "invoice no": "invoice_no",
    "invoice number": "invoice_no",
    "invoice_no": "invoice_no",
    "invoice": "invoice_no",
    "date": "date",
    "invoice date": "date",
    "amount": "amount",
    "total": "amount",
    "amount usd": "amount",
    "notes": "notes",
    "note": "notes",
}

DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%m/%d/%Y",
                "%d %b %Y", "%b %d, %Y", "%d %B %Y", "%B %d, %Y")


def clean_header(name: str) -> str:
    """' Vendor Name ' -> 'vendor'."""
    key = re.sub(r"\s+", " ", name.strip().lower())
    return HEADER_MAP.get(key, key.replace(" ", "_"))


def clean_amount(raw: str):
    """'$1,234.50' -> 1234.5. Returns None if it cannot be parsed."""
    if raw is None:
        return None
    text = str(raw).strip().replace("$", "").replace(",", "").replace("USD", "").strip()
    if not text:
        return None
    try:
        return round(float(text), 2)
    except ValueError:
        return None


def clean_date(raw: str):
    """Mixed formats -> 'YYYY-MM-DD'. Returns None if it cannot be parsed."""
    if raw is None:
        return None
    text = str(raw).strip()
    if not text:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    # Last try: ISO with time, e.g. 2026-11-01T10:00:00
    try:
        return datetime.fromisoformat(text).strftime("%Y-%m-%d")
    except ValueError:
        return None


def clean_row(row: dict, line_no: int):
    """
    Clean one row. Returns (cleaned_dict, error_or_None).
    A row is bad if invoice_no, amount or date is missing / unparsable.
    """
    vendor = (row.get("vendor") or "").strip()
    invoice_no = (row.get("invoice_no") or "").strip()
    amount = clean_amount(row.get("amount"))
    date = clean_date(row.get("date"))
    notes = (row.get("notes") or "").strip()

    errors = []
    if not invoice_no:
        errors.append("missing invoice_no")
    if amount is None:
        errors.append("bad amount")
    if date is None:
        errors.append("bad date")
    if not vendor:
        errors.append("missing vendor")

    cleaned = {
        "vendor": vendor.title() if vendor else "",
        "invoice_no": invoice_no,
        "date": date or "",
        "amount": amount if amount is not None else "",
        "notes": notes,
    }
    if errors:
        return cleaned, "; ".join(errors)
    return cleaned, None


def clean_file(input_path: Path, output_dir: Path, make_excel: bool = False):
    output_dir.mkdir(parents=True, exist_ok=True)
    cleaned_path = output_dir / "cleaned.csv"
    flagged_path = output_dir / "flagged.csv"
    summary_path = output_dir / "summary.json"

    with open(input_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if reader.fieldnames is None:
            raise ValueError("Input CSV has no header row.")
        # Normalise headers once, keep only known columns.
        field_map = {orig: clean_header(orig) for orig in reader.fieldnames}
        rows_in = 0
        cleaned_rows = []
        flagged_rows = []
        seen = set()

        for raw in reader:
            rows_in += 1
            row = {field_map[k]: (v or "") for k, v in raw.items() if k in field_map}
            cleaned, error = clean_row(row, rows_in + 1)
            if error:
                flagged_rows.append({**cleaned, "error": error})
                continue
            key = (cleaned["invoice_no"], cleaned["vendor"], cleaned["amount"])
            if key in seen:
                continue  # duplicate
            seen.add(key)
            cleaned_rows.append(cleaned)

    fields = ["vendor", "invoice_no", "date", "amount", "notes"]
    with open(cleaned_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(cleaned_rows)

    with open(flagged_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fields + ["error"])
        writer.writeheader()
        writer.writerows(flagged_rows)

    summary = {
        "input_file": input_path.name,
        "rows_in": rows_in,
        "rows_cleaned": len(cleaned_rows),
        "duplicates_removed": rows_in - len(cleaned_rows) - len(flagged_rows),
        "rows_flagged": len(flagged_rows),
        "total_amount": round(sum(r["amount"] for r in cleaned_rows), 2),
    }
    summary_path.write_text(json.dumps(summary, indent=2), encoding="utf-8")

    excel_path = None
    if make_excel:
        excel_path = write_excel(cleaned_rows, output_dir / "cleaned.xlsx")

    return summary, cleaned_path, flagged_path, excel_path


def write_excel(rows, path: Path):
    try:
        from openpyxl import Workbook
    except ImportError:
        print("openpyxl not installed — skipping Excel. Run: pip install openpyxl",
              file=sys.stderr)
        return None
    wb = Workbook()
    ws = wb.active
    ws.title = "Cleaned"
    ws.append(["Vendor", "Invoice No", "Date", "Amount", "Notes"])
    for r in rows:
        ws.append([r["vendor"], r["invoice_no"], r["date"], r["amount"], r["notes"]])
    for col in ("A", "B", "C", "D", "E"):
        ws.column_dimensions[col].width = 18
    ws["D2"].number_format = '"$"#,##0.00'
    wb.save(path)
    return path


def main():
    parser = argparse.ArgumentParser(description="Clean a messy invoice CSV.")
    parser.add_argument("input", type=Path, help="Input CSV file")
    parser.add_argument("-o", "--output", type=Path, default=Path("output"),
                        help="Output folder (default: output/)")
    parser.add_argument("--excel", action="store_true",
                        help="Also write cleaned.xlsx (needs openpyxl)")
    args = parser.parse_args()

    if not args.input.exists():
        print(f"Error: file not found: {args.input}", file=sys.stderr)
        return 1

    summary, cleaned, flagged, excel = clean_file(args.input, args.output, args.excel)
    print(f"Rows in:        {summary['rows_in']}")
    print(f"Rows cleaned:   {summary['rows_cleaned']}")
    print(f"Duplicates out: {summary['duplicates_removed']}")
    print(f"Rows flagged:   {summary['rows_flagged']}")
    print(f"Total amount:   ${summary['total_amount']:.2f}")
    print(f"Wrote: {cleaned}")
    print(f"Wrote: {flagged}")
    print(f"Wrote: {args.output / 'summary.json'}")
    if excel:
        print(f"Wrote: {excel}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
