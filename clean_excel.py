"""Excel cleaner — MLH Global Hack Week (Open Source Week) starter.

Usage:
    python clean_excel.py messy.xlsx -o cleaned.xlsx --report
    python clean_excel.py messy.xlsx --dry-run   # report only, no file written

What it does (features 1-3 of the plan, ready to extend):
  1. Cleans headers (trim, snake_case) and drops fully-empty rows/columns.
  2. Removes exact duplicate rows and reports how many.
  3. Normalises dates and numbers, strips extra spaces in text.
  4. --dry-run only reports, without writing a file.
"""
import argparse
import re
import sys
from datetime import datetime

import openpyxl

DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%b %d, %Y", "%d %b %Y")


def clean_header(value):
    text = str(value).strip().lower()
    text = re.sub(r"\s+", "_", text)
    text = re.sub(r"[^a-z0-9_]", "", text)
    return text or "column"


def try_date(value):
    if not isinstance(value, str):
        return value
    text = value.strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return value


def try_number(value):
    if not isinstance(value, str):
        return value
    text = value.strip().replace(",", "")
    if re.fullmatch(r"-?\d+", text):
        return int(text)
    if re.fullmatch(r"-?\d+\.\d+", text):
        return float(text)
    return value


def clean_cell(value):
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        if value == "":
            return None
        cleaned = try_date(value)
        if cleaned is not value:
            return cleaned
        return try_number(value)
    return value


def main():
    parser = argparse.ArgumentParser(description="Clean a messy .xlsx file.")
    parser.add_argument("input", help="messy .xlsx file")
    parser.add_argument("-o", "--output", default="cleaned.xlsx")
    parser.add_argument("--report", action="store_true", help="print a before/after report")
    parser.add_argument("--dry-run", action="store_true", help="report only, write nothing")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(args.input)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print("Empty sheet, nothing to clean.")
        return 0

    rows_before = len(rows) - 1  # excluding header
    headers = [clean_header(h) if h is not None else f"column_{i+1}"
               for i, h in enumerate(rows[0])]

    cleaned_rows = []
    seen = set()
    duplicates = 0
    empty_dropped = 0
    for raw in rows[1:]:
        values = [clean_cell(v) for v in raw]
        if all(v is None for v in values):
            empty_dropped += 1
            continue
        key = tuple(values)
        if key in seen:
            duplicates += 1
            continue
        seen.add(key)
        cleaned_rows.append(values)

    # Drop fully-empty columns (by header position).
    keep_cols = [i for i in range(len(headers))
                 if any(r[i] is not None for r in cleaned_rows)]
    headers = [headers[i] for i in keep_cols]
    cleaned_rows = [[r[i] for i in keep_cols] for r in cleaned_rows]

    if args.report or args.dry_run:
        print(f"Rows before: {rows_before}, after: {len(cleaned_rows)}")
        print(f"Duplicate rows removed: {duplicates}")
        print(f"Empty rows dropped: {empty_dropped}")
        print(f"Columns: {', '.join(headers)}")

    if args.dry_run:
        return 0

    out = openpyxl.Workbook()
    out_ws = out.active
    out_ws.append(headers)
    for row in cleaned_rows:
        out_ws.append(row)
    out.save(args.output)
    print(f"Saved {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
