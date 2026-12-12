#!/usr/bin/env python3
"""Clean and merge messy CSV / Excel files into one tidy table.

What it fixes:
  * column names that differ between files (e.g. "Email" vs "e-mail")
  * extra spaces, mixed upper/lower case in names and emails
  * dates in mixed formats (2026-03-01, 03/02/2026, 5.3.2026 ...)
  * amounts written as "1,250.00", "1.020,00", "€310.50"
  * country spellings ("north macedonia", "N. Macedonia" -> "North Macedonia")
  * empty rows and exact duplicates
  * invalid emails are flagged, not silently dropped

Usage:
  python csv_cleaner.py sample_data/*.csv -o cleaned.xlsx
  python csv_cleaner.py data.xlsx other.csv -o cleaned.csv --dayfirst
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd

# Map many possible header spellings to one standard name.
COLUMN_ALIASES = {
    "order_id": ["order id", "order_id", "id", "order no", "order number"],
    "customer": ["customer", "customer name", "name", "client"],
    "email": ["email", "e-mail", "e mail", "mail"],
    "order_date": ["order date", "date", "order_date", "purchase date"],
    "amount": ["amount", "amount (eur)", "total", "price"],
    "country": ["country", "country name"],
}

COUNTRY_FIXES = {
    "north macedonia": "North Macedonia",
    "n. macedonia": "North Macedonia",
    "macedonia": "North Macedonia",
}

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[a-z]{2,}$")


def read_any(path: Path) -> pd.DataFrame:
    """Read a CSV (any delimiter) or an Excel file as text columns."""
    if path.suffix.lower() in {".xlsx", ".xls"}:
        return pd.read_excel(path, dtype=str)
    # sep=None lets pandas sniff "," vs ";" vs tab
    return pd.read_csv(path, dtype=str, sep=None, engine="python")


def standardize_columns(df: pd.DataFrame) -> pd.DataFrame:
    lookup = {alias: std for std, aliases in COLUMN_ALIASES.items() for alias in aliases}
    renamed = {}
    for col in df.columns:
        key = re.sub(r"\s+", " ", str(col).strip().lower())
        renamed[col] = lookup.get(key, key.replace(" ", "_"))
    return df.rename(columns=renamed)


def parse_amount(value: str | float | None) -> float | None:
    if value is None or pd.isna(value):
        return None
    text = re.sub(r"[^\d,.\-]", "", str(value))
    if not text:
        return None
    # Decide which symbol is the decimal separator: the last one used.
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")  # 1.020,00
        else:
            text = text.replace(",", "")  # 1,250.00
    elif "," in text:
        whole, _, frac = text.rpartition(",")
        text = f"{whole.replace(',', '')}.{frac}" if len(frac) != 3 else text.replace(",", "")
    try:
        return round(float(text), 2)
    except ValueError:
        return None


def parse_date(value: str | None, dayfirst: bool) -> pd.Timestamp | None:
    if value is None or pd.isna(value):
        return None
    text = str(value).strip()
    # ISO dates (2026-03-01, 2026/03/04) are never ambiguous.
    if re.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}$", text):
        return pd.to_datetime(text.replace("/", "-").replace(".", "-"), errors="coerce")
    # Dotted dates (5.3.2026) are day-first in most of Europe.
    first = dayfirst or "." in text
    return pd.to_datetime(text, dayfirst=first, errors="coerce")


def clean(df: pd.DataFrame, dayfirst: bool = False) -> pd.DataFrame:
    df = standardize_columns(df)
    df = df.apply(lambda s: s.str.strip() if pd.api.types.is_string_dtype(s) else s)
    df = df.replace("", pd.NA).dropna(how="all")

    if "customer" in df:
        df["customer"] = df["customer"].str.replace(r"\s+", " ", regex=True).str.title()
    if "email" in df:
        df["email"] = df["email"].str.lower()
        df["email_valid"] = df["email"].fillna("").str.match(EMAIL_RE)
    if "country" in df:
        df["country"] = df["country"].map(
            lambda c: COUNTRY_FIXES.get(str(c).lower(), str(c).title()) if pd.notna(c) else c
        )
    if "amount" in df:
        df["amount"] = df["amount"].map(parse_amount)
    if "order_date" in df:
        df["order_date"] = df["order_date"].map(lambda v: parse_date(v, dayfirst)).dt.date
    return df


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("files", nargs="+", type=Path, help="CSV or Excel files to clean and merge")
    parser.add_argument("-o", "--output", type=Path, default=Path("cleaned.xlsx"), help=".csv or .xlsx")
    parser.add_argument("--dayfirst", action="store_true", help="read 03/02/2026 as 3 February")
    args = parser.parse_args(argv)

    frames, rows_in = [], 0
    for path in args.files:
        raw = read_any(path)
        rows_in += len(raw)
        part = clean(raw, args.dayfirst)
        part["source_file"] = path.name
        frames.append(part)

    merged = pd.concat(frames, ignore_index=True)
    before = len(merged)
    key_cols = [c for c in merged.columns if c != "source_file"]
    merged = merged.drop_duplicates(subset=key_cols).reset_index(drop=True)
    dupes = before - len(merged)

    if args.output.suffix.lower() == ".csv":
        merged.to_csv(args.output, index=False)
    else:
        with pd.ExcelWriter(args.output, engine="openpyxl") as writer:
            merged.to_excel(writer, index=False, sheet_name="Cleaned")
            sheet = writer.sheets["Cleaned"]
            for column in sheet.columns:  # auto-fit column widths
                width = max(len(str(cell.value or "")) for cell in column) + 2
                sheet.column_dimensions[column[0].column_letter].width = min(width, 40)
            sheet.freeze_panes = "A2"

    invalid = int((~merged["email_valid"]).sum()) if "email_valid" in merged else 0
    print(f"Read {rows_in} rows from {len(args.files)} file(s)")
    print(f"Removed {rows_in - before} empty rows and {dupes} duplicates")
    print(f"Flagged {invalid} invalid email(s)")
    print(f"Saved {len(merged)} clean rows to {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
