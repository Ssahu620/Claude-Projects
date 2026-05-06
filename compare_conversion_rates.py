"""
Compare conversion rates for item 00434 between Jan 2025 and Jan 2026,
and check for Deal Rebate entries in the 2025 Master Data file.
"""

import sys
import os
import pandas as pd


# ── helpers ──────────────────────────────────────────────────────────────────

def prompt_file(label: str) -> str:
    """Ask the user for a file path, validating it exists."""
    while True:
        path = input(f"\nEnter path to {label}: ").strip().strip('"').strip("'")
        if os.path.isfile(path):
            return path
        print(f"  [!] File not found: {path}  — please try again.")


def load_file(path: str) -> pd.DataFrame:
    """Load CSV or Excel file into a DataFrame."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls", ".xlsm", ".xlsb"):
        try:
            df = pd.read_excel(path, sheet_name=0)
        except Exception:
            # Try without specifying sheet
            df = pd.read_excel(path)
    elif ext == ".csv":
        # Try common delimiters
        for sep in (",", ";", "\t", "|"):
            try:
                df = pd.read_csv(path, sep=sep, encoding="utf-8-sig")
                if df.shape[1] > 1:
                    break
            except Exception:
                continue
    else:
        # Default: try CSV then Excel
        try:
            df = pd.read_csv(path, encoding="utf-8-sig")
        except Exception:
            df = pd.read_excel(path, sheet_name=0)

    df.columns = df.columns.str.strip()
    return df


def find_date_column(df: pd.DataFrame) -> str | None:
    """Return the name of the first column that looks like dates."""
    date_hints = ["date", "period", "month", "year", "time", "yearmonth"]
    for col in df.columns:
        if any(h in col.lower() for h in date_hints):
            return col
    # Fall back: find first column that can be parsed as dates
    for col in df.columns:
        try:
            parsed = pd.to_datetime(df[col], infer_datetime_format=True, errors="coerce")
            if parsed.notna().sum() > len(df) * 0.5:
                return col
        except Exception:
            pass
    return None


def find_item_column(df: pd.DataFrame) -> str | None:
    """Return the name of the column that holds item / SKU codes."""
    item_hints = ["item", "sku", "product", "article", "code", "part"]
    for col in df.columns:
        if any(h in col.lower() for h in item_hints):
            return col
    return None


def find_rate_column(df: pd.DataFrame) -> str | None:
    """Return the name of the column that holds the conversion rate."""
    rate_hints = ["rate", "conversion", "factor", "ratio", "conv"]
    for col in df.columns:
        if any(h in col.lower() for h in rate_hints):
            return col
    return None


def find_rebate_column(df: pd.DataFrame) -> str | None:
    """Return name of column that holds rebate / deal type info."""
    rebate_hints = ["rebate", "deal", "promo", "discount", "type", "category", "description"]
    for col in df.columns:
        if any(h in col.lower() for h in rebate_hints):
            return col
    return None


def filter_jan(df: pd.DataFrame, date_col: str, year: int) -> pd.DataFrame:
    """Filter rows whose date_col falls in January of the given year."""
    dates = pd.to_datetime(df[date_col], infer_datetime_format=True, errors="coerce")
    mask = (dates.dt.year == year) & (dates.dt.month == 1)
    return df[mask].copy()


def section(title: str) -> None:
    print(f"\n{'─' * 60}")
    print(f"  {title}")
    print('─' * 60)


# ── main logic ────────────────────────────────────────────────────────────────

def analyze_conversion_rates(conv_df: pd.DataFrame) -> None:
    section("CONVERSION RATE COMPARISON — Item 00434  (Jan 2025 vs Jan 2026)")

    date_col = find_date_column(conv_df)
    item_col = find_item_column(conv_df)
    rate_col = find_rate_column(conv_df)

    print(f"\n  Detected columns:")
    print(f"    Date  : {date_col  or 'NOT FOUND — will try all columns'}")
    print(f"    Item  : {item_col  or 'NOT FOUND — will try all columns'}")
    print(f"    Rate  : {rate_col  or 'NOT FOUND — will try all columns'}")

    if not date_col:
        print("\n  [!] Cannot identify a date column. Columns present:")
        for c in conv_df.columns:
            print(f"      • {c}")
        return

    # Parse dates in-place
    conv_df["_date_parsed"] = pd.to_datetime(
        conv_df[date_col], infer_datetime_format=True, errors="coerce"
    )

    # Filter to item 00434 (match with or without leading zeros)
    if item_col:
        item_mask = conv_df[item_col].astype(str).str.strip().str.lstrip("0").eq("434")
        item_df = conv_df[item_mask]
    else:
        # Search every column
        item_mask = conv_df.apply(
            lambda row: any(
                str(v).strip().lstrip("0") == "434" for v in row
            ),
            axis=1,
        )
        item_df = conv_df[item_mask]
        if item_df.empty:
            print("\n  [!] Item 00434 not found in any column.")
            return

    if item_df.empty:
        print(f"\n  [!] No rows found for item 00434 in column '{item_col}'.")
        return

    # January slices
    jan25 = item_df[
        (item_df["_date_parsed"].dt.year == 2025)
        & (item_df["_date_parsed"].dt.month == 1)
    ]
    jan26 = item_df[
        (item_df["_date_parsed"].dt.year == 2026)
        & (item_df["_date_parsed"].dt.month == 1)
    ]

    def summarize(label: str, subset: pd.DataFrame) -> float | None:
        if subset.empty:
            print(f"\n  {label}:  No data found.")
            return None
        print(f"\n  {label}  ({len(subset)} row(s)):")
        display_cols = [c for c in subset.columns if c != "_date_parsed"]
        print(subset[display_cols].to_string(index=False))
        if rate_col and rate_col in subset.columns:
            vals = pd.to_numeric(subset[rate_col], errors="coerce").dropna()
            if not vals.empty:
                avg = vals.mean()
                print(f"    → Average {rate_col}: {avg:.6f}")
                return avg
        return None

    rate_jan25 = summarize("January 2025", jan25)
    rate_jan26 = summarize("January 2026", jan26)

    # Comparison
    if rate_jan25 is not None and rate_jan26 is not None:
        diff      = rate_jan26 - rate_jan25
        pct_chg   = (diff / rate_jan25 * 100) if rate_jan25 != 0 else float("inf")
        direction = "INCREASED" if diff > 0 else ("DECREASED" if diff < 0 else "UNCHANGED")
        print(f"\n  RESULT:")
        print(f"    Jan 2025 avg rate : {rate_jan25:.6f}")
        print(f"    Jan 2026 avg rate : {rate_jan26:.6f}")
        print(f"    Difference        : {diff:+.6f}  ({pct_chg:+.2f}%)")
        print(f"    Conversion rate {direction} from Jan 2025 to Jan 2026.")
    elif rate_jan25 is None and rate_jan26 is None:
        print("\n  RESULT: No conversion rate data found for either period.")
    else:
        print("\n  RESULT: Data available for only one period — cannot compare.")


def analyze_deal_rebate(master25_df: pd.DataFrame) -> None:
    section("DEAL REBATE CHECK — 2025 Master Data (January 2025)")

    date_col   = find_date_column(master25_df)
    rebate_col = find_rebate_column(master25_df)

    print(f"\n  Detected columns:")
    print(f"    Date       : {date_col   or 'NOT FOUND'}")
    print(f"    Rebate/Deal: {rebate_col or 'NOT FOUND'}")

    # Search ALL columns for "Deal Rebate" text (case-insensitive)
    rebate_pattern = "deal.?rebate"  # matches "Deal Rebate", "Deal-Rebate", etc.

    if date_col:
        master25_df["_date_parsed"] = pd.to_datetime(
            master25_df[date_col], infer_datetime_format=True, errors="coerce"
        )
        jan25_df = master25_df[
            (master25_df["_date_parsed"].dt.year == 2025)
            & (master25_df["_date_parsed"].dt.month == 1)
        ]
        search_df = jan25_df
        period_label = "January 2025"
    else:
        print("\n  [!] No date column found — searching entire 2025 Master Data file.")
        search_df = master25_df
        period_label = "all rows (no date column detected)"

    # Search every column for the pattern
    hit_mask = search_df.apply(
        lambda row: row.astype(str).str.contains(rebate_pattern, case=False, regex=True).any(),
        axis=1,
    )
    hits = search_df[hit_mask]

    if hits.empty:
        print(f"\n  RESULT: No 'Deal Rebate' entries found in {period_label}.")
    else:
        print(f"\n  RESULT: Found {len(hits)} 'Deal Rebate' row(s) in {period_label}.")
        display_cols = [c for c in hits.columns if c != "_date_parsed"]
        print(hits[display_cols].to_string(index=False))

        # Summarise which columns contained the match
        for col in display_cols:
            matched = hits[col].astype(str).str.contains(rebate_pattern, case=False, regex=True)
            if matched.any():
                unique_vals = hits.loc[matched, col].unique()
                print(f"\n    Column '{col}' matched values: {list(unique_vals)}")


# ── entry point ───────────────────────────────────────────────────────────────

def main() -> None:
    print("=" * 60)
    print("  Conversion Rate & Deal Rebate Analyzer")
    print("=" * 60)
    print("\nYou will be prompted for three files:")
    print("  1) Conversion Rate file  (CSV or Excel)")
    print("  2) 2025 Master Data file (CSV or Excel)")
    print("  3) 2026 Master Data file (CSV or Excel)")

    conv_path    = prompt_file("Conversion Rate file")
    master25_path = prompt_file("2025 Master Data file")
    master26_path = prompt_file("2026 Master Data file")

    print("\nLoading files…")
    try:
        conv_df     = load_file(conv_path)
        master25_df = load_file(master25_path)
        master26_df = load_file(master26_path)
    except Exception as exc:
        print(f"\n[ERROR] Could not load a file: {exc}")
        sys.exit(1)

    print(f"  Conversion Rate file  : {conv_df.shape[0]} rows, {conv_df.shape[1]} columns")
    print(f"  2025 Master Data file : {master25_df.shape[0]} rows, {master25_df.shape[1]} columns")
    print(f"  2026 Master Data file : {master26_df.shape[0]} rows, {master26_df.shape[1]} columns")

    # ── Analysis 1: conversion rate comparison ──
    analyze_conversion_rates(conv_df)

    # ── Analysis 2: Deal Rebate in Jan 2025 ──
    analyze_deal_rebate(master25_df)

    # ── Note on 2026 Master Data ──
    section("2026 Master Data — INFO")
    print(f"\n  File loaded successfully.")
    print(f"  Columns: {list(master26_df.columns)}")
    print(f"  Rows   : {master26_df.shape[0]}")
    print("\n  (Extend this script to add further 2026 comparisons as needed.)")

    print(f"\n{'=' * 60}")
    print("  Analysis complete.")
    print('=' * 60)


if __name__ == "__main__":
    main()
