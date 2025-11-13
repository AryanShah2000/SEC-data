#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Build tracked_tickers.csv from a hard-coded list of company names using sec-cik-mapper.

- Uses SEC's official company_tickers data via sec-cik-mapper
- Fuzzy-matches your names to the SEC company names (case- and punctuation-insensitive)
- Outputs CSV with columns: name_input, cik, mapped_name, ticker, exchange, match_type
"""

from pathlib import Path
import re
import pandas as pd
from sec_cik_mapper import StockMapper

# ========= SETTINGS TO EDIT IF NEEDED =========

OUTPUT_CSV = Path(
    r"C:\Users\SHAHARY\OneDrive - C.H. Robinson\Documents\Projects\SEC Data Automation\tracked_tickers.csv"
)

# Your list of companies (exactly what you sent me)
COMPANY_NAMES = [
    "ALBERTSONS COMPANIES, INC.",
    "AMAZON COM INC",
    "AUTOZONE INC",
    "BEST BUY CO INC",
    "BIG 5 SPORTING GOODS CORP",
    "BJ'S WHOLESALE CLUB HOLDINGS, INC.",
    "BURLINGTON STORES, INC.",
    "CASEYS GENERAL STORES INC",
    "COSTCO WHOLESALE CORP /NEW",
    "COUPANG, INC.",
    "CVS HEALTH CORP",
    "DOLLAR GENERAL CORP",
    "DOLLAR TREE, INC.",
    "EBAY INC",
    "HAVERTY FURNITURE COMPANIES INC",
    "HOME DEPOT, INC.",
    "KROGER CO",
    "LOWES COMPANIES INC",
    "ODP CORP",
    "PETCO HEALTH & WELLNESS COMPANY, INC.",
    "ROSS STORES, INC.",
    "SALLY BEAUTY HOLDINGS, INC.",
    "SPROUTS FARMERS MARKET, INC.",
    "TARGET CORP",
    "TJX COMPANIES INC /DE/",
    "TRACTOR SUPPLY CO /DE/",
    "WALGREENS BOOTS ALLIANCE, INC.",
    "WALMART INC.",
    "WEIS MARKETS INC",
    "WILLIAMS SONOMA INC",
]

# ==============================================


def normalize_name(name: str) -> str:
    """
    Normalize a company name for matching:
    - uppercase
    - remove punctuation
    - remove common suffix words like INC, CORP, CO, COMPANY, COMPANIES, HOLDINGS, etc.
    - collapse spaces
    """
    if not isinstance(name, str):
        return ""

    # Uppercase
    s = name.upper()

    # Replace & with AND to be safer
    s = s.replace("&", "AND")

    # Remove punctuation
    s = re.sub(r"[.,'/\-]", " ", s)

    # Remove multiple spaces
    s = re.sub(r"\s+", " ", s).strip()

    # Remove common corporate suffixes as *whole words*
    suffixes = [
        "INC", "INCORPORATED",
        "CORP", "CORPORATION",
        "CO", "COMPANY", "COMPANIES",
        "HOLDINGS", "HOLDING",
        "INCORP", "GROUP",
        "LLC", "PLC",
        "LIMITED", "LTD",
        "DE", "NEW",
    ]

    parts = s.split()
    parts = [p for p in parts if p not in suffixes]

    s = " ".join(parts)

    # Final clean-up: remove spaces to be even more robust
    s = s.replace(" ", "")

    return s


def build_name_index(mapping_df: pd.DataFrame) -> pd.DataFrame:
    """
    Add a normalized name column for matching.
    mapping_df has columns: CIK, Ticker, Name, Exchange (from sec_cik_mapper).
    """
    df = mapping_df.copy()
    df["norm_name"] = df["Name"].apply(normalize_name)
    # Drop rows with empty normalized names
    df = df[df["norm_name"] != ""].copy()
    return df


def find_best_match(norm_target: str, name_df: pd.DataFrame) -> dict | None:
    """
    Try to find the best match for a normalized target name in the SEC mapping.
    Strategy:
    1. Exact match on norm_name
    2. If no exact match, try partial (contains/contained in) match
    Returns a dict with CIK, Name, Ticker, Exchange, match_type, or None.
    """
    if not norm_target:
        return None

    # 1) Exact match
    exact = name_df[name_df["norm_name"] == norm_target]
    if not exact.empty:
        row = exact.iloc[0]
        return {
            "cik": row["CIK"],
            "mapped_name": row["Name"],
            "ticker": row["Ticker"],
            "exchange": row["Exchange"],
            "match_type": "exact",
        }

    # 2) Partial match: SEC name contains our target or vice versa
    # (e.g., CVSHEALTHCORP vs CVSHEALTH)
    contains = name_df[name_df["norm_name"].str.contains(norm_target, regex=False)]
    if not contains.empty:
        row = contains.iloc[0]
        return {
            "cik": row["CIK"],
            "mapped_name": row["Name"],
            "ticker": row["Ticker"],
            "exchange": row["Exchange"],
            "match_type": "sec_contains_input",
        }

    contained_in = name_df[name_df["norm_name"].apply(lambda t: norm_target in t)]
    if not contained_in.empty:
        row = contained_in.iloc[0]
        return {
            "cik": row["CIK"],
            "mapped_name": row["Name"],
            "ticker": row["Ticker"],
            "exchange": row["Exchange"],
            "match_type": "input_contains_sec",
        }

    return None


def main():
    print("Initializing StockMapper (this may download SEC mapping if not cached)...")
    mapper = StockMapper()

    # Get full mapping as a DataFrame (CIK, Ticker, Name, Exchange)
    map_df = mapper.raw_dataframe.copy()

    # Normalize names for matching
    name_df = build_name_index(map_df)

    rows = []
    for input_name in COMPANY_NAMES:
        input_name_stripped = input_name.strip()
        norm_target = normalize_name(input_name_stripped)

        print(f"Matching: {input_name_stripped!r}  -> norm: {norm_target!r}")

        match = find_best_match(norm_target, name_df)

        if match is None:
            print(f"  [WARN] No match found for: {input_name_stripped}")
            rows.append({
                "name_input": input_name_stripped,
                "cik": None,
                "mapped_name": None,
                "ticker": None,
                "exchange": None,
                "match_type": "no_match",
            })
        else:
            print(f"  [OK]  {match['mapped_name']}  (CIK={match['cik']}, Ticker={match['ticker']}, Match={match['match_type']})")
            rows.append({
                "name_input": input_name_stripped,
                "cik": match["cik"],
                "mapped_name": match["mapped_name"],
                "ticker": match["ticker"],
                "exchange": match["exchange"],
                "match_type": match["match_type"],
            })

    out_df = pd.DataFrame(rows)

    OUTPUT_CSV.parent.mkdir(parents=True, exist_ok=True)
    out_df.to_csv(OUTPUT_CSV, index=False)

    print("\nDone. Saved tracked_tickers CSV to:")
    print(f"  {OUTPUT_CSV}")
    print("\nPreview:")
    print(out_df)


if __name__ == "__main__":
    main()

