#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
SEC metrics pipeline (Python version of your R script)

What this does:
1) Read watchlist CIKs from tracked_tickers.csv
2) Scan monthly_data/* folders for sub.tsv + num.tsv
3) Build filings table (10-Q/10-K, fy >= FY_CUTOFF, CIK in watchlist)
4) Build numbers table filtered to chosen metrics for matching filings/dates
5) Enforce quarter scoping with qtrs rules per fp (Q1/Q2/Q3/Q4)
6) Compute true Q4 as (FY - Q3 YTD) where applicable
7) Keep quarterly values (qtrs in {0,1}) AND re-append FY totals (qtrs=4, fp='FY' for 10-K)
8) Resolve revenue tag duplication and normalize to 'Revenues'
9) Export tidy panel to Excel
"""

from pathlib import Path
import pandas as pd
import numpy as np

# ============================
# -------- SETTINGS ----------
# ============================
# Folder where monthly_data/<month>/sub.tsv and num.tsv live:
MONTHLY_DATA_DIR = Path(
    r"C:\Users\SHAHARY\OneDrive - C.H. Robinson\Documents\Projects\SEC Data Automation\UsingZipFiles\Extracted"
)

# File containing column 'cik' for watchlist
TRACKED_TICKERS_CSV = Path(
    r"C:\Users\SHAHARY\OneDrive - C.H. Robinson\Documents\Projects\SEC Data Automation\tracked_tickers.csv"
)

# Fiscal-year cutoff (inclusive)
FY_CUTOFF = 2023

# Metrics to keep (XBRL tags)
METRICS = [
    "AccountsPayableCurrent",
    "Assets",
    "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
    "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalentsPeriodIncreaseDecreaseIncludingExchangeRateEffect",
    "CommonStockParOrStatedValuePerShare",
    "CostOfGoodsAndServicesSold",
    "CostOfRevenue",
    "EarningsPerShareBasic",
    "EarningsPerShareDiluted",
    "GrossProfit",
    "IncreaseDecreaseInAccountsPayable",
    "IncreaseDecreaseInAccountsReceivable",
    "IncreaseDecreaseInInventories",
    "IncreaseDecreaseInReceivables",
    "InventoryNet",
    "Liabilities",
    "NetCashProvidedByUsedInOperatingActivities",
    "NetIncomeLoss",
    "OperatingIncomeLoss",
    "ProfitLoss",
    "Revenues",
    "RevenueFromContractWithCustomerExcludingAssessedTax",
    "BuildingsAndImprovementsGross",
    "LandAndBuildings",
    "LandAndBuildingsGross",
    "PaymentsToAcquirePropertyPlantAndEquipment",
    "PaymentsToAcquireBusinessesGross",
    "PaymentsToAcquireBusinessesNetOfCashAcquired",
]

# Output Excel path
OUTPUT_XLSX = Path(
    r"C:\Users\SHAHARY\OneDrive - C.H. Robinson\Documents\Projects\SEC Data Automation\UsingZipFiles\sec_metrics_output.xlsx"
)

VERBOSE = True
# ============================


def log(msg: str):
    if VERBOSE:
        print(msg)


def read_tracked_ciks(csv_path: Path) -> pd.Series:
    df = pd.read_csv(csv_path)
    if "cik" not in df.columns:
        raise ValueError("tracked_tickers.csv must contain a 'cik' column.")
    ciks = pd.to_numeric(df["cik"], errors="coerce").dropna().astype("int64")
    return ciks


def list_month_folders(base: Path) -> list[Path]:
    """Return subfolders of MONTHLY_DATA_DIR that contain both sub.tsv and num.tsv."""
    month_dirs = []
    if not base.exists():
        return month_dirs
    for p in sorted(base.iterdir()):
        if p.is_dir():
            sub_file = p / "sub.tsv"
            num_file = p / "num.tsv"
            if sub_file.exists() and num_file.exists():
                month_dirs.append(p)
    return month_dirs


def read_all_sub(month_dirs: list[Path]) -> pd.DataFrame:
    """Read and concat all sub.tsv (filings)."""
    frames = []
    for d in month_dirs:
        sub_path = d / "sub.tsv"
        try:
            df = pd.read_csv(sub_path, sep="\t", dtype=str, low_memory=False)
            df["__monthdir__"] = d.name
            frames.append(df)
        except Exception as e:
            log(f"[WARN] Failed reading {sub_path}: {e}")
    if not frames:
        return pd.DataFrame()
    sub = pd.concat(frames, ignore_index=True)

    # Normalize types we care about
    for col in ["cik", "fy", "period", "fye"]:
        if col in sub.columns:
            sub[col] = pd.to_numeric(sub[col], errors="coerce")

    return sub


def read_all_num(month_dirs: list[Path]) -> pd.DataFrame:
    """Read and concat all num.tsv (numeric facts)."""
    frames = []
    for d in month_dirs:
        num_path = d / "num.tsv"
        try:
            df = pd.read_csv(num_path, sep="\t", dtype=str, low_memory=False)
            df["__monthdir__"] = d.name
            frames.append(df)
        except Exception as e:
            log(f"[WARN] Failed reading {num_path}: {e}")
    if not frames:
        return pd.DataFrame()
    num = pd.concat(frames, ignore_index=True)

    # Normalize numeric columns
    for col in ["ddate", "qtrs", "iprx"]:
        if col in num.columns:
            num[col] = pd.to_numeric(num[col], errors="coerce")
    if "value" in num.columns:
        num["value"] = pd.to_numeric(num["value"], errors="coerce")

    if "dimh" not in num.columns:
        num["dimh"] = "0x00000000"
    num["dimh"] = num["dimh"].fillna("0x00000000")

    if "iprx" not in num.columns:
        num["iprx"] = 0
    num["iprx"] = num["iprx"].fillna(0).astype("Int64")

    return num


def build_filings(sub: pd.DataFrame, tracked_ciks: pd.Series, fy_cutoff: int) -> pd.DataFrame:
    """Filter sub (filings) by CIK watchlist, 10-Q/10-K, fy >= cutoff; normalize fp FY->Q4 for ordering."""
    needed_cols = ["adsh", "cik", "name", "form", "fy", "fp", "period", "filed", "fye"]
    missing = [c for c in needed_cols if c not in sub.columns]
    if missing:
        raise ValueError(f"sub.tsv is missing required columns: {missing}")

    filings = sub.copy()
    filings = filings[filings["cik"].isin(tracked_ciks.astype("int64"))]
    filings = filings[filings["form"].isin(["10-Q", "10-K"])]
    filings = filings[filings["fy"] >= fy_cutoff]

    filings["fp"] = filings["fp"].replace({"FY": "Q4"})

    fp_order = {"Q1": 1, "Q2": 2, "Q3": 3, "Q4": 4}
    filings["__fp_order__"] = filings["fp"].map(fp_order).fillna(99).astype(int)
    filings = filings.sort_values(["cik", "fy", "__fp_order__"], kind="mergesort")

    filings = filings[needed_cols]
    return filings


def build_numbers(num: pd.DataFrame, filings: pd.DataFrame, metrics: list[str]) -> pd.DataFrame:
    """Filter numbers to adsh in filings, chosen metrics, date-aligned, base (no dims), iprx=0."""
    keep_adsh = set(filings["adsh"].unique())
    num = num[num["adsh"].isin(keep_adsh)]

    num = num[num["tag"].isin(metrics)]

    aligned_filings = filings.dropna(subset=["period"]).copy()
    aligned_filings["period"] = aligned_filings["period"].astype("int64")

    num = num.dropna(subset=["ddate"]).copy()
    num["ddate"] = num["ddate"].astype("int64")

    num = num[(num["dimh"] == "0x00000000") & (num["iprx"].fillna(0) == 0)]

    merged = pd.merge(
        aligned_filings,
        num,
        left_on=["adsh", "period"],
        right_on=["adsh", "ddate"],
        how="inner",
        suffixes=("", "_num"),
    )

    return merged


def enforce_qtrs_scoping(df: pd.DataFrame) -> pd.DataFrame:
    """Replicate R drop logic for qtrs vs fp."""
    df = df.copy()
    df["drop"] = 0

    def mask(fp, allowed):
        return (df["fp"] == fp) & (~df["qtrs"].isin(allowed))

    df.loc[mask("Q1", {0, 1}), "drop"] = 1
    df.loc[mask("Q2", {0, 1}), "drop"] = 1
    df.loc[mask("Q3", {0, 1, 3}), "drop"] = 1
    df.loc[mask("Q4", {0, 4}), "drop"] = 1

    df = df[df["drop"] == 0].copy()
    df.drop(columns=["drop"], inplace=True)
    return df


def compute_true_q4(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Compute true Q4 from FY - Q3 YTD where applicable,
    and keep a separate full-year set (10-K & qtrs=4).
    """
    df = df.copy()

    full_year = df[(df["form"] == "10-K") & (df["qtrs"] == 4)].copy()
    full_year.loc[:, "fp"] = "FY"

    df["group_key"] = df["name"].astype(str) + "|" + df["tag"].astype(str) + "|" + df["fy"].astype(str)

    fp_order = {"Q1": 1, "Q2": 2, "Q3": 3, "Q4": 4, "FY": 5}
    df["__fp_order__"] = df["fp"].map(fp_order).fillna(99).astype(int)

    df = df.sort_values(
        by=["name", "tag", "fy", "__fp_order__", "qtrs"],
        ascending=[True, True, False, False, False],
        kind="mergesort"
    ).copy()

    df["__idx__"] = df.groupby("group_key", sort=False).cumcount() + 1
    df["group_index"] = df.groupby("group_key")["__idx__"].transform(
        lambda s: pd.Series(range(len(s), 0, -1), index=s.index)
    )
    df["max_index"] = df.groupby("group_key")["group_index"].transform("max")

    df = df.sort_values(["group_key", "group_index"], ascending=[True, True]).copy()

    prev_qtrs = df.groupby("group_key")["qtrs"].shift(1)
    prev_group_index = df.groupby("group_key")["group_index"].shift(1)
    prev_value = df.groupby("group_key")["value"].shift(1)

    cond = (
        (df["group_index"] == df["max_index"]) &
        (df["qtrs"] == 4) &
        (prev_qtrs == 3) &
        (prev_group_index == (df["group_index"] - 1))
    )

    df["value_diff"] = np.nan
    df.loc[cond, "value_diff"] = df.loc[cond, "value"] - prev_value.loc[cond]

    mask_replace = df["value_diff"].notna()
    df.loc[mask_replace, "value"] = df.loc[mask_replace, "value_diff"]
    df.loc[mask_replace, "qtrs"] = 1

    quarterly = df[df["qtrs"].isin([0, 1])].copy()

    quarterly = quarterly.sort_values(
        ["name", "tag", "fy", "__fp_order__", "qtrs"],
        ascending=[True, True, False, False, False]
    )

    drop_cols = ["group_key", "__fp_order__", "__idx__", "group_index", "max_index", "value_diff"]
    quarterly.drop(columns=[c for c in drop_cols if c in quarterly.columns], inplace=True, errors="ignore")

    return quarterly, full_year


def resolve_revenue_tags(df: pd.DataFrame) -> pd.DataFrame:
    """
    - Count revenue-tag rows per (name, fy, fp)
    - If both 'Revenues' and 'RevenueFromContractWithCustomerExcludingAssessedTax' exist,
      drop the latter
    - Normalize any tag starting with 'Revenue' to 'Revenues'
    """
    df = df.copy()
    df["rev_group"] = df["name"].astype(str) + "|" + df["fy"].astype(str) + "|" + df["fp"].astype(str)
    df["is_revenue_tag"] = df["tag"].str.startswith("Revenue", na=False)

    rev_counts = df.groupby("rev_group")["is_revenue_tag"].sum().rename("revenue_count")
    df = df.merge(rev_counts, left_on="rev_group", right_index=True, how="left")

    drop_mask = (df["revenue_count"] == 2) & (
        df["tag"] == "RevenueFromContractWithCustomerExcludingAssessedTax"
    )
    df = df[~drop_mask].copy()

    df.loc[df["tag"].str.startswith("Revenue", na=False), "tag"] = "Revenues"

    df.drop(columns=["rev_group", "is_revenue_tag", "revenue_count"], inplace=True)
    return df


def main():
    tracked_ciks = read_tracked_ciks(TRACKED_TICKERS_CSV)
    if tracked_ciks.empty:
        raise ValueError("No valid CIKs found in tracked_tickers.csv.")

    month_dirs = list_month_folders(MONTHLY_DATA_DIR)
    if not month_dirs:
        raise SystemExit(f"No month folders with sub.tsv/num.tsv found under {MONTHLY_DATA_DIR}")

    log(f"Found {len(month_dirs)} month folders: {[d.name for d in month_dirs]}")

    sub = read_all_sub(month_dirs)
    num = read_all_num(month_dirs)
    if sub.empty:
        raise SystemExit("No sub.tsv rows read.")
    if num.empty:
        raise SystemExit("No num.tsv rows read.")

    filings = build_filings(sub, tracked_ciks, FY_CUTOFF)
    if filings.empty:
        raise SystemExit("No filings after filtering (check fy cutoff, forms, or CIK list).")

    merged = build_numbers(num, filings, METRICS)
    if merged.empty:
        raise SystemExit("No matching numeric facts after filtering by metrics/date/alignment.")

    scoped = enforce_qtrs_scoping(merged)

    quarterly, full_year = compute_true_q4(scoped)

    keep_cols = ["name", "fye", "form", "filed", "period", "fy", "fp", "tag", "qtrs", "uom", "value"]

    def select_keep(df_):
        cols = [c for c in keep_cols if c in df_.columns]
        out = df_[cols].copy()
        for c in ["fy", "qtrs", "fye"]:
            if c in out.columns:
                out[c] = pd.to_numeric(out[c], errors="coerce")
        if "value" in out.columns:
            out["value"] = pd.to_numeric(out["value"], errors="coerce")
        return out

    quarterly = select_keep(quarterly)
    full_year = select_keep(full_year)

    final = pd.concat([quarterly, full_year], ignore_index=True)

    final = resolve_revenue_tags(final)

    final = final.rename(columns={"tag": "metric"})

    fp_order = {"Q1": 1, "Q2": 2, "Q3": 3, "Q4": 4, "FY": 5}
    final["__fp_order__"] = final["fp"].map(fp_order).fillna(99).astype(int)
    final = final.sort_values(
        ["name", "metric", "fy", "__fp_order__", "qtrs"],
        ascending=[True, True, False, False, False]
    ).copy()
    final.drop(columns=["__fp_order__"], inplace=True)

    OUTPUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as xlw:
        final.to_excel(xlw, sheet_name="metrics", index=False)

    log(f"Done. Wrote: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
