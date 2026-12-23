"""
logic.py
========
All the simple matching rules for the COD & Payout Reconciliation Tool.

No complex math or AI — just matching two spreadsheets on Order ID:
    1. Clean Order IDs (remove spaces, make uppercase) and amounts (remove ₹ and commas)
    2. Check if an Order ID appears more than once in the rider sheet -> Duplicate Entry
    3. Match System Expected Amount vs. Rider Collected Amount
    4. Difference = Collected - Expected
       - Negative (e.g. -50)  -> Short Payment (rider submitted less cash)
       - Positive (e.g. +20)  -> Excess Payment (rider submitted more cash)
       - Within tolerance     -> Matched
    5. Flag rows present in only one sheet:
       - Missing in Rider Sheet (cash not yet submitted / logged)
       - Missing in System      (unknown Order ID in rider sheet)
"""

from __future__ import annotations

import pandas as pd


SYSTEM_REQUIRED = ["order_id", "expected_amount"]
RIDER_REQUIRED = ["order_id", "collected_amount"]


def _clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.columns = [str(c).strip().lower() for c in out.columns]
    return out


def _clean_id(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.upper()


def _clean_amount(series: pd.Series) -> pd.Series:
    cleaned = (
        series.astype(str)
        .str.replace("₹", "", regex=False)
        .str.replace("Rs.", "", regex=False)
        .str.replace("RS.", "", regex=False)
        .str.replace(",", "", regex=False)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


def validate_sheet(df: pd.DataFrame, required: list[str]) -> list[str]:
    cols = [str(c).strip().lower() for c in df.columns]
    return [c for c in required if c not in cols]


def reconcile_sheets(
    system_raw: pd.DataFrame,
    rider_raw: pd.DataFrame,
    tolerance: float = 0.0,
) -> pd.DataFrame:
    """Merge System Orders and Rider Collections on Order ID and classify every row."""
    sys_df = _clean_columns(system_raw)
    rid_df = _clean_columns(rider_raw)

    miss_sys = validate_sheet(sys_df, SYSTEM_REQUIRED)
    if miss_sys:
        raise ValueError(f"System sheet missing column(s): {', '.join(miss_sys)}")

    miss_rid = validate_sheet(rid_df, RIDER_REQUIRED)
    if miss_rid:
        raise ValueError(f"Rider sheet missing column(s): {', '.join(miss_rid)}")

    # Ensure optional friendly columns always exist
    for col, fallback in [("order_date", ""), ("store_area", "Unassigned"), ("rider_id", "Unknown"), ("rider_name", ""), ("payment_mode", "Cash")]:
        if col not in sys_df.columns:
            sys_df[col] = fallback
    for col, fallback in [("collection_date", ""), ("rider_id", "Unknown"), ("rider_name", ""), ("payment_mode", "Cash")]:
        if col not in rid_df.columns:
            rid_df[col] = fallback

    sys_df["order_id"] = _clean_id(sys_df["order_id"])
    rid_df["order_id"] = _clean_id(rid_df["order_id"])
    sys_df["expected_amount"] = _clean_amount(sys_df["expected_amount"]).fillna(0.0)
    rid_df["collected_amount"] = _clean_amount(rid_df["collected_amount"]).fillna(0.0)

    # Drop completely empty ID rows safely
    sys_df = sys_df[~sys_df["order_id"].isin(["", "NAN", "NONE"])].copy()
    rid_df = rid_df[~rid_df["order_id"].isin(["", "NAN", "NONE"])].copy()

    # Track duplicate Order IDs in rider sheet BEFORE summing
    dup_counts = rid_df.groupby("order_id").size().rename("rider_row_count")
    rid_agg = rid_df.groupby("order_id", as_index=False).agg(
        collected_amount=("collected_amount", "sum"),
        rider_id_r=("rider_id", "first"),
        rider_name_r=("rider_name", "first"),
        payment_mode_r=("payment_mode", "first"),
        collection_date=("collection_date", "first"),
    ).merge(dup_counts, on="order_id", how="left")

    # Outer merge so nothing in either sheet is ever silently dropped
    merged = sys_df.merge(rid_agg, on="order_id", how="outer", indicator=True)

    # Fill metadata cleanly from whichever sheet had it
    merged["store_area"] = merged["store_area"].fillna("Unknown Area").astype(str).str.strip()
    merged["rider_id"] = merged["rider_id"].fillna(merged["rider_id_r"]).fillna("Unknown").astype(str).str.strip()
    merged["rider_name"] = merged["rider_name"].fillna(merged["rider_name_r"]).fillna("").astype(str).str.strip()
    merged["payment_mode"] = merged["payment_mode"].fillna(merged["payment_mode_r"]).fillna("Cash").astype(str).str.strip()
    merged["order_date"] = merged["order_date"].fillna(merged["collection_date"]).fillna("").astype(str).str.strip()

    merged["expected_amount"] = merged["expected_amount"].fillna(0.0).round(2)
    merged["collected_amount"] = merged["collected_amount"].fillna(0.0).round(2)
    merged["rider_row_count"] = merged["rider_row_count"].fillna(0).astype(int)
    merged["difference"] = (merged["collected_amount"] - merged["expected_amount"]).round(2)

    # Classify every order clearly
    def _classify(row: pd.Series) -> str:
        if row["_merge"] == "left_only":
            return "Missing in Rider Sheet"
        if row["_merge"] == "right_only":
            return "Missing in System"
        if row["rider_row_count"] > 1:
            return "Duplicate Entry"
        diff = row["difference"]
        if abs(diff) <= tolerance:
            return "Matched"
        if diff < -tolerance:
            return "Short Payment"
        return "Excess Payment"

    merged["status"] = merged.apply(_classify, axis=1)
    merged["rider_label"] = merged.apply(
        lambda r: f"{r['rider_id']} ({r['rider_name']})" if r["rider_name"] else r["rider_id"],
        axis=1,
    )

    result = merged[[
        "order_id",
        "order_date",
        "store_area",
        "rider_id",
        "rider_label",
        "payment_mode",
        "expected_amount",
        "collected_amount",
        "difference",
        "rider_row_count",
        "status",
    ]].sort_values(["status", "difference"], ascending=[True, True]).reset_index(drop=True)
    return result


def compute_summary(df: pd.DataFrame) -> dict:
    """Compute top-level KPI numbers for Overview and the Excel Summary tab."""
    total_orders = len(df)
    matched = int((df["status"] == "Matched").sum())
    exceptions_df = df[df["status"] != "Matched"]
    exception_count = len(exceptions_df)

    expected_total = round(float(df["expected_amount"].sum()), 2)
    collected_total = round(float(df["collected_amount"].sum()), 2)
    net_diff = round(collected_total - expected_total, 2)

    # Total unrecovered shortfall from short payments + missing rider entries
    short_rows = df[df["status"].isin(["Short Payment", "Missing in Rider Sheet"])]
    gross_shortfall = round(float((short_rows["expected_amount"] - short_rows["collected_amount"]).clip(lower=0).sum()), 2)

    match_rate = round((matched / total_orders) * 100, 1) if total_orders > 0 else 0.0
    status_counts = df["status"].value_counts().to_dict()

    return {
        "total_orders": total_orders,
        "matched_orders": matched,
        "exception_orders": exception_count,
        "match_rate": match_rate,
        "expected_total": expected_total,
        "collected_total": collected_total,
        "net_diff": net_diff,
        "gross_shortfall": gross_shortfall,
        "status_counts": status_counts,
        "short_count": status_counts.get("Short Payment", 0),
        "excess_count": status_counts.get("Excess Payment", 0),
        "missing_rider_count": status_counts.get("Missing in Rider Sheet", 0),
        "missing_system_count": status_counts.get("Missing in System", 0),
        "duplicate_count": status_counts.get("Duplicate Entry", 0),
    }


def rider_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate expected, collected, difference, and issue count per rider (worst shortfall first)."""
    if df.empty:
        return pd.DataFrame(columns=[
            "Rider", "Orders", "Expected (₹)", "Collected (₹)", "Net Diff (₹)", "Issues", "Status"
        ])

    grouped = df.groupby("rider_label", as_index=False).agg(
        Orders=("order_id", "count"),
        Expected=("expected_amount", "sum"),
        Collected=("collected_amount", "sum"),
        Diff=("difference", "sum"),
        Issues=("status", lambda s: int((s != "Matched").sum())),
    )
    grouped["Expected"] = grouped["Expected"].round(2)
    grouped["Collected"] = grouped["Collected"].round(2)
    grouped["Diff"] = grouped["Diff"].round(2)

    def _rider_status(row: pd.Series) -> str:
        if row["Issues"] == 0 and abs(row["Diff"]) < 0.01:
            return "Settled"
        if row["Diff"] < 0:
            return "Short"
        if row["Diff"] > 0:
            return "Excess"
        return "Needs Check"

    grouped["Status"] = grouped.apply(_rider_status, axis=1)
    grouped = grouped.rename(columns={
        "rider_label": "Rider",
        "Expected": "Expected (₹)",
        "Collected": "Collected (₹)",
        "Diff": "Net Diff (₹)",
    })
    return grouped.sort_values(["Net Diff (₹)", "Issues"], ascending=[True, False]).reset_index(drop=True)


def area_shortfall(df: pd.DataFrame) -> pd.DataFrame:
    """Total cash shortfall by Hyderabad area (only positive shortfall from short + missing rows)."""
    short_rows = df[df["status"].isin(["Short Payment", "Missing in Rider Sheet"])].copy()
    if short_rows.empty:
        return pd.DataFrame(columns=["Area", "Shortfall (₹)", "Issue Orders"])
    short_rows["shortfall"] = (short_rows["expected_amount"] - short_rows["collected_amount"]).clip(lower=0)
    grouped = short_rows.groupby("store_area", as_index=False).agg(
        Shortfall=("shortfall", "sum"),
        Issues=("order_id", "count"),
    )
    grouped["Shortfall"] = grouped["Shortfall"].round(2)
    return grouped.rename(columns={
        "store_area": "Area",
        "Shortfall": "Shortfall (₹)",
        "Issues": "Issue Orders",
    }).sort_values("Shortfall (₹)", ascending=False).reset_index(drop=True)
