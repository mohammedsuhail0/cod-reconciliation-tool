"""
excel_report.py
===============
Builds a clean 4-tab Excel Reconciliation Report:
    1. Summary              - Totals, match rate, shortfall, counts by issue type
    2. Exceptions Only      - Only problem rows + editable Action / Note column
    3. Rider Summary        - Rider-by-rider settlement balance
    4. All Matched Records  - Complete merged audit sheet
"""

from __future__ import annotations

from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from logic import compute_summary, rider_summary


NAVY_FILL = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
SUBHDR_FILL = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
GREEN_FILL = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
RED_FILL = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
AMBER_FILL = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")

WHITE_BOLD = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(color="FFFFFF", bold=True, size=14)
SECTION_FONT = Font(color="0F172A", bold=True, size=11)
GREEN_FONT = Font(color="166534", bold=True, size=10)
RED_FONT = Font(color="991B1B", bold=True, size=10)
AMBER_FONT = Font(color="92400E", bold=True, size=10)
NORMAL_FONT = Font(color="1F2937", size=10)

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)


def _auto_fit(ws, max_width: int = 42) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        best = 10
        for row_idx in range(1, min(ws.max_row + 1, 250)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                best = max(best, len(str(val)) + 3)
        ws.column_dimensions[letter].width = min(best, max_width)


def _write_table(ws, df: pd.DataFrame, status_col: str | None = None, currency_cols: tuple[str, ...] = ()) -> None:
    headers = list(df.columns)
    for c_idx, name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=name)
        cell.fill = NAVY_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 24

    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        zebra = r_idx % 2 == 1
        for c_idx, value in enumerate(row, start=1):
            clean_val = None if pd.isna(value) else value
            cell = ws.cell(row=r_idx, column=c_idx, value=clean_val)
            cell.font = NORMAL_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if zebra:
                cell.fill = ZEBRA_FILL

            col_name = headers[c_idx - 1]
            if col_name in currency_cols and isinstance(clean_val, (int, float)):
                cell.number_format = '#,##0.00'
                cell.alignment = Alignment(horizontal="right", vertical="center")

            if status_col and col_name == status_col:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if clean_val in ("Matched", "Settled"):
                    cell.fill = GREEN_FILL
                    cell.font = GREEN_FONT
                elif clean_val in ("Short Payment", "Missing in Rider Sheet", "Short"):
                    cell.fill = RED_FILL
                    cell.font = RED_FONT
                else:
                    cell.fill = AMBER_FILL
                    cell.font = AMBER_FONT

    ws.freeze_panes = "A2"
    if len(df) > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(df) + 1}"
    _auto_fit(ws)


def build_excel_report(
    df: pd.DataFrame,
    tolerance: float = 0.0,
    notes_map: dict[str, str] | None = None,
    issues_map: dict[str, str] | None = None,
) -> bytes:
    summary = compute_summary(df)
    notes = notes_map or {}
    user_issues = issues_map or {}
    wb = Workbook()

    # Tab 1: Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.merge_cells("A1:D1")
    title = ws_sum["A1"]
    title.value = "COD & Payout Reconciliation Report"
    title.fill = NAVY_FILL
    title.font = TITLE_FONT
    title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 34

    ws_sum.merge_cells("A2:D2")
    sub = ws_sum["A2"]
    sub.value = f"Rounding tolerance: Rs. {tolerance:g}  |  Total records: {summary['total_orders']}"
    sub.fill = SUBHDR_FILL
    sub.font = Font(color="FFFFFF", size=9.5, italic=True)
    sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[2].height = 20

    for ref, text in [("A4", "Key Metric"), ("B4", "Value"), ("C4", "Issue Type"), ("D4", "Orders")]:
        c = ws_sum[ref]
        c.value = text
        c.fill = NAVY_FILL
        c.font = WHITE_BOLD
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center" if ref in ("B4", "D4") else "left", vertical="center")

    kpis = [
        ("Total Records", summary["total_orders"]),
        ("Matched Orders", summary["matched_orders"]),
        ("Exception Orders", summary["exception_orders"]),
        ("Match Rate (%)", f"{summary['match_rate']:.1f}%"),
        ("Total Expected (Rs.)", f"{summary['expected_total']:,.2f}"),
        ("Total Collected (Rs.)", f"{summary['collected_total']:,.2f}"),
        ("Net Difference (Rs.)", f"{summary['net_diff']:+,.2f}"),
        ("Unrecovered Shortfall (Rs.)", f"{summary['gross_shortfall']:,.2f}"),
    ]
    for idx, (lbl, val) in enumerate(kpis, start=5):
        cl = ws_sum.cell(row=idx, column=1, value=lbl)
        cv = ws_sum.cell(row=idx, column=2, value=val)
        cl.border = THIN_BORDER
        cv.border = THIN_BORDER
        cl.font = Font(bold=True, size=10, color="0F172A")
        cv.font = NORMAL_FONT
        cv.alignment = Alignment(horizontal="right", vertical="center")
        if lbl == "Match Rate (%)":
            cv.fill = GREEN_FILL if summary["match_rate"] >= 90 else AMBER_FILL
            cv.font = GREEN_FONT if summary["match_rate"] >= 90 else AMBER_FONT
        elif lbl == "Unrecovered Shortfall (Rs.)" and summary["gross_shortfall"] > 0:
            cv.fill = RED_FILL
            cv.font = RED_FONT

    issues = [
        ("Short Payment", summary["short_count"]),
        ("Missing in Rider Sheet", summary["missing_rider_count"]),
        ("Excess Payment", summary["excess_count"]),
        ("Missing in System", summary["missing_system_count"]),
        ("Duplicate Entry", summary["duplicate_count"]),
    ]
    for idx, (lbl, val) in enumerate(issues, start=5):
        cl = ws_sum.cell(row=idx, column=3, value=lbl)
        cv = ws_sum.cell(row=idx, column=4, value=val)
        cl.border = THIN_BORDER
        cv.border = THIN_BORDER
        cl.font = NORMAL_FONT
        cv.font = Font(bold=True, size=10, color="0F172A")
        cv.alignment = Alignment(horizontal="center", vertical="center")

    # Quick Rider Snapshot
    ws_sum["A15"] = "Top Riders to Follow Up (Worst Net Difference First)"
    ws_sum["A15"].font = SECTION_FONT
    r_df = rider_summary(df).head(8)
    if not r_df.empty:
        r_headers = ["Rider", "Expected (₹)", "Collected (₹)", "Net Diff (₹)"]
        for c_idx, h in enumerate(r_headers, start=1):
            c = ws_sum.cell(row=16, column=c_idx, value=h)
            c.fill = NAVY_FILL
            c.font = WHITE_BOLD
            c.border = THIN_BORDER
            c.alignment = Alignment(horizontal="center" if c_idx > 1 else "left")
        for r_idx, row in enumerate(r_df[r_headers].itertuples(index=False), start=17):
            for c_idx, val in enumerate(row, start=1):
                c = ws_sum.cell(row=r_idx, column=c_idx, value=val)
                c.border = THIN_BORDER
                c.font = NORMAL_FONT
                c.alignment = Alignment(horizontal="right" if c_idx > 1 else "left")
                if c_idx > 1:
                    c.number_format = "#,##0.00"
                if c_idx == 4:
                    if val < 0:
                        c.fill = RED_FILL
                        c.font = RED_FONT
                    elif val > 0:
                        c.fill = AMBER_FILL
                        c.font = AMBER_FONT
                    else:
                        c.fill = GREEN_FILL
                        c.font = GREEN_FONT

    ws_sum.column_dimensions["A"].width = 30
    ws_sum.column_dimensions["B"].width = 18
    ws_sum.column_dimensions["C"].width = 24
    ws_sum.column_dimensions["D"].width = 14

    # Shared formatted frame
    all_out = pd.DataFrame({
        "Order ID": df["order_id"],
        "Date": df["order_date"],
        "Area": df["store_area"],
        "Rider": df["rider_label"],
        "Payment Mode": df["payment_mode"],
        "Expected (₹)": df["expected_amount"],
        "Collected (₹)": df["collected_amount"],
        "Difference (₹)": df["difference"],
        "Rider Entries": df["rider_row_count"],
        "Status": df["status"],
        "Action / Note": df["order_id"].astype(str).map(lambda oid: notes.get(oid, "")),
    })

    # Tab 2: Exceptions Only (no pre-filled Issue column — uses user-entered label)
    exc_raw = df[df["status"] != "Matched"].sort_values("difference", ascending=True).reset_index(drop=True)
    exc_out = pd.DataFrame({
        "Order ID": exc_raw["order_id"],
        "Date": exc_raw["order_date"],
        "Area": exc_raw["store_area"],
        "Rider": exc_raw["rider_label"],
        "Payment Mode": exc_raw["payment_mode"],
        "Expected (₹)": exc_raw["expected_amount"],
        "Collected (₹)": exc_raw["collected_amount"],
        "Difference (₹)": exc_raw["difference"],
        "Rider Entries": exc_raw["rider_row_count"],
        "Your Issue Label": exc_raw["order_id"].astype(str).map(lambda oid: user_issues.get(oid, "")),
        "Resolution Note": exc_raw["order_id"].astype(str).map(lambda oid: notes.get(oid, "")),
    })
    ws_exc = wb.create_sheet("Exceptions Only")
    _write_table(
        ws_exc,
        exc_out,
        currency_cols=("Expected (₹)", "Collected (₹)", "Difference (₹)"),
    )

    # Tab 3: Rider Summary
    ws_rider = wb.create_sheet("Rider Summary")
    _write_table(
        ws_rider,
        rider_summary(df),
        status_col="Status",
        currency_cols=("Expected (₹)", "Collected (₹)", "Net Diff (₹)"),
    )

    # Tab 4: All Matched Records
    ws_all = wb.create_sheet("All Matched Records")
    _write_table(
        ws_all,
        all_out,
        status_col="Status",
        currency_cols=("Expected (₹)", "Collected (₹)", "Difference (₹)"),
    )

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
