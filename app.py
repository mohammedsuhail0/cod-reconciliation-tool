"""
app.py
======
COD & Payout Reconciliation Tool — clean sidebar-navigated Streamlit app
where every view fits on one laptop screen without endless scrolling.

Run locally:
    streamlit run app.py
"""

from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from excel_report import build_excel_report
from generate_data import generate_cod_pair
from logic import (
    RIDER_REQUIRED,
    SYSTEM_REQUIRED,
    area_shortfall,
    compute_summary,
    reconcile_sheets,
    rider_summary,
    validate_sheet,
)


INK = "#14181F"
INK_MUTED = "#525B68"
BORDER = "#DDE1E6"
GRID = "#ECEFF2"
SURFACE = "#FFFFFF"
GREEN = "#15803D"
AMBER = "#B45309"
RED = "#B91C1C"
SLATE_BAR = "#334155"

PLOTLY_CONFIG = {"displayModeBar": False}


st.set_page_config(
    page_title="COD reconciliation tool",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    html, body, [class*="css"], .stApp {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
        background-color: #F6F7F5 !important;
        color: #14181F !important;
    }

    #MainMenu, footer { visibility: hidden; }

    .block-container {
        max-width: 1280px;
        padding-top: 0.9rem !important;
        padding-bottom: 0.8rem !important;
        padding-left: 1.4rem !important;
        padding-right: 1.4rem !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
        height: 2.2rem !important;
    }

    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #DDE1E6 !important;
        min-width: 245px !important;
        max-width: 245px !important;
    }
    section[data-testid="stSidebar"] > div:first-child {
        padding-top: 1.1rem !important;
        padding-left: 1rem !important;
        padding-right: 1rem !important;
    }
    .sb-brand {
        font-size: 1.05rem;
        font-weight: 700;
        color: #14181F;
        letter-spacing: -0.02em;
        margin: 0 0 0.25rem 0;
        line-height: 1.3;
    }
    .sb-sub {
        font-size: 0.78rem;
        color: #525B68;
        margin: 0 0 0.9rem 0;
        line-height: 1.35;
    }
    .sb-label {
        font-size: 0.76rem;
        font-weight: 600;
        color: #525B68;
        margin: 0.75rem 0 0.25rem 0;
    }
    .sb-hr {
        border: 0;
        border-top: 1px solid #ECEFF2;
        margin: 0.75rem 0;
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] { gap: 0.18rem; }
    section[data-testid="stSidebar"] div[role="radiogroup"] label {
        padding: 0.36rem 0.55rem;
        border-radius: 6px;
        margin: 0;
        font-size: 0.88rem;
        font-weight: 500;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label:hover {
        background-color: #F3F4F6;
    }

    .page-title {
        font-size: 1.38rem;
        font-weight: 700;
        color: #14181F;
        letter-spacing: -0.025em;
        line-height: 1.15;
        margin: 0;
    }
    .page-sub {
        font-size: 0.82rem;
        color: #525B68;
        margin: 0.2rem 0 0.6rem 0;
        line-height: 1.4;
    }

    .kpi-strip {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        background: #FFFFFF;
        border: 1px solid #DDE1E6;
        border-radius: 8px;
        overflow: hidden;
        margin-top: 0.45rem;
        margin-bottom: 0.5rem;
    }
    .kpi-cell {
        padding: 0.65rem 1rem;
        border-right: 1px solid #DDE1E6;
    }
    .kpi-cell:last-child { border-right: none; }
    .kpi-name {
        font-size: 0.74rem;
        font-weight: 500;
        color: #525B68;
        margin-bottom: 0.15rem;
    }
    .kpi-num {
        font-size: 1.48rem;
        font-weight: 700;
        color: #14181F;
        letter-spacing: -0.02em;
        line-height: 1.1;
        font-variant-numeric: tabular-nums;
    }
    .kpi-meta {
        font-size: 0.72rem;
        color: #525B68;
        margin-top: 0.18rem;
        font-variant-numeric: tabular-nums;
    }
    .tone-green { color: #15803D !important; }
    .tone-amber { color: #B45309 !important; }
    .tone-red { color: #B91C1C !important; }

    .focus-line {
        background: #FFFFFF;
        border: 1px solid #DDE1E6;
        border-left: 3px solid #14181F;
        border-radius: 6px;
        padding: 0.45rem 0.85rem;
        font-size: 0.82rem;
        color: #14181F;
        margin-bottom: 0.65rem;
    }
    .focus-line.is-breach { border-left-color: #B91C1C; }

    .chart-title {
        font-size: 0.88rem;
        font-weight: 600;
        color: #14181F;
        margin: 0;
        line-height: 1.25;
    }
    .chart-desc {
        font-size: 0.74rem;
        color: #525B68;
        margin: 0.05rem 0 0.15rem 0;
    }

    [data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF !important;
        border: 1px solid #DDE1E6 !important;
        border-radius: 8px !important;
        box-shadow: none !important;
        padding: 0.55rem 0.75rem 0.25rem 0.75rem !important;
    }

    div[data-testid="stVerticalBlock"] { gap: 0.45rem; }

    div.stDownloadButton > button[kind="primary"] {
        background-color: #14181F !important;
        border: 1px solid #14181F !important;
        color: #FFFFFF !important;
        border-radius: 6px !important;
        font-weight: 500 !important;
        font-size: 0.82rem !important;
        padding: 0.42rem 0.85rem !important;
        box-shadow: none !important;
    }
    div.stDownloadButton > button[kind="primary"]:hover {
        background-color: #27303F !important;
    }

    [data-testid="stDataFrame"] { font-variant-numeric: tabular-nums; }
    </style>
    """,
    unsafe_allow_html=True,
)


def style_figure(fig: go.Figure, height: int = 190) -> go.Figure:
    fig.update_layout(
        height=height,
        margin=dict(l=4, r=18, t=14, b=8),
        paper_bgcolor=SURFACE,
        plot_bgcolor=SURFACE,
        font=dict(family="Inter, Segoe UI, sans-serif", color=INK, size=11),
        showlegend=False,
        xaxis=dict(gridcolor=GRID, linecolor=BORDER, zeroline=False, tickfont=dict(color=INK_MUTED, size=10)),
        yaxis=dict(gridcolor=GRID, linecolor=BORDER, zeroline=False, tickfont=dict(color=INK, size=10)),
    )
    return fig


@st.cache_data
def load_sample_pair() -> tuple[pd.DataFrame, pd.DataFrame]:
    data_dir = Path(__file__).resolve().parent / "data"
    sys_path = data_dir / "system_orders.csv"
    rid_path = data_dir / "rider_collections.csv"
    if sys_path.exists() and rid_path.exists():
        return pd.read_csv(sys_path, dtype=str), pd.read_csv(rid_path, dtype=str)
    return generate_cod_pair()


def read_sheet(uploaded_file) -> pd.DataFrame:
    if uploaded_file.name.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file, dtype=str)
    return pd.read_excel(uploaded_file, dtype=str)


def build_focus_line(df: pd.DataFrame, summary: dict) -> tuple[str, bool]:
    if summary["exception_orders"] == 0:
        return "All records matched within tolerance. No follow-up needed.", False
    r_df = rider_summary(df)
    if r_df.empty:
        return f"{summary['exception_orders']} exception order(s) need review.", True
    worst = r_df.iloc[0]
    diff = float(worst["Net Diff (₹)"])
    if diff < 0:
        return (
            f"<strong>Follow up first with {worst['Rider']}:</strong> "
            f"net shortfall of <strong>₹{abs(diff):,.0f}</strong> across {int(worst['Issues'])} exception order(s).",
            True,
        )
    return (
        f"<strong>{summary['exception_orders']} exception order(s) flagged</strong> across all riders. "
        f"Open Exceptions in the sidebar to record follow-up notes.",
        False,
    )


def main() -> None:
    st.session_state.setdefault("data_mode", "Hyderabad sample data")
    st.session_state.setdefault("tolerance", 0)
    st.session_state.setdefault("cod_notes", {})

    with st.sidebar:
        st.markdown('<p class="sb-brand">COD reconciliation</p>', unsafe_allow_html=True)
        st.markdown('<p class="sb-sub">Cash &amp; payout matching tool</p>', unsafe_allow_html=True)

        page = st.radio(
            "Navigation",
            ["Overview", "Exceptions", "Rider summary", "All records", "Data and settings"],
            label_visibility="collapsed",
        )

        st.markdown('<hr class="sb-hr">', unsafe_allow_html=True)

        tolerance = float(st.session_state["tolerance"])
        if st.session_state["data_mode"] == "Upload CSV or Excel":
            sys_raw = st.session_state.get("up_sys")
            rid_raw = st.session_state.get("up_rid")
            if sys_raw is None or rid_raw is None:
                sys_raw, rid_raw = load_sample_pair()
        else:
            sys_raw, rid_raw = load_sample_pair()

        reconciled_all = reconcile_sheets(sys_raw, rid_raw, tolerance=tolerance)

        st.markdown('<p class="sb-label">Filter view</p>', unsafe_allow_html=True)
        areas = sorted(reconciled_all["store_area"].dropna().unique().tolist())
        riders = sorted(reconciled_all["rider_label"].dropna().unique().tolist())
        statuses = sorted(reconciled_all["status"].dropna().unique().tolist())

        sel_areas = st.multiselect("Area", areas, placeholder="All areas")
        sel_riders = st.multiselect("Rider", riders, placeholder="All riders")
        sel_statuses = st.multiselect("Status", statuses, placeholder="All statuses")

        filtered_df = reconciled_all.copy()
        if sel_areas:
            filtered_df = filtered_df[filtered_df["store_area"].isin(sel_areas)]
        if sel_riders:
            filtered_df = filtered_df[filtered_df["rider_label"].isin(sel_riders)]
        if sel_statuses:
            filtered_df = filtered_df[filtered_df["status"].isin(sel_statuses)]

        st.markdown('<hr class="sb-hr">', unsafe_allow_html=True)
        download_slot = st.empty()
        st.caption(f"Tolerance: ₹{tolerance:g} · Simulated data")

    # ---- PAGE: Data and settings ----
    if page == "Data and settings":
        st.markdown('<h1 class="page-title">Data and settings</h1>', unsafe_allow_html=True)
        st.markdown('<p class="page-sub">Use the built-in Hyderabad COD sheets or upload your own System and Rider sheets.</p>', unsafe_allow_html=True)

        with st.container(border=True):
            c1, c2 = st.columns([1.5, 1], gap="large")
            with c1:
                chosen = st.radio(
                    "Data source",
                    ["Hyderabad sample data", "Upload CSV or Excel"],
                    index=0 if st.session_state["data_mode"] == "Hyderabad sample data" else 1,
                )
                st.session_state["data_mode"] = chosen

                if chosen == "Upload CSV or Excel":
                    up_sys_file = st.file_uploader("1. System orders sheet", type=["csv", "xlsx", "xls"], key="sys_file")
                    up_rid_file = st.file_uploader("2. Rider collections sheet", type=["csv", "xlsx", "xls"], key="rid_file")

                    if up_sys_file is not None and up_rid_file is not None:
                        try:
                            s_df = read_sheet(up_sys_file)
                            r_df = read_sheet(up_rid_file)
                            ms = validate_sheet(s_df, SYSTEM_REQUIRED)
                            mr = validate_sheet(r_df, RIDER_REQUIRED)
                            if ms or mr:
                                msg = []
                                if ms:
                                    msg.append(f"System sheet missing: {', '.join(ms)}")
                                if mr:
                                    msg.append(f"Rider sheet missing: {', '.join(mr)}")
                                st.error(" | ".join(msg))
                            else:
                                st.session_state["up_sys"] = s_df
                                st.session_state["up_rid"] = r_df
                                st.success(f"Loaded {len(s_df):,} system rows and {len(r_df):,} rider rows. Open Overview to review.")
                        except Exception as err:
                            st.error(f"Could not read files: {err}")

                    t1, t2 = st.columns(2)
                    with t1:
                        st.download_button(
                            "System CSV template",
                            data="order_id,order_date,store_area,rider_id,rider_name,payment_mode,expected_amount\n".encode("utf-8"),
                            file_name="system_orders_template.csv",
                            mime="text/csv",
                            width="stretch",
                        )
                    with t2:
                        st.download_button(
                            "Rider CSV template",
                            data="order_id,collection_date,rider_id,rider_name,payment_mode,collected_amount\n".encode("utf-8"),
                            file_name="rider_collections_template.csv",
                            mime="text/csv",
                            width="stretch",
                        )
                else:
                    st.caption("Using 500 simulated COD orders across 6 Hyderabad areas and 15 riders. Not real private company data.")

            with c2:
                st.number_input(
                    "Rounding tolerance (₹)",
                    min_value=0,
                    max_value=20,
                    step=1,
                    key="tolerance",
                    help="Differences within this amount (for example ₹1–₹2 small change) count as Matched.",
                )
                st.caption("Try changing tolerance from ₹0 to ₹2 to see small rounding differences clear automatically.")

        if not filtered_df.empty:
            xb = build_excel_report(filtered_df, tolerance=float(st.session_state["tolerance"]), notes_map=st.session_state["cod_notes"])
            download_slot.download_button(
                label="Download Excel report",
                data=xb,
                file_name="COD_Reconciliation_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
            )
        return

    if filtered_df.empty:
        st.warning("No records match the current sidebar filters. Clear a filter to continue.")
        st.stop()

    summary = compute_summary(filtered_df)
    exc_df = filtered_df[filtered_df["status"] != "Matched"]

    excel_bytes = build_excel_report(filtered_df, tolerance=tolerance, notes_map=st.session_state["cod_notes"])
    download_slot.download_button(
        label="Download Excel report",
        data=excel_bytes,
        file_name="COD_Reconciliation_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

    # ---- PAGE: Overview ----
    if page == "Overview":
        st.markdown('<h1 class="page-title">Overview</h1>', unsafe_allow_html=True)
        st.markdown(
            f'<p class="page-sub">{summary["total_orders"]:,} total records &middot; Expected ₹{summary["expected_total"]:,.0f} &middot; Collected ₹{summary["collected_total"]:,.0f}</p>',
            unsafe_allow_html=True,
        )

        match_tone = "tone-green" if summary["match_rate"] >= 90 else ("tone-amber" if summary["match_rate"] >= 80 else "tone-red")
        short_tone = "tone-red" if summary["gross_shortfall"] > 0 else "tone-green"
        diff_tone = "tone-red" if summary["net_diff"] < 0 else ("tone-amber" if summary["net_diff"] > 0 else "tone-green")

        st.markdown(
            f"""
            <div class="kpi-strip">
                <div class="kpi-cell">
                    <div class="kpi-name">Match rate</div>
                    <div class="kpi-num {match_tone}">{summary['match_rate']:.1f}%</div>
                    <div class="kpi-meta">{summary['matched_orders']:,} of {summary['total_orders']:,} matched</div>
                </div>
                <div class="kpi-cell">
                    <div class="kpi-name">Unrecovered shortfall</div>
                    <div class="kpi-num {short_tone}">₹{summary['gross_shortfall']:,.0f}</div>
                    <div class="kpi-meta">Short payments + missing payouts</div>
                </div>
                <div class="kpi-cell">
                    <div class="kpi-name">Net difference</div>
                    <div class="kpi-num {diff_tone}">₹{summary['net_diff']:+,.0f}</div>
                    <div class="kpi-meta">Collected minus expected</div>
                </div>
                <div class="kpi-cell">
                    <div class="kpi-name">Exceptions to check</div>
                    <div class="kpi-num">{summary['exception_orders']:,}</div>
                    <div class="kpi-meta">{summary['duplicate_count']} duplicate &middot; {summary['missing_system_count']} unknown ID</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        focus_html, is_breach = build_focus_line(filtered_df, summary)
        st.markdown(f'<div class="focus-line {"is-breach" if is_breach else ""}">{focus_html}</div>', unsafe_allow_html=True)

        c1, c2 = st.columns(2, gap="small")
        with c1:
            with st.container(border=True):
                st.markdown('<p class="chart-title">Exception count by issue type</p>', unsafe_allow_html=True)
                st.markdown('<p class="chart-desc">Excludes matched records so real errors stand out.</p>', unsafe_allow_html=True)
                issue_data = pd.DataFrame({
                    "Issue": ["Short Payment", "Missing in Rider", "Excess Payment", "Duplicate Entry", "Missing in System"],
                    "Count": [
                        summary["short_count"],
                        summary["missing_rider_count"],
                        summary["excess_count"],
                        summary["duplicate_count"],
                        summary["missing_system_count"],
                    ],
                })
                colors = [RED if x in ("Short Payment", "Missing in Rider") else AMBER for x in issue_data["Issue"]]
                fig_iss = go.Figure(go.Bar(
                    x=issue_data["Count"],
                    y=issue_data["Issue"],
                    orientation="h",
                    marker_color=colors,
                    text=[str(v) for v in issue_data["Count"]],
                    textposition="outside",
                    textfont=dict(color=INK, size=10),
                    cliponaxis=False,
                    hovertemplate="%{y}: %{x} orders<extra></extra>",
                ))
                style_figure(fig_iss, height=190)
                fig_iss.update_xaxes(range=[0, max(int(issue_data["Count"].max()) * 1.28, 5)], title_text="")
                fig_iss.update_yaxes(autorange="reversed", title_text="")
                st.plotly_chart(fig_iss, width="stretch", config=PLOTLY_CONFIG)

        with c2:
            with st.container(border=True):
                st.markdown('<p class="chart-title">Top riders by shortfall (₹)</p>', unsafe_allow_html=True)
                st.markdown('<p class="chart-desc">Riders who owe the largest difference first.</p>', unsafe_allow_html=True)
                r_short = rider_summary(filtered_df)
                r_short = r_short[r_short["Net Diff (₹)"] < 0].head(6).copy()
                if r_short.empty:
                    st.info("No rider shortfalls in this filter.")
                else:
                    r_short["Owed"] = r_short["Net Diff (₹)"].abs()
                    fig_r = go.Figure(go.Bar(
                        x=r_short["Owed"],
                        y=r_short["Rider"],
                        orientation="h",
                        marker_color=RED,
                        text=[f"₹{v:,.0f}" for v in r_short["Owed"]],
                        textposition="outside",
                        textfont=dict(color=INK, size=10),
                        cliponaxis=False,
                        hovertemplate="%{y}: ₹%{x:,.0f} short<extra></extra>",
                    ))
                    style_figure(fig_r, height=190)
                    fig_r.update_xaxes(range=[0, max(float(r_short["Owed"].max()) * 1.32, 100)], title_text="")
                    fig_r.update_yaxes(autorange="reversed", title_text="")
                    st.plotly_chart(fig_r, width="stretch", config=PLOTLY_CONFIG)

        c3, c4 = st.columns(2, gap="small")
        with c3:
            with st.container(border=True):
                st.markdown('<p class="chart-title">Shortfall by area (₹)</p>', unsafe_allow_html=True)
                st.markdown('<p class="chart-desc">Combined short payments and missing rider payouts.</p>', unsafe_allow_html=True)
                a_df = area_shortfall(filtered_df)
                if a_df.empty:
                    st.info("No area shortfalls in this filter.")
                else:
                    top_val = float(a_df["Shortfall (₹)"].max())
                    a_colors = [RED if v == top_val and v > 0 else SLATE_BAR for v in a_df["Shortfall (₹)"]]
                    fig_a = go.Figure(go.Bar(
                        x=a_df["Area"],
                        y=a_df["Shortfall (₹)"],
                        marker_color=a_colors,
                        text=[f"₹{v:,.0f}" for v in a_df["Shortfall (₹)"]],
                        textposition="outside",
                        textfont=dict(color=INK, size=10),
                        cliponaxis=False,
                        hovertemplate="%{x}: ₹%{y:,.0f}<extra></extra>",
                    ))
                    style_figure(fig_a, height=190)
                    fig_a.update_yaxes(range=[0, max(top_val * 1.28, 100)], title_text="")
                    fig_a.update_xaxes(title_text="")
                    st.plotly_chart(fig_a, width="stretch", config=PLOTLY_CONFIG)

        with c4:
            with st.container(border=True):
                st.markdown('<p class="chart-title">Expected vs. collected (₹)</p>', unsafe_allow_html=True)
                st.markdown('<p class="chart-desc">Total cash accountability for the current filter.</p>', unsafe_allow_html=True)
                tot_df = pd.DataFrame({
                    "Type": ["System Expected", "Rider Collected"],
                    "Amount": [summary["expected_total"], summary["collected_total"]],
                })
                c_color = GREEN if summary["collected_total"] >= summary["expected_total"] else AMBER
                fig_t = go.Figure(go.Bar(
                    x=tot_df["Type"],
                    y=tot_df["Amount"],
                    marker_color=[SLATE_BAR, c_color],
                    text=[f"₹{v:,.0f}" for v in tot_df["Amount"]],
                    textposition="outside",
                    textfont=dict(color=INK, size=10),
                    cliponaxis=False,
                    hovertemplate="%{x}: ₹%{y:,.2f}<extra></extra>",
                ))
                style_figure(fig_t, height=190)
                fig_t.update_yaxes(range=[0, max(float(tot_df["Amount"].max()) * 1.25, 100)], title_text="")
                fig_t.update_xaxes(title_text="")
                st.plotly_chart(fig_t, width="stretch", config=PLOTLY_CONFIG)

    # ---- PAGE: Exceptions ----
    elif page == "Exceptions":
        st.markdown('<h1 class="page-title">Exceptions</h1>', unsafe_allow_html=True)
        st.markdown(
            f'<p class="page-sub">{len(exc_df):,} mismatched or missing rows. Record your resolution note in the last column — saved into the Excel report.</p>',
            unsafe_allow_html=True,
        )

        if exc_df.empty:
            st.success("All orders in this view matched cleanly.")
            return

        shown = exc_df.sort_values("difference", ascending=True).copy()
        notes_map = st.session_state["cod_notes"]

        b1, b2 = st.columns([3.4, 1.0], vertical_alignment="bottom")
        with b1:
            bulk_note = st.text_input(
                "Apply same note to all shown rows",
                placeholder="e.g. Verified deposit slip / deducted in weekly payout",
                key="cod_bulk_input",
            )
        with b2:
            if st.button("Apply to all", width="stretch"):
                clean = bulk_note.strip()
                if clean:
                    for oid in shown["order_id"].astype(str):
                        notes_map[oid] = clean
                    st.session_state["cod_notes"] = notes_map
                    st.session_state.pop("cod_exc_editor", None)
                    st.rerun()

        disp = shown[[
            "order_id", "order_date", "store_area", "rider_label", "payment_mode",
            "expected_amount", "collected_amount", "difference", "rider_row_count", "status",
        ]].rename(columns={
            "order_id": "Order ID",
            "order_date": "Date",
            "store_area": "Area",
            "rider_label": "Rider",
            "payment_mode": "Mode",
            "expected_amount": "Expected (₹)",
            "collected_amount": "Collected (₹)",
            "difference": "Diff (₹)",
            "rider_row_count": "Entries",
            "status": "Issue",
        }).reset_index(drop=True)
        disp["Your note / resolution"] = disp["Order ID"].astype(str).map(lambda oid: notes_map.get(oid, ""))

        read_only = [c for c in disp.columns if c != "Your note / resolution"]
        edited = st.data_editor(
            disp,
            width="stretch",
            hide_index=True,
            height=470,
            disabled=read_only,
            column_config={
                "Your note / resolution": st.column_config.TextColumn(
                    "Your note / resolution",
                    help="Double-click to type how this issue was resolved. Exports to Excel.",
                    width="large",
                ),
            },
            key="cod_exc_editor",
        )

        changed = False
        for oid, val in zip(edited["Order ID"].astype(str), edited["Your note / resolution"].fillna("").astype(str)):
            if notes_map.get(oid, "") != val:
                notes_map[oid] = val
                changed = True
        if changed:
            st.session_state["cod_notes"] = notes_map
            xb = build_excel_report(filtered_df, tolerance=tolerance, notes_map=notes_map)
            download_slot.download_button(
                label="Download Excel report",
                data=xb,
                file_name="COD_Reconciliation_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
            )

    # ---- PAGE: Rider summary ----
    elif page == "Rider summary":
        st.markdown('<h1 class="page-title">Rider summary</h1>', unsafe_allow_html=True)
        st.markdown('<p class="page-sub">Settlement balance per rider, sorted worst shortfall first.</p>', unsafe_allow_html=True)
        st.dataframe(rider_summary(filtered_df), width="stretch", hide_index=True, height=540)

    # ---- PAGE: All records ----
    elif page == "All records":
        st.markdown('<h1 class="page-title">All records</h1>', unsafe_allow_html=True)
        st.markdown(f'<p class="page-sub">{len(filtered_df):,} merged records matching active filters.</p>', unsafe_allow_html=True)

        q = st.text_input("Search by Order ID or Rider", placeholder="e.g. COD-1012 or Sameer")
        view = filtered_df
        if q.strip():
            term = q.strip().lower()
            view = filtered_df[
                filtered_df["order_id"].astype(str).str.lower().str.contains(term, na=False)
                | filtered_df["rider_label"].astype(str).str.lower().str.contains(term, na=False)
            ]

        show = view[[
            "order_id", "order_date", "store_area", "rider_label", "payment_mode",
            "expected_amount", "collected_amount", "difference", "rider_row_count", "status",
        ]].head(500).rename(columns={
            "order_id": "Order ID",
            "order_date": "Date",
            "store_area": "Area",
            "rider_label": "Rider",
            "payment_mode": "Mode",
            "expected_amount": "Expected (₹)",
            "collected_amount": "Collected (₹)",
            "difference": "Diff (₹)",
            "rider_row_count": "Entries",
            "status": "Status",
        })
        st.dataframe(show, width="stretch", hide_index=True, height=500)


if __name__ == "__main__":
    main()
