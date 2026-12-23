"""
app.py
======
COD & Payout Reconciliation Workbench.

Distinct top-tabbed finance/audit layout (no sidebar):
- IBM Plex Sans typography with strict tabular currency figures
- Crisp cobalt-and-slate accounting palette on cool off-white paper
- Cash Bridge summary at top (Expected -> Collected -> Shortfall)
- Review queue lets the supervisor diagnose the issue label and resolution note
  themselves (no auto-filled Issue column spoiling the audit)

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


INK = "#0F172A"
MUTED = "#475569"
BORDER = "#CBD5E1"
GRID = "#E2E8F0"
SURFACE = "#FFFFFF"
COBALT = "#1D4ED8"
SLATE_LIGHT = "#94A3B8"
CRIMSON = "#DC2626"
EMERALD = "#059669"

ISSUE_OPTIONS = [
    "",
    "Short Payment",
    "Excess Payment",
    "Missing in Rider Sheet",
    "Missing in System",
    "Duplicate Entry",
    "Rounding / Change",
]

PLOTLY_CONFIG = {"displayModeBar": False}


st.set_page_config(
    page_title="COD Settlement Ledger",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&display=swap');

    html, body, [class*="css"], .stApp {
        font-family: 'IBM Plex Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }

    #MainMenu, footer, [data-testid="stSidebarCollapsedControl"], section[data-testid="stSidebar"] {
        display: none !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
        height: 1.5rem !important;
    }

    .block-container {
        max-width: 1260px;
        padding-top: 0.75rem !important;
        padding-bottom: 1.2rem !important;
        padding-left: 1.6rem !important;
        padding-right: 1.6rem !important;
    }

    /* Top masthead */
    .mast {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding-bottom: 0.65rem;
        border-bottom: 2px solid #0F172A;
        margin-bottom: 0.7rem;
    }
    .mast-title {
        font-size: 1.32rem;
        font-weight: 700;
        color: #0F172A;
        letter-spacing: -0.02em;
        margin: 0;
        line-height: 1.15;
    }
    .mast-sub {
        font-size: 0.78rem;
        color: #475569;
        margin: 0.1rem 0 0 0;
    }

    /* Clean horizontal top tabs styled like a finance ledger bar */
    button[data-baseweb="tab"] {
        font-family: 'IBM Plex Sans', sans-serif !important;
        font-size: 0.88rem !important;
        font-weight: 500 !important;
        color: #475569 !important;
        padding: 0.45rem 0.9rem !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        color: #1D4ED8 !important;
        font-weight: 600 !important;
    }
    div[data-baseweb="tab-highlight"] {
        background-color: #1D4ED8 !important;
        height: 2.5px !important;
    }

    /* Asymmetric Cash Bridge banner */
    .bridge {
        display: grid;
        grid-template-columns: 1.15fr 0.25fr 1.15fr 0.25fr 1.35fr 1.3fr;
        align-items: center;
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 6px;
        padding: 0.8rem 1.15rem;
        margin: 0.45rem 0 0.7rem 0;
    }
    .b-lbl {
        font-size: 0.72rem;
        font-weight: 500;
        color: #64748B;
        margin-bottom: 0.15rem;
    }
    .b-val {
        font-size: 1.45rem;
        font-weight: 700;
        color: #0F172A;
        font-variant-numeric: tabular-nums;
        letter-spacing: -0.02em;
        line-height: 1.1;
    }
    .b-op {
        font-size: 1.2rem;
        font-weight: 600;
        color: #94A3B8;
        text-align: center;
    }
    .b-short { color: #DC2626 !important; }
    .b-ok { color: #059669 !important; }
    .b-stats {
        border-left: 1px solid #E2E8F0;
        padding-left: 1.1rem;
        font-size: 0.8rem;
        color: #334155;
        line-height: 1.55;
        font-variant-numeric: tabular-nums;
    }
    .b-stats strong {
        color: #0F172A;
        font-weight: 600;
    }

    /* Compact panel headings */
    .panel-h {
        font-size: 0.88rem;
        font-weight: 600;
        color: #0F172A;
        margin: 0;
    }
    .panel-p {
        font-size: 0.74rem;
        color: #64748B;
        margin: 0.05rem 0 0.25rem 0;
    }

    [data-testid="stVerticalBlockBorderWrapper"] {
        background: #FFFFFF !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 6px !important;
        box-shadow: none !important;
        padding: 0.6rem 0.8rem 0.35rem 0.8rem !important;
    }

    div[data-testid="stVerticalBlock"] { gap: 0.45rem; }

    /* Cobalt primary export button */
    div.stDownloadButton > button[kind="primary"] {
        background-color: #1D4ED8 !important;
        border: 1px solid #1D4ED8 !important;
        color: #FFFFFF !important;
        border-radius: 5px !important;
        font-weight: 500 !important;
        font-size: 0.82rem !important;
        padding: 0.42rem 0.9rem !important;
        box-shadow: none !important;
    }
    div.stDownloadButton > button[kind="primary"]:hover {
        background-color: #1E40AF !important;
    }

    [data-testid="stDataFrame"] { font-variant-numeric: tabular-nums; }
    </style>
    """,
    unsafe_allow_html=True,
)


def fmt_inr(val: float, signed: bool = False) -> str:
    sign = ("+" if val > 0 else ("-" if val < 0 else "")) if signed else ("-" if val < 0 else "")
    return f"{sign}₹{abs(val):,.0f}"


def style_chart(fig: go.Figure, height: int = 210) -> go.Figure:
    fig.update_layout(
        height=height,
        margin=dict(l=4, r=18, t=10, b=8),
        paper_bgcolor=SURFACE,
        plot_bgcolor=SURFACE,
        font=dict(family="IBM Plex Sans, Segoe UI, sans-serif", color=INK, size=11),
        showlegend=False,
        xaxis=dict(gridcolor=GRID, linecolor=BORDER, zeroline=False, tickfont=dict(color=MUTED, size=10)),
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


def main() -> None:
    st.session_state.setdefault("data_mode", "Sample sheets")
    st.session_state.setdefault("tolerance", 0)
    st.session_state.setdefault("cod_notes", {})
    st.session_state.setdefault("cod_issues", {})

    # Determine active sheets
    tolerance = float(st.session_state["tolerance"])
    if st.session_state["data_mode"] == "Upload sheets":
        sys_raw = st.session_state.get("up_sys")
        rid_raw = st.session_state.get("up_rid")
        if sys_raw is None or rid_raw is None:
            sys_raw, rid_raw = load_sample_pair()
    else:
        sys_raw, rid_raw = load_sample_pair()

    reconciled_all = reconcile_sheets(sys_raw, rid_raw, tolerance=tolerance)

    # Top masthead + primary Excel button (no sidebar!)
    h1, h2 = st.columns([3.5, 1.15], vertical_alignment="center")
    with h1:
        st.markdown(
            """
            <p class="mast-title">COD settlement ledger</p>
            <p class="mast-sub">Matches system COD orders against rider cash payouts · Simulated Hyderabad practice data</p>
            """,
            unsafe_allow_html=True,
        )
    export_slot = h2.empty()

    # Compact inline filter bar sitting cleanly below header
    f1, f2, f3 = st.columns([1.4, 1.4, 1.1])
    with f1:
        sel_areas = st.multiselect("Area", sorted(reconciled_all["store_area"].unique().tolist()), placeholder="All areas", label_visibility="collapsed")
    with f2:
        sel_riders = st.multiselect("Rider", sorted(reconciled_all["rider_label"].unique().tolist()), placeholder="All riders", label_visibility="collapsed")
    with f3:
        sel_modes = st.multiselect("Payment mode", sorted(reconciled_all["payment_mode"].unique().tolist()), placeholder="All modes (Cash / UPI)", label_visibility="collapsed")

    filtered_df = reconciled_all.copy()
    if sel_areas:
        filtered_df = filtered_df[filtered_df["store_area"].isin(sel_areas)]
    if sel_riders:
        filtered_df = filtered_df[filtered_df["rider_label"].isin(sel_riders)]
    if sel_modes:
        filtered_df = filtered_df[filtered_df["payment_mode"].isin(sel_modes)]

    if filtered_df.empty:
        st.warning("No records match those filters. Clear a dropdown above.")
        st.stop()

    summary = compute_summary(filtered_df)
    exc_df = filtered_df[filtered_df["status"] != "Matched"].copy()

    # Wire primary Excel export button cleanly
    excel_bytes = build_excel_report(
        filtered_df,
        tolerance=tolerance,
        notes_map=st.session_state["cod_notes"],
        issues_map=st.session_state["cod_issues"],
    )
    export_slot.download_button(
        label="Export Excel ledger",
        data=excel_bytes,
        file_name="COD_Settlement_Ledger.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

    # Horizontal top tabs — completely distinct from Project 1's left sidebar
    tab_dash, tab_review, tab_riders, tab_all, tab_data = st.tabs([
        "Summary",
        f"Review queue ({len(exc_df)})",
        "Rider balances",
        f"Full ledger ({len(filtered_df)})",
        "Upload & tolerance",
    ])

    # ---- TAB 1: SUMMARY (Cash Bridge + Asymmetric 1-wide / 2-bottom layout) ----
    with tab_dash:
        short_cls = "b-short" if summary["gross_shortfall"] > 0 else "b-ok"
        match_cls = "b-ok" if summary["match_rate"] >= 90 else ""
        st.markdown(
            f"""
            <div class="bridge">
                <div>
                    <div class="b-lbl">System expected</div>
                    <div class="b-val">{fmt_inr(summary['expected_total'])}</div>
                </div>
                <div class="b-op">&minus;</div>
                <div>
                    <div class="b-lbl">Rider collected</div>
                    <div class="b-val">{fmt_inr(summary['collected_total'])}</div>
                </div>
                <div class="b-op">&rarr;</div>
                <div>
                    <div class="b-lbl">Unrecovered shortfall</div>
                    <div class="b-val {short_cls}">{fmt_inr(summary['gross_shortfall'])}</div>
                </div>
                <div class="b-stats">
                    <div>Match rate: <strong class="{match_cls}">{summary['match_rate']:.1f}%</strong> ({summary['matched_orders']} of {summary['total_orders']})</div>
                    <div>Net difference: <strong>{fmt_inr(summary['net_diff'], signed=True)}</strong> &middot; To review: <strong>{summary['exception_orders']}</strong></div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # Wide primary chart: Rider Shortfall
        with st.container(border=True):
            st.markdown('<p class="panel-h">Riders with outstanding shortfall (₹)</p>', unsafe_allow_html=True)
            st.markdown('<p class="panel-p">Shows net shortage per rider so shift leads follow up in priority order. Notice total net diff hides larger individual shortfalls.</p>', unsafe_allow_html=True)
            r_df = rider_summary(filtered_df)
            r_short = r_df[r_df["Net Diff (₹)"] < 0].head(10).copy()
            if r_short.empty:
                st.info("No rider shortfalls in the current filter.")
            else:
                r_short["Owed"] = r_short["Net Diff (₹)"].abs()
                colors = [CRIMSON if i < 3 else COBALT for i in range(len(r_short))]
                fig_r = go.Figure(go.Bar(
                    x=r_short["Rider"],
                    y=r_short["Owed"],
                    marker_color=colors,
                    text=[f"₹{v:,.0f}" for v in r_short["Owed"]],
                    textposition="outside",
                    textfont=dict(color=INK, size=10),
                    cliponaxis=False,
                    hovertemplate="%{x}: ₹%{y:,.0f} short<extra></extra>",
                ))
                style_chart(fig_r, height=205)
                fig_r.update_yaxes(range=[0, max(float(r_short["Owed"].max()) * 1.24, 100)], title_text="")
                fig_r.update_xaxes(title_text="")
                st.plotly_chart(fig_r, width="stretch", config=PLOTLY_CONFIG)

        # Two compact bottom splits: Payment Mode split + Shortfall by Area
        b_left, b_right = st.columns(2, gap="small")
        with b_left:
            with st.container(border=True):
                st.markdown('<p class="panel-h">Expected vs. collected by payment mode</p>', unsafe_allow_html=True)
                st.markdown('<p class="panel-p">Separates physical cash handoffs from UPI-on-delivery orders.</p>', unsafe_allow_html=True)
                pm = filtered_df.groupby("payment_mode", as_index=False).agg(
                    Expected=("expected_amount", "sum"),
                    Collected=("collected_amount", "sum"),
                )
                fig_pm = go.Figure()
                fig_pm.add_bar(name="Expected", x=pm["payment_mode"], y=pm["Expected"], marker_color=SLATE_LIGHT, text=[f"₹{v:,.0f}" for v in pm["Expected"]], textposition="outside", textfont=dict(size=9.5, color=INK))
                fig_pm.add_bar(name="Collected", x=pm["payment_mode"], y=pm["Collected"], marker_color=COBALT, text=[f"₹{v:,.0f}" for v in pm["Collected"]], textposition="outside", textfont=dict(size=9.5, color=INK))
                style_chart(fig_pm, height=175)
                fig_pm.update_layout(barmode="group", showlegend=True, legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(size=9.5)))
                max_pm = max(float(pm["Expected"].max()), float(pm["Collected"].max()), 100.0)
                fig_pm.update_yaxes(range=[0, max_pm * 1.28], title_text="")
                st.plotly_chart(fig_pm, width="stretch", config=PLOTLY_CONFIG)

        with b_right:
            with st.container(border=True):
                st.markdown('<p class="panel-h">Cash shortfall by area (₹)</p>', unsafe_allow_html=True)
                st.markdown('<p class="panel-p">Combined shortfall from short payments and missing payouts.</p>', unsafe_allow_html=True)
                a_df = area_shortfall(filtered_df)
                if a_df.empty:
                    st.info("No area shortfalls in the current filter.")
                else:
                    top_a = float(a_df["Shortfall (₹)"].max())
                    a_colors = [CRIMSON if v == top_a and v > 0 else COBALT for v in a_df["Shortfall (₹)"]]
                    fig_a = go.Figure(go.Bar(
                        x=a_df["Shortfall (₹)"],
                        y=a_df["Area"],
                        orientation="h",
                        marker_color=a_colors,
                        text=[f"₹{v:,.0f}" for v in a_df["Shortfall (₹)"]],
                        textposition="outside",
                        textfont=dict(color=INK, size=9.5),
                        cliponaxis=False,
                        hovertemplate="%{y}: ₹%{x:,.0f}<extra></extra>",
                    ))
                    style_chart(fig_a, height=175)
                    fig_a.update_xaxes(range=[0, max(top_a * 1.28, 100)], title_text="")
                    fig_a.update_yaxes(autorange="reversed", title_text="")
                    st.plotly_chart(fig_a, width="stretch", config=PLOTLY_CONFIG)

    # ---- TAB 2: REVIEW QUEUE (No auto-filled Issue column — user labels & resolves!) ----
    with tab_review:
        st.caption(
            "Compare Expected, Collected, Diff, and Entries (how many times that Order ID appeared in the rider sheet). "
            "Tag the issue and type your resolution note — saved automatically into the Excel export."
        )
        if exc_df.empty:
            st.success("All records matched within tolerance.")
        else:
            shown = exc_df.sort_values("difference", ascending=True).copy()
            notes_map = st.session_state["cod_notes"]
            issues_map = st.session_state["cod_issues"]

            # Quick bulk-apply bar
            bc1, bc2, bc3 = st.columns([1.4, 2.6, 0.9], vertical_alignment="bottom")
            with bc1:
                bulk_issue = st.selectbox("Bulk issue label", ISSUE_OPTIONS, index=0, key="bulk_issue_sel")
            with bc2:
                bulk_note = st.text_input("Bulk resolution note", placeholder="e.g. Verified deposit slip / follow up next shift", key="bulk_note_txt")
            with bc3:
                if st.button("Apply to all", width="stretch"):
                    if bulk_issue or bulk_note.strip():
                        for oid in shown["order_id"].astype(str):
                            if bulk_issue:
                                issues_map[oid] = bulk_issue
                            if bulk_note.strip():
                                notes_map[oid] = bulk_note.strip()
                        st.session_state["cod_issues"] = issues_map
                        st.session_state["cod_notes"] = notes_map
                        st.session_state.pop("cod_review_editor", None)
                        st.rerun()

            disp = shown[[
                "order_id", "order_date", "store_area", "rider_label", "payment_mode",
                "expected_amount", "collected_amount", "difference", "rider_row_count",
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
            }).reset_index(drop=True)
            disp["Your issue label"] = disp["Order ID"].astype(str).map(lambda oid: issues_map.get(oid, ""))
            disp["Your resolution note"] = disp["Order ID"].astype(str).map(lambda oid: notes_map.get(oid, ""))

            locked_cols = [c for c in disp.columns if c not in ("Your issue label", "Your resolution note")]
            edited = st.data_editor(
                disp,
                width="stretch",
                hide_index=True,
                height=440,
                disabled=locked_cols,
                column_config={
                    "Your issue label": st.column_config.SelectboxColumn(
                        "Your issue label",
                        options=ISSUE_OPTIONS,
                        help="Pick what went wrong based on Expected, Collected, Diff, and Entries.",
                        width="medium",
                    ),
                    "Your resolution note": st.column_config.TextColumn(
                        "Your resolution note",
                        help="Double-click to type your action. Saved straight into Excel.",
                        width="large",
                    ),
                },
                key="cod_review_editor",
            )

            changed = False
            for oid, iss_val, note_val in zip(
                edited["Order ID"].astype(str),
                edited["Your issue label"].fillna("").astype(str),
                edited["Your resolution note"].fillna("").astype(str),
            ):
                if issues_map.get(oid, "") != iss_val:
                    issues_map[oid] = iss_val
                    changed = True
                if notes_map.get(oid, "") != note_val:
                    notes_map[oid] = note_val
                    changed = True
            if changed:
                st.session_state["cod_issues"] = issues_map
                st.session_state["cod_notes"] = notes_map
                xb = build_excel_report(filtered_df, tolerance=tolerance, notes_map=notes_map, issues_map=issues_map)
                export_slot.download_button(
                    label="Export Excel ledger",
                    data=xb,
                    file_name="COD_Settlement_Ledger.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    width="stretch",
                )

    # ---- TAB 3: RIDER BALANCES (+ Repeat Offenders highlight) ----
    with tab_riders:
        r_full = rider_summary(filtered_df)
        repeats = r_full[(r_full["Issues"] >= 3) & (r_full["Net Diff (₹)"] < 0)]
        if not repeats.empty:
            names = ", ".join(repeats["Rider"].tolist()[:4])
            st.warning(f"Repeat shortfall flag (3+ issues & net short): {names}")
        st.dataframe(r_full, width="stretch", hide_index=True, height=470)

    # ---- TAB 4: FULL LEDGER ----
    with tab_all:
        q = st.text_input("Search by Order ID or Rider", placeholder="e.g. COD-1187 or Ajay")
        view = filtered_df
        if q.strip():
            term = q.strip().lower()
            view = filtered_df[
                filtered_df["order_id"].astype(str).str.lower().str.contains(term, na=False)
                | filtered_df["rider_label"].astype(str).str.lower().str.contains(term, na=False)
            ]
        show = view[[
            "order_id", "order_date", "store_area", "rider_label", "payment_mode",
            "expected_amount", "collected_amount", "difference", "rider_row_count",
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
        })
        st.dataframe(show, width="stretch", hide_index=True, height=470)

    # ---- TAB 5: UPLOAD & TOLERANCE ----
    with tab_data:
        with st.container(border=True):
            c1, c2 = st.columns([1.6, 1], gap="large")
            with c1:
                chosen = st.radio(
                    "Data source",
                    ["Sample sheets", "Upload sheets"],
                    horizontal=True,
                    index=0 if st.session_state["data_mode"] == "Sample sheets" else 1,
                )
                st.session_state["data_mode"] = chosen

                if chosen == "Upload sheets":
                    up_sys_file = st.file_uploader("System orders sheet (.csv / .xlsx)", type=["csv", "xlsx", "xls"], key="sys_file")
                    up_rid_file = st.file_uploader("Rider collections sheet (.csv / .xlsx)", type=["csv", "xlsx", "xls"], key="rid_file")
                    if up_sys_file is not None and up_rid_file is not None:
                        try:
                            s_df = read_sheet(up_sys_file)
                            r_df = read_sheet(up_rid_file)
                            ms = validate_sheet(s_df, SYSTEM_REQUIRED)
                            mr = validate_sheet(r_df, RIDER_REQUIRED)
                            if ms or mr:
                                st.error(f"Missing columns — System: {ms} | Rider: {mr}")
                            else:
                                st.session_state["up_sys"] = s_df
                                st.session_state["up_rid"] = r_df
                                st.success(f"Loaded {len(s_df):,} system rows and {len(r_df):,} rider rows.")
                        except Exception as err:
                            st.error(f"Could not read files: {err}")

                    t1, t2 = st.columns(2)
                    with t1:
                        st.download_button(
                            "Download system CSV template",
                            data="order_id,order_date,store_area,rider_id,rider_name,payment_mode,expected_amount\n".encode("utf-8"),
                            file_name="system_orders_template.csv",
                            mime="text/csv",
                            width="stretch",
                        )
                    with t2:
                        st.download_button(
                            "Download rider CSV template",
                            data="order_id,collection_date,rider_id,rider_name,payment_mode,collected_amount\n".encode("utf-8"),
                            file_name="rider_collections_template.csv",
                            mime="text/csv",
                            width="stretch",
                        )
                else:
                    st.caption("Using 500 simulated Hyderabad COD orders across 6 areas and 15 riders. Not real private company data.")

            with c2:
                st.number_input(
                    "Rounding tolerance (₹)",
                    min_value=0,
                    max_value=20,
                    step=1,
                    key="tolerance",
                    help="Differences within this amount count as Matched.",
                )
                st.caption("Set to ₹2 to ignore tiny ₹1–₹2 change differences automatically.")


if __name__ == "__main__":
    main()
