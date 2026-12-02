"""
MarketLink Recommendation Card
==============================

A small data product for tomato farmers. It helps a SmallLot or LargerLot
farmer compare buyers on expected net after transport, historical acceptance
risk, and historical payment reliability.

Run locally:
    pip install -r requirements.txt
    streamlit run app.py

Data source:
    Place `MarketLink_Exam_Data.xlsx` in the same folder as this file.
    If it is missing, upload it from the sidebar.
"""

import io
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


# ---------------------------------------------------------------------------
# PAGE CONFIG
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="MarketLink — Buyer Recommendation",
    page_icon="🍅",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ---------------------------------------------------------------------------
# CONSTANTS
# ---------------------------------------------------------------------------
DEFAULT_FILES = [
    "MarketLink_Exam_Data.xlsx",
    "MarketLink_Exam_Data.xls",
    "MarketLink_Exam_Data.csv",
    "data.xlsx",
    "data.csv",
]

FLAG_BG = {"GREEN": "#e8f5e9", "AMBER": "#fff8e1", "RED": "#ffebee"}
FLAG_FG = {"GREEN": "#1b5e20", "AMBER": "#e65100", "RED": "#b71c1c"}
FLAG_EMOJI = {"GREEN": "🟢", "AMBER": "🟡", "RED": "🔴"}
FLAG_COLOR_HEX = {"GREEN": "#2e7d32", "AMBER": "#f9a825", "RED": "#c62828"}


# ---------------------------------------------------------------------------
# DATA LOADING
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def read_excel_bytes(b: bytes) -> pd.DataFrame:
    try:
        df = pd.read_excel(io.BytesIO(b), sheet_name="Data", header=4)
        if "record_id" not in df.columns:
            raise ValueError
    except Exception:
        raw = pd.read_excel(io.BytesIO(b), sheet_name="Data", header=None)
        header_row = None
        for i in range(min(15, len(raw))):
            if "record_id" in raw.iloc[i].astype(str).values:
                header_row = i
                break
        if header_row is None:
            raise ValueError("Could not find a header row with 'record_id'.")
        df = pd.read_excel(io.BytesIO(b), sheet_name="Data", header=header_row)
    return df.dropna(subset=["record_id"]).copy()


@st.cache_data(show_spinner=False)
def read_csv_bytes(b: bytes) -> pd.DataFrame:
    return pd.read_csv(io.BytesIO(b))


def try_load_default():
    for name in DEFAULT_FILES:
        p = Path(name)
        if p.exists():
            data = p.read_bytes()
            df = read_csv_bytes(data) if p.suffix.lower() == ".csv" else read_excel_bytes(data)
            return df, p.name
    return None, None


def prepare(df: pd.DataFrame) -> pd.DataFrame:
    """Add derived fields, matching the analysis notebook exactly."""
    df = df.copy()
    for col in ["offered_kg", "delivered_kg", "accepted_kg",
                "price_per_accepted_kg_ugx", "transport_cost_ugx",
                "payment_delay_days"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df["week_num"] = df["week"].astype(str).str.extract(r"(\d+)").astype(int)
    df["rejected_kg"] = df["delivered_kg"] - df["accepted_kg"]
    df["acceptance_pct"] = df["accepted_kg"] / df["delivered_kg"] * 100
    df["transaction_value_ugx"] = df["accepted_kg"] * df["price_per_accepted_kg_ugx"]
    df["return_after_transport_ugx"] = df["transaction_value_ugx"] - df["transport_cost_ugx"]
    positive = df["transaction_value_ugx"].where(df["transaction_value_ugx"] > 0)
    df["transport_share_pct"] = df["transport_cost_ugx"] / positive * 100
    df["paid_on_time"] = df["payment_delay_days"] == 0
    df["return_per_delivered_kg"] = df["return_after_transport_ugx"] / df["delivered_kg"]
    return df


# ---------------------------------------------------------------------------
# CARD LOGIC
# ---------------------------------------------------------------------------
def buyer_stats(df: pd.DataFrame, segment: str) -> pd.DataFrame:
    sub = df[df["lot_segment"] == segment]
    return sub.groupby("buyer_id").agg(
        deliveries=("record_id", "count"),
        farmers=("farmer_id", "nunique"),
        avg_acceptance_pct=("acceptance_pct", "mean"),
        avg_price_ugx=("price_per_accepted_kg_ugx", "mean"),
        median_transport_ugx=("transport_cost_ugx", "median"),
        avg_transport_ugx=("transport_cost_ugx", "mean"),
        avg_return_after_transport_ugx=("return_after_transport_ugx", "mean"),
        avg_return_per_delivered_kg=("return_per_delivered_kg", "mean"),
        avg_delay_days=("payment_delay_days", "mean"),
        median_delay_days=("payment_delay_days", "median"),
        max_delay_days=("payment_delay_days", "max"),
        on_time_count=("paid_on_time", "sum"),
        on_time_pct=("paid_on_time", lambda x: x.mean() * 100),
    ).reset_index()


def flag_acceptance(pct: float) -> str:
    if pct >= 95: return "GREEN"
    if pct >= 90: return "AMBER"
    return "RED"


def flag_delay(on_time_pct: float) -> str:
    if on_time_pct >= 50: return "GREEN"
    if on_time_pct >= 25: return "AMBER"
    return "RED"


def build_card(df, segment, offered_kg, transport_ugx, price_overrides=None):
    stats = buyer_stats(df, segment).copy()
    stats["price_used_ugx"] = stats["avg_price_ugx"]
    if price_overrides:
        for buyer, p in price_overrides.items():
            m = stats["buyer_id"] == buyer
            if m.any() and p and p > 0:
                stats.loc[m, "price_used_ugx"] = float(p)

    stats["expected_accepted_kg"] = offered_kg * (stats["avg_acceptance_pct"] / 100)
    stats["expected_gross_ugx"]   = stats["expected_accepted_kg"] * stats["price_used_ugx"]
    stats["transport_ugx"]        = float(transport_ugx)
    stats["expected_net_ugx"]     = stats["expected_gross_ugx"] - stats["transport_ugx"]
    stats["acceptance_flag"]      = stats["avg_acceptance_pct"].apply(flag_acceptance)
    stats["delay_flag"]           = stats["on_time_pct"].apply(flag_delay)

    stats = stats.sort_values("expected_net_ugx", ascending=False).reset_index(drop=True)
    stats.insert(0, "rank", range(1, len(stats) + 1))
    return stats


def pick_recommendation(card: pd.DataFrame):
    """Top by expected net, plus the best buyer with no RED flags."""
    top = card.iloc[0]
    safe_pool = card[(card["acceptance_flag"] != "RED") & (card["delay_flag"] != "RED")]
    safe = safe_pool.iloc[0] if not safe_pool.empty else None
    return top, safe


# ---------------------------------------------------------------------------
# UI HELPERS
# ---------------------------------------------------------------------------
def flag_pill(label: str, flag: str) -> str:
    return (
        f'<span style="background:{FLAG_BG[flag]};color:{FLAG_FG[flag]};'
        f'padding:3px 10px;border-radius:12px;font-size:0.82em;'
        f'font-weight:600;white-space:nowrap;">'
        f'{FLAG_EMOJI[flag]} {label}</span>'
    )


def kpi_block(label: str, value: str, sub: str = ""):
    st.markdown(
        f'<div style="background:#f8f9fa;border-left:4px solid #2e7d32;'
        f'padding:10px 14px;border-radius:6px;margin-bottom:6px;">'
        f'<div style="color:#555;font-size:0.78em;text-transform:uppercase;'
        f'letter-spacing:0.5px;">{label}</div>'
        f'<div style="font-size:1.4em;font-weight:700;color:#1b5e20;">{value}</div>'
        f'<div style="color:#666;font-size:0.85em;">{sub}</div></div>',
        unsafe_allow_html=True,
    )


def format_ugx(x):
    return f"UGX {x:,.0f}"


# ---------------------------------------------------------------------------
# SIDEBAR — DATA + INPUTS
# ---------------------------------------------------------------------------
with st.sidebar:
    st.title("🍅 MarketLink")
    st.caption("Buyer recommendation for tomato grade A farmers")

    default_df, default_name = try_load_default()

    if default_df is not None:
        st.success(f"📁 Data: {default_name}")
        uploaded = st.file_uploader(
            "Replace workbook (optional)",
            type=["xlsx", "xls", "csv"],
            key="upload",
        )
        df_raw = (
            (read_csv_bytes if uploaded.name.lower().endswith(".csv") else read_excel_bytes)(uploaded.read())
            if uploaded is not None else default_df
        )
    else:
        st.warning("No workbook found in the app folder.")
        uploaded = st.file_uploader(
            "Upload MarketLink_Exam_Data.xlsx or .csv",
            type=["xlsx", "xls", "csv"],
        )
        if uploaded is None:
            st.info("👈 Upload the exam workbook to start.")
            st.stop()
        df_raw = (
            read_csv_bytes(uploaded.read()) if uploaded.name.lower().endswith(".csv")
            else read_excel_bytes(uploaded.read())
        )

    df = prepare(df_raw)

    st.divider()
    st.markdown("### Your lot")
    segment = st.radio("Lot segment", ["SmallLot", "LargerLot"], horizontal=True)
    default_kg = 120.0 if segment == "SmallLot" else 250.0
    offered_kg = st.number_input("Offered quantity (kg)", min_value=1.0,
                                 value=default_kg, step=5.0)

    default_transport = float(df[df["lot_segment"] == segment]["transport_cost_ugx"].median())
    transport_ugx = st.number_input("Transport cost (UGX)", min_value=0.0,
                                    value=default_transport, step=1000.0)
    st.caption(f"Median transport for {segment} in history: {format_ugx(default_transport)}")

    with st.expander("Custom quotes (optional)"):
        st.caption("Override historical average price with your own quote per buyer.")
        overrides = {}
        for b in ["B1", "B2", "B3"]:
            v = st.number_input(f"{b} quote (UGX / accepted kg)",
                                min_value=0.0, value=0.0, step=50.0, key=f"p_{b}")
            if v > 0:
                overrides[b] = v

    st.divider()
    st.caption(
        f"📊 {len(df)} deliveries · {df['farmer_id'].nunique()} farmers · "
        f"{df['buyer_id'].nunique()} buyers · {df['week_num'].nunique()} weeks"
    )


# ---------------------------------------------------------------------------
# MAIN HEADER
# ---------------------------------------------------------------------------
st.markdown(
    '<h1 style="margin-bottom:0;">MarketLink <span style="color:#2e7d32;">Buyer Recommendation</span></h1>',
    unsafe_allow_html=True,
)
st.markdown(
    '<p style="color:#555;margin-top:0;">Compare tomato buyers on expected net after transport, '
    'acceptance risk, and payment reliability.</p>',
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# TABS
# ---------------------------------------------------------------------------
tab_card, tab_trace, tab_insights, tab_method = st.tabs(
    ["🃏 Recommendation Card", "🔍 Trace Scenarios (ML001 / ML005)",
     "📊 Data Insights", "ℹ️ Methodology & Caveats"]
)


# ===========================================================================
# TAB 1 — RECOMMENDATION CARD
# ===========================================================================
with tab_card:
    card = build_card(
        df, segment, offered_kg, transport_ugx,
        price_overrides=overrides if overrides else None,
    )
    top, safe = pick_recommendation(card)

    # --- Card header ---
    st.markdown(
        f'<div style="background:linear-gradient(90deg,#1b5e20,#2e7d32);'
        f'color:white;padding:14px 20px;border-radius:10px;margin-bottom:14px;">'
        f'<b>Recommendation card</b> · {segment} · {offered_kg:g} kg · '
        f'Transport {format_ugx(transport_ugx)}'
        f'</div>',
        unsafe_allow_html=True,
    )

    # --- Top KPI blocks ---
    c1, c2, c3 = st.columns(3)
    with c1:
        kpi_block(
            "Top pick (highest expected net)",
            top["buyer_id"],
            f"{format_ugx(top['expected_net_ugx'])} expected net",
        )
    with c2:
        kpi_block(
            "Expected accepted kg",
            f"{top['expected_accepted_kg']:.1f} kg",
            f"avg acceptance {top['avg_acceptance_pct']:.1f}% "
            f"({top['deliveries']} deliveries)",
        )
    with c3:
        kpi_block(
            "Expected gross value",
            format_ugx(top["expected_gross_ugx"]),
            f"avg price {format_ugx(top['price_used_ugx'])}/kg "
            f"{'(custom)' if overrides and top['buyer_id'] in overrides else '(historical avg)'}",
        )

    # --- Ranked table ---
    st.markdown("#### Ranked buyers")
    display = card[[
        "rank", "buyer_id", "expected_accepted_kg", "expected_gross_ugx",
        "transport_ugx", "expected_net_ugx",
        "avg_acceptance_pct", "acceptance_flag",
        "on_time_pct", "delay_flag", "deliveries",
    ]].copy()
    display.columns = [
        "Rank", "Buyer", "Expected accepted (kg)", "Expected gross (UGX)",
        "Transport (UGX)", "Expected net (UGX)",
        "Avg acceptance %", "Acceptance", "On-time paid %", "Payment", "Records",
    ]
    display["Expected accepted (kg)"] = display["Expected accepted (kg)"].round(1)
    display["Avg acceptance %"] = display["Avg acceptance %"].round(1)
    display["On-time paid %"] = display["On-time paid %"].round(1)

    st.dataframe(
        display.style.format({
            "Expected gross (UGX)": "{:,.0f}",
            "Transport (UGX)": "{:,.0f}",
            "Expected net (UGX)": "{:,.0f}",
        }),
        use_container_width=True, hide_index=True,
    )

    # --- Recommendation narrative ---
    st.markdown("#### Recommendation")
    rec_html = [
        f'<div style="border:2px solid #2e7d32;border-radius:10px;'
        f'padding:16px 20px;background:#f1f8e9;">',
        f'<div style="font-size:1.15em;font-weight:700;color:#1b5e20;'
        f'margin-bottom:6px;">→ Offer to {top["buyer_id"]}</div>',
        f'<div style="margin:4px 0;">Expected net after transport: '
        f'<b>{format_ugx(top["expected_net_ugx"])}</b></div>',
        f'<div style="margin:4px 0;">Acceptance {flag_pill(top["acceptance_flag"], top["acceptance_flag"])} '
        f'&nbsp; Payment {flag_pill(top["delay_flag"], top["delay_flag"])}</div>',
    ]

    # Warnings
    warnings = []
    if top["acceptance_flag"] == "RED":
        warnings.append(
            f"Top pick has a <b>RED acceptance flag</b> "
            f"(avg {top['avg_acceptance_pct']:.1f}% accepted over "
            f"{top['deliveries']} records). Confirm acceptance terms in writing."
        )
    if top["delay_flag"] == "RED":
        warnings.append(
            f"Top pick has a <b>RED payment-delay flag</b> "
            f"(paid on time in {top['on_time_count']:.0f}/{top['deliveries']} records). "
            f"Agree a payment date before dispatch."
        )
    for w in warnings:
        rec_html.append(
            f'<div style="margin:8px 0;padding:8px 10px;background:#fff3e0;'
            f'border-left:3px solid #e65100;border-radius:4px;">⚠️ {w}</div>'
        )

    # Safe alternative
    if safe is not None and safe["buyer_id"] != top["buyer_id"]:
        rec_html.append(
            f'<div style="margin:8px 0;padding:8px 10px;background:#e3f2fd;'
            f'border-left:3px solid #1565c0;border-radius:4px;">'
            f'🛟 <b>Lower-risk alternative:</b> {safe["buyer_id"]} — '
            f'{format_ugx(safe["expected_net_ugx"])} expected net, '
            f'{safe["acceptance_flag"]}/{safe["delay_flag"]} flags.</div>'
        )

    rec_html.append(
        f'<div style="margin-top:10px;font-size:0.9em;color:#37474f;">'
        f'<b>Action:</b> Confirm a live quote and acceptance terms with '
        f'{top["buyer_id"]}, agree the payment date, then dispatch. '
        f'If the terms are unavailable, use the next best buyer in the table.'
        f'</div>'
        f'<div style="margin-top:8px;font-size:0.8em;color:#666;">'
        f'Caveat: based on 12-week fictional historical averages. '
        f'Not a causal claim — verify with a live quote before acting.'
        f'</div></div>'
    )
    st.markdown("".join(rec_html), unsafe_allow_html=True)

    # --- Chart ---
    st.markdown("#### Expected net per buyer")
    fig = go.Figure()
    for _, r in card.iterrows():
        fig.add_trace(go.Bar(
            x=[r["buyer_id"]],
            y=[r["expected_net_ugx"]],
            name=r["buyer_id"],
            marker_color=FLAG_COLOR_HEX[r["delay_flag"]],
            text=[format_ugx(r["expected_net_ugx"])],
            textposition="outside",
            hovertemplate=(
                f"<b>{r['buyer_id']}</b><br>"
                f"Expected net: {format_ugx(r['expected_net_ugx'])}<br>"
                f"Acceptance flag: {r['acceptance_flag']} ({r['avg_acceptance_pct']:.1f}%)<br>"
                f"Payment flag: {r['delay_flag']} (on time {r['on_time_pct']:.1f}%)<br>"
                f"Historical records: {r['deliveries']}<extra></extra>"
            ),
        ))
    fig.update_layout(
        showlegend=False, height=340,
        margin=dict(l=10, r=10, t=30, b=10),
        yaxis_title="Expected net after transport (UGX)",
        xaxis_title="Buyer",
    )
    st.plotly_chart(fig, use_container_width=True)
    st.caption("Bar colour = payment-delay flag: 🟢 GREEN · 🟡 AMBER · 🔴 RED")

    # --- Decision rule explainer ---
    with st.expander("How this card is calculated"):
        st.markdown(
            """
**Inputs.** Lot segment, offered kilograms, transport cost (and optional custom quotes).

**Decision rule (step by step).**

1. Look up the historical statistics for each buyer *in the same segment*:
   average acceptance %, average price per accepted kg, on-time payment %, number of records.
2. **Expected accepted kg** = offered kg × average acceptance %.
3. **Expected gross UGX** = expected accepted kg × average price.
   *If a custom quote is supplied, that value is used instead of the historical average.*
4. **Expected net after transport** = expected gross UGX − transport cost.
5. Rank buyers by expected net.
6. Attach two flags alongside the ranking:
   - **Acceptance flag** — 🟢 ≥ 95 %, 🟡 ≥ 90 %, 🔴 below 90 %.
   - **Payment-delay flag** — 🟢 paid on time ≥ 50 %, 🟡 ≥ 25 %, 🔴 below 25 %.

**Action supported.** One decision: *which buyer to approach for this lot.*
The card tells the farmer to confirm a live quote before dispatch and to
agree a payment date. It does **not** promise an outcome.

**Why show flags next to the ranking.** The top-net buyer often has the
weakest acceptance or payment record. A farmer can see the trade-off
explicitly rather than inferring it from a single number.
            """
        )


# ===========================================================================
# TAB 2 — TRACE SCENARIOS
# ===========================================================================
with tab_trace:
    st.markdown(
        "Two contrasting records traced through the card logic. "
        "Each trace shows what the card would have recommended for that lot "
        "profile, compared with the buyer that was actually used."
    )

    def trace_scenario(record_id: str):
        r = df[df["record_id"] == record_id].iloc[0]
        seg = r["lot_segment"]
        kg = float(r["offered_kg"])
        tr = float(r["transport_cost_ugx"])
        card = build_card(df, seg, kg, tr)
        top, safe = pick_recommendation(card)
        actual_net = r["return_after_transport_ugx"]
        card_top_net = top["expected_net_ugx"]
        return r, card, top, safe, actual_net, card_top_net

    col1, col2 = st.columns(2)

    # ----- ML001 -----
    with col1:
        st.markdown("### 🅰️ ML001 — SmallLot, 100 kg")
        r, card, top, safe, actual_net, card_top_net = trace_scenario("ML001")

        st.markdown("**Observed record**")
        obs = pd.DataFrame([{
            "Farmer": r["farmer_id"], "Segment": r["lot_segment"],
            "Week": r["week"], "Buyer": r["buyer_id"],
            "Offered": f"{r['offered_kg']:.0f} kg",
            "Delivered": f"{r['delivered_kg']:.0f} kg",
            "Accepted": f"{r['accepted_kg']:.0f} kg",
            "Price": format_ugx(r["price_per_accepted_kg_ugx"]) + "/kg",
            "Transport": format_ugx(r["transport_cost_ugx"]),
            "Delay": f"{r['payment_delay_days']:.0f} days",
        }])
        st.dataframe(obs, hide_index=True, use_container_width=True)

        st.markdown("**Card would have recommended**")
        card_disp = card[[
            "rank", "buyer_id", "expected_net_ugx",
            "acceptance_flag", "delay_flag",
        ]].copy()
        card_disp.columns = ["Rank", "Buyer", "Expected net", "Acceptance", "Payment"]
        st.dataframe(
            card_disp.style.format({"Expected net": "UGX {:,.0f}"}),
            hide_index=True, use_container_width=True,
        )

        delta = card_top_net - actual_net
        st.markdown(
            f'<div style="background:#fff8e1;border-left:3px solid #f9a825;'
            f'padding:10px 12px;border-radius:4px;margin-top:8px;">'
            f'<b>Takeaway.</b> The card would have recommended '
            f'<b>{top["buyer_id"]}</b> ({format_ugx(card_top_net)}), '
            f'versus the actual choice <b>{r["buyer_id"]}</b> '
            f'({format_ugx(actual_net)} observed). '
            f'Top pick carries {top["acceptance_flag"]}/{top["delay_flag"]} flags — '
            f'so the card would have shown a higher expected net '
            f'<i>and</i> a visible delay warning. '
            f'A lower-risk alternative was <b>{safe["buyer_id"] if safe is not None else "—"}</b>.'
            f'</div>',
            unsafe_allow_html=True,
        )

    # ----- ML005 -----
    with col2:
        st.markdown("### 🅱️ ML005 — LargerLot, 250 kg")
        r5, card5, top5, safe5, actual_net5, card_top_net5 = trace_scenario("ML005")

        st.markdown("**Observed record**")
        obs5 = pd.DataFrame([{
            "Farmer": r5["farmer_id"], "Segment": r5["lot_segment"],
            "Week": r5["week"], "Buyer": r5["buyer_id"],
            "Offered": f"{r5['offered_kg']:.0f} kg",
            "Delivered": f"{r5['delivered_kg']:.0f} kg",
            "Accepted": f"{r5['accepted_kg']:.0f} kg",
            "Price": format_ugx(r5["price_per_accepted_kg_ugx"]) + "/kg",
            "Transport": format_ugx(r5["transport_cost_ugx"]),
            "Delay": f"{r5['payment_delay_days']:.0f} days",
        }])
        st.dataframe(obs5, hide_index=True, use_container_width=True)

        st.markdown("**Card would have recommended**")
        card5_disp = card5[[
            "rank", "buyer_id", "expected_net_ugx",
            "acceptance_flag", "delay_flag",
        ]].copy()
        card5_disp.columns = ["Rank", "Buyer", "Expected net", "Acceptance", "Payment"]
        st.dataframe(
            card5_disp.style.format({"Expected net": "UGX {:,.0f}"}),
            hide_index=True, use_container_width=True,
        )

        st.markdown(
            f'<div style="background:#e3f2fd;border-left:3px solid #1565c0;'
            f'padding:10px 12px;border-radius:4px;margin-top:8px;">'
            f'<b>Takeaway.</b> The card confirms the actual choice '
            f'<b>{r5["buyer_id"]}</b> as top net ({format_ugx(card_top_net5)} expected '
            f'vs {format_ugx(actual_net5)} observed), <i>but</i> flags '
            f'<b>{top5["delay_flag"]}</b> on payment — matching the observed '
            f'<b>{r5["payment_delay_days"]:.0f}-day</b> delay. '
            f'The card would have surfaced the delay risk before dispatch.'
            f'</div>',
            unsafe_allow_html=True,
        )

    st.divider()
    st.markdown(
        """
**Why these two records are contrasting.**

- **ML001** shows the card *changing* the recommendation: the historical
  buyer was **B1**, but the card's expected-net ranking puts **B2** first
  (with a RED payment flag), and **B3** as the lowest-risk pick. The farmer
  sees both the upside and the risk.
- **ML005** shows the card *confirming* the historical choice (**B2**)
  while surfacing the RED payment-delay flag — the same 10-day delay the
  record actually experienced.

Together they show that the card is not a blind "pick the highest net"
tool. It exposes the trade-offs behind that number.
        """
    )


# ===========================================================================
# TAB 3 — DATA INSIGHTS
# ===========================================================================
with tab_insights:
    st.markdown("### Data coverage and checks")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Deliveries", f"{len(df)}")
    c2.metric("Farmers", f"{df['farmer_id'].nunique()}")
    c3.metric("Buyers", f"{df['buyer_id'].nunique()}")
    c4.metric("Weeks", f"{df['week_num'].nunique()}")

    checks = pd.DataFrame([
        ("Unique record IDs", int(df["record_id"].nunique()), "180 expected"),
        ("Missing values (any column)", int(df.isna().sum().sum()), "0 expected"),
        ("Duplicate record IDs", int(df["record_id"].duplicated().sum()), "0 expected"),
        ("Delivered kg ≤ 0", int((df["delivered_kg"] <= 0).sum()), "0 expected"),
        ("Accepted > delivered", int((df["accepted_kg"] > df["delivered_kg"]).sum()), "0 expected"),
        ("Crop grades", ", ".join(df["crop_grade"].unique().tolist()), "Tomato grade A only"),
        ("Lot segments", ", ".join(sorted(df["lot_segment"].unique().tolist())), "SmallLot, LargerLot"),
        ("Records per farmer", f"{df.groupby('farmer_id').size().min()}–{df.groupby('farmer_id').size().max()}", "6 per farmer"),
    ], columns=["Check", "Value", "Expected"])
    st.dataframe(checks, hide_index=True, use_container_width=True)

    st.divider()
    st.markdown("### Segment summary")

    seg_summary = df.groupby("lot_segment").agg(
        deliveries=("record_id", "count"),
        farmers=("farmer_id", "nunique"),
        avg_delivered_kg=("delivered_kg", "mean"),
        avg_acceptance_pct=("acceptance_pct", "mean"),
        avg_transport_ugx=("transport_cost_ugx", "mean"),
        avg_transport_share_pct=("transport_share_pct", "mean"),
        avg_return_after_transport_ugx=("return_after_transport_ugx", "mean"),
    ).round(2)
    st.dataframe(seg_summary, use_container_width=True)

    st.divider()
    st.markdown("### Buyer summary within each segment")

    seg_pick = st.radio("Segment", ["SmallLot", "LargerLot"],
                        horizontal=True, key="insight_seg")
    buyer_tbl = buyer_stats(df, seg_pick)[[
        "buyer_id", "deliveries", "farmers",
        "avg_acceptance_pct", "avg_price_ugx", "avg_transport_ugx",
        "avg_return_after_transport_ugx", "avg_return_per_delivered_kg",
        "avg_delay_days", "on_time_pct", "on_time_count",
    ]].round(2)
    buyer_tbl.columns = [
        "Buyer", "Deliveries", "Farmers",
        "Avg acceptance %", "Avg price (UGX/kg)", "Avg transport (UGX)",
        "Avg return after transport (UGX)", "Return / delivered kg",
        "Avg delay (days)", "On-time %", "On-time count",
    ]
    st.dataframe(buyer_tbl, hide_index=True, use_container_width=True)

    st.divider()
    st.markdown("### Finding 1 — Transport takes a larger share of SmallLot sale value")

    fig1 = px.bar(
        seg_summary.reset_index(),
        x="lot_segment", y="avg_transport_share_pct",
        color="lot_segment",
        text="avg_transport_share_pct",
        labels={"lot_segment": "Segment", "avg_transport_share_pct": "Avg transport % of sale value"},
        color_discrete_map={"SmallLot": "#2e7d32", "LargerLot": "#66bb6a"},
    )
    fig1.update_traces(texttemplate="%{text:.2f}%", textposition="outside")
    fig1.update_layout(showlegend=False, height=320, margin=dict(t=30, b=10))
    st.plotly_chart(fig1, use_container_width=True)

    f1 = seg_summary.loc["SmallLot", "avg_transport_share_pct"] - seg_summary.loc["LargerLot", "avg_transport_share_pct"]
    st.caption(
        f"SmallLot: {seg_summary.loc['SmallLot','avg_transport_share_pct']:.2f}% · "
        f"LargerLot: {seg_summary.loc['LargerLot','avg_transport_share_pct']:.2f}% · "
        f"Difference: {f1:.2f} percentage points. Denominator: 90 deliveries per segment."
    )

    st.markdown("### Finding 2 — The highest price and highest return come from different buyers")
    b2 = buyer_stats(df, "SmallLot").copy()
    fig2 = go.Figure()
    fig2.add_trace(go.Bar(
        x=b2["buyer_id"], y=b2["avg_price_ugx"], name="Avg price (UGX/kg)",
        marker_color="#1565c0", yaxis="y1",
        text=b2["avg_price_ugx"].round(0), textposition="outside",
    ))
    fig2.add_trace(go.Bar(
        x=b2["buyer_id"], y=b2["avg_return_after_transport_ugx"],
        name="Avg return after transport (UGX)",
        marker_color="#2e7d32", yaxis="y2",
        text=b2["avg_return_after_transport_ugx"].round(0), textposition="outside",
    ))
    fig2.update_layout(
        barmode="group", height=360,
        yaxis=dict(title="Avg price (UGX/kg)", side="left"),
        yaxis2=dict(title="Avg return (UGX)", overlaying="y", side="right"),
        legend=dict(orientation="h", y=1.1),
        margin=dict(t=40, b=10),
    )
    st.plotly_chart(fig2, use_container_width=True)
    st.caption(
        "SmallLot: B2 has the highest average price (UGX 2,722/kg), "
        "while B3 has the highest average return after transport "
        "(UGX 269,453/delivery). Denominator: 30 deliveries per buyer."
    )

    st.markdown("### Finding 3 — The highest-return buyer has a weaker on-time record")
    fig3 = px.bar(
        b2, x="buyer_id", y="on_time_pct", color="buyer_id",
        text="on_time_pct",
        labels={"buyer_id": "Buyer", "on_time_pct": "On-time payment %"},
        color_discrete_map={"B1": "#2e7d32", "B2": "#c62828", "B3": "#f9a825"},
    )
    fig3.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
    fig3.update_layout(showlegend=False, height=320, margin=dict(t=30, b=10))
    st.plotly_chart(fig3, use_container_width=True)
    st.caption(
        "SmallLot: B1 paid by the agreed due date in 14 of 30 deliveries "
        "(46.67%), versus 10 of 30 for B3 (33.33%) and 3 of 30 for B2 "
        "(10.00%). Denominator: 30 deliveries per buyer."
    )

    st.divider()
    st.markdown("### Limits of the evidence")
    st.info(
        "**Population.** 180 completed deliveries from 30 farmers across 12 weeks, "
        "for one crop and one grade. Buyers, farmers, and weeks differ, so "
        "comparisons do not prove that a buyer *causes* a better outcome.\n\n"
        "**What is missing.** Production, labour, storage, financing, and the "
        "value of payment delay are not supplied. Return after transport is "
        "not net profit.\n\n"
        "**What the records cannot show.** The dataset describes an existing "
        "business activity, not results from the proposed product. Demand "
        "and causal impact have not been tested."
    )


# ===========================================================================
# TAB 4 — METHODOLOGY
# ===========================================================================
with tab_method:
    st.markdown("### Decision rule (product logic)")
    st.markdown(
        """
1. **Inputs.** Lot segment, offered kilograms, transport cost, and (optionally)
   current quotes per buyer.
2. **Expected accepted kg** = offered kg × average acceptance % (same segment, same buyer).
3. **Expected gross UGX** = expected accepted kg × price used
   (historical average, or a custom quote if supplied).
4. **Expected net after transport** = expected gross UGX − transport cost.
5. **Ranking.** Buyers sorted by expected net descending.
6. **Flags.** Two traffic-light flags appear next to every buyer:
   - **Acceptance flag** — 🟢 ≥ 95 %, 🟡 ≥ 90 %, 🔴 below 90 %.
   - **Payment-delay flag** — 🟢 on-time ≥ 50 %, 🟡 ≥ 25 %, 🔴 below 25 %.
7. **Recommendation.**
   - **Top pick** = buyer with the highest expected net.
   - **Lower-risk alternative** = buyer with the highest expected net whose
     flags are neither RED.

**Action supported.** The farmer can see, in one card, which buyer leaves
the most after transport and what risk comes with that recommendation.
        """
    )

    st.markdown("### Formulas (all in the analysis notebook)")
    st.markdown(
        r"""
$$
\text{Sale value (UGX)} = \text{Accepted kg} \times \text{Price per accepted kg}
$$

$$
\text{Return after transport (UGX)} = \text{Sale value} - \text{Transport cost}
$$

$$
\text{Transport share (\%)} = \frac{\text{Transport cost}}{\text{Sale value}} \times 100
$$

$$
\text{On-time \%} = \frac{\text{Deliveries paid by the due date}}{\text{Total deliveries for that buyer}} \times 100
$$
        """
    )

    st.markdown("### Caveats to state in the report and defence")
    st.warning(
        "1. **Historical averages are not future quotes.** Replace them with "
        "live quotes before a real dispatch.\n\n"
        "2. **Comparison, not causation.** A buyer with a better historical "
        "record is not proven to cause a better future outcome.\n\n"
        "3. **Return after transport is not profit.** Production, labour, "
        "storage, financing, and delay cost are excluded.\n\n"
        "4. **One grade, one crop, twelve weeks.** No evidence for other "
        "grades, crops, or seasons.\n\n"
        "5. **Fictional records.** All data, costs, and research notes are "
        "fictional and do not prove demand."
    )

    st.markdown("### Data provenance and source notes")
    st.markdown(
        """
- **Workbook:** `MarketLink_Exam_Data.xlsx` — Data, Dictionary, Case Notes tabs.
- **Source records:** kept unchanged in the Data tab; derived fields are
  computed in memory only.
- **Research notes cited:** ML-I1 (SmallLot farmer, prefers a short message),
  ML-I2 (LargerLot farmer, wants acceptance and payment timing), ML-I3
  (cooperative manager, possible payer).
- **Cost assumptions (supplied):** UGX 180,000/month fixed operating cost,
  UGX 4,000/month servicing per account, UGX 10,000 one-off onboarding per
  account, UGX 300,000 total pilot acquisition budget.
        """
    )


# ---------------------------------------------------------------------------
# FOOTER
# ---------------------------------------------------------------------------
st.divider()
st.caption(
    "MarketLink is an illustrative data product for ENT3152. "
    "All data, quotes, and research notes are fictional. "
    "Verify with live quotes and acceptance terms before dispatch."
)