"""
MarketLink — SmallLot Buyer Recommendation Card
===============================================

User-friendly Streamlit app aligned with Group 3 Report (ENT3152, Advent 2026):
- Priority customer: SmallLot Tomato Grade-A farmers (ML-I1)
- Core output: Three-line SMS/WhatsApp message ("past sales, not a promise")
- Interactive Lot Estimator: Estimates net take-home for a planned delivery (e.g., 120 kg)
- Guardrails: Excludes buyers with missing or expired live quotes

Run locally:
    streamlit run main.py
"""

import io
from pathlib import Path

import pandas as pd
import streamlit as st


# ---------------------------------------------------------------------------
# PAGE CONFIG & CUSTOM CSS
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="MarketLink · Buyer Card",
    page_icon="🍅",
    layout="centered",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    /* Clean background & typography */
    .block-container {
        padding-top: 2rem;
        padding-bottom: 3rem;
        max-width: 780px;
    }
    /* Hero Banner */
    .hero-banner {
        background: linear-gradient(135deg, #1b5e20 0%, #2e7d32 60%, #43a047 100%);
        color: white;
        padding: 1.4rem 1.6rem;
        border-radius: 14px;
        margin-bottom: 1.25rem;
        box-shadow: 0 4px 14px rgba(27, 94, 32, 0.18);
    }
    .hero-banner h1 {
        margin: 0;
        font-size: 1.65rem;
        font-weight: 700;
        letter-spacing: -0.3px;
    }
    .hero-banner p {
        margin: 0.35rem 0 0 0;
        font-size: 0.95rem;
        opacity: 0.92;
    }
    /* Mobile SMS / WhatsApp Frame */
    .phone-frame {
        background: #ece5dd;
        border-radius: 18px;
        padding: 14px;
        border: 1px solid #d5cec4;
        box-shadow: 0 6px 18px rgba(0,0,0,0.06);
        margin-bottom: 1rem;
    }
    .phone-header {
        background: #075e54;
        color: white;
        padding: 10px 14px;
        border-radius: 12px 12px 0 0;
        font-size: 0.9rem;
        font-weight: 600;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }
    .sms-bubble {
        background: #ffffff;
        color: #1f2937;
        padding: 16px 18px;
        border-radius: 0 0 12px 12px;
        font-size: 0.98rem;
        line-height: 1.65;
        white-space: pre-wrap;
        box-shadow: 0 1px 2px rgba(0,0,0,0.08);
    }
    .sms-meta {
        text-align: right;
        font-size: 0.75rem;
        color: #6b7280;
        margin-top: 8px;
    }
    /* Buyer Comparison Cards */
    .buyer-card {
        background: #ffffff;
        border: 1px solid #e5e7eb;
        border-radius: 12px;
        padding: 14px 16px;
        margin-bottom: 10px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    }
    .buyer-card.best {
        border: 2px solid #2e7d32;
        background: #f6fbf6;
    }
    .buyer-card.steady {
        border: 2px solid #1565c0;
        background: #f4f8fd;
    }
    .badge-green {
        background: #dcfce7;
        color: #166534;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 700;
    }
    .badge-blue {
        background: #dbeafe;
        color: #1e40af;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 700;
    }
    .badge-amber {
        background: #fef3c7;
        color: #92400e;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 600;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# CONSTANTS & DATA LOADING
# ---------------------------------------------------------------------------
DEFAULT_FILES = [
    "MarketLink_Exam_Data.xlsx",
    "MarketLink_Exam_Data.xls",
    "MarketLink_Exam_Data.csv",
    "data.xlsx",
    "data.csv",
]
BUYERS = ["B1", "B2", "B3"]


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
    df = df.copy()
    num_cols = [
        "offered_kg",
        "delivered_kg",
        "accepted_kg",
        "price_per_accepted_kg_ugx",
        "transport_cost_ugx",
        "payment_delay_days",
    ]
    for col in num_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    df["week_num"] = df["week"].astype(str).str.extract(r"(\d+)").astype(int)
    df["rejected_kg"] = df["delivered_kg"] - df["accepted_kg"]
    df["acceptance_pct"] = (df["accepted_kg"] / df["delivered_kg"]) * 100
    df["transaction_value_ugx"] = df["accepted_kg"] * df["price_per_accepted_kg_ugx"]
    df["return_after_transport_ugx"] = df["transaction_value_ugx"] - df["transport_cost_ugx"]
    df["net_per_delivered_kg"] = df["return_after_transport_ugx"] / df["delivered_kg"]
    df["paid_on_time"] = df["payment_delay_days"] == 0
    return df


# ---------------------------------------------------------------------------
# DECISION RULE (REPORT SECTION 4.2)
# ---------------------------------------------------------------------------
def evaluate_buyers(df: pd.DataFrame, quote_valid_map: dict) -> tuple[pd.DataFrame, str]:
    """
    SmallLot, Tomato grade A only:
    1. Unweighted mean net per delivered kg = (accepted * price - transport) / delivered.
    2. Tag 'Best past net' on highest mean net per delivered kg.
    3. Compute mean acceptance % and mean delay days.
    4. Tag 'Steadier cash' on lowest mean delay among buyers with mean acceptance >= 90%.
    5. Exclude any buyer whose live quote is missing or expired.
    """
    sub = df[
        (df["lot_segment"] == "SmallLot") & (df["crop_grade"] == "Tomato grade A")
    ].copy()

    last_week = f"W{int(sub['week_num'].max())}"

    stats = (
        sub.groupby("buyer_id")
        .agg(
            deliveries=("record_id", "count"),
            mean_price_ugx=("price_per_accepted_kg_ugx", "mean"),
            mean_acceptance_pct=("acceptance_pct", "mean"),
            mean_delay_days=("payment_delay_days", "mean"),
            mean_return_ugx=("return_after_transport_ugx", "mean"),
            mean_net_per_kg=("net_per_delivered_kg", "mean"),
            on_time_count=("paid_on_time", "sum"),
        )
        .reset_index()
    )
    stats["on_time_pct"] = (stats["on_time_count"] / stats["deliveries"]) * 100

    # Guardrail: exclude buyers without valid live quotes
    stats["quote_valid"] = stats["buyer_id"].map(lambda b: quote_valid_map.get(b, True))
    eligible = stats[stats["quote_valid"]].copy()

    if eligible.empty:
        return eligible, last_week

    eligible = eligible.sort_values("mean_net_per_kg", ascending=False).reset_index(drop=True)

    best_net_buyer = eligible.loc[eligible["mean_net_per_kg"].idxmax(), "buyer_id"]

    reliable_pool = eligible[eligible["mean_acceptance_pct"] >= 90.0]
    steadier_buyer = None
    if not reliable_pool.empty:
        steadier_buyer = reliable_pool.loc[reliable_pool["mean_delay_days"].idxmin(), "buyer_id"]

    tags = []
    for _, row in eligible.iterrows():
        b = row["buyer_id"]
        row_tags = []
        if b == best_net_buyer:
            row_tags.append("Best past net")
        if b == steadier_buyer:
            row_tags.append("Steadier cash")
        tags.append(" · ".join(row_tags))

    eligible["tag"] = tags
    eligible["best_net_buyer"] = best_net_buyer
    eligible["steadier_buyer"] = steadier_buyer
    return eligible, last_week


def format_three_line_message(eligible: pd.DataFrame, last_week: str) -> str:
    if eligible.empty:
        return (
            f"Past SmallLot grade-A sales, not a promise. Last week in the file: {last_week}.\n"
            "No buyers currently have a valid live quote. Please verify buyer terms before dispatch."
        )

    header = f"Past SmallLot grade-A sales, not a promise. Last week in the file: {last_week}."
    lines = [header]

    top_net = eligible.iloc[0]["mean_net_per_kg"]
    top_delay = eligible.iloc[0]["mean_delay_days"]

    for i, row in eligible.iterrows():
        b = row["buyer_id"]
        net_kg = round(row["mean_net_per_kg"])
        acc = round(row["mean_acceptance_pct"])
        delay = round(row["mean_delay_days"])
        day_word = "day" if delay == 1 else "days"

        if i == 0:
            line = (
                f"{b}: kept about UGX {net_kg:,} per kg delivered after transport · "
                f"about {acc}% accepted · about {delay} {day_word} late"
            )
        else:
            line = (
                f"{b}: kept about UGX {net_kg:,} · "
                f"about {acc}% accepted · about {delay} {day_word} late"
            )

        if row["tag"]:
            line += f" · {row['tag']}"
        elif abs(row["mean_net_per_kg"] - top_net) <= 10 and (delay - top_delay) >= 4:
            line += f" (same net as {eligible.iloc[0]['buyer_id']}, but a week later)"

        lines.append(line)

    best_b = eligible.iloc[0]["best_net_buyer"]
    steady_b = eligible.iloc[0]["steadier_buyer"]
    if steady_b and steady_b != best_b:
        footer = f"Choose {best_b} for the best past net, or {steady_b} if you need the money on time."
    else:
        footer = f"Choose {best_b} for the best past net after transport."

    lines.append(footer)
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# SIDEBAR — SIMPLE CONTROLS
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("## 🍅 MarketLink")
    st.caption("SmallLot Tomato Grade A · Cooperative Branch Tool")

    default_df, default_name = try_load_default()
    if default_df is not None:
        st.success(f"Workbook ready: **{default_name}**")
        with st.expander("Change workbook file"):
            uploaded = st.file_uploader("Upload .xlsx or .csv", type=["xlsx", "xls", "csv"])
        df_raw = (
            (read_csv_bytes if uploaded.name.lower().endswith(".csv") else read_excel_bytes)(uploaded.read())
            if uploaded is not None
            else default_df
        )
    else:
        uploaded = st.file_uploader("Upload MarketLink_Exam_Data.xlsx", type=["xlsx", "xls", "csv"])
        if uploaded is None:
            st.info("👈 Upload `MarketLink_Exam_Data.xlsx` to start.")
            st.stop()
        df_raw = (
            read_csv_bytes(uploaded.read())
            if uploaded.name.lower().endswith(".csv")
            else read_excel_bytes(uploaded.read())
        )

    df = prepare(df_raw)

    st.divider()
    st.markdown("### 1. Planned Harvest (Optional)")
    planned_kg = st.slider(
        "How many kg are you planning to deliver?",
        min_value=50,
        max_value=200,
        value=120,
        step=5,
        help="Used below to estimate your total take-home cash for this delivery.",
    )

    st.divider()
    st.markdown("### 2. Live Quote Check (Guardrail)")
    st.caption("Turn off any buyer whose quote is missing or expired today:")
    quote_valid_map = {}
    for b in BUYERS:
        quote_valid_map[b] = st.toggle(f"{b} has a valid live quote", value=True, key=f"q_{b}")


# ---------------------------------------------------------------------------
# MAIN INTERFACE
# ---------------------------------------------------------------------------
st.markdown(
    """
    <div class="hero-banner">
        <h1>🍅 MarketLink Buyer Card</h1>
        <p>Compare what buyers actually left farmers after transport and rejections — before you dispatch.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

eligible, last_week = evaluate_buyers(df, quote_valid_map)
card_text = format_three_line_message(eligible, last_week)

# 1. Phone Preview of the Short Farmer Message
st.subheader("1. Short Message Sent to Farmer")
st.caption("Designed for SMS or WhatsApp — easy to read on any phone without charts.")

st.markdown(
    f"""
    <div class="phone-frame">
        <div class="phone-header">
            <span>📲 MarketLink Cooperative Alert</span>
            <span style="font-weight:400; font-size:0.8rem;">SmallLot · Grade A</span>
        </div>
        <div class="sms-bubble">{card_text}<div class="sms-meta">Past sales, not a promise · Verified through {last_week} ✓✓</div></div>
    </div>
    """,
    unsafe_allow_html=True,
)

excluded = [b for b, valid in quote_valid_map.items() if not valid]
if excluded:
    st.warning(
        f"⚠️ **Guardrail Active:** **{', '.join(excluded)}** hidden because live quote terms are missing or expired."
    )

with st.expander("📋 Copy plain-text message for SMS / WhatsApp"):
    st.code(card_text, language=None)


# 2. Visual Side-by-Side Buyer Cards for the Planned Delivery
st.divider()
st.subheader(f"2. What This Means for Your {planned_kg} kg Delivery")
st.caption(
    "Based on past SmallLot Grade-A averages per delivered kg. Confirm live terms before dispatch."
)

if eligible.empty:
    st.error("No eligible buyers available. Please enable at least one valid live quote in the sidebar.")
else:
    cols = st.columns(len(eligible))
    for idx, (_, row) in enumerate(eligible.iterrows()):
        b = row["buyer_id"]
        net_per_kg = row["mean_net_per_kg"]
        est_total_net = net_per_kg * planned_kg
        acc_pct = row["mean_acceptance_pct"]
        delay_days = row["mean_delay_days"]
        on_time_cnt = int(row["on_time_count"])
        total_del = int(row["deliveries"])
        tag = row["tag"]

        card_class = "buyer-card"
        badge_html = '<span class="badge-amber">Higher price · Slow pay</span>'
        if "Best past net" in tag:
            card_class += " best"
            badge_html = '<span class="badge-green">🏆 Best past net</span>'
        elif "Steadier cash" in tag:
            card_class += " steady"
            badge_html = '<span class="badge-blue">⚡ Steadier cash</span>'

        with cols[idx]:
            st.markdown(
                f"""
                <div class="{card_class}">
                    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
                        <span style="font-size:1.25rem; font-weight:800; color:#111827;">Buyer {b}</span>
                        {badge_html}
                    </div>
                    <div style="font-size:0.82rem; color:#4b5563;">Est. kept after transport ({planned_kg} kg)</div>
                    <div style="font-size:1.4rem; font-weight:700; color:#1b5e20; margin:2px 0 8px 0;">
                        UGX {est_total_net:,.0f}
                    </div>
                    <div style="font-size:0.85rem; color:#374151; line-height:1.55;">
                        • <b>UGX {net_per_kg:,.0f}</b> per delivered kg<br>
                        • <b>{acc_pct:.1f}%</b> accepted on average<br>
                        • <b>{delay_days:.1f} days</b> avg delay ({on_time_cnt}/{total_del} on time)
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )


# 3. Supporting Evidence & Traced Records (Collapsible for Presentation / Q&A)
st.divider()
st.subheader("3. Supporting Evidence & Audit Trail")

with st.expander("🔍 See Why High Price ≠ Highest Cash (ML055 vs ML078)"):
    st.write(
        "Two real SmallLot records from the workbook show why comparing quoted price alone can mislead a farmer:"
    )
    traced = df[df["record_id"].isin(["ML055", "ML078"])].set_index("record_id")
    if len(traced) == 2:
        r55, r78 = traced.loc["ML055"], traced.loc["ML078"]
        c1, c2 = st.columns(2)
        with c1:
            st.markdown(
                f"""
                <div class="buyer-card" style="border-left: 4px solid #d97706;">
                    <b>Record ML055 · Buyer {r55['buyer_id']} ({r55['week']})</b><br>
                    <span style="color:#92400e; font-size:0.85rem;">High quoted price, long wait</span>
                    <hr style="margin:8px 0;">
                    • Quoted price: <b>UGX {r55['price_per_accepted_kg_ugx']:,.0f}/kg</b><br>
                    • Delivered: {r55['delivered_kg']:.0f} kg → Accepted: <b>{r55['accepted_kg']:.0f} kg</b> (31 kg rejected)<br>
                    • Transport: UGX {r55['transport_cost_ugx']:,.0f}<br>
                    • Kept per delivered kg: <b>UGX {r55['net_per_delivered_kg']:,.0f}</b><br>
                    • Payment delay: <b>{r55['payment_delay_days']:.0f} days late</b>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with c2:
            st.markdown(
                f"""
                <div class="buyer-card" style="border-left: 4px solid #2e7d32;">
                    <b>Record ML078 · Buyer {r78['buyer_id']} ({r78['week']})</b><br>
                    <span style="color:#166534; font-size:0.85rem;">Lower quoted price, paid on time</span>
                    <hr style="margin:8px 0;">
                    • Quoted price: <b>UGX {r78['price_per_accepted_kg_ugx']:,.0f}/kg</b><br>
                    • Delivered: {r78['delivered_kg']:.0f} kg → Accepted: <b>{r78['accepted_kg']:.0f} kg</b> (only 1 kg rejected)<br>
                    • Transport: UGX {r78['transport_cost_ugx']:,.0f}<br>
                    • Kept per delivered kg: <b>UGX {r78['net_per_delivered_kg']:,.0f}</b><br>
                    • Payment delay: <b>0 days (paid on due date)</b>
                </div>
                """,
                unsafe_allow_html=True,
            )

with st.expander("📊 Full SmallLot Grade-A Buyer Comparison Table (Table 2)"):
    all_smalllot, _ = evaluate_buyers(df, {b: True for b in BUYERS})
    tbl = all_smalllot[
        [
            "buyer_id",
            "mean_price_ugx",
            "mean_acceptance_pct",
            "mean_delay_days",
            "mean_return_ugx",
            "mean_net_per_kg",
            "on_time_count",
            "deliveries",
            "on_time_pct",
        ]
    ].copy()
    tbl["Paid on time"] = (
        tbl["on_time_count"].astype(int).astype(str)
        + "/"
        + tbl["deliveries"].astype(int).astype(str)
        + " ("
        + tbl["on_time_pct"].map("{:.2f}%".format)
        + ")"
    )
    tbl = tbl[
        [
            "buyer_id",
            "mean_price_ugx",
            "mean_acceptance_pct",
            "mean_delay_days",
            "mean_return_ugx",
            "mean_net_per_kg",
            "Paid on time",
        ]
    ]
    tbl.columns = [
        "Buyer",
        "Price (UGX/accepted kg)",
        "Accepted (%)",
        "Delay (days)",
        "Return/delivery (UGX)",
        "Return/delivered kg (UGX)",
        "Paid on time",
    ]
    st.dataframe(
        tbl.style.format(
            {
                "Price (UGX/accepted kg)": "{:,.0f}",
                "Accepted (%)": "{:.2f}",
                "Delay (days)": "{:.1f}",
                "Return/delivery (UGX)": "{:,.0f}",
                "Return/delivered kg (UGX)": "{:,.0f}",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )

with st.expander("ℹ️ How the Recommendation Rule Works & Important Limits"):
    st.markdown(
        """
- **Scope:** SmallLot Tomato Grade-A deliveries only (90 records across 15 farmers, W1–W12).
- **Formula:** `Net per delivered kg = (accepted_kg × price − transport_cost) ÷ delivered_kg`, averaged equally across deliveries.
- **Tags:** **Best past net** goes to the highest mean net/kg (`B3`); **Steadier cash** goes to the lowest mean delay among buyers with ≥ 90% acceptance (`B1`).
- **Limits:** Past averages are not a guarantee, and net after transport excludes farm labour, inputs, and storage. Always verify live buyer quotes before dispatch.
        """
    )