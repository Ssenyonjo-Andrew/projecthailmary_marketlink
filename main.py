"""
MarketLink — SmallLot Buyer Recommendation Card
===============================================

User-friendly Streamlit app aligned with Group 3 Report (ENT3152, Advent 2026):
- Priority customer: SmallLot Tomato Grade-A farmers (ML-I1)
- Core output: Three-line SMS/WhatsApp message ("past sales, not a promise")
- Interactive Lot Estimator: Estimates net take-home, accepted weight, and timing
- Guardrails: Excludes buyers with missing or expired live quotes

Run locally:
    streamlit run main.py
"""

from datetime import datetime, timedelta
import io
from pathlib import Path

import pandas as pd
import streamlit as st


# ---------------------------------------------------------------------------
# PAGE CONFIG & CUSTOM CSS
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="MarketLink Buyer Card",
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


def format_delay_time(delay_days: float) -> str:
    days_rounded = max(0, round(float(delay_days)))
    if days_rounded == 0:
        return "0 days (on due date)"
    weeks = days_rounded / 7.0
    day_label = "day" if days_rounded == 1 else "days"
    if days_rounded >= 7:
        return f"~{days_rounded} {day_label} (~{weeks:.1f} wks)"
    return f"~{days_rounded} {day_label}"


# ---------------------------------------------------------------------------
# DECISION RULE & QUANTITY/TIME EXPECTATIONS (REPORT SECTION 4.2)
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


def compute_lot_expectations(
    eligible: pd.DataFrame,
    planned_kg: float,
    dispatch_dt: datetime,
) -> pd.DataFrame:
    """Run background expectations for tomato quantity and payout timing."""
    if eligible.empty:
        return eligible.copy()

    out = eligible.copy()
    qty = max(float(planned_kg), 0.0)
    out["planned_kg"] = qty
    out["expected_accepted_kg"] = qty * (out["mean_acceptance_pct"] / 100.0)
    out["expected_rejected_kg"] = qty - out["expected_accepted_kg"]
    out["expected_net_ugx"] = qty * out["mean_net_per_kg"]
    out["expected_delay_rounded"] = out["mean_delay_days"].round().astype(int)
    out["expected_payout_weeks"] = out["mean_delay_days"] / 7.0
    out["est_payout_date"] = out["expected_delay_rounded"].apply(
        lambda d: (dispatch_dt + timedelta(days=int(d))).strftime("%a %d %b")
    )
    out["timing_summary"] = out.apply(
        lambda r: f"{format_delay_time(r['mean_delay_days'])} (est. {r['est_payout_date']})",
        axis=1,
    )
    return out


def format_three_line_message(
    expectations: pd.DataFrame,
    last_week: str,
    planned_kg: float,
    dispatch_dt: datetime,
) -> str:
    if expectations.empty:
        return (
            f"Past SmallLot grade-A sales, not a promise. Last week in the file: {last_week}.\n"
            "No buyers currently have a valid live quote. Please verify buyer terms before dispatch."
        )

    qty_label = f"{planned_kg:g} kg"
    dispatch_label = dispatch_dt.strftime("%d %b %Y, %H:%M")
    header = (
        f"For {qty_label} tomatoes (dispatch {dispatch_label}; past SmallLot grade-A sales, not a promise · through {last_week}):"
    )
    lines = [header]

    top_net = expectations.iloc[0]["mean_net_per_kg"]
    top_delay = expectations.iloc[0]["mean_delay_days"]

    for i, row in expectations.iterrows():
        b = row["buyer_id"]
        est_total = round(row["expected_net_ugx"])
        net_kg = round(row["mean_net_per_kg"])
        acc = round(row["mean_acceptance_pct"])
        delay = round(row["mean_delay_days"])
        weeks = row["expected_payout_weeks"]
        est_date = row["est_payout_date"]
        day_word = "day" if delay == 1 else "days"

        time_part = (
            f"~{delay} {day_word} (~{weeks:.1f} wks, est. {est_date})"
            if delay >= 7
            else f"~{delay} {day_word} (est. {est_date})"
        )

        if i == 0:
            line = (
                f"{b}: ~UGX {est_total:,} net (~UGX {net_kg:,}/kg delivered) · "
                f"~{acc}% accepted · pay in {time_part}"
            )
        else:
            line = (
                f"{b}: ~UGX {est_total:,} net (~UGX {net_kg:,}/kg) · "
                f"~{acc}% accepted · pay in {time_part}"
            )

        if row["tag"]:
            line += f" · {row['tag']}"
        elif abs(row["mean_net_per_kg"] - top_net) <= 10 and (delay - top_delay) >= 4:
            line += f" (same net as {expectations.iloc[0]['buyer_id']}, but paid later)"

        lines.append(line)

    best_b = expectations.iloc[0]["best_net_buyer"]
    steady_b = expectations.iloc[0]["steadier_buyer"]
    if steady_b and steady_b != best_b:
        footer = f"Choose {best_b} for best past net, or {steady_b} if you need steady/timely cash."
    else:
        footer = f"Choose {best_b} for the best past net after transport."

    lines.append(footer)
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# SIDEBAR — WORKBOOK & GUARDRAILS
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("## MarketLink")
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
            st.info("Upload `MarketLink_Exam_Data.xlsx` to start.")
            st.stop()
        df_raw = (
            read_csv_bytes(uploaded.read())
            if uploaded.name.lower().endswith(".csv")
            else read_excel_bytes(uploaded.read())
        )

    df = prepare(df_raw)

    st.divider()
    st.markdown("### Live Quote Check (Guardrail)")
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
        <h1>MarketLink Buyer Card</h1>
        <p>Enter tomato quantity and dispatch time to calculate expected take-home cash, payout timing, and the farmer message.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Quantity & Time Inputs (run expectations & message calculation automatically)
st.markdown("### Enter Tomatoes to Sell & Dispatch Time")
col_num, col_slide, col_time = st.columns([1.1, 1.5, 1.2])
with col_num:
    planned_kg = st.number_input(
        "Amount of tomatoes (kg)",
        min_value=1.0,
        max_value=5000.0,
        value=120.0,
        step=5.0,
        help="Enter how many kg of Grade-A tomatoes you plan to sell.",
    )
with col_slide:
    slider_val = st.slider(
        "Quick adjust amount (50–200 kg)",
        min_value=50,
        max_value=200,
        value=int(planned_kg) if 50 <= planned_kg <= 200 else 120,
        step=5,
    )
    if slider_val != int(planned_kg) and 50 <= planned_kg <= 200:
        planned_kg = float(slider_val)
with col_time:
    now_dt = datetime.now()
    dispatch_date = st.date_input("Dispatch date", value=now_dt.date())
    dispatch_time = st.time_input("Dispatch time", value=now_dt.time().replace(microsecond=0))
    dispatch_dt = datetime.combine(dispatch_date, dispatch_time)

# Background calculation for eligible buyers, quantity expectations, and timing
eligible, last_week = evaluate_buyers(df, quote_valid_map)
expectations = compute_lot_expectations(eligible, planned_kg, dispatch_dt)
card_text = format_three_line_message(expectations, last_week, planned_kg, dispatch_dt)

# 1. Phone Preview of the Short Farmer Message
st.subheader("1. Farmer Message ")
st.caption("Updates automatically with tomato quantity and dispatch time — ready for SMS or WhatsApp.")

st.markdown(
    f"""
    <div class="phone-frame">
        <div class="phone-header">
            <span>MarketLink Cooperative Alert</span>
            <span style="font-weight:400; font-size:0.8rem;">{planned_kg:g} kg · {dispatch_dt.strftime("%d %b %H:%M")}</span>
        </div>
        <div class="sms-bubble">{card_text}<div class="sms-meta">Past sales, not a promise · Verified through {last_week}</div></div>
    </div>
    """,
    unsafe_allow_html=True,
)

excluded = [b for b, valid in quote_valid_map.items() if not valid]
if excluded:
    st.warning(
        f"**Guardrail Active:** **{', '.join(excluded)}** hidden because live quote terms are missing or expired."
    )

with st.expander("Copy plain-text message for SMS / WhatsApp"):
    st.code(card_text, language=None)


# 2. Visual Side-by-Side Buyer Expectations for the Entered Tomato Amount & Time
st.divider()
st.subheader(f"2. Expected Outcomes for {planned_kg:g} kg (Dispatch {dispatch_dt.strftime('%a %d %b, %H:%M')})")
st.caption(
    "Computed from historical SmallLot Grade-A net return per delivered kg, acceptance %, and payment delay."
)

if expectations.empty:
    st.error("No eligible buyers available. Please enable at least one valid live quote in the sidebar.")
else:
    cols = st.columns(len(expectations))
    for idx, (_, row) in enumerate(expectations.iterrows()):
        b = row["buyer_id"]
        net_per_kg = row["mean_net_per_kg"]
        est_total_net = row["expected_net_ugx"]
        exp_acc_kg = row["expected_accepted_kg"]
        exp_rej_kg = row["expected_rejected_kg"]
        acc_pct = row["mean_acceptance_pct"]
        timing_str = row["timing_summary"]
        on_time_cnt = int(row["on_time_count"])
        total_del = int(row["deliveries"])
        tag = row["tag"]

        card_class = "buyer-card"
        badge_html = '<span class="badge-amber">Higher price · Slow pay</span>'
        if "Best past net" in tag:
            card_class += " best"
            badge_html = '<span class="badge-green">Best past net</span>'
        elif "Steadier cash" in tag:
            card_class += " steady"
            badge_html = '<span class="badge-blue">Steadier cash</span>'

        with cols[idx]:
            st.markdown(
                f"""
                <div class="{card_class}">
                    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
                        <span style="font-size:1.25rem; font-weight:800; color:#111827;">Buyer {b}</span>
                        {badge_html}
                    </div>
                    <div style="font-size:0.82rem; color:#4b5563;">Est. net after transport ({planned_kg:g} kg)</div>
                    <div style="font-size:1.4rem; font-weight:700; color:#1b5e20; margin:2px 0 8px 0;">
                        UGX {est_total_net:,.0f}
                    </div>
                    <div style="font-size:0.85rem; color:#374151; line-height:1.55;">
                        • <b>UGX {net_per_kg:,.0f}</b> per delivered kg<br>
                        • ~<b>{exp_acc_kg:.1f} kg</b> accepted (<b>{acc_pct:.1f}%</b>) · ~{exp_rej_kg:.1f} kg rejected<br>
                        • Payout timing: <b>{timing_str}</b> ({on_time_cnt}/{total_del} on time)
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )


# 3. Supporting Evidence & Traced Records (Collapsible for Presentation / Q&A)
st.divider()
st.subheader("3. Supporting Evidence & Audit Trail")

with st.expander("Why High Price != Highest Cash (ML055 vs ML078)"):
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
                    • Delivered: {r55['delivered_kg']:.0f} kg -> Accepted: <b>{r55['accepted_kg']:.0f} kg</b> (31 kg rejected)<br>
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
                    • Delivered: {r78['delivered_kg']:.0f} kg -> Accepted: <b>{r78['accepted_kg']:.0f} kg</b> (only 1 kg rejected)<br>
                    • Transport: UGX {r78['transport_cost_ugx']:,.0f}<br>
                    • Kept per delivered kg: <b>UGX {r78['net_per_delivered_kg']:,.0f}</b><br>
                    • Payment delay: <b>0 days (paid on due date)</b>
                </div>
                """,
                unsafe_allow_html=True,
            )

with st.expander("Full SmallLot Grade-A Buyer Comparison Table (Table 2)"):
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

with st.expander("How the Recommendation Rule Works & Important Limits"):
    st.markdown(
        """
- **Scope:** SmallLot Tomato Grade-A deliveries only (90 records across 15 farmers, W1–W12).
- **Formula:** `Net per delivered kg = (accepted_kg × price − transport_cost) ÷ delivered_kg`, averaged equally across deliveries.
- **Tags:** **Best past net** goes to the highest mean net/kg (`B3`); **Steadier cash** goes to the lowest mean delay among buyers with >= 90% acceptance (`B1`).
- **Limits:** Past averages are not a guarantee, and net after transport excludes farm labour, inputs, and storage. Always verify live buyer quotes before dispatch.
        """
    )