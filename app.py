"""CreditLens - SME Credit Analysis (Streamlit version of the HTML prototype)."""

import pandas as pd
import streamlit as st

st.set_page_config(page_title="CreditLens | SME Credit Analysis", page_icon="📊", layout="centered")

# ---------- Styling (matches the HTML template's blue header) ----------
st.markdown(
    """
    <style>
        .cl-header {background:#2563eb;color:white;padding:1.6rem 1rem;border-radius:8px;
                    text-align:center;margin-bottom:1.5rem;}
        .cl-header h1 {margin:0;font-size:1.6rem;color:white;}
        .cl-header p {margin:.4rem 0 0;opacity:.9;font-size:.9rem;}
        .cl-disclaimer {font-size:.8rem;color:#64748b;background:#f1f5f9;padding:1rem;
                        border-radius:6px;margin-top:2rem;}
    </style>
    <div class="cl-header">
        <h1>CreditLens</h1>
        <p>SME Financial Analysis Prototype</p>
    </div>
    """,
    unsafe_allow_html=True,
)


# ---------- Helpers ----------
def safe_div(num: float, den: float):
    """Return num/den, or None when the denominator is zero or negative."""
    return num / den if den > 0 else None


def fmt(x, suffix=""):
    return "N/A" if x is None else f"{x:,.2f}{suffix}"


def rate(value, strong, ok, higher_is_better=True):
    """Classify a ratio as Strong / Adequate / Weak (illustrative thresholds)."""
    if value is None:
        return "N/A", "⚪"
    if higher_is_better:
        if value >= strong:
            return "Strong", "🟢"
        if value >= ok:
            return "Adequate", "🟡"
        return "Weak", "🔴"
    if value <= strong:
        return "Strong", "🟢"
    if value <= ok:
        return "Adequate", "🟡"
    return "Weak", "🔴"


# ---------- 1. Inputs ----------
st.subheader("1. Financial Inputs (Annual)")
currency = st.selectbox("Currency", ["$", "₹", "€", "£"], index=0)

with st.form("inputs"):
    c1, c2 = st.columns(2)
    revenue = c1.number_input(f"Annual Revenue ({currency})", min_value=0.0, value=500000.0, step=1000.0)
    ebit = c2.number_input(f"Operating Profit (EBIT) ({currency})", value=75000.0, step=1000.0)
    c_assets = c1.number_input(f"Current Assets ({currency})", min_value=0.0, value=120000.0, step=1000.0)
    c_liab = c2.number_input(f"Current Liabilities ({currency})", min_value=0.0, value=60000.0, step=1000.0)
    total_debt = c1.number_input(f"Total Debt ({currency})", min_value=0.0, value=150000.0, step=1000.0)
    equity = c2.number_input(f"Net Worth (Equity) ({currency})", value=100000.0, step=1000.0)
    interest = c1.number_input(f"Interest Expense ({currency})", min_value=0.0, value=8000.0, step=500.0)
    repayments = c2.number_input(f"Annual Debt Repayments ({currency})", min_value=0.0, value=25000.0, step=500.0)
    depreciation = st.number_input(
        f"Depreciation & Amortisation ({currency}) - optional, added back for DSCR",
        min_value=0.0, value=0.0, step=500.0,
    )
    submitted = st.form_submit_button("Generate Analysis", use_container_width=True, type="primary")

# ---------- 2. Results ----------
if submitted:
    current_ratio = safe_div(c_assets, c_liab)
    debt_equity = safe_div(total_debt, equity)
    interest_cov = safe_div(ebit, interest)
    dscr = safe_div(ebit + depreciation, repayments + interest)
    ebit_margin = safe_div(ebit * 100, revenue)
    debt_revenue = safe_div(total_debt, revenue)

    cr_lbl, cr_ic = rate(current_ratio, 1.5, 1.0)
    de_lbl, de_ic = rate(debt_equity, 1.0, 2.0, higher_is_better=False)
    ic_lbl, ic_ic = rate(interest_cov, 3.0, 1.5)
    ds_lbl, ds_ic = rate(dscr, 1.5, 1.2)

    st.subheader("2. Credit Metrics")
    m1, m2 = st.columns(2)
    m3, m4 = st.columns(2)
    m1.metric("Current Ratio", fmt(current_ratio), f"{cr_ic} {cr_lbl}", delta_color="off")
    m2.metric("Debt to Equity", fmt(debt_equity), f"{de_ic} {de_lbl}", delta_color="off")
    m3.metric("Interest Coverage", fmt(interest_cov, "x"), f"{ic_ic} {ic_lbl}", delta_color="off")
    m4.metric("DSCR", fmt(dscr, "x"), f"{ds_ic} {ds_lbl}", delta_color="off")

    if equity <= 0:
        st.warning("Net worth is zero or negative, so Debt-to-Equity cannot be meaningfully calculated.")

    # Supporting metrics
    st.markdown("##### Supporting indicators")
    s1, s2 = st.columns(2)
    s1.metric("EBIT Margin", fmt(ebit_margin, "%"))
    s2.metric("Debt / Revenue", fmt(debt_revenue, "x"))

    # Chart: ratio vs benchmark
    st.markdown("##### Ratios vs. benchmark (strong threshold)")
    chart_df = pd.DataFrame(
        {
            "Actual": [current_ratio or 0, interest_cov or 0, dscr or 0],
            "Benchmark": [1.5, 3.0, 1.5],
        },
        index=["Current Ratio", "Interest Coverage", "DSCR"],
    )
    st.bar_chart(chart_df)

    # Appraisal summary
    st.markdown("##### Appraisal Summary")
    points = [
        f"**Liquidity:** current ratio of {fmt(current_ratio)} is rated **{cr_lbl}**.",
        f"**Leverage:** debt-to-equity of {fmt(debt_equity)} is rated **{de_lbl}**.",
        f"**Interest servicing:** operating profit covers interest {fmt(interest_cov, 'x')}, rated **{ic_lbl}**.",
        f"**Debt servicing:** DSCR of {fmt(dscr, 'x')} is rated **{ds_lbl}** "
        "(ability to meet interest plus scheduled repayments from operating cash flow).",
    ]
    for p in points:
        st.markdown(f"- {p}")

    labels = [cr_lbl, de_lbl, ic_lbl, ds_lbl]
    weak = labels.count("Weak")
    if "N/A" in labels:
        overall = "Incomplete - some ratios could not be computed from the inputs."
    elif weak == 0:
        overall = "Overall indicators look supportive of the borrower's repayment capacity."
    elif weak == 1:
        overall = "Mixed picture: one metric is weak and needs closer examination."
    else:
        overall = "Multiple weak indicators - repayment capacity needs careful scrutiny."
    st.info(overall)

    # Downloadable report
    report = pd.DataFrame(
        {
            "Metric": ["Current Ratio", "Debt to Equity", "Interest Coverage", "DSCR", "EBIT Margin %", "Debt / Revenue"],
            "Value": [current_ratio, debt_equity, interest_cov, dscr, ebit_margin, debt_revenue],
            "Rating": [cr_lbl, de_lbl, ic_lbl, ds_lbl, "-", "-"],
        }
    )
    st.download_button(
        "Download report (CSV)",
        report.to_csv(index=False).encode("utf-8"),
        file_name="creditlens_report.csv",
        mime="text/csv",
        use_container_width=True,
    )

with st.expander("How the ratios are calculated"):
    st.markdown(
        """
- **Current Ratio** = Current Assets / Current Liabilities
- **Debt to Equity** = Total Debt / Net Worth
- **Interest Coverage** = EBIT / Interest Expense
- **DSCR** = (EBIT + Depreciation) / (Annual Repayments + Interest)

Rating bands (illustrative): Current Ratio ≥1.5 strong, ≥1.0 adequate; D/E ≤1 strong, ≤2 adequate;
Interest Coverage ≥3 strong, ≥1.5 adequate; DSCR ≥1.5 strong, ≥1.2 adequate.
        """
    )

st.markdown(
    """
    <div class="cl-disclaimer">
        <strong>Educational Prototype Only:</strong> This tool is for demonstration purposes. It does not
        constitute financial advice, credit approval, or lending decisions. Calculations are based solely
        on user-provided inputs.
    </div>
    """,
    unsafe_allow_html=True,
)
