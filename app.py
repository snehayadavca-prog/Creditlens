"""CreditLens v2 - SME Credit Analysis (Streamlit).

Features
  * Multi-year financial inputs (1-5 years) with an editable table
  * Excel / CSV upload to auto-fill the table (template provided)
  * Ratio analysis with ratings (current ratio, D/E, interest coverage, DSCR)
  * Trend analysis across years
  * MPBF assessment (Tandon Method 1 & 2, Chore Method 3)
  * Downloadable PDF credit appraisal report
"""

import io
import os
import re
from datetime import date
from xml.sax.saxutils import escape

import numpy as np
import pandas as pd
import streamlit as st

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    HAS_PDF = True
except Exception:  # pragma: no cover
    HAS_PDF = False

# ----------------------------------------------------------------------------
# Constants
# ----------------------------------------------------------------------------
REV = "Annual Revenue"
EBIT = "Operating Profit (EBIT)"
DEP = "Depreciation & Amortisation"
CA = "Current Assets"
CL = "Current Liabilities (total)"
BANK = "Bank Borrowings - Working Capital"
CCA = "Core Current Assets (optional)"
DEBT = "Total Debt"
NW = "Net Worth (Equity)"
INT = "Interest Expense"
REP = "Annual Debt Repayments"

ITEMS = [REV, EBIT, DEP, CA, CL, BANK, CCA, DEBT, NW, INT, REP]
REQUIRED = [REV, EBIT, CA, CL, DEBT, NW, INT, REP]  # others default to 0

DEFAULT_LABELS = ["FY2023-24", "FY2024-25", "FY2025-26"]
MAX_YEARS = 5

# Latest-year sample values (older years are scaled down for the demo)
SAMPLE_LATEST = {
    REV: 500000, EBIT: 75000, DEP: 10000, CA: 120000, CL: 60000, BANK: 35000,
    CCA: 30000, DEBT: 150000, NW: 100000, INT: 8000, REP: 25000,
}

# name: (strong threshold, ok threshold, higher is better)
RATIO_SPECS = {
    "Current Ratio": {"strong": 1.5, "ok": 1.0, "hib": True, "suffix": ""},
    "Debt to Equity": {"strong": 1.0, "ok": 2.0, "hib": False, "suffix": ""},
    "Interest Coverage": {"strong": 3.0, "ok": 1.5, "hib": True, "suffix": "x"},
    "DSCR": {"strong": 1.5, "ok": 1.2, "hib": True, "suffix": "x"},
}
SUPPORT_METRICS = ["EBIT Margin (%)", "Debt / Revenue", "Net Working Capital", "Revenue Growth (%)"]
TREND_METRICS = [
    ("Current Ratio", True), ("Debt to Equity", False), ("Interest Coverage", True),
    ("DSCR", True), ("EBIT Margin (%)", True),
]

LINE_TITLE = {
    "Current Ratio": "Liquidity",
    "Debt to Equity": "Leverage",
    "Interest Coverage": "Interest servicing",
    "DSCR": "Debt servicing",
}
PHRASE = {
    "Current Ratio": "current ratio",
    "Debt to Equity": "debt-to-equity ratio",
    "Interest Coverage": "interest coverage",
    "DSCR": "DSCR",
}
INTERP = {
    "Current Ratio": {
        "Strong": "current assets comfortably cover short-term obligations.",
        "Adequate": "liquidity is acceptable but should be monitored.",
        "Weak": "current assets do not adequately cover short-term obligations.",
        "N/A": "could not be computed from the inputs.",
    },
    "Debt to Equity": {
        "Strong": "leverage is conservative.",
        "Adequate": "leverage is moderate.",
        "Weak": "leverage is high relative to net worth.",
        "N/A": "could not be computed (check that net worth is positive).",
    },
    "Interest Coverage": {
        "Strong": "operating profit covers interest several times over.",
        "Adequate": "interest is covered, but with a limited cushion.",
        "Weak": "operating profit gives thin cover for interest payments.",
        "N/A": "could not be computed (interest expense is zero or missing).",
    },
    "DSCR": {
        "Strong": "operating cash flow comfortably services interest and repayments.",
        "Adequate": "debt service is covered with a modest margin.",
        "Weak": "operating cash flow may not fully service interest and repayments.",
        "N/A": "could not be computed (no interest or repayments entered).",
    },
}

PDF_CUR = {"₹": "Rs.", "$": "$", "€": "EUR ", "£": "GBP "}


# ----------------------------------------------------------------------------
# Helpers: numbers & formatting
# ----------------------------------------------------------------------------
def safe_div(n, d):
    if pd.isna(n) or pd.isna(d) or d <= 0:
        return np.nan
    return n / d


def rate(value, spec):
    """Return (label, icon) for a ratio using illustrative thresholds."""
    if pd.isna(value):
        return "N/A", "⚪"
    if spec["hib"]:
        if value >= spec["strong"]:
            return "Strong", "🟢"
        if value >= spec["ok"]:
            return "Adequate", "🟡"
        return "Weak", "🔴"
    if value <= spec["strong"]:
        return "Strong", "🟢"
    if value <= spec["ok"]:
        return "Adequate", "🟡"
    return "Weak", "🔴"


def money(x, cur):
    if pd.isna(x):
        return "N/A"
    sign = "-" if x < 0 else ""
    return f"{sign}{cur}{abs(x):,.0f}"


def fmt(x, decimals=2, suffix=""):
    return "N/A" if pd.isna(x) else f"{x:,.{decimals}f}{suffix}"


def cell_fmt(metric, val, cur):
    if pd.isna(val):
        return "N/A"
    if metric == "Net Working Capital":
        return money(val, cur)
    if metric in ("Interest Coverage", "DSCR"):
        return f"{val:.2f}x"
    if metric in ("EBIT Margin (%)", "Revenue Growth (%)"):
        return f"{val:.1f}%"
    return f"{val:.2f}"


# ----------------------------------------------------------------------------
# Core calculations
# ----------------------------------------------------------------------------
def compute_year(col, prev_rev=np.nan):
    rev, ebit, dep = col[REV], col[EBIT], col[DEP]
    ca, cl = col[CA], col[CL]
    debt, nw, interest, rep = col[DEBT], col[NW], col[INT], col[REP]
    growth = (rev / prev_rev - 1) * 100 if (not pd.isna(prev_rev) and prev_rev > 0) else np.nan
    return {
        "Current Ratio": safe_div(ca, cl),
        "Debt to Equity": safe_div(debt, nw),
        "Interest Coverage": safe_div(ebit, interest),
        "DSCR": safe_div(ebit + dep, rep + interest),
        "EBIT Margin (%)": safe_div(ebit * 100, rev),
        "Debt / Revenue": safe_div(debt, rev),
        "Net Working Capital": ca - cl,
        "Revenue Growth (%)": growth,
    }


def build_ratios(df):
    cols, prev = {}, np.nan
    for y in df.columns:
        cols[y] = compute_year(df[y], prev)
        prev = df[y][REV]
    return pd.DataFrame(cols).astype(float)


def trend_verdict(first, last, hib):
    if pd.isna(first) or pd.isna(last):
        return "N/A"
    diff = last - first
    tol = 0.05 * abs(first) if first else 0.05
    if abs(diff) <= tol:
        return "➡️ Stable"
    better = diff > 0 if hib else diff < 0
    return "📈 Improving" if better else "📉 Weakening"


def appraisal(ratio_df, year):
    """Return (list of markdown lines, overall verdict) for one year."""
    lines, labels = [], []
    for m, spec in RATIO_SPECS.items():
        val = ratio_df.loc[m, year]
        lbl, _ = rate(val, spec)
        labels.append(lbl)
        lines.append(
            f"**{LINE_TITLE[m]}:** {PHRASE[m]} of {fmt(val, suffix=spec['suffix'])} "
            f"is rated **{lbl}** - {INTERP[m][lbl]}"
        )
    weak = labels.count("Weak")
    if "N/A" in labels:
        overall = "Incomplete - some ratios could not be computed from the inputs."
    elif weak == 0:
        overall = "Overall indicators look supportive of the borrower's repayment capacity."
    elif weak == 1:
        overall = "Mixed picture: one metric is weak and needs closer examination."
    else:
        overall = "Multiple weak indicators - repayment capacity needs careful scrutiny."
    return lines, overall


def mpbf_assessment(col):
    """Tandon (Method 1, 2) and Chore (Method 3) MPBF for one year."""
    ca, cl, bank, cca = col[CA], col[CL], col[BANK], col[CCA]
    ocl = max(cl - bank, 0.0)  # other current liabilities (excl. bank borrowings)
    methods = [
        ("Method 1 (Tandon)", 0.75 * (ca - ocl)),
        ("Method 2 (Tandon)", 0.75 * ca - ocl),
        ("Method 3 (Chore)", 0.75 * (ca - cca) - ocl),
    ]
    rows = []
    for name, raw in methods:
        mpbf = max(raw, 0.0)
        rows.append(
            {
                "Method": name,
                "MPBF": mpbf,
                "Required NWC": ca - ocl - mpbf,
                "Existing": bank,
                "Headroom": mpbf - bank,
                "Implied CR": safe_div(ca, ocl + mpbf),
                "Raw negative": raw < 0,
            }
        )
    meta = {"OCL": ocl, "WCG": ca - ocl, "Actual NWC": ca - cl}
    return rows, meta


# ----------------------------------------------------------------------------
# Data handling: sample data, Excel upload, template
# ----------------------------------------------------------------------------
# Per-year change factors used to back-cast the sample data (older year = latest x factor^k)
SAMPLE_FACTOR = {
    REV: 0.92, EBIT: 0.85, DEP: 0.95, CA: 0.95, CL: 0.97, BANK: 1.0,
    CCA: 0.95, DEBT: 1.06, NW: 0.90, INT: 1.04, REP: 1.0,
}


def sample_df(labels):
    n = len(labels)
    data = {}
    for j, lab in enumerate(labels):
        k = n - 1 - j
        data[lab] = [round(SAMPLE_LATEST[i] * SAMPLE_FACTOR[i] ** k, -2) for i in ITEMS]
    df = pd.DataFrame(data, index=ITEMS).astype(float)
    df.index.name = "Particulars"
    return df


def reshape(df, labels):
    out = pd.DataFrame(0.0, index=ITEMS, columns=labels)
    for lab in labels:
        if lab in df.columns:
            out[lab] = df[lab].reindex(ITEMS).fillna(0.0).values
    out.index.name = "Particulars"
    return out


def _norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


_ALIASES = {
    REV: ["revenue", "sales", "turnover", "netsales", "revenuefromoperations"],
    EBIT: ["operatingprofit", "ebit"],
    DEP: ["depreciation", "depreciationamortization", "depreciationandamortisation", "da"],
    CA: ["totalcurrentassets"],
    CL: ["currentliabilities", "totalcurrentliabilities"],
    BANK: ["bankborrowings", "workingcapitalborrowings", "bankborrowingswc", "cashcredit"],
    CCA: ["corecurrentassets"],
    DEBT: ["totalborrowings", "debt"],
    NW: ["networth", "equity", "shareholdersfunds"],
    INT: ["interest", "financecost", "financecosts"],
    REP: ["debtrepayments", "repayments", "annualrepayments", "loanrepayments"],
}
ALIAS = {}
for _item in ITEMS:
    ALIAS[_norm(_item)] = _item
    for _a in _ALIASES[_item]:
        ALIAS[_a] = _item


def parse_upload(file):
    """Read an uploaded .xlsx / .csv into the items x years table."""
    name = file.name.lower()
    try:
        file.seek(0)  # uploads may be re-read on every rerun
    except Exception:
        pass
    raw = pd.read_csv(file) if name.endswith(".csv") else pd.read_excel(file, sheet_name=0)
    raw = raw.dropna(how="all").dropna(axis=1, how="all")
    if raw.shape[1] < 2:
        raise ValueError("Need a 'Particulars' column followed by at least one year column.")
    label_col = raw.columns[0]
    year_cols = list(raw.columns[1 : MAX_YEARS + 1])
    labels = [str(c).strip() for c in year_cols]
    if len(set(labels)) != len(labels):
        raise ValueError("Year column headings must be unique.")

    found = {}
    for _, row in raw.iterrows():
        item = ALIAS.get(_norm(row[label_col]))
        if item:
            vals = pd.to_numeric(row[year_cols], errors="coerce").fillna(0.0).astype(float)
            found[item] = vals.values
    missing = [i for i in REQUIRED if i not in found]
    if missing:
        raise ValueError("These rows were not found: " + ", ".join(missing))

    df = pd.DataFrame(
        {i: found.get(i, np.zeros(len(labels))) for i in ITEMS}, index=labels
    ).T
    df.columns = labels
    df.index.name = "Particulars"
    return df.astype(float)


def template_bytes():
    df = sample_df(DEFAULT_LABELS).reset_index()
    notes = pd.DataFrame(
        {
            "How to use this template": [
                "Keep the 'Particulars' names in column A as they are (order does not matter).",
                "Put one financial year per column, oldest to latest (max 5 years).",
                "Enter whole-year amounts in the same unit/currency for every cell.",
                "Bank Borrowings - Working Capital must be included in Current Liabilities (total).",
                "Core Current Assets and Depreciation are optional (use 0 if not available).",
                "Figures in this file are sample data - replace them with the borrower's numbers.",
            ]
        }
    )
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Data", index=False)
        notes.to_excel(xw, sheet_name="Notes", index=False)
        xw.sheets["Data"].column_dimensions["A"].width = 40
        xw.sheets["Notes"].column_dimensions["A"].width = 100
    return buf.getvalue()


# ----------------------------------------------------------------------------
# PDF report
# ----------------------------------------------------------------------------
def pdf_clean(text):
    text = str(text)
    for a, b in {
        "₹": "Rs.", "€": "EUR ", "–": "-", "—": "-", "≥": ">=", "≤": "<=",
        "→": "->", "•": "-", "×": "x", "…": "...", "➡️": "", "📈": "", "📉": "",
    }.items():
        text = text.replace(a, b)
    return text.encode("latin-1", "replace").decode("latin-1")


def _para(text):
    """Escape for reportlab Paragraph and convert **bold** to <b>."""
    safe = escape(pdf_clean(text))
    return re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", safe)


def build_pdf(borrower, prepared_by, cur, labels, df, ratio_df, year, lines, overall, mpbf_rows, mpbf_meta):
    pc = PDF_CUR.get(cur, cur)
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm,
        topMargin=15 * mm, bottomMargin=15 * mm, title="CreditLens Credit Appraisal",
    )
    avail = A4[0] - 30 * mm
    styles = getSampleStyleSheet()
    h2 = ParagraphStyle("h2", parent=styles["Heading2"], fontSize=12, spaceBefore=10, spaceAfter=4, keepWithNext=1,
                        textColor=colors.HexColor("#1e293b"))
    body = ParagraphStyle("body", parent=styles["BodyText"], fontSize=9.5, leading=13)
    small = ParagraphStyle("small", parent=styles["BodyText"], fontSize=8, leading=10,
                           textColor=colors.HexColor("#64748b"))
    white = ParagraphStyle("white", parent=styles["Title"], fontSize=18, textColor=colors.white,
                           alignment=0, spaceAfter=2)
    white_s = ParagraphStyle("white_s", parent=styles["BodyText"], fontSize=9.5, textColor=colors.white)

    def table(data, widths, extra=None):
        t = Table(data, colWidths=widths, repeatRows=1)
        style = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e2e8f0")),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8.5),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e1")),
            ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f8fafc")]),
        ]
        t.setStyle(TableStyle(style + (extra or [])))
        return t

    n = len(labels)
    year_widths = [62 * mm] + [(avail - 62 * mm) / n] * n

    story = []
    banner = Table(
        [[Paragraph("CreditLens - Credit Appraisal Summary", white)],
         [Paragraph("SME financial analysis (educational prototype)", white_s)]],
        colWidths=[avail],
    )
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#2563eb")),
        ("LEFTPADDING", (0, 0), (-1, -1), 10), ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story += [banner, Spacer(1, 8)]

    info = [
        ["Borrower", borrower or "-"],
        ["Prepared by", prepared_by or "-"],
        ["Date", date.today().strftime("%d %b %Y")],
        ["Year analysed", year],
        ["Amounts in", pc.strip() or cur],
    ]
    it = Table([[pdf_clean(a), pdf_clean(b)] for a, b in info], colWidths=[35 * mm, avail - 35 * mm])
    it.setStyle(TableStyle([("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 9.5),
                            ("BOTTOMPADDING", (0, 0), (-1, -1), 2), ("TOPPADDING", (0, 0), (-1, -1), 2)]))
    story += [it]

    story += [Paragraph("1. Input data", h2)]
    data = [["Particulars"] + [pdf_clean(y) for y in labels]]
    for item in ITEMS:
        data.append([pdf_clean(item)] + [f"{df.loc[item, y]:,.0f}" for y in labels])
    story += [table(data, year_widths)]

    story += [Paragraph("2. Credit ratios", h2)]
    data = [["Metric"] + [pdf_clean(y) for y in labels]]
    for m in list(RATIO_SPECS) + SUPPORT_METRICS:
        data.append([m] + [cell_fmt(m, ratio_df.loc[m, y], pc) for y in labels])
    story += [table(data, year_widths)]

    story += [Paragraph(f"3. Appraisal summary - {escape(pdf_clean(year))}", h2)]
    for ln in lines:
        story += [Paragraph("&bull; " + _para(ln), body)]
    story += [Spacer(1, 4), Paragraph("<b>Conclusion:</b> " + _para(overall), body)]

    story += [Paragraph(f"4. MPBF assessment - {escape(pdf_clean(year))}", h2)]
    data = [["Method", "MPBF", "Existing bank borrowing", "Headroom / (excess)", "Implied CR"]]
    for r in mpbf_rows:
        data.append([r["Method"], money(r["MPBF"], pc), money(r["Existing"], pc),
                     money(r["Headroom"], pc), fmt(r["Implied CR"])])
    w = [48 * mm, 30 * mm, 40 * mm, 38 * mm, avail - 156 * mm]
    story += [table(data, w)]
    story += [Spacer(1, 3), Paragraph(
        f"Other current liabilities (excl. bank borrowings): {money(mpbf_meta['OCL'], pc)}; "
        f"working capital gap: {money(mpbf_meta['WCG'], pc)}; actual NWC: {money(mpbf_meta['Actual NWC'], pc)}.",
        small)]

    story += [Spacer(1, 10), Paragraph(
        "<b>Educational prototype only.</b> This report is for demonstration purposes. It does not constitute "
        "financial advice, credit approval, or a lending decision. Calculations are based solely on user-provided "
        "inputs. Rating bands are illustrative; banks apply their own norms.", small)]

    doc.build(story)
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Streamlit UI
# ----------------------------------------------------------------------------
def main():
    logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo.png")
    has_logo = os.path.exists(logo_path)
    st.set_page_config(
        page_title="CreditLens | SME Credit Analysis",
        page_icon=logo_path if has_logo else "📊",  # browser-tab icon
        layout="wide",
    )
    if has_logo:
        try:
            st.logo(logo_path)  # logo shown at the top-left of the app
        except Exception:
            pass
    ss = st.session_state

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
            <p>SME Credit Analysis - ratios, trends, MPBF and PDF report</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # ---- session state ----
    if "version" not in ss:
        ss["version"] = 0
        ss["labels"] = list(DEFAULT_LABELS)
        ss["base_df"] = sample_df(DEFAULT_LABELS)
        ss["current_df"] = ss["base_df"].copy()
        ss["labels_text_input"] = ", ".join(DEFAULT_LABELS)
        ss["last_upload"] = None

    # ---- 1. inputs ----
    st.subheader("1. Financial Inputs (Annual)")
    c1, c2, c3 = st.columns(3)
    borrower = c1.text_input("Borrower / Company name", placeholder="e.g. ABC Traders Pvt Ltd")
    prepared_by = c2.text_input("Prepared by")
    currency = c3.selectbox("Currency", ["₹", "$", "€", "£"], index=0)

    with st.expander("📥 Auto-fill from Excel / CSV (optional)"):
        st.caption(
            "Download the template, replace the sample figures with the borrower's numbers, "
            "and upload it here. Year columns become the table columns below."
        )
        st.download_button(
            "Download Excel template", template_bytes(), file_name="creditlens_template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        up = st.file_uploader("Upload filled template (.xlsx or .csv)", type=["xlsx", "csv"])
        if up is not None:
            sig = f"{up.name}-{up.size}"
            if sig != ss["last_upload"]:
                try:
                    new_df = parse_upload(up)
                    ss["base_df"] = new_df
                    ss["current_df"] = new_df.copy()
                    ss["labels"] = list(new_df.columns)
                    ss["labels_text_input"] = ", ".join(ss["labels"])
                    ss["version"] += 1
                    ss["last_upload"] = sig
                    st.success(f"Loaded {len(new_df.columns)} year(s) from {up.name}.")
                except Exception as e:
                    st.error(f"Could not read the file: {e}")

    st.text_input(
        "Year labels (oldest → latest, comma separated, max 5)", key="labels_text_input",
        help="Add or remove labels to change the number of years analysed.",
    )
    labels = [x.strip() for x in ss["labels_text_input"].split(",") if x.strip()]
    if not labels:
        st.error("Enter at least one year label.")
        st.stop()
    if len(labels) > MAX_YEARS:
        st.warning(f"Only the first {MAX_YEARS} years are used.")
        labels = labels[:MAX_YEARS]
    if len(set(labels)) != len(labels):
        st.error("Year labels must be unique.")
        st.stop()
    if labels != ss["labels"]:
        ss["base_df"] = reshape(ss["current_df"], labels)
        ss["current_df"] = ss["base_df"].copy()
        ss["labels"] = labels
        ss["version"] += 1

    st.caption(
        "Double-click a cell to edit. Bank borrowings must be included in total current liabilities. "
        "Bank borrowings and core current assets are only needed for the MPBF tab."
    )
    edited = st.data_editor(ss["base_df"], key=f"editor_{ss['version']}", num_rows="fixed")
    ss["current_df"] = edited
    df = edited.astype(float).fillna(0.0)

    # ---- sanity checks ----
    for y in labels:
        if df.loc[BANK, y] > df.loc[CL, y]:
            st.warning(f"{y}: bank borrowings exceed total current liabilities - please check.")
        if df.loc[CCA, y] > df.loc[CA, y]:
            st.warning(f"{y}: core current assets exceed total current assets - please check.")
        if df.loc[REV, y] <= 0:
            st.warning(f"{y}: revenue is zero or negative, so margin-based metrics will show N/A.")
    if (df.loc[NW] <= 0).any():
        st.info("Debt-to-Equity shows N/A in any year where net worth is zero or negative.")

    year = st.selectbox("Year to analyse", labels, index=len(labels) - 1)
    ratio_df = build_ratios(df)
    idx = labels.index(year)
    prev_year = labels[idx - 1] if idx > 0 else None

    tab1, tab2, tab3, tab4 = st.tabs(["📊 Ratios", "📈 Trend", "🏦 MPBF", "📄 Report"])

    # ---- Tab 1: ratios ----
    lines, overall = appraisal(ratio_df, year)
    with tab1:
        st.subheader(f"Credit metrics - {year}")
        cols = st.columns(4)
        for col, (m, spec) in zip(cols, RATIO_SPECS.items()):
            val = ratio_df.loc[m, year]
            lbl, icon = rate(val, spec)
            delta = None
            if prev_year is not None:
                pv = ratio_df.loc[m, prev_year]
                if not pd.isna(val) and not pd.isna(pv):
                    delta = f"{val - pv:+.2f} vs {prev_year}"
            col.metric(m, fmt(val, suffix=spec["suffix"]), delta,
                       delta_color="normal" if spec["hib"] else "inverse")
            col.caption(f"{icon} {lbl}")

        st.markdown("##### Supporting indicators")
        sc = st.columns(4)
        for col, m in zip(sc, SUPPORT_METRICS):
            col.metric(m, cell_fmt(m, ratio_df.loc[m, year], currency))

        st.markdown("##### Ratios vs. benchmark (strong threshold)")
        chart_df = pd.DataFrame(
            {
                "Actual": [ratio_df.loc[m, year] for m in ("Current Ratio", "Interest Coverage", "DSCR")],
                "Benchmark": [1.5, 3.0, 1.5],
            },
            index=["Current Ratio", "Interest Coverage", "DSCR"],
        ).fillna(0.0)
        st.bar_chart(chart_df)

        st.markdown("##### Appraisal summary")
        for ln in lines:
            st.markdown(f"- {ln}")
        st.info(overall)

        with st.expander("How the ratios are calculated"):
            st.markdown(
                """
- **Current Ratio** = Current Assets / Current Liabilities
- **Debt to Equity** = Total Debt / Net Worth
- **Interest Coverage** = EBIT / Interest Expense
- **DSCR** = (EBIT + Depreciation) / (Annual Repayments + Interest)

Rating bands (illustrative): Current Ratio ≥1.5 strong, ≥1.0 adequate; D/E ≤1 strong, ≤2 adequate;
Interest Coverage ≥3 strong, ≥1.5 adequate; DSCR ≥1.5 strong, ≥1.2 adequate.
"N/A" means the denominator is zero or negative.
                """
            )

    # ---- Tab 2: trend ----
    with tab2:
        st.subheader("Multi-year ratio table")
        shown = list(RATIO_SPECS) + SUPPORT_METRICS
        table = pd.DataFrame(
            {y: [cell_fmt(m, ratio_df.loc[m, y], currency) for m in shown] for y in labels}, index=shown
        )
        st.dataframe(table)

        if len(labels) < 2:
            st.info("Add at least two year labels above to see trend analysis.")
        else:
            first_y, last_y = labels[0], labels[-1]
            st.markdown(f"##### Direction of change: {first_y} → {last_y}")
            rows = []
            for m, hib in TREND_METRICS:
                f, l = ratio_df.loc[m, first_y], ratio_df.loc[m, last_y]
                rows.append(
                    {
                        "Metric": m,
                        first_y: cell_fmt(m, f, currency),
                        last_y: cell_fmt(m, l, currency),
                        "Change": "N/A" if pd.isna(f) or pd.isna(l) else f"{l - f:+.2f}",
                        "Trend": trend_verdict(f, l, hib),
                    }
                )
            st.dataframe(pd.DataFrame(rows).set_index("Metric"))
            st.caption("Trend is 'Stable' if the change is within 5% of the starting value. "
                       "For Debt to Equity, a fall counts as improving.")

            ch1, ch2 = st.columns(2)
            with ch1:
                st.markdown("**Liquidity & leverage**")
                st.line_chart(ratio_df.loc[["Current Ratio", "Debt to Equity"]].T)
            with ch2:
                st.markdown("**Coverage**")
                st.line_chart(ratio_df.loc[["Interest Coverage", "DSCR"]].T)
            st.markdown("**Revenue and operating profit**")
            st.bar_chart(df.loc[[REV, EBIT]].T)

    # ---- Tab 3: MPBF ----
    mpbf_rows, mpbf_meta = mpbf_assessment(df[year])
    with tab3:
        st.subheader(f"Maximum Permissible Bank Finance - {year}")
        if df.loc[BANK, year] == 0:
            st.info("No working-capital bank borrowing entered for this year, so headroom equals the full MPBF.")
        m1, m2, m3 = st.columns(3)
        m1.metric("Other current liabilities", money(mpbf_meta["OCL"], currency))
        m2.metric("Working capital gap", money(mpbf_meta["WCG"], currency))
        m3.metric("Actual net working capital", money(mpbf_meta["Actual NWC"], currency))

        mt = pd.DataFrame(
            [
                {
                    "Method": r["Method"],
                    "MPBF": money(r["MPBF"], currency),
                    "Required NWC": money(r["Required NWC"], currency),
                    "Existing bank borrowing": money(r["Existing"], currency),
                    "Headroom / (excess)": money(r["Headroom"], currency),
                    "Implied current ratio": fmt(r["Implied CR"]),
                    "Status": "✅ Within MPBF" if r["Headroom"] >= 0 else "⚠️ Exceeds MPBF",
                }
                for r in mpbf_rows
            ]
        ).set_index("Method")
        st.dataframe(mt)

        for r in mpbf_rows:
            if r["Raw negative"]:
                st.warning(f"{r['Method']}: the formula gives a negative figure, so MPBF is shown as zero.")

        st.bar_chart(
            pd.DataFrame(
                {"MPBF": [r["MPBF"] for r in mpbf_rows], "Existing bank borrowing": [r["Existing"] for r in mpbf_rows]},
                index=[r["Method"] for r in mpbf_rows],
            )
        )

        with st.expander("How MPBF is calculated"):
            st.markdown(
                """
Let **CA** = current assets, **OCL** = current liabilities other than bank borrowings,
**CCA** = core (permanent) current assets.

- **Method 1 (Tandon):** MPBF = 0.75 × (CA − OCL). Borrower funds 25% of the working capital gap.
- **Method 2 (Tandon):** MPBF = 0.75 × CA − OCL. Borrower funds 25% of current assets (current ratio ≈ 1.33).
- **Method 3 (Chore):** MPBF = 0.75 × (CA − CCA) − OCL. Core current assets are funded from long-term sources.

*Required NWC* = CA − OCL − MPBF (the margin the borrower must bring from long-term funds).
These are classic CMA-style norms used for learning and analysis; banks today may apply their own
assessment methods, so treat the output as indicative.
                """
            )

    # ---- Tab 4: report ----
    with tab4:
        st.subheader("Credit appraisal report")
        st.markdown(f"**Borrower:** {borrower or '-'}  \n**Year analysed:** {year}")
        for ln in lines:
            st.markdown(f"- {ln}")
        st.info(overall)

        if HAS_PDF:
            try:
                pdf = build_pdf(borrower, prepared_by, currency, labels, df, ratio_df, year,
                                lines, overall, mpbf_rows, mpbf_meta)
                st.download_button("Download PDF report", pdf, file_name="creditlens_report.pdf",
                                   mime="application/pdf")
            except Exception as e:
                st.error(f"Could not build the PDF: {e}")
        else:
            st.warning("PDF export needs the 'reportlab' package (add it to requirements.txt).")

        out = ratio_df.copy()
        out.index.name = "Metric"
        st.download_button("Download ratios (CSV)", out.to_csv().encode("utf-8"),
                           file_name="creditlens_ratios.csv", mime="text/csv")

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


if __name__ == "__main__":
    main()
