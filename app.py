"""
AIS -> Tax Dashboard
A local web app: upload your AIS PDF, review/edit the extracted data,
and download a formula-driven Excel tax dashboard for FY 2025-26 (AY 2026-27).

Run with:  streamlit run app.py
"""
import tempfile
import os
import re

import pandas as pd
import streamlit as st

from ais_pdf_parser import parse_ais_pdf
from workbook_builder import build_workbook, compute_cg_summary, recommend_itr_form


st.set_page_config(page_title="AIS Tax Dashboard", page_icon="📊", layout="wide")


def fy_to_ay(fy):
    """'2025-26' -> '2026-27'"""
    m = re.match(r"(\d{4})-(\d{2})", fy or "")
    if not m:
        return ""
    start = int(m.group(1))
    return f"{start+1}-{str(start+2)[-2:]}"


def colored(val, fmt="{:,.2f}"):
    color = "green" if val >= 0 else "red"
    return f":{color}[Rs. {fmt.format(val)}]"


st.title("📊 AIS \u2192 Tax Dashboard")
st.caption(
    "Upload your Annual Information Statement (AIS) PDF from the Income Tax e-filing / Compliance Portal. "
    "This app extracts your salary, dividends, interest and capital gains, lets you review and correct anything "
    "before generating the dashboard, and produces a formula-driven Excel workbook with your minimum-tax "
    "computation for FY 2025-26 (AY 2026-27)."
)

with st.sidebar:
    st.header("About")
    st.markdown(
        "- Runs **entirely on your machine** - your AIS never leaves your computer.\n"
        "- Built for **FY 2025-26 / AY 2026-27** tax rules (post Budget 2024 capital gains rates, "
        "Budget 2025 new-regime slabs).\n"
        "- The output Excel is **formula-driven** - every figure traces back to a raw-data cell you can correct."
    )
    st.divider()
    st.markdown(
        "**Steps:**\n"
        "1. Upload AIS PDF\n"
        "2. Review/edit extracted data\n"
        "3. Set regime, age, deductions\n"
        "4. Check the live summary & ITR form\n"
        "5. Generate & download the Excel dashboard"
    )

uploaded = st.file_uploader("Upload your AIS PDF", type=["pdf"])

if uploaded is None:
    st.info(
        "Download your AIS from the [Income Tax e-filing portal](https://www.incometax.gov.in) "
        "\u2192 Services \u2192 Annual Information Statement (AIS) \u2192 Download as PDF, then upload it here."
    )
    st.stop()

# Parse once per uploaded file
if st.session_state.get("uploaded_name") != uploaded.name:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
        tmp.write(uploaded.getvalue())
        tmp_path = tmp.name
    try:
        with st.spinner("Parsing AIS PDF..."):
            data = parse_ais_pdf(tmp_path)
    finally:
        os.unlink(tmp_path)
    st.session_state["parsed_data"] = data
    st.session_state["uploaded_name"] = uploaded.name

data = st.session_state["parsed_data"]
assessee = data.get("assessee", {})

st.success(
    f"Parsed AIS for **{assessee.get('name', '(name not found)')}** "
    f"(PAN: {assessee.get('pan', '?')}), Financial Year **{assessee.get('fy', '?')}**. "
    f"Found {len(data['salary'])} salary entr{'y' if len(data['salary'])==1 else 'ies'}, "
    f"{len(data['dividends'])} dividend entries, {len(data['interest'])} interest entries, "
    f"and {len(data['cg_transactions'])} capital gains transactions."
)
if not data["cg_transactions"]:
    st.warning(
        "No capital gains transactions were detected. If your AIS does contain SFT-17/SFT-18 sale transactions, "
        "the PDF layout may differ slightly from what this parser expects - you can still proceed (an empty CG "
        "section will be included), or let me know so the parser can be extended."
    )

# ---------------------------------------------------------------------------
# 1. Regime, age, deductions
# ---------------------------------------------------------------------------
st.header("1. Regime & Deductions")
col1, col2, col3 = st.columns(3)
with col1:
    regime = st.selectbox(
        "Tax Regime declared to employer for TDS",
        ["New Regime", "Old Regime"],
        help="This sets the default in the workbook's Inputs sheet. The workbook computes BOTH regimes "
             "side-by-side regardless, so you can pick whichever gives the lower tax when filing.",
    )
with col2:
    age_category = st.selectbox(
        "Age Category (for Old Regime slab)",
        ["Below 60 years", "60 to 80 years", "Above 80 years"],
    )
with col3:
    default_ay = fy_to_ay(assessee.get("fy", "")) or "2026-27"
    ay = st.text_input("Assessment Year", value=default_ay)

deduction_80c = deduction_80d = deduction_80ccd1b = deduction_other_via = 0
if regime == "Old Regime":
    st.subheader("Chapter VI-A Deductions (Old Regime only)")
    d1, d2, d3, d4 = st.columns(4)
    deduction_80c = d1.number_input("Section 80C (max 1,50,000)", min_value=0, value=0, step=1000)
    deduction_80d = d2.number_input("Section 80D", min_value=0, value=0, step=1000)
    deduction_80ccd1b = d3.number_input("Section 80CCD(1B) (max 50,000)", min_value=0, value=0, step=1000)
    deduction_other_via = d4.number_input("Other VI-A (80E/80G/etc.)", min_value=0, value=0, step=1000)

# ---------------------------------------------------------------------------
# 2. Salary
# ---------------------------------------------------------------------------
st.header("2. Salary")
salary_df = pd.DataFrame(data["salary"]) if data["salary"] else pd.DataFrame(
    [{"employer": "", "gross_salary": 0.0, "tds": 0.0}]
)
salary_df = st.data_editor(
    salary_df,
    column_config={
        "employer": st.column_config.TextColumn("Employer"),
        "gross_salary": st.column_config.NumberColumn("Gross Salary (Rs.)", format="%.2f"),
        "tds": st.column_config.NumberColumn("TDS Deducted u/s 192 (Rs.)", format="%.2f",
                                              help="AIS often shows Rs.0 here even if TDS was deducted - "
                                                   "correct this from your Form 16 if needed."),
    },
    num_rows="dynamic",
    use_container_width=True,
    key="salary_editor",
)

# ---------------------------------------------------------------------------
# 3. Dividend Income
# ---------------------------------------------------------------------------
st.header("3. Dividend Income")
div_df = pd.DataFrame(data["dividends"]) if data["dividends"] else pd.DataFrame([{"source": "", "amount": 0.0}])
div_df = st.data_editor(
    div_df,
    column_config={
        "source": st.column_config.TextColumn("Source / Company", width="large"),
        "amount": st.column_config.NumberColumn("Amount (Rs.)", format="%.2f"),
    },
    num_rows="dynamic",
    use_container_width=True,
    key="div_editor",
    height=min(38 * (len(div_df) + 1) + 3, 400),
)
st.markdown(f"**Total Dividend Income:** Rs. {div_df['amount'].sum():,.2f}")

# ---------------------------------------------------------------------------
# 4. Interest Income
# ---------------------------------------------------------------------------
st.header("4. Interest Income")
int_df = pd.DataFrame(data["interest"]) if data["interest"] else pd.DataFrame(
    [{"source": "", "type": "Savings", "amount": 0.0}]
)
int_df = st.data_editor(
    int_df,
    column_config={
        "source": st.column_config.TextColumn("Source / Bank", width="large"),
        "type": st.column_config.SelectboxColumn("Type", options=["Savings", "Term Deposit"]),
        "amount": st.column_config.NumberColumn("Amount (Rs.)", format="%.2f"),
    },
    num_rows="dynamic",
    use_container_width=True,
    key="int_editor",
)
st.markdown(f"**Total Interest Income:** Rs. {int_df['amount'].sum():,.2f}")

# ---------------------------------------------------------------------------
# 5. Capital Gains Transactions
# ---------------------------------------------------------------------------
st.header("5. Capital Gains Transactions")
st.caption(
    "Review each transaction below. 'ST' = Short Term (Sec 111A), 'LT' = Long Term (Sec 112A). "
    "Edit Sale Consideration / Cost of Acquisition / Asset Type if anything looks wrong - the summary "
    "below updates live."
)

if data["cg_transactions"]:
    cg_df = pd.DataFrame(data["cg_transactions"])[
        ["date", "source", "security", "asset_type", "sale_consideration", "cost_of_acquisition"]
    ]
else:
    cg_df = pd.DataFrame(
        [{"date": "", "source": "", "security": "", "asset_type": "ST",
          "sale_consideration": 0.0, "cost_of_acquisition": 0.0}]
    )

cg_df_edit = st.data_editor(
    cg_df,
    column_config={
        "date": st.column_config.TextColumn("Date"),
        "source": st.column_config.TextColumn("Source"),
        "security": st.column_config.TextColumn("Security / Fund", width="large"),
        "asset_type": st.column_config.SelectboxColumn("Asset Type", options=["ST", "LT"]),
        "sale_consideration": st.column_config.NumberColumn("Sale Consideration (Rs.)", format="%.2f"),
        "cost_of_acquisition": st.column_config.NumberColumn("Cost of Acquisition (Rs.)", format="%.2f"),
    },
    num_rows="dynamic",
    use_container_width=True,
    height=420,
    key="cg_editor",
)

cg_records = cg_df_edit.to_dict("records")
cg_summary = compute_cg_summary(cg_records)

# Live preview with gain/loss coloring
preview_df = cg_df_edit.copy()
preview_df["gain_loss"] = preview_df["sale_consideration"] - preview_df["cost_of_acquisition"]
with st.expander("Preview with Gain/(Loss) highlighted (green = gain, red = loss)"):
    def _row_color(row):
        color = "color: green" if row["gain_loss"] >= 0 else "color: red"
        return [color] * len(row)

    st.dataframe(
        preview_df.style.apply(_row_color, axis=1).format(
            {"sale_consideration": "{:,.2f}", "cost_of_acquisition": "{:,.2f}", "gain_loss": "{:,.2f}"}
        ),
        use_container_width=True,
        height=400,
    )

# ---------------------------------------------------------------------------
# 6. Live Summary & ITR Form
# ---------------------------------------------------------------------------
st.header("6. Capital Gains Summary & ITR Form")

c1, c2, c3, c4 = st.columns(4)
c1.markdown(f"**Gross STCG (111A):**\n\n{colored(cg_summary['gross_stcg'])}")
c2.markdown(f"**Gross LTCG (112A):**\n\n{colored(cg_summary['gross_ltcg'])}")
c3.markdown(f"**Taxable STCG (after set-off):**\n\n{colored(cg_summary['stcg_taxable'])}")
c4.markdown(f"**Taxable LTCG (after set-off & Rs.1.25L exemption):**\n\n{colored(cg_summary['ltcg_taxable'])}")

if cg_summary["stcl_cf"] > 0 or cg_summary["ltcl_cf"] > 0:
    st.markdown(
        f"**Losses to carry forward:** "
        f"STCL = {colored(cg_summary['stcl_cf'])} | LTCL = {colored(cg_summary['ltcl_cf'])}"
    )

st.markdown(f"**Tax on Capital Gains (before cess):** {colored(cg_summary['total_cg_tax'])}")

itr_form, itr_reason = recommend_itr_form(
    cg_summary["gross_stcg"], cg_summary["gross_ltcg"], cg_summary["stcl_cf"], cg_summary["ltcl_cf"]
)
st.info(f"**Recommended ITR Form: {itr_form}**\n\n{itr_reason}")

# ---------------------------------------------------------------------------
# 7. Generate workbook
# ---------------------------------------------------------------------------
st.header("7. Generate Your Tax Dashboard")

if st.button("📊 Generate Excel Dashboard", type="primary"):
    final_data = {
        "assessee": assessee,
        "salary": salary_df.to_dict("records"),
        "dividends": div_df.to_dict("records"),
        "interest": int_df.to_dict("records"),
        "cg_transactions": cg_records,
    }
    inputs = {
        "regime": regime,
        "age_category": age_category,
        "fy": assessee.get("fy", ""),
        "ay": ay,
        "deduction_80c": deduction_80c,
        "deduction_80d": deduction_80d,
        "deduction_80ccd1b": deduction_80ccd1b,
        "deduction_other_via": deduction_other_via,
    }
    with st.spinner("Building workbook..."):
        excel_bytes = build_workbook(final_data, inputs)

    pan = assessee.get("pan", "AIS")
    st.download_button(
        "\u2b07\ufe0f Download Tax_Dashboard.xlsx",
        data=excel_bytes,
        file_name=f"Tax_Dashboard_{pan}_AY{ay}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
    st.success(
        "Workbook generated! Open it in Excel - start with '1.Inputs' to confirm your regime/deductions, "
        "then '6.Tax Computation' for the full breakup and '7.Filing Checklist' for exactly what to enter "
        "on the Income Tax portal."
    )
