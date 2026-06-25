"""
Builds the Tax Dashboard Excel workbook from parsed AIS data + user inputs.
Returns the workbook as bytes (for Streamlit download).
"""
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

# ---------- Common styles ----------
FONT = "Arial"
TITLE_FONT = Font(name=FONT, size=14, bold=True, color="FFFFFF")
TITLE_FILL = PatternFill("solid", start_color="1F4E78")
HEADER_FONT = Font(name=FONT, size=10, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", start_color="2E75B6")
SUBHEADER_FONT = Font(name=FONT, size=10, bold=True, color="1F4E78")
SUBHEADER_FILL = PatternFill("solid", start_color="D9E1F2")
INPUT_FONT = Font(name=FONT, size=10, color="0000FF")
CALC_FONT = Font(name=FONT, size=10, color="000000")
LINK_FONT = Font(name=FONT, size=10, color="0070C0")
LABEL_FONT = Font(name=FONT, size=10, bold=False)
TOTAL_FONT = Font(name=FONT, size=10, bold=True)
NOTE_FONT = Font(name=FONT, size=9, italic=True, color="808080")
INPUT_FILL = PatternFill("solid", start_color="FFFFCC")
TOTAL_FILL = PatternFill("solid", start_color="D9E1F2")
RESULT_FILL = PatternFill("solid", start_color="C6E0B4")
thin = Side(border_style="thin", color="B0B0B0")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

CUR = '#,##0.00;-#,##0.00;"-"'      # signed format (no parentheses - color communicates loss)
CUR0 = '#,##0;-#,##0;"-"'

GREEN_FONT = Font(name=FONT, size=10, color="006100")
RED_FONT = Font(name=FONT, size=10, color="9C0006")
GREEN_FILL = PatternFill("solid", start_color="C6EFCE")
RED_FILL = PatternFill("solid", start_color="FFC7CE")


def title(ws, text, span=8):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    c = ws.cell(row=1, column=1, value=text)
    c.font = TITLE_FONT
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24


def header_row(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER


def gain_loss_cf(ws, cell_range):
    """Apply green-for-gain / red-for-loss conditional formatting to a cell range."""
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="greaterThan", formula=["0"], font=GREEN_FONT)
    )
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT)
    )


def loss_amount_cf(ws, cell_range):
    """For 'amount of loss to carry forward' style cells: red if >0 (i.e. there IS a loss)."""
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="greaterThan", formula=["0"], font=RED_FONT, fill=RED_FILL)
    )


def recommend_itr_form(gross_stcg, gross_ltcg, stcl_cf, ltcl_cf):
    """Returns (form_name, reason_text)."""
    if gross_stcg != 0 or stcl_cf > 0 or ltcl_cf > 0:
        return ("ITR-2", (
            "You have Short-Term Capital Gains/Losses (Sec 111A) and/or capital losses to carry forward. "
            "ITR-1 and ITR-4 do not support these - ITR-2 is required."
        ))
    if gross_ltcg > 125000:
        return ("ITR-2", (
            f"Your gross LTCG u/s 112A (Rs.{gross_ltcg:,.0f}) exceeds the Rs.1,25,000 threshold up to which "
            "ITR-1/ITR-4 are allowed to report LTCG. ITR-2 is required."
        ))
    if gross_ltcg > 0:
        return ("ITR-1 (Sahaj)", (
            "Your LTCG u/s 112A is within Rs.1,25,000, you have no STCG and no carry-forward capital losses - "
            "ITR-1 can report this LTCG directly (since AY 2025-26). ITR-2 remains an option if you prefer."
        ))
    return ("ITR-1 (Sahaj)", (
        "No capital gains transactions found in your AIS - ITR-1 (Sahaj) should suffice for salary + other "
        "sources income, subject to the usual ITR-1 conditions (resident individual, total income up to "
        "Rs.50 lakh, only one house property, no foreign assets/income, no agricultural income above Rs.5,000)."
    ))


def compute_cg_summary(cg_transactions):
    """Mirrors the Excel set-off logic in '5.CG Summary' - used by the Streamlit app
    to show live totals as the user edits transactions, before generating the workbook."""
    gross_stcg = sum(t["sale_consideration"] - t["cost_of_acquisition"] for t in cg_transactions if t["asset_type"] == "ST")
    gross_ltcg = sum(t["sale_consideration"] - t["cost_of_acquisition"] for t in cg_transactions if t["asset_type"] == "LT")

    stcg_taxable = max(gross_stcg, 0)
    if gross_ltcg <= 0:
        ltcg_before_exempt = 0
    elif gross_stcg < 0:
        ltcg_before_exempt = max(0, gross_ltcg + gross_stcg)
    else:
        ltcg_before_exempt = gross_ltcg

    ltcg_taxable = max(0, ltcg_before_exempt - 125000)

    if gross_stcg >= 0:
        stcl_cf = 0
        ltcl_cf = -gross_ltcg if gross_ltcg < 0 else 0
    else:
        if gross_ltcg >= 0:
            remaining = gross_ltcg + gross_stcg
            stcl_cf = max(0, -remaining)
            ltcl_cf = 0
        else:
            stcl_cf = -gross_stcg
            ltcl_cf = -gross_ltcg

    tax_stcg = stcg_taxable * 0.20
    tax_ltcg = ltcg_taxable * 0.125

    return {
        "gross_stcg": gross_stcg, "gross_ltcg": gross_ltcg,
        "stcg_taxable": stcg_taxable, "ltcg_taxable": ltcg_taxable,
        "stcl_cf": stcl_cf, "ltcl_cf": ltcl_cf,
        "tax_stcg": tax_stcg, "tax_ltcg": tax_ltcg,
        "total_cg_tax": tax_stcg + tax_ltcg,
    }


print("Setup complete")


def build_workbook(data, inputs):
    wb = Workbook()
    assessee = data.get("assessee", {})

    # ===================================================================
    # SHEET 1: INPUTS
    # ===================================================================
    ws = wb.active
    ws.title = "1.Inputs"
    title(ws, "INPUTS - Fill in / edit the YELLOW cells", span=4)
    ws.column_dimensions['A'].width = 48
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 3
    ws.column_dimensions['D'].width = 60

    def label_input(ws, row, label, value, fmt=None, note=None, dv=None):
        a = ws.cell(row=row, column=1, value=label)
        a.font = LABEL_FONT
        b = ws.cell(row=row, column=2, value=value)
        b.font = INPUT_FONT
        b.fill = INPUT_FILL
        b.border = BORDER
        b.alignment = Alignment(horizontal="center")
        if fmt:
            b.number_format = fmt
        if note:
            n = ws.cell(row=row, column=4, value=note)
            n.font = NOTE_FONT
            n.alignment = Alignment(wrap_text=True, vertical="center")
        if dv:
            dv.add(b)
            ws.add_data_validation(dv)
        return b

    r = 3
    ws.cell(row=r, column=1, value="Assessee Details").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    label_input(ws, r, "Assessee Name", assessee.get("name", "")); r += 1
    label_input(ws, r, "PAN", assessee.get("pan", "")); r += 1
    label_input(ws, r, "Financial Year", inputs.get("fy", assessee.get("fy", ""))); r += 1
    label_input(ws, r, "Assessment Year", inputs.get("ay", "")); r += 1
    label_input(ws, r, "Date of Birth", assessee.get("dob", "")); r += 1
    ROW_AGE = r
    dv_age = DataValidation(type="list", formula1='"Below 60 years,60 to 80 years,Above 80 years"', allow_blank=False)
    label_input(ws, r, "Age Category (for Old Regime slab - determines basic exemption)",
                 inputs.get("age_category", "Below 60 years"),
                 note="Change if you are 60+ as of the end of the financial year.", dv=dv_age)
    r += 2

    ws.cell(row=r, column=1, value="Regime Selection").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    ROW_REGIME = r
    dv_regime = DataValidation(type="list", formula1='"Old Regime,New Regime"', allow_blank=False)
    label_input(ws, r, "Tax Regime declared to employer for TDS (Form 12BAA / declaration)",
                 inputs.get("regime", "New Regime"),
                 note="The 'Tax Computation' sheet shows YOUR result based on this, plus a side-by-side "
                      "comparison of BOTH regimes so you can see which gives the lower tax (you may choose "
                      "either regime at the time of filing your ITR if you have no business income).",
                 dv=dv_regime)
    r += 2

    ws.cell(row=r, column=1, value="Deductions - applicable ONLY under Old Regime (Chapter VI-A)").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    ROW_80C = r
    label_input(ws, r, "Section 80C (LIC / PPF / ELSS / EPF / Tuition fee, etc.)", inputs.get("deduction_80c", 0), CUR0,
                 note="Max allowed Rs.1,50,000."); r += 1
    ROW_80D = r
    label_input(ws, r, "Section 80D (Health insurance premium)", inputs.get("deduction_80d", 0), CUR0,
                 note="Max Rs.25,000 (non-senior) / Rs.50,000 (senior citizen)."); r += 1
    ROW_80CCD1B = r
    label_input(ws, r, "Section 80CCD(1B) (Additional NPS contribution)", inputs.get("deduction_80ccd1b", 0), CUR0,
                 note="Max Rs.50,000, over and above 80C."); r += 1
    ROW_OTHERVIA = r
    label_input(ws, r, "Other Chapter VI-A deductions (80E / 80G / 80GG / 80EEB etc.)", inputs.get("deduction_other_via", 0), CUR0); r += 1
    r += 1

    ws.cell(row=r, column=1, value="Auto-computed reference values (do not edit)").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    ROW_BASICEXEMPT = r
    a = ws.cell(row=r, column=1, value="Old Regime basic exemption limit (per Age Category)")
    a.font = LABEL_FONT
    b = ws.cell(row=r, column=2,
                value=f'=IF(B{ROW_AGE}="Below 60 years",250000,IF(B{ROW_AGE}="60 to 80 years",300000,500000))')
    b.font = CALC_FONT; b.number_format = CUR0; b.border = BORDER
    b.alignment = Alignment(horizontal="center")
    r += 2

    note = ws.cell(row=r, column=1,
        value=("Notes: (1) This workbook is built for FY 2025-26 / AY 2026-27 tax rules (post Budget 2024 capital-gains rates "
               "and Budget 2025 new-regime slabs). (2) All amounts auto-extracted from your AIS are placed in the raw-data "
               "sheets (Salary, Other Income, CG Transactions) - if any figure looks incorrect, correct it directly in that "
               "sheet and every downstream calculation updates automatically. Gains are shown in GREEN, losses in RED. "
               "(3) Surcharge will be Rs.Nil for incomes under Rs.50 lakh."))
    note.font = NOTE_FONT
    note.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=1, end_row=r+3, end_column=4)

    INPUTS = "'1.Inputs'"
    REF_REGIME = f"{INPUTS}!B{ROW_REGIME}"
    REF_AGE = f"{INPUTS}!B{ROW_AGE}"
    REF_80C = f"{INPUTS}!B{ROW_80C}"
    REF_80D = f"{INPUTS}!B{ROW_80D}"
    REF_80CCD1B = f"{INPUTS}!B{ROW_80CCD1B}"
    REF_OTHERVIA = f"{INPUTS}!B{ROW_OTHERVIA}"
    REF_BASICEXEMPT = f"{INPUTS}!B{ROW_BASICEXEMPT}"

    # ===================================================================
    # SHEET 2: SALARY (Raw Data)
    # ===================================================================
    ws = wb.create_sheet("2.Salary")
    title(ws, "RAW DATA - SALARY (from AIS Part B1 / B7)", span=4)
    for col, w in zip("ABCD", [42, 18, 18, 14]):
        ws.column_dimensions[col].width = w
    header_row(ws, 3, ["Employer", "Gross Salary (Rs.)", "TDS Deducted (Sec 192) (Rs.)", ""])

    r = 4
    salary_list = data.get("salary", []) or [{"employer": "(no salary income found)", "gross_salary": 0, "tds": 0}]
    for s in salary_list:
        ws.cell(row=r, column=1, value=s["employer"]).font = LABEL_FONT
        c2 = ws.cell(row=r, column=2, value=s["gross_salary"]); c2.font = INPUT_FONT; c2.fill = INPUT_FILL; c2.number_format = CUR0
        c3 = ws.cell(row=r, column=3, value=s["tds"]); c3.font = INPUT_FONT; c3.fill = INPUT_FILL; c3.number_format = CUR0
        for col in range(1, 4):
            ws.cell(row=r, column=col).border = BORDER
        r += 1
    ws.cell(row=r, column=1, value="TOTAL").font = TOTAL_FONT
    ws.cell(row=r, column=1).fill = TOTAL_FILL
    for col in "BC":
        c = ws.cell(row=r, column=ws[col+'1'].column, value=f"=SUM({col}4:{col}{r-1})")
        c.font = TOTAL_FONT; c.fill = TOTAL_FILL; c.number_format = CUR0; c.border = BORDER
    ROW_SALARY_TOTAL = r
    SALARY = "'2.Salary'"
    REF_GROSS_SALARY = f"{SALARY}!B{ROW_SALARY_TOTAL}"
    REF_TDS_SALARY = f"{SALARY}!C{ROW_SALARY_TOTAL}"
    r += 2
    note = ws.cell(row=r, column=1, value=("Source: AIS Part B1 (TDS-192 Salary received). If TDS shows Rs.0 but was actually "
                                             "deducted (common when AIS hasn't synced with Form 16/26AS yet), correct the "
                                             "figure here using your Form 16."))
    note.font = NOTE_FONT
    note.alignment = Alignment(wrap_text=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)

    # ===================================================================
    # SHEET 3: OTHER INCOME (Dividends + Interest) - Raw Data
    # ===================================================================
    ws = wb.create_sheet("3.OtherIncome")
    title(ws, "RAW DATA - DIVIDEND & INTEREST INCOME (from AIS Part B1 / B2)", span=4)
    for col, w in zip("ABCD", [50, 16, 16, 50]):
        ws.column_dimensions[col].width = w

    r = 3
    ws.cell(row=r, column=1, value="Dividend Income (Schedule OS)").font = SUBHEADER_FONT
    for col in "AB":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    header_row(ws, r, ["Source / Company", "Amount (Rs.)"])
    r += 1
    DIV_START = r
    dividends = data.get("dividends", []) or [{"source": "(no dividend income found)", "amount": 0}]
    for d in dividends:
        a = ws.cell(row=r, column=1, value=d["source"]); a.font = LABEL_FONT; a.border = BORDER
        b = ws.cell(row=r, column=2, value=d["amount"]); b.font = INPUT_FONT; b.fill = INPUT_FILL; b.number_format = CUR0; b.border = BORDER
        r += 1
    DIV_END = r - 1
    ws.cell(row=r, column=1, value="TOTAL DIVIDEND INCOME").font = TOTAL_FONT
    ws.cell(row=r, column=1).fill = TOTAL_FILL
    tc = ws.cell(row=r, column=2, value=f"=SUM(B{DIV_START}:B{DIV_END})")
    tc.font = TOTAL_FONT; tc.fill = TOTAL_FILL; tc.number_format = CUR0; tc.border = BORDER
    ROW_DIV_TOTAL = r
    r += 2

    ws.cell(row=r, column=1, value="Interest Income (Schedule OS)").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    header_row(ws, r, ["Source / Bank", "Type", "Amount (Rs.)"])
    r += 1
    INT_START = r
    interest_rows = data.get("interest", []) or [{"source": "(no interest income found)", "type": "Savings", "amount": 0}]
    for it in interest_rows:
        a = ws.cell(row=r, column=1, value=it["source"]); a.font = LABEL_FONT; a.border = BORDER
        t = ws.cell(row=r, column=2, value=it["type"]); t.font = LABEL_FONT; t.border = BORDER; t.alignment = Alignment(horizontal="center")
        b = ws.cell(row=r, column=3, value=it["amount"]); b.font = INPUT_FONT; b.fill = INPUT_FILL; b.number_format = CUR0; b.border = BORDER
        r += 1
    INT_END = r - 1
    ws.cell(row=r, column=1, value="Total Savings Bank Interest (for 80TTA, Old Regime)").font = TOTAL_FONT
    ws.cell(row=r, column=1).fill = TOTAL_FILL
    ws.cell(row=r, column=2).fill = TOTAL_FILL
    sb = ws.cell(row=r, column=3, value=f'=SUMIF(B{INT_START}:B{INT_END},"Savings",C{INT_START}:C{INT_END})')
    sb.font = TOTAL_FONT; sb.fill = TOTAL_FILL; sb.number_format = CUR0; sb.border = BORDER
    ROW_SB_INTEREST = r
    r += 1
    ws.cell(row=r, column=1, value="TOTAL INTEREST INCOME").font = TOTAL_FONT
    ws.cell(row=r, column=1).fill = TOTAL_FILL
    ws.cell(row=r, column=2).fill = TOTAL_FILL
    ti = ws.cell(row=r, column=3, value=f"=SUM(C{INT_START}:C{INT_END})")
    ti.font = TOTAL_FONT; ti.fill = TOTAL_FILL; ti.number_format = CUR0; ti.border = BORDER
    ROW_INT_TOTAL = r
    r += 2
    note = ws.cell(row=r, column=1, value=("Source: AIS Part B1 (TDS-194 Dividend received) and Part B2 (SFT-015 Dividend income, "
                                             "SFT-016(SB) Savings interest, SFT-016(TD) Term Deposit interest)."))
    note.font = NOTE_FONT
    note.alignment = Alignment(wrap_text=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)

    OI = "'3.OtherIncome'"
    REF_DIV_TOTAL = f"{OI}!B{ROW_DIV_TOTAL}"
    REF_SB_INTEREST = f"{OI}!C{ROW_SB_INTEREST}"
    REF_INT_TOTAL = f"{OI}!C{ROW_INT_TOTAL}"

    # ===================================================================
    # SHEET 4: CAPITAL GAINS TRANSACTIONS (Raw Data)
    # ===================================================================
    ws = wb.create_sheet("4.CG Transactions")
    title(ws, "RAW DATA - SALE OF SECURITIES / EQUITY MUTUAL FUND UNITS (from AIS Part B2, SFT-17 & SFT-18)", span=7)
    for col, w in zip("ABCDEFG", [6, 26, 42, 12, 16, 18, 14]):
        ws.column_dimensions[col].width = w
    header_row(ws, 3, ["Sr.", "Source", "Security / Fund", "Asset Type\n(ST/LT)",
                        "Sale Consideration (Rs.)", "Cost of Acquisition (Rs.)", "Gain / Loss (Rs.)"])

    r = 4
    CG_START = r
    cg_transactions = data.get("cg_transactions", [])
    for i, t in enumerate(cg_transactions, start=1):
        ws.cell(row=r, column=1, value=i).font = LABEL_FONT
        ws.cell(row=r, column=2, value=t["source"]).font = LABEL_FONT
        ws.cell(row=r, column=3, value=t["security"]).font = LABEL_FONT
        atc = ws.cell(row=r, column=4, value=t["asset_type"])
        atc.font = INPUT_FONT; atc.fill = INPUT_FILL; atc.alignment = Alignment(horizontal="center")
        sc_c = ws.cell(row=r, column=5, value=t["sale_consideration"])
        sc_c.font = INPUT_FONT; sc_c.fill = INPUT_FILL; sc_c.number_format = CUR
        coa_c = ws.cell(row=r, column=6, value=t["cost_of_acquisition"])
        coa_c.font = INPUT_FONT; coa_c.fill = INPUT_FILL; coa_c.number_format = CUR
        gain_c = ws.cell(row=r, column=7, value=f"=E{r}-F{r}")
        gain_c.font = CALC_FONT; gain_c.number_format = CUR
        for col in range(1, 8):
            ws.cell(row=r, column=col).border = BORDER
        r += 1
    CG_END = r - 1
    if CG_END < CG_START:
        # no transactions - add an empty placeholder row so SUMIF ranges remain valid
        for col in range(1, 8):
            ws.cell(row=CG_START, column=col).border = BORDER
        CG_END = CG_START

    gain_loss_cf(ws, f"G{CG_START}:G{CG_END}")

    ws.cell(row=r, column=2, value="TOTALS").font = TOTAL_FONT
    for col in "ABCD":
        ws[f"{col}{r}"].fill = TOTAL_FILL

    st_total_c = ws.cell(row=r+1, column=2, value="Net Short-Term Capital Gain/Loss - Section 111A")
    st_total_c.font = TOTAL_FONT
    st_val = ws.cell(row=r+1, column=7, value=f'=SUMIF(D{CG_START}:D{CG_END},"ST",G{CG_START}:G{CG_END})')
    st_val.font = TOTAL_FONT; st_val.fill = RESULT_FILL; st_val.number_format = CUR; st_val.border = BORDER
    ROW_STCG_TOTAL = r + 1

    lt_total_c = ws.cell(row=r+2, column=2, value="Net Long-Term Capital Gain/Loss - Section 112A")
    lt_total_c.font = TOTAL_FONT
    lt_val = ws.cell(row=r+2, column=7, value=f'=SUMIF(D{CG_START}:D{CG_END},"LT",G{CG_START}:G{CG_END})')
    lt_val.font = TOTAL_FONT; lt_val.fill = RESULT_FILL; lt_val.number_format = CUR; lt_val.border = BORDER
    ROW_LTCG_TOTAL = r + 2

    gain_loss_cf(ws, f"G{ROW_STCG_TOTAL}:G{ROW_LTCG_TOTAL}")

    note = ws.cell(row=r+4, column=1, value=(
        "Source: AIS Part B2 - SFT-17-LES(M) Sale of listed equity shares and SFT-18-EMF(M) Sale of equity-oriented "
        "mutual fund units. Gain/(Loss) = Sale Consideration - Cost of Acquisition for each transaction (GREEN = gain, "
        "RED = loss). 'ST' = Short Term (taxable u/s 111A @ 20%), 'LT' = Long Term (taxable u/s 112A @ 12.5% after "
        "Rs.1,25,000 exemption). If a row looks incorrect, fix the Sale Consideration / Cost of Acquisition / Asset "
        "Type cells directly - everything downstream recalculates."))
    note.font = NOTE_FONT
    note.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r+4, start_column=1, end_row=r+7, end_column=7)
    ws.freeze_panes = "A4"

    CGT = "'4.CG Transactions'"
    REF_GROSS_STCG = f"{CGT}!G{ROW_STCG_TOTAL}"
    REF_GROSS_LTCG = f"{CGT}!G{ROW_LTCG_TOTAL}"

    # ===================================================================
    # SHEET 5: CG SUMMARY (Set-off & Special Rate Tax Computation)
    # ===================================================================
    ws = wb.create_sheet("5.CG Summary")
    title(ws, "CAPITAL GAINS - LOSS SET-OFF & SPECIAL RATE TAX COMPUTATION", span=4)
    for col, w in zip("ABCD", [55, 18, 18, 55]):
        ws.column_dimensions[col].width = w

    def calc_row(ws, r, label, formula, fmt=CUR, bold=False, fill=None, note=None, link=False):
        a = ws.cell(row=r, column=1, value=label)
        a.font = TOTAL_FONT if bold else LABEL_FONT
        b = ws.cell(row=r, column=2, value=formula)
        b.font = LINK_FONT if link else (TOTAL_FONT if bold else CALC_FONT)
        b.number_format = fmt
        b.border = BORDER
        if fill:
            a.fill = fill; b.fill = fill
        if note:
            n = ws.cell(row=r, column=4, value=note)
            n.font = NOTE_FONT
            n.alignment = Alignment(wrap_text=True, vertical="center")
        return b

    r = 3
    ws.cell(row=r, column=1, value="Step 1: Gross capital gains/losses for the year").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    ROW_S = r
    calc_row(ws, r, "Gross Short-Term Capital Gain/Loss - Sec 111A (S)", f"={REF_GROSS_STCG}", link=True,
             note="Linked from '4.CG Transactions' sheet total. GREEN = net gain, RED = net loss."); r += 1
    ROW_L = r
    calc_row(ws, r, "Gross Long-Term Capital Gain/Loss - Sec 112A (L)", f"={REF_GROSS_LTCG}", link=True,
             note="Linked from '4.CG Transactions' sheet total. GREEN = net gain, RED = net loss."); r += 1
    gain_loss_cf(ws, f"B{ROW_S}:B{ROW_L}")
    r += 1

    ws.cell(row=r, column=1, value="Step 2: Inter-head set-off of losses (Sec 70)").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    ROW_STCG_TAXABLE = r
    calc_row(ws, r, "STCG taxable u/s 111A (after set-off)",
             f"=MAX(B{ROW_S},0)", bold=True,
             note="A short-term loss can never remain 'taxable' as STCG - if S is negative, it gets used below to reduce LTCG."); r += 1
    ROW_LTCG_BEFORE_EXEMPT = r
    calc_row(ws, r, "LTCG taxable u/s 112A before Rs.1,25,000 exemption (after set-off)",
             f"=IF(B{ROW_L}<=0,0,IF(B{ROW_S}<0,MAX(0,B{ROW_L}+B{ROW_S}),B{ROW_L}))", bold=True,
             note=("Logic: if LTCG itself is a loss, it cannot be set off against STCG and is carried forward (taxable LTCG = 0). "
                   "If STCG is a loss and LTCG is a gain, the STCG loss is first set off against LTCG (Sec 70(2)/(3)).")); r += 1
    r += 1

    ws.cell(row=r, column=1, value="Step 3: LTCG exemption & final taxable amounts").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    ROW_LTCG_EXEMPT = r
    calc_row(ws, r, "Less: Exemption u/s 112A (up to Rs.1,25,000 per year)", 125000, fmt=CUR0,
             note="Statutory exemption for AY 2026-27. This cell is an input (blue) in case the limit changes in future years.")
    ws.cell(row=r, column=2).font = INPUT_FONT
    ws.cell(row=r, column=2).fill = INPUT_FILL
    r += 1
    ROW_LTCG_TAXABLE = r
    calc_row(ws, r, "LTCG taxable u/s 112A (after exemption)",
             f"=MAX(0,B{ROW_LTCG_BEFORE_EXEMPT}-B{ROW_LTCG_EXEMPT})", bold=True, fill=RESULT_FILL); r += 1
    r += 1

    ws.cell(row=r, column=1, value="Step 4: Tax on special-rate capital gains").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    ROW_STCG_TAX = r
    calc_row(ws, r, "Tax on STCG (111A) @ 20%", f"=B{ROW_STCG_TAXABLE}*20%", bold=True, fill=RESULT_FILL); r += 1
    ROW_LTCG_TAX = r
    calc_row(ws, r, "Tax on LTCG (112A) @ 12.5%", f"=B{ROW_LTCG_TAXABLE}*12.5%", bold=True, fill=RESULT_FILL); r += 1
    ROW_TOTAL_CG_TAX = r
    calc_row(ws, r, "TOTAL TAX ON CAPITAL GAINS (before cess)", f"=B{ROW_STCG_TAX}+B{ROW_LTCG_TAX}", bold=True, fill=TOTAL_FILL); r += 1
    r += 1

    ws.cell(row=r, column=1, value="Losses to be carried forward to future years (Schedule CFL)").font = SUBHEADER_FONT
    ws.cell(row=r, column=1).fill = SUBHEADER_FILL
    ws.cell(row=r, column=2).fill = SUBHEADER_FILL
    r += 1
    ROW_STCL_CF = r
    calc_row(ws, r, "Short-term capital loss to carry forward",
             f"=IF(B{ROW_S}>=0,0,IF(B{ROW_L}>=0,MAX(0,-(B{ROW_L}+B{ROW_S})),-B{ROW_S}))",
             note="Carried forward 8 assessment years; can be set off against any future capital gain (STCG or LTCG). "
                  "Shown in RED if non-zero (i.e. you have a loss to carry forward)."); r += 1
    ROW_LTCL_CF = r
    calc_row(ws, r, "Long-term capital loss to carry forward",
             f"=IF(B{ROW_L}<0,-B{ROW_L},0)",
             note="Carried forward 8 assessment years; can be set off only against future LTCG. "
                  "Shown in RED if non-zero (i.e. you have a loss to carry forward)."); r += 1
    loss_amount_cf(ws, f"B{ROW_STCL_CF}:B{ROW_LTCL_CF}")

    CGS = "'5.CG Summary'"
    REF_STCG_TAXABLE = f"{CGS}!B{ROW_STCG_TAXABLE}"
    REF_LTCG_TAXABLE = f"{CGS}!B{ROW_LTCG_TAXABLE}"
    REF_STCG_TAX = f"{CGS}!B{ROW_STCG_TAX}"
    REF_LTCG_TAX = f"{CGS}!B{ROW_LTCG_TAX}"
    REF_TOTAL_CG_TAX = f"{CGS}!B{ROW_TOTAL_CG_TAX}"

    # ===================================================================
    # SHEET 6: TAX COMPUTATION (Both regimes side-by-side)
    # ===================================================================
    ws = wb.create_sheet("6.Tax Computation")
    title(ws, "TAX COMPUTATION - OLD REGIME vs NEW REGIME (FY 2025-26 / AY 2026-27)", span=4)
    ws.column_dimensions['A'].width = 58
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 55

    r = 3
    header_row(ws, r, ["Particulars", "OLD REGIME (Rs.)", "NEW REGIME (Rs.)", "Notes"])
    r += 1

    def two_col_row(r, label, fB, fC, fmt=CUR, bold=False, fill=None, note=None, fontB=None, fontC=None):
        a = ws.cell(row=r, column=1, value=label)
        a.font = TOTAL_FONT if bold else LABEL_FONT
        b = ws.cell(row=r, column=2, value=fB)
        c = ws.cell(row=r, column=3, value=fC)
        b.font = fontB or (TOTAL_FONT if bold else CALC_FONT)
        c.font = fontC or (TOTAL_FONT if bold else CALC_FONT)
        for cell in (b, c):
            cell.number_format = fmt
            cell.border = BORDER
        if fill:
            a.fill = fill; b.fill = fill; c.fill = fill
        if note:
            n = ws.cell(row=r, column=4, value=note)
            n.font = NOTE_FONT
            n.alignment = Alignment(wrap_text=True, vertical="center")
        return b, c

    # --- Salary ---
    ws.cell(row=r, column=1, value="A. Income from Salary").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    two_col_row(r, "Gross Salary (from '2.Salary')", f"={REF_GROSS_SALARY}", f"={REF_GROSS_SALARY}",
                fontB=LINK_FONT, fontC=LINK_FONT)
    ROW_GROSS_SAL = r; r += 1
    two_col_row(r, "Less: Standard Deduction", 50000, 75000, fmt=CUR0,
                note="Rs.50,000 under Old Regime; Rs.75,000 under New Regime (FY 2025-26).")
    ws.cell(row=r, column=2).font = INPUT_FONT; ws.cell(row=r, column=2).fill = INPUT_FILL
    ws.cell(row=r, column=3).font = INPUT_FONT; ws.cell(row=r, column=3).fill = INPUT_FILL
    ROW_STD_DED = r; r += 1
    two_col_row(r, "Income chargeable under the head Salaries", f"=B{ROW_GROSS_SAL}-B{ROW_STD_DED}",
                f"=C{ROW_GROSS_SAL}-C{ROW_STD_DED}", bold=True)
    ROW_SALARY_INC = r; r += 1
    r += 1

    # --- Other Sources ---
    ws.cell(row=r, column=1, value="B. Income from Other Sources").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    two_col_row(r, "Dividend Income (from '3.OtherIncome')", f"={REF_DIV_TOTAL}", f"={REF_DIV_TOTAL}",
                fontB=LINK_FONT, fontC=LINK_FONT)
    ROW_DIV = r; r += 1
    two_col_row(r, "Interest Income - Savings + FD (from '3.OtherIncome')", f"={REF_INT_TOTAL}", f"={REF_INT_TOTAL}",
                fontB=LINK_FONT, fontC=LINK_FONT)
    ROW_INT = r; r += 1
    two_col_row(r, "Less: Deduction u/s 80TTA (Savings interest)", f"=MIN({REF_SB_INTEREST},10000)", 0,
                note="80TTA (max Rs.10,000 on savings bank interest) is allowed only under the Old Regime.")
    ws.cell(row=r, column=3).font = INPUT_FONT; ws.cell(row=r, column=3).fill = INPUT_FILL
    ROW_80TTA = r; r += 1
    two_col_row(r, "Net Income from Other Sources", f"=B{ROW_DIV}+B{ROW_INT}-B{ROW_80TTA}",
                f"=C{ROW_DIV}+C{ROW_INT}-C{ROW_80TTA}", bold=True)
    ROW_OS_NET = r; r += 1
    r += 1

    # --- GTI & Chapter VI-A ---
    ws.cell(row=r, column=1, value="C. Gross Total Income & Deductions").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    two_col_row(r, "Gross Total Income (Salary + Other Sources)", f"=B{ROW_SALARY_INC}+B{ROW_OS_NET}",
                f"=C{ROW_SALARY_INC}+C{ROW_OS_NET}", bold=True)
    ROW_GTI = r; r += 1
    two_col_row(r, "Less: Section 80C (capped at Rs.1,50,000)", f"=MIN({REF_80C},150000)", 0,
                note="Chapter VI-A deductions are NOT allowed under the New Regime.")
    ws.cell(row=r, column=2).font = LINK_FONT
    ws.cell(row=r, column=3).font = INPUT_FONT; ws.cell(row=r, column=3).fill = INPUT_FILL
    ROW_D80C = r; r += 1
    two_col_row(r, "Less: Section 80D (Health insurance)", f"={REF_80D}", 0)
    ws.cell(row=r, column=2).font = LINK_FONT
    ws.cell(row=r, column=3).font = INPUT_FONT; ws.cell(row=r, column=3).fill = INPUT_FILL
    ROW_D80D = r; r += 1
    two_col_row(r, "Less: Section 80CCD(1B) (NPS, capped at Rs.50,000)", f"=MIN({REF_80CCD1B},50000)", 0)
    ws.cell(row=r, column=2).font = LINK_FONT
    ws.cell(row=r, column=3).font = INPUT_FONT; ws.cell(row=r, column=3).fill = INPUT_FILL
    ROW_D80CCD1B = r; r += 1
    two_col_row(r, "Less: Other Chapter VI-A deductions", f"={REF_OTHERVIA}", 0)
    ws.cell(row=r, column=2).font = LINK_FONT
    ws.cell(row=r, column=3).font = INPUT_FONT; ws.cell(row=r, column=3).fill = INPUT_FILL
    ROW_DOTHER = r; r += 1
    two_col_row(r, "Total Income chargeable at slab rates",
                f"=B{ROW_GTI}-B{ROW_D80C}-B{ROW_D80D}-B{ROW_D80CCD1B}-B{ROW_DOTHER}",
                f"=C{ROW_GTI}-C{ROW_D80C}-C{ROW_D80D}-C{ROW_D80CCD1B}-C{ROW_DOTHER}", bold=True, fill=RESULT_FILL)
    ROW_TI_NORMAL = r; r += 1
    two_col_row(r, "Rounded off u/s 288A (nearest Rs.10)", f"=MROUND(B{ROW_TI_NORMAL},10)", f"=MROUND(C{ROW_TI_NORMAL},10)",
                fmt=CUR0, bold=True)
    ROW_TI_ROUND = r; r += 1
    r += 1

    # --- Tax on slab income ---
    ws.cell(row=r, column=1, value="D. Tax on Income at Slab Rates").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    old_slab_formula = (f"=MAX(0,MIN(B{ROW_TI_ROUND},500000)-{REF_BASICEXEMPT})*0.05"
                         f"+MAX(0,MIN(B{ROW_TI_ROUND},1000000)-500000)*0.2"
                         f"+MAX(0,B{ROW_TI_ROUND}-1000000)*0.3")
    new_slab_formula = (f"=MAX(0,MIN(C{ROW_TI_ROUND},800000)-400000)*0.05"
                         f"+MAX(0,MIN(C{ROW_TI_ROUND},1200000)-800000)*0.1"
                         f"+MAX(0,MIN(C{ROW_TI_ROUND},1600000)-1200000)*0.15"
                         f"+MAX(0,MIN(C{ROW_TI_ROUND},2000000)-1600000)*0.2"
                         f"+MAX(0,MIN(C{ROW_TI_ROUND},2400000)-2000000)*0.25"
                         f"+MAX(0,C{ROW_TI_ROUND}-2400000)*0.3")
    two_col_row(r, "Tax on Total Income at slab rates",
                old_slab_formula, new_slab_formula, bold=True,
                note=("Old: 0-2.5L Nil / 2.5-5L 5% / 5-10L 20% / >10L 30% (basic exemption varies by age - see Inputs). "
                      "New (FY25-26): 0-4L Nil / 4-8L 5% / 8-12L 10% / 12-16L 15% / 16-20L 20% / 20-24L 25% / >24L 30%."))
    ROW_SLAB_TAX = r; r += 1
    r += 1

    # --- Capital Gains tax (same both regimes) ---
    ws.cell(row=r, column=1, value="E. Tax on Special Rate Income (Capital Gains - same under both regimes)").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    two_col_row(r, "STCG taxable u/s 111A (from '5.CG Summary')", f"={REF_STCG_TAXABLE}", f"={REF_STCG_TAXABLE}",
                fontB=LINK_FONT, fontC=LINK_FONT)
    ROW_STCG_TAXABLE_TC = r; r += 1
    two_col_row(r, "Tax on STCG (111A) @ 20%", f"={REF_STCG_TAX}", f"={REF_STCG_TAX}", fontB=LINK_FONT, fontC=LINK_FONT)
    ROW_STCG_TAX_TC = r; r += 1
    two_col_row(r, "LTCG taxable u/s 112A (from '5.CG Summary')", f"={REF_LTCG_TAXABLE}", f"={REF_LTCG_TAXABLE}",
                fontB=LINK_FONT, fontC=LINK_FONT)
    ROW_LTCG_TAXABLE_TC = r; r += 1
    two_col_row(r, "Tax on LTCG (112A) @ 12.5%", f"={REF_LTCG_TAX}", f"={REF_LTCG_TAX}", fontB=LINK_FONT, fontC=LINK_FONT)
    ROW_LTCG_TAX_TC = r; r += 1
    r += 1

    # --- Rebate u/s 87A ---
    ws.cell(row=r, column=1, value="F. Rebate u/s 87A").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    old_rebate_formula = (f'=IF((B{ROW_TI_ROUND}+B{ROW_STCG_TAXABLE_TC}+B{ROW_LTCG_TAXABLE_TC})<=500000,'
                           f'MIN(12500,B{ROW_SLAB_TAX}+B{ROW_STCG_TAX_TC}),0)')
    new_rebate_formula = (f'=IF(C{ROW_TI_ROUND}<=1200000,MIN(60000,C{ROW_SLAB_TAX}),0)')
    two_col_row(r, "Rebate u/s 87A (on tax at slab rates + STCG for Old; slab-rate tax only for New)",
                old_rebate_formula, new_rebate_formula,
                note=("Old Regime: available if total income (incl. STCG) <= Rs.5,00,000; max Rs.12,500; "
                      "NOT applicable against LTCG u/s 112A (Sec 112A(6)). "
                      "New Regime: available if slab-rate income <= Rs.12,00,000; max Rs.60,000; "
                      "also NOT applicable against 111A/112A income (per AY 2026-27 ITR utility)."))
    ROW_REBATE = r; r += 1
    old_after_rebate = f"=B{ROW_SLAB_TAX}+B{ROW_STCG_TAX_TC}-B{ROW_REBATE}"
    new_marginal_formula = (f'=IF(C{ROW_TI_ROUND}<=1200000,MAX(0,C{ROW_SLAB_TAX}-C{ROW_REBATE}),'
                             f'IF(C{ROW_SLAB_TAX}>(C{ROW_TI_ROUND}-1200000),C{ROW_TI_ROUND}-1200000,C{ROW_SLAB_TAX}))')
    two_col_row(r, "Tax after rebate (Old: slab+STCG-rebate; New: slab-rate after rebate/marginal relief)",
                old_after_rebate, new_marginal_formula, bold=True,
                note="New Regime includes marginal relief: tax cannot exceed (Total Income - Rs.12,00,000) once income crosses Rs.12L.")
    ROW_TAX_AFTER_REBATE = r; r += 1
    r += 1

    # --- Surcharge, Cess, Total ---
    ws.cell(row=r, column=1, value="G. Surcharge, Cess & Total Tax Liability").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    two_col_row(r, "Total Tax before Surcharge",
                f"=B{ROW_TAX_AFTER_REBATE}+B{ROW_LTCG_TAX_TC}",
                f"=C{ROW_TAX_AFTER_REBATE}+C{ROW_STCG_TAX_TC}+C{ROW_LTCG_TAX_TC}", bold=True)
    ROW_TAX_BEFORE_SURCHARGE = r; r += 1

    surcharge_template = (
        "=IF(({ti}+{stcg}+{ltcg})<=5000000,0,"
        "IF(({ti}+{stcg}+{ltcg})<=10000000,{base}*0.1,"
        "IF(({ti}+{stcg}+{ltcg})<=20000000,{base}*0.15,"
        "IF(({ti}+{stcg}+{ltcg})<=50000000,{base}*0.25,{base}*{top}))))"
    )
    old_surcharge = surcharge_template.format(ti=f"B{ROW_TI_ROUND}", stcg=f"B{ROW_STCG_TAXABLE_TC}",
                                               ltcg=f"B{ROW_LTCG_TAXABLE_TC}", base=f"B{ROW_TAX_BEFORE_SURCHARGE}", top="0.37")
    new_surcharge = surcharge_template.format(ti=f"C{ROW_TI_ROUND}", stcg=f"C{ROW_STCG_TAXABLE_TC}",
                                               ltcg=f"C{ROW_LTCG_TAXABLE_TC}", base=f"C{ROW_TAX_BEFORE_SURCHARGE}", top="0.25")
    two_col_row(r, "Surcharge", old_surcharge, new_surcharge,
                note=("Nil if total income <= Rs.50 lakh. Above that: 10% (50L-1Cr), 15% (1Cr-2Cr), 25% (2Cr-5Cr), "
                      "25%/37% above Rs.5Cr (New/Old). Marginal relief on surcharge and the 15% cap on surcharge for "
                      "dividend/111A/112A income above Rs.2Cr are NOT modeled - consult a CA if total income exceeds Rs.50 lakh."))
    ROW_SURCHARGE = r; r += 1
    two_col_row(r, "Health & Education Cess @ 4%",
                f"=(B{ROW_TAX_BEFORE_SURCHARGE}+B{ROW_SURCHARGE})*0.04",
                f"=(C{ROW_TAX_BEFORE_SURCHARGE}+C{ROW_SURCHARGE})*0.04")
    ROW_CESS = r; r += 1
    two_col_row(r, "TOTAL TAX LIABILITY",
                f"=ROUND(B{ROW_TAX_BEFORE_SURCHARGE}+B{ROW_SURCHARGE}+B{ROW_CESS},0)",
                f"=ROUND(C{ROW_TAX_BEFORE_SURCHARGE}+C{ROW_SURCHARGE}+C{ROW_CESS},0)",
                fmt=CUR0, bold=True, fill=RESULT_FILL)
    ROW_TOTAL_TAX = r; r += 1
    two_col_row(r, "Less: TDS already deducted (from '2.Salary')", f"={REF_TDS_SALARY}", f"={REF_TDS_SALARY}",
                fmt=CUR0, fontB=LINK_FONT, fontC=LINK_FONT)
    ROW_TDS_TC = r; r += 1
    two_col_row(r, "NET TAX PAYABLE / (REFUND DUE)",
                f"=B{ROW_TOTAL_TAX}-B{ROW_TDS_TC}", f"=C{ROW_TOTAL_TAX}-C{ROW_TDS_TC}",
                fmt=CUR0, bold=True, fill=RESULT_FILL,
                note="Positive = additional self-assessment tax payable. Negative = refund due.")
    ROW_NET_PAYABLE = r; r += 2

    # --- Comparison & Recommendation ---
    ws.cell(row=r, column=1, value="H. Comparison & Recommendation").font = SUBHEADER_FONT
    for col in "ABCD":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1
    a = ws.cell(row=r, column=1, value="Tax Liability declared to employer (per Inputs regime selection)")
    a.font = TOTAL_FONT
    b = ws.cell(row=r, column=2, value=f'=IF({REF_REGIME}="Old Regime",B{ROW_TOTAL_TAX},C{ROW_TOTAL_TAX})')
    b.font = TOTAL_FONT; b.number_format = CUR0; b.fill = RESULT_FILL; b.border = BORDER
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    ws.cell(row=r, column=3).fill = RESULT_FILL
    ROW_YOUR_TAX = r; r += 1

    a = ws.cell(row=r, column=1, value="Lower-tax (optimal) regime for this FY")
    a.font = TOTAL_FONT
    b = ws.cell(row=r, column=2,
                value=f'=IF(B{ROW_TOTAL_TAX}<C{ROW_TOTAL_TAX},"OLD REGIME",IF(C{ROW_TOTAL_TAX}<B{ROW_TOTAL_TAX},"NEW REGIME","EITHER (Equal)"))')
    b.font = TOTAL_FONT; b.fill = RESULT_FILL; b.border = BORDER; b.alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    ws.cell(row=r, column=3).fill = RESULT_FILL
    ROW_OPTIMAL = r; r += 1

    a = ws.cell(row=r, column=1, value="Potential tax saving by choosing optimal regime")
    a.font = TOTAL_FONT
    b = ws.cell(row=r, column=2, value=f'=ABS(B{ROW_TOTAL_TAX}-C{ROW_TOTAL_TAX})')
    b.font = TOTAL_FONT; b.number_format = CUR0; b.fill = RESULT_FILL; b.border = BORDER
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    ws.cell(row=r, column=3).fill = RESULT_FILL
    ROW_SAVING = r; r += 2

    note = ws.cell(row=r, column=1, value=(
        "IMPORTANT: For non-business individuals (salary/capital gains/other sources only, as in this case), the Income Tax Act "
        "allows you to choose EITHER regime each year while filing your ITR - regardless of which regime your employer used for "
        "TDS during the year. So even if TDS was deducted under one regime, you can file your return under the regime that gives "
        "you the LOWER tax (shown above as 'Lower-tax (optimal) regime'). The 'Net Tax Payable / (Refund Due)' row for that regime "
        "is the amount you should expect to pay or receive as refund after filing."
    ))
    note.font = NOTE_FONT
    note.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=1, end_row=r+3, end_column=4)
    ws.freeze_panes = "B4"

    TC = "'6.Tax Computation'"

    # ===================================================================
    # SHEET 7: FILING CHECKLIST (ITR Form + Schedule-wise figures)
    # ===================================================================
    ws = wb.create_sheet("7.Filing Checklist")
    title(ws, "ITR FILING CHECKLIST - WHAT TO ENTER ON THE INCOME TAX PORTAL", span=3)
    ws.column_dimensions['A'].width = 60
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 60

    r = 3
    ws.cell(row=r, column=1, value="Which ITR Form to File").font = SUBHEADER_FONT
    for col in "ABC":
        ws[f"{col}{r}"].fill = SUBHEADER_FILL
    r += 1

    itr_formula = (
        f'=IF(OR({REF_GROSS_STCG}<>0,{CGS}!B{ROW_STCL_CF}>0,{CGS}!B{ROW_LTCL_CF}>0),"ITR-2",'
        f'IF({REF_GROSS_LTCG}>125000,"ITR-2",'
        f'IF({REF_GROSS_LTCG}>0,"ITR-1 (Sahaj)  [or ITR-2 if you prefer]","ITR-1 (Sahaj)")))'
    )
    a = ws.cell(row=r, column=1, value="Recommended ITR Form")
    a.font = TOTAL_FONT
    b = ws.cell(row=r, column=2, value=itr_formula)
    b.font = TOTAL_FONT; b.fill = RESULT_FILL; b.border = BORDER
    b.alignment = Alignment(horizontal="center")
    ROW_ITR_FORM = r; r += 1

    itr_reason_formula = (
        f'=IF(OR({REF_GROSS_STCG}<>0,{CGS}!B{ROW_STCL_CF}>0,{CGS}!B{ROW_LTCL_CF}>0),'
        f'"You have Short-Term Capital Gains/Losses (Sec 111A) and/or capital losses to carry forward. "&'
        f'"ITR-1 and ITR-4 do not support these, so ITR-2 is required.",'
        f'IF({REF_GROSS_LTCG}>125000,'
        f'"Your gross LTCG u/s 112A (Rs."&TEXT({REF_GROSS_LTCG},"#,##0")&") exceeds the Rs.1,25,000 threshold up to which ITR-1/ITR-4 can report LTCG. ITR-2 is required.",'
        f'IF({REF_GROSS_LTCG}>0,'
        f'"Your LTCG u/s 112A is within Rs.1,25,000, with no STCG and no carry-forward losses - ITR-1 can report this LTCG directly (since AY 2025-26).",'
        f'"No capital gains found - ITR-1 (Sahaj) should suffice for salary + other sources income, subject to the usual ITR-1 conditions "&'
        f'"(resident individual, total income up to Rs.50 lakh, only one house property, no foreign assets/income, no agricultural income above Rs.5,000).")))'
    )
    a = ws.cell(row=r, column=1, value="Reason")
    a.font = LABEL_FONT
    c = ws.cell(row=r, column=2, value=itr_reason_formula)
    c.font = CALC_FONT
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    ws.row_dimensions[r].height = 45
    r += 2

    a = ws.cell(row=r, column=1, value=(
        "Other ITR-1 conditions NOT verifiable from your AIS (check these yourself): you must be a Resident "
        "(not RNOR/NRI), total income <= Rs.50 lakh, own only one house property, have no foreign assets/income/"
        "signing authority, and have no agricultural income above Rs.5,000. If any of these apply to you, file "
        "ITR-2 even if the recommendation above says ITR-1."))
    a.font = NOTE_FONT
    a.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=1, end_row=r+2, end_column=3)
    r += 4

    a = ws.cell(row=r, column=1, value=(
        "All figures below are for the regime you've chosen at the top of '6.Tax Computation' (per '1.Inputs'!Regime). "
        "Switch the Regime dropdown on the Inputs sheet and these figures update automatically. GREEN = gain, RED = loss/exemption-relevant figure."))
    a.font = NOTE_FONT
    a.alignment = Alignment(wrap_text=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    r += 2

    def fc_section(r, title_text):
        ws.cell(row=r, column=1, value=title_text).font = SUBHEADER_FONT
        for col in "ABC":
            ws[f"{col}{r}"].fill = SUBHEADER_FILL
        return r + 1

    def fc_row(r, label, formula, fmt=CUR0, note=None):
        a = ws.cell(row=r, column=1, value=label); a.font = LABEL_FONT; a.border = BORDER
        b = ws.cell(row=r, column=2, value=formula); b.font = LINK_FONT; b.number_format = fmt; b.border = BORDER
        if note:
            c = ws.cell(row=r, column=3, value=note); c.font = NOTE_FONT; c.alignment = Alignment(wrap_text=True)
        return r + 1

    r = fc_section(r, "Schedule S - Salary")
    r = fc_row(r, "Gross Salary (all employers combined)", f"={REF_GROSS_SALARY}",
               note="Enter each employer separately as per Form 16 if filing manually; AIS shows combined total here.")
    r = fc_row(r, "Standard Deduction u/s 16(ia)",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_STD_DED},{TC}!C{ROW_STD_DED})')
    r = fc_row(r, "Income chargeable under Salaries",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_SALARY_INC},{TC}!C{ROW_SALARY_INC})')
    r += 1

    r = fc_section(r, "Schedule OS - Income from Other Sources")
    r = fc_row(r, "Dividend Income (taxable at slab rate)", f"={REF_DIV_TOTAL}")
    r = fc_row(r, "Interest Income (Savings + FD)", f"={REF_INT_TOTAL}")
    r = fc_row(r, "Less: Deduction u/s 80TTA",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_80TTA},{TC}!C{ROW_80TTA})',
               note="Old Regime only.")
    r += 1

    cg_section_start = r
    r = fc_section(r, "Schedule CG - Capital Gains")
    r = fc_row(r, "Short-Term Capital Gains u/s 111A (Equity shares/MF, STT paid)", f"={REF_GROSS_STCG}", fmt=CUR,
               note="Enter gross figure; if negative (RED), this is your STCG loss for the year.")
    r = fc_row(r, "Long-Term Capital Gains u/s 112A (Equity shares/MF, STT paid)", f"={REF_GROSS_LTCG}", fmt=CUR,
               note="Enter gross figure before exemption - the portal applies the Rs.1,25,000 exemption and inter-head "
                    "set-off itself via Schedule CG / CFL, but verify against '5.CG Summary'.")
    r = fc_row(r, "  -> STCG taxable after set-off (111A)", f"={REF_STCG_TAXABLE}", fmt=CUR)
    r = fc_row(r, "  -> LTCG taxable after set-off & Rs.1.25L exemption (112A)", f"={REF_LTCG_TAXABLE}", fmt=CUR)
    gain_loss_cf(ws, f"B{cg_section_start+1}:B{cg_section_start+2}")
    r += 1

    cfl_start = r
    r = fc_section(r, "Schedule CFL - Losses to Carry Forward (if any)")
    r = fc_row(r, "Short-term capital loss to carry forward", f"={CGS}!B{ROW_STCL_CF}", fmt=CUR)
    r = fc_row(r, "Long-term capital loss to carry forward", f"={CGS}!B{ROW_LTCL_CF}", fmt=CUR)
    loss_amount_cf(ws, f"B{cfl_start+1}:B{cfl_start+2}")
    r += 1

    r = fc_section(r, "Schedule VI-A - Deductions (Old Regime only)")
    r = fc_row(r, "Section 80C", f"={TC}!B{ROW_D80C}")
    r = fc_row(r, "Section 80D", f"={TC}!B{ROW_D80D}")
    r = fc_row(r, "Section 80CCD(1B)", f"={TC}!B{ROW_D80CCD1B}")
    r = fc_row(r, "Other Chapter VI-A deductions", f"={TC}!B{ROW_DOTHER}")
    r += 1

    r = fc_section(r, "Part B-TTI - Computation of Tax Liability")
    r = fc_row(r, "Tax payable on total income (slab rates)",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_SLAB_TAX},{TC}!C{ROW_SLAB_TAX})')
    r = fc_row(r, "Tax on STCG @ 20% (111A)", f"={REF_STCG_TAX}")
    r = fc_row(r, "Tax on LTCG @ 12.5% (112A)", f"={REF_LTCG_TAX}")
    r = fc_row(r, "Rebate u/s 87A",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_REBATE},{TC}!C{ROW_REBATE})')
    r = fc_row(r, "Surcharge",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_SURCHARGE},{TC}!C{ROW_SURCHARGE})')
    r = fc_row(r, "Health & Education Cess @ 4%",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_CESS},{TC}!C{ROW_CESS})')
    r = fc_row(r, "TOTAL TAX LIABILITY",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_TOTAL_TAX},{TC}!C{ROW_TOTAL_TAX})')
    r = fc_row(r, "Less: TDS already deducted", f"={REF_TDS_SALARY}")
    r = fc_row(r, "NET TAX PAYABLE / (REFUND DUE)",
               f'=IF({REF_REGIME}="Old Regime",{TC}!B{ROW_NET_PAYABLE},{TC}!C{ROW_NET_PAYABLE})')

    # ===================================================================
    # Final touches & save
    # ===================================================================
    for sheetname in wb.sheetnames:
        sh = wb[sheetname]
        sh.sheet_view.showGridLines = False

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


if __name__ == "__main__":
    # Smoke test using the parser on the sample AIS
    import sys
    from ais_pdf_parser import parse_ais_pdf

    pdf_path = sys.argv[1] if len(sys.argv) > 1 else "/mnt/user-data/uploads/XXXPG4161X_2025-26_AIS_edited_for_claude.pdf"
    data = parse_ais_pdf(pdf_path)
    inputs = {
        "regime": "New Regime",
        "age_category": "Below 60 years",
        "ay": "2026-27",
        "deduction_80c": 0, "deduction_80d": 0, "deduction_80ccd1b": 0, "deduction_other_via": 0,
    }
    buf = build_workbook(data, inputs)
    with open("/home/claude/ais_app/test_output.xlsx", "wb") as f:
        f.write(buf.read())
    print("Saved test_output.xlsx")

    summary = compute_cg_summary(data["cg_transactions"])
    form, reason = recommend_itr_form(summary["gross_stcg"], summary["gross_ltcg"], summary["stcl_cf"], summary["ltcl_cf"])
    print(f"CG Summary: {summary}")
    print(f"ITR Form: {form}")
    print(f"Reason: {reason}")
