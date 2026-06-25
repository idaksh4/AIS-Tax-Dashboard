<div align="center">

# 📊 AIS Tax Dashboard

**Upload your AIS → Get your complete tax computation in seconds**

*A local web app for Indian taxpayers — FY 2025-26 / AY 2026-27*

[![Python](https://img.shields.io/badge/Python-3.10%2B-blue?logo=python&logoColor=white)](https://python.org)
[![Streamlit](https://img.shields.io/badge/Built%20with-Streamlit-FF4B4B?logo=streamlit&logoColor=white)](https://streamlit.io)
[![License](https://img.shields.io/badge/License-MIT-green)](LICENSE)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen)](https://github.com/your-username/ais-tax-dashboard/pulls)

<img src="https://img.shields.io/badge/Tax%20Year-FY%202025--26%20%2F%20AY%202026--27-orange" />
<img src="https://img.shields.io/badge/Capital%20Gains-Sec%20111A%20%2F%20112A-purple" />
<img src="https://img.shields.io/badge/Regimes-Old%20%26%20New%20(side--by--side)-teal" />

---

### Your AIS PDF goes in. A complete tax dashboard comes out.

</div>

---

## 🧭 What is this?

Every year, the Income Tax Department publishes your **Annual Information Statement (AIS)** — a detailed record of every salary credit, dividend, interest payment, and securities transaction reported against your PAN. But the AIS is just a raw data dump — it doesn't tell you what your tax liability is, which regime is better for you, or how to optimally set off your capital losses.

**This app does all of that.**

Upload your AIS PDF → review and correct the extracted data → download a **formula-driven Excel workbook** with your complete, optimised tax computation for FY 2025-26 (AY 2026-27). Everything runs on your own machine — your AIS never leaves your computer.

---

## ✨ Features

| | Feature | Details |
|---|---|---|
| 🔍 | **Smart AIS parser** | Extracts salary (TDS-192), dividends (TDS-194 + SFT-015), interest (SFT-016 savings + FD), and all capital gains transactions (SFT-17 listed equity shares, SFT-18 equity MF via CAMS and KFin) |
| ✏️ | **Editable preview** | Every extracted row is editable in the browser before generating the Excel — catch and fix any parsing issues on the spot |
| ⚖️ | **Loss set-off logic** | Applies Sec 70 inter-head set-off (STCL → LTCG), the Sec 112A Rs.1,25,000 exemption, and carry-forward computation — all correctly |
| 🔄 | **Both regimes** | Full Old Regime vs New Regime side-by-side comparison, with the lower-tax option highlighted automatically |
| 📋 | **ITR form recommendation** | Tells you whether to file ITR-1 or ITR-2 based on your AIS profile, with the exact reason |
| 🟢🔴 | **Green / Red coloring** | Gains shown in green, losses in red throughout the Excel workbook |
| 📐 | **Formula-driven Excel** | Every cell traces back to a raw-data sheet — correct any number and the entire workbook recalculates |
| 🗂️ | **Filing Checklist** | Exact figures to enter for each Schedule (S, OS, CG, CFL, VI-A) and Part B-TTI on the IT portal |
| 🔒 | **100% local** | Your AIS never leaves your machine — no servers, no uploads, no accounts |

---

## 🖥️ Demo

```
Upload AIS PDF
     ↓
┌─────────────────────────────────────────────────────┐
│  ✅ Parsed AIS for [Your Name] (PAN: [XXXXX0000X]) │
│     FY 2025-26 · N salary entries · N dividends     │
│     N interest entries · N capital gains txns        │
└─────────────────────────────────────────────────────┘
     ↓
Review & edit each section in browser tables
     ↓
┌──────────────────── Live Summary ───────────────────┐
│  Gross STCG (111A):   🔴 Rs.  (shown in red)        │
│  Gross LTCG (112A):   🟢 Rs.  (shown in green)      │
│  Taxable STCG:            Rs.   (after set-off)      │
│  Taxable LTCG:            Rs.   (after exemption)    │
│  Total CG Tax:            Rs.   (computed)           │
│                                                      │
│  📌 Recommended ITR Form: ITR-1 or ITR-2             │
└─────────────────────────────────────────────────────┘
     ↓
Click "Generate Excel Dashboard"
     ↓
Download Tax_Dashboard_[PAN]_AY2026-27.xlsx
```

---

## 🗂️ Excel Workbook Structure

The generated workbook has **7 sheets**, all formula-linked:

```
📗 1.Inputs              ← Regime, age, deductions — your control panel
📗 2.Salary              ← Raw salary data from AIS (yellow = editable)
📗 3.OtherIncome         ← Dividends + interest
📗 4.CG Transactions     ← All CG transactions (🟢 gains / 🔴 losses live)
📗 5.CG Summary          ← Set-off: STCL→LTCG, Rs.1.25L exemption, carry-forward
📗 6.Tax Computation     ← Old Regime vs New Regime side-by-side with recommendation
📗 7.Filing Checklist    ← Schedule-wise figures for the IT portal + ITR form
```

**Cell color legend:**

| Color | Meaning |
|---|---|
| 🟡 Yellow | Editable input — change freely |
| ⚫ Black | Formula — do not edit |
| 🔵 Blue | Cross-sheet link — do not edit |
| 🟢 Green numbers | Gain / positive |
| 🔴 Red numbers | Loss / negative |

---

## ⚡ Quick Start

### 1. Clone the repo

```bash
git clone https://github.com/your-username/ais-tax-dashboard.git
cd ais-tax-dashboard
```

### 2. Create a virtual environment

```bash
python -m venv .venv

# Activate it:
source .venv/bin/activate        # Mac / Linux
.venv\Scripts\activate           # Windows
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Run the app

```bash
streamlit run app.py
```

Your browser opens at **`http://localhost:8501`** automatically.

---

## 📥 Getting your AIS PDF

1. Go to [incometax.gov.in](https://www.incometax.gov.in) and log in
2. Navigate to **Services → Annual Information Statement (AIS)**
3. Click **Download** → choose **PDF**
4. If the PDF is password-protected, the password is your **PAN (uppercase) + Date of Birth** (DDMMYYYY)
   e.g., `ABCDE1234F01011990`

> **Tip:** If you have trouble with the password, re-download from the Compliance Portal ([compliance.insight.gov.in](https://compliance.insight.gov.in)) where you can choose an unprotected download.

---

## 🏗️ Project Structure

```
ais-tax-dashboard/
│
├── app.py                  # Streamlit web app (entry point)
├── ais_pdf_parser.py       # Parses AIS PDF → structured data dict
├── workbook_builder.py     # Builds the Excel workbook (all sheets + formulas)
├── requirements.txt        # Python dependencies
└── README.md               # This file
```

### How the pieces fit together

```
Your AIS PDF
     │
     ▼
ais_pdf_parser.py          Extracts:
  parse_ais_pdf()    ───►  • assessee info
                           • salary rows
                           • dividend rows
                           • interest rows
                           • CG transactions (142 in sample)
     │
     ▼  (user reviews + edits in browser)
     │
     ▼
workbook_builder.py        Builds:
  compute_cg_summary() ►   • Live CG set-off summary (shown in app)
  recommend_itr_form() ►   • ITR-1 vs ITR-2 recommendation
  build_workbook()     ►   • 7-sheet formula-driven .xlsx

     │
     ▼
Downloaded .xlsx file
```

---

## 🧮 Tax Rules Implemented (FY 2025-26 / AY 2026-27)

<details>
<summary><b>New Regime Slabs (click to expand)</b></summary>

| Income Range | Rate |
|---|---|
| Up to Rs. 4,00,000 | Nil |
| Rs. 4,00,001 – Rs. 8,00,000 | 5% |
| Rs. 8,00,001 – Rs. 12,00,000 | 10% |
| Rs. 12,00,001 – Rs. 16,00,000 | 15% |
| Rs. 16,00,001 – Rs. 20,00,000 | 20% |
| Rs. 20,00,001 – Rs. 24,00,000 | 25% |
| Above Rs. 24,00,000 | 30% |

- Standard Deduction: Rs. 75,000
- Rebate u/s 87A: Up to Rs. 60,000 if slab-rate income ≤ Rs. 12,00,000
- No Chapter VI-A deductions allowed

</details>

<details>
<summary><b>Old Regime Slabs (click to expand)</b></summary>

| Income Range | Rate (below 60) |
|---|---|
| Up to Rs. 2,50,000 | Nil |
| Rs. 2,50,001 – Rs. 5,00,000 | 5% |
| Rs. 5,00,001 – Rs. 10,00,000 | 20% |
| Above Rs. 10,00,000 | 30% |

- Standard Deduction: Rs. 50,000
- Basic exemption: Rs. 2.5L (below 60) / Rs. 3L (60–80) / Rs. 5L (above 80)
- Rebate u/s 87A: Up to Rs. 12,500 if total income ≤ Rs. 5,00,000
- Chapter VI-A deductions: 80C (max 1.5L), 80D, 80CCD(1B) (max 50K), 80TTA (max 10K), and others

</details>

<details>
<summary><b>Capital Gains (post Budget 2024)</b></summary>

| Type | Rate | Exemption |
|---|---|---|
| STCG u/s 111A (equity / equity MF with STT) | 20% | None |
| LTCG u/s 112A (equity / equity MF with STT) | 12.5% | Rs. 1,25,000 per year |

**Set-off rules (Sec 70):**
- Short-term capital loss (STCL) can be set off against both STCG and LTCG
- Long-term capital loss (LTCL) can only be set off against LTCG
- Both can be carried forward for 8 assessment years

**87A rebate:** Not applicable against 111A / 112A income in either regime (per AY 2026-27 ITR utility)

</details>

<details>
<summary><b>Surcharge slabs</b></summary>

| Total Income | Surcharge Rate |
|---|---|
| Up to Rs. 50 lakh | Nil |
| Rs. 50L – Rs. 1 Cr | 10% |
| Rs. 1 Cr – Rs. 2 Cr | 15% |
| Rs. 2 Cr – Rs. 5 Cr | 25% |
| Above Rs. 5 Cr | 25% (New) / 37% (Old) |

Health & Education Cess: **4%** on (tax + surcharge)

</details>

---

## ⚠️ Known Limitations

- **Non-equity capital gains** (debt MF, gold, property) are not parsed from AIS — add them manually in the editable CG table
- **Surcharge marginal relief** and the **15% surcharge cap on 111A/112A income** (applicable above Rs. 2 Cr) are not modeled — consult a CA if your income exceeds Rs. 50 lakh
- **Password-protected AIS PDFs** must be unlocked before uploading (see Getting your AIS PDF above)
- **JSON format AIS** (downloadable from the Compliance Portal) is not yet supported — PDF only for now

---

## 🗺️ Roadmap

- [ ] JSON format AIS support
- [ ] Debt mutual fund capital gains (post April 2023 rules)
- [ ] House property income (self-occupied / let-out)
- [ ] Prior-year carry-forward losses (input field)
- [ ] Advance tax / self-assessment tax challan tracking
- [ ] Form 26AS cross-check (TDS verification)
- [ ] Multi-year comparison dashboard

---

## 🤝 Contributing

Contributions are welcome! If you find a bug, have a feature request, or want to extend the parser for a different AIS layout:

1. Fork the repo
2. Create a branch: `git checkout -b feature/your-feature-name`
3. Make your changes and test them
4. Open a Pull Request with a clear description

Please open an **Issue** first for significant changes so we can discuss approach before you invest time.

---

## ⚖️ Disclaimer

This tool is provided for **informational purposes only**. While it implements FY 2025-26 / AY 2026-27 tax rules to the best of its ability, tax law is complex and individual circumstances vary. Always verify the output against official sources and consult a qualified **Chartered Accountant** for your final filing, especially if your income exceeds Rs. 50 lakh, you have foreign assets or income, or you have business/professional income.

The author is not responsible for any discrepancies, penalties, or tax liabilities arising from the use of this tool.

---

## 📄 License

MIT License — see [LICENSE](LICENSE) for details. Free to use, modify, and distribute.

---

<div align="center">

Made with ❤️ for Indian taxpayers tired of manually computing capital gains set-offs

**[⭐ Star this repo](https://github.com/your-username/ais-tax-dashboard)** if it saved you time!

</div>