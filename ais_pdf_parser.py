"""
Parser for Income Tax Department AIS (Annual Information Statement) PDF.
Designed to be resilient to pdfplumber's table-splitting across pages by
working at the row level and anchoring on recognizable cell patterns
(dates, 'Long term'/'Short term', numeric runs) rather than fixed column
positions.
"""
import re
import pdfplumber


DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{4}$")
NUM_RE = re.compile(r"^-?[\d,]+(\.\d+)?$")


def _clean(cell):
    if cell is None:
        return ""
    return " ".join(str(cell).split())


def _short_registrar(name):
    n = name.upper()
    if "NATIONAL SECURITIES DEPOSITORY" in n:
        return "NSDL"
    if "CENTRAL DEPOSITORY" in n:
        return "CDSL"
    if "COMPUTER AGE MANAGEMENT" in n:
        return "CAMS"
    if "KFIN" in n:
        return "KFin"
    return name.split("(")[0].strip()


def _to_num(s):
    s = _clean(s).replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def parse_assessee_info(first_page_text):
    info = {"name": None, "pan": None, "dob": None, "fy": None}
    m = re.search(r"([A-Z]{5}\d{4}[A-Z])\s+([A-Z0-9 ]+\d{4})\s*\n([A-Z .]+)", first_page_text)
    # Fallback simpler patterns
    pan_m = re.search(r"\b([A-Z]{5}\d{4}[A-Z])\b", first_page_text)
    if pan_m:
        info["pan"] = pan_m.group(1)
    dob_m = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", first_page_text)
    if dob_m:
        info["dob"] = dob_m.group(1)
    fy_m = re.search(r"Financial Year\s*\n?\s*(\d{4}-\d{2})", first_page_text)
    if fy_m:
        info["fy"] = fy_m.group(1)
    # Name: line before PAN line, typically the line containing PAN/Aadhaar header values
    lines = [l.strip() for l in first_page_text.split("\n") if l.strip()]
    for i, line in enumerate(lines):
        if info["pan"] and info["pan"] in line:
            parts = line.split()
            # Remove PAN and masked-Aadhaar tokens (XXXX / digits), keep alphabetic name words
            words = [w for w in parts if w.replace(".", "").isalpha() and w.upper() != "XXXX"]
            if words:
                info["name"] = " ".join(words)
            break
    return info


def _flatten_row(row):
    return [_clean(c) for c in row if _clean(c) != ""]


def parse_cg_row(cells):
    """Given a flattened (non-empty) row of cells, try to extract a capital-gains
    transaction: returns dict or None if this row doesn't look like a CG txn row."""
    # find date cell
    date_idx = None
    for i, c in enumerate(cells):
        if DATE_RE.match(c):
            date_idx = i
            break
    if date_idx is None:
        return None

    # find asset type cell (Long term / Short term)
    asset_idx = None
    asset_type = None
    for i in range(date_idx + 1, len(cells)):
        cl = cells[i].lower()
        if cl in ("long term", "short term"):
            asset_idx = i
            asset_type = "LT" if cl == "long term" else "ST"
            break
    if asset_idx is None:
        return None

    # security description = everything between date and asset type,
    # with known boilerplate tokens stripped out
    BOILERPLATE = {
        "unitofequityorientedmutualfund", "listedequityshare",
        "amc(redemption)", "amc(purchase)", "market",
    }
    desc_cells = cells[date_idx + 1:asset_idx]
    filtered = [c for c in desc_cells if c.strip().lower().replace(" ", "") not in BOILERPLATE]
    security_desc = " ".join(filtered) if filtered else " ".join(desc_cells)
    # collapse spurious internal spaces inside the security-code parentheses, e.g.
    # "(IN F846K01 164)" -> "(INF846K01164)"
    security_desc = re.sub(r"\(([^()]*)\)", lambda m: "(" + m.group(1).replace(" ", "") + ")", security_desc)

    # numeric run after asset type, up to STATUS (Active/Inactive)
    nums = []
    status = None
    for i in range(asset_idx + 1, len(cells)):
        c = cells[i]
        if c.lower() in ("active", "inactive"):
            status = c
            break
        if NUM_RE.match(c):
            nums.append(_to_num(c))
        else:
            # unexpected token - bail
            return None

    if status is None or status.lower() != "active":
        return None

    # SFT-17 (listed equity): 7 numbers -> QTY, PRICE, SC, COA, UNIT_FMV, FMV, ICOA
    # SFT-18 (equity MF):      8 numbers -> QTY, PRICE, SC, STT, COA, UNIT_FMV, FMV, ICOA
    if len(nums) == 7:
        sale_consideration = nums[2]
        cost_of_acquisition = nums[3]
    elif len(nums) == 8:
        sale_consideration = nums[2]
        cost_of_acquisition = nums[4]
    else:
        return None

    return {
        "date": cells[date_idx],
        "security": security_desc,
        "asset_type": asset_type,
        "sale_consideration": sale_consideration,
        "cost_of_acquisition": cost_of_acquisition,
    }


def parse_ais_pdf(filepath):
    result = {
        "assessee": {},
        "salary": [],
        "dividends": [],
        "interest": [],
        "cg_transactions": [],
    }
    current_cg_source = "Equity / Equity MF"

    with pdfplumber.open(filepath) as pdf:
        # --- Page 1: assessee info ---
        result["assessee"] = parse_assessee_info(pdf.pages[0].extract_text() or "")

        for pageno, page in enumerate(pdf.pages):
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    cells = _flatten_row(row)
                    if not cells:
                        continue

                    # --- Info rows: contain an Information Code ---
                    joined = " ".join(cells)

                    if re.search(r"\bTDS-192\b", joined):
                        # Salary: source = employer, last numeric token = gross amount
                        m = re.search(r"TDS-192\s+Salary received \(Section 192\)\s+(.*?)\s+(\d+)\s+([\d,]+(?:\.\d+)?)\s*$", joined)
                        if m:
                            employer = m.group(1)
                            amount = _to_num(m.group(3))
                            result["salary"].append({"employer": employer, "gross_salary": amount, "tds": 0.0})
                        continue

                    # --- Quarterly TDS breakdown rows (Q1(Apr-Jun) etc.) - accumulate TDS deducted ---
                    if (len(cells) == 7 and re.match(r"^Q[1-4]\(", cells[1]) and DATE_RE.match(cells[2])
                            and cells[6].lower() in ("active", "inactive") and result["salary"]):
                        if cells[6].lower() == "active":
                            tds_amt = _to_num(cells[4]) or 0.0
                            result["salary"][-1]["tds"] += tds_amt
                        continue

                    if re.search(r"\bTDS-194\b", joined):
                        m = re.search(r"TDS-194\s+Dividend received \(Section 194\)\s+(.*?)\s+(\d+)\s+([\d,]+(?:\.\d+)?)\s*$", joined)
                        if m:
                            source = m.group(1)
                            amount = _to_num(m.group(3))
                            result["dividends"].append({"source": f"{source} (TDS-194)", "amount": amount})
                        continue

                    if re.search(r"\bSFT-015\b", joined):
                        m = re.search(r"SFT-015\s+Dividend income \(SFT-015\)\s+(.*?)\s+(\d+)\s+([\d,]+(?:\.\d+)?)\s*$", joined)
                        if m:
                            source = m.group(1)
                            amount = _to_num(m.group(3))
                            result["dividends"].append({"source": f"{source} (SFT-015)", "amount": amount})
                        continue

                    if re.search(r"SFT-016\(SB\)", joined):
                        m = re.search(r"SFT-016\(SB\)\s+Interest income \(SFT-016\)\s*[\u2013-]\s*Savings\s+(.*?)\s+(\d+)\s+([\d,]+(?:\.\d+)?)\s*$", joined)
                        if m:
                            source = m.group(1)
                            amount = _to_num(m.group(3))
                            result["interest"].append({"source": source, "type": "Savings", "amount": amount})
                        continue

                    if re.search(r"SFT-016\(TD\)", joined):
                        m = re.search(r"SFT-016\(TD\)\s+Interest income \(SFT-016\)\s*[\u2013-]\s*Term Deposit\s+(.*?)\s+(\d+)\s+([\d,]+(?:\.\d+)?)\s*$", joined)
                        if m:
                            source = m.group(1)
                            amount = _to_num(m.group(3))
                            result["interest"].append({"source": source, "type": "Term Deposit", "amount": amount})
                        continue

                    if re.search(r"SFT-17-LES", joined):
                        m = re.search(r"Sale of listed equity share \(Depository\)\s+(.*?)\s+\d+\s+[\d,]+(?:\.\d+)?\s*$", joined)
                        current_cg_source = f"Listed Equity ({_short_registrar(m.group(1))})" if m else "Listed Equity"
                        continue

                    if re.search(r"SFT-18-EMF", joined):
                        m = re.search(r"Sale of unit of equity oriented mutual fund \(RTA\)\s+(.*?)\s+\d+\s+[\d,]+(?:\.\d+)?\s*$", joined)
                        current_cg_source = f"Equity MF ({_short_registrar(m.group(1))})" if m else "Equity MF"
                        continue

                    # --- Otherwise: try to parse as a CG transaction row ---
                    cg = parse_cg_row(cells)
                    if cg:
                        cg["source"] = current_cg_source
                        result["cg_transactions"].append(cg)

    return result


if __name__ == "__main__":
    import json
    import sys
    data = parse_ais_pdf(sys.argv[1])
    print("Assessee:", data["assessee"])
    print("Salary:", data["salary"])
    print("Dividends:", len(data["dividends"]), "entries, total =",
          sum(d["amount"] for d in data["dividends"]))
    print("Interest:", data["interest"])
    print("CG Transactions:", len(data["cg_transactions"]))
    st = sum(c["sale_consideration"] - c["cost_of_acquisition"] for c in data["cg_transactions"] if c["asset_type"] == "ST")
    lt = sum(c["sale_consideration"] - c["cost_of_acquisition"] for c in data["cg_transactions"] if c["asset_type"] == "LT")
    print(f"Net STCG: {st:.2f}, Net LTCG: {lt:.2f}")
