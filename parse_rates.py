#!/usr/bin/env python3
"""
Parse Ability KC contracted_rates.xlsx → rates.json
Source: /Users/levi/.openclaw/workspace/clients/ability/billing-tool/contracted_rates.xlsx
"""

import json
import openpyxl
from pathlib import Path

EXCEL_PATH = Path("/Users/levi/.openclaw/workspace/clients/ability/billing-tool/contracted_rates.xlsx")
OUTPUT_PATH = Path(__file__).parent / "rates.json"

def clean_val(v):
    """Return numeric value or string; skip None and dash placeholders."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 2)
    s = str(v).strip()
    if s in ("-", "", "no", "No", "N/A"):
        return None
    return s

def parse_standard_sheet(ws, sheet_name):
    """Parse a sheet with standard layout: CPT | Desc | Billed | Contracted | Paid"""
    rows = list(ws.iter_rows(values_only=True))
    codes = {}
    for row in rows[1:]:  # skip header
        cpt = row[0]
        if cpt is None:
            continue
        desc = clean_val(row[1])
        billed = clean_val(row[2]) if len(row) > 2 else None
        contracted = clean_val(row[3]) if len(row) > 3 else None
        paid = clean_val(row[4]) if len(row) > 4 else None
        codes[str(cpt)] = {
            "description": desc,
            "billed_rate": billed if isinstance(billed, float) else None,
            "contracted_rate": contracted if isinstance(contracted, float) else contracted,
            "paid_rate": paid if isinstance(paid, float) else paid,
        }
    return codes

def parse_aetna(ws):
    """Aetna: CPT | Desc | Billed | 2010 Contracted | Paid | 2026 rate | ..."""
    rows = list(ws.iter_rows(values_only=True))
    codes = {}
    for row in rows[1:]:
        cpt = row[0]
        if cpt is None:
            continue
        desc = clean_val(row[1])
        billed = clean_val(row[2])
        paid_note = clean_val(row[4])  # "approx 33% of billed charges"
        rate_2026 = clean_val(row[5])  # newest contracted rate
        notes = clean_val(row[8]) if len(row) > 8 else None

        codes[str(cpt)] = {
            "description": desc,
            "billed_rate": billed if isinstance(billed, float) else None,
            "contracted_rate": rate_2026 if isinstance(rate_2026, float) else None,
            "paid_rate": None,
            "paid_note": paid_note if isinstance(paid_note, str) else None,
            "notes": notes,
        }
    return codes

def parse_bcbs(ws):
    """BCBS has 6 sub-plan columns after billed rate."""
    rows = list(ws.iter_rows(values_only=True))
    # Header: CPT | Desc | Billed | BCBS KC contracted | KC 55% | OOA 80% | PCB 55% | BC/BS 46% | Teamsters 80% | Federal 55% | Notes
    sub_plans = [
        {"key": "bcbs_kc", "label": "BCBS Kansas City", "pct": 55},
        {"key": "bcbs_ooa", "label": "BCBS Out of Area", "pct": 80},
        {"key": "bcbs_pcb", "label": "Preferred Care Blue", "pct": 55},
        {"key": "bcbs_bc", "label": "Blue Care / Blue Select", "pct": 46},
        {"key": "bcbs_teamsters", "label": "BCBS Teamsters Union", "pct": 80},
        {"key": "bcbs_federal", "label": "BCBS Federal", "pct": 55},
    ]
    plan_col_offset = 4  # first sub-plan rate is col index 4

    codes = {}
    for row in rows[1:]:
        cpt = row[0]
        if cpt is None:
            continue
        desc = clean_val(row[1])
        billed = clean_val(row[2])
        rates = {}
        for i, plan in enumerate(sub_plans):
            col = plan_col_offset + i
            val = clean_val(row[col]) if col < len(row) else None
            rates[plan["key"]] = val if isinstance(val, float) else None

        codes[str(cpt)] = {
            "description": desc,
            "billed_rate": billed if isinstance(billed, float) else None,
            "sub_plans": rates,
        }
    return codes

def parse_overall_summary(ws):
    """Parse the overall summary sheet for high-level payer rules."""
    rows = list(ws.iter_rows(values_only=True))
    payers = {}
    for row in rows[1:]:
        name = row[0]
        if not name:
            continue
        contracted = clean_val(row[2])
        paid_note = clean_val(row[3])
        per_diem = clean_val(row[4])
        payers[str(name)] = {
            "contracted_note": contracted,
            "paid_note": paid_note,
            "accepts_per_diem": per_diem not in ("No", "no", None, "No contract") if per_diem else False,
        }
    return payers

def main():
    wb = openpyxl.load_workbook(EXCEL_PATH)

    output = {
        "summary": {},
        "payers": {},
        "bcbs": {},
    }

    # Overall summary
    output["summary"] = parse_overall_summary(wb["Overall summary"])

    # BCBS (multi-column)
    output["bcbs"] = parse_bcbs(wb["BCBS "])

    # Standard payers - map sheet name → payer key
    standard_sheets = {
        "Aetna": None,  # custom parser
        "Aetna Medicare": "aetna_medicare",
        "BC Medicare Advantage": "bcbs_medicare_advantage",
        "CIGNA Commercial": "cigna_commercial",
        "CIGNA Medicare Adv": "cigna_medicare_adv",
        "Healthy Blue KS": "healthy_blue_ks",
        "Healthy Blue MO": "healthy_blue_mo",
        "Home State": "home_state",
        "Humana Commercial": "humana_commercial",
        "Humana Medicare": "humana_medicare",
        "Kansas Medicaid": "kansas_medicaid",
        "Medicare": "medicare",
        "Missouri Medicaid": "missouri_medicaid",
        "TriCare": "tricare",
        "UHC Commercial": "uhc_commercial",
        "UHC Community Plan KS": "uhc_community_ks",
        "UHC Community Plan MO": "uhc_community_mo",
        "UHC Medicare": "uhc_medicare",
        "Work Comp": "work_comp",
    }

    for sheet_name, key in standard_sheets.items():
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        if sheet_name == "Aetna":
            output["payers"]["aetna"] = {
                "label": "Aetna Commercial",
                "codes": parse_aetna(ws),
            }
        else:
            label = sheet_name.strip()
            output["payers"][key] = {
                "label": label,
                "codes": parse_standard_sheet(ws, sheet_name),
            }

    output["payers"]["bcbs"] = {
        "label": "Blue Cross Blue Shield (BCBS)",
        "codes": output.pop("bcbs"),
    }

    with open(OUTPUT_PATH, "w") as f:
        json.dump(output, f, indent=2, default=str)

    print(f"Written to {OUTPUT_PATH}")
    print(f"Payers: {list(output['payers'].keys())}")

if __name__ == "__main__":
    main()
