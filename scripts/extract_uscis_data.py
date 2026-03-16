"""
Extract O-1, EB-1A, and EB-2 NIW data from USCIS I-129 and I-140 quarterly files.
Outputs a consolidated CSV to data/processed/uscis_visa_quarterly.csv
"""

import os
import openpyxl
import csv
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = BASE_DIR / "data" / "raw" / "uscis"
OUT_DIR = BASE_DIR / "data" / "processed"
OUT_FILE = OUT_DIR / "uscis_visa_quarterly.csv"

MONTH_TO_QUARTER = {
    "October": "Q1", "November": "Q1", "December": "Q1",
    "January": "Q2", "February": "Q2", "March": "Q2",
    "April": "Q3", "May": "Q3", "June": "Q3",
    "July": "Q4", "August": "Q4", "September": "Q4",
}


def extract_o1_data():
    """Extract O-1 monthly data from I-129 files and aggregate to quarterly."""
    rows = []

    # File 1: FY2017-FY2024 (use the more complete file)
    rows += _parse_i129_o_sheet(
        RAW_DIR / "i129_quarterly_request_for_evidence_fy2017_fy2024_q4.xlsx",
        "i129_FY24q4_O",
        has_pending=False,
    )

    # File 2: FY2025 Q1-Q3
    rows += _parse_i129_o_sheet(
        RAW_DIR / "i129_quarterly_request_for_evidence_fy2025_q3.xlsx",
        "i129_FY25q3_O",
        has_pending=True,
    )

    # Aggregate monthly rows to quarterly
    quarterly = {}
    for r in rows:
        key = (r["fiscal_year"], r["quarter"])
        if key not in quarterly:
            quarterly[key] = {
                "receipts": 0, "approvals": 0, "denials": 0,
                "completions": 0, "rfe_completions": 0, "pending": None,
            }
        q = quarterly[key]
        q["receipts"] += r["receipts"]
        q["approvals"] += r["approvals"]
        q["denials"] += r["denials"]
        q["completions"] += r["completions"]
        q["rfe_completions"] += r["rfe_completions"]
        # Pending is a point-in-time snapshot; take the last month's value in the quarter
        if r["pending"] is not None:
            q["pending"] = r["pending"]

    result = []
    for (fy, qtr), q in sorted(quarterly.items()):
        completions = q["completions"]
        approval_rate = round(q["approvals"] / completions, 4) if completions else None
        rfe_rate = round(q["rfe_completions"] / completions, 4) if completions else None
        result.append({
            "fiscal_year": fy,
            "quarter": qtr,
            "pathway": "O-1",
            "receipts": q["receipts"],
            "approvals": q["approvals"],
            "denials": q["denials"],
            "approval_rate": approval_rate,
            "rfe_rate": rfe_rate,
            "pending": q["pending"],
        })
    return result


def _parse_i129_o_sheet(filepath, sheet_name, has_pending):
    """Parse monthly rows from an I-129 O visa sheet."""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb[sheet_name]
    rows = []
    current_fy = None

    for row in ws.iter_rows(min_row=7, values_only=True):
        cell0 = row[0]
        # Skip total/summary rows
        if cell0 is not None and isinstance(cell0, str) and "Total" in cell0:
            continue
        # Update fiscal year when present
        if cell0 is not None and isinstance(cell0, (int, float)):
            current_fy = int(cell0)
        month = row[1]
        if month is None or current_fy is None:
            continue
        month_str = str(month).strip()
        if month_str not in MONTH_TO_QUARTER:
            continue

        def safe_int(v):
            return int(v) if v is not None else 0

        receipts = safe_int(row[2])
        approvals = safe_int(row[3])
        denials = safe_int(row[4])
        completions = safe_int(row[5])

        if has_pending:
            pending = safe_int(row[6])
            rfe_completions = safe_int(row[8])
        else:
            pending = None
            rfe_completions = safe_int(row[7])

        rows.append({
            "fiscal_year": current_fy,
            "quarter": MONTH_TO_QUARTER[month_str],
            "receipts": receipts,
            "approvals": approvals,
            "denials": denials,
            "completions": completions,
            "rfe_completions": rfe_completions,
            "pending": pending,
        })

    wb.close()
    return rows


def extract_stem_factsheet_data():
    """Extract historical annual O-1A and EB-2 NIW data from STEM fact sheet figures."""
    results = []

    # O-1A (STEM subset of O-1) — receipts and approvals by fiscal year
    o1a_data = {
        2018: (7060, 6530),
        2019: (7550, 6910),
        2020: (6520, 6070),
        2021: (7710, 7320),
        2022: (9970, 9120),
        2023: (10010, 9490),
    }
    for fy, (receipts, approvals) in o1a_data.items():
        denials = receipts - approvals
        completions = approvals + denials
        approval_rate = round(approvals / completions, 4) if completions else None
        results.append({
            "fiscal_year": fy, "quarter": "Annual", "pathway": "O-1A",
            "receipts": receipts, "approvals": approvals, "denials": denials,
            "approval_rate": approval_rate, "rfe_rate": None, "pending": None,
        })

    # EB-2 total receipts/approvals and NIW share percentages
    eb2_total = {
        2018: (55780, 52900),
        2019: (56460, 53360),
        2020: (52340, 47770),
        2021: (70600, 57810),
        2022: (84470, 92280),
        2023: (93080, 81380),
    }
    niw_receipt_pct = {
        2018: 0.14, 2019: 0.15, 2020: 0.17,
        2021: 0.21, 2022: 0.26, 2023: 0.43,
    }
    niw_approval_rate = {
        2018: 0.91, 2019: 0.90, 2020: 0.85,
        2021: 0.86, 2022: 0.96, 2023: 0.80,
    }

    for fy, (total_rec, _total_app) in eb2_total.items():
        niw_receipts = round(total_rec * niw_receipt_pct[fy])
        niw_approvals = round(niw_receipts * niw_approval_rate[fy])
        niw_denials = niw_receipts - niw_approvals
        completions = niw_approvals + niw_denials
        approval_rate = round(niw_approvals / completions, 4) if completions else None
        results.append({
            "fiscal_year": fy, "quarter": "Annual", "pathway": "EB-2 NIW",
            "receipts": niw_receipts, "approvals": niw_approvals, "denials": niw_denials,
            "approval_rate": approval_rate, "rfe_rate": None, "pending": None,
        })

    return results


def extract_i140_historical_approvals():
    """Extract annual EB-1A and EB-2 NIW approvals from the historical receipts-by-class file."""
    filepath = RAW_DIR / "i140_rec_by_class_country_fy2025_q3.xlsx"
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb["All Countries FY25"]

    # Row 4 has fiscal year headers starting at column B (index 1)
    header_row = list(ws.iter_rows(min_row=4, max_row=4, values_only=True))[0]
    fiscal_years = [int(v) for v in header_row[1:] if isinstance(v, (int, float))]

    # Target rows: E11 approvals (row 15), NIW approvals (row 25)
    targets = {
        "Aliens with Extraordinary Ability (E11)": "EB-1A",
        "National Interest Waiver (NIW)": "EB-2 NIW",
    }

    results = []
    for row in ws.iter_rows(min_row=5, max_row=30, values_only=True):
        label = row[0]
        if label not in targets:
            continue
        pathway = targets[label]
        for i, fy in enumerate(fiscal_years):
            approvals = row[1 + i]
            if approvals is None or approvals == 0:
                continue
            results.append({
                "fiscal_year": fy, "quarter": "Annual", "pathway": pathway,
                "receipts": None, "approvals": int(approvals), "denials": None,
                "approval_rate": None, "rfe_rate": None, "pending": None,
            })

    wb.close()
    return results


def extract_i140_data():
    """Extract EB-1A (E11) and EB-2 NIW data from I-140 RADP Summary sheets."""
    results = []

    files_fy = [
        (RAW_DIR / "i140_fy2024_q4.xlsx", 2024),
        (RAW_DIR / "i140_fy2025_q3_0.xlsx", 2025),
    ]

    # Row labels to match and their pathway names
    targets = {
        "Alien of Extraordinary Ability (E11)": "EB-1A",
        "National Interest Waiver (NIW)": "EB-2 NIW",
    }

    for filepath, fy in files_fy:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb["RADP Summary"]

        for row in ws.iter_rows(min_row=6, max_row=17, values_only=True):
            label = row[0]
            if label not in targets:
                continue
            pathway = targets[label]

            # Each quarter occupies 4 columns: Received, Approved, Denied, Pending
            # Q1: cols 1-4, Q2: cols 5-8, Q3: cols 9-12, Q4: cols 13-16
            for qi, qname in enumerate(["Q1", "Q2", "Q3", "Q4"]):
                base = 1 + qi * 4
                received = row[base]
                approved = row[base + 1]
                denied = row[base + 2]
                pending = row[base + 3]

                # Skip quarters with no data (zeros in FY2025 Q4)
                if received == 0 and approved == 0 and denied == 0 and pending == 0:
                    continue

                completions = (approved or 0) + (denied or 0)
                approval_rate = round(approved / completions, 4) if completions else None

                results.append({
                    "fiscal_year": fy,
                    "quarter": qname,
                    "pathway": pathway,
                    "receipts": received,
                    "approvals": approved,
                    "denials": denied,
                    "approval_rate": approval_rate,
                    "rfe_rate": None,  # Not available in I-140 files
                    "pending": pending,
                })

        wb.close()

    return results


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    o1_data = extract_o1_data()
    i140_data = extract_i140_data()
    stem_data = extract_stem_factsheet_data()
    historical_data = extract_i140_historical_approvals()

    # Collect rows from primary sources first
    all_data = o1_data + i140_data + stem_data

    # Track existing keys to avoid duplicates when adding historical approvals
    existing_keys = {(r["fiscal_year"], r["quarter"], r["pathway"]) for r in all_data}
    new_historical = 0
    for r in historical_data:
        key = (r["fiscal_year"], r["quarter"], r["pathway"])
        if key not in existing_keys:
            all_data.append(r)
            existing_keys.add(key)
            new_historical += 1

    # Sort: pathway alpha, then fiscal_year, then quarter (Annual before Q1-Q4)
    quarter_order = {"Annual": 0, "Q1": 1, "Q2": 2, "Q3": 3, "Q4": 4}
    all_data.sort(key=lambda r: (r["pathway"], r["fiscal_year"], quarter_order.get(r["quarter"], 9)))

    fieldnames = [
        "fiscal_year", "quarter", "pathway", "receipts", "approvals",
        "denials", "approval_rate", "rfe_rate", "pending",
    ]

    with open(OUT_FILE, "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(all_data)

    print(f"Wrote {len(all_data)} rows to {OUT_FILE}")
    print(f"  O-1 quarterly rows:      {len(o1_data)}")
    print(f"  O-1A annual rows:        {sum(1 for r in stem_data if r['pathway'] == 'O-1A')}")
    print(f"  EB-1A quarterly rows:    {sum(1 for r in i140_data if r['pathway'] == 'EB-1A')}")
    print(f"  EB-1A annual rows:       {sum(1 for r in all_data if r['pathway'] == 'EB-1A' and r['quarter'] == 'Annual')}")
    print(f"  EB-2 NIW quarterly rows: {sum(1 for r in i140_data if r['pathway'] == 'EB-2 NIW')}")
    print(f"  EB-2 NIW annual rows:    {sum(1 for r in all_data if r['pathway'] == 'EB-2 NIW' and r['quarter'] == 'Annual')}")
    print(f"  Historical (new):        {new_historical}")


if __name__ == "__main__":
    main()
