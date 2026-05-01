"""Generates fabricated Q3 2026 borrower update packages from
Prairie Grid Storage LP — three scenarios:

   - baseline   → in compliance, distribution permitted
   - lockup     → rolling DSCR drops below 1.30x → distribution lock-up
   - breach     → rolling DSCR below 1.25x → covenant breach

Designed to look like a real borrower CFO submission: mixed labels,
full $ rather than $'000s, embedded notes, and one minor anomaly.
"""

from __future__ import annotations

import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


PG_GREEN = "1B5E3A"
LIGHT_GREEN = "EAF4EE"
SLATE = "1E2A38"

thin = Side(style="thin", color="C9C6BF")
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)


def H(cell, text, fill=PG_GREEN, color="FFFFFF"):
    cell.value = text
    cell.font = Font(name="Calibri", size=11, bold=True, color=color)
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cell.border = border_all


def L(cell, text, bold=False, indent=1, italic=False):
    cell.value = text
    cell.font = Font(name="Calibri", size=10, bold=bold, italic=italic, color=SLATE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)


def N(cell, val, fmt="#,##0"):
    cell.value = val
    cell.font = Font(name="Calibri", size=10, color=SLATE)
    cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    cell.number_format = fmt
    cell.border = border_all


# ---------------------------------------------------------------------------
# Scenario definitions (all values in full CAD as borrower reports)
# ---------------------------------------------------------------------------

SCENARIOS = {
    "baseline": {
        "filename": "PrairieGrid_Q3_2026_Baseline.xlsx",
        "subject_label": "Q3 2026 Compliance — On Track",
        "narrative": (
            "All financial covenants are expected to remain in compliance for Q3 2026. "
            "Strong dispatch in August offset a brief inverter firmware-related outage; "
            "availability has since recovered."
        ),
        "rev_capacity": 2_810_000,
        "rev_arbitrage": 1_730_000,
        "rev_ancillary": 430_000,
        "opex_om": -715_000,
        "opex_insurance": -255_000,
        "opex_amfee": -100_000,
        "cfads": 4_180_000,
        "cash": 15_440_000,
        "dsra": 6_000_000,
        "mmr": 3_000_000,
        "mwh": 45_100,
        "capacity_factor": 0.257,
        "availability": 0.948,
        "outage_hours": 62,
        "lost_rev": 148_000,
        "rte": 0.858,
        "anomaly_note": "Aug firmware upgrade — see cover",
    },
    "lockup": {
        "filename": "PrairieGrid_Q3_2026_LockupTrigger.xlsx",
        "subject_label": "Q3 2026 Compliance — Reduced Dispatch",
        "narrative": (
            "Q3 2026 results reflect materially lower energy market revenue: "
            "an unplanned Module-B trip on 14 August removed ~25% of nameplate "
            "capacity for 17 days pending OEM warranty repair. We anticipate a "
            "recovery in Q4 once Powin completes the module replacement (ETA "
            "Nov 8). Capacity payments under the SaskPower PPA were partially "
            "abated under §6.2 of the PPA. Management is reviewing whether a "
            "distribution may be made this quarter in light of the lock-up trigger."
        ),
        "rev_capacity": 2_120_000,    # PPA abatement
        "rev_arbitrage": 850_000,     # Reduced dispatch capability
        "rev_ancillary": 280_000,
        "opex_om": -780_000,          # Higher costs from incident
        "opex_insurance": -255_000,
        "opex_amfee": -100_000,
        "cfads": 2_650_000,           # Tight quarter
        "cash": 13_900_000,
        "dsra": 6_000_000,
        "mmr": 3_000_000,
        "mwh": 28_400,                # Materially lower
        "capacity_factor": 0.162,
        "availability": 0.871,        # Below TTM threshold for the quarter
        "outage_hours": 410,
        "lost_rev": 1_240_000,
        "rte": 0.851,
        "anomaly_note": "Module-B incident — see cover and incident report Schedule C",
    },
    "breach": {
        "filename": "PrairieGrid_Q3_2026_CovenantBreach.xlsx",
        "subject_label": "Q3 2026 Compliance — Disclosure of Anticipated Covenant Breach",
        "narrative": (
            "Following extended outages of Modules B and D arising from a "
            "September 9 thermal event, Q3 2026 dispatch fell to ~52% of "
            "budget. The Borrower expects rolling 4Q DSCR to fall below the "
            "1.25x maintenance covenant set forth in §7.02(a) and is "
            "delivering this report as the formal disclosure required under "
            "§6.04(c). The Borrower is preparing a Remediation Plan for "
            "submission within 30 days. A Forbearance and Reservation of "
            "Rights letter from the Lender's counsel is requested."
        ),
        "rev_capacity": 1_550_000,    # PPA abatement materially worse
        "rev_arbitrage": 380_000,
        "rev_ancillary": 130_000,
        "opex_om": -870_000,          # Incident response, increased monitoring
        "opex_insurance": -255_000,
        "opex_amfee": -100_000,
        "cfads": 1_900_000,
        "cash": 11_200_000,           # Drawdown to fund operations
        "dsra": 6_000_000,            # Still funded
        "mmr": 2_400_000,             # Slight decrease
        "mwh": 18_900,
        "capacity_factor": 0.108,
        "availability": 0.792,
        "outage_hours": 920,
        "lost_rev": 2_780_000,
        "rte": 0.847,
        "anomaly_note": "Thermal incident Sept 9 — see Cover and Incident Report Schedule C",
    },
}


def build(scenario: dict) -> Workbook:
    wb = Workbook()
    s = scenario

    # ----- Cover -----
    ws = wb.active
    ws.title = "Cover"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 90

    ws["B2"] = "PRAIRIE GRID STORAGE LP"
    ws["B2"].font = Font(name="Calibri", size=9, bold=True, color=PG_GREEN)
    ws["B3"] = "Quarterly Compliance Certificate & Operating Report"
    ws["B3"].font = Font(name="Calibri", size=16, bold=True, color=SLATE)
    ws["B4"] = "Reporting Period: Q3 2026 (three months ended September 30, 2026)"
    ws["B4"].font = Font(name="Calibri", size=10, italic=True, color=SLATE)

    ws["B6"] = "To:    Canada Infrastructure Bank — Portfolio Management"
    L(ws["B6"], ws["B6"].value, bold=True)
    ws["B7"] = "Attn:  C. Tremblay, Senior Investment Officer"
    L(ws["B7"], ws["B7"].value)
    ws["B8"] = "Re:    Facility CIB-CP-2024-0187 — Prairie Grid BESS Phase 1"
    L(ws["B8"], ws["B8"].value)
    ws["B9"] = f"       {s['subject_label']}"
    L(ws["B9"], ws["B9"].value, bold=True)

    ws["B11"] = (
        "Pursuant to §6.04 of the Credit Agreement, please find enclosed the "
        "unaudited Q3 2026 financial and operating results for Prairie Grid "
        "Storage LP. Figures are prepared on a cash basis consistent with "
        "prior quarters.\n\n" + s["narrative"]
    )
    ws["B11"].font = Font(name="Calibri", size=10, color=SLATE)
    ws["B11"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[11].height = 130

    ws["B14"] = "Sincerely,"
    L(ws["B14"], ws["B14"].value)
    ws["B15"] = "M. Lavoie, CFO"
    L(ws["B15"], ws["B15"].value, bold=True)
    ws["B16"] = "Prairie Grid Storage LP"
    L(ws["B16"], ws["B16"].value)
    ws["B17"] = "Date submitted: 2026-10-22"
    L(ws["B17"], ws["B17"].value, italic=True)

    # ----- Financials -----
    fin = wb.create_sheet("Financials Q3-26")
    fin.sheet_view.showGridLines = False
    fin.column_dimensions["A"].width = 2
    fin.column_dimensions["B"].width = 42
    fin.column_dimensions["C"].width = 18
    fin.column_dimensions["D"].width = 18
    fin.column_dimensions["E"].width = 30

    H(fin.cell(row=2, column=2), "Income Statement — Q3 2026 (CAD)")
    fin.merge_cells("B2:E2")

    fin.cell(row=3, column=5, value="Reported in: full CAD")
    fin.cell(row=3, column=5).font = Font(name="Calibri", size=9, italic=True, color=PG_GREEN)
    fin.cell(row=3, column=5).alignment = Alignment(horizontal="right")

    L(fin.cell(row=4, column=2), "Line Item", bold=True)
    L(fin.cell(row=4, column=3), "Q3 2026", bold=True)
    fin.cell(row=4, column=3).alignment = Alignment(horizontal="right", indent=1)
    L(fin.cell(row=4, column=4), "Q2 2026", bold=True)
    fin.cell(row=4, column=4).alignment = Alignment(horizontal="right", indent=1)
    L(fin.cell(row=4, column=5), "Notes", bold=True)

    L(fin.cell(row=5, column=2), "Revenue", bold=True)

    rev_items = [
        ("  Capacity payments (SaskPower)", s["rev_capacity"], 2_810_000, ""),
        ("  Energy market revenue (arb)", s["rev_arbitrage"], 1_690_000, s["anomaly_note"] if s["rev_arbitrage"] < 1_500_000 else ""),
        ("  Ancillary services (regulation + reserves)", s["rev_ancillary"], 425_000, ""),
    ]
    for i, (lbl, q3, q2, note) in enumerate(rev_items):
        r = 6 + i
        L(fin.cell(row=r, column=2), lbl, indent=2)
        N(fin.cell(row=r, column=3), q3)
        N(fin.cell(row=r, column=4), q2)
        L(fin.cell(row=r, column=5), note, indent=1, italic=True)

    L(fin.cell(row=9, column=2), "Total Revenue", bold=True)
    total_rev_q3 = s["rev_capacity"] + s["rev_arbitrage"] + s["rev_ancillary"]
    total_rev_q2 = 2_810_000 + 1_690_000 + 425_000
    N(fin.cell(row=9, column=3), total_rev_q3)
    fin.cell(row=9, column=3).font = Font(name="Calibri", size=10, bold=True, color=SLATE)
    N(fin.cell(row=9, column=4), total_rev_q2)
    fin.cell(row=9, column=4).font = Font(name="Calibri", size=10, bold=True, color=SLATE)

    L(fin.cell(row=11, column=2), "Operating Costs", bold=True)
    opex_items = [
        ("  O&M (Powin LTSA + site staff)", s["opex_om"], -715_000, ""),
        ("  Insurance & property tax", s["opex_insurance"], -255_000, ""),
        ("  Asset management & admin fee", s["opex_amfee"], -100_000, ""),
    ]
    for i, (lbl, q3, q2, note) in enumerate(opex_items):
        r = 12 + i
        L(fin.cell(row=r, column=2), lbl, indent=2)
        N(fin.cell(row=r, column=3), q3)
        N(fin.cell(row=r, column=4), q2)
        L(fin.cell(row=r, column=5), note, indent=1, italic=True)

    L(fin.cell(row=15, column=2), "Total Operating Costs", bold=True)
    total_opex_q3 = s["opex_om"] + s["opex_insurance"] + s["opex_amfee"]
    total_opex_q2 = -715_000 - 255_000 - 100_000
    N(fin.cell(row=15, column=3), total_opex_q3)
    fin.cell(row=15, column=3).font = Font(name="Calibri", size=10, bold=True, color=SLATE)
    N(fin.cell(row=15, column=4), total_opex_q2)
    fin.cell(row=15, column=4).font = Font(name="Calibri", size=10, bold=True, color=SLATE)

    L(fin.cell(row=17, column=2), "EBITDA", bold=True)
    ebitda_q3 = total_rev_q3 + total_opex_q3
    ebitda_q2 = total_rev_q2 + total_opex_q2
    N(fin.cell(row=17, column=3), ebitda_q3)
    fin.cell(row=17, column=3).font = Font(name="Calibri", size=11, bold=True, color=PG_GREEN)
    N(fin.cell(row=17, column=4), ebitda_q2)
    fin.cell(row=17, column=4).font = Font(name="Calibri", size=11, bold=True, color=PG_GREEN)

    H(fin.cell(row=19, column=2), "Cash, Liquidity & Reserve Accounts (CAD)")
    fin.merge_cells("B19:E19")

    cash_rows = [
        ("Cash flow available for debt service (CFADS)", s["cfads"], 4_250_000, "Calculated per Credit Agreement §1.01"),
        ("Operating cash on hand (period-end)", s["cash"], 14_820_000, "Held at TD operating account"),
        ("Debt Service Reserve Account (DSRA)", s["dsra"], 6_000_000, "Funded at L/C"),
        ("Major Maintenance Reserve (MMR)", s["mmr"], 2_700_000, "Per §3.4 funding schedule"),
        ("Capex spent during quarter", 0, 0, "Project in operational phase"),
    ]
    for i, (lbl, q3, q2, note) in enumerate(cash_rows):
        r = 21 + i
        L(fin.cell(row=r, column=2), lbl, indent=2)
        N(fin.cell(row=r, column=3), q3)
        N(fin.cell(row=r, column=4), q2)
        L(fin.cell(row=r, column=5), note, indent=1, italic=True)

    fin["B28"] = (
        "Note: Q3 figures are management estimates pending final review; "
        "audited annuals will be filed within 120 days of FYE per §6.04(a)."
    )
    fin["B28"].font = Font(name="Calibri", size=9, italic=True, color=SLATE)
    fin.merge_cells("B28:E28")

    # ----- Operating metrics -----
    ops = wb.create_sheet("Operating Metrics")
    ops.sheet_view.showGridLines = False
    ops.column_dimensions["A"].width = 2
    ops.column_dimensions["B"].width = 40
    ops.column_dimensions["C"].width = 18
    ops.column_dimensions["D"].width = 18
    ops.column_dimensions["E"].width = 30

    H(ops.cell(row=2, column=2), "Q3 2026 Plant Performance")
    ops.merge_cells("B2:E2")

    L(ops.cell(row=4, column=2), "Metric", bold=True)
    L(ops.cell(row=4, column=3), "Q3 2026", bold=True)
    ops.cell(row=4, column=3).alignment = Alignment(horizontal="right", indent=1)
    L(ops.cell(row=4, column=4), "Q2 2026", bold=True)
    ops.cell(row=4, column=4).alignment = Alignment(horizontal="right", indent=1)
    L(ops.cell(row=4, column=5), "Comments", bold=True)

    metrics = [
        ("Energy discharged (MWh)", s["mwh"], 42_800, "", "#,##0"),
        ("Capacity factor", s["capacity_factor"], 0.243, "", "0.0%"),
        ("Availability", s["availability"], 0.972, s["anomaly_note"], "0.0%"),
        ("Round-trip efficiency", s["rte"], 0.857, "", "0.0%"),
        ("Forced outage hours", s["outage_hours"], 38, "", "#,##0"),
        ("Lost revenue (outage attributable)", s["lost_rev"], 92_000, "", "#,##0"),
    ]
    for i, (lbl, q3, q2, note, fmt) in enumerate(metrics):
        r = 5 + i
        L(ops.cell(row=r, column=2), lbl, indent=2)
        N(ops.cell(row=r, column=3), q3, fmt=fmt)
        N(ops.cell(row=r, column=4), q2, fmt=fmt)
        L(ops.cell(row=r, column=5), note, indent=1, italic=True)

    # ----- Compliance Cert -----
    cert = wb.create_sheet("Compliance Cert")
    cert.sheet_view.showGridLines = False
    cert.column_dimensions["A"].width = 2
    cert.column_dimensions["B"].width = 80

    H(cert.cell(row=2, column=2), "Officer's Compliance Certificate")
    cert["B4"] = (
        "I, Marie Lavoie, Chief Financial Officer of Prairie Grid Storage LP, "
        "hereby certify, in my capacity as such and not in my personal capacity, that:"
    )
    cert["B4"].alignment = Alignment(wrap_text=True, vertical="top")
    cert["B4"].font = Font(name="Calibri", size=10, color=SLATE)
    cert.row_dimensions[4].height = 35

    if scenario["filename"].endswith("Baseline.xlsx"):
        certs = [
            "(a) the financial information contained in this report is true and correct in all material respects;",
            "(b) no Default or Event of Default has occurred and is continuing as of the date hereof;",
            "(c) the Borrower is in compliance with all financial covenants set forth in §7.02 of the Credit Agreement;",
            "(d) the Borrower has maintained the Debt Service Reserve Account at the Required Balance throughout the period;",
            "(e) no event has occurred which, with the giving of notice or lapse of time, would constitute a Default.",
        ]
    elif scenario["filename"].endswith("LockupTrigger.xlsx"):
        certs = [
            "(a) the financial information contained in this report is true and correct in all material respects;",
            "(b) no Default or Event of Default has occurred and is continuing as of the date hereof;",
            "(c) the Borrower's rolling 4-quarter DSCR is expected to fall below the 1.30x distribution lock-up "
            "threshold for Q3 2026; the Borrower has voluntarily suspended distributions effective the date hereof;",
            "(d) the Borrower has maintained the Debt Service Reserve Account at the Required Balance throughout the period;",
            "(e) the Module-B incident is being remediated under the Powin Long-Term Service Agreement.",
        ]
    else:
        certs = [
            "(a) the financial information contained in this report is true and correct in all material respects;",
            "(b) the Borrower hereby DISCLOSES that the rolling 4-quarter DSCR is expected to fall below the "
            "1.25x maintenance covenant set forth in §7.02(a) of the Credit Agreement; this notice is delivered "
            "as required under §6.04(c) and §8.01(b);",
            "(c) the Borrower will deliver a Remediation Plan within 30 days of the date hereof;",
            "(d) the Debt Service Reserve Account remains funded at the Required Balance;",
            "(e) the Borrower requests a meeting with the Lender within 14 days to discuss the foregoing.",
        ]
    for i, c in enumerate(certs):
        r = 6 + i * 2
        cert.cell(row=r, column=2, value=c)
        cert.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
        cert.cell(row=r, column=2).font = Font(name="Calibri", size=10, color=SLATE)
        cert.row_dimensions[r].height = 35

    cert["B18"] = "Signed: M. Lavoie, CFO    Date: 2026-10-22"
    cert["B18"].font = Font(name="Calibri", size=10, bold=True, color=SLATE)

    return wb


def main():
    out_dir = "/home/user/Financial-Models/data"
    for key, sc in SCENARIOS.items():
        wb = build(sc)
        path = f"{out_dir}/{sc['filename']}"
        wb.save(path)
        print(f"Wrote {path}")


if __name__ == "__main__":
    main()
