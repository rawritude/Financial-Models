"""Generates a fabricated CIB-flavor project finance deal model.

Deal: Prairie Grid Battery Storage Phase 1
- $185M CIB Senior Secured Concessional Loan
- 25-year tenor, 4.15% fixed
- Borrower: Prairie Grid Storage LP (SPV)
- Asset: 200 MW / 800 MWh grid-scale BESS, Saskatchewan
- Closed Q4 2024, Operations commenced Q2 2025
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from datetime import date

OUT = "/home/user/Financial-Models/data/CIB_PrairieGrid_DealModel_v14.xlsx"

NAVY = "0B2545"
GOLD = "C5A572"
SLATE = "1E2A38"
LIGHT = "F4F1EA"
GREY = "D9D6D0"
RED = "8B2E2A"
GREEN = "2E5E3A"

thin = Side(style="thin", color="B8B5AE")
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)


def style_header(cell, fill=NAVY, color="FFFFFF", size=11):
    cell.font = Font(name="Calibri", bold=True, size=size, color=color)
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cell.border = border_all


def style_label(cell, bold=False, indent=1):
    cell.font = Font(name="Calibri", size=10, bold=bold, color=SLATE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)


def style_input(cell, fmt="#,##0"):
    cell.font = Font(name="Calibri", size=10, color="0050A0", bold=True)
    cell.fill = PatternFill("solid", fgColor="EAF2FB")
    cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    cell.number_format = fmt
    cell.border = border_all


def style_calc(cell, fmt="#,##0"):
    cell.font = Font(name="Calibri", size=10, color=SLATE)
    cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    cell.number_format = fmt
    cell.border = border_all


def style_section(cell):
    cell.font = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=SLATE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)


wb = Workbook()

# =========================================================================
# Sheet 1: Cover
# =========================================================================
cover = wb.active
cover.title = "Cover"
cover.sheet_view.showGridLines = False

cover.column_dimensions["A"].width = 2
cover.column_dimensions["B"].width = 36
cover.column_dimensions["C"].width = 42

cover["B2"] = "CANADA INFRASTRUCTURE BANK"
cover["B2"].font = Font(name="Calibri", size=9, bold=True, color=GOLD)
cover["B3"] = "Project Finance — Deal Model"
cover["B3"].font = Font(name="Calibri", size=18, bold=True, color=NAVY)
cover["B4"] = "Confidential — Internal Use Only"
cover["B4"].font = Font(name="Calibri", size=9, italic=True, color=SLATE)

cover["B6"] = "Prairie Grid Battery Storage — Phase 1"
cover["B6"].font = Font(name="Calibri", size=14, bold=True, color=SLATE)

facts = [
    ("Deal ID", "CIB-CP-2024-0187"),
    ("Sector", "Clean Power — Energy Storage"),
    ("Borrower", "Prairie Grid Storage LP"),
    ("Sponsor", "Northwind Renewables Inc. (60%) / SaskFirst Capital (40%)"),
    ("Asset", "200 MW / 800 MWh Lithium-Ion BESS, Estevan SK"),
    ("Facility Type", "Senior Secured Concessional Term Loan"),
    ("Commitment (CAD)", "$185,000,000"),
    ("Coupon", "4.15% fixed, semi-annual"),
    ("Tenor", "25 years from Financial Close"),
    ("Financial Close", "2024-11-22"),
    ("Commercial Operations Date (COD)", "2025-04-30"),
    ("Maturity", "2049-11-22"),
    ("Model Version", "v14 (post-Q2 2026 update)"),
    ("Last Updated By", "C. Tremblay, Portfolio Mgmt"),
    ("Last Updated", "2026-02-14"),
]
for i, (k, v) in enumerate(facts, start=8):
    cover.cell(row=i, column=2, value=k)
    style_label(cover.cell(row=i, column=2), bold=True)
    cover.cell(row=i, column=3, value=v)
    style_label(cover.cell(row=i, column=3))

cover["B25"] = "Sheet Map"
style_section(cover["B25"])
cover["C25"] = ""
style_section(cover["C25"])
sheets = [
    ("Inputs", "Borrower-reported quarterly inputs (agent-updated)"),
    ("Operations", "Operating metrics — dispatch, capacity factor, availability"),
    ("DebtSchedule", "Amortization schedule and reserve account balances"),
    ("Covenants", "Financial covenant tests vs. Credit Agreement thresholds"),
    ("Outputs", "Computed outputs: DSCR, compliance status, notice triggers"),
]
for i, (s, d) in enumerate(sheets, start=26):
    cover.cell(row=i, column=2, value=s)
    style_label(cover.cell(row=i, column=2), bold=True)
    cover.cell(row=i, column=3, value=d)
    style_label(cover.cell(row=i, column=3))


# =========================================================================
# Sheet 2: Inputs (the cells the agent will update)
# =========================================================================
inp = wb.create_sheet("Inputs")
inp.sheet_view.showGridLines = False
inp.column_dimensions["A"].width = 2
inp.column_dimensions["B"].width = 38
for col in range(3, 11):
    inp.column_dimensions[get_column_letter(col)].width = 16

inp["B2"] = "Quarterly Borrower Inputs (CAD '000s unless noted)"
style_header(inp["B2"], fill=NAVY)
inp.merge_cells("B2:I2")

# Period headers
periods = ["Q3 2025", "Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026", "Q4 2026 (F)"]
inp.cell(row=4, column=2, value="Reporting Period")
style_label(inp.cell(row=4, column=2), bold=True)
for j, p in enumerate(periods):
    c = inp.cell(row=4, column=3 + j, value=p)
    c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=SLATE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border_all

# Section: Income Statement
inp.cell(row=6, column=2, value="INCOME STATEMENT")
style_section(inp.cell(row=6, column=2))
for j in range(6):
    style_section(inp.cell(row=6, column=3 + j))

is_rows = [
    ("Capacity Payments (SaskPower PPA)", [2680, 2780, 2820, 2810, None, 2850]),
    ("Energy Arbitrage Revenue", [1380, 1620, 1740, 1690, None, 1620]),
    ("Ancillary Services Revenue", [340, 410, 440, 425, None, 430]),
    ("Total Revenue", "SUM"),
    ("Operations & Maintenance", [-680, -700, -710, -715, None, -730]),
    ("Insurance & Property Tax", [-250, -250, -255, -255, None, -260]),
    ("Asset Management Fee", [-95, -95, -100, -100, None, -100]),
    ("Total Operating Expenses", "SUM_OPEX"),
    ("EBITDA", "EBITDA"),
]
row = 7
for label, vals in is_rows:
    inp.cell(row=row, column=2, value=label)
    style_label(inp.cell(row=row, column=2), bold=(label.startswith("Total") or label == "EBITDA"), indent=2 if not (label.startswith("Total") or label == "EBITDA") else 1)
    if vals == "SUM":
        for j in range(6):
            col = get_column_letter(3 + j)
            cell = inp.cell(row=row, column=3 + j, value=f"={col}7+{col}8+{col}9")
            style_calc(cell)
            cell.font = Font(name="Calibri", size=10, bold=True, color=SLATE)
    elif vals == "SUM_OPEX":
        for j in range(6):
            col = get_column_letter(3 + j)
            cell = inp.cell(row=row, column=3 + j, value=f"={col}11+{col}12+{col}13")
            style_calc(cell)
            cell.font = Font(name="Calibri", size=10, bold=True, color=SLATE)
    elif vals == "EBITDA":
        for j in range(6):
            col = get_column_letter(3 + j)
            cell = inp.cell(row=row, column=3 + j, value=f"={col}10+{col}14")
            style_calc(cell)
            cell.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
    else:
        for j, v in enumerate(vals):
            cell = inp.cell(row=row, column=3 + j)
            if v is None:
                cell.value = None
                cell.fill = PatternFill("solid", fgColor="FFF7E0")
                cell.border = border_all
            else:
                cell.value = v
                style_input(cell)
    row += 1

# Section: Cash Flow & Reserves
row += 1
inp.cell(row=row, column=2, value="CASH FLOW & RESERVES")
style_section(inp.cell(row=row, column=2))
for j in range(6):
    style_section(inp.cell(row=row, column=3 + j))
row += 1

cf_rows = [
    ("Cash Flow Available for Debt Service (CFADS)", [3950, 4180, 4310, 4250, None, 4350]),
    ("Cash on Hand (period-end)", [12400, 13100, 14250, 14820, None, 15100]),
    ("Debt Service Reserve Account Balance", [6000, 6000, 6000, 6000, None, 6000]),
    ("Major Maintenance Reserve Balance", [1800, 2100, 2400, 2700, None, 3000]),
    ("Capex Spent (in-period)", [0, 0, 0, 0, None, 0]),
]
for label, vals in cf_rows:
    inp.cell(row=row, column=2, value=label)
    style_label(inp.cell(row=row, column=2), indent=2)
    for j, v in enumerate(vals):
        cell = inp.cell(row=row, column=3 + j)
        if v is None:
            cell.value = None
            cell.fill = PatternFill("solid", fgColor="FFF7E0")
            cell.border = border_all
        else:
            cell.value = v
            style_input(cell)
    row += 1

# Mark Q3 2026 column as the period to be updated
inp.cell(row=4, column=7).fill = PatternFill("solid", fgColor=GOLD)
inp.cell(row=4, column=7).font = Font(name="Calibri", size=10, bold=True, color=SLATE)

inp["B23"] = "Cells highlighted amber are pending Q3 2026 update from borrower."
inp["B23"].font = Font(name="Calibri", size=9, italic=True, color=SLATE)
inp.merge_cells("B23:H23")


# =========================================================================
# Sheet 3: Operations
# =========================================================================
ops = wb.create_sheet("Operations")
ops.sheet_view.showGridLines = False
ops.column_dimensions["A"].width = 2
ops.column_dimensions["B"].width = 38
for col in range(3, 11):
    ops.column_dimensions[get_column_letter(col)].width = 16

ops["B2"] = "Operating Metrics"
style_header(ops["B2"], fill=NAVY)
ops.merge_cells("B2:I2")

ops.cell(row=4, column=2, value="Reporting Period")
style_label(ops.cell(row=4, column=2), bold=True)
for j, p in enumerate(periods):
    c = ops.cell(row=4, column=3 + j, value=p)
    c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=SLATE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border_all

op_rows = [
    ("MWh Discharged", [38400, 41200, 44100, 42800, None, 43200], "#,##0"),
    ("Capacity Factor (%)", [0.218, 0.234, 0.251, 0.243, None, 0.245], "0.0%"),
    ("Availability (%)", [0.978, 0.981, 0.985, 0.972, None, 0.985], "0.0%"),
    ("Round-trip Efficiency (%)", [0.864, 0.861, 0.859, 0.857, None, 0.860], "0.0%"),
    ("Forced Outage Hours", [48, 41, 33, 62, None, 33], "#,##0"),
    ("Lost Revenue from Outage ($'000s)", [105, 92, 71, 148, None, 70], "#,##0"),
]
row = 6
for label, vals, fmt in op_rows:
    ops.cell(row=row, column=2, value=label)
    style_label(ops.cell(row=row, column=2), indent=2)
    for j, v in enumerate(vals):
        cell = ops.cell(row=row, column=3 + j)
        if v is None:
            cell.value = None
            cell.fill = PatternFill("solid", fgColor="FFF7E0")
            cell.border = border_all
        else:
            cell.value = v
            style_input(cell, fmt=fmt)
    row += 1


# =========================================================================
# Sheet 4: DebtSchedule
# =========================================================================
ds = wb.create_sheet("DebtSchedule")
ds.sheet_view.showGridLines = False
ds.column_dimensions["A"].width = 2
ds.column_dimensions["B"].width = 22
for col in range(3, 9):
    ds.column_dimensions[get_column_letter(col)].width = 18

ds["B2"] = "Debt Service Schedule (CAD '000s)"
style_header(ds["B2"], fill=NAVY)
ds.merge_cells("B2:H2")

headers = ["Period", "Opening Balance", "Scheduled Principal", "Interest", "Total Debt Service", "Closing Balance"]
for j, h in enumerate(headers):
    c = ds.cell(row=4, column=2 + j, value=h)
    c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=SLATE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border_all

# Mortgage-style amortization for $185M @ 4.15% over 25 years, semi-annual
principal = 185000.0
rate = 0.0415 / 2
n = 50
pmt = principal * rate / (1 - (1 + rate) ** -n)
schedule = []
bal = principal
period_dates = [
    "2025 H1", "2025 H2", "2026 H1", "2026 H2", "2027 H1", "2027 H2",
    "2028 H1", "2028 H2",
]
for i, label in enumerate(period_dates):
    interest = bal * rate
    prin = pmt - interest
    new_bal = bal - prin
    schedule.append((label, bal, prin, interest, pmt, new_bal))
    bal = new_bal

for i, (label, opn, prin, inter, total, close) in enumerate(schedule):
    r = 5 + i
    ds.cell(row=r, column=2, value=label)
    style_label(ds.cell(row=r, column=2), indent=1)
    for j, v in enumerate([opn, prin, inter, total, close]):
        cell = ds.cell(row=r, column=3 + j, value=round(v, 2))
        style_calc(cell, fmt="#,##0.00")
        if i == 3:  # Highlight current period (2026 H2 covers Q3+Q4 2026)
            cell.fill = PatternFill("solid", fgColor="FFF7E0")

ds["B16"] = "Required DSRA balance (6 months DS)"
style_label(ds["B16"], bold=True)
ds["F16"] = round(pmt, 2)
style_calc(ds["F16"], fmt="#,##0.00")


# =========================================================================
# Sheet 5: Covenants
# =========================================================================
cov = wb.create_sheet("Covenants")
cov.sheet_view.showGridLines = False
cov.column_dimensions["A"].width = 2
cov.column_dimensions["B"].width = 38
for col in range(3, 9):
    cov.column_dimensions[get_column_letter(col)].width = 18

cov["B2"] = "Financial Covenants — Credit Agreement §7.02"
style_header(cov["B2"], fill=NAVY)
cov.merge_cells("B2:G2")

cov_headers = ["Covenant", "Threshold", "Test Type", "Q2 2026 Actual", "Q3 2026 Actual", "Status"]
for j, h in enumerate(cov_headers):
    c = cov.cell(row=4, column=2 + j, value=h)
    c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=SLATE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border_all

covenants = [
    ("DSCR (rolling 4Q)", "≥ 1.25x", "Maintenance", "1.41x", None, None),
    ("DSCR — Distribution Lock-up", "≥ 1.30x", "Lock-up Trigger", "1.41x", None, None),
    ("Debt Service Reserve Account", "≥ 6 months DS", "Maintenance", "$6,000k vs $5,980k req'd", None, None),
    ("Minimum Liquidity", "≥ $10,000k", "Maintenance", "$14,820k", None, None),
    ("Major Maintenance Reserve", "≥ Schedule §3.4", "Maintenance", "$2,700k vs $2,500k req'd", None, None),
    ("Availability (TTM avg)", "≥ 95.0%", "Operating", "97.9%", None, None),
]
for i, (name, thr, ttype, q2, q3, status) in enumerate(covenants):
    r = 5 + i
    cov.cell(row=r, column=2, value=name)
    style_label(cov.cell(row=r, column=2), indent=1)
    cov.cell(row=r, column=3, value=thr)
    style_calc(cov.cell(row=r, column=3))
    cov.cell(row=r, column=3).alignment = Alignment(horizontal="center", indent=1)
    cov.cell(row=r, column=4, value=ttype)
    style_calc(cov.cell(row=r, column=4))
    cov.cell(row=r, column=4).alignment = Alignment(horizontal="center", indent=1)
    cov.cell(row=r, column=5, value=q2)
    style_calc(cov.cell(row=r, column=5))
    cov.cell(row=r, column=5).alignment = Alignment(horizontal="center", indent=1)
    # Q3 cells left blank for agent to fill
    c = cov.cell(row=r, column=6)
    c.fill = PatternFill("solid", fgColor="FFF7E0")
    c.border = border_all
    s = cov.cell(row=r, column=7)
    s.fill = PatternFill("solid", fgColor="FFF7E0")
    s.border = border_all


# =========================================================================
# Sheet 6: Outputs (computed deliverables)
# =========================================================================
out = wb.create_sheet("Outputs")
out.sheet_view.showGridLines = False
out.column_dimensions["A"].width = 2
out.column_dimensions["B"].width = 40
out.column_dimensions["C"].width = 22

out["B2"] = "Quarterly Outputs — Q3 2026"
style_header(out["B2"], fill=NAVY)
out.merge_cells("B2:C2")

output_rows = [
    ("Reporting Period", "Q3 2026"),
    ("CFADS ($'000s)", None),
    ("Total Debt Service ($'000s)", None),
    ("DSCR — Quarterly", None),
    ("DSCR — Rolling 4Q", None),
    ("Covenant Compliance Status", None),
    ("Distribution Lock-up Triggered?", None),
    ("Notice Required?", None),
    ("Notice Type", None),
    ("Next Interest Payment Due Date", None),
    ("Next Interest Payment Amount ($'000s)", None),
]
for i, (label, val) in enumerate(output_rows):
    r = 4 + i
    out.cell(row=r, column=2, value=label)
    style_label(out.cell(row=r, column=2), bold=(i == 0 or "Status" in label or "Notice" in label), indent=1)
    c = out.cell(row=r, column=3, value=val)
    c.fill = PatternFill("solid", fgColor="FFF7E0")
    c.border = border_all
    c.alignment = Alignment(horizontal="right", indent=1)
    c.font = Font(name="Calibri", size=10, color=SLATE)


# =========================================================================
# Define named ranges so the agent has stable handles
# =========================================================================
def add_name(name, ref):
    wb.defined_names[name] = DefinedName(name=name, attr_text=ref)


add_name("REV_CAPACITY_Q3_2026", "Inputs!$G$7")
add_name("REV_ARBITRAGE_Q3_2026", "Inputs!$G$8")
add_name("REV_ANCILLARY_Q3_2026", "Inputs!$G$9")
add_name("OPEX_OM_Q3_2026", "Inputs!$G$11")
add_name("OPEX_INSURANCE_Q3_2026", "Inputs!$G$12")
add_name("OPEX_AMFEE_Q3_2026", "Inputs!$G$13")
add_name("CFADS_Q3_2026", "Inputs!$G$17")
add_name("CASH_Q3_2026", "Inputs!$G$18")
add_name("DSRA_Q3_2026", "Inputs!$G$19")
add_name("MMR_Q3_2026", "Inputs!$G$20")
add_name("MWH_Q3_2026", "Operations!$G$6")
add_name("AVAIL_Q3_2026", "Operations!$G$8")
add_name("DSCR_QUARTERLY", "Outputs!$C$7")
add_name("DSCR_ROLLING", "Outputs!$C$8")
add_name("COMPLIANCE_STATUS", "Outputs!$C$9")
add_name("LOCKUP_TRIGGERED", "Outputs!$C$10")
add_name("NOTICE_REQUIRED", "Outputs!$C$11")
add_name("NOTICE_TYPE", "Outputs!$C$12")
add_name("NEXT_INT_DATE", "Outputs!$C$13")
add_name("NEXT_INT_AMOUNT", "Outputs!$C$14")

wb.save(OUT)
print(f"Wrote {OUT}")
