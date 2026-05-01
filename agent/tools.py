"""In-process MCP tools the agent uses to read/write the deal model and
draft borrower notices.

Design philosophy: small, sharp tools. The agent composes them.
We deliberately avoid one big "do_everything" tool — the goal of the
demo is to show the model reasoning across discrete primitives.
"""

from __future__ import annotations

import json
import shutil
from datetime import date, timedelta
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

from claude_agent_sdk import tool, create_sdk_mcp_server


DATA_DIR = Path("/home/user/Financial-Models/data")
OUTPUT_DIR = Path("/home/user/Financial-Models/output")
WORKING_DIR = Path("/home/user/Financial-Models/output/working")
WORKING_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def _ok(text: str) -> dict[str, Any]:
    return {"content": [{"type": "text", "text": text}]}


def _err(text: str) -> dict[str, Any]:
    return {"content": [{"type": "text", "text": f"ERROR: {text}"}], "is_error": True}


def _resolve(path: str) -> Path:
    """Resolve a path: accept absolute, or look in working/ then data/."""
    p = Path(path)
    if p.is_absolute() and p.exists():
        return p
    for base in (WORKING_DIR, DATA_DIR, Path.cwd()):
        candidate = base / p
        if candidate.exists():
            return candidate
    raise FileNotFoundError(f"Could not locate {path}")


# ----------------------------------------------------------------------
# Inspection
# ----------------------------------------------------------------------


@tool(
    "inspect_workbook",
    "Returns the structure of an Excel workbook — sheet names, dimensions, "
    "and all defined named ranges. Use this first to orient yourself before "
    "reading or writing.",
    {"path": str},
)
async def inspect_workbook(args: dict) -> dict:
    try:
        path = _resolve(args["path"])
    except FileNotFoundError as e:
        return _err(str(e))
    wb = load_workbook(path, data_only=False)
    sheets = []
    for name in wb.sheetnames:
        ws = wb[name]
        sheets.append({"name": name, "dimensions": ws.dimensions, "max_row": ws.max_row, "max_col": ws.max_column})
    names = []
    for n in wb.defined_names:
        dn = wb.defined_names[n]
        names.append({"name": n, "ref": dn.attr_text})
    return _ok(json.dumps({"path": str(path), "sheets": sheets, "named_ranges": names}, indent=2))


@tool(
    "read_range",
    "Reads a rectangular range of cells from a sheet. Returns a 2D array of "
    "values (formulas resolved to cached values where present). Range uses "
    "Excel notation, e.g. 'B4:H17'.",
    {"path": str, "sheet": str, "range": str},
)
async def read_range(args: dict) -> dict:
    try:
        path = _resolve(args["path"])
    except FileNotFoundError as e:
        return _err(str(e))
    wb = load_workbook(path, data_only=True)
    if args["sheet"] not in wb.sheetnames:
        return _err(f"Sheet '{args['sheet']}' not found. Available: {wb.sheetnames}")
    ws = wb[args["sheet"]]
    rows = []
    for row in ws[args["range"]]:
        rows.append([cell.value for cell in row])
    return _ok(json.dumps({"sheet": args["sheet"], "range": args["range"], "values": rows}, default=str, indent=2))


@tool(
    "read_named_cell",
    "Reads a single cell by its named-range identifier (e.g. 'CFADS_Q3_2026').",
    {"path": str, "name": str},
)
async def read_named_cell(args: dict) -> dict:
    try:
        path = _resolve(args["path"])
    except FileNotFoundError as e:
        return _err(str(e))
    wb = load_workbook(path, data_only=True)
    if args["name"] not in wb.defined_names:
        return _err(f"Named range '{args['name']}' not found")
    ref = wb.defined_names[args["name"]].attr_text
    sheet, cell = ref.replace("$", "").split("!")
    val = wb[sheet][cell].value
    return _ok(json.dumps({"name": args["name"], "ref": ref, "value": val}, default=str))


# ----------------------------------------------------------------------
# Mutation
# ----------------------------------------------------------------------


@tool(
    "stage_model",
    "Copies the master deal model into a working area so edits don't touch "
    "the original. Returns the working path. Always call this before writing.",
    {"source_path": str},
)
async def stage_model(args: dict) -> dict:
    try:
        src = _resolve(args["source_path"])
    except FileNotFoundError as e:
        return _err(str(e))
    dest = WORKING_DIR / f"WORKING_{src.name}"
    shutil.copy(src, dest)
    return _ok(json.dumps({"working_path": str(dest), "source": str(src)}))


@tool(
    "write_named_cell",
    "Writes a value into a named cell of the working model. Numeric values "
    "should be passed as numbers, not strings. Returns the prior value so the "
    "agent can construct an audit trail.",
    {"path": str, "name": str, "value": Any},
)
async def write_named_cell(args: dict) -> dict:
    try:
        path = _resolve(args["path"])
    except FileNotFoundError as e:
        return _err(str(e))
    wb = load_workbook(path)
    if args["name"] not in wb.defined_names:
        return _err(f"Named range '{args['name']}' not found")
    ref = wb.defined_names[args["name"]].attr_text
    sheet, cell = ref.replace("$", "").split("!")
    prior = wb[sheet][cell].value
    wb[sheet][cell] = args["value"]
    # Mark agent-touched cell visually
    wb[sheet][cell].fill = PatternFill("solid", fgColor="D6EAD6")
    wb[sheet][cell].font = Font(name="Calibri", size=10, bold=True, color="0B5E2A")
    wb.save(path)
    return _ok(json.dumps({"name": args["name"], "ref": ref, "prior_value": prior, "new_value": args["value"]}, default=str))


@tool(
    "write_cell",
    "Writes a value to a specific cell address (e.g. sheet='Outputs', cell='C7'). "
    "Use this for cells without a named range, like covenant table entries.",
    {"path": str, "sheet": str, "cell": str, "value": Any},
)
async def write_cell(args: dict) -> dict:
    try:
        path = _resolve(args["path"])
    except FileNotFoundError as e:
        return _err(str(e))
    wb = load_workbook(path)
    if args["sheet"] not in wb.sheetnames:
        return _err(f"Sheet '{args['sheet']}' not found")
    ws = wb[args["sheet"]]
    prior = ws[args["cell"]].value
    ws[args["cell"]] = args["value"]
    ws[args["cell"]].fill = PatternFill("solid", fgColor="D6EAD6")
    ws[args["cell"]].font = Font(name="Calibri", size=10, bold=True, color="0B5E2A")
    ws[args["cell"]].alignment = Alignment(horizontal="right", indent=1)
    wb.save(path)
    return _ok(json.dumps({"sheet": args["sheet"], "cell": args["cell"], "prior_value": prior, "new_value": args["value"]}, default=str))


# ----------------------------------------------------------------------
# Calculation helpers
# ----------------------------------------------------------------------


@tool(
    "compute_dscr",
    "Computes Debt Service Coverage Ratio = CFADS / Total Debt Service. "
    "Pass values in consistent units. Returns the ratio rounded to 4 dp.",
    {"cfads": float, "total_debt_service": float},
)
async def compute_dscr(args: dict) -> dict:
    if args["total_debt_service"] == 0:
        return _err("Cannot compute DSCR — debt service is zero")
    dscr = args["cfads"] / args["total_debt_service"]
    return _ok(json.dumps({"dscr": round(dscr, 4), "interpretation": _dscr_band(dscr)}))


def _dscr_band(d: float) -> str:
    if d < 1.00:
        return "DEFAULT — DSCR below 1.00x, insufficient cash to service debt"
    if d < 1.25:
        return "BREACH — Below 1.25x maintenance covenant"
    if d < 1.30:
        return "LOCK-UP — Above maintenance covenant but below 1.30x distribution lock-up trigger"
    if d < 1.50:
        return "COMPLIANT — Within normal operating band"
    return "STRONG — Materially above covenants"


@tool(
    "compute_rolling_dscr",
    "Computes the rolling 4-quarter DSCR given a list of quarterly CFADS "
    "values and the corresponding quarterly debt service amounts. Lists must "
    "be the same length and ordered chronologically (oldest first).",
    {"cfads_values": list, "debt_service_values": list},
)
async def compute_rolling_dscr(args: dict) -> dict:
    cfads = args["cfads_values"]
    ds = args["debt_service_values"]
    if len(cfads) != len(ds):
        return _err("cfads_values and debt_service_values must be same length")
    if not cfads:
        return _err("Empty inputs")
    rolling_cfads = sum(cfads[-4:])
    rolling_ds = sum(ds[-4:])
    if rolling_ds == 0:
        return _err("Rolling debt service is zero")
    rolling = rolling_cfads / rolling_ds
    return _ok(
        json.dumps(
            {
                "rolling_dscr": round(rolling, 4),
                "rolling_cfads": rolling_cfads,
                "rolling_debt_service": rolling_ds,
                "quarters_used": min(4, len(cfads)),
                "interpretation": _dscr_band(rolling),
            }
        )
    )


# ----------------------------------------------------------------------
# Notice drafting
# ----------------------------------------------------------------------

NOTICE_TEMPLATE = """\
CANADA INFRASTRUCTURE BANK
Portfolio Management — Quarterly Compliance Notice

──────────────────────────────────────────────────────────────────────
Date:               {today}
Facility:           {facility_id} — {project_name}
Borrower:           {borrower}
Reporting Period:   {period}
Notice Type:        {notice_type}
──────────────────────────────────────────────────────────────────────

Dear {recipient},

This notice is issued pursuant to §6.04 of the Credit Agreement dated
{closing_date} between Canada Infrastructure Bank, as Lender, and
{borrower}, as Borrower (the "Credit Agreement"). Capitalised terms
not otherwise defined herein shall have the meanings ascribed in the
Credit Agreement.

1. ACKNOWLEDGEMENT OF QUARTERLY REPORT

   The Lender confirms receipt of the Borrower's Quarterly Compliance
   Certificate and Operating Report for {period}, submitted on
   {submitted_date}. The Lender's Portfolio Management team has
   reviewed the materials and updated the deal model accordingly.

2. COVENANT TEST RESULTS

   The following financial covenant calculations have been performed
   on the basis of borrower-reported figures:

       Quarterly DSCR:           {dscr_quarterly:.3f}x
       Rolling 4Q DSCR:          {dscr_rolling:.3f}x  (covenant ≥ 1.25x)
       Distribution Lock-up:     {lockup_status}      (trigger < 1.30x)
       DSRA Balance:             ${dsra:,.0f} (CAD '000s)
       Minimum Liquidity:        ${liquidity:,.0f} (CAD '000s)
       Operating Availability:   {availability:.1%}

   Compliance Status:            {compliance_status}

3. OBSERVATIONS

{observations}

4. PAYMENT NOTICE

   The next scheduled debt service payment under the Facility is due
   on {next_payment_date} in the amount of ${next_payment:,.2f}
   (CAD '000s), comprising scheduled principal and interest as set
   forth in the Amortisation Schedule (Credit Agreement Schedule B).

5. NEXT STEPS

{next_steps}

This notice is delivered in good faith on the basis of the
Borrower-reported figures and does not constitute a waiver of any
right, remedy, or covenant under the Credit Agreement.

Yours truly,

CANADA INFRASTRUCTURE BANK
Portfolio Management
Per: ____________________________
     C. Tremblay
     Senior Investment Officer

cc:  Credit Risk; Legal; File CIB-CP-2024-0187

──────────────────────────────────────────────────────────────────────
Generated by CIB Portfolio Agent — model: {model} — review by an
authorised Investment Officer required before despatch.
──────────────────────────────────────────────────────────────────────
"""


INTERNAL_MEMO_TEMPLATE = """\
═══════════════════════════════════════════════════════════════════════
CIB PORTFOLIO MANAGEMENT — INTERNAL MEMORANDUM
═══════════════════════════════════════════════════════════════════════

To:         {to}
From:       CIB Portfolio Agent (AI · {model})
Date:       {today}
Re:         {facility_id} · {project_name} · Q3 2026 Quarterly Review
Status:     {status_badge}

═══════════════════════════════════════════════════════════════════════

EXECUTIVE SUMMARY
{exec_summary}

WHAT THE AGENT DID
{actions_taken}

KEY FIGURES (Q3 2026 vs Q2 2026)
{key_figures}

COVENANT TEST RESULTS
{covenant_results}

ITEMS REQUIRING OFFICER ATTENTION
{officer_items}

RECOMMENDED NEXT ACTIONS
{next_actions}

═══════════════════════════════════════════════════════════════════════
This memo is an AI-generated decision-support artefact. It does not
substitute for officer review. The borrower notice has been drafted
and saved separately for sign-off.
═══════════════════════════════════════════════════════════════════════
"""


@tool(
    "draft_internal_memo",
    "Drafts a short internal memorandum to the Senior Investment Officer "
    "summarising what the agent did, the resulting compliance picture, and "
    "what requires human attention. This is separate from the borrower notice "
    "and is for CIB internal use only. Saved as .txt in the output dir.",
    {
        "to": str,
        "facility_id": str,
        "project_name": str,
        "status_badge": str,
        "exec_summary": str,
        "actions_taken": str,
        "key_figures": str,
        "covenant_results": str,
        "officer_items": str,
        "next_actions": str,
        "model": str,
    },
)
async def draft_internal_memo(args: dict) -> dict:
    today = date.today().isoformat()
    body = INTERNAL_MEMO_TEMPLATE.format(today=today, **args)
    fname = f"InternalMemo_{args['facility_id']}_Q3_2026.txt"
    out_path = OUTPUT_DIR / fname
    out_path.write_text(body)
    return _ok(json.dumps({"path": str(out_path), "preview": body[:600] + "..."}))


@tool(
    "draft_notice",
    "Drafts the formal Quarterly Compliance Notice to be sent to the borrower. "
    "All numeric covenant values should be in $'000s. The notice is saved as "
    "a .txt file in the output directory and the path is returned.",
    {
        "facility_id": str,
        "project_name": str,
        "borrower": str,
        "period": str,
        "notice_type": str,
        "recipient": str,
        "closing_date": str,
        "submitted_date": str,
        "dscr_quarterly": float,
        "dscr_rolling": float,
        "lockup_status": str,
        "dsra": float,
        "liquidity": float,
        "availability": float,
        "compliance_status": str,
        "observations": str,
        "next_payment_date": str,
        "next_payment": float,
        "next_steps": str,
        "model": str,
    },
)
async def draft_notice(args: dict) -> dict:
    today = date.today().isoformat()
    body = NOTICE_TEMPLATE.format(today=today, **args)
    fname = f"Notice_{args['facility_id']}_{args['period'].replace(' ', '_')}.txt"
    out_path = OUTPUT_DIR / fname
    out_path.write_text(body)
    return _ok(json.dumps({"path": str(out_path), "preview": body[:600] + "..."}))


# ----------------------------------------------------------------------
# Server factory
# ----------------------------------------------------------------------


def build_server():
    return create_sdk_mcp_server(
        name="cib-finmodel",
        version="0.1.0",
        tools=[
            inspect_workbook,
            read_range,
            read_named_cell,
            stage_model,
            write_named_cell,
            write_cell,
            compute_dscr,
            compute_rolling_dscr,
            draft_notice,
            draft_internal_memo,
        ],
    )
