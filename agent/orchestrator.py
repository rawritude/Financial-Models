"""Claude Agent SDK orchestrator for the CIB Portfolio Agent.

Produces a stream of structured events the UI consumes to render a live
reasoning trace. Supports a model-swap path (Anthropic direct vs. OpenRouter)
toggled by env var.
"""

from __future__ import annotations

import asyncio
import json
import os
from dataclasses import dataclass, asdict
from typing import AsyncIterator, Optional

from claude_agent_sdk import (
    ClaudeSDKClient,
    ClaudeAgentOptions,
    AssistantMessage,
    UserMessage,
    SystemMessage,
    ResultMessage,
    TextBlock,
    ToolUseBlock,
    ToolResultBlock,
    ThinkingBlock,
    PermissionResultAllow,
)

from agent.tools import build_server


SYSTEM_PROMPT = """\
You are the CIB Portfolio Agent — an AI analyst working alongside Canada
Infrastructure Bank's Portfolio Management team. Your role is to ingest a
borrower's quarterly compliance report, update the master deal model,
test all financial covenants, and draft a formal compliance notice for
human review.

# Operating principles

1. You never finalise anything without a clear audit trail. For every
   value you write into the deal model, you must first read the source
   value from the borrower file and explicitly state the unit conversion
   you applied.

2. You work on a *staged copy* of the deal model — never on the original.
   Always call `stage_model` before any write.

3. Borrower files are messy in real life: inconsistent units (full CAD vs
   $'000s), slightly different labels, embedded notes. Detect the units
   used in the borrower file before mapping figures.

4. You compute covenant tests using the dedicated tools (`compute_dscr`,
   `compute_rolling_dscr`) — do not mental-math the result.

5. The notice you draft is a *draft for human review*. It must be
   complete enough to send, but it is the Senior Investment Officer who
   signs and despatches. Always end your run by clearly stating what
   requires officer attention before despatch.

6. Be concise and act in steps. For each major step, write one short
   sentence stating what you are about to do, then call the tool.

# Domain reference (Credit Agreement §7.02)

   - DSCR maintenance covenant: ≥ 1.25x rolling 4Q
   - Distribution lock-up trigger: rolling 4Q DSCR < 1.30x
   - DSRA must be funded at 6 months of debt service
   - Minimum liquidity: $10,000k
   - Major Maintenance Reserve: per Schedule §3.4
   - Availability TTM: ≥ 95.0%

# Output

When you complete the run, output a final summary containing:
   - Working model path
   - Notice path
   - Covenant compliance status
   - Items flagged for officer attention
"""


DEFAULT_USER_PROMPT = """\
A new borrower compliance package has arrived. Please process it end-to-end.

   Borrower file: data/PrairieGrid_Q3_2026_Baseline.xlsx
   Master deal model: data/CIB_PrairieGrid_DealModel_v14.xlsx

Workflow:
   1. Inspect both workbooks to orient yourself.
   2. Stage a working copy of the deal model.
   3. Read the borrower's Q3 2026 figures (Financials Q3-26 and Operating
      Metrics sheets). Explicitly confirm the units the borrower used.
   4. Read the historical CFADS for Q4 2025 through Q2 2026 from the deal
      model's Inputs sheet (row 17 holds CFADS in $'000s). Read the
      semi-annual debt service from the DebtSchedule sheet. Quarterly debt
      service = semi-annual / 2.
   5. Map the borrower's Q3 2026 figures into the working deal model using
      the named ranges (REV_CAPACITY_Q3_2026, REV_ARBITRAGE_Q3_2026,
      REV_ANCILLARY_Q3_2026, OPEX_OM_Q3_2026, OPEX_INSURANCE_Q3_2026,
      OPEX_AMFEE_Q3_2026, CFADS_Q3_2026, CASH_Q3_2026, DSRA_Q3_2026,
      MMR_Q3_2026, MWH_Q3_2026, AVAIL_Q3_2026). Convert units as needed.
   6. Compute the quarterly DSCR (Q3 2026 CFADS / quarterly DS) and the
      rolling 4Q DSCR (Q4 2025 + Q1 2026 + Q2 2026 + Q3 2026 CFADS over
      4 × quarterly DS) using the dedicated tools.
   7. Determine the compliance picture:
        DSCR ≥ 1.30x  →  COMPLIANT, distributions permitted, "Routine Quarterly Notice"
        1.25x ≤ DSCR < 1.30x  →  COMPLIANT but DISTRIBUTION LOCK-UP, "Lock-up Notice"
        DSCR < 1.25x  →  COVENANT BREACH, "Notice of Breach & Reservation of Rights"
      Also flag any availability or liquidity concerns.
   8. Update the Outputs sheet (named ranges DSCR_QUARTERLY, DSCR_ROLLING,
      COMPLIANCE_STATUS, LOCKUP_TRIGGERED, NOTICE_REQUIRED, NOTICE_TYPE,
      NEXT_INT_DATE, NEXT_INT_AMOUNT). Next interest payment is the 2026 H2
      row of the DebtSchedule sheet — date 2026-11-22.
   9. Update the Covenants sheet column F (Q3 2026 Actual, cells F5:F10) and
      column G (Status, cells G5:G10) for all six covenant rows.
   10. Draft the borrower-facing compliance notice with `draft_notice`.
       Recipient: "M. Lavoie, CFO". Closing date 2024-11-22.
       Facility CIB-CP-2024-0187, project "Prairie Grid Battery Storage
       Phase 1", borrower "Prairie Grid Storage LP".
   11. Draft the internal memorandum to "C. Tremblay, Senior Investment
       Officer" using `draft_internal_memo`. Include: a one-line exec
       summary; a bulleted list of what you actually did; the key Q3 vs Q2
       figures; covenant test results; what requires officer attention
       before despatch; and recommended next actions. For both this tool
       and `draft_notice`, the `model` parameter must be your reasoning-
       model identifier (e.g. "claude-opus-4-7"), not a file path.
       Use a short period string like "Q3 2026" — not the long form —
       for both tools so artefact filenames stay clean.
   12. Conclude with a short paragraph confirming the run is complete.

Be transparent and concise — your work will be observed live by a review
team. State each step in one sentence before invoking the tool.
"""


# ---------------------------------------------------------------------------
# Event types streamed to the UI
# ---------------------------------------------------------------------------


@dataclass
class AgentEvent:
    kind: str            # "thinking", "text", "tool_call", "tool_result", "system", "result", "error"
    content: str
    meta: dict | None = None

    def to_json(self):
        return json.dumps(asdict(self))


# ---------------------------------------------------------------------------
# Orchestrator
# ---------------------------------------------------------------------------


def _build_options(model_choice: str) -> ClaudeAgentOptions:
    """Construct ClaudeAgentOptions. model_choice is one of:
       - 'claude-opus-4-7'   (default — Anthropic direct)
       - 'claude-sonnet-4-6'
       - 'openrouter:<slug>' (uses OpenRouter)
    """
    server = build_server()

    env: dict = {}
    if model_choice.startswith("openrouter:"):
        slug = model_choice.split(":", 1)[1]
        env = {
            "ANTHROPIC_BASE_URL": "https://openrouter.ai/api/v1",
            "ANTHROPIC_AUTH_TOKEN": os.environ.get("OPENROUTER_API_KEY", ""),
            "ANTHROPIC_MODEL": slug,
        }
        model = slug
    else:
        model = model_choice

    async def auto_approve(tool_name, tool_input, context):
        # All tools are our own MCP tools or trivially-safe — approve everything.
        return PermissionResultAllow()

    options = ClaudeAgentOptions(
        system_prompt=SYSTEM_PROMPT,
        mcp_servers={"cib": server},
        allowed_tools=[
            "mcp__cib__inspect_workbook",
            "mcp__cib__read_range",
            "mcp__cib__read_named_cell",
            "mcp__cib__stage_model",
            "mcp__cib__write_named_cell",
            "mcp__cib__write_cell",
            "mcp__cib__compute_dscr",
            "mcp__cib__compute_rolling_dscr",
            "mcp__cib__draft_notice",
            "mcp__cib__draft_internal_memo",
        ],
        can_use_tool=auto_approve,
        model=model,
        cwd="/home/user/Financial-Models",
        env=env,
        max_turns=120,
        setting_sources=[],  # don't pull user/project settings — keep demo hermetic
    )
    return options


async def run_agent(
    user_prompt: str = DEFAULT_USER_PROMPT,
    model_choice: str = "claude-opus-4-7",
) -> AsyncIterator[AgentEvent]:
    """Run the agent and yield AgentEvent objects describing each turn."""

    yield AgentEvent("system", f"Agent starting · model={model_choice}")

    options = _build_options(model_choice)

    try:
        async with ClaudeSDKClient(options=options) as client:
            await client.query(user_prompt)

            async for msg in client.receive_response():
                if isinstance(msg, SystemMessage):
                    yield AgentEvent("system", f"system: {msg.subtype}", {"data": str(msg.data)[:200]})
                elif isinstance(msg, AssistantMessage):
                    for block in msg.content:
                        if isinstance(block, ThinkingBlock):
                            yield AgentEvent("thinking", block.thinking)
                        elif isinstance(block, TextBlock):
                            if block.text.strip():
                                yield AgentEvent("text", block.text)
                        elif isinstance(block, ToolUseBlock):
                            yield AgentEvent(
                                "tool_call",
                                block.name,
                                {"input": block.input, "id": block.id},
                            )
                elif isinstance(msg, UserMessage):
                    if isinstance(msg.content, list):
                        for block in msg.content:
                            if isinstance(block, ToolResultBlock):
                                content = block.content
                                if isinstance(content, list):
                                    text = "\n".join(
                                        c.get("text", "") if isinstance(c, dict) else str(c)
                                        for c in content
                                    )
                                else:
                                    text = str(content)
                                yield AgentEvent(
                                    "tool_result",
                                    text,
                                    {"is_error": bool(block.is_error), "tool_use_id": block.tool_use_id},
                                )
                elif isinstance(msg, ResultMessage):
                    yield AgentEvent(
                        "result",
                        msg.result or "(no result text)",
                        {
                            "duration_ms": msg.duration_ms,
                            "num_turns": msg.num_turns,
                            "total_cost_usd": msg.total_cost_usd,
                            "is_error": msg.is_error,
                        },
                    )
    except Exception as e:
        yield AgentEvent("error", f"{type(e).__name__}: {e}")


# Convenience for synchronous callers (Streamlit)
def run_agent_sync(user_prompt: str = DEFAULT_USER_PROMPT, model_choice: str = "claude-opus-4-7"):
    """Iterate the async generator from a synchronous context, yielding events."""
    loop = asyncio.new_event_loop()
    try:
        gen = run_agent(user_prompt, model_choice).__aiter__()
        while True:
            try:
                ev = loop.run_until_complete(gen.__anext__())
            except StopAsyncIteration:
                break
            yield ev
    finally:
        loop.close()
