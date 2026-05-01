"""Headless smoke test — runs the agent against the baseline scenario and
prints a one-line-per-event trace. Useful for verifying the pipeline works
without the Streamlit UI."""

from __future__ import annotations

import asyncio
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from agent.orchestrator import run_agent, DEFAULT_USER_PROMPT


async def main(scenario: str = "baseline"):
    fname_map = {
        "baseline": "PrairieGrid_Q3_2026_Baseline.xlsx",
        "lockup":   "PrairieGrid_Q3_2026_LockupTrigger.xlsx",
        "breach":   "PrairieGrid_Q3_2026_CovenantBreach.xlsx",
    }
    fname = fname_map.get(scenario, fname_map["baseline"])
    prompt = DEFAULT_USER_PROMPT.replace("PrairieGrid_Q3_2026_Baseline.xlsx", fname)
    print(f"=== Running scenario: {scenario} → {fname} ===\n")

    n = 0
    async for ev in run_agent(user_prompt=prompt):
        n += 1
        if ev.kind == "tool_call":
            inputs = ev.meta.get("input", {}) if ev.meta else {}
            keys = list(inputs.keys())[:3]
            print(f"[{n:03d}] TOOL  {ev.content:35s} args={keys}")
        elif ev.kind == "tool_result":
            err = ev.meta.get("is_error") if ev.meta else False
            tag = "ERROR" if err else "OK   "
            preview = ev.content.replace("\n", " ")[:90]
            print(f"[{n:03d}] {tag} {preview}")
        elif ev.kind == "text":
            print(f"[{n:03d}] TEXT  {ev.content[:120]}")
        elif ev.kind == "result":
            print(f"\n[{n:03d}] === RUN COMPLETE ({ev.meta.get('num_turns')} turns, "
                  f"${ev.meta.get('total_cost_usd', 0):.4f}) ===")
            print(ev.content[:600])
        elif ev.kind == "error":
            print(f"[{n:03d}] !!! {ev.content}")
        elif ev.kind == "system":
            print(f"[{n:03d}] sys   {ev.content}")


if __name__ == "__main__":
    scenario = sys.argv[1] if len(sys.argv) > 1 else "baseline"
    asyncio.run(main(scenario))
