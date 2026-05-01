"""Mailbox daemon — polls an inbox/ directory for newly-dropped borrower
compliance packages, runs the agent against each, and writes generated
notices and memos to outbox/.

In production this would be replaced with one of:
   - IMAP IDLE on a shared mailbox (e.g. portfolio-ops@cib.ca)
   - Inbound webhook from Postmark, SendGrid Inbound Parse, or AWS SES
   - Microsoft Graph subscription on an Outlook shared mailbox

For the demo we keep it filesystem-backed: drop an .xlsx into inbox/,
the daemon picks it up within a few seconds and emits artefacts.

Run with:
    python -m scripts.mailbox_daemon
"""

from __future__ import annotations

import asyncio
import shutil
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from agent.orchestrator import run_agent, DEFAULT_USER_PROMPT


INBOX = ROOT / "inbox"
OUTBOX = ROOT / "outbox"
PROCESSED = ROOT / "inbox" / ".processed"

INBOX.mkdir(exist_ok=True)
OUTBOX.mkdir(exist_ok=True)
PROCESSED.mkdir(exist_ok=True)


async def process_one(path: Path) -> None:
    print(f"\n┌─ Processing {path.name}")
    print(f"│  → staging into data/ for agent access")
    target = ROOT / "data" / path.name
    shutil.copy(path, target)

    prompt = DEFAULT_USER_PROMPT.replace(
        "PrairieGrid_Q3_2026_Baseline.xlsx", path.name
    )

    last_text = None
    async for ev in run_agent(user_prompt=prompt):
        if ev.kind == "tool_call":
            print(f"│  ↳ {ev.content}")
        elif ev.kind == "result":
            last_text = ev.content
            print(f"│  ■ run complete · {ev.meta.get('num_turns')} turns")
        elif ev.kind == "error":
            print(f"│  ! {ev.content}")

    # Move generated artefacts to outbox under the borrower's stem
    stamp = path.stem
    out_dir = OUTBOX / stamp
    out_dir.mkdir(exist_ok=True)
    for fname in ("Notice_CIB-CP-2024-0187_Q3_2026.txt", "InternalMemo_CIB-CP-2024-0187_Q3_2026.txt"):
        src = ROOT / "output" / fname
        if src.exists():
            shutil.copy(src, out_dir / fname)
            print(f"│  → wrote {out_dir / fname}")

    # Move the original to processed/
    shutil.move(str(path), str(PROCESSED / path.name))
    print(f"└─ done: {path.name} → outbox/{stamp}/\n")


async def watch():
    print(f"Mailbox daemon watching {INBOX}/ — drop a borrower .xlsx in to trigger a run.")
    print(f"Artefacts will be written under {OUTBOX}/<filename>/.")
    print(f"Press Ctrl+C to stop.\n")
    seen = set()
    while True:
        for path in sorted(INBOX.glob("*.xlsx")):
            if path.name.startswith("."):
                continue
            if path in seen:
                continue
            seen.add(path)
            try:
                await process_one(path)
            except Exception as e:
                print(f"! error processing {path.name}: {e}")
        await asyncio.sleep(2)


if __name__ == "__main__":
    try:
        asyncio.run(watch())
    except KeyboardInterrupt:
        print("\nStopped.")
