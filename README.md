# CIB Portfolio Agent — Quarterly Compliance Workbench

An end-to-end **demo prototype** of an agentic system that modernises
the quarterly compliance cycle for an infrastructure-bank portfolio.
A borrower's compliance package arrives, the agent ingests it,
updates the master deal model, runs the covenant tests, and drafts
both the borrower-facing notice and an internal memorandum for the
Investment Officer — with every reasoning step visible.

Built around the **Claude Agent SDK**, an in-process MCP server of
spreadsheet tools, and a Streamlit workbench that doesn't look like
a Streamlit app.

> **Storyline:** Facility CIB-CP-2024-0187 — *Prairie Grid Battery
> Storage Phase 1*, a fabricated $185M CIB senior secured concessional
> loan to a 200 MW / 800 MWh BESS in Saskatchewan. Three pre-built
> Q3 2026 borrower scenarios. All numbers are fabricated.

---

## What it does

```
┌──────────────────────┐    ┌──────────────────────┐    ┌──────────────────┐
│ Borrower compliance  │ ── │  CIB Portfolio Agent │ ── │  Borrower Notice │
│ package (xlsx)       │    │  (Claude Agent SDK)  │    │  (.txt)          │
└──────────────────────┘    │                      │    └──────────────────┘
            +               │  Tools:              │             +
┌──────────────────────┐    │  · inspect_workbook  │    ┌──────────────────┐
│ Master deal model    │ ── │  · read / write cell │ ── │  Updated Working │
│ (xlsx)               │    │  · compute DSCR      │    │  Model (xlsx)    │
└──────────────────────┘    │  · draft_notice      │    └──────────────────┘
                            │  · draft_memo        │             +
                            └──────────────────────┘    ┌──────────────────┐
                                                        │  Internal Memo   │
                                                        │  (.txt)          │
                                                        └──────────────────┘
```

The agent operates on a **staged copy** of the deal model so the
master is never touched. Every cell it writes is highlighted green
in the workbook for an immediate audit trail.

---

## Three scenarios

The repo ships three pre-built borrower packages so you can walk the
audience through different storylines:

| File | Storyline | Expected outcome |
| --- | --- | --- |
| `PrairieGrid_Q3_2026_Baseline.xlsx` | On-track quarter | DSCR ~1.40x · **Compliant**, distributions permitted, *Routine Notice* |
| `PrairieGrid_Q3_2026_LockupTrigger.xlsx` | Module-B incident drops dispatch | DSCR ~1.29x · **Lock-up triggered**, *Distribution Lock-up Notice* |
| `PrairieGrid_Q3_2026_CovenantBreach.xlsx` | Sept-9 thermal event, multi-module outage | DSCR ~1.18x · **Maintenance covenant breach**, *Notice of Breach & Reservation of Rights* |

---

## Quick start

```bash
# Install (one-time)
pip install claude-agent-sdk openpyxl streamlit python-docx

# Make sure the Claude Code CLI is installed and on PATH
claude --version

# Set your API key
export ANTHROPIC_API_KEY=sk-ant-...

# Generate the fabricated spreadsheets (already committed, but to regenerate):
python scripts/generate_deal_model.py
python scripts/generate_borrower_update.py

# Headless smoke test (recommended first)
python scripts/smoke_test.py baseline       # ≈ 60s, ~$1.50
python scripts/smoke_test.py lockup
python scripts/smoke_test.py breach

# Launch the Streamlit workbench
streamlit run ui/app.py --server.port 8501
```

Open <http://localhost:8501>. Click an inbox item, or use the
**Run Agent** button with the dropdown selectors.

### Optional: route via OpenRouter

```bash
export OPENROUTER_API_KEY=sk-or-...
# Then in the UI, pick e.g. "openrouter:openai/gpt-5" from the model selector.
```

The orchestrator switches `ANTHROPIC_BASE_URL` and `ANTHROPIC_MODEL`
to OpenRouter under the hood, so the Agent SDK works unchanged.

### Optional: filesystem mailbox daemon

For a "drop a file in the inbox folder, get a notice in the outbox
folder" demo:

```bash
python -m scripts.mailbox_daemon
# In another shell:
cp data/PrairieGrid_Q3_2026_LockupTrigger.xlsx inbox/
# Daemon picks it up, runs agent, writes outbox/<stem>/Notice_*.txt and InternalMemo_*.txt
```

In production, replace the directory poller with one of:

- **IMAP IDLE** on a shared mailbox (e.g. `portfolio-ops@cib.ca`)
- **Inbound webhook** from Postmark, SendGrid Inbound Parse, or AWS SES
- **Microsoft Graph subscription** on an Outlook shared mailbox

The `process_one()` function in `scripts/mailbox_daemon.py` is the
shape of the handler — point your inbound channel at it.

---

## Architecture

```
Financial-Models/
├── agent/
│   ├── tools.py            # In-process MCP server: spreadsheet ops + drafters
│   └── orchestrator.py     # Claude Agent SDK setup, system prompt, event stream
├── ui/
│   └── app.py              # Streamlit workbench (heavily restyled)
├── scripts/
│   ├── generate_deal_model.py
│   ├── generate_borrower_update.py    # Builds 3 scenarios
│   ├── smoke_test.py                  # Headless run for testing
│   └── mailbox_daemon.py              # Filesystem inbox daemon
├── data/                   # Master deal model + 3 borrower scenarios
├── output/                 # Notices + memos generated by the agent
│   └── working/            # Staged copies of the deal model
├── inbox/                  # Drop-folder for the mailbox daemon
└── outbox/                 # Daemon-emitted artefacts
```

### Why these design choices

- **Small, sharp tools.** The agent gets primitive operations
  (`inspect_workbook`, `read_range`, `write_named_cell`,
  `compute_dscr`, `draft_notice`, …) rather than a single
  `do_quarterly_review()` mega-tool. This is what makes the
  reasoning trace meaningful — you actually see the agent decide.
- **Named ranges.** The deal model exposes stable named-range
  handles (`CFADS_Q3_2026`, `DSCR_ROLLING`, etc.) so the agent
  doesn't have to guess at cell coordinates.
- **Staged writes.** Every run copies the master model into
  `output/working/` first; the master file is never modified.
- **Green-highlight audit trail.** Every cell the agent touches is
  filled with light green (`#D6EAD6`) so an officer can open the
  workbook and immediately see where the agent intervened.
- **Two artefacts, not one.** The borrower-facing notice and the
  internal memo are different documents with different audiences;
  the agent drafts both.
- **Hermetic settings.** `setting_sources=[]` keeps the SDK from
  picking up user-level Claude Code config so the demo behaves
  identically across machines.

---

## Suggested 7-minute demo script

1. **(30s) Set the scene.** Show the brand bar and the deal-context
   card. *"This is a fabricated $185M CIB loan to a Saskatchewan
   battery storage project. Once a quarter the borrower files a
   compliance package. Today we have three of them sitting in the
   inbox."*

2. **(45s) Open the Inbox tab.** *"Three incoming emails — the
   subject lines tell us what we're looking at: on-track,
   reduced-dispatch, and an anticipated breach. In production this
   inbox is wired to a shared mailbox; for the demo it reads from a
   folder."*

3. **(2 min) Run the lock-up scenario.** Click *▷ Process #2*. As
   the agent runs, narrate the trace:
   - *"It's inspecting both workbooks first."*
   - *"It noticed the borrower reported in full CAD, but the deal
     model is in $'000s — it's converting on the fly."*
   - *"There it computes rolling DSCR — 1.29x. Below the 1.30x
     lock-up trigger but above the 1.25x maintenance covenant.
     Watch what it decides."*

4. **(1 min) Walk through the artefacts on the right.**
   - *Compliance Snapshot* — DSCR cards, status colour-coded.
   - *Model · Before/After* — diff of every input the agent moved.
     *"This is the live deal model the team can pick up tomorrow."*
   - *Borrower Notice* — *"Drafted, ready for officer signature."*
   - *Internal Memo* — *"This is the part that wins their hearts:
     the agent writes a separate memo to the Investment Officer
     listing what it did, what it found, and crucially what it
     wants a human to look at before despatch."*

5. **(1 min) Run the breach scenario** to show the same workbench
   producing a different decision and a different notice
   (*Reservation of Rights* language).

6. **(45s) Switch the reasoning model.** Pick `openrouter:openai/gpt-5`
   from the dropdown, run again. *"No vendor lock-in: the
   orchestrator routes the same tools through any model the team
   wants to evaluate."*

7. **(45s) Wrap.** *"Three things the team gets out of this: a
   third of an analyst-day saved per loan per quarter; a uniform
   audit trail across the portfolio; and an upgrade path — once
   the workbench is in place, every new analytical task we add
   (covenant scenarios, portfolio-wide stress tests, draft annual
   reviews) is just another small tool."*

---

## What's deliberately not built (yet)

- **Real recalculation of Excel formulas.** openpyxl preserves
  formulas but doesn't evaluate them. For the demo the agent
  computes covenants in Python via dedicated tools. Production
  would call headless LibreOffice or `xlcalculator`.
- **Authenticated email roundtrip.** The mailbox daemon is a
  filesystem stub; the IMAP/SES wiring is one-day work.
- **Persistence.** No DB; runs are file-based.
- **Human-in-the-loop approval gates.** The agent's notice is
  drafted, not sent — but the demo doesn't yet show the *Send /
  Revise / Reject* workflow that would sit in front of despatch.

---

## Confidentiality

All numbers, project details, borrower identities, sponsor names,
and document language are **fabricated**. The deal does not exist.
