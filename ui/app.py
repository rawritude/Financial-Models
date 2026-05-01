"""CIB Portfolio Agent — demo UI.

Streamlit because it ships fastest, but heavily restyled to feel like
financial software, not a Streamlit app: muted palette, serif accents,
tabular figures, no Streamlit chrome.

Run with:
    streamlit run ui/app.py --server.port 8501
"""

from __future__ import annotations

import json
import os
import sys
import time
from datetime import datetime
from pathlib import Path

import streamlit as st
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from agent.orchestrator import run_agent_sync, DEFAULT_USER_PROMPT

DATA = ROOT / "data"
WORKING = ROOT / "output" / "working"
OUTPUT = ROOT / "output"

DEAL_MODEL = DATA / "CIB_PrairieGrid_DealModel_v14.xlsx"
BORROWER_FILE = DATA / "PrairieGrid_Q3_2026_Borrower_Report.xlsx"


# --------------------------------------------------------------------------
# Page config + CSS
# --------------------------------------------------------------------------

st.set_page_config(
    page_title="CIB Portfolio Agent",
    page_icon="◆",
    layout="wide",
    initial_sidebar_state="collapsed",
)


CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Source+Serif+4:wght@400;600;700&family=JetBrains+Mono:wght@400;500&display=swap');

:root {
  --navy:   #0B2545;
  --slate:  #1E2A38;
  --slate2: #2C3A4B;
  --paper:  #F7F5F0;
  --paper2: #EFEBE2;
  --line:   #D9D6CD;
  --gold:   #B68B3F;
  --gold-l: #E2CFA3;
  --green:  #2E5E3A;
  --green-l:#D6EAD6;
  --amber:  #B27800;
  --amber-l:#FFF1D0;
  --red:    #8B2E2A;
  --red-l:  #F5D9D6;
  --ink:    #15202B;
}

html, body, [class*="css"], .stMarkdown, .stTextInput, .stSelectbox {
  font-family: 'Inter', -apple-system, system-ui, sans-serif !important;
  color: var(--ink);
}

/* nuke Streamlit chrome */
#MainMenu, header[data-testid="stHeader"], footer { visibility: hidden; height: 0 !important; }
[data-testid="stToolbar"] { display: none; }
.block-container { padding-top: 1.2rem !important; padding-bottom: 2rem !important; max-width: 1500px; }
[data-testid="stAppViewContainer"] { background: var(--paper); }
[data-testid="stSidebar"] { background: #fff; border-right: 1px solid var(--line); }

/* top brand bar */
.brandbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 14px 22px;
  background: var(--navy);
  color: #fff;
  border-radius: 6px;
  margin-bottom: 18px;
  box-shadow: 0 2px 14px rgba(11,37,69,.18);
}
.brandbar .left { display:flex; align-items:center; gap: 16px; }
.brandbar .mark {
  font-family: 'Source Serif 4', Georgia, serif;
  font-weight: 700;
  font-size: 22px;
  letter-spacing: .02em;
  color: var(--gold-l);
}
.brandbar .title {
  font-family: 'Source Serif 4', Georgia, serif;
  font-weight: 600;
  font-size: 18px;
  letter-spacing: .01em;
}
.brandbar .meta {
  font-size: 12px;
  font-weight: 400;
  color: rgba(255,255,255,.72);
  font-variant-numeric: tabular-nums;
}
.brandbar .pill {
  display: inline-block;
  padding: 3px 10px;
  border: 1px solid rgba(255,255,255,.3);
  border-radius: 999px;
  font-size: 11px;
  letter-spacing: .04em;
  text-transform: uppercase;
  color: rgba(255,255,255,.85);
}

/* deal card */
.deal-card {
  background: #fff;
  border: 1px solid var(--line);
  border-radius: 8px;
  padding: 18px 20px;
  margin-bottom: 14px;
  box-shadow: 0 1px 2px rgba(0,0,0,.03);
}
.deal-card .label {
  font-size: 10.5px;
  letter-spacing: .08em;
  text-transform: uppercase;
  color: #6c7480;
  font-weight: 600;
}
.deal-card .deal-name {
  font-family: 'Source Serif 4', Georgia, serif;
  font-size: 22px;
  font-weight: 700;
  color: var(--ink);
  margin-top: 4px;
  margin-bottom: 12px;
  letter-spacing: -.01em;
}
.deal-grid {
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: 14px 22px;
}
.deal-grid .k { font-size: 10.5px; letter-spacing:.06em; color:#6c7480; text-transform:uppercase; }
.deal-grid .v {
  font-family: 'Source Serif 4', Georgia, serif;
  font-weight: 600;
  font-size: 15px;
  color: var(--ink);
  font-variant-numeric: tabular-nums;
  margin-top: 2px;
}

/* section heading */
.section-h {
  font-family: 'Source Serif 4', Georgia, serif;
  font-weight: 700;
  font-size: 17px;
  color: var(--slate);
  border-bottom: 2px solid var(--line);
  padding: 8px 0 6px;
  margin: 6px 0 12px;
  letter-spacing: -.005em;
}

/* event cards (agent trace) */
.event {
  background: #fff;
  border: 1px solid var(--line);
  border-left: 3px solid var(--slate);
  border-radius: 6px;
  padding: 10px 14px;
  margin-bottom: 8px;
  font-size: 13px;
  line-height: 1.5;
}
.event .ehead {
  font-size: 10.5px;
  letter-spacing: .08em;
  text-transform: uppercase;
  font-weight: 700;
  margin-bottom: 4px;
  display: flex;
  justify-content: space-between;
  align-items: baseline;
}
.event .estamp { color: #98a0ac; font-weight: 500; font-family: 'JetBrains Mono', monospace; font-size: 10.5px; letter-spacing: 0; }
.event .ebody { color: var(--ink); }
.event.text       { border-left-color: var(--slate); }
.event.text .ehead { color: var(--slate); }
.event.thinking   { border-left-color: #8a7bc8; background: #faf8ff; font-style: italic; }
.event.thinking .ehead { color: #6a55a8; }
.event.tool_call  { border-left-color: var(--gold); background: #fbf6ec; }
.event.tool_call .ehead { color: var(--amber); }
.event.tool_call .toolname { font-family: 'JetBrains Mono', monospace; font-size: 12.5px; color: var(--slate); font-weight: 600; }
.event.tool_call pre { font-family: 'JetBrains Mono', monospace; font-size: 11.5px; color: #4a5562; background:#f8f4ea; padding:8px 10px; border-radius:4px; margin: 6px 0 0; overflow-x:auto; }
.event.tool_result { border-left-color: var(--green); background: #f5fbf5; }
.event.tool_result .ehead { color: var(--green); }
.event.tool_result.errored { border-left-color: var(--red); background: var(--red-l); }
.event.tool_result.errored .ehead { color: var(--red); }
.event.tool_result pre { font-family: 'JetBrains Mono', monospace; font-size: 11px; color: #2e3845; background: #ecf3ec; padding: 8px 10px; border-radius: 4px; max-height: 240px; overflow: auto; margin: 6px 0 0; }
.event.tool_result.errored pre { background: #f5d9d6; }
.event.system     { border-left-color: #98a0ac; color: #5a6472; font-size: 12px; }
.event.system .ehead { color: #5a6472; }
.event.result     { border-left-color: var(--navy); background: #eef3fa; }
.event.result .ehead { color: var(--navy); }

/* metric strip */
.mstrip { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin: 6px 0 14px; }
.metric {
  background: #fff; border:1px solid var(--line); border-radius: 6px;
  padding: 11px 14px;
}
.metric .k { font-size:10.5px; letter-spacing:.06em; color:#6c7480; text-transform:uppercase; font-weight:600; }
.metric .v {
  font-family: 'Source Serif 4', Georgia, serif;
  font-size: 22px; font-weight: 700; color: var(--ink); font-variant-numeric: tabular-nums;
  margin-top: 2px;
}
.metric.ok  .v { color: var(--green); }
.metric.warn .v { color: var(--amber); }
.metric.bad .v { color: var(--red); }

/* notice preview */
.notice-preview {
  background: #fff;
  border: 1px solid var(--line);
  border-radius: 6px;
  padding: 22px 28px;
  font-family: 'JetBrains Mono', monospace;
  font-size: 11.5px;
  line-height: 1.55;
  color: var(--ink);
  white-space: pre-wrap;
  max-height: 720px;
  overflow-y: auto;
  box-shadow: 0 1px 2px rgba(0,0,0,.03);
}

/* table */
.cib-table {
  width:100%; border-collapse: collapse; background:#fff;
  border:1px solid var(--line); border-radius:6px; overflow:hidden; font-size:12.5px;
}
.cib-table th, .cib-table td {
  text-align: left; padding: 9px 13px; border-bottom: 1px solid var(--line);
  font-variant-numeric: tabular-nums;
}
.cib-table th {
  background: var(--paper2); color: var(--slate);
  font-size: 10.5px; letter-spacing:.06em; text-transform: uppercase; font-weight:700;
}
.cib-table td.num { text-align: right; font-family: 'JetBrains Mono', monospace; font-size: 12px; }
.cib-table tr:last-child td { border-bottom: none; }
.cib-table .delta-pos { color: var(--green); font-weight: 600; }
.cib-table .delta-neg { color: var(--red); font-weight: 600; }
.cib-table .delta-zero { color: #98a0ac; }

/* badges */
.badge {
  display: inline-block; padding: 2px 9px; border-radius: 999px;
  font-size: 10.5px; letter-spacing: .06em; text-transform: uppercase; font-weight: 700;
}
.badge.ok   { background: var(--green-l); color: var(--green); }
.badge.warn { background: var(--amber-l); color: var(--amber); }
.badge.bad  { background: var(--red-l); color: var(--red); }
.badge.idle { background: var(--paper2); color: #6c7480; }

/* buttons */
.stButton button {
  background: var(--navy) !important; color: #fff !important;
  border: 1px solid var(--navy) !important; border-radius: 6px !important;
  font-weight: 600 !important; font-size: 13px !important;
  letter-spacing: .02em !important; padding: 9px 18px !important;
  transition: all .15s ease;
}
.stButton button:hover { background: var(--slate) !important; border-color: var(--slate) !important; }
.stButton button:disabled { background: #b8b5ae !important; border-color:#b8b5ae !important; }

/* select / inputs */
.stSelectbox label, .stTextArea label, .stCheckbox label { font-size: 11px !important; letter-spacing:.05em; text-transform: uppercase; color: #6c7480 !important; font-weight:600 !important; }
.stSelectbox div[data-baseweb="select"] { background: #fff !important; border-color: var(--line) !important; border-radius:6px !important; }

/* tabs */
.stTabs [data-baseweb="tab-list"] { gap: 4px; border-bottom: 1px solid var(--line); }
.stTabs [data-baseweb="tab"] {
  background: transparent !important; padding: 8px 16px !important;
  border-radius: 6px 6px 0 0 !important; font-weight: 600 !important;
  font-size: 12.5px !important; color: #6c7480 !important;
  letter-spacing: .03em !important;
}
.stTabs [aria-selected="true"] { background: #fff !important; color: var(--navy) !important; border: 1px solid var(--line) !important; border-bottom-color: #fff !important; }
.stTabs [data-baseweb="tab-panel"] { padding-top: 14px; }

/* expander */
.streamlit-expanderHeader { background: #fff !important; border:1px solid var(--line) !important; border-radius:6px !important; font-weight:600 !important; font-size:12.5px !important; }

/* code blocks */
code { font-family: 'JetBrains Mono', monospace; font-size: 12px; background: var(--paper2); padding: 1px 5px; border-radius: 3px; }
</style>
"""

st.markdown(CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------


def fmt_money(v, suffix="k"):
    if v is None:
        return "—"
    try:
        return f"${v:,.0f}{suffix}"
    except Exception:
        return str(v)


def read_inputs_snapshot(path: Path) -> dict:
    """Read key cells from the Inputs/Operations/Outputs/Covenants sheets."""
    if not path.exists():
        return {}
    wb = load_workbook(path, data_only=True)
    snap = {}
    inp = wb["Inputs"]
    snap["Capacity Payments (Q3 2026)"] = inp["G7"].value
    snap["Energy Arbitrage (Q3 2026)"] = inp["G8"].value
    snap["Ancillary Services (Q3 2026)"] = inp["G9"].value
    snap["O&M (Q3 2026)"] = inp["G11"].value
    snap["Insurance (Q3 2026)"] = inp["G12"].value
    snap["Asset Mgmt Fee (Q3 2026)"] = inp["G13"].value
    snap["CFADS (Q3 2026)"] = inp["G17"].value
    snap["Cash on Hand (Q3 2026)"] = inp["G18"].value
    snap["DSRA Balance (Q3 2026)"] = inp["G19"].value
    snap["MMR Balance (Q3 2026)"] = inp["G20"].value

    out = wb["Outputs"]
    snap["DSCR — Quarterly"] = out["C7"].value
    snap["DSCR — Rolling 4Q"] = out["C8"].value
    snap["Compliance Status"] = out["C9"].value
    snap["Distribution Lock-up?"] = out["C10"].value
    snap["Notice Required?"] = out["C11"].value
    snap["Notice Type"] = out["C12"].value
    snap["Next Interest Date"] = out["C13"].value
    snap["Next Interest Amount"] = out["C14"].value
    return snap


def render_diff_table(before: dict, after: dict) -> str:
    rows = []
    for k in after:
        b = before.get(k)
        a = after.get(k)
        delta_html = ""
        if isinstance(a, (int, float)) and isinstance(b, (int, float)):
            delta = a - b
            cls = "delta-pos" if delta > 0 else ("delta-neg" if delta < 0 else "delta-zero")
            sign = "+" if delta > 0 else ""
            delta_html = f"<span class='{cls}'>{sign}{delta:,.0f}</span>"
        elif a != b and a is not None:
            delta_html = "<span class='delta-pos'>updated</span>"
        elif a is None and b is None:
            delta_html = "<span class='delta-zero'>—</span>"
        b_disp = "—" if b is None else (f"{b:,.2f}" if isinstance(b, float) else (f"{b:,.0f}" if isinstance(b, int) else str(b)))
        a_disp = "—" if a is None else (f"{a:,.2f}" if isinstance(a, float) else (f"{a:,.0f}" if isinstance(a, int) else str(a)))
        rows.append(f"<tr><td>{k}</td><td class='num'>{b_disp}</td><td class='num'>{a_disp}</td><td class='num'>{delta_html}</td></tr>")
    return (
        "<table class='cib-table'><thead><tr><th>Field</th><th style='text-align:right'>Before</th>"
        "<th style='text-align:right'>After</th><th style='text-align:right'>Δ</th></tr></thead><tbody>"
        + "".join(rows)
        + "</tbody></table>"
    )


def render_event(ev) -> str:
    """Convert an AgentEvent dict to an HTML card."""
    kind = ev.get("kind", "system")
    content = ev.get("content", "")
    meta = ev.get("meta") or {}
    ts = ev.get("ts", "")

    if kind == "tool_call":
        tool_name = content.replace("mcp__cib__", "")
        inputs = meta.get("input", {})
        inputs_pretty = json.dumps(inputs, indent=2, default=str) if inputs else "{}"
        if len(inputs_pretty) > 1200:
            inputs_pretty = inputs_pretty[:1200] + "\n... (truncated)"
        return (
            f"<div class='event tool_call'>"
            f"<div class='ehead'><span>↳ TOOL CALL · <span class='toolname'>{tool_name}</span></span><span class='estamp'>{ts}</span></div>"
            f"<pre>{_html_escape(inputs_pretty)}</pre>"
            f"</div>"
        )

    if kind == "tool_result":
        is_err = meta.get("is_error", False)
        cls = "tool_result errored" if is_err else "tool_result"
        label = "TOOL ERROR" if is_err else "TOOL RESULT"
        body = content
        if len(body) > 1500:
            body = body[:1500] + "\n... (truncated)"
        return (
            f"<div class='event {cls}'>"
            f"<div class='ehead'><span>← {label}</span><span class='estamp'>{ts}</span></div>"
            f"<pre>{_html_escape(body)}</pre>"
            f"</div>"
        )

    if kind == "thinking":
        return (
            f"<div class='event thinking'>"
            f"<div class='ehead'><span>◇ THINKING</span><span class='estamp'>{ts}</span></div>"
            f"<div class='ebody'>{_html_escape(content)}</div>"
            f"</div>"
        )

    if kind == "text":
        return (
            f"<div class='event text'>"
            f"<div class='ehead'><span>● AGENT</span><span class='estamp'>{ts}</span></div>"
            f"<div class='ebody'>{_html_escape(content).replace(chr(10), '<br>')}</div>"
            f"</div>"
        )

    if kind == "result":
        cost = meta.get("total_cost_usd")
        dur = meta.get("duration_ms")
        turns = meta.get("num_turns")
        meta_str = f"{turns} turns · {dur/1000:.1f}s · ${cost:.4f}" if cost is not None else f"{turns} turns"
        return (
            f"<div class='event result'>"
            f"<div class='ehead'><span>■ RUN COMPLETE</span><span class='estamp'>{meta_str}</span></div>"
            f"<div class='ebody'>{_html_escape(content).replace(chr(10), '<br>')}</div>"
            f"</div>"
        )

    if kind == "error":
        return (
            f"<div class='event tool_result errored'>"
            f"<div class='ehead'><span>! ERROR</span><span class='estamp'>{ts}</span></div>"
            f"<pre>{_html_escape(content)}</pre>"
            f"</div>"
        )

    # system / fallback
    return (
        f"<div class='event system'>"
        f"<div class='ehead'><span>· SYSTEM</span><span class='estamp'>{ts}</span></div>"
        f"<div class='ebody'>{_html_escape(content)}</div>"
        f"</div>"
    )


def _html_escape(s: str) -> str:
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


# --------------------------------------------------------------------------
# Header
# --------------------------------------------------------------------------

st.markdown(
    f"""
<div class='brandbar'>
  <div class='left'>
    <div class='mark'>◆ CIB</div>
    <div>
      <div class='title'>Portfolio Agent — Quarterly Compliance Workbench</div>
      <div class='meta'>Internal demo · {datetime.now().strftime('%A, %d %B %Y · %H:%M')}</div>
    </div>
  </div>
  <div>
    <span class='pill'>Confidential — Internal Use</span>
  </div>
</div>
""",
    unsafe_allow_html=True,
)


# --------------------------------------------------------------------------
# Session state
# --------------------------------------------------------------------------

if "events" not in st.session_state:
    st.session_state.events = []
if "running" not in st.session_state:
    st.session_state.running = False
if "before_snapshot" not in st.session_state:
    st.session_state.before_snapshot = {}
if "after_snapshot" not in st.session_state:
    st.session_state.after_snapshot = {}
if "working_path" not in st.session_state:
    st.session_state.working_path = None
if "notice_path" not in st.session_state:
    st.session_state.notice_path = None
if "completed" not in st.session_state:
    st.session_state.completed = False
if "run_meta" not in st.session_state:
    st.session_state.run_meta = {}
if "memo_path" not in st.session_state:
    st.session_state.memo_path = None
if "selected_inbox_file" not in st.session_state:
    st.session_state.selected_inbox_file = None


# --------------------------------------------------------------------------
# Top: deal context card
# --------------------------------------------------------------------------

st.markdown(
    """
<div class='deal-card'>
  <div class='label'>Active File · CIB-CP-2024-0187</div>
  <div class='deal-name'>Prairie Grid Battery Storage — Phase 1</div>
  <div class='deal-grid'>
    <div><div class='k'>Borrower</div><div class='v'>Prairie Grid Storage LP</div></div>
    <div><div class='k'>Sector</div><div class='v'>Clean Power · BESS</div></div>
    <div><div class='k'>Commitment</div><div class='v'>$185.0M CAD</div></div>
    <div><div class='k'>Coupon</div><div class='v'>4.15% · Semi-annual</div></div>
    <div><div class='k'>Tenor</div><div class='v'>25 years</div></div>
    <div><div class='k'>COD</div><div class='v'>2025-04-30</div></div>
    <div><div class='k'>Reporting Period</div><div class='v'>Q3 2026</div></div>
    <div><div class='k'>DSCR Covenant</div><div class='v'>≥ 1.25x rolling 4Q</div></div>
  </div>
</div>
""",
    unsafe_allow_html=True,
)


# --------------------------------------------------------------------------
# Controls row
# --------------------------------------------------------------------------

ctl1, ctl2, ctl3, ctl4 = st.columns([2.2, 2.2, 1.4, 1.4])

with ctl1:
    model_choice = st.selectbox(
        "Reasoning model",
        [
            "claude-opus-4-7",
            "claude-sonnet-4-6",
            "claude-haiku-4-5-20251001",
            "openrouter:anthropic/claude-opus-4",
            "openrouter:openai/gpt-5",
            "openrouter:google/gemini-2.5-pro",
        ],
        index=0,
        help="Anthropic direct or routed via OpenRouter (requires OPENROUTER_API_KEY).",
    )

with ctl2:
    borrower_files = sorted([p.name for p in DATA.glob("PrairieGrid_Q3_2026_*.xlsx")])
    if not borrower_files:
        borrower_files = ["(no packages found in data/)"]
    borrower_choice = st.selectbox("Borrower compliance package", borrower_files, index=0)

with ctl3:
    st.markdown("<div style='height:30px'></div>", unsafe_allow_html=True)
    start = st.button(
        "▶  Run Agent",
        disabled=st.session_state.running,
        use_container_width=True,
    )

with ctl4:
    st.markdown("<div style='height:30px'></div>", unsafe_allow_html=True)
    reset = st.button(
        "↺  Reset",
        disabled=st.session_state.running,
        use_container_width=True,
    )

if reset:
    for k in ["events", "before_snapshot", "after_snapshot", "working_path", "notice_path", "memo_path", "completed", "run_meta"]:
        st.session_state[k] = [] if k == "events" else ({} if "snapshot" in k or "meta" in k else (False if k == "completed" else None))
    # Also wipe working dir
    for f in WORKING.glob("*"):
        try:
            f.unlink()
        except Exception:
            pass
    for f in OUTPUT.glob("Notice_*.txt"):
        try:
            f.unlink()
        except Exception:
            pass
    st.rerun()


# --------------------------------------------------------------------------
# Main two-column layout
# --------------------------------------------------------------------------

left, right = st.columns([1.05, 1])

# ----- LEFT: live agent trace -----
with left:
    st.markdown("<div class='section-h'>Agent Reasoning Trace</div>", unsafe_allow_html=True)
    trace_status = st.empty()
    trace_box = st.container()


# ----- RIGHT: artifacts -----
with right:
    st.markdown("<div class='section-h'>Artifacts</div>", unsafe_allow_html=True)
    tab_inbox, tab_metrics, tab_diff, tab_notice, tab_memo, tab_borrower = st.tabs([
        "Inbox", "Compliance Snapshot", "Model · Before/After", "Borrower Notice",
        "Internal Memo", "Source Package",
    ])

    inbox_box = tab_inbox.empty()
    metrics_box = tab_metrics.empty()
    diff_box = tab_diff.empty()
    notice_box = tab_notice.empty()
    memo_box = tab_memo.empty()
    borrower_box = tab_borrower.empty()


# --------------------------------------------------------------------------
# Render existing events on rerun
# --------------------------------------------------------------------------

def render_all_events():
    if not st.session_state.events:
        trace_box.markdown(
            "<div class='event system'><div class='ehead'><span>· IDLE</span></div>"
            "<div class='ebody'>Agent idle. Click <b>Run Agent</b> to ingest the Q3 2026 borrower "
            "package and update the deal model.</div></div>",
            unsafe_allow_html=True,
        )
        return
    html_chunks = [render_event(ev) for ev in st.session_state.events]
    trace_box.markdown("\n".join(html_chunks), unsafe_allow_html=True)


def render_compliance_snapshot():
    snap = st.session_state.after_snapshot or st.session_state.before_snapshot
    if not snap:
        metrics_box.markdown(
            "<div class='event system'><div class='ebody'>Run the agent to populate "
            "Q3 2026 compliance metrics.</div></div>",
            unsafe_allow_html=True,
        )
        return

    dscr_q = snap.get("DSCR — Quarterly")
    dscr_r = snap.get("DSCR — Rolling 4Q")
    status = snap.get("Compliance Status") or "—"
    lockup = snap.get("Distribution Lock-up?") or "—"
    notice_req = snap.get("Notice Required?") or "—"
    notice_type = snap.get("Notice Type") or "—"
    next_dt = snap.get("Next Interest Date") or "—"
    next_amt = snap.get("Next Interest Amount")

    def cls_for_dscr(d):
        if not isinstance(d, (int, float)):
            return "idle"
        if d < 1.25: return "bad"
        if d < 1.30: return "warn"
        return "ok"

    def cls_for_status(s):
        s = str(s).lower()
        if "compliant" in s or "in compliance" in s: return "ok"
        if "lock" in s or "warning" in s: return "warn"
        if "breach" in s or "default" in s: return "bad"
        return "idle"

    def fmt_dscr(d):
        return f"{d:.3f}x" if isinstance(d, (int, float)) else str(d) if d else "—"

    next_amt_str = f"${next_amt:,.2f}k" if isinstance(next_amt, (int, float)) else (str(next_amt) if next_amt else "—")

    html = f"""
<div class='mstrip'>
  <div class='metric {cls_for_dscr(dscr_q)}'><div class='k'>DSCR · Quarterly</div><div class='v'>{fmt_dscr(dscr_q)}</div></div>
  <div class='metric {cls_for_dscr(dscr_r)}'><div class='k'>DSCR · Rolling 4Q</div><div class='v'>{fmt_dscr(dscr_r)}</div></div>
  <div class='metric {cls_for_status(status)}'><div class='k'>Status</div><div class='v' style='font-size:14px'>{status}</div></div>
  <div class='metric'><div class='k'>Notice</div><div class='v' style='font-size:14px'>{notice_type}</div></div>
</div>
<table class='cib-table'>
  <thead><tr><th>Item</th><th style='text-align:right'>Value</th></tr></thead>
  <tbody>
    <tr><td>Distribution Lock-up Triggered</td><td class='num'>{lockup}</td></tr>
    <tr><td>Notice Required</td><td class='num'>{notice_req}</td></tr>
    <tr><td>Next Interest Payment Date</td><td class='num'>{next_dt}</td></tr>
    <tr><td>Next Interest Payment Amount</td><td class='num'>{next_amt_str}</td></tr>
    <tr><td>DSRA Balance</td><td class='num'>{fmt_money(snap.get('DSRA Balance (Q3 2026)'))}</td></tr>
    <tr><td>Cash on Hand</td><td class='num'>{fmt_money(snap.get('Cash on Hand (Q3 2026)'))}</td></tr>
    <tr><td>CFADS (Q3 2026)</td><td class='num'>{fmt_money(snap.get('CFADS (Q3 2026)'))}</td></tr>
  </tbody>
</table>
"""
    metrics_box.markdown(html, unsafe_allow_html=True)


def render_diff():
    if not st.session_state.before_snapshot:
        diff_box.markdown(
            "<div class='event system'><div class='ebody'>Diff appears after the agent stages "
            "and updates the deal model.</div></div>",
            unsafe_allow_html=True,
        )
        return
    after = st.session_state.after_snapshot or read_inputs_snapshot(
        st.session_state.working_path or DEAL_MODEL
    )
    diff_box.markdown(
        "<div style='font-size:12px; color:#6c7480; margin-bottom:8px'>"
        "Comparing master deal model (left) against the agent's working copy (right). "
        "Cells the agent touched are highlighted green in the underlying workbook."
        "</div>" + render_diff_table(st.session_state.before_snapshot, after),
        unsafe_allow_html=True,
    )
    if st.session_state.working_path:
        diff_box.download_button(
            "⤓  Download updated deal model (.xlsx)",
            Path(st.session_state.working_path).read_bytes(),
            file_name=Path(st.session_state.working_path).name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def render_notice():
    if not st.session_state.notice_path:
        notice_box.markdown(
            "<div class='event system'><div class='ebody'>The drafted compliance notice will "
            "appear here once the agent finishes.</div></div>",
            unsafe_allow_html=True,
        )
        return
    p = Path(st.session_state.notice_path)
    if not p.exists():
        notice_box.markdown(
            f"<div class='event system'><div class='ebody'>Notice file not found at <code>{p}</code></div></div>",
            unsafe_allow_html=True,
        )
        return
    body = p.read_text()
    notice_box.markdown(
        f"<div class='notice-preview'>{_html_escape(body)}</div>",
        unsafe_allow_html=True,
    )
    notice_box.download_button(
        "⤓  Download notice (.txt)",
        body,
        file_name=p.name,
        mime="text/plain",
        use_container_width=True,
    )


def render_inbox():
    # Simulated inbox of "incoming" compliance emails — one per scenario file.
    EMAILS = [
        {
            "from": "M. Lavoie · CFO, Prairie Grid Storage LP",
            "from_email": "mlavoie@prairiegridstorage.ca",
            "subject": "Q3 2026 Compliance Package — On Track",
            "received": "2026-10-22 14:08 ADT",
            "preview": "Pursuant to §6.04, please find enclosed the unaudited Q3 2026 financial and operating results. All covenants expected to remain in compliance.",
            "attachment": "PrairieGrid_Q3_2026_Baseline.xlsx",
            "tag": ("ok", "Routine"),
        },
        {
            "from": "M. Lavoie · CFO, Prairie Grid Storage LP",
            "from_email": "mlavoie@prairiegridstorage.ca",
            "subject": "Q3 2026 Compliance Package — Reduced Dispatch (Module-B Incident)",
            "received": "2026-10-22 14:11 ADT",
            "preview": "Q3 2026 results reflect lower energy market revenue following an unplanned Module-B trip on 14 August. Management is reviewing distribution treatment in light of the lock-up trigger.",
            "attachment": "PrairieGrid_Q3_2026_LockupTrigger.xlsx",
            "tag": ("warn", "Lock-up"),
        },
        {
            "from": "M. Lavoie · CFO, Prairie Grid Storage LP",
            "from_email": "mlavoie@prairiegridstorage.ca",
            "subject": "Q3 2026 Compliance Package — Disclosure of Anticipated Covenant Breach",
            "received": "2026-10-22 14:14 ADT",
            "preview": "Following extended outages of Modules B and D arising from the September 9 thermal event, the Borrower expects rolling 4Q DSCR to fall below the 1.25x maintenance covenant.",
            "attachment": "PrairieGrid_Q3_2026_CovenantBreach.xlsx",
            "tag": ("bad", "Breach"),
        },
    ]

    rows_html = []
    for em in EMAILS:
        tag_cls, tag_label = em["tag"]
        is_selected = (st.session_state.selected_inbox_file == em["attachment"])
        sel_marker = " · selected" if is_selected else ""
        sel_style = "background:#fffaf0; border-left-color: var(--gold);" if is_selected else ""
        rows_html.append(
            f"""
<div class='event' style='padding:14px 16px; border-left-width:4px; {sel_style}'>
  <div style='display:flex; justify-content:space-between; align-items:baseline; gap: 12px; margin-bottom:6px;'>
    <div style='font-size:13px; font-weight:600; color:var(--ink);'>{_html_escape(em['subject'])}</div>
    <span class='badge {tag_cls}'>{tag_label}{sel_marker}</span>
  </div>
  <div style='font-size:11.5px; color:#6c7480; margin-bottom:8px;'>
    From: <b>{_html_escape(em['from'])}</b> &lt;{_html_escape(em['from_email'])}&gt; · Received {em['received']}
  </div>
  <div style='font-size:12.5px; line-height:1.55; color:var(--ink); margin-bottom:8px;'>
    {_html_escape(em['preview'])}
  </div>
  <div style='font-size:11.5px; color:var(--slate);'>
    📎 <code>{em['attachment']}</code>
  </div>
</div>
"""
        )
    inbox_box.markdown(
        "<div style='font-size:12px; color:#6c7480; margin-bottom:10px'>"
        "Simulated inbound mailbox. In production this is wired to a shared "
        "<code>portfolio-ops@cib.ca</code> via IMAP IDLE or SES Inbound Parse — "
        "a new compliance package triggers the agent automatically and the reply "
        "(notice + memo) is delivered to the Investment Officer.</div>"
        + "\n".join(rows_html),
        unsafe_allow_html=True,
    )

    # Buttons under the rendered list to "open" each email
    cols = inbox_box.columns(3)
    for i, em in enumerate(EMAILS):
        if cols[i].button(f"▷ Process #{i+1}", key=f"inbox_{i}", use_container_width=True, disabled=st.session_state.running):
            st.session_state.selected_inbox_file = em["attachment"]
            st.session_state.trigger_run = True
            st.rerun()


def render_memo():
    if not st.session_state.memo_path:
        memo_box.markdown(
            "<div class='event system'><div class='ebody'>The internal memorandum will appear "
            "here once the agent finishes. This is a separate document for the Senior Investment "
            "Officer summarising the run.</div></div>",
            unsafe_allow_html=True,
        )
        return
    p = Path(st.session_state.memo_path)
    if not p.exists():
        memo_box.markdown(
            f"<div class='event system'><div class='ebody'>Memo file not found at <code>{p}</code></div></div>",
            unsafe_allow_html=True,
        )
        return
    body = p.read_text()
    memo_box.markdown(
        f"<div class='notice-preview'>{_html_escape(body)}</div>",
        unsafe_allow_html=True,
    )
    memo_box.download_button(
        "⤓  Download internal memo (.txt)",
        body,
        file_name=p.name,
        mime="text/plain",
        use_container_width=True,
        key="dl_memo",
    )


def render_borrower():
    p = DATA / borrower_choice
    if not p.exists():
        borrower_box.markdown("<div class='event system'><div class='ebody'>Package not found.</div></div>", unsafe_allow_html=True)
        return
    wb = load_workbook(p, data_only=True)
    parts = [
        f"<div style='font-size:12px; color:#6c7480; margin-bottom:8px'>"
        f"Source file the agent ingests: <code>{p.name}</code> · "
        f"sheets: {', '.join(wb.sheetnames)}</div>"
    ]
    # Show the financials sheet
    if "Financials Q3-26" in wb.sheetnames:
        ws = wb["Financials Q3-26"]
        rows_html = []
        for row in ws.iter_rows(min_row=4, max_row=27, min_col=2, max_col=5, values_only=True):
            label, q3, q2, note = row
            if label is None and q3 is None and q2 is None:
                continue
            label_disp = str(label) if label else ""
            def fmt(v):
                if v is None: return ""
                if isinstance(v, (int, float)): return f"{v:,.0f}"
                return str(v)
            note_disp = str(note) if note else ""
            rows_html.append(
                f"<tr><td>{_html_escape(label_disp)}</td>"
                f"<td class='num'>{fmt(q3)}</td>"
                f"<td class='num'>{fmt(q2)}</td>"
                f"<td style='font-style:italic; color:#6c7480'>{_html_escape(note_disp)}</td></tr>"
            )
        parts.append(
            "<table class='cib-table'><thead><tr><th>Line Item</th>"
            "<th style='text-align:right'>Q3 2026 (full CAD)</th>"
            "<th style='text-align:right'>Q2 2026</th>"
            "<th>Note</th></tr></thead><tbody>"
            + "".join(rows_html) + "</tbody></table>"
        )
    borrower_box.markdown("\n".join(parts), unsafe_allow_html=True)
    borrower_box.download_button(
        "⤓  Download borrower package (.xlsx)",
        p.read_bytes(),
        file_name=p.name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )


render_all_events()
render_inbox()
render_compliance_snapshot()
render_diff()
render_notice()
render_memo()
render_borrower()


# --------------------------------------------------------------------------
# Run
# --------------------------------------------------------------------------

# Allow inbox click to drive the run
inbox_triggered = st.session_state.pop("trigger_run", False)
effective_borrower = st.session_state.selected_inbox_file or borrower_choice

if (start or inbox_triggered) and not st.session_state.running:
    st.session_state.running = True
    st.session_state.events = []
    st.session_state.completed = False
    st.session_state.before_snapshot = read_inputs_snapshot(DEAL_MODEL)
    st.session_state.after_snapshot = {}
    st.session_state.working_path = None
    st.session_state.notice_path = None
    st.session_state.memo_path = None

    # Compose the user prompt with the chosen borrower file
    prompt = DEFAULT_USER_PROMPT.replace(
        "PrairieGrid_Q3_2026_Baseline.xlsx", effective_borrower
    )

    trace_status.markdown(
        "<div style='font-size:11.5px; color:var(--gold); font-weight:600; letter-spacing:.05em; "
        "text-transform:uppercase; padding:6px 0'>● AGENT RUNNING — streaming reasoning live</div>",
        unsafe_allow_html=True,
    )

    rendered = []
    for ev in run_agent_sync(user_prompt=prompt, model_choice=model_choice):
        ev_dict = {"kind": ev.kind, "content": ev.content, "meta": ev.meta or {}, "ts": datetime.now().strftime("%H:%M:%S")}
        st.session_state.events.append(ev_dict)
        rendered.append(render_event(ev_dict))

        # Capture working path / notice path as they're produced
        if ev.kind == "tool_result" and ev.meta and not ev.meta.get("is_error"):
            try:
                payload = json.loads(ev.content)
                if isinstance(payload, dict):
                    if "working_path" in payload:
                        st.session_state.working_path = payload["working_path"]
                    if "path" in payload and payload["path"].endswith(".txt"):
                        if "InternalMemo" in payload["path"]:
                            st.session_state.memo_path = payload["path"]
                        else:
                            st.session_state.notice_path = payload["path"]
            except Exception:
                pass

        if ev.kind == "result":
            st.session_state.run_meta = ev.meta or {}

        trace_box.markdown("\n".join(rendered), unsafe_allow_html=True)

    # After run completes, refresh snapshots
    if st.session_state.working_path and Path(st.session_state.working_path).exists():
        st.session_state.after_snapshot = read_inputs_snapshot(Path(st.session_state.working_path))

    st.session_state.running = False
    st.session_state.completed = True
    trace_status.markdown(
        "<div style='font-size:11.5px; color:var(--green); font-weight:600; letter-spacing:.05em; "
        "text-transform:uppercase; padding:6px 0'>✓ Run complete — review artifacts on the right</div>",
        unsafe_allow_html=True,
    )
    st.rerun()
