"""Local web form for the CY testing agent -- fill in a control, upload
files, run test steps, see results, no JSON files or PowerShell commands.

Run with:
    streamlit run cy_testing_app.py
    (or, if that command isn't found: python3 -m streamlit run cy_testing_app.py)

This is a UI shell over already-tested code (agent/extraction,
agent/intake, agent/loop, agent/run_control) -- it stages uploaded files to
a temp folder, then calls the exact same iter_control_results() the
command-line runner uses, so the orchestration logic here is the same logic
proven by the CLI runs, not a second implementation of it.

One upload: the sample listing. Its sheets accept ANY columns (see
agent.intake.build_manifest_from_any_columns), because a real export
straight out of E1 has columns like "invoice number f0411.vinv", not
"identifying_details". The whole workbook is added to CY support evidence,
so its tabs are searchable rather than only parsed.

The population is OPTIONAL and behind a toggle. It used to be the headline
of this section because IPE completeness/accuracy was tested here; a human
performs that now, so what is left is worth having and not worth asking
for every run: the population SIZE reaches the model, which is how it
tells a deliberate 1-item sample from a partial upload (a real run treated
a correct sample as suspicious without it), and the rows are carried into
the workpaper's Population tab.

Selection method and population description are not collected at all --
they were never surfaced to the model or the workpaper, and forcing an
answer just produced noise.

This is still a shell, not the full review UI from the design doc (no
approve/edit/reject, no citation-card source previews) -- it's the intake
+ run + raw-results half, so you can drive a real control without hand-
building a control.json.
"""

from __future__ import annotations

import contextlib
import copy
import json
import os
import shutil
import tempfile
from io import BytesIO
from pathlib import Path

import openpyxl
import streamlit as st
from anthropic import AnthropicFoundry

from agent.costs import TokenLedger, prices_for
from agent.intake import build_manifest_from_any_columns, read_excel_rows, split_test_steps
from agent.loop import DEFAULT_MODEL, MAX_TOOL_ITERATIONS, MAX_TOTAL_TOKENS
from agent.extraction.email_convert import expand_emails
from agent.per_sample import (
    merge_evidence_maps, merge_results, one_selection, selections,
)
from agent.run_control import iter_control_results
from agent.schemas import ConclusionOutput
from agent.build_cy_workpaper import build_cy_workpaper, check_py_template

# Plain-English next steps for the ways a test step commonly fails. Keyed by
# the runner's "reason" code where it has one, and matched on the error
# text otherwise (API errors carry no code of ours).
_FAILURE_HINTS = {
    "token_budget_exceeded": (
        "it hit the per-step token cap before finishing. Raise "
        "\"Max cost-weighted tokens per test step\" in the sidebar and re-run."
    ),
    "run_budget_exceeded": (
        "the whole control hit its token cap. Raise \"Max cost-weighted tokens "
        "for the whole control\" in the sidebar and re-run."
    ),
    "model_refusal": (
        "the model declined to answer. Re-run; if it repeats, send the error text."
    ),
    "max_iterations": (
        "it used every allowed turn without submitting a conclusion. Re-run; if "
        "it repeats, the support may not contain what the step asks for."
    ),
}


def _hint_for(error: str) -> str:
    text = error.lower()
    if "deploymentnotfound" in text or "404" in text:
        return (
            "Foundry has no deployment with the name in the sidebar's Model box. "
            "Copy the Name column from your resource's Deployments page exactly -- "
            "it can differ from the model's own name -- and check Resource name "
            "is the resource that deployment lives on."
        )
    if any(k in text for k in ("connection error", "getaddrinfo", "name or service", "nodename", "failed to resolve")):
        return (
            "couldn't reach the resource. Check Resource name: it's the part "
            "before .services.ai.azure.com in your endpoint URL."
        )
    if "401" in text or "authentication" in text or "api key" in text:
        return "the API key was rejected. Re-enter it in the sidebar."
    if "429" in text or "rate limit" in text:
        return "Foundry rate-limited the run. Wait a minute and re-run."
    if "overloaded" in text or "529" in text or "timeout" in text or "timed out" in text:
        return "the model service was busy or slow. Re-run."
    return ""


# The connection settings this computer last used (resource and model), so
# they do not have to be retyped every session. Control details are NOT
# remembered: each run is usually a different control, and a box that
# arrives pre-filled with the last one has to be cleared before every use. Stored in the user's home folder, NOT the app folder: the
# code arrives as a fresh ZIP each time and anything beside it would be lost.
# The API key is never written here.
_REMEMBER_PATH = Path.home() / ".cy_testing_agent" / "last_inputs.json"


def _remembered() -> dict:
    try:
        return json.loads(_REMEMBER_PATH.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001 -- missing or unreadable just means no memory
        return {}


def _remember(values: dict) -> None:
    try:
        _REMEMBER_PATH.parent.mkdir(parents=True, exist_ok=True)
        _REMEMBER_PATH.write_text(json.dumps(values, indent=2), encoding="utf-8")
    except Exception:  # noqa: BLE001 -- convenience only; never break a run over it
        pass


_last = _remembered()


def _prefill(key: str, fallback: str = ""):
    return _last.get(key) or fallback


st.set_page_config(page_title="CY Testing Agent", page_icon="🧾", layout="wide")
st.title("🧾 CY Testing Agent")
st.caption("Upload PY testing + CY support for one control, run it, review draft conclusions.")

# ── Sidebar: Foundry connection ─────────────────────────────────────────────
with st.sidebar:
    st.header("Foundry connection")
    api_key = st.text_input(
        "API key",
        type="password",
        value=os.environ.get("ANTHROPIC_FOUNDRY_API_KEY", ""),
        help="From your Foundry resource's Keys and Endpoint page.",
    )
    resource = st.text_input(
        "Resource name",
        value=os.environ.get("ANTHROPIC_FOUNDRY_RESOURCE") or _prefill("resource"),
        help='The subdomain in your endpoint URL, e.g. "example-resource".',
    )
    model = st.text_input(
        "Model",
        value=os.environ.get("ANTHROPIC_MODEL") or _prefill("model", DEFAULT_MODEL),
        help=(
            "The deployment NAME from your resource's Deployments page in "
            "Foundry -- any Claude model works (Sonnet, Opus, ...), but the "
            "name must match exactly."
        ),
    )
    st.caption("Resource and model are remembered on this computer. The API key is never saved.")

    # One tiny request (1 output token, a fraction of a cent) that proves
    # key + resource + deployment name before a run is spent finding out.
    if st.button("Test connection"):
        if not api_key or not resource or not model:
            st.error("Fill in the API key, resource name and model first.")
        else:
            try:
                AnthropicFoundry(api_key=api_key, resource=resource).messages.create(
                    model=model, max_tokens=1, messages=[{"role": "user", "content": "ping"}]
                )
                st.success(f"✅ Connected: '{model}' answered on {resource}.")
            except Exception as exc:  # noqa: BLE001 -- shown to the user, not raised
                _hint = _hint_for(str(exc))
                st.error(f"Couldn't connect: {exc}" + (f"\n\n**What to do:** {_hint}" if _hint else ""))

    st.header("Spending cap")
    max_total_tokens = st.number_input(
        "Max cost-weighted tokens per test step",
        min_value=10_000,
        max_value=2_000_000,
        value=MAX_TOTAL_TOKENS,
        step=10_000,
        help=(
            "Hard cutoff, in cost-weighted token units that track actual "
            "dollars: cached re-reads count at ~1/10th (they bill ~10x "
            "cheaper), model output counts 5x (it bills ~5x more). This is "
            "why the number here reads lower than Foundry's raw token "
            "dashboard -- Foundry counts every cached token at face value. "
            "If a step crosses the cap it's aborted, but everything it "
            "already found is kept and shown. Lower this to catch a runaway "
            "step cheaper; raise it only if a legitimately complex step "
            "keeps hitting the cap with a conclusion still in reach."
        ),
    )
    max_run_tokens = st.number_input(
        "Max cost-weighted tokens for the whole control",
        min_value=10_000,
        max_value=8_000_000,
        value=int(max_total_tokens) * 4,
        step=50_000,
        help=(
            "Ceiling across every test step plus OCR. The per-step cap "
            "resets each step, so a 5-step control could spend 5x it with "
            "nothing watching the total -- this is what watches the total. "
            "Steps already finished keep their conclusions; only the "
            "remaining ones are skipped."
        ),
    )

# ── 1. Control details ───────────────────────────────────────────────────────
st.header("1. Control details")
col1, col2 = st.columns(2)
with col1:
    control_id = st.text_input("Control ID", placeholder="e.g. SS.PTP.AP.156")
with col2:
    control_objective_ref = st.text_input(
        "Control objective reference", placeholder="e.g. Non-PO Invoice Review and Approval"
    )
control_objective_text = st.text_area(
    "Control objective",
    placeholder="What this control is supposed to accomplish.",
)

# ── 2. Sample selections ────────────────────────────────────────────────────
st.header("2. Sample selections")
st.caption(
    "The Excel file listing the items selected for testing. One tab per test "
    "step, with whatever columns your extract happens to have."
)
pop_sample_file = st.file_uploader(
    "Sample listing", type=["xlsx", "xls", "xlsm"], key="pop_sample_file"
)

sheet_names: list[str] = []
if pop_sample_file is not None:
    try:
        _wb = openpyxl.load_workbook(BytesIO(pop_sample_file.getvalue()), read_only=True)
        sheet_names = _wb.sheetnames
        _wb.close()
    except Exception as exc:  # noqa: BLE001 -- surfaced inline, not a crash
        st.error(f"Couldn't read tabs from {pop_sample_file.name}: {exc}")

# Optional, and behind a toggle so the common case is one upload and one
# tab pick. IPE is performed by a human now, which is what the population
# tab mainly existed for; what remains is worth having but is not worth
# asking for every run:
#   - the population SIZE reaches the model, so it can tell a deliberate
#     1-item sample from a partial upload (a real run treated a correct
#     sample as suspicious without it)
#   - the rows are carried into the workpaper's Population tab
population_tab = None
if sheet_names and st.checkbox(
    "This file also contains the full population",
    key="has_population",
    help="Optional. Adds the population to the workpaper and tells the agent "
         "how large the population was, so it can tell a small-but-complete "
         "sample from a partial one.",
):
    population_tab = st.selectbox("Which tab is the full population?", sheet_names, key="population_tab")

# Which tab holds the selections -- picked here, under the upload, so the
# number of selections can be said straight away.
shared_tab = None
if sheet_names:
    shared_tab = st.selectbox("Which tab holds the sample selections?", sheet_names, key="sampletab_all")


def _listing_selections(upload, tab: str):
    """The selections on the listing's tab, [(sample_id, label)] -- or the
    error reading it. Cached: Streamlit reruns the page on every click."""
    import hashlib

    data = upload.getvalue()
    key = ("selections", upload.name, tab, hashlib.sha256(data).hexdigest())
    cached = st.session_state.get("_selection_preview")
    if cached and cached[0] == key:
        return cached[1]
    try:
        with tempfile.TemporaryDirectory() as _tmp:
            _path = Path(_tmp) / upload.name
            _path.write_bytes(data)
            _rows = read_excel_rows(_path, sheet_name=tab)
        found = selections({"TS-1": build_manifest_from_any_columns(_rows, test_step_id="TS-1")})
    except Exception as exc:  # noqa: BLE001 -- shown beside the picker, not a crash
        found = exc
    st.session_state["_selection_preview"] = (key, found)
    return found


# How many selections the listing holds -- said before the run, so a wrong
# count (a title line read as a selection, a missing row) is caught before
# any money is spent.
listing_selections: list[tuple[str, str]] = []
if pop_sample_file is not None and shared_tab:
    _tab = shared_tab
    _found = _listing_selections(pop_sample_file, _tab)
    if isinstance(_found, Exception):
        st.error(f"Couldn't count the selections on tab {_tab!r}: {_found}")
    elif not _found:
        st.warning(f"No selections found on tab {_tab!r}.")
    else:
        listing_selections = _found
        st.success(f"**{len(_found)} selection{'s' if len(_found) != 1 else ''}** found on tab *{_tab}*:")
        for _i, (_sid, _label) in enumerate(_found, start=1):
            st.markdown(f"{_i}. {_label}")

# ── 3. Test steps ────────────────────────────────────────────────────────────
st.header("3. Test steps")
steps_text = st.text_area(
    "Paste the test steps",
    key="test_steps_text",
    height=180,
    placeholder='1. Verify the invoice was approved by an appropriate approver.\n'
                '2. Agree the invoice amount to E1.',
    help="Paste them as numbered: each number in sequence (1., 2., 3. or 1), 2), 3)) "
         "starts a new test step. They can be on separate lines or one line.",
)
parsed_steps = split_test_steps(steps_text)
if parsed_steps:
    st.caption(f"Found {len(parsed_steps)} test step(s) -- check they split where you expect:")
    for n, body in parsed_steps:
        st.markdown(f"**{n}.** {body}")

# Most controls draw every step's selections from one tab, so that is one
# pick; a control whose steps use different tabs can say so.
sample_tab_for: dict[int, str | None] = {}
per_step = False
if not sheet_names:
    st.info("Upload the sample listing above to pick the tab with the sample selections.")
elif parsed_steps:
    per_step = len(parsed_steps) > 1 and len(sheet_names) > 1 and st.checkbox(
        "The test steps use different tabs", key="sampletab_per_step"
    )
    for n, _body in parsed_steps:
        sample_tab_for[n] = (
            st.selectbox(f"Tab for test step {n}", sheet_names,
                         index=sheet_names.index(shared_tab), key=f"sampletab_{n}")
            if per_step else shared_tab
        )



# The id is derived from the step's own number, not typed: everything
# downstream only needs it unique and stable within the run.
test_steps = [
    {"test_step_id": f"TS-{n}", "test_step_text": body, "sample_tab": sample_tab_for.get(n)}
    for n, body in parsed_steps
]

# ── 4. Files ──────────────────────────────────────────────────────────────
st.header("4. Upload PY testing + CY support")
py_testing_file = st.file_uploader("PY testing workpaper", type=["pdf", "xlsx", "xls", "xlsm"])


def _py_template_verdict(name: str, data: bytes) -> tuple[bool, str, list[str]]:
    """check_py_template on the uploaded bytes, once per distinct file.

    Cached in session state: Streamlit reruns this whole script on every
    click, and unzipping the workbook each time would make the form lag.
    """
    import hashlib

    key = ("py_verdict", name, hashlib.sha256(data).hexdigest())
    cached = st.session_state.get("_py_verdict")
    if cached and cached[0] == key:
        return cached[1]
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / name
        path.write_bytes(data)
        verdict = check_py_template(path)
    st.session_state["_py_verdict"] = (key, verdict)
    return verdict


# Said BEFORE the run, beside the upload, because finding out afterwards
# costs a paid run. A real run used a file this check would have rejected,
# got a workpaper in a completely different layout, and the only notice was
# small grey text under the download button.
if py_testing_file is not None:
    _ok, _why, _notes = _py_template_verdict(py_testing_file.name, py_testing_file.getvalue())
    if _ok:
        st.success("✅ The workpaper will be built on this file's layout (tabs, tickmarks, format).")
        for _n in _notes:
            st.caption(f"ℹ️ {_n[0].upper()}{_n[1:]}.")
    else:
        st.error(
            "**This file can't be used as the layout for the workpaper.** The run will "
            "still work, but the workpaper will come out in the plain standalone format "
            "-- no prior-year tabs, no tickmark boxes.\n\n"
            f"Why: {_why}\n\n"
            "Fix: upload the original prior-year workpaper (.xlsx) instead."
        )
_SUPPORT_TYPES = ["pdf", "xlsx", "xlsm", "msg", "eml", "png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff"]
_SUPPORT_HELP = ("Emails (.msg from Outlook, or .eml) are read with their attachments. Screenshots and other "
                 "images (.png, .jpg...) are read like scanned pages -- keep 'Read scanned/image-only pages' "
                 "ticked. An old-format .xls workbook cannot be read: open it in Excel and save it as .xlsx first.")
# Several selections from one listing tab: each selection's support in its
# own box, and each selection tested on its own, one after another -- the
# agent never has to guess which document is which selection's.
per_selection = len(listing_selections) > 1 and not per_step
selection_files: list[list] = []
shared_files: list = []
output_mode = "one"
if per_selection:
    st.markdown(f"**CY support for each of the {len(listing_selections)} selections** -- each selection is "
                "tested on its own, one after another, with its own support plus the shared files.")
    for _i, (_sid, _label) in enumerate(listing_selections, start=1):
        selection_files.append(st.file_uploader(
            f"CY support -- Selection {_i} ({_label})", type=_SUPPORT_TYPES, accept_multiple_files=True,
            key=f"cy_support_selection_{_i}", help=_SUPPORT_HELP) or [])
    shared_files = st.file_uploader(
        "Shared CY support (applies to every selection -- e.g. a policy or a branch-wide report)",
        type=_SUPPORT_TYPES, accept_multiple_files=True, key="cy_support_shared", help=_SUPPORT_HELP) or []
    output_mode = "one" if st.radio(
        "Workpaper output", ["All selections in one workbook", "One workbook per selection"],
        key="output_mode", horizontal=True,
        help="One workbook: one set of tabs per selection, as last year's workpaper lays them out. "
             "One per selection: a separate workpaper file for each selection.",
    ) == "All selections in one workbook" else "separate"
    cy_support_files = [f for _fs in selection_files for f in _fs] + list(shared_files)
else:
    cy_support_files = st.file_uploader(
        "CY support evidence (one or more)", type=_SUPPORT_TYPES, accept_multiple_files=True, help=_SUPPORT_HELP,
    )
ocr_scanned_pages = st.checkbox(
    "Read scanned/image-only pages with vision OCR",
    value=True,
    help=(
        "Scanned PDFs (a photographed invoice, an E1 screenshot saved to PDF) "
        "carry no text at all -- without this they're flagged as unreadable and "
        "the conclusion rests on whatever else was provided. This transcribes "
        "them once per run, before testing starts. Costs roughly 1-2K tokens "
        "per scanned page; pages that already have text are never re-read."
    ),
)


def _render_evidence_map(emap: dict | None) -> None:
    """What was read from last year's testing before this run: the evidence
    each step used, this year's version of it, and uploads judged irrelevant."""
    if not emap:
        return
    if emap.get("failed"):
        st.warning(f"Couldn't plan the evidence from last year's testing ({emap['failed']}). "
                   "The steps were tested without the plan.")
        return
    with st.expander("Evidence plan, read from last year's testing", expanded=False):
        by_id = {e["id"]: e for e in emap.get("evidence", [])}
        for step in emap.get("steps", []):
            st.markdown(f"**{step['test_step_id']}**")
            for eid in step.get("evidence", []):
                e = by_id[eid]
                cy = "; ".join(c["file"] + (f" / {c['sheet']}" if c.get("sheet") else "") for c in e["cy"]) \
                    or ":red[not in this year's upload]"
                ipe = " (IPE — IA performs)" if e["purpose"] == "ipe" else ""
                st.markdown(f"- {e['what']}{ipe} — last year: {e['how_py_used']} → this year: {cy}")
        if emap.get("ignored_cy"):
            st.markdown("**Ignored uploads**")
            for i in emap["ignored_cy"]:
                st.markdown(f"- {i['file']}" + (f" / {i['sheet']}" if i.get("sheet") else "") + f" — {i['why']}")


def _render_conclusion(conclusion: ConclusionOutput) -> None:
    banner = {"satisfied": st.success, "not_satisfied": st.error, "insufficient_evidence": st.warning}
    banner[conclusion.conclusion](f"**{conclusion.conclusion.upper()}** — confidence: {conclusion.confidence}")
    st.write(conclusion.narrative)
    # How the conclusion was reached -- direct, inferred, or by PY
    # comparison -- with the reasoning a reviewer needs to accept or reject it.
    st.markdown(f"**Basis:** {conclusion.conclusion_basis}")
    if conclusion.py_comparison.strip():
        st.markdown(f"**PY comparison:** {conclusion.py_comparison}")
    if conclusion.judgment_notes.strip():
        st.markdown(f"**Judgment notes:** {conclusion.judgment_notes}")

    if conclusion.evidence_citations:
        st.markdown("**Evidence cited:**")
        for c in conclusion.evidence_citations:
            st.markdown(f"- `{c.evidence_id}` — {c.source_file} ({c.location}): {c.quote_or_summary}")

    if conclusion.exceptions:
        st.markdown(f"**Exceptions flagged:** {', '.join(conclusion.exceptions)}")
    if conclusion.additional_support_requests:
        st.markdown("**Additional support requested:**")
        for req in conclusion.additional_support_requests:
            st.markdown(f"- {req}")

    if conclusion.sample_coverage:
        sc = conclusion.sample_coverage
        st.caption(f"Sample coverage: {sc.total_found}/{sc.total_required} ({sc.coverage_pct}%)")
    st.caption(f"Tool calls: {conclusion.model_metadata.tool_call_count}")

    with st.expander("Raw JSON"):
        st.json(conclusion.model_dump())


def _usd(amount: float) -> str:
    """Cents are the natural unit for a single turn but the wrong one for a
    run, so scale the precision instead of rounding a real cost to $0.00 --
    a per-turn row reading zero is exactly the kind of thing that makes a
    breakdown untrustworthy.
    """
    if amount and abs(amount) < 0.10:
        return f"${amount:,.4f}"
    return f"${amount:,.2f}"


def _render_token_burn(ledger: TokenLedger) -> None:
    """What the run cost and where it went.

    The spending caps run on ONE cost-weighted number, which is the right
    shape for a circuit breaker and the wrong shape for understanding a
    bill: it cannot say whether OCR or testing spent it, which step ran
    away, or whether the context is being re-read at full price every turn.
    This is that same spend, itemised.
    """
    st.header("6. Token burn")
    if not ledger.records:
        # Every step failed before its first API call (bad credentials, an
        # unreadable upload). Nothing was billed, and empty tables would
        # read as a reporting bug rather than as "this cost nothing".
        st.info("No API calls were billed on this run.")
        if ledger.ocr_status:
            st.caption(f"OCR: {ledger.ocr_status}")
        return

    family, fresh, cw, cr, out = prices_for(ledger.model)
    total = ledger.dollars

    a, b, c = st.columns(3)
    a.metric("Estimated cost", _usd(total))
    b.metric("Tokens billed", f"{ledger.raw_tokens:,}")
    c.metric("API calls", f"{len(ledger.records):,}")
    st.caption(
        f"Priced as **{family}** at ${fresh:.2f} in / ${out:.2f} out per million tokens, "
        f"cache writes ${cw:.2f}, cache reads ${cr:.2f}. List prices — Foundry bills Claude "
        "at standard API rates, but treat this as an estimate, not an invoice."
    )

    st.markdown("**Where it went**")
    st.dataframe(
        [
            {
                "Phase": g.group,
                "Cost": _usd(g.dollars),
                "% of run": f"{(100.0 * g.dollars / total if total else 0):.1f}%",
                "API calls": g.calls,
                "Tokens": f"{g.raw_tokens:,}",
            }
            for g in ledger.group_rows()
        ],
        hide_index=True,
    )
    ocr_note = (
        "OCR is its own row because it runs before the tool loop starts — the "
        "per-step cap can neither see it nor stop it."
    )
    if ledger.ocr_status:
        ocr_note += f" **This run: {ledger.ocr_status}.**"
    st.caption(ocr_note)

    st.markdown("**What kind of tokens**")
    st.dataframe(
        [
            {"Token kind": name, "Tokens": f"{tok:,}", "Cost": _usd(usd), "% of run": f"{pct:.1f}%"}
            for name, tok, usd, pct in ledger.kind_rows()
        ],
        hide_index=True,
    )
    st.caption(
        "This is the cache-health check. On a healthy multi-turn run, **cache reads "
        "are the largest token count and one of the smallest costs** — they bill at "
        "1/10th. If fresh input is large on every turn instead, the cache is being "
        "invalidated and the run is paying full price to re-read its own context."
    )

    for g in ledger.group_rows():
        with st.expander(f"{g.group} — turn by turn ({_usd(g.dollars)})"):
            st.dataframe(
                [
                    {
                        "Turn": rec.turn or "—",
                        "What it did": rec.label,
                        "Fresh in": f"{rec.input_tokens:,}",
                        "Cache write": f"{rec.cache_write_tokens:,}",
                        "Cache read": f"{rec.cache_read_tokens:,}",
                        "Output": f"{rec.output_tokens:,}",
                        "Cost": _usd(usd),
                    }
                    for rec, usd in ledger.call_rows(g.group)
                ],
                hide_index=True,
            )
            mix = ledger.prompt_mix_rows(g.group)
            if mix:
                st.markdown("**What filled this step's first prompt**")
                st.dataframe(
                    [
                        {
                            "Section": name,
                            "Characters": f"{chars:,}",
                            "≈ Tokens": f"{tokens:,}",
                            "≈ Cost": _usd(usd),
                        }
                        for name, chars, tokens, usd in mix
                    ],
                    hide_index=True,
                )
                st.caption(
                    "Turn 1 is the expensive turn, and this is what we chose to put "
                    "in it. Apportioned across the measured turn-1 input, so the rows "
                    "sum to what was actually billed; the split between them is "
                    "proportional to length and therefore approximate."
                )

    # Deliberately NOT a tab in the workpaper: that file goes to external
    # audit, and what the draft cost to produce is internal. It is still
    # worth keeping, so it downloads on its own.
    st.download_button(
        "⬇️ Download this cost breakdown (.txt)",
        data="\n".join(ledger.report_lines()) + "\n",
        file_name="token_burn.txt",
        mime="text/plain",
    )


def _render_result(test_step_id: str, result: dict) -> None:
    """One test step's outcome -- success or preserved failure. Used both
    for live rendering during a run and for re-rendering from
    st.session_state afterward: Streamlit reruns this whole script on ANY
    widget click (including the workpaper download button), and anything
    rendered only inside the run-click block vanishes on that rerun.
    """
    st.subheader(test_step_id)
    if "error" in result:
        st.error(f"Failed: {result['error']}")
        if "audit_log" in result:
            # A token-budget or max-iterations abort still made real,
            # billed API calls -- show what they actually found instead of
            # a dead end with nothing to show for the spend.
            st.caption(
                f"Stopped after {result['turns_used']} turn(s), "
                f"~{result['tokens_used']:,} cost-weighted tokens used, "
                f"{len(result['audit_log'])} tool call(s) made before the abort."
            )
            with st.expander("Tool calls made before failure"):
                for entry in result["audit_log"]:
                    st.markdown(f"**Turn {entry.turn} — `{entry.tool_name}`**" + (" ⚠️ error" if entry.is_error else ""))
                    st.json({"input": entry.input, "output": entry.output})
    else:
        _render_conclusion(result["conclusion"])


def _build_workpaper(spec, results, py_name, run_dir, manifests, pop_name, pop_tab, ledger,
                     client=None, model_name="", out_subdir: str = "", name_suffix: str = "") -> dict:
    """Build the workpaper from whatever results exist; return what the page shows.

    Used at the end of a run AND to recover an interrupted one, so a run
    that was cut off still produces a file from the steps that finished.
    Keeps only the BYTES: the download button must survive Streamlit's
    reruns, and the staged files are deleted afterwards.
    """
    out = {
        "results": results, "wp_bytes": None, "wp_name": None, "ledger": ledger,
        "wp_mirrored": False, "wp_fallback_reason": "", "wp_nothing_concluded": False,
        "wp_warnings": [], "mirror_flags": [], "support_check": [],
    }
    try:
        out_dir = Path(run_dir) / out_subdir if out_subdir else Path(run_dir)
        outcome = build_cy_workpaper(
            spec,
            results,
            py_name,
            out_dir,
            support_dir=Path(run_dir),
            sample_manifests=manifests,
            population_workbook=pop_name,
            population_sheet=pop_tab,
            # Edit a copy of the PY (wording, layout, tickmarks all from the
            # PY) -- two more model calls per selection tab, see agent/mirror.
            mirror_client=client,
            mirror_model=model_name,
            ledger=ledger,
        )
        out.update(
            mirror_flags=[f.__dict__ for f in outcome.mirror_flags],
            support_check=list(outcome.support_check),
            wp_bytes=outcome.path.read_bytes(),
            wp_name=(f"{outcome.path.stem}{name_suffix}{outcome.path.suffix}" if name_suffix else outcome.path.name),
            wp_mirrored=outcome.mirrored_py,
            wp_fallback_reason=outcome.fallback_reason,
            wp_nothing_concluded=outcome.nothing_concluded,
            wp_warnings=list(outcome.warnings) + [
                f"Tickmark {letter} on {name}: {anchor!r} could not be located on the page, "
                f"so no box was drawn (the legend still lists it)."
                for name, letter, anchor, _reason in outcome.unplaced_callouts
            ],
        )
    except Exception as exc:  # noqa: BLE001 -- the run's results must still show even if the file build breaks
        st.warning(f"Couldn't generate the workpaper file: {exc}")
    return out




# ── Several selections, one after another ───────────────────────────────────


def _stage_selection_files(tmp_dir: Path, selection_files: list[list], shared_files: list):
    """Each selection's uploads and the shared ones written to the run folder.
    Two different files with the same name (each selection's "Checklist.pdf")
    are kept apart by a prefix. Returns (names per selection, shared names,
    notes about emails)."""
    written: dict[str, bytes] = {}

    def put(upload, prefix: str) -> str:
        data, name = upload.getvalue(), upload.name
        if name in written and written[name] != data:
            name = f"{prefix} - {upload.name}"
        written[name] = data
        (tmp_dir / name).write_bytes(data)
        return name

    shared = [put(f, "Shared") for f in shared_files]
    per = [[put(f, f"Selection {i}") for f in files] for i, files in enumerate(selection_files, start=1)]
    notes: list[str] = []
    names: list[list[str]] = []
    for group in per:
        paths, more = expand_emails([tmp_dir / n for n in group])
        notes += more
        names.append([p.name for p in paths])
    paths, more = expand_emails([tmp_dir / n for n in shared])
    return names, [p.name for p in paths], notes + more


def _finish_selections(per: list[dict], mode: str, py_name: str, run_dir, pop_name: str, pop_tab, ledger,
                       client=None, model_name: str = "") -> dict:
    """The workpaper(s) from the selections tested: one workbook for the
    control (results merged) or one per selection."""
    if mode == "one":
        results = merge_results([(p["label"], p["results"]) for p in per])
        spec = copy.deepcopy(per[0]["spec"])
        spec["cy_support_files"] = list(dict.fromkeys(f for p in per for f in p["spec"]["cy_support_files"]))
        emap = merge_evidence_maps([p["spec"].get("evidence_map") for p in per])
        if emap is None:
            spec.pop("evidence_map", None)
        else:
            spec["evidence_map"] = emap
        ids = [p["sample_id"] for p in per]
        manifests = {step: m.model_copy(update={"samples": [x for x in m.samples if x.sample_id in ids],
                                                 "sample_size": len([x for x in m.samples if x.sample_id in ids])})
                     for step, m in per[0]["all_manifests"].items()}
        out = _build_workpaper(spec, results, py_name, run_dir, manifests, pop_name, pop_tab, ledger,
                               client=client, model_name=model_name, out_subdir="combined")
        out["results_by_selection"] = [(f"Selection {p['label']}: {p['title']}", p["results"]) for p in per]
        return out
    outs = []
    for p in per:
        o = _build_workpaper(p["spec"], p["results"], py_name, run_dir, p["manifests"], pop_name, pop_tab, ledger,
                             client=client, model_name=model_name, out_subdir=f"selection_{p['label']}",
                             name_suffix=f" - Selection {p['label']}")
        outs.append((f"Selection {p['label']}: {p['title']}", o))
    first = dict(outs[0][1])
    first["outputs"] = outs
    first["results_by_selection"] = [(title, o["results"]) for title, o in outs]
    return first


def _run_per_selection(spec, tmp_dir: Path, client, manifests, sels, selection_names, shared_names, mode: str,
                       ledger, py_name: str, pop_name: str, pop_tab) -> dict:
    """Each selection tested in full -- the evidence plan, every test step --
    with its own support plus the shared files, before the next one starts.
    The whole-control spending cap covers all the selections together."""
    progress = st.empty()
    per: list[dict] = []
    spent = 0
    st.session_state["partial_run"] = {
        "multi": True, "per": per, "mode": mode, "py_name": py_name, "pop_name": pop_name, "pop_tab": pop_tab,
        "run_dir": str(tmp_dir), "ledger": ledger, "count": len(sels),
    }
    for i, (sid, title) in enumerate(sels, start=1):
        st.header(f"Selection {i} of {len(sels)}: {title}")
        spec_i = copy.deepcopy(spec)
        spec_i.pop("evidence_map", None)        # each selection's own plan, from its own support
        spec_i["cy_support_files"] = selection_names[i - 1] + shared_names + [spec["sample_listing_file"]]
        results_i: dict = {}
        entry = {"label": str(i), "title": title, "sample_id": sid, "spec": spec_i, "results": results_i,
                 "manifests": one_selection(manifests, sid), "all_manifests": manifests}
        per.append(entry)
        step_tokens: dict[str, int] = {}
        ocr_tokens = {"n": 0}

        def _turn(step_id, turn, tokens, log, i=i, step_tokens=step_tokens):
            step_tokens[step_id] = tokens
            progress.info(f"Selection {i} of {len(sels)} -- running **{step_id}** -- turn {turn}/{MAX_TOOL_ITERATIONS}, "
                          f"~{tokens:,} cost-weighted tokens on this step, {len(log)} tool call(s).")

        def _ocr(source_file, page_num, ok, tokens, i=i, ocr_tokens=ocr_tokens):
            ocr_tokens["n"] = tokens
            progress.info(f"Selection {i} of {len(sels)} -- {'transcribed' if ok else 'could not transcribe'} "
                          f"scanned page {source_file} p.{page_num}")

        for step_id, result in iter_control_results(
            spec_i, tmp_dir, client, model, sample_manifests=entry["manifests"],
            max_total_tokens=int(max_total_tokens), on_turn=_turn, ocr_scanned_pages=ocr_scanned_pages,
            on_ocr=_ocr, max_run_tokens=max(int(max_run_tokens) - spent, 0), ledger=ledger,
        ):
            progress.empty()
            results_i[step_id] = result
            if len(results_i) == 1:
                try:
                    _render_evidence_map(spec_i.get("evidence_map"))
                except Exception:  # noqa: BLE001 -- display only
                    pass
            try:
                _render_result(step_id, result)
            except Exception as exc:  # noqa: BLE001
                st.warning(f"Couldn't display {step_id} ({exc}). The result is still included in the workpaper.")
        spent += sum(step_tokens.values()) + ocr_tokens["n"]
    progress.info("All selections tested -- building the workpaper" + ("s" if mode == "separate" else "") + "...")
    out = _finish_selections(per, mode, py_name, tmp_dir, pop_name, pop_tab, ledger, client=client, model_name=model)
    progress.empty()
    return out

# ── Run ───────────────────────────────────────────────────────────────────
st.header("5. Run")
run_clicked = st.button("Run test steps", type="primary")
st.caption(
    "While it runs, don't click or change anything else on this page -- Streamlit "
    "restarts the page on any click, which stops the run. If that happens, the "
    "steps that already finished are kept and you can still build the workpaper."
)

# A run that was cut off part-way. Streamlit restarts the whole script on
# any click, which silently abandons a run in progress: no message, no
# workpaper, and the finished steps -- already paid for -- vanished with it.
# Each finished step is now saved as it completes, so it can be recovered.
_partial = st.session_state.get("partial_run")
if _partial and _partial.get("multi") and not run_clicked:
    _done_sel = [p for p in _partial["per"] if p["results"]]
    st.warning(
        "**The last run stopped before it finished** -- usually because something on "
        "the page was clicked while it ran.\n\n"
        f"Selections started: {len(_done_sel)} of {_partial['count']}."
    )
    if _done_sel and st.button("Build the workpaper from the selections tested so far"):
        st.session_state["run_output"] = _finish_selections(
            _done_sel, _partial["mode"], _partial["py_name"], _partial["run_dir"], _partial["pop_name"],
            _partial["pop_tab"], _partial["ledger"],
            client=AnthropicFoundry(api_key=api_key, resource=resource) if api_key and resource else None,
            model_name=model,
        )
        st.session_state.pop("partial_run", None)
        st.session_state.pop("run_dir", None)
        shutil.rmtree(_partial["run_dir"], ignore_errors=True)
        st.rerun()
elif _partial and not run_clicked:
    _done = [t for t in _partial["step_ids"] if t in _partial["results"]]
    _missing = [t for t in _partial["step_ids"] if t not in _partial["results"]]
    st.warning(
        "**The last run stopped before it finished** -- usually because something on "
        "the page was clicked while it ran.\n\n"
        f"Finished: {', '.join(_done) or 'none'}  ·  Not run: {', '.join(_missing) or 'none'}"
    )
    if _done and st.button("Build the workpaper from the finished steps"):
        st.session_state["run_output"] = _build_workpaper(
            _partial["spec"], _partial["results"], _partial["py_name"], _partial["run_dir"],
            _partial["manifests"], _partial["pop_name"], _partial["pop_tab"], _partial["ledger"],
            client=AnthropicFoundry(api_key=api_key, resource=resource) if api_key and resource else None,
            model_name=model,
        )
        st.session_state.pop("partial_run", None)
        st.session_state.pop("run_dir", None)
        shutil.rmtree(_partial["run_dir"], ignore_errors=True)
        st.rerun()
if run_clicked:
    _remember({"resource": resource, "model": model})
    errors = []
    if not control_id or not control_objective_ref or not control_objective_text:
        errors.append("Fill in all of the control details.")
    if pop_sample_file is None:
        errors.append("Upload the sample listing.")
    if not test_steps:
        errors.append("Paste the test steps (numbered 1., 2., ...).")
    for s in test_steps:
        if not s["test_step_text"]:
            errors.append(f"Fill in the test step text for test step {s['test_step_id']}.")
        if pop_sample_file is not None and not s["sample_tab"]:
            errors.append(f"Pick a sample tab for test step {s['test_step_id']}.")
    if py_testing_file is None:
        errors.append("Upload a PY testing workpaper.")
    if not cy_support_files:
        errors.append("Upload at least one CY support file.")
    elif per_selection:
        for _i, (_sid, _label) in enumerate(listing_selections, start=1):
            if not selection_files[_i - 1] and not shared_files:
                errors.append(f"Upload CY support for selection {_i} ({_label}), or put it in the shared box.")
    if not api_key or not resource:
        errors.append("Fill in the Foundry API key and resource name in the sidebar.")

    if errors:
        for e in errors:
            st.error(e)
    else:
        # A staging folder that survives the page restarting mid-run, so an
        # interrupted run can still be built into a workpaper. The previous
        # run's folder is removed first; a finished run removes its own.
        shutil.rmtree(st.session_state.pop("run_dir", ""), ignore_errors=True)
        st.session_state.pop("partial_run", None)
        with contextlib.nullcontext(tempfile.mkdtemp(prefix="cy_run_")) as tmp:
            st.session_state["run_dir"] = tmp
            tmp_dir = Path(tmp)
            (tmp_dir / py_testing_file.name).write_bytes(py_testing_file.getvalue())
            selection_names: list[list[str]] = []
            shared_names: list[str] = []
            if per_selection:
                selection_names, shared_names, email_notes = _stage_selection_files(
                    tmp_dir, selection_files, shared_files)
                support_paths = [tmp_dir / n for ns in selection_names for n in ns] + [tmp_dir / n for n in shared_names]
            else:
                for f in cy_support_files:
                    (tmp_dir / f.name).write_bytes(f.getvalue())
                # Each email becomes a PDF plus its readable attachments, so
                # every later step reads it like any other support file.
                support_paths, email_notes = expand_emails([tmp_dir / f.name for f in cy_support_files])
            for note in email_notes:
                st.warning(note)
            pop_sample_path = tmp_dir / pop_sample_file.name
            pop_sample_path.write_bytes(pop_sample_file.getvalue())

            population_size = None
            if population_tab:
                try:
                    population_size = len(read_excel_rows(pop_sample_path, sheet_name=population_tab))
                except Exception as exc:  # noqa: BLE001 -- surfaced inline, run still attempted
                    st.warning(f"Couldn't count rows in population tab {population_tab!r}: {exc}")

            sample_manifests = {}
            build_failed = False
            for s in test_steps:
                try:
                    rows = read_excel_rows(pop_sample_path, sheet_name=s["sample_tab"])
                    pop_desc = (
                        f"Population per '{population_tab}' tab of {pop_sample_file.name}" if population_tab else ""
                    )
                    sample_manifests[s["test_step_id"]] = build_manifest_from_any_columns(
                        rows,
                        test_step_id=s["test_step_id"],
                        population_description=pop_desc,
                        population_size=population_size,
                    )
                except ValueError as exc:
                    st.error(f"Sample tab for {s['test_step_id']}: {exc}")
                    build_failed = True

            if build_failed:
                st.stop()

            spec = {
                "control_id": control_id,
                "control_objective_ref": control_objective_ref,
                "control_objective_text": control_objective_text,
                "py_testing_file": py_testing_file.name,
                "cy_support_files": [p.name for p in support_paths] + [pop_sample_file.name],
                # The listing is CY data the agent may read, not support to
                # copy into the workpaper.
                "sample_listing_file": pop_sample_file.name,
                "test_steps": [{"test_step_id": s["test_step_id"], "test_step_text": s["test_step_text"]} for s in test_steps],
            }
            client = AnthropicFoundry(api_key=api_key, resource=resource)

            if per_selection:
                ledger = TokenLedger(model)
                st.session_state["run_output"] = _run_per_selection(
                    spec, tmp_dir, client, sample_manifests, listing_selections, selection_names, shared_names,
                    output_mode, ledger, py_testing_file.name, pop_sample_file.name, population_tab,
                )
            else:
                # Live progress -- a step can run for a couple of minutes across
                # several tool calls, and iter_control_results only yields once a
                # step is fully done or aborted. Without this there is no
                # visibility (and no cost signal) while the money is being spent.
                progress = st.empty()

                def _show_ocr(source_file: str, page_num: int, ok: bool, tokens: int) -> None:
                    # OCR runs before the tool loop, so its spend sits OUTSIDE
                    # the per-step cap and can't trip it -- showing the running
                    # total is what keeps it from being invisible money.
                    progress.info(
                        f"{'Transcribed' if ok else 'Could not transcribe'} scanned page — "
                        f"{source_file} p.{page_num} · ~{tokens:,} cost-weighted tokens on OCR so far"
                    )

                def _show_progress(step_id: str, turn: int, tokens: int, log: list) -> None:
                    progress.info(
                        f"Running **{step_id}** — turn {turn}/{MAX_TOOL_ITERATIONS}, ~{tokens:,} cost-weighted "
                        f"tokens used so far, {len(log)} tool call(s) made. (Cap: {int(max_total_tokens):,})"
                    )

                ledger = TokenLedger(model)
                all_results = {}
                # Saved BEFORE the first step, and updated as each finishes (the
                # dict is shared, so filling all_results fills this too).
                st.session_state["partial_run"] = {
                    "spec": spec, "results": all_results, "manifests": sample_manifests,
                    "py_name": py_testing_file.name, "pop_name": pop_sample_file.name,
                    "pop_tab": population_tab, "run_dir": tmp, "ledger": ledger,
                    "step_ids": [s["test_step_id"] for s in test_steps],
                }
                for test_step_id, result in iter_control_results(
                    spec,
                    tmp_dir,
                    client,
                    model,
                    sample_manifests=sample_manifests,
                    max_total_tokens=int(max_total_tokens),
                    on_turn=_show_progress,
                    ocr_scanned_pages=ocr_scanned_pages,
                    on_ocr=_show_ocr,
                    max_run_tokens=int(max_run_tokens),
                    ledger=ledger,
                ):
                    progress.empty()
                    # Record the result BEFORE trying to display it, and never
                    # let a display failure escape. This loop sits between a
                    # finished agent run and the workpaper build, so an
                    # exception here throws away work that has already been
                    # paid for -- which is exactly what happened when a field
                    # removed from the schema was still referenced below.
                    all_results[test_step_id] = result
                    if len(all_results) == 1:
                        try:
                            _render_evidence_map(spec.get("evidence_map"))
                        except Exception:  # noqa: BLE001 -- display only
                            pass
                    try:
                        _render_result(test_step_id, result)
                    except Exception as exc:  # noqa: BLE001
                        st.warning(
                            f"Couldn't display {test_step_id} ({exc}). The result is still "
                            f"included in the workpaper below."
                        )

                st.session_state["run_output"] = _build_workpaper(
                    spec, all_results, py_testing_file.name, tmp_dir, sample_manifests,
                    pop_sample_file.name, population_tab, ledger, client=client, model_name=model,
                )
            # Finished normally: nothing to recover, and the staged copies of
            # the evidence are no longer needed on disk.
            st.session_state.pop("partial_run", None)
            shutil.rmtree(st.session_state.pop("run_dir", ""), ignore_errors=True)

        st.success("Done.")
        _render_token_burn(ledger)

# Rendered OUTSIDE the run-click block so results and the download button
# survive Streamlit's script reruns (every widget click is a rerun -- without
# this, clicking Download would blank the whole results view).


def _show_workpaper(_out: dict) -> None:
    """The download and the checks for one workpaper."""
    if _out["wp_bytes"]:
        st.download_button(
            "⬇️ Download CY workpaper (DRAFT)",
            data=_out["wp_bytes"],
            file_name=_out["wp_name"],
            key=f"download_{_out['wp_name']}",
            mime=(
                "application/pdf"
                if _out["wp_name"].endswith(".pdf")
                else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
        )
        # The mirror check: everything in the CY file that differs from the
        # PY beyond the facts. Shown here only -- not written into the workbook.
        _flags = _out.get("mirror_flags") or []
        # Last year's testing left in place is the most dangerous outcome,
        # so it is called out on its own, above everything else.
        _stale = [f for f in _flags if str(f.get("issue", "")).startswith("NOT UPDATED")]
        if _stale:
            st.error(
                f"**{len(_stale)} tab(s) still show LAST year's testing or support:** "
                f"{', '.join(sorted({f['tab'] for f in _stale}))}. They are coloured red in the workbook "
                "and listed at the top of its Summary. Rerun, or replace them by hand, before review."
            )
        if _out.get("wp_mirrored") and "mirror_flags" in _out:
            _high = [f for f in _flags if f["severity"] == "high"]
            if _high:
                st.error(f"**Mirror check: {len(_high)} item(s) need attention before review** "
                         f"({len(_flags)} flag(s) in total).")
            elif _flags:
                st.warning(f"Mirror check: {len(_flags)} item(s) to look at (none high).")
            else:
                st.success("Mirror check: no differences from the prior-year layout and wording beyond the facts.")
            if _flags:
                st.dataframe(
                    [{"Severity": f["severity"].upper(), "Tab": f["tab"], "Item": f["item"],
                      "Issue": f["issue"], "Found by": f["found_by"]} for f in _flags],
                    hide_index=True, use_container_width=True,
                )
        # Does the CY support mirror the PY support? Each PY document against
        # its CY counterpart. Shown here only -- not written into the workbook.
        _support = _out.get("support_check") or []
        if _support:
            _missing = [s for s in _support if s.get("match") == "missing"]
            (st.error if _missing else st.success)(
                f"Support check: {len(_support) - len(_missing)} of {len(_support)} PY document(s) have a CY "
                f"counterpart" + (f"; {len(_missing)} missing" if _missing else "") + ".")
            st.dataframe(
                [{"Match": s.get("match", "").upper(), "Tab": s.get("tab", ""), "PY document": s.get("py_document", ""),
                  "CY counterpart": s.get("cy", "") or "-", "Comment": s.get("comment", "")} for s in _support],
                hide_index=True, use_container_width=True,
            )
        if _out.get("wp_mirrored"):
            st.caption(
                "Built on the prior-year workpaper: same tabs and layout, with this "
                "year's sample, evidence and tickmarks written in, plus a Summary tab "
                "in front. Stamped DRAFT -- review and approve before it goes anywhere."
            )
        elif _out.get("wp_nothing_concluded"):
            # Not a PY problem at all: every test step failed, so there was
            # nothing to lay out in any format. Show the steps' own errors
            # HERE, with what to do -- the first version of this notice
            # blamed the PY file and sent the user to re-upload it.
            _failures = "\n".join(
                f"- **{_tsid}:** {_r.get('error', 'no conclusion returned')}"
                + (f"\n  - What to do: {_FAILURE_HINTS[_r['reason']]}" if _r.get("reason") in _FAILURE_HINTS else "")
                + (f"\n  - What to do: {_hint_for(_r.get('error', ''))}" if _r.get("reason") not in _FAILURE_HINTS and _hint_for(_r.get("error", "")) else "")
                for _tsid, _r in _out["results"].items()
                if "conclusion" not in _r
            )
            st.error(
                "**The test step didn't finish, so there's no result to put in a workpaper.** "
                "Your prior-year file wasn't the problem.\n\n"
                f"{_failures}\n\n"
                "The downloadable file below only records the failure."
            )
        else:
            # Red, on screen, with the reason -- not a caption. This file
            # looks nothing like last year's, and a reviewer who does not
            # know why will take it for a broken build.
            st.error(
                "**This workpaper is NOT in last year's format.** The prior-year file "
                "couldn't be used as the layout, so it was built in the plain standalone "
                "format instead (no prior-year tabs, no tickmark boxes on the exhibits).\n\n"
                f"Why: {_out.get('wp_fallback_reason') or 'see the notes below'}\n\n"
                "Fix: re-run with the original prior-year workpaper (.xlsx)."
            )
        # Everything the finished file cannot show: evidence that was not
        # attached, and tickmarks whose anchor was never found. A legend entry
        # pointing at a box that does not exist sends a reviewer hunting.
        if _out.get("wp_warnings"):
            with st.expander(
                f"⚠️ {len(_out['wp_warnings'])} note(s) about what is NOT in this workpaper",
                expanded=not _out.get("wp_mirrored"),
            ):
                for w in _out["wp_warnings"]:
                    st.markdown(f"- {w}")


_out = st.session_state.get("run_output")
if _out:
    if not run_clicked:  # freshly-run results were already rendered live above
        st.header("Results (last run)")
        if _out.get("results_by_selection"):
            for _title, _res in _out["results_by_selection"]:
                st.header(_title)
                for _tsid, _result in _res.items():
                    _render_result(_tsid, _result)
        else:
            for _tsid, _result in _out["results"].items():
                _render_result(_tsid, _result)
        if _out.get("ledger") is not None:
            _render_token_burn(_out["ledger"])
    for _wp_title, _wp in (_out.get("outputs") or [(None, _out)]):
        if _wp_title:
            st.subheader(f"Workpaper -- {_wp_title}")
        _show_workpaper(_wp)
