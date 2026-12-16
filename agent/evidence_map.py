"""Read last year's testing FIRST: which evidence served which test step.

Before anything is tested, one model call reads the PY workpaper -- every
tab's name and first rows, IA's own text (the test-step narratives,
notes and legends written in text boxes) and where its pictures sit --
together with a listing of what was uploaded this year. It answers:

- per test step: IA's PY narrative, word for word, and the evidence it
  rested on;
- per evidence item: what it is, where it sat in the PY (a tab, or
  pictures on a tab), HOW IA used it (e.g. "the Open PO tab identified POs
  over $1K needing accrual") and its purpose -- testing, or completeness
  and accuracy of a report (IPE, which IA performs, not the agent);
- the CY file (and sheet) that is this year's version of each item;
- uploaded CY files or sheets that are irrelevant, to be ignored.

Everything named is checked against the actual files; what does not exist
is dropped and said. The map then drives both the testing (each step is
told what last year used and where this year's version is) and the
workpaper (only the evidence the testing needs comes in).
"""

from __future__ import annotations

import re
import tempfile
from pathlib import Path
from typing import Any

MAP_SYSTEM = """\
You plan this year's (CY) SOX control testing from last year's (PY) testing
workpaper. Read the PY first: for EACH test step, find what IA wrote for it
(its narrative, word for word) and the evidence it rested on. For each piece
of evidence, say where it sits in the PY (a tab, or pictures on a tab), what
it is, HOW IA used it for the step (what IA looked at or recalculated in it),
and its purpose:
  "testing" -- used to test the step;
  "ipe"     -- used only to establish that a report is complete and accurate
               (e.g. a PDF tied to the Excel report's total). IPE is performed
               by IA, not by the testing agent.
Most tabs of a PY that holds a whole business workbook are NOT evidence for
any step: list only what the testing actually used.

For each step, also list the PROCEDURES IA performed, as a checklist
("procedures") -- what IA DID, read from its narratives, notes, boxes and
tickmarks, not only what it concluded. E.g. "agreed each reconciling item's
amount to the supporting tab that holds it, noting the tab and cell" (the PY
shows a box on each item and "Refer tab 'X', cell Y" beside it); "agreed the
GL balance to the trial balance"; "recalculated the accrual". Say whether IA
did it for EVERY item, a sample, or once, and how the PY records it. This
year's testing performs each one.

For an evidence item on a PY tab, say what that tab's CELLS hold ("py_cells"):
  "report"     -- the document itself: the report or download pasted in as
                  cells, to be replaced by this year's version;
  "ia_testing" -- IA's own work: a selection table, a recalculation, notes,
                  sign-offs (the document itself is pictures, or elsewhere);
  "both"       -- the report's cells AND IA's own columns, tables or notes;
  "none"       -- no cells of substance.
IA's own work is kept and updated for this year; it is never replaced.

Say what each evidence item PROVES for its step, in words that do not depend
on last year's document ("proves"): e.g. "the support agrees to the rec's
balance per support", "the reviewer signed off before the deadline".

Then find this year's evidence for each item in the upload ("cy"), and say how
it matches ("match"):
  "same"       -- this year's version of the SAME document (the same report,
                  form or schedule as last year);
  "equivalent" -- different in form but proving the same thing: e.g. a control
                  covering many accounts tested on a different account this
                  year, whose support has other tabs, files or layouts. Last
                  year's document is then only an EXAMPLE of what proves it:
                  pick whatever in this year's upload proves it -- a PDF, pages,
                  one or several workbook sheets (hidden ones too, if the
                  evidence needs them; a sheet's "uses" list shows which other
                  sheets its formulas draw on), an email.
Use only files and sheets in the CY UPLOAD list. Leave "cy" empty when nothing
this year proves it.
Finally list uploaded CY files or sheets that no test step needs (examples,
templates, unrelated reports) as ignored, with a short reason.

Answer with JSON only:
{"steps": [{"test_step_id": "...", "py_narrative": "...", "py_result": "satisfied|exception|not tested|unclear",
            "evidence": ["E1", "E2"],
            "procedures": [{"what": "...", "scope": "every item|sample|once", "py_shows": "how the PY records it"}]}],
 "evidence": [{"id": "E1", "what": "...", "py_tab": "<PY tab name or null>", "py_pictures": true|false,
               "how_py_used": "...", "purpose": "testing|ipe", "py_cells": "report|ia_testing|both|none",
               "proves": "...", "match": "same|equivalent",
               "cy": [{"file": "...", "sheet": "<sheet name or null>"}], "note": "..."}],
 "ignored_cy": [{"file": "...", "sheet": "<sheet name or null>", "why": "..."}],
 "notes": ["..."]}
"""

_MAX_IA_TEXT = 40_000
PY_CELLS = ("report", "ia_testing", "both", "none")


def py_overview(py_path: Path) -> tuple[str, set[str]]:
    """The PY as the planner reads it, and its tab names."""
    from agent.mirror.inventory import build_inventory
    from agent.ooxml import ooxml_utils as ox

    if not str(py_path).lower().endswith((".xlsx", ".xlsm")):
        from agent.extraction import extract
        from agent.tools import _searchable_text

        text = "\n\n".join(f"[{i.location}] {_searchable_text(i)[:1500]}" for i in extract(py_path))
        return text[:_MAX_IA_TEXT], set()
    with tempfile.TemporaryDirectory() as work:
        ox.extract_template(str(py_path), work)
        inv = build_inventory(work)
    lines, budget = [], _MAX_IA_TEXT
    for t in inv.tabs:
        rows: dict[int, list[tuple[int, str]]] = {}
        for ref, c in t.cells.items():
            m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
            if m and int(m.group(2)) <= 6 and c.text.strip():
                rows.setdefault(int(m.group(2)), []).append((ox.col_letter_to_index(m.group(1)), c.text.strip()[:40]))
        top = " / ".join(" | ".join(v for _c, v in sorted(rows[r])[:12]) for r in sorted(rows))[:600]
        kinds: dict[str, int] = {}
        for i in t.items:
            kinds[i.kind] = kinds.get(i.kind, 0) + 1
        formulas = sum(1 for c in t.cells.values() if c.formula)
        lines.append(f"TAB {t.name!r}: {len(t.cells)} cells ({formulas} formulas); shapes {kinds or 'none'}; "
                     f"first rows: {top or '-'}")
        for i in t.items:
            if i.kind == "text" and i.text.strip() and budget > 0:
                text = " ".join(i.text.split())[:900]
                budget -= len(text)
                lines.append(f"    text box: {text}")
    return "\n".join(lines), {t.name for t in inv.tabs}


_SHEET_REF = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))!")
_EXTERNAL_REF = re.compile(r"\[(\d+)\]")


def workbook_links(path: Path, max_cells: int = 50_000) -> tuple[dict[str, list[str]], list[str]]:
    """({sheet: other sheets its formulas use}, other files its formulas use).
    Facts read from the formulas, for the planner -- nothing is decided here."""
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        names = {w.title for w in wb.worksheets}
        files: list[str] = []
        for i, link in enumerate(getattr(wb, "_external_links", []) or [], start=1):
            target = getattr(getattr(link, "file_link", None), "Target", "") or f"external workbook {i}"
            files.append(Path(str(target).replace("\\", "/")).name or str(target))
        uses: dict[str, list[str]] = {}
        used_files: list[str] = []
        for ws in wb.worksheets:
            seen: list[str] = []
            n = 0
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    n += 1
                    if isinstance(v, str) and v.startswith("="):
                        for m in _EXTERNAL_REF.finditer(v):
                            k = int(m.group(1))
                            f = files[k - 1] if 0 < k <= len(files) else f"external workbook {k}"
                            if f not in used_files:
                                used_files.append(f)
                        for m in _SHEET_REF.finditer(_EXTERNAL_REF.sub("", v)):
                            other = (m.group(1) or "").replace("''", "'") or m.group(2)
                            if other in names and other != ws.title and other not in seen:
                                seen.append(other)
                if n > max_cells:
                    break
            if seen:
                uses[ws.title] = seen
        return uses, used_files
    finally:
        wb.close()


def cy_overview(files: list[str], base_dir: Path) -> tuple[str, dict[str, set[str] | None]]:
    """The CY upload as the planner reads it, and {file: its sheets, or None}.
    Hidden sheets are listed, marked hidden: the plan may need one that a
    visible sheet draws on."""
    lines: list[str] = []
    sheets: dict[str, set[str] | None] = {}
    for name in files:
        path = Path(base_dir) / name
        low = name.lower()
        if low.endswith((".xlsx", ".xlsm")):
            try:
                import openpyxl

                try:
                    uses, linked = workbook_links(path)
                except Exception:  # noqa: BLE001 -- links are a help, not a need
                    uses, linked = {}, []
                wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
                sheets[name] = {w.title for w in wb.worksheets}
                visible = sum(1 for w in wb.worksheets if w.sheet_state == "visible")
                lines.append(f"FILE {name!r} (workbook, {visible} visible sheets"
                             + (f", {len(sheets[name]) - visible} hidden" if len(sheets[name]) > visible else "")
                             + (f"; its formulas use other files: {linked}" if linked else "") + "):")
                for ws in wb.worksheets:
                    top = []
                    for row in ws.iter_rows(min_row=1, max_row=3, max_col=12, values_only=True):
                        vals = [str(v)[:30] for v in row if v not in (None, "")]
                        if vals:
                            top.append(" | ".join(vals))
                    lines.append(f"    sheet {ws.title!r}" + (" (hidden)" if ws.sheet_state != "visible" else "")
                                 + f": {' / '.join(top)[:250] or '-'}"
                                 + (f"; uses {uses[ws.title][:12]}" if ws.title in uses else ""))
                wb.close()
            except Exception as exc:  # noqa: BLE001
                sheets[name] = set()
                lines.append(f"FILE {name!r}: could not be read ({exc})")
        elif low.endswith(".pdf"):
            sheets[name] = None
            try:
                import pdfplumber

                with pdfplumber.open(path) as pdf:
                    first = " ".join((pdf.pages[0].extract_text() or "").split())[:300] if pdf.pages else ""
                    lines.append(f"FILE {name!r} (PDF, {len(pdf.pages)} page(s)): {first or '[no text: scanned]'}")
            except Exception as exc:  # noqa: BLE001
                lines.append(f"FILE {name!r}: could not be read ({exc})")
        else:
            sheets[name] = None
            lines.append(f"FILE {name!r}")
    return "\n".join(lines), sheets


def build_evidence_map(client: Any, model: str, spec: dict, base_dir: Path, *, ledger: Any = None) -> dict:
    """The verified map, as a plain dict (it travels with the run's spec).
    {"failed": reason} when it could not be made; the run then goes on as
    before, without it."""
    from agent.mirror.rewrite import RETRY_MAX_TOKENS, call_model

    base_dir = Path(base_dir)
    py_text, py_tabs = py_overview(base_dir / spec["py_testing_file"])
    listing = {spec.get("sample_listing_file"), spec.get("sample_list_file")} - {None}
    cy_files = [f for f in spec.get("cy_support_files", []) if f not in listing]
    cy_text, cy_sheets = cy_overview(cy_files, base_dir)
    steps = "\n".join(f"- {s['test_step_id']}: {s['test_step_text']}" for s in spec.get("test_steps", []))
    prompt = (f"CONTROL: {spec.get('control_id', '')} -- {spec.get('control_objective_text', '')}\n\n"
              f"TEST STEPS (this year):\n{steps}\n\nPY WORKPAPER:\n{py_text}\n\nCY UPLOAD:\n{cy_text}")
    raw, err = call_model(client, model, prompt, ledger=ledger, label="evidence map",
                          system=MAP_SYSTEM, max_tokens=16_000, group="Evidence map")
    if err:
        # Cut off or unreadable: once more with twice the room. A PY with
        # many steps and evidence items runs long -- and without the plan
        # every step is tested blind to what last year used.
        first = err
        raw, err = call_model(client, model, prompt, ledger=ledger, label="evidence map (retry)",
                              system=MAP_SYSTEM, max_tokens=RETRY_MAX_TOKENS, group="Evidence map")
        if err:
            return {"failed": f"{first}; retried: {err}"}
    out = verify_map(raw, {s["test_step_id"] for s in spec.get("test_steps", [])}, py_tabs, cy_sheets)
    out["external_links"] = missing_links(out, base_dir, set(spec.get("cy_support_files", [])))
    return out


def missing_links(evidence_map: dict, base_dir: Path, uploaded: set[str]) -> list[dict]:
    """Other workbooks that this year's evidence draws on through its
    formulas and that were not uploaded: [{"file", "links"}]. Its figures
    then rest on values saved in the workbook, which nobody can trace."""
    up = {Path(u).name.lower() for u in uploaded}
    out = []
    for file in sorted({c["file"] for e in evidence_map.get("evidence", []) for c in e.get("cy", [])}):
        if not file.lower().endswith((".xlsx", ".xlsm")):
            continue
        try:
            _uses, linked = workbook_links(Path(base_dir) / file)
        except Exception:  # noqa: BLE001
            continue
        gone = [f for f in linked if Path(f).name.lower() not in up]
        if gone:
            out.append({"file": file, "links": gone})
    return out


def verify_map(raw: dict, step_ids: set[str], py_tabs: set[str], cy_sheets: dict[str, set[str] | None]) -> dict:
    """Keep only what exists. Every dropped reference is a note."""
    notes: list[str] = [str(n) for n in raw.get("notes", []) or []][:10]

    def cy_ok(entry: dict) -> dict | None:
        file, sheet = str(entry.get("file", "")), entry.get("sheet")
        if file not in cy_sheets:
            notes.append(f"named CY file {file!r} is not in the upload; dropped")
            return None
        if sheet in (None, "", "null"):
            return {"file": file, "sheet": None}
        if cy_sheets[file] is not None and str(sheet) not in cy_sheets[file]:
            notes.append(f"named sheet {sheet!r} is not in {file}; dropped")
            return None
        return {"file": file, "sheet": str(sheet)}

    evidence = []
    for e in raw.get("evidence", []) or []:
        if not isinstance(e, dict) or not str(e.get("id", "")).strip():
            continue
        tab = e.get("py_tab")
        if tab not in (None, "", "null") and py_tabs and str(tab) not in py_tabs:
            notes.append(f"evidence {e.get('id')}: PY tab {tab!r} does not exist; its tab dropped")
            tab = None
        evidence.append({
            "id": str(e["id"]), "what": str(e.get("what", "")), "py_tab": str(tab) if tab not in (None, "", "null") else None,
            "py_pictures": bool(e.get("py_pictures")), "how_py_used": str(e.get("how_py_used", "")),
            "purpose": "ipe" if str(e.get("purpose", "")).lower() == "ipe" else "testing",
            "py_cells": str(e.get("py_cells", "")).lower() if str(e.get("py_cells", "")).lower() in PY_CELLS else "",
            "proves": str(e.get("proves", "")),
            # Unsaid or unclear is "same": the behaviour every control had before.
            "match": "equivalent" if str(e.get("match", "")).lower() == "equivalent" else "same",
            "cy": [c for c in (cy_ok(x) for x in e.get("cy", []) or [] if isinstance(x, dict)) if c],
            "note": str(e.get("note", "")),
        })
    ids = {e["id"] for e in evidence}
    steps = []
    for s in raw.get("steps", []) or []:
        if not isinstance(s, dict) or str(s.get("test_step_id")) not in step_ids:
            continue
        procs = [p for p in (s.get("procedures") or []) if isinstance(p, dict) and str(p.get("what", "")).strip()]
        steps.append({"test_step_id": str(s["test_step_id"]), "py_narrative": str(s.get("py_narrative", "")),
                      "py_result": str(s.get("py_result", "")),
                      "evidence": [str(x) for x in s.get("evidence", []) or [] if str(x) in ids],
                      "procedures": [{"id": f"P{k}", "what": str(p["what"])[:400],
                                      "scope": str(p.get("scope", ""))[:40], "py_shows": str(p.get("py_shows", ""))[:300]}
                                     for k, p in enumerate(procs[:12], start=1)]})
    ignored = []
    for i in raw.get("ignored_cy", []) or []:
        if isinstance(i, dict) and (c := cy_ok(i)):
            ignored.append({**c, "why": str(i.get("why", ""))})
    # A file the plan both uses and ignores is used.
    used = {(c["file"], c["sheet"]) for e in evidence for c in e["cy"]}
    used_files = {f for f, _s in used}
    ignored = [i for i in ignored if (i["file"], i["sheet"]) not in used and
               not (i["sheet"] is None and i["file"] in used_files)]
    return {"steps": steps, "evidence": evidence, "ignored_cy": ignored, "notes": notes}


def procedures_for_step(evidence_map: dict, test_step_id: str) -> list[dict]:
    step = next((s for s in evidence_map.get("steps", []) if s["test_step_id"] == test_step_id), None)
    return list(step.get("procedures", [])) if step else []


def plan_for_step(evidence_map: dict, test_step_id: str) -> str:
    """What the testing agent is told for one step."""
    step = next((s for s in evidence_map.get("steps", []) if s["test_step_id"] == test_step_id), None)
    if step is None:
        return ""
    by_id = {e["id"]: e for e in evidence_map.get("evidence", [])}
    lines = []
    if step.get("procedures"):
        lines.append("Last year's PROCEDURES for this step -- perform each one this year and report it in "
                     "py_procedures:")
        for p in step["procedures"]:
            lines.append(f"  {p['id']}: {p['what']}" + (f" [{p['scope']}]" if p.get("scope") else "")
                         + (f" (the PY shows it as: {p['py_shows']})" if p.get("py_shows") else ""))
        lines.append("Evidence:")
    for eid in step["evidence"]:
        e = by_id[eid]
        where = e["py_tab"] and f"PY tab {e['py_tab']!r}" or ("pictures in the PY" if e["py_pictures"] else "the PY")
        cy = "; ".join(f"{c['file']}" + (f" / sheet {c['sheet']!r}" if c["sheet"] else "") for c in e["cy"]) \
            or "NOT FOUND in this year's upload"
        if e.get("match") == "equivalent":
            lines.append(f"- To be proven: {e.get('proves') or e['what']}. Last year's example: {e['what']} ({where}); "
                         f"IA used it: {e['how_py_used']}. This year's evidence differs in form -- an example is not "
                         "a list of tabs to find; use what this year's support has. "
                         + ("Purpose: completeness and accuracy of a report (IPE) -- performed by IA, NOT tested by "
                            "you. " if e["purpose"] == "ipe" else "")
                         + f"This year's evidence: {cy}.")
            continue
        lines.append(f"- {e['what']} ({where}). Last year IA used it: {e['how_py_used']}. "
                     + ("Purpose: completeness and accuracy of a report (IPE) -- performed by IA, NOT tested by you. "
                        if e["purpose"] == "ipe" else "")
                     + f"This year's version: {cy}.")
    return "\n".join(lines)


def hidden_needed(evidence_map: dict) -> dict[str, set[str]]:
    """{file: sheets the plan named}: a hidden sheet among them is read as
    evidence, because this year's evidence needs it."""
    out: dict[str, set[str]] = {}
    for e in evidence_map.get("evidence", []):
        for c in e.get("cy", []):
            if c.get("sheet"):
                out.setdefault(c["file"], set()).add(c["sheet"])
    return out


def ignored_for_file(evidence_map: dict, file: str) -> tuple[bool, set[str]]:
    """(whole file ignored, sheets of it ignored)."""
    whole, sheets = False, set()
    for i in evidence_map.get("ignored_cy", []):
        if i["file"] == file:
            if i["sheet"] is None:
                whole = True
            else:
                sheets.add(i["sheet"])
    return whole, sheets


__all__ = ["MAP_SYSTEM", "build_evidence_map", "verify_map", "plan_for_step", "ignored_for_file",
           "py_overview", "cy_overview", "workbook_links", "missing_links", "hidden_needed", "procedures_for_step"]
