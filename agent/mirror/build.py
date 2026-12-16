"""Build a CY workpaper by editing a copy of the PY. See agent/mirror/__init__.py.

Order of work:
  1. read the PY's organisation (structure.py -- the model, checked by code)
  2. lay out the CY tabs the same way: each CY selection gets the same group
     of tabs a PY selection had, named in the PY's convention
  3. write each selection's record under the PY's headings
  4. per tab, the model decides every element (rewrite.py); code applies it
  5. population written back if supplied; PY evidence tabs flagged
  6. checks: structure, leftovers across the whole workbook, placement,
     support; then a model pass -- on the Mirror Check and Support Check tabs
"""

from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

from agent.mirror import verify
from agent.mirror.apply import (
    ApplyReport, apply_tab, recalc_on_open, rewrite_texts, set_cells,
)
from agent.mirror.excel_support import copy_sheet, forget_books, replace_cells, tab_name as support_tab_name
from agent.mirror.facts import selection_facts
from agent.mirror.formula_values import FormulaValues, store_results
from agent.mirror.inventory import Inventory, TabInventory, build_inventory
from agent.mirror.rewrite import (
    RELOCATE_SYSTEM, RETRY_MAX_TOKENS, TEXT_CHECK_SYSTEM, Exhibit, SelectionFacts, call_model, tab_prompt,
    text_check_prompt, validate, validate_text_check,
)
from agent.mirror.structure import Structure, read_structure
from agent.ooxml import imaging
from agent.ooxml import ooxml_utils as ox
from agent.ooxml.layout import Slot, _Grid, _row_heights
from agent.ooxml.sample_grid import _match, plan_grid
from agent.ooxml.summary_sheet import DRAFT_BANNER, GENERATED_HEADINGS, SummaryRow, add_summary_sheet, add_table_sheet

MIRROR_CHECK_COLUMNS = [("A", "Severity", 10), ("B", "Tab", 16), ("C", "Item", 18),
                        ("D", "Issue", 90), ("E", "Found by", 14)]
SUPPORT_CHECK_COLUMNS = [("A", "Match", 10), ("B", "Tab", 14), ("C", "PY document", 50),
                         ("D", "CY counterpart", 40), ("E", "Comment", 60)]
_CHECK_HEADINGS = tuple(t for _c, t, _w in MIRROR_CHECK_COLUMNS[:4])
_SUPPORT_HEADINGS = tuple(t for _c, t, _w in SUPPORT_CHECK_COLUMNS[:4])


@dataclass
class MirrorOutcome:
    path: Path
    flags: list[verify.CheckFlag] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    tab_names: dict[str, str] = field(default_factory=dict)  # sample_id -> first CY tab
    support: list[dict] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Tabs
# ---------------------------------------------------------------------------


def _drop_hidden_tabs(work_dir: str, notes: list[str]) -> list[str]:
    """Hidden PY tabs are left out of the CY workpaper -- unless a visible
    tab's formula uses one, which would break without it: that one stays,
    still hidden and untouched, and is returned to be listed."""
    hidden = ox.hidden_sheets(work_dir)
    if not hidden:
        return []
    sheets = ox.resolve_sheets(work_dir)
    formulas = ""
    for name, num in sheets.items():
        if name not in hidden:
            with open(os.path.join(work_dir, "xl", "worksheets", f"sheet{num}.xml"), encoding="utf-8") as fh:
                formulas += " ".join(re.findall(r"<f\b[^>]*>([^<]*)</f>", fh.read()))
    kept = []
    for name in sorted(hidden):
        quoted = "'" + escape(name).replace("'", "''") + "'!"
        plain = escape(name) + "!"
        if quoted in formulas or re.search(rf"(?<![\w.']){re.escape(plain)}", formulas):
            kept.append(name)
        else:
            ox.delete_sheet(work_dir, name)
    left_out = sorted(hidden - set(kept))
    if left_out:
        notes.append(f"{len(left_out)} hidden PY tab(s) left out: {left_out}")
    if kept:
        notes.append(f"hidden PY tab(s) kept because a visible formula uses them: {kept}")
    return kept


def _remove_generated_tabs(work_dir: str) -> None:
    """A previous run's Summary / Follow Up / Mirror Check / Support Check, by headings."""
    for name, num in list(ox.resolve_sheets(work_dir).items()):
        rows = ox.first_rows_text(work_dir, num, rows=2)
        if any(tuple(r[:3]) == GENERATED_HEADINGS
               or tuple(r[:4]) in (_CHECK_HEADINGS, _SUPPORT_HEADINGS, FOLLOW_UP_HEADINGS)
               for r in rows):
            ox.delete_sheet(work_dir, name)


def _derived_names(group: list[str], py_index: int, cy_index: int, taken: set[str]) -> list[str]:
    """Names for a CY selection's tabs when the model gave none: the PY
    names with the PY selection's number swapped for the CY one where the
    number appears, else the PY name with the CY number appended."""
    out = []
    for name in group:
        new = re.sub(rf"(?<!\d){py_index + 1}(?!\d)", str(cy_index + 1), name, count=1)
        if new == name and cy_index != py_index:
            new = f"{name} ({cy_index + 1})"
        base, k = new[:31], 2
        while base.lower() in taken:
            base, k = f"{new[:28]} {k}", k + 1
        taken.add(base.lower())
        out.append(base)
    return out


def _arrange(work_dir: str, inv: Inventory, structure: Structure, n: int, notes: list[str]) -> list[list[tuple[str, str]]]:
    """Lay out CY selection tabs the way the PY laid out its selections.

    Returns, per CY selection, [(CY tab name, PY tab it was made from)].
    CY selection i is made from PY selection i's tabs, or the first PY
    selection's for selections beyond the PY's count. PY selection groups
    beyond the CY count are last year's items and are removed.
    """
    groups = structure.groups
    if not groups:
        return [[] for _ in range(n)]
    taken = {t.name.lower() for t in inv.tabs if not any(t.name in g for g in groups)}
    names: list[list[str]] = []
    for i in range(n):
        template = groups[min(i, len(groups) - 1)]
        want = structure.cy_names[i] if i < len(structure.cy_names) and structure.cy_names[i] else []
        if not want or any(w.lower() in taken for w in want):
            want = _derived_names(template, min(i, len(groups) - 1), i, taken)
            if structure.from_model:
                notes.append(f"CY tab names for selection {i + 1} were derived from the PY names: {want}")
        else:
            taken |= {w.lower() for w in want}
        names.append(want)

    # Copies first, from the pristine PY tabs, under temporary names.
    sheets = ox.resolve_sheets(work_dir)
    after = groups[-1][-1]
    temp: list[list[str]] = []
    for i in range(n):
        if i < len(groups):
            temp.append(list(groups[i]))
            continue
        made = []
        for j, py_tab in enumerate(groups[0]):
            t = f"__cy_{i}_{j}"
            ox.clone_sheet(work_dir, sheets[py_tab], t, after=after, keep_drawing=True)
            made.append(t)
            after = t
        temp.append(made)
    for g in groups[n:]:
        for t in g:
            ox.delete_sheet(work_dir, t)
    # Two-step rename so "2" -> "1" style swaps can never collide.
    sheets = ox.resolve_sheets(work_dir)
    k = 0
    for g in temp:
        for t in g:
            ox.rename_sheet(work_dir, sheets[t], f"__rename_{k}")
            k += 1
    sheets = ox.resolve_sheets(work_dir)
    k = 0
    out = []
    for i, g in enumerate(names):
        template = groups[min(i, len(groups) - 1)]
        pairs = []
        for j, final in enumerate(g):
            ox.rename_sheet(work_dir, sheets[f"__rename_{k}"], final)
            pairs.append((final, template[j]))
            k += 1
        out.append(pairs)
    return out


# ---------------------------------------------------------------------------
# What the PY elements sit on / showed (read from the PY itself)
# ---------------------------------------------------------------------------

_OCR_CACHE: dict[str, tuple[Any, list]] = {}


def _ocr(path: str):
    if path not in _OCR_CACHE:
        try:
            from PIL import Image

            im = Image.open(path).convert("RGB")
            _OCR_CACHE[path] = (im, imaging.ocr_words(im))
        except Exception:  # noqa: BLE001 -- emf/wmf and the like: no text, still a slot
            _OCR_CACHE[path] = (None, [])
    return _OCR_CACHE[path]


def _grid(work_dir: str, tab: TabInventory) -> _Grid:
    path = os.path.join(work_dir, "xl", "worksheets", f"sheet{tab.sheet_num}.xml")
    with open(path, encoding="utf-8") as fh:
        default_h, custom_h = _row_heights(fh.read())
    return _Grid(ox.parse_column_widths(path), default_h, custom_h)


def _py_reading(tab: TabInventory, grid: _Grid) -> tuple[dict[str, str], dict[str, str], str]:
    """(what each PY picture showed, what each other element sits on, all
    PY evidence text on this tab)."""
    pictures = tab.by_kind("picture")
    pic_notes: dict[str, str] = {}
    evidence: list[str] = []
    for p in pictures:
        _im, words = _ocr(p.image_path) if p.image_path else (None, [])
        text = " ".join(w.text for w in sorted(words, key=lambda w: (w.top, w.left)))
        pic_notes[p.id] = text[:300] or "(no readable text)"
        evidence.append(text)
    marks: dict[str, str] = {}
    for item in tab.items:
        if item.kind in ("picture", "frame", "group", "object"):
            continue
        host = next((p for p in pictures if p.box.x <= item.box.x + item.box.cx / 2 <= p.box.right
                     and p.box.y <= item.box.y + item.box.cy / 2 <= p.box.bottom), None)
        if host is not None:
            im, words = _ocr(host.image_path) if host.image_path else (None, [])
            if im is None:
                continue
            sx, sy = im.width / max(1, host.box.cx), im.height / max(1, host.box.cy)
            x0, y0 = (item.box.x - host.box.x) * sx, (item.box.y - host.box.y) * sy
            x1, y1 = (item.box.right - host.box.x) * sx, (item.box.bottom - host.box.y) * sy
            inside = [w.text for w in words if x0 <= w.left + w.width / 2 <= x1 and y0 <= w.top + w.height / 2 <= y1]
            if inside:
                marks[item.id] = f"{' '.join(inside)[:80]!r} on PY picture {host.id}"
            continue
        # On the cell grid: the cells under it.
        c0, c1 = grid.cell_at(item.box.x, item.box.y), grid.cell_at(item.box.right - 1, item.box.bottom - 1)
        m0, m1 = re.fullmatch(r"([A-Z]+)(\d+)", c0), re.fullmatch(r"([A-Z]+)(\d+)", c1)
        under = []
        for r in range(int(m0.group(2)), min(int(m1.group(2)), int(m0.group(2)) + 3) + 1):
            for ci in range(ox.col_letter_to_index(m0.group(1)), min(ox.col_letter_to_index(m1.group(1)), ox.col_letter_to_index(m0.group(1)) + 6) + 1):
                cell = tab.cells.get(f"{ox.col_index_to_letter(ci)}{r}")
                if cell is not None and cell.text.strip():
                    under.append(f"{cell.ref}={cell.text.strip()[:30]}")
        if under and item.kind != "text":
            marks[item.id] = "cells " + ", ".join(under[:6])
    return pic_notes, marks, " ".join(evidence)


# ---------------------------------------------------------------------------
# Data rows
# ---------------------------------------------------------------------------


def _cells_for_grid(tab: TabInventory, only_row: int | None = None) -> dict[str, tuple]:
    return {ref: (c.style, c.text, c.formula) for ref, c in tab.cells.items()
            if only_row is None or re.fullmatch(rf"[A-Z]+{only_row}", ref)}


def _listing(facts: SelectionFacts) -> dict[str, str]:
    return {ox.col_index_to_letter(i + 1): k for i, k in enumerate(facts.data_row)}


def _write_record(work: str, tab: TabInventory, f: SelectionFacts, rows: tuple[int, list[int]] | None,
                  sst, flags: list, notes: list) -> tuple[int, int, dict[str, str]]:
    """The selection's record under the PY's headings. Returns (header row,
    data row, {column: heading})."""
    listing = _listing(f)
    if not listing:
        return (rows[0], rows[1][0] if rows and rows[1] else rows[0] + 1, {}) if rows else (1, 2, {})
    header_row = rows[0] if rows and rows[0] else None
    plan = plan_grid(_cells_for_grid(tab, header_row), listing) if header_row else plan_grid(_cells_for_grid(tab), listing)
    if header_row and plan.header_row != header_row:
        plan.header_row, plan.data_row = header_row, header_row + 1
    data_rows = rows[1] if rows and rows[1] else [plan.data_row]
    header = {re.sub(r"\d+", "", ref): c.text for ref, c in tab.cells.items()
              if re.fullmatch(rf"[A-Z]+{plan.header_row}", ref)}
    if plan.headings_to_write and len(plan.headings_to_write) == len(listing):
        flags.append(verify.CheckFlag(
            "high", tab.name, "data row",
            "this year's sample listing has none of the PY tab's column headings, so the selection's "
            "record was not written -- check the listing is the same report as last year", "structure"))
        return plan.header_row, data_rows[0], header
    sheet_path = os.path.join(work, "xl", "worksheets", f"sheet{tab.sheet_num}.xml")
    values: dict[str, Any] = {}
    for r in data_rows:  # last year's record(s) out
        for ref in [x for x in tab.cells if re.fullmatch(rf"[A-Z]+{r}", x)]:
            values[ref] = None
    for letter, heading in listing.items():
        values[f"{plan.column_for[letter]}{data_rows[0]}"] = f.data_row.get(heading)
    for col, heading in plan.headings_to_write.items():
        values[f"{col}{plan.header_row}"] = heading
    set_cells(sheet_path, values, sst, {})
    if len(data_rows) > 1:
        notes.append(f"[{tab.name}] the PY selection had {len(data_rows)} record rows; CY's one record is on "
                     f"row {data_rows[0]} and the others were cleared")
    notes += [f"[{tab.name}] {n}" for n in plan.notes]
    return plan.header_row, data_rows[0], header


def _write_rows(work: str, tab: TabInventory, header_row: int, first: int, last: int,
                records: list[dict], sst, notes: list) -> bool:
    """Replace a block of PY rows (a selection table, a population) with CY
    records under the PY's headings. Rows outside the block are untouched."""
    if not records:
        return False
    listing = {ox.col_index_to_letter(i + 1): k for i, k in enumerate(records[0])}
    plan = plan_grid(_cells_for_grid(tab, header_row) if header_row else _cells_for_grid(tab), listing)
    if plan.headings_to_write and len(plan.headings_to_write) == len(listing):
        notes.append(f"[{tab.name}] none of this year's columns match the PY headings; left for review")
        return False
    header_row = header_row or plan.header_row
    if not first:
        used = sorted({int(re.sub(r"[A-Z]+", "", r)) for r in tab.cells if int(re.sub(r"[A-Z]+", "", r)) > header_row})
        first = header_row + 1
        last = first - 1
        for r in used:  # the contiguous block under the headings
            if r == last + 1:
                last = r
            else:
                break
    sheet_path = os.path.join(work, "xl", "worksheets", f"sheet{tab.sheet_num}.xml")
    values: dict[str, Any] = {}
    for r in range(first, last + 1):
        for ref in [x for x in tab.cells if re.fullmatch(rf"[A-Z]+{r}", x)]:
            values[ref] = None
    for i, rec in enumerate(records):
        for letter, heading in listing.items():
            col = plan.column_for.get(letter)
            if col:
                values[f"{col}{first + i}"] = rec.get(heading)
    set_cells(sheet_path, values, sst, {})
    if first + len(records) - 1 > last:
        notes.append(f"[{tab.name}] CY has more rows than the PY block ({len(records)} vs {last - first + 1}); "
                     "they continue below it")
    return True


# ---------------------------------------------------------------------------


FOLLOW_UP_COLUMNS = [("A", "#", 6), ("B", "Test step", 12), ("C", "Type", 20), ("D", "Item", 50),
                     ("E", "Detail / action", 90)]
FOLLOW_UP_HEADINGS = tuple(t for _c, t, _w in FOLLOW_UP_COLUMNS[:4])


def follow_up_rows(results: dict, emap: dict, missing: list, stale: dict, flags: list,
                   hidden_kept: list[str] = ()) -> list[list[str]]:
    """Everything a reviewer has to chase, in one list: support last year's
    testing used that was not uploaded, support the agent asked for,
    exceptions, tabs still showing last year's content, formulas that could
    not be verified, and uploads judged irrelevant."""
    rows: list[list[str]] = []
    step_of = {eid: s["test_step_id"] for s in emap.get("steps", []) for eid in s.get("evidence", [])}
    for tab, e in missing:
        rows.append([step_of.get(e.get("id"), "-"), "Missing support", f"{e.get('what', '')} (tab {tab})",
                     "Not in this year's upload. Last year IA used it: " + (e.get("how_py_used") or "-")])
    seen = {(tab) for tab, _e in missing}
    for e in emap.get("evidence", []):
        if not e.get("cy") and e.get("match") == "equivalent":
            # Listed by what it proves: last year's document was an example.
            rows.append([step_of.get(e.get("id"), "-"), "Not shown this year", e.get("proves") or e.get("what", ""),
                         "Nothing in this year's upload shows it (last year: " + (e.get("what") or "-")
                         + "). Obtain support that does."])
        elif not e.get("cy") and e.get("py_tab") not in seen:
            rows.append([step_of.get(e.get("id"), "-"), "Missing support", e.get("what", ""),
                         "Not in this year's upload. Last year IA used it: " + (e.get("how_py_used") or "-")])
    for x in emap.get("external_links", []) or []:
        rows.append(["-", "Linked file not provided", x["file"],
                     f"Its formulas use {x['links']}, which were not uploaded: those figures are the values saved "
                     "in the workbook and cannot be traced. Obtain the linked file(s) or confirm the figures."])
    for step, r in results.items():
        c = r.get("conclusion")
        if c is None:
            rows.append([step, "Not concluded", r.get("error", "the step did not finish")[:200], "Rerun the step"])
            continue
        rows += [[step, "Support request", x, ""] for x in c.additional_support_requests]
        rows += [[step, "Exception", x, ""] for x in c.exceptions]
    for tab, reasons in stale.items():
        rows.append(["-", "Not updated", f"tab {tab}", "; ".join(reasons)])
    for fl in flags:
        if fl.found_by == "formulas":
            rows.append(["-", "Formula", f"{fl.tab}!{fl.item}", fl.issue])
        elif fl.found_by == "tickmark":
            rows.append(["-", "Tickmark not placed", f"tab {fl.tab}: {fl.item}", fl.issue])
    for name in hidden_kept:
        rows.append(["-", "Hidden tab kept", f"tab {name}", "A formula on a visible tab uses it, so it was kept "
                     "(still hidden, last year's content). Check it, or replace it with this year's."])
    for i in emap.get("ignored_cy", []):
        rows.append(["-", "Ignored upload", i["file"] + (f" / {i['sheet']}" if i.get("sheet") else ""),
                     i.get("why", "") or "no test step needed it"])
    if not rows:
        return [["", "-", "No follow-up items.", ""]]
    return [[str(n), *r] for n, r in enumerate(rows, start=1)]


def _tie_figures(support_dir: Path, sheet: tuple[str, str], pdfs: list[str]) -> str:
    """The figures for tying a report to its PDF, computed by code: each
    numeric column's total and the report's last row (where a total row
    usually sits) on the Excel side; the end of the PDF's last page (where
    its grand total sits) on the other. "" when there is no PDF to tie to."""
    if not pdfs:
        return ""
    from agent.extraction import extract_excel
    from agent.schemas import QueryTableInput
    from agent.tools import ToolContext, query_table, table_parts

    lines: list[str] = []
    try:
        items = [i for i in extract_excel(support_dir / sheet[0]) if i.source_type == "excel_table"
                 and (table_parts(i) or ("",))[0] == sheet[1]]
        if items:
            ctx = ToolContext(evidence_items=items, base_dir=support_dir)
            whole = query_table(QueryTableInput(table=items[0].evidence_id, limit=1, offset=10**9), ctx)
            numeric = [c for c in whole.columns
                       if query_table(QueryTableInput(table=items[0].evidence_id, total=[c], limit=1), ctx).totals.get(c)]
            sums = query_table(QueryTableInput(table=items[0].evidence_id, total=numeric, limit=1), ctx).totals
            last = query_table(QueryTableInput(table=items[0].evidence_id, offset=max(whole.rows_matched - 1, 0),
                                               limit=1), ctx).rows
            lines.append(f"Excel {sheet[0]} / {sheet[1]}: {whole.rows_matched} rows; column totals "
                         + "; ".join(f"{k} = {v:,.2f}" for k, v in sums.items()))
            if last:
                lines.append("  its last row: " + " | ".join(f"{k}={v}" for k, v in last[0].items()
                                                              if k not in ("row", "evidence_id") and v)[:400])
    except Exception:  # noqa: BLE001 -- no figures rather than wrong ones
        pass
    for pdf in pdfs:
        try:
            import pdfplumber

            with pdfplumber.open(support_dir / pdf) as doc:
                tail = " ".join((doc.pages[-1].extract_text() or "").split())[-500:] if doc.pages else ""
                lines.append(f"PDF {pdf}: {len(doc.pages)} page(s); its last page ends: {tail or '[no text]'}")
        except Exception:  # noqa: BLE001
            continue
    return "\n".join(lines)


def _data_lines(tab: TabInventory, limit: int = 150) -> list[str]:
    """This year's data on a support tab, row by row, for placing marks."""
    by_row: dict[int, list[tuple[int, str]]] = {}
    for ref, c in tab.cells.items():
        m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
        if m and c.text.strip():
            by_row.setdefault(int(m.group(2)), []).append((ox.col_letter_to_index(m.group(1)), f"{ref}={c.text.strip()[:40]!r}"))
    lines, shown = [], 0
    for r in sorted(by_row):
        if shown >= limit:
            lines.append(f"... more rows not shown ({len(by_row) - len(lines)} rows)")
            break
        lines.append(f"row {r}: " + " | ".join(t for _c, t in sorted(by_row[r])))
        shown += len(by_row[r])
    return lines


def formula_refs(formula: str) -> list[tuple[str, str]]:
    """(tab, cell or range) for every reference a formula makes to another
    tab. [] for a formula that cannot be read."""
    from openpyxl.formula.tokenizer import Token, Tokenizer

    if not formula.startswith("="):
        return []
    try:
        tokens = Tokenizer(formula).items
    except Exception:  # noqa: BLE001
        return []
    out = []
    for t in tokens:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE and "!" in t.value:
            sheet, cell = t.value.rsplit("!", 1)
            out.append((sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet, cell.replace("$", "")))
    return out


def _is_number(text: str) -> bool:
    t = text.strip().replace(",", "").replace("$", "").strip("()%").rstrip("-")
    return bool(re.fullmatch(r"-?\d+(?:\.\d+)?(?:[eE]-?\d+)?", t))


def _range_cells(cell: str, limit: int = 5000) -> list[str] | None:
    """The cell refs of "B2:D9" (None for whole columns/rows or a huge range)."""
    m = re.fullmatch(r"([A-Z]{1,3})(\d+):([A-Z]{1,3})(\d+)", cell)
    if not m:
        return None
    c0, c1 = sorted((ox.col_letter_to_index(m.group(1)), ox.col_letter_to_index(m.group(3))))
    r0, r1 = sorted((int(m.group(2)), int(m.group(4))))
    if (c1 - c0 + 1) * (r1 - r0 + 1) > limit:
        return None
    return [f"{ox.col_index_to_letter(c)}{r}" for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)]


_ARITHMETIC = re.compile(r"[-+*/^]|\b(?:SUM|AVERAGE|PRODUCT|ROUND|ABS|MIN|MAX)\(", re.I)


def _check_formulas(formulas: list[tuple[str, str, str]], inv: Inventory, results=None,
                    py_tabs: dict[str, TabInventory] | None = None) -> list[verify.CheckFlag]:
    """Formulas that read another tab: every tab they name must exist, and
    what they read must be there -- a cell holding something (a number,
    where the formula adds or divides), a range not wholly empty. When this
    year's report is laid out differently, IA's recalculation reads a blank
    or a label and shows 0 or #DIV/0!; this finds it before the reviewer."""
    tabs = {t.name: t for t in inv.tabs}
    out = []
    unknown: dict[str, list[str]] = {}
    for tab, ref, formula in formulas:
        problems = []
        # What it calculates to with this year's data (FormulaValues), when known.
        r = results.result(tab, ref) if results is not None else None
        if r is not None and r.kind == "error":
            problems.append(f"it calculates to {r.value} with this year's data")
        elif r is not None and r.kind == "unknown":
            unknown.setdefault(tab, []).append(f"{ref} ({r.why})")
        elif r is not None and isinstance(r.value, (int, float)) and not isinstance(r.value, bool) and r.value == 0:
            py = (py_tabs or {}).get(tab)
            was = py.cells.get(ref).text.strip() if py is not None and py.cells.get(ref) else ""
            if was and _is_number(was) and float(re.sub(r"[^\d.\-]", "", was) or 0) != 0:
                problems.append(f"it calculates to 0 this year (last year {was}) -- it may read the wrong cells")
        if "#REF!" in formula.upper():
            problems.append("it refers to a cell that no longer exists (#REF!)")
        if not formula_refs(formula) and "!" in formula and formula.startswith("="):
            try:
                from openpyxl.formula.tokenizer import Tokenizer

                Tokenizer(formula)
            except Exception:  # noqa: BLE001
                problems.append("it cannot be read as a formula")
        arithmetic = bool(_ARITHMETIC.search(re.sub(r"'[^']*'!|\"[^\"]*\"", "", formula[1:])))
        for name, cell in formula_refs(formula):
            if name not in tabs:
                problems.append(f"it refers to tab {name!r}, which is not in this workbook")
                continue
            cells = tabs[name].cells
            if re.fullmatch(r"[A-Z]{1,3}\d+", cell):
                c = cells.get(cell)
                if not (c and (c.text.strip() or c.formula)):
                    problems.append(f"it reads {name}!{cell}, which is empty")
                elif arithmetic and not c.formula and not _is_number(c.text):
                    problems.append(f"it reads {name}!{cell}, which holds {c.text.strip()[:40]!r}, not a number")
            else:
                refs = _range_cells(cell)
                if refs is not None and not any((c := cells.get(r)) and (c.text.strip() or c.formula) for r in refs):
                    problems.append(f"it reads {name}!{cell}, which is empty")
        if problems:
            out.append(verify.CheckFlag("high", tab, ref, f"formula {formula} -- " + "; ".join(dict.fromkeys(problems))
                                        + " -- check it before review (this year's layout may differ)", "formulas"))
    for tab, refs in unknown.items():
        out.append(verify.CheckFlag("medium", tab, "-", f"{len(refs)} formula(s) the agent could not calculate, so "
                                    "text about their results was written without them: " + "; ".join(refs[:8])
                                    + (" ..." if len(refs) > 8 else "") + " -- check them in Excel", "formulas"))
    return out


def _formula_context(tab: TabInventory, tabs: dict[str, TabInventory], py_tabs: dict[str, TabInventory],
                     limit: int = 400) -> list[str]:
    """For an editor re-pointing IA's formulas: what each formula read LAST
    year (the row and column labels around the cell it read), and the data of
    every tab it reads as that tab is NOW (this year's). Without it the
    editor kept references into a report whose layout had changed."""
    read: dict[str, list[str]] = {}
    for ref, c in sorted(tab.cells.items()):
        for name, cell in formula_refs(c.formula or ""):
            if name == tab.name or name not in tabs:
                continue
            m = re.fullmatch(r"([A-Z]{1,3})(\d+)", cell.split(":")[0])
            py = py_tabs.get(name)
            label = ""
            if m and py is not None:
                row = [(ox.col_letter_to_index(re.sub(r"\d", "", r)), x.text.strip()) for r, x in py.cells.items()
                       if re.fullmatch(rf"[A-Z]+{m.group(2)}", r) and x.text.strip() and not _is_number(x.text)]
                col = [(int(re.sub(r"[A-Z]", "", r)), x.text.strip()) for r, x in py.cells.items()
                       if re.fullmatch(rf"{m.group(1)}\d+", r) and int(re.sub(r"[A-Z]", "", r)) < int(m.group(2))
                       and x.text.strip() and not _is_number(x.text)]
                bits = []
                if row:
                    bits.append(f"row label {min(row)[1][:40]!r}")
                if col:
                    bits.append(f"column heading {max(col)[1][:40]!r}")
                label = " (last year: " + ", ".join(bits) + ")" if bits else ""
            read.setdefault(name, []).append(f"{ref} reads {name}!{cell}{label}")
    lines: list[str] = []
    for name, uses in read.items():
        lines.append(f"TAB {name!r} -- read by formulas on this tab:")
        lines += [f"    {u}" for u in uses[:40]]
        lines.append(f"  {name!r} as it is NOW (this year's data):")
        lines += [f"    {x}" for x in _data_lines(tabs[name], limit=limit)]
    return lines


def _cells_top(tab: TabInventory, rows: int = 5) -> str:
    """A tab's first rows of cell text, for pairing it with CY support."""
    by_row: dict[int, list[tuple[int, str]]] = {}
    for ref, c in tab.cells.items():
        m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
        if m and int(m.group(2)) <= rows and c.text.strip():
            by_row.setdefault(int(m.group(2)), []).append((ox.col_letter_to_index(m.group(1)), c.text.strip()))
    return "\n".join(" | ".join(t for _c, t in sorted(by_row[r])) for r in sorted(by_row))[:600]


def _facts_lines(f: SelectionFacts | None, all_facts: list[SelectionFacts], spec: dict) -> list[str]:
    lines = [f"Control: {spec.get('control_id', '')} -- {spec.get('control_objective_text', '')}"]
    for s in spec.get("test_steps", []):
        lines.append(f"Test step {s.get('test_step_id')}: {s.get('test_step_text', '')}")
    for g in ([f] if f is not None else all_facts):
        lines.append(f"Selection {g.sample_id} record: " + json.dumps(g.data_row, default=str))
        lines += [json.dumps(s, default=str) for s in g.steps]
        for es in g.excel_support:
            lines.append(
                f"CY support in Excel, copied into this workbook AS CELLS on tab {es['tab']!r} (from "
                f"{es['file']}, sheet {es['sheet']!r}): {'; '.join(es['shows'])[:400]}. It is shown as data on "
                "that tab, not as a picture: a PY picture of this document has no picture counterpart (set "
                "its exhibit to null), and text may refer to the tab.")
    return lines


def _ensure_drawing(work_dir: str, sheet_num: int) -> None:
    """A drawing layer on a tab that had none, so this year's pages can be
    shown on it."""
    from agent.ooxml.build_workpaper import _drawing_for_sheet

    path = os.path.join(work_dir, "xl", "drawings", _drawing_for_sheet(work_dir, sheet_num))
    if not os.path.exists(path):
        with open(path, "w", encoding="utf-8") as fh:
            fh.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<xdr:wsDr xmlns:xdr="http://'
                     'schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.'
                     'openxmlformats.org/drawingml/2006/main"></xdr:wsDr>')


def _ensure_png(work_dir: str) -> None:
    ct_path = os.path.join(work_dir, "[Content_Types].xml")
    with open(ct_path, encoding="utf-8") as fh:
        ct = fh.read()
    if not re.search(r'<Default\b[^>]*Extension="png"', ct, re.I):
        ct = ct.replace("<Override", '<Default Extension="png" ContentType="image/png"/><Override', 1) \
            if "<Override" in ct else ct.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>', 1)
        with open(ct_path, "w", encoding="utf-8") as fh:
            fh.write(ct)


def _cy_text_locations(work: str, tabs: set[str]) -> list[tuple[str, str, str, bool]]:
    """Every cell and shape text on the given CY tabs."""
    inv = build_inventory(work)
    out = []
    for t in inv.tabs:
        if t.name not in tabs:
            continue
        for ref, c in t.cells.items():
            out.append((t.name, ref, c.text, False))
        for i in t.items:
            if i.text:
                out.append((t.name, f"{i.kind} {i.name}", i.text, False))
    return out


def kind_is_label(text: str, labels: set[str]) -> bool:
    """A text that IS a tickmark label (the mark itself), not text citing one."""
    return re.sub(r"\s+", " ", (text or "").strip()) in labels


def _collect_tickmarks(tab: TabInventory, plan, report: ApplyReport, exhibits: list[Exhibit],
                       declared: list, placed_labels: dict, tick_lines: dict) -> None:
    """Where this tab's tickmark labels ended up, and a line per declared
    tickmark for the final review (label -> value placed on -> citing text)."""
    pictures = tab.by_kind("picture")
    files = {x.id: f"{x.source_file} p.{x.page + 1}" for x in exhibits}
    for item in tab.items:
        if item.kind != "text":
            continue
        d = plan.elements.get(item.id, {})
        text = (re.sub(r"</?s\d+>", "", " ".join(d["paragraphs"])) if d.get("paragraphs") else item.text).strip()
        if not text or len(text) > 12:
            continue
        status = report.status.get(item.id, "kept")
        on_picture = any(p.box.x <= item.box.x + item.box.cx / 2 <= p.box.right
                         and p.box.y <= item.box.y + item.box.cy / 2 <= p.box.bottom for p in pictures)
        if status == "placed":
            on = report.placed_on.get(item.id, {})
            where = (f"{on.get('anchor')!r} on {files.get(on.get('exhibit'), on.get('exhibit'))}" if "exhibit" in on
                     else f"data row '{on.get('heading')}'" if "heading" in on else "beside another mark")
        elif status == "kept" and not on_picture:
            where = "kept at its PY position on the cell grid"
        else:
            continue
        placed_labels.setdefault(re.sub(r"\s+", " ", text), []).append((tab.name, where))
    texts = {i.id: i.text for i in tab.items}
    for t in plan.tickmarks:
        declared.append((tab.name, t))
        on = report.placed_on.get(t["element"], {})
        where = (f"{on.get('anchor')!r} on {files.get(on.get('exhibit'), on.get('exhibit'))}" if "exhibit" in on
                 else report.status.get(t["element"], "not placed"))
        citing = []
        for r in t.get("referenced_by", []):
            d = plan.elements.get(r, {})
            citing.append(re.sub(r"</?s\d+>", "", " ".join(d["paragraphs"]))[:200] if d.get("paragraphs")
                          else (texts.get(r) or (plan.cells.get(r, {}).get("value") or r))[:200])
        tick_lines.setdefault(tab.name, []).append(
            f"{t['label']}: placed on {where}; said to mark {t.get('marks', '')!r}; cited by {citing}")


def mirror_workpaper(
    spec: dict[str, Any],
    results: dict[str, dict],
    py_path: Path,
    output_path: Path,
    support_dir: Path,
    manifests: dict | None,
    client: Any,
    model: str,
    *,
    summary_rows_fn=None,
    ledger: Any = None,
    run_model_check: bool = True,
    population_records: list[dict] | None = None,
) -> MirrorOutcome:
    work = str(output_path) + ".mirror"
    ox.extract_template(str(py_path), work)
    # A pristine read of the PY, for what it cited (tickmark labels) --
    # the working copy is edited in place.
    ox.extract_template(str(py_path), str(output_path) + ".pyread")
    _remove_generated_tabs(work)
    notes: list[str] = []
    hidden_kept = _drop_hidden_tabs(work, notes)
    inv = build_inventory(work)
    facts = selection_facts(results, spec, manifests, support_dir)
    sst = ox.SharedStrings(work)
    flags: list[verify.CheckFlag] = []
    support_rows: list[dict] = []

    # --- 1. how the PY is organised ---
    structure, problems = read_structure(client, model, inv, [(f.sample_id, f.data_row) for f in facts], ledger=ledger)
    notes += [f"structure: {p}" for p in problems] + structure.notes
    if not structure.from_model:
        flags.append(verify.CheckFlag("medium", "-", "structure",
                                      "the PY's organisation was inferred from tab names because the model's "
                                      "reading was unavailable or failed checks -- confirm the tabs", "structure"))

    # PY facts for the leftover scan: from the PY's working tabs, before any edit.
    working = {n for n, k in structure.kinds.items() if k in ("selection", "edit")}
    if structure.table:
        working.add(structure.table[0])
    py_texts, py_values, py_evidence = [], [], []
    for t in inv.tabs:
        if t.name not in working:
            continue
        g = _grid(work, t)
        _pn, _mk, ev = _py_reading(t, g)
        py_evidence.append(ev)
        py_texts += [i.text for i in t.items if i.text]
        # Record rows (the selection's own line from the listing) are facts;
        # every other cell is text, judged like the shapes' text.
        if t.name in structure.rows:
            record_rows = set(structure.rows[t.name][1]) or {structure.rows[t.name][0] + 1}
        elif structure.table and structure.table[0] == t.name:
            record_rows = set(range(structure.table[2], structure.table[3] + 1))
        else:
            record_rows = {2} if structure.kinds.get(t.name) == "selection" else set()
        for ref, c in t.cells.items():
            row = int(re.sub(r"[A-Z]+", "", ref))
            (py_values if row in record_rows else py_texts).append(c.text)
    py_fact_list, py_name_candidates = verify.py_facts(py_texts, py_values, " ".join(py_evidence))

    # --- 2. CY tabs laid out like the PY's ---
    layout = _arrange(work, inv, structure, len(facts), notes)
    inv = build_inventory(work)
    by_name = {t.name: t for t in inv.tabs}
    tab_names = {f.sample_id: layout[i][0][0] for i, f in enumerate(facts) if layout[i]}

    # --- 2b. only the evidence the testing needs, and only this year's ---
    # The evidence map (agent/evidence_map.py, read from the PY before
    # testing) names the PY tabs that held evidence a test step used, and
    # this year's version of each. Those tabs stay in place and take this
    # year's version; every other PY tab that is not IA's own testing tab is
    # removed. CY sheets come in only when the map matched them or the
    # testing agent relied on them. Done before any editing, so the editors
    # and the formulas see the final tab names.
    forget_books()
    selection_tabs = {n for g in layout for n, _p in g}
    testing_tabs = selection_tabs | {n for n, k in structure.kinds.items() if k == "edit"}
    if structure.table:
        testing_tabs.add(structure.table[0])
    emap = spec.get("evidence_map") or {}
    current = {t.name for t in inv.tabs}
    if emap.get("evidence") is not None and not emap.get("failed"):
        mapped = {e["py_tab"]: e for e in emap["evidence"] if e.get("py_tab") in current}
    else:
        # No plan: keep what carries IA's own text, as evidence with no CY
        # match found, and say so; drop the rest.
        mapped = {t.name: {"id": "-", "what": t.name, "cy": [], "how_py_used": "", "purpose": "testing"}
                  for t in inv.tabs if t.name not in testing_tabs and t.by_kind("text")}
        flags.append(verify.CheckFlag("high", "-", "evidence map", "the plan of which evidence each step used "
                                      "could not be made" + (f" ({emap['failed']})" if emap.get("failed") else "")
                                      + "; PY tabs carrying IA's notes were kept empty -- confirm the support",
                                      "evidence"))
    cited_rows: dict[tuple[str, str], set[int]] = {}
    first_citer: dict[tuple[str, str], str | None] = {}
    for i, f in enumerate(facts):
        for es in f.excel_support:
            key = (es["file"], es["sheet"])
            cited_rows.setdefault(key, set()).update(es["rows"])
            first_citer.setdefault(key, layout[i][-1][0] if i < len(layout) and layout[i] else None)

    # This year's version of each mapped tab. What the tab's CELLS hold
    # decides what happens to them (the plan says, per tab): the report
    # itself is replaced by this year's sheet, or cleared when this year's
    # version is a PDF (shown as pictures); IA's own testing -- a selection
    # table, a recalculation, notes -- is NEVER cleared: it is kept and
    # updated, and a workbook sheet of this year's comes in as its own tab
    # beside it. Unsure is IA's. A run cleared IA's whole testing table on a
    # tab whose evidence was a PDF.
    #
    # Evidence the plan calls EQUIVALENT (proving the same thing as last
    # year's, in a different form -- a control over many accounts tested on
    # another account) does not take last year's tab: a business support
    # tab of last year's is left out, and this year's evidence comes in in
    # its own form -- each sheet as its own tab where last year's stood,
    # documents shown as pictures on a tab named for them. Nothing this
    # year proving it is listed by what it proves, not as a missing tab. A
    # real run of a reconciliation kept the PY account's support tabs empty,
    # looking for tabs another account does not have.
    swap_to: dict[str, tuple[str, str]] = {}
    beside: dict[str, list[tuple[str, str]]] = {}   # tab -> this year's sheets, copied in next to it
    ia_cells: set[str] = set()                # mapped tabs whose cells are IA's: kept, edited
    replaced: dict[str, dict] = {}            # equivalent: last year's business tab, left out
    holder: dict[str, str] = {}               # equivalent: last year's tab -> name it takes, holding this year's documents
    taken = {n.lower() for n in current}
    for tab, e in mapped.items():
        sheets_cy = [(c["file"], c["sheet"]) for c in e.get("cy", []) if c.get("sheet")]
        sheet = next((c for c in e.get("cy", []) if c.get("sheet")), None)
        docs = [c["file"] for c in e.get("cy", []) if not c.get("sheet")]
        # Unsaid: a PDF or picture this year means the cells were IA's (the
        # document itself was pictures); a sheet, or nothing uploaded, means
        # last year's report, which must not stay.
        docs_only = bool(e.get("cy")) and not sheet
        kind = e.get("py_cells") or ("ia_testing" if docs_only else "report")
        if e.get("match") == "equivalent" and tab in testing_tabs:
            # IA's own testing tab (a selection tab, the lead, the selection
            # table) is never business support to leave out or rename, whatever
            # the plan says of the evidence on it: it is kept and rewritten, and
            # this year's evidence comes in beside it. A run removed IA's
            # selection tab this way and the build failed on the missing tab.
            kind = "ia_testing"
        if kind in ("ia_testing", "both"):
            ia_cells.add(tab)
            if sheets_cy:
                beside[tab] = sheets_cy
        elif e.get("match") == "equivalent":
            if sheets_cy:
                beside[tab] = sheets_cy
            if docs:
                holder[tab] = support_tab_name(Path(docs[0]).stem, taken)
            else:
                replaced[tab] = e
        elif sheet:
            swap_to[tab] = (sheet["file"], sheet["sheet"])
            if len(sheets_cy) > 1:          # the same document over several sheets: the rest beside it
                beside[tab] = sheets_cy[1:]
    paired = {v: k for k, v in swap_to.items()}
    support_tabs: dict[tuple[str, str], dict] = {}
    for key, rows_ in cited_rows.items():
        if key not in paired:
            support_tabs[key] = {"file": key[0], "sheet": key[1], "rows": rows_,
                                 "tab": support_tab_name(key[1], taken), "after": first_citer.get(key)}
    for tab, keys in beside.items():
        for key in keys:
            if key in paired:
                continue
            entry = support_tabs.setdefault(key, {"file": key[0], "sheet": key[1],
                                                  "rows": cited_rows.get(key, set()),
                                                  "tab": support_tab_name(key[1], taken)})
            entry["after"] = tab
    sheet_maps: dict[str, dict[str, str]] = {}
    for (f_, s_), t in paired.items():
        sheet_maps.setdefault(f_, {})[s_] = t
    for (f_, s_), st in support_tabs.items():
        sheet_maps.setdefault(f_, {})[s_] = st["tab"]
    for f in facts:
        for es in f.excel_support:
            key = (es["file"], es["sheet"])
            es["tab"] = paired.get(key) or (support_tabs[key]["tab"] if key in support_tabs else "")

    sheets_now = ox.resolve_sheets(work)
    order_before = list(sheets_now)
    swapped: dict[str, tuple[str, str]] = {}
    shown_as_pictures: dict[str, list[str]] = {}
    missing: list[tuple[str, dict]] = []
    for tab, e in mapped.items():
        if tab in replaced or (tab not in ia_cells and e.get("match") == "equivalent" and tab not in holder):
            continue     # left out below; this year's sheets come in where it stood
        if tab in holder:
            # Last year's business document out; the tab, renamed for this
            # year's, shows this year's documents as pictures.
            replace_cells(work, sheets_now[tab], sst, None, "", set())
            shown_as_pictures[tab] = [c["file"] for c in e.get("cy", []) if not c.get("sheet")]
            continue
        if tab in beside and tab not in ia_cells and tab in swap_to:
            pass         # the same document: swapped below, its other sheets beside it
        elif tab in beside or (tab in ia_cells and not e.get("cy")):
            if not e.get("cy"):
                ox.set_tab_color(os.path.join(work, "xl", "worksheets", f"sheet{sheets_now[tab]}.xml"), "FFFFC000")
                missing.append((tab, e))
            else:
                docs = [c["file"] for c in e.get("cy", []) if not c.get("sheet")]
                if docs:
                    shown_as_pictures[tab] = docs
            continue
        if tab in swap_to:
            file, sheet = swap_to[tab]
            try:
                more = replace_cells(work, sheets_now[tab], sst, Path(support_dir) / file, sheet,
                                     cited_rows.get((file, sheet), set()), sheet_maps.get(file))
                swapped[tab] = (file, sheet)
                notes += [f"[{tab}] {n}" for n in more]
                notes.append(f"[{tab}] now holds this year's {file} / {sheet!r}")
                continue
            except Exception as exc:  # noqa: BLE001 -- treated as not uploaded, and said so
                notes.append(f"[{tab}] this year's {file} / {sheet!r} could not be copied in ({exc})")
        if tab not in ia_cells:
            replace_cells(work, sheets_now[tab], sst, None, "", set())
        docs = [c["file"] for c in e.get("cy", []) if not c.get("sheet")]
        if docs:
            shown_as_pictures[tab] = docs
        else:
            ox.set_tab_color(os.path.join(work, "xl", "worksheets", f"sheet{sheets_now[tab]}.xml"), "FFFFC000")
            missing.append((tab, e))
    # A PY tab that a kept formula reads stays (a formula reading a deleted
    # tab becomes #REF!): it is listed, still last year's, for the reviewer.
    formula_kept: dict[str, set[str]] = {}
    for t in inv.tabs:
        if t.name in (testing_tabs | set(mapped)) - set(swapped):
            for c in t.cells.values():
                for name, _cell in formula_refs(c.formula or ""):
                    if name != t.name:
                        formula_kept.setdefault(name, set()).add(t.name)
    unused = [t.name for t in inv.tabs if t.name not in testing_tabs and t.name not in mapped
              and not (structure.kinds.get(t.name) == "population" and population_records)
              and t.name not in formula_kept]
    # Equivalent evidence: last year's business tab goes, unless it now
    # holds this year's documents (renamed for them).
    gone_equivalent = [t for t, e in mapped.items() if t not in ia_cells and e.get("match") == "equivalent"
                       and t not in holder and t not in formula_kept]
    for t in gone_equivalent:
        ox.delete_sheet(work, t)
    if gone_equivalent:
        notes.append(f"last year's support tab(s) {gone_equivalent} left out: this year's evidence proving the same "
                     "thing is in a different form and comes in as it is")
    for t in gone_equivalent:
        mapped.pop(t, None)
    for old, new in holder.items():
        ox.rename_sheet(work, ox.resolve_sheets(work)[old], new)
        mapped[new] = mapped.pop(old)
        shown_as_pictures[new] = shown_as_pictures.pop(old, [])
        for st in support_tabs.values():
            if st.get("after") == old:
                st["after"] = new
        notes.append(f"[{new}] last year's {old!r} renamed: it shows this year's {shown_as_pictures[new]}")
    # Any tab that is to show this year's documents can: a drawing layer
    # where last year's tab had none (its evidence was cells).
    for t in shown_as_pictures:
        if t in ox.resolve_sheets(work):
            _ensure_drawing(work, ox.resolve_sheets(work)[t])
    kept_for_formulas = sorted(t.name for t in inv.tabs if t.name in formula_kept and t.name not in testing_tabs
                               and t.name not in mapped)
    if kept_for_formulas:
        notes.append(f"PY tab(s) kept because IA's formulas read them: {kept_for_formulas}")
    for name in unused:
        ox.delete_sheet(work, name)
    if unused:
        notes.append(f"{len(unused)} PY tab(s) no test step used were left out: {unused}")
    placed_after: dict[str | None, str] = {}
    added: set[str] = set()
    for st in support_tabs.values():
        after = placed_after.get(st["after"], st["after"])
        now = ox.resolve_sheets(work)
        if after is not None and after not in now:
            # Where a left-out tab stood: after the nearest tab before it still here.
            before = order_before[:order_before.index(after)] if after in order_before else []
            after = next((t for t in reversed(before) if t in now), None)
        try:
            made, more = copy_sheet(work, sst, Path(support_dir) / st["file"], st["sheet"], st["tab"],
                                    after, st["rows"], sheet_maps.get(st["file"]))
        except Exception as exc:  # noqa: BLE001 -- say so; the rest of the workpaper still stands
            flags.append(verify.CheckFlag("high", st["tab"], "-", f"the Excel support {st['file']} "
                                          f"(sheet {st['sheet']!r}) could not be copied in: {exc}", "support"))
            continue
        placed_after[st["after"]] = made
        added.add(made)
        notes.extend(more)
        notes.append(f"[{made}] {st['file']} sheet {st['sheet']!r} copied in as cells (the testing relied on it)")
    # The copied text cells point into the shared strings: saved first, or
    # the tabs re-read below show the editors index numbers ("14") where
    # this year's text ("PO-2002") is.
    sst.write()
    inv = build_inventory(work)
    by_name = {t.name: t for t in inv.tabs}
    # What IA's formulas calculate to with this year's data, worked out in
    # code (agent/mirror/formula_values.py) -- Excel only calculates them on
    # open, too late for the text written beside them.
    fv = FormulaValues(work)

    def results_of(tab_name: str, refs) -> dict[str, str]:
        sst.write()       # the calculator reads the file: this year's text must be in it
        return {ref: (r.shown if r.kind != "unknown" else f"? ({r.why})")
                for ref in refs for r in [fv.result(tab_name, ref)]}
    # Tabs whose cells are this year's report (or a cleared one): read-only
    # to the editors. Every other tab's cells are IA's, to update.
    report_cells = set(mapped) - ia_cells
    beside_tab = {tab: [support_tabs[k]["tab"] if k in support_tabs else paired[k] for k in keys
                        if k in support_tabs or k in paired] for tab, keys in beside.items()}
    py_inv: dict[str, TabInventory] = {}
    if os.path.isdir(str(output_path) + ".pyread"):
        py_inv = {t.name: t for t in build_inventory(str(output_path) + ".pyread", include_hidden=True).tabs}

    # Which documents may be pictured on which tab: an evidence tab the plan
    # names takes only this year's version of ITS evidence; every other tab
    # takes what no evidence tab claims. Last year an E1 tab held the E1
    # screenshot -- this year an Open PO page drifted onto it.
    tab_files = {tab: {c["file"] for c in e.get("cy", [])} for tab, e in mapped.items() if e.get("cy")}
    claimed = set().union(*tab_files.values()) if tab_files else set()

    def _origin(x: Exhibit) -> str:
        if x.source_file.startswith("_exhibits/"):      # a picture taken out of a support workbook
            stem = x.source_file.split("/", 1)[1].split(" - ", 1)[0]
            return next((f for f in claimed if Path(f).stem == stem), x.source_file)
        return x.source_file

    def scoped(tab_name: str, xs) -> list[Exhibit]:
        xs = list(xs)
        if tab_name in tab_files:
            return [x for x in xs if _origin(x) in tab_files[tab_name]]
        return [x for x in xs if _origin(x) not in claimed]

    # Where last year's evidence tab pairs a report with its PDF (to show the
    # report is complete and accurate), the figures to compare are computed
    # by code -- the editor states them, it does not add them up.
    tie_figures = {tab: _tie_figures(Path(support_dir), swapped.get(tab) or beside[tab][0],
                                     [c["file"] for c in e.get("cy", [])
                                      if not c.get("sheet") and c["file"].lower().endswith(".pdf")])
                   for tab, e in mapped.items() if tab in swapped or tab in beside}
    tie_figures = {t: v for t, v in tie_figures.items() if v}

    edited_tabs: set[str] = set(added)
    new_formulas: list[tuple[str, str, str]] = []   # (tab, cell, formula) the editors re-pointed
    # Tabs that still show LAST year's testing or support: an edit that
    # failed, a PY picture nobody replaced, a tab with PY evidence that was
    # never edited. Each is turned red and listed at the top of the Summary
    # -- last year's work must never pass for this year's.
    stale: dict[str, list[str]] = {}
    checks: list[tuple[str, list, str]] = []   # (tab, text changes, facts) for the final model pass
    shown: dict[tuple[str, int], list[str]] = {}  # CY document -> tabs it is shown on

    def relocate(exhibit: Exhibit, wanted: str, lines: list[str]) -> str | None:
        """A second look (short answer, cheap): which exact text on this
        page is the value the tickmark was meant for?"""
        if not lines:
            return None
        raw, err = call_model(client, model,
                              f"VALUE WANTED: {wanted}\nDOCUMENT: {exhibit.source_file} p.{exhibit.page + 1}\n"
                              "PAGE TEXT LINES:\n" + "\n".join(lines[:120]),
                              ledger=ledger, label="tickmark second look", system=RELOCATE_SYSTEM, max_tokens=200)
        text = str(raw.get("text", "")).strip() if not err else ""
        return text or None

    def _text_check(tab_name: str) -> list[str]:
        sst.write()
        now = next((t for t in build_inventory(work).tabs if t.name == tab_name), None)
        if now is None:
            return []
        refs = [ref for ref, c in now.cells.items() if c.formula.startswith("=")]
        results = results_of(tab_name, refs)
        raw, err = call_model(client, model, text_check_prompt(now, results), ledger=ledger,
                              label=f"tab {tab_name} (text vs formula results)", system=TEXT_CHECK_SYSTEM,
                              max_tokens=6000)
        if err:
            return [f"[{tab_name}] the check of its text against this year's formula results failed ({err}); "
                    "confirm the text agrees with the figures"]
        elements, cells, said = validate_text_check(raw, now)
        done = rewrite_texts(work, now, elements)
        if cells:
            set_cells(os.path.join(work, "xl", "worksheets", f"sheet{now.sheet_num}.xml"), cells, sst, {})
        fv.touch()
        out = [f"[{tab_name}] {n}" for n in said]
        if done or cells:
            out.append(f"[{tab_name}] text corrected to agree with this year's formula results: "
                       f"{sorted(done) + sorted(cells)}")
        return out

    def edit(tab: TabInventory, purpose: str, f: SelectionFacts | None, exhibits: list[Exhibit],
             data_row: int | None, header_row: int | None, header: dict[str, str], cells_locked: bool = False):
        g = _grid(work, tab)
        pic_notes, marks, _ev = _py_reading(tab, g)

        def cell_box(heading: str) -> Slot | None:
            if data_row is None:
                return None
            col = next((c for c, h in sorted(header.items(), key=lambda kv: -_match(heading, kv[1]))
                        if _match(heading, h)), None)
            if not col:
                return None
            i = ox.col_letter_to_index(col) - 1
            return Slot(g.x(i, 0), g.y(data_row - 1, 0), g.x(i + 1, 0) - g.x(i, 0), g.y(data_row, 0) - g.y(data_row - 1, 0))

        def cell_ref_box(ref: str) -> Slot | None:
            m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
            if not m:
                return None
            i, r = ox.col_letter_to_index(m.group(1)) - 1, int(m.group(2))
            return Slot(g.x(i, 0), g.y(r - 1, 0), g.x(i + 1, 0) - g.x(i, 0), g.y(r, 0) - g.y(r - 1, 0))

        skip = {r for r in (header_row, data_row) if r}
        data_lines = None
        if cells_locked:   # this year's support data: shown read-only, never offered for editing
            skip |= {int(re.sub(r"[A-Z]+", "", ref)) for ref in tab.cells}
            data_lines = _data_lines(tab)
        context = _formula_context(tab, by_name, py_inv) if not cells_locked else []
        formula_refs_here = [ref for ref, c in tab.cells.items() if c.formula.startswith("=")]
        fv.touch()        # cells may have been written since (the selection's record)
        before = results_of(tab.name, formula_refs_here) if formula_refs_here and not cells_locked else None
        prompt = tab_prompt(tab, purpose=purpose, facts_lines=_facts_lines(f, facts, spec), exhibits=exhibits,
                            marks=marks, picture_notes=pic_notes, grid=g, skip_rows=skip, data_lines=data_lines,
                            formula_context=context, formula_results=before)
        raw, err = call_model(client, model, prompt, ledger=ledger, label=f"tab {tab.name}")
        if err:
            first = err
            raw, err = call_model(client, model, prompt, ledger=ledger, label=f"tab {tab.name} (retry)",
                                  max_tokens=RETRY_MAX_TOKENS)
            if err:
                err = f"{first}; retried: {err}"
            else:
                notes.append(f"[{tab.name}] the edit call failed once ({first}) and succeeded on retry")
        if err:
            stale.setdefault(tab.name, []).append(
                "its edit failed, so it still shows last year's testing and support")
        plan = validate(raw, tab, {x.id for x in exhibits}, error=err,
                        shown_elsewhere={x.id for x in exhibits
                                         if any(t != tab.name for t in shown.get((x.source_file, x.page), []))},
                        evidence_tab=tab.name in shown_as_pictures)
        report = ApplyReport()
        if tab.drawing_part:
            report = apply_tab(work, tab, plan, {x.id: x for x in exhibits}, str(support_dir),
                               data_row_cell_box=cell_box, relocate=relocate, cell_ref_box=cell_ref_box)
        sheet_path = os.path.join(work, "xl", "worksheets", f"sheet{tab.sheet_num}.xml")
        if plan.cells:
            set_cells(sheet_path, {ref: ({"formula": e["formula"]} if e["action"] == "formula"
                                         else None if e["action"] == "clear" else e.get("value"))
                                   for ref, e in plan.cells.items()}, sst, {})
            new_formulas.extend((tab.name, ref, e["formula"]) for ref, e in plan.cells.items()
                                if e["action"] == "formula")
        if any(c.formula for c in tab.cells.values()):
            recalc_on_open(work, sheet_path)
        fv.touch()
        # Formulas re-pointed: their results are new, and the text written
        # beside them was written without them. One short check reads the
        # tab as it now stands with the new results and corrects only what
        # contradicts them.
        if any(e["action"] == "formula" for e in plan.cells.values()) and (tab.by_kind("text") or tab.cells):
            notes.extend(_text_check(tab.name))
        notes.extend(f"[{tab.name}] {n}" for n in plan.notes + report.notes)
        for eid in plan.unaddressed:
            item = next((i for i in tab.items if i.id == eid), None)
            if item is not None and item.kind not in ("picture", "object"):   # those are removed, not kept
                flags.append(verify.CheckFlag("medium", tab.name, f"{item.kind} {item.name}",
                                              "not addressed by the editor; left exactly as in the PY", "placement"))
        marked = {m[0] for m in report.unplaced_marks}
        flags.extend(verify.CheckFlag("medium", tab.name, "-", u, "placement") for u in report.unplaced
                     if not any(repr(m) in u for m in marked))
        flags.extend(verify.CheckFlag("high", tab.name, label, f"tickmark {label!r} was not placed: the value "
                                      f"{wanted!r} was not found on {doc} ({where}) -- put it on the value, or "
                                      "change the text that cites it", "tickmark")
                     for label, wanted, doc, where in report.unplaced_marks)
        flags.extend(verify.structural_checks(tab.name, report.text_changes))
        flags.extend(verify.support_flags(tab.name, plan.support))
        for s in plan.support:
            x = next((e for e in exhibits if e.id == s["cy_exhibit"]), None)
            support_rows.append({**s, "tab": tab.name,
                                 "cy": f"{x.source_file} p.{x.page + 1}" if x else ""})
        checks.append((tab.name, report.text_changes, "\n".join(_facts_lines(f, facts, spec))))
        for doc in report.shown:
            shown.setdefault(doc, []).append(tab.name)
        edited_tabs.add(tab.name)
        return plan, report

    # --- 3/4. selection tabs ---
    groups_done: list[tuple[str, list[str], list, dict]] = []   # (selection, tabs, declared, placed labels)
    tick_lines: dict[str, list[str]] = {}
    for i, f in enumerate(facts):
        group = layout[i] if i < len(layout) else []
        declared: list[tuple[str, dict]] = []
        placed_labels: dict[str, list[tuple[str, str]]] = {}
        for j, (cy_name, py_name) in enumerate(group):
            tab = by_name[cy_name]
            rows = structure.rows.get(py_name)
            header_row, data_row, header = (None, None, {})
            locked = cy_name in report_cells   # evidence on a selection tab: its cells are this year's report
            if (j == 0 or rows) and not locked:
                header_row, data_row, header = _write_record(work, tab, f, rows, sst, flags, notes)
            others = [n for n, _p in group if n != cy_name]
            purpose = (f"documents CY selection {f.sample_id}"
                       + (f" (tab {j + 1} of {len(group)} for this selection; the others: {others})" if len(group) > 1 else ""))
            plan, report = edit(tab, purpose, f, scoped(cy_name, f.exhibits), data_row, header_row, header,
                                cells_locked=locked)
            _collect_tickmarks(tab, plan, report, f.exhibits, declared, placed_labels, tick_lines)
        groups_done.append((f.sample_id, [n for n, _p in group], declared, placed_labels))

    # --- 4. tabs for the whole control (lead sheets, conclusions) ---
    all_exhibits = {x.source_file + str(x.page): x for f in facts for x in f.exhibits}
    for name, kind in structure.kinds.items():
        if kind == "edit" and name in by_name and name not in edited_tabs:
            src = swapped.get(name)
            edit(by_name[name], f"the control's {name} tab (whole control; CY selection tabs: "
                                f"{[n for g in layout for n, _p in g]})"
                                + (f"; its cells are now THIS year's {src[0]} / {src[1]!r}" if src else ""),
                 None, scoped(name, all_exhibits.values()), None, None, {}, cells_locked=name in report_cells)
    # An evidence tab carrying IA's notes or tickmarks is edited too: the
    # notes are last year's until rewritten for this year (or its absence).
    for name, e in mapped.items():
        if name not in by_name or name in edited_tabs:
            continue
        if not by_name[name].items and (name in report_cells or not by_name[name].cells) \
                and name not in shown_as_pictures:
            edited_tabs.add(name)
            continue
        if name in swapped:
            what = f"its cells are now THIS year's {swapped[name][0]} / {swapped[name][1]!r}"
        elif name in shown_as_pictures:
            what = f"this year's version is {shown_as_pictures[name]}, shown as the CY exhibits listed"
        elif name in beside_tab:
            what = ("this year's " + "; ".join(f"{f_} / {s_!r}" for f_, s_ in beside[name])
                    + f" is copied in as cells on tab(s) {beside_tab[name]}")
        else:
            what = ("this year's version was NOT uploaded" + ("; the tab is empty" if name in report_cells else "")
                    + ". Rewrite IA's notes the way the PY words a missing item")
        if name in ia_cells:
            what += (". The tab's CELLS are IA's own testing (last year's): keep their layout and update every "
                     "fact, result and sign-off for this year; clear only what is last year's report data")
        tie = tie_figures.get(name)
        edit(by_name[name], f"an evidence tab ({e.get('what', '')}; last year IA used it: {e.get('how_py_used', '')}); "
                            f"{what}. Its notes and tickmarks are IA's testing, to be rewritten for this year"
                            + (f". FIGURES COMPUTED BY CODE (exact) for any total this tab's notes compare -- state them "
                               f"as they are and say they agree only if identical:\n{tie}" if tie else ""),
             None, scoped(name, all_exhibits.values()), None, None, {}, cells_locked=name in report_cells)

    # --- selections as rows on one tab ---
    if structure.table and structure.table[0] in by_name:
        tname, hr, first, last = structure.table
        if _write_rows(work, by_name[tname], hr, first, last, [f.data_row for f in facts if f.data_row], sst, notes):
            edited_tabs.add(tname)
        notes.append("the PY lists selections as rows on one tab: conclusions are on the Summary tab")

    # --- 5. population and other PY evidence ---
    for name, kind in structure.kinds.items():
        if name not in by_name:
            continue
        if kind == "population":
            hr = structure.population[1] if structure.population and structure.population[0] == name else 0
            if population_records and _write_rows(work, by_name[name], hr, 0, 0, population_records, sst, notes):
                notes.append(f"[{name}] replaced with this year's population ({len(population_records)} rows)")
                edited_tabs.add(name)

    # --- 6. the leftover scan, over every working tab of the CY file ---
    sst.write()
    cy_fact_text = "\n".join(_facts_lines(None, facts, spec)) + "\n" + "\n".join(
        x.text + " " + x.description for f in facts for x in f.exhibits)
    common = " ".join(c.text for t in inv.tabs for ref, c in t.cells.items()
                      if t.name in structure.rows and re.fullmatch(rf"[A-Z]+{structure.rows[t.name][0]}", ref))
    locations = _cy_text_locations(work, edited_tabs)
    flags.extend(verify.leftover_scan(py_fact_list, locations, cy_fact_text, common))
    candidates = verify.name_hits(py_name_candidates, locations, cy_fact_text)
    # Each CY document shown once: anything on more than one tab is flagged
    # (a PY slot can still be given a document shown elsewhere, if the PY
    # really did repeat it -- the reviewer confirms).
    for (src, page), tabs_ in sorted(shown.items()):
        if len(set(tabs_)) > 1:
            flags.append(verify.CheckFlag("medium", ",".join(sorted(set(tabs_))), "-",
                                          f"{src} p.{page + 1} is shown on {len(set(tabs_))} tabs -- confirm it "
                                          "belongs on each", "placement"))

    # Tickmarks: cited in text <-> placed on evidence, across each selection's tabs.
    py_labels = verify.py_cited_labels([t for t in build_inventory(str(output_path) + ".pyread").tabs]) \
        if os.path.isdir(str(output_path) + ".pyread") else set()
    for sel, tabs_, declared, placed_labels in groups_done:
        labels = {re.sub(r"\s+", " ", x.strip()) for x in py_labels} | \
                 {re.sub(r"\s+", " ", t["label"].strip()) for _t, t in declared}
        texts = [(tab, where, text, kind_is_label(text, labels)) for tab, where, text, _k in
                 _cy_text_locations(work, set(tabs_))]
        flags.extend(verify.tickmark_checks(sel, py_labels, declared, placed_labels, texts))

    for tab_name, changes, facts_text in checks:
        if run_model_check and changes:   # nothing written, nothing to check
            flags.extend(verify.model_check(client, model, tab_name, changes, facts_text, ledger=ledger,
                                            name_candidates=candidates.get(tab_name),
                                            tickmarks=tick_lines.get(tab_name)))
        elif candidates.get(tab_name):
            flags.extend(verify.CheckFlag("low", tab_name, "-", f"possible PY name {n!r} in CY text -- check",
                                          "leftovers") for n in candidates[tab_name])

    # Formulas the editors re-pointed: every tab they refer to must exist,
    # and a single cell they read on another tab must hold something.
    # Then every formula on IA's own tabs that reads another tab, re-pointed
    # or not: a kept one can read a report whose layout changed.
    sst.write()
    final_inv = build_inventory(work)
    ia_tabs = {t.name for t in final_inv.tabs} - report_cells - set(added) - set(swapped)
    seen_f = {(t, r) for t, r, _f in new_formulas}
    every = list(new_formulas) + [(t.name, ref, c.formula) for t in final_inv.tabs if t.name in ia_tabs
                                  for ref, c in t.cells.items()
                                  if (t.name, ref) not in seen_f and c.formula.startswith("=")]
    fv.touch()
    flags.extend(_check_formulas(every, final_inv, fv, py_inv))
    # This year's results stored in the file (Excel still recalculates on
    # open): whatever reads it first sees this year's figures, not blanks.
    for t in final_inv.tabs:
        if t.name in ia_tabs:
            refs = [ref for ref, c in t.cells.items() if c.formula.startswith("=")]
            if refs:
                store_results(os.path.join(work, "xl", "worksheets", f"sheet{t.sheet_num}.xml"),
                              {ref: fv.result(t.name, ref) for ref in refs})
    final_inv = build_inventory(work)

    # Any tab still carrying last year's pictures that no edit touched (the
    # PY's organisation was read without it, or it was taken for last
    # year's evidence): it shows last year's support either way.
    for name in kept_for_formulas:
        stale.setdefault(name, []).append(
            f"IA's formulas on {sorted(formula_kept[name])} read it, so it was kept with last year's content -- "
            "replace it with this year's version or re-point those formulas")
    for t in final_inv.tabs:
        if t.name in edited_tabs or t.name in kept_for_formulas:
            continue
        if t.by_kind("picture"):
            stale.setdefault(t.name, []).append("it was not updated and still shows last year's support")
        elif t.items or t.cells:
            stale.setdefault(t.name, []).append("it was not updated and still holds last year's content")
    sheets_now = ox.resolve_sheets(work)
    for name, reasons in stale.items():
        if name in sheets_now:
            ox.set_tab_color(os.path.join(work, "xl", "worksheets", f"sheet{sheets_now[name]}.xml"), "FFFF0000")
        flags.append(verify.CheckFlag("high", name, "-", "NOT UPDATED: " + "; ".join(reasons)
                                      + " -- replace it with this year's before review", "last year's content"))

    if summary_rows_fn is not None:
        warnings = [
            SummaryRow(test_step=f"NOT UPDATED: tab {name}", evidenced=reasons, result="Not updated",
                       evidence_label=name, link_to=f"'{name}'!A1",
                       narrative="This tab still shows LAST year's testing or support. Replace it with "
                                 "this year's before the workpaper is reviewed.")
            for name, reasons in stale.items()
        ]
        add_summary_sheet(work, warnings + summary_rows_fn(tab_names), sst)
    add_table_sheet(work, "Follow Up", FOLLOW_UP_COLUMNS,
                    follow_up_rows(results, emap, missing, stale, flags, hidden_kept), sst,
                    position=1 if summary_rows_fn is not None else 0)
    # The checks are returned to the caller (the app shows them on screen),
    # not written into the workbook: the reviewer asked for the workpaper to
    # carry only the workpaper. A previous run's check tabs, if this PY is
    # one, are still recognised and removed (_generated_tabs).
    flags = verify.sort_flags(flags)
    sst.write()

    for num in ox.resolve_sheets(work).values():
        ox.stamp_print_header(os.path.join(work, "xl", "worksheets", f"sheet{num}.xml"), DRAFT_BANNER)
    _ensure_png(work)
    ox.repair_builtin_name_scopes(work)
    ox.remove_orphan_media(work)
    ox.remove_calc_chain(work)
    problems = ox.package_problems(work)
    if problems:
        raise ox.TemplateMismatch("the mirrored file failed its integrity check: " + "; ".join(problems[:5]))
    ox.repackage(work, str(output_path))
    return MirrorOutcome(output_path, flags, notes, tab_names, support_rows)
