"""The evidence map: last year's testing read FIRST, then used by both the
testing agent and the workpaper. Files are built here; none is copied in."""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl
from reportlab.pdfgen import canvas

from agent.evidence_map import (
    build_evidence_map, cy_overview, ignored_for_file, plan_for_step, verify_map,
)


def _book(path: Path, sheets: dict[str, list[list]]) -> Path:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(path)
    return path


def _pdf(path: Path, text: str) -> Path:
    c = canvas.Canvas(str(path))
    c.drawString(72, 720, text)
    c.save()
    return path


RAW = {
    "steps": [{"test_step_id": "TS-1", "py_narrative": "IA inspected the Open PO tab...", "py_result": "satisfied",
               "evidence": ["E1", "E2", "E9"]}],
    "evidence": [
        {"id": "E1", "what": "Open PO report", "py_tab": "Open PO Report", "how_py_used": "POs over $1K",
         "purpose": "testing", "cy": [{"file": "close.xlsx", "sheet": "Open PO"}]},
        {"id": "E2", "what": "Open PO PDF", "py_tab": None, "py_pictures": True,
         "how_py_used": "tied the report total", "purpose": "ipe", "cy": [{"file": "po.pdf", "sheet": None}]},
        {"id": "E3", "what": "made up", "py_tab": "No Such Tab", "cy": [{"file": "nope.xlsx", "sheet": "x"}]},
    ],
    "ignored_cy": [{"file": "close.xlsx", "sheet": "EXAMPLE", "why": "a template example"},
                   {"file": "close.xlsx", "sheet": None, "why": "wrongly ignoring a used file"},
                   {"file": "old.pdf", "sheet": None, "why": "last year's"}],
}
SHEETS = {"close.xlsx": {"Open PO", "EXAMPLE"}, "po.pdf": None, "old.pdf": None}


def test_the_map_keeps_only_what_exists_and_says_what_it_dropped():
    m = verify_map(RAW, {"TS-1"}, {"Open PO Report", "Sign Offs"}, SHEETS)
    e1, e2, e3 = m["evidence"]
    assert e1["py_tab"] == "Open PO Report" and e1["cy"] == [{"file": "close.xlsx", "sheet": "Open PO"}]
    assert e2["purpose"] == "ipe" and e2["cy"] == [{"file": "po.pdf", "sheet": None}]
    assert e3["py_tab"] is None and e3["cy"] == []
    assert m["steps"][0]["evidence"] == ["E1", "E2"]                    # E9 was never described
    assert any("No Such Tab" in n for n in m["notes"]) and any("nope.xlsx" in n for n in m["notes"])
    # A file the plan uses is never wholly ignored; a sheet of it can be.
    assert ignored_for_file(m, "close.xlsx") == (False, {"EXAMPLE"})
    assert ignored_for_file(m, "old.pdf") == (True, set())


def test_each_step_is_told_what_last_year_used_and_where_this_years_is():
    m = verify_map(RAW, {"TS-1"}, {"Open PO Report"}, SHEETS)
    plan = plan_for_step(m, "TS-1")
    assert "Open PO report (PY tab 'Open PO Report'). Last year IA used it: POs over $1K" in plan
    assert "close.xlsx / sheet 'Open PO'" in plan
    assert "IPE" in plan and "NOT tested by you" in plan        # the PDF was for completeness and accuracy
    assert plan_for_step(m, "TS-9") == ""


def test_the_planner_sees_ia_text_boxes_and_every_uploaded_sheet(tmp_path: Path):
    from agent.tests.test_mirror import make_py

    py = make_py(tmp_path)
    _book(tmp_path / "close.xlsx", {"Open PO": [["PO Number", "Branch"]], "EXAMPLE": [["Example only"]]})
    _pdf(tmp_path / "po.pdf", "Open Purchase Orders report")
    prompts = []

    class Client:
        class messages:
            @staticmethod
            def create(**kw):
                prompts.append(kw["messages"][0]["content"])

                class B:
                    type, text = "text", json.dumps({"steps": [], "evidence": [], "ignored_cy": []})

                class R:
                    content, usage, stop_reason = [B()], None, "end_turn"

                return R()

    spec = {"control_id": "C", "py_testing_file": py.name, "sample_listing_file": "listing.xlsx",
            "cy_support_files": ["close.xlsx", "po.pdf", "listing.xlsx"],
            "test_steps": [{"test_step_id": "TS-1", "test_step_text": "Inspect the Open PO report"}]}
    m = build_evidence_map(Client(), "m", spec, tmp_path)
    assert m == {"steps": [], "evidence": [], "ignored_cy": [], "notes": [], "external_links": []}
    prompt = prompts[0]
    assert "IA verified that the invoice 9578365" in prompt         # IA's text box, not only cells
    assert "sheet 'EXAMPLE'" in prompt and "Open Purchase Orders report" in prompt
    assert "listing.xlsx" not in prompt                              # the sample listing is not support


def test_a_failed_plan_says_so():
    class Broken:
        class messages:
            @staticmethod
            def create(**kw):
                raise RuntimeError("down")

    from agent.tests.test_mirror import make_py
    import tempfile

    d = Path(tempfile.mkdtemp())
    py = make_py(d)
    spec = {"py_testing_file": py.name, "cy_support_files": [], "test_steps": []}
    assert "failed" in build_evidence_map(Broken(), "m", spec, d)


def test_cy_overview_lists_sheets_and_pdf_text(tmp_path: Path):
    _book(tmp_path / "b.xlsx", {"One": [["a", "b"]], "Two": [["c"]]})
    _pdf(tmp_path / "d.pdf", "Hello report")
    text, sheets = cy_overview(["b.xlsx", "d.pdf"], tmp_path)
    assert sheets == {"b.xlsx": {"One", "Two"}, "d.pdf": None}
    assert "sheet 'One': a | b" in text and "Hello report" in text


def test_hidden_cy_sheets_are_listed_as_hidden_and_read_only_when_the_plan_needs_them(tmp_path: Path):
    from agent.extraction import extract_excel
    from agent.tools import _searchable_text

    wb = openpyxl.Workbook()
    wb.active.title = "Report"
    wb.active.append(["Open PO", "44510"])
    hid = wb.create_sheet("Helper")
    hid.append(["helper value 31337"])
    hid.sheet_state = "hidden"
    wb.save(tmp_path / "b.xlsx")
    text, sheets = cy_overview(["b.xlsx"], tmp_path)
    # Listed, marked hidden: a visible sheet may draw on it (a rec's detail).
    assert sheets == {"b.xlsx": {"Report", "Helper"}} and "sheet 'Helper' (hidden)" in text
    assert not any("31337" in _searchable_text(i) for i in extract_excel(tmp_path / "b.xlsx"))
    assert any("31337" in _searchable_text(i) for i in extract_excel(tmp_path / "b.xlsx", include_hidden={"Helper"}))


def test_the_map_says_what_each_evidence_tabs_cells_hold():
    raw = {**RAW, "evidence": [{**RAW["evidence"][0], "py_cells": "IA_Testing"},
                               {**RAW["evidence"][1], "py_cells": "whatever"}]}
    m = verify_map(raw, {"TS-1"}, {"Open PO Report"}, SHEETS)
    assert [e["py_cells"] for e in m["evidence"]] == ["ia_testing", ""]   # unknown: left for the build's default


def test_the_planner_is_asked_what_each_tabs_cells_hold():
    from agent.evidence_map import MAP_SYSTEM

    assert '"py_cells": "report|ia_testing|both|none"' in MAP_SYSTEM and "never replaced" in MAP_SYSTEM


def test_a_plan_cut_off_for_length_is_retried_with_more_room_streamed(tmp_path: Path):
    # A real run: a large PY's plan ran past 8,000 tokens and every step was
    # tested without it. The retry asks for more room -- streamed, because
    # the SDK refuses a long answer otherwise.
    from agent.tests.test_mirror import make_py

    py = make_py(tmp_path)
    calls = []

    def reply(text, stop):
        class B:
            type = "text"

        b = B()
        b.text = text

        class R:
            content, usage, stop_reason = [b], None, stop
        return R()

    class Stream:
        def __init__(self, kw):
            self.kw = kw

        def __enter__(self):
            return self

        def __exit__(self, *a):
            return False

        def get_final_message(self):
            calls.append(("stream", self.kw["max_tokens"]))
            return reply(json.dumps({"steps": [], "evidence": [], "ignored_cy": []}), "end_turn")

    class Client:
        class messages:
            @staticmethod
            def create(**kw):
                calls.append(("create", kw["max_tokens"]))
                return reply('{"steps": [', "max_tokens")

            @staticmethod
            def stream(**kw):
                return Stream(kw)

    spec = {"py_testing_file": py.name, "cy_support_files": [], "test_steps": []}
    m = build_evidence_map(Client(), "m", spec, tmp_path)
    assert "failed" not in m
    assert calls == [("create", 16_000), ("stream", 32_000)]


def test_last_years_procedures_are_planned_and_handed_to_the_testing():
    from agent.evidence_map import procedures_for_step

    raw = {**RAW, "steps": [{**RAW["steps"][0], "procedures": [
        {"what": "agreed each reconciling item to its supporting tab", "scope": "every item",
         "py_shows": "box on each item; 'Refer tab X, cell Y' beside it"}, {"what": " "}]}]}
    m = verify_map(raw, {"TS-1"}, {"Open PO Report"}, SHEETS)
    assert procedures_for_step(m, "TS-1") == [{"id": "P1", "what": "agreed each reconciling item to its supporting tab",
                                              "scope": "every item",
                                              "py_shows": "box on each item; 'Refer tab X, cell Y' beside it"}]
    plan = plan_for_step(m, "TS-1")
    assert "P1: agreed each reconciling item to its supporting tab [every item]" in plan
    assert "py_procedures" in plan
