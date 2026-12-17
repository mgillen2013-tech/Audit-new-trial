"""Several selections tested one after another, then one workbook or one each."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from agent.intake import build_manifest_from_any_columns, read_excel_rows
from agent.mirror.build import mirror_workpaper
from agent.per_sample import (
    merge_conclusions, merge_evidence_maps, merge_results, one_selection, same_selections_in_every_step, selections,
)
from agent.schemas import SampleItem, SamplePopulationManifest
from agent.tests.test_mirror import Stub, _conclusion, _page, make_py


def _manifests(ids=("1", "2"), steps=("TS-1", "TS-2")):
    return {s: SamplePopulationManifest(test_step_id=s, sample_size=len(ids), samples=[
        SampleItem(sample_id=i, test_step_id=s, identifying_details=f"Job 15008{i}",
                   key_fields={"Selection #": i, "Job": f"15008{i}", "Branch": "Denver"}) for i in ids])
        for s in steps}


def test_the_listing_is_counted_from_its_heading_row(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["DV 134 Phase 1.1 Samples"])
    ws.append([])
    ws.append(["Selection #", "Job", "Branch"])
    ws.append([1, "150083", "Denver"])
    ws.append([2, "150091", "Denver"])
    wb.save(tmp_path / "listing.xlsx")
    rows = read_excel_rows(tmp_path / "listing.xlsx")
    found = selections({"TS-1": build_manifest_from_any_columns(rows, test_step_id="TS-1")})
    assert len(found) == 2                                   # the title line is not a selection
    assert found[0][1].startswith("1 | 150083") and found[1][1].startswith("2 | 150091")


def test_each_selection_is_tested_with_only_its_own_record():
    m = _manifests()
    assert same_selections_in_every_step(m)
    one = one_selection(m, "2")
    assert all(x.sample_size == 1 and x.samples[0].sample_id == "2" for x in one.values())


def test_two_selections_results_merge_into_one_conclusion_per_step():
    a = _conclusion("TS-1", ["1"])
    b = _conclusion("TS-1", ["2"], result="not_satisfied").model_copy(update={"exceptions": ["Approval missing."]})
    merged = merge_conclusions([("1", a), ("2", b)])
    assert merged.conclusion == "not_satisfied"                       # the worst of the two
    assert [r.sample_id for r in merged.sample_results] == ["1", "2"]
    ids = [e.evidence_id for e in merged.evidence_citations]
    assert len(ids) == len(set(ids)) and all(i.startswith(("s1_", "s2_")) for i in ids)   # no clashes
    for attr in merged.attribute_results:                              # every attribute still finds its evidence
        assert set(attr.evidence_ids) <= set(ids)
    assert merged.exceptions == ["Selection 2: Approval missing."]
    assert "Selection 1:" in merged.narrative and "Selection 2:" in merged.narrative


def test_a_step_that_did_not_finish_for_one_selection_is_never_read_as_tested():
    per = [("1", {"TS-1": {"conclusion": _conclusion("TS-1", ["1"])}}),
           ("2", {"TS-1": {"error": "token budget exceeded"}})]
    merged = merge_results(per)["TS-1"]["conclusion"]
    assert merged.conclusion == "insufficient_evidence"
    assert any("Selection 2: this step did not finish" in x for x in merged.exceptions)


def test_the_evidence_plans_are_combined():
    a = {"steps": [], "evidence": [{"id": "E1", "cy": [{"file": "s1.pdf", "sheet": None}]}], "ignored_cy": [], "notes": []}
    b = {"steps": [], "evidence": [{"id": "E1", "cy": [{"file": "s2.pdf", "sheet": None}]}], "ignored_cy": [], "notes": []}
    merged = merge_evidence_maps([a, b])
    assert [c["file"] for c in merged["evidence"][0]["cy"]] == ["s1.pdf", "s2.pdf"]
    assert merge_evidence_maps([{"failed": "x"}]) is None


def test_selections_tested_one_by_one_make_one_workbook_with_a_tab_each(tmp_path: Path):
    py = make_py(tmp_path)
    _page(tmp_path / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
    _page(tmp_path / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
    per = [(i, {s: {"conclusion": _conclusion(s, [i]), "audit_log": []} for s in ("TS-1", "TS-2")})
           for i in ("1", "2")]
    results = merge_results(per)
    spec = {"control_id": "CI.9", "test_steps": [{"test_step_id": s, "test_step_text": s} for s in ("TS-1", "TS-2")],
            "cy_support_files": ["cy_invoice.png", "cy_approval.png"]}
    fields = {"Doc Type": "RX", "Doc#": "9850995", "Invoice Date": "07/01/2026", "Amount": "14945.60",
              "Customer Name": "Berkowski and Associates Inc"}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=2, samples=[
        SampleItem(sample_id=s, test_step_id="TS-1", identifying_details="x", key_fields=dict(fields)) for s in ("1", "2")])}
    out = mirror_workpaper(spec, results, py, tmp_path / "CY.xlsx", tmp_path, manifests, Stub(), "m")
    names = openpyxl.load_workbook(out.path).sheetnames
    assert "1" in names and "2" in names


def test_the_app_tests_each_selection_in_turn_and_builds_one_or_separate_workbooks(tmp_path: Path):
    """The app's own code for a run by selection (its functions, with the
    model's testing stood in for): each run gets one selection, its own files
    plus the shared ones, what is left of the spending cap -- then one
    workbook with a tab per selection, or one workbook each."""
    import ast
    import copy
    import io

    import agent.per_sample as ps
    from agent.build_cy_workpaper import build_cy_workpaper

    src = (Path(__file__).resolve().parents[2] / "cy_testing_app.py").read_text()
    want = {"_stage_selection_files", "_finish_selections", "_build_workpaper", "_run_per_selection"}
    mod = ast.Module(body=[n for n in ast.parse(src).body if isinstance(n, ast.FunctionDef) and n.name in want],
                     type_ignores=[])

    class _St:
        session_state: dict = {}

        def __getattr__(self, name):
            return lambda *a, **k: _St()

        def empty(self):
            return self

    calls = []

    def fake_iter(spec, base_dir, client, model, sample_manifests=None, **kw):
        calls.append((list(spec["cy_support_files"]), [m.samples[0].sample_id for m in sample_manifests.values()],
                      kw["max_run_tokens"]))
        spec["evidence_map"] = {"steps": [], "evidence": [{"id": "E1", "cy": [{"file": spec["cy_support_files"][0],
                                                                               "sheet": None}]}],
                                "ignored_cy": [], "notes": []}
        sid = next(iter(sample_manifests.values())).samples[0].sample_id
        for s in ("TS-1", "TS-2"):
            kw["on_turn"](s, 1, 1000, [])
            yield s, {"conclusion": _conclusion(s, [sid]), "audit_log": []}

    ns = dict(st=_St(), Path=Path, copy=copy, merge_results=ps.merge_results, merge_evidence_maps=ps.merge_evidence_maps,
              one_selection=ps.one_selection, iter_control_results=fake_iter, build_cy_workpaper=build_cy_workpaper,
              MAX_TOOL_ITERATIONS=15, model="m", max_total_tokens=300000, max_run_tokens=5000, ocr_scanned_pages=False,
              _render_evidence_map=lambda e: None, _render_result=lambda a, b: None,
              expand_emails=lambda paths: (list(paths), []))
    exec(compile(mod, "cy_testing_app", "exec"), ns)

    class Up:
        def __init__(self, name, data):
            self.name, self._d = name, data

        def getvalue(self):
            return self._d

    for mode in ("one", "separate"):
        tmp = tmp_path / mode
        tmp.mkdir()
        py = make_py(tmp)
        _page(tmp / "inv.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
        _page(tmp / "app.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
        inv, app = (tmp / "inv.png").read_bytes(), (tmp / "app.png").read_bytes()
        # Both selections upload a different file called invoice.png: kept apart.
        names, shared, _notes = ns["_stage_selection_files"](
            tmp, [[Up("invoice.png", inv)], [Up("invoice.png", app + b"x")]], [Up("approval.png", app)])
        assert names == [["invoice.png"], ["Selection 2 - invoice.png"]] and shared == ["approval.png"]
        fields = {"Doc Type": "RX", "Doc#": "9850995", "Invoice Date": "07/01/2026", "Amount": "14945.60",
                  "Customer Name": "Berkowski and Associates Inc"}
        man = {s: SamplePopulationManifest(test_step_id=s, sample_size=2, samples=[
            SampleItem(sample_id=i, test_step_id=s, identifying_details="x", key_fields=dict(fields)) for i in ("1", "2")])
            for s in ("TS-1", "TS-2")}
        spec = {"control_id": "CI.9", "control_objective_ref": "C", "control_objective_text": "t",
                "py_testing_file": py.name, "cy_support_files": [], "sample_listing_file": "listing.xlsx",
                "test_steps": [{"test_step_id": s, "test_step_text": s} for s in ("TS-1", "TS-2")]}
        calls.clear()
        out = ns["_run_per_selection"](spec, tmp, Stub(), man, [("1", "Job 150083"), ("2", "Job 150091")], names,
                                       shared, mode, None, py.name, "listing.xlsx", None)
        assert [c[1] for c in calls] == [["1", "1"], ["2", "2"]]                      # one selection per run
        assert calls[0][0] == ["invoice.png", "approval.png", "listing.xlsx"]          # own + shared + listing
        assert calls[1][0][0] == "Selection 2 - invoice.png"
        assert [c[2] for c in calls] == [5000, 3000]                                   # one cap for the control
        if mode == "one":
            names_ = openpyxl.load_workbook(io.BytesIO(out["wp_bytes"])).sheetnames
            assert "1" in names_ and "2" in names_
        else:
            assert [o["wp_name"].rsplit(" - ", 1)[1] for _t, o in out["outputs"]] == ["Selection 1.xlsx",
                                                                                      "Selection 2.xlsx"]
            assert all(o["wp_bytes"] for _t, o in out["outputs"])


def test_merging_keeps_each_selections_procedures_coverage_and_rows():
    # A real two-selection run failed at the very end: merging assumed a
    # field ("ties") that this version's procedure records do not have.
    from agent.schemas import ProcedureDone, SampleCoverage

    def full(sid, done):
        return _conclusion("TS-1", [sid]).model_copy(update={
            "py_procedures": [ProcedureDone(procedure_id="P1", done=done, items="1 of 1",
                                            how="" if done == "yes" else "approval email not provided")],
            "sample_coverage": SampleCoverage(total_required=1, total_found=1, missing=[], coverage_pct=100.0,
                                              complete=True),
            "relied_rows": [{"source_file": "MA.xlsm", "sheet": "CTC", "rows": [4, 5] if sid == "1" else [9]}]})

    merged = merge_conclusions([("1", full("1", "yes")), ("2", full("2", "partly"))])
    (p1,) = merged.py_procedures
    assert p1.done == "partly" and "Selection 1: 1 of 1" in p1.items and "Selection 2:" in p1.how
    assert merged.sample_coverage.total_required == 2 and merged.sample_coverage.complete
    assert merged.relied_rows == [{"source_file": "MA.xlsm", "sheet": "CTC", "rows": [4, 5, 9]}]
