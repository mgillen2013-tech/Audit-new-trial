"""The mirror engine: a CY workpaper made by editing a copy of the PY.

The fixture PY is built to the grammar shared by every real PY seen so
far (CI.9, MAR.17, AP.156): a lead tab with one description box, a tab per
selection with headings and a data row, exhibit slots with red frames,
tickmark label + box pairs, and one conclusion box per test step in the
house style ("Test Step 1: ... / Test Satisfied."). Real PYs are never
committed; this reproduces their structure, not their content.
"""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageDraw, ImageFont

from agent.mirror.build import mirror_workpaper
from agent.mirror.inventory import build_inventory
from agent.ooxml import ooxml_utils as ox
from agent.schemas import ConclusionOutput, ModelMetadata, SampleItem, SamplePopulationManifest

RED_BOLD = '<a:rPr lang="en-US" sz="1000" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>'
PLAIN = '<a:rPr lang="en-US" sz="1000"/>'


def _anchor(sid: int, name: str, c0: int, r0: int, c1: int, r1: int, body: str, *, txbox: bool, outline: bool = True) -> str:
    ln = '<a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>' if outline else ""
    tx = ' txBox="1"' if txbox else ""
    return (f"<xdr:twoCellAnchor><xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0}</xdr:row>"
            f"<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff>"
            f"<xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr>"
            f'<xdr:cNvPr id="{sid}" name="{name}"/><xdr:cNvSpPr{tx}/></xdr:nvSpPr>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
            f"</a:prstGeom><a:noFill/>{ln}</xdr:spPr><xdr:txBody><a:bodyPr vertOverflow=\"clip\" wrap=\"square\"/>"
            f"<a:lstStyle/>{body}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>")


def _p(*runs: tuple[str, str]) -> str:
    if not runs:
        return '<a:p><a:endParaRPr lang="en-US" sz="1000"/></a:p>'
    return "<a:p>" + "".join(f"<a:r>{r}<a:t>{t}</a:t></a:r>" for r, t in runs) + "</a:p>"


def _page(path: Path, lines: list[str]) -> Path:
    im = Image.new("RGB", (900, 500), "white")
    d = ImageDraw.Draw(im)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 34)
    except OSError:
        font = ImageFont.load_default()
    for i, line in enumerate(lines):
        d.text((40, 40 + i * 70), line, fill="black", font=font)
    im.save(path)
    return path


def make_py(tmp: Path, picture_cells=("A4", "H4")) -> Path:
    """A PY shaped like CI.9: lead tab + tab '1'."""
    wb = openpyxl.Workbook()
    lead = wb.active
    lead.title = "IA Lead"
    lead["A1"] = " "
    sel = wb.create_sheet("1")
    heads = ["Doc Type", "Doc#", "Invoice Date", "Amount", "Customer Name"]
    sel.append(heads)
    sel.append(["RX", "9578365", "11/05/2025", 17025.40, "Kentucky Exposition Center"])
    for c in "ABCDE":
        sel.column_dimensions[c].width = 18
    py_invoice = _page(tmp / "py_invoice.png", ["INVOICE", "Invoice 9578365", "Total 17,025.40"])
    py_approval = _page(tmp / "py_approval.png", ["APPROVAL", "Approved by Ryan Capito", "on 11/04/2025"])
    sel.add_image(XLImage(str(py_invoice)), picture_cells[0])
    sel.add_image(XLImage(str(py_approval)), picture_cells[1])
    path = tmp / "PY.xlsx"
    wb.save(path)

    work = tmp / "py_work"
    ox.extract_template(str(path), str(work))
    sheets = ox.resolve_sheets(str(work))
    sel_rels = (work / "xl" / "worksheets" / "_rels" / f"sheet{sheets['1']}.xml.rels").read_text()
    sel_drawing = re.search(r"drawings/(drawing\d+\.xml)", sel_rels).group(1)
    dpath = work / "xl" / "drawings" / sel_drawing
    xml = dpath.read_text()
    root = re.search(r"<((?:\w+:)?wsDr)\b[^>]*>", xml)
    for prefix, uri in (("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"),
                        ("a", "http://schemas.openxmlformats.org/drawingml/2006/main")):
        if f"xmlns:{prefix}=" not in root.group(0):
            xml = xml.replace(root.group(0), root.group(0)[:-1] + f' xmlns:{prefix}="{uri}">', 1)
            root = re.search(r"<((?:\w+:)?wsDr)\b[^>]*>", xml)
    shapes = "".join([
        # frames exactly around the two pictures are added below once their extents are known
        _anchor(101, "TextBox 1", 13, 3, 20, 10, _p((RED_BOLD, "Test Step 1: "), (PLAIN, "IA verified that the invoice 9578365 was approved by Ryan Capito on 11/04/2025 prior to payment.")) + _p() + _p((RED_BOLD, "Test Satisfied.")), txbox=True),
        _anchor(102, "TextBox 2", 13, 11, 20, 16, _p((RED_BOLD, "Test Step 2: "), (PLAIN, "IA agreed the invoice total of $17,025.40 to E1. See TM1.")) + _p() + _p((RED_BOLD, "Test Satisfied.")), txbox=True),
        _anchor(103, "TextBox 3", 13, 17, 20, 20, _p((RED_BOLD, "Note: "), (PLAIN, "A credit memo of $679.40 was issued in the prior year.")), txbox=True),
        _anchor(104, "TextBox 4", 5, 8, 6, 9, _p((RED_BOLD, "TM1")), txbox=True),
        _anchor(105, "Rectangle 5", 3, 8, 5, 9, _p(), txbox=False),
    ])
    xml = re.sub(r"(</(?:\w+:)?wsDr>)", lambda m: shapes + m.group(1), xml, count=1)
    dpath.write_text(xml)

    lead_drawing = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                    + _anchor(201, "TextBox 1", 1, 1, 10, 15,
                              _p((RED_BOLD, "Control Description: "), (PLAIN, "Invoices over $5,000 are approved."))
                              + _p() + _p((RED_BOLD, "Test Steps:")) + _p((PLAIN, "1. Verify approval."))
                              + _p((PLAIN, "2. Agree invoice total to E1.")) + _p()
                              + _p((RED_BOLD, "Test Step References:")) + _p((PLAIN, "Refer to Tab '1'.")), txbox=True)
                    + "</xdr:wsDr>")
    (work / "xl" / "drawings" / "drawing90.xml").write_text(lead_drawing)
    rels_dir = work / "xl" / "worksheets" / "_rels"
    (rels_dir / f"sheet{sheets['IA Lead']}.xml.rels").write_text(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
        'Target="../drawings/drawing90.xml"/></Relationships>')
    lead_sheet = work / "xl" / "worksheets" / f"sheet{sheets['IA Lead']}.xml"
    lx = lead_sheet.read_text()
    if "xmlns:r=" not in lx.split(">", 2)[1]:
        lx = lx.replace("<worksheet ", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ', 1)
    lead_sheet.write_text(lx.replace("</worksheet>", '<drawing r:id="rIdL"/></worksheet>'))
    ct = (work / "[Content_Types].xml").read_text()
    (work / "[Content_Types].xml").write_text(ct.replace("</Types>", '<Override PartName="/xl/drawings/drawing90.xml" '
                                                          'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'))
    # Frames: outlines exactly over each picture.
    inv = build_inventory(str(work))
    tab = next(t for t in inv.tabs if t.name == "1")
    xml = dpath.read_text()
    frames = "".join(
        f'<xdr:absoluteAnchor><xdr:pos x="{p.box.x}" y="{p.box.y}"/><xdr:ext cx="{p.box.cx}" cy="{p.box.cy}"/>'
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{300 + i}" name="Rectangle frame {i}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
        f'<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:solidFill><a:srgbClr val="FF0000"/>'
        f'</a:solidFill></a:ln></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>'
        for i, p in enumerate(tab.by_kind("picture")))
    dpath.write_text(re.sub(r"(</(?:\w+:)?wsDr>)", lambda m: frames + m.group(1), xml, count=1))
    ox.repackage(str(work), str(path))
    return path


def _conclusion(step: str, sample_ids: list[str], result="satisfied") -> ConclusionOutput:
    return ConclusionOutput(
        test_step_id=step, control_objective_ref="CO", conclusion=result, narrative=f"{step} {result}.",
        evidence_citations=[
            {"evidence_id": f"e{i}{s}", "source_file": f, "location": "p.1", "quote_or_summary": q,
             "relevance": "r", "sample_id": s}
            for s in sample_ids
            for i, (f, q) in enumerate([("cy_invoice.png", "Invoice 9850995 total 14,945.60"),
                                        ("cy_approval.png", "Approved by Jane Doe on 06/20/2026")])
        ],
        procedures_performed=["inspection"],
        sample_results=[{"sample_id": s, "conclusion": result} for s in sample_ids],
        attribute_results=[{"attribute": "approval", "sample_id": s, "result": result,
                            "value_observed": "Jane Doe 06/20/2026; total 14,945.60",
                            "evidence_ids": [f"e0{s}", f"e1{s}"]} for s in sample_ids],
        exceptions=[], additional_support_requests=[], confidence="high", confidence_rationale="c",
        conclusion_basis="CY evidence direct",
        sample_coverage=None,
        model_metadata=ModelMetadata(model="m", prompt_version="v1", timestamp="t", tool_call_count=1),
    )


class Stub:
    """Stands in for the model with fixed, sensible answers: it reads the
    structure from the tab names it is shown, puts CY facts into the PY's
    wording, exhibits by role, TM1 (and its box) onto the CY total, and
    compares support."""

    def __init__(self, reply=None, structure=None, anchor="14,945.60", relocate_answer="",
                 paste_everything=False):
        self.prompts: list[str] = []
        self.reply = reply
        self.structure = structure
        self.anchor = anchor
        self.relocate_answer = relocate_answer
        self.paste_everything = paste_everything
        self.messages = self

    def create(self, **kw):
        user, system = kw["messages"][0]["content"], kw["system"]
        self.prompts.append(user)
        if "reviewing a CY SOX workpaper" in system:
            text = '{"flags": []}'
        elif "A tickmark has to be drawn" in system:
            text = json.dumps({"text": self.relocate_answer})
        elif "work out how" in system:
            text = json.dumps(self.structure or self._structure(user))
        elif self.reply is not None:
            text = self.reply
        else:
            plan = self._edit(user, self.anchor)
            # A model that pastes every exhibit as an "extra" on every tab --
            # what a real run did on the lead sheet.
            if self.paste_everything:
                plan["extra_exhibits"] = re.findall(r"^- (X\d+): ", user, re.M)
            text = json.dumps(plan)

        class _B:
            type = "text"

        b = _B()
        b.text = text

        class _R:
            content = [b]
            usage = None

        return _R()

    @staticmethod
    def _structure(user: str) -> dict:
        tabs = re.findall(r"^TAB '(.+?)':", user, re.M)
        n = int(re.search(r"CY: (\d+) selection", user).group(1))
        kinds = [{"name": t, "kind": "selection" if t.isdigit() else "edit"} for t in tabs]
        groups = [{"py_id": t, "tabs": [t]} for t in tabs if t.isdigit()]
        return {"tabs": kinds, "py_selections": groups,
                "selection_rows": [{"tab": g["tabs"][0], "header_row": 1, "data_rows": [2]} for g in groups],
                "selection_table": None, "population": None,
                "cy_tab_names": [[str(i + 1)] for i in range(n)], "notes": []}

    @staticmethod
    def _edit(user: str, anchor: str = "14,945.60") -> dict:
        elements, pictures, support = [], [], []
        for m in re.finditer(r"^- (\S+) \[(\w+)\] '([^']*)'(.*)$", user, re.M):
            eid, kind, rest = m.group(1), m.group(2), m.group(4)
            block = user[m.end():].split("\n- ")[0]
            paras = [line[6:] for line in block.splitlines() if line.startswith("    | ")]
            if kind == "picture":
                x = "X1" if "INVOICE" in rest.upper() else "X2"
                pictures.append({"id": eid, "exhibit": x})
                support.append({"py_ref": eid, "py_document": "invoice" if x == "X1" else "approval",
                                "cy_exhibit": x, "match": "same"})
            elif kind == "text" and "".join(paras) == "<s0>TM1</s0>":
                elements.append({"id": eid, "action": "place", "on": {"beside": "105"}})
            elif kind == "outline":
                elements.append({"id": eid, "action": "place", "on": {"exhibit": "X1", "anchor": anchor}})
            elif kind == "text" and any("credit memo" in p for p in paras):
                elements.append({"id": eid, "action": "remove"})
            elif kind == "text" and paras:
                new = [p.replace("9578365", "9850995").replace("Ryan Capito", "Jane Doe")
                       .replace("11/04/2025", "06/20/2026").replace("$17,025.40", "$14,945.60") for p in paras]
                elements.append({"id": eid, "action": "replace", "paragraphs": new})
        tickmarks = [{"label": "TM1", "element": "104", "box": "105", "marks": "invoice total on X1",
                      "referenced_by": ["102"]}] if "'TextBox 4'" in user else []
        return {"elements": elements, "pictures": pictures, "extra_exhibits": [], "cells": [],
                "support": support, "tickmarks": tickmarks, "notes": []}


def _run(tmp: Path, *, samples=("1",), steps=("TS-1", "TS-2"), stub=None, listing=None, extra_support=(),
         picture_cells=("A4", "H4"), summary=False, py=None):
    py = py or make_py(tmp, picture_cells)
    _page(tmp / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
    _page(tmp / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
    results = {s: {"conclusion": _conclusion(s, list(samples)), "audit_log": []} for s in steps}
    fields = listing or {"Doc Type": "RX", "Doc#": "9850995", "Invoice Date": "07/01/2026",
                         "Amount": "14945.60", "Customer Name": "Berkowski and Associates Inc"}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=len(samples), samples=[
        SampleItem(sample_id=s, test_step_id="TS-1", identifying_details="x", key_fields=dict(fields)) for s in samples])}
    for name in extra_support:
        _page(tmp / name, ["REMITTANCE", "Payment 14,945.60"])
    spec = {"control_id": "CI.9", "test_steps": [{"test_step_id": s, "test_step_text": s} for s in steps],
            "cy_support_files": ["cy_invoice.png", "cy_approval.png", *extra_support]}
    stub = stub or Stub()
    out = mirror_workpaper(spec, results, py, tmp / "CY.xlsx", tmp, manifests, stub, "m",
                           summary_rows_fn=(lambda names: []) if summary else None)
    return py, out, stub


# --------------------------------------------------------------------------


def test_the_inventory_reads_the_py_grammar(tmp_path: Path):
    py = make_py(tmp_path)
    work = tmp_path / "w"
    ox.extract_template(str(py), str(work))
    inv = build_inventory(str(work))
    roles = {t.name: t.role for t in inv.tabs}
    assert roles == {"IA Lead": "lead", "1": "selection"}
    tab = next(t for t in inv.tabs if t.name == "1")
    kinds = sorted(i.kind for i in tab.items)
    assert kinds.count("picture") == 2 and kinds.count("frame") == 2
    # Physical kinds only: the "TM1" label is just a text shape, the box an outline.
    assert kinds.count("text") == 4 and kinds.count("outline") == 1
    conclusion = next(i for i in tab.items if i.name == "TextBox 1")
    # Formatting kept as style classes: the bold red label is one class, the prose another.
    first = conclusion.paragraphs[0].runs
    assert first[0][1] == "Test Step 1: " and tab.styles[first[0][0]].bold
    assert not tab.styles[first[1][0]].bold


def test_the_cy_file_is_the_py_with_only_the_facts_changed(tmp_path: Path):
    py, out, stub = _run(tmp_path)
    wb = openpyxl.load_workbook(out.path)
    assert wb.sheetnames == ["Follow Up", "IA Lead", "1"]
    sel = wb["1"]
    # Data row: each CY value under its heading; nothing of last year's left.
    assert [c.value for c in sel[1]][:5] == ["Doc Type", "Doc#", "Invoice Date", "Amount", "Customer Name"]
    # The PY cell decides the kind: the PY held these as text, so CY is text;
    # the PY amount was a number, so CY's is a number (its format applies).
    assert sel["B2"].value == "9850995" and sel["E2"].value == "Berkowski and Associates Inc"
    assert sel["C2"].value == "07/01/2026"
    assert sel["D2"].value == pytest.approx(14945.60)
    wb.close()

    work = tmp_path / "out_w"
    ox.extract_template(str(out.path), str(work))
    assert ox.package_problems(str(work)) == []
    cy = next(t for t in build_inventory(str(work)).tabs if t.name == "1")
    pyw = tmp_path / "py_w2"
    ox.extract_template(str(py), str(pyw))
    pyt = next(t for t in build_inventory(str(pyw)).tabs if t.name == "1")

    # Conclusion boxes: same boxes, same place, same formatting, CY facts.
    for name in ("TextBox 1", "TextBox 2"):
        a = next(i for i in pyt.items if i.name == name)
        b = next(i for i in cy.items if i.name == name)
        assert (a.box.x, a.box.y, a.box.cx, a.box.cy) == (b.box.x, b.box.y, b.box.cx, b.box.cy)
        assert [p.text == "" for p in a.paragraphs] == [p.text == "" for p in b.paragraphs]
        assert b.paragraphs[0].runs[0][1] == a.paragraphs[0].runs[0][1]  # "Test Step N: " label kept
        assert cy.styles[b.paragraphs[0].runs[0][0]].bold
    step1 = next(i for i in cy.items if i.name == "TextBox 1").text
    assert "Jane Doe" in step1 and "06/20/2026" in step1 and "Ryan Capito" not in step1
    # The PY-only note was removed, not left to mislead.
    assert not any(i.name == "TextBox 3" for i in cy.items)

    # Exhibits: CY pages in the PY's slots, each with its frame resized to it.
    pics = cy.by_kind("picture")
    assert len(pics) == 2
    for p in pics:
        slot = next(s for s in pyt.by_kind("picture") if abs(s.box.x - p.box.x) < 10 and abs(s.box.y - p.box.y) < 10)
        assert p.box.cx <= slot.box.cx + 1 and p.box.cy <= slot.box.cy + 1
    assert len(cy.by_kind("frame")) == 2

    # TM1: the PY's own label and box, moved onto the CY total; label beside it.
    label = next(i for i in cy.by_kind("text") if i.text == "TM1")
    box = cy.by_kind("outline")[0]
    invoice = next(p for p in pics if p.box.x < 2_000_000)
    assert invoice.box.x <= box.box.x and box.box.right <= invoice.box.right + 100_000
    assert not label.box.overlaps(box.box)


def test_one_tab_per_selection_never_per_test_step(tmp_path: Path):
    # Three test steps, one selection: ONE tab. A real output made three.
    _py, out, _s = _run(tmp_path, steps=("TS-1", "TS-2", "TS-3"))
    assert openpyxl.load_workbook(out.path).sheetnames == ["Follow Up", "IA Lead", "1"]


def test_more_selections_than_py_tabs_copy_the_whole_py_tab(tmp_path: Path):
    _py, out, _s = _run(tmp_path, samples=("1", "2"))
    assert openpyxl.load_workbook(out.path).sheetnames == ["Follow Up", "IA Lead", "1", "2"]
    work = tmp_path / "w2"
    ox.extract_template(str(out.path), str(work))
    tabs = {t.name: t for t in build_inventory(str(work)).tabs}
    # Tab 2 is a full copy of the PY tab -- conclusion boxes and all -- edited.
    assert {"TextBox 1", "TextBox 2"} <= {i.name for i in tabs["2"].by_kind("text")}
    assert ox.package_problems(str(work)) == []


def test_a_failed_model_call_keeps_the_py_text_and_says_so(tmp_path: Path):
    _py, out, _s = _run(tmp_path, stub=Stub(reply="not json at all"))
    assert any("did not return JSON" in n for n in out.notes)
    # The PY text is still there, unchanged -- nothing deleted on failure.
    wb = openpyxl.load_workbook(out.path)
    assert "1" in wb.sheetnames
    work = tmp_path / "w3"
    ox.extract_template(str(out.path), str(work))
    assert ox.package_problems(str(work)) == []


def test_py_facts_left_in_cy_text_are_flagged(tmp_path: Path):
    lazy = Stub()
    original = lazy.create

    def keep_py_name(**kw):
        r = original(**kw)
        r.content[0].text = r.content[0].text.replace("Jane Doe", "Ryan Capito").replace("$14,945.60", "$17,025.40")
        return r

    lazy.create = keep_py_name
    _py, out, _s = _run(tmp_path, stub=lazy)
    issues = " ".join(f.issue for f in out.flags)
    # The PY amount is certain (a number); the PY person is a candidate the
    # final model pass judges -- the stand-in passes everything, so it shows
    # here only as the amount.
    assert "17025.4" in issues


def test_a_listing_matching_no_py_heading_leaves_the_py_headings_alone(tmp_path: Path):
    _py, out, _s = _run(tmp_path, listing={"Foo": "1", "Bar": "2"})
    sel = openpyxl.load_workbook(out.path)["1"]
    assert sel["A1"].value == "Doc Type"  # the PY's heading, untouched
    assert any(f.severity == "high" and "none of the PY tab's column headings" in f.issue for f in out.flags)


def test_the_joint_falls_back_when_the_mirror_engine_fails(tmp_path: Path):
    from agent.build_cy_workpaper import build_cy_workpaper

    py = make_py(tmp_path)
    _page(tmp_path / "cy_invoice.png", ["Invoice 9850995"])
    _page(tmp_path / "cy_approval.png", ["Approved"])

    class Broken:
        class messages:
            @staticmethod
            def create(**_kw):
                raise RuntimeError("boom")

    results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1"]), "audit_log": []}}
    spec = {"control_id": "CI.9", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "x"}]}
    outcome = build_cy_workpaper(spec, results, py.name, tmp_path / "o", support_dir=tmp_path,
                                 mirror_client=Broken(), mirror_model="m")
    # A failed call is not a failed build: the PY copy is still made, PY
    # text kept, and the failure reported.
    assert outcome.path.exists()
    assert any("call failed" in w or "structure read failed" in w for w in outcome.warnings) or not outcome.mirrored_py



def test_a_py_with_two_tabs_per_selection_keeps_that_shape(tmp_path: Path):
    # The PY documents selection 1 on two tabs ("1a" invoice, "1b" approval).
    # The model reads that; each CY selection gets the same pair.
    py = make_py(tmp_path)
    wb = openpyxl.load_workbook(py)  # openpyxl drops shapes; fine for a structure test
    wb["1"].title = "1a"
    wb.copy_worksheet(wb["1a"]).title = "1b"
    wb.save(py)
    structure = {
        "tabs": [{"name": "IA Lead", "kind": "edit"}, {"name": "1a", "kind": "selection"},
                 {"name": "1b", "kind": "selection"}],
        "py_selections": [{"py_id": "1", "tabs": ["1a", "1b"]}],
        "selection_rows": [{"tab": "1a", "header_row": 1, "data_rows": [2]},
                           {"tab": "1b", "header_row": 1, "data_rows": [2]}],
        "selection_table": None, "population": None,
        "cy_tab_names": [["1a", "1b"], ["2a", "2b"]], "notes": [],
    }
    _page(tmp_path / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
    _page(tmp_path / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe"])
    results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1", "2"]), "audit_log": []}}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=2, samples=[
        SampleItem(sample_id=s, test_step_id="TS-1", identifying_details="x",
                   key_fields={"Doc Type": "RX", "Doc#": f"98509{s}"}) for s in ("1", "2")])}
    out = mirror_workpaper({"control_id": "X", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "x"}]},
                           results, py, tmp_path / "CY.xlsx", tmp_path, manifests, Stub(structure=structure), "m")
    names = openpyxl.load_workbook(out.path).sheetnames
    assert names[-4:] == ["1a", "1b", "2a", "2b"]
    assert out.tab_names == {"1": "1a", "2": "2a"}


def test_an_unusable_structure_reading_falls_back_and_says_so(tmp_path: Path):
    _py, out, _s = _run(tmp_path, stub=Stub(structure={"tabs": [], "py_selections": []}))
    assert any(f.item == "structure" and "inferred from tab names" in f.issue for f in out.flags)
    assert "1" in openpyxl.load_workbook(out.path).sheetnames


def test_the_support_check_lists_each_py_document_against_cy(tmp_path: Path):
    _py, out, _s = _run(tmp_path)
    assert {s["py_document"] for s in out.support} == {"invoice", "approval"}


def test_the_checks_are_reported_but_not_written_into_the_workpaper(tmp_path: Path):
    # The reviewer asked for the workpaper to carry only the workpaper: the
    # checks come back to the app, and no check tab is added to the file.
    _py, out, _s = _run(tmp_path, listing={"Foo": "1", "Bar": "2"})
    assert out.flags and out.support
    names = openpyxl.load_workbook(out.path).sheetnames
    assert "Mirror Check" not in names and "Support Check" not in names


def test_dates_are_found_in_any_format():
    from agent.mirror.verify import _dates

    assert _dates("approved December 2, 2025") == {"2025-12-02"}
    assert _dates("on 12/02/2025 and 2-Dec-25") == {"2025-12-02"}


def test_an_uploaded_cy_population_replaces_the_py_population(tmp_path: Path):
    py = make_py(tmp_path)
    wb = openpyxl.load_workbook(py)
    pop = wb.create_sheet("Population")
    pop.append(["Doc#", "Amount"])
    for i in range(5):
        pop.append([f"PY-{i}", 100 + i])
    wb.save(py)
    structure = {
        "tabs": [{"name": "IA Lead", "kind": "edit"}, {"name": "1", "kind": "selection"},
                 {"name": "Population", "kind": "population"}],
        "py_selections": [{"py_id": "1", "tabs": ["1"]}],
        "selection_rows": [{"tab": "1", "header_row": 1, "data_rows": [2]}],
        "selection_table": None, "population": {"tab": "Population", "header_row": 1},
        "cy_tab_names": [["1"]], "notes": [],
    }
    _page(tmp_path / "cy_invoice.png", ["Invoice 9850995"])
    _page(tmp_path / "cy_approval.png", ["Approved"])
    results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1"]), "audit_log": []}}
    out = mirror_workpaper({"control_id": "X", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "x"}]},
                           results, py, tmp_path / "CY.xlsx", tmp_path, None, Stub(structure=structure), "m",
                           population_records=[{"Doc#": "CY-1", "Amount": 7}, {"Doc#": "CY-2", "Amount": 8}])
    rows = [r for r in openpyxl.load_workbook(out.path)["Population"].iter_rows(values_only=True) if any(r)]
    assert rows == [("Doc#", "Amount"), ("CY-1", 7), ("CY-2", 8)]
    assert not any(f.found_by == "PY data" and f.tab == "Population" for f in out.flags)



# --------------------------------------------------------------------------
# Tickmarks cited in text must be on the evidence
# --------------------------------------------------------------------------


def test_a_cited_tickmark_on_the_evidence_raises_nothing(tmp_path: Path):
    _py, out, _s = _run(tmp_path)
    assert not [f for f in out.flags if f.found_by == "tickmarks"], [f.issue for f in out.flags]


def test_a_cited_tickmark_that_could_not_be_placed_is_flagged_high(tmp_path: Path):
    # "See TM1." stays in the text, but the value is not on the page and the
    # second look finds nothing either.
    _py, out, _s = _run(tmp_path, stub=Stub(anchor="99,999.99", relocate_answer=""))
    hits = [f for f in out.flags if f.found_by == "tickmarks"]
    assert hits and hits[0].severity == "high" and "TM1" in hits[0].issue


def test_a_second_look_recovers_a_value_written_differently(tmp_path: Path):
    # Asked for "14945.60"; the page says "14,945.60". The second look reads
    # the page lines and returns the exact text, and the tickmark is placed.
    _py, out, stub = _run(tmp_path, stub=Stub(anchor="14945.6O", relocate_answer="14,945.60"))
    assert any("second look" in n for n in out.notes)
    assert not [f for f in out.flags if f.found_by == "tickmarks"]
    assert any("VALUE WANTED: 14945.6O" in p for p in stub.prompts)


def test_the_pys_cited_marks_are_read_from_the_py_whatever_their_style(tmp_path: Path):
    from agent.mirror.verify import py_cited_labels

    py = make_py(tmp_path)
    work = tmp_path / "w"
    ox.extract_template(str(py), str(work))
    # TextBox 4 says "TM1" and TextBox 2 cites it ("See TM1.") -- found from
    # the PY's own text, with no list of tickmark styles.
    assert py_cited_labels(build_inventory(str(work)).tabs) == {"TM1"}


def test_citations_are_matched_as_whole_tokens():
    from agent.mirror.verify import _cites

    assert _cites("See TM 2 and Note.", "TM 2") and _cites("Refer to TM2.", "TM2")
    assert not _cites("See TM 22.", "TM 2") and not _cites("ATM2X", "TM2")
    # Marks keep their capitals; ordinary words do not cite them.
    assert not _cites("a credit memo was issued", "A") and _cites("A - invoice agrees", "A")



# --------------------------------------------------------------------------
# Support is not duplicated
# --------------------------------------------------------------------------


def _pictures_on(path: Path, tab: str, tmp: Path) -> int:
    work = tmp / f"pics_{tab}"
    ox.extract_template(str(path), str(work))
    t = next(t for t in build_inventory(str(work)).tabs if t.name == tab)
    return len(t.by_kind("picture"))


def test_support_is_never_pasted_onto_a_tab_where_the_py_had_no_evidence(tmp_path: Path):
    # A real run duplicated the whole support pack onto the lead sheet.
    _py, out, _s = _run(tmp_path, stub=Stub(paste_everything=True))
    assert _pictures_on(out.path, "IA Lead", tmp_path) == 0
    assert any("PY had no evidence on this tab" in n for n in out.notes)


def test_each_document_is_shown_once_across_selection_tabs(tmp_path: Path):
    # Two selections, and a model that pastes every exhibit everywhere: each
    # extra page is shown on one tab only.
    # A third, uncited support page is offered to both selections.
    _py, out, _s = _run(tmp_path, samples=("1", "2"), stub=Stub(paste_everything=True),
                        extra_support=("cy_remittance.png",))
    one, two = _pictures_on(out.path, "1", tmp_path), _pictures_on(out.path, "2", tmp_path)
    # The PY's two slots are filled on both tabs (that mirrors the PY); the
    # extra page is shown once, not on both.
    assert one + two == 5, (one, two)
    assert any("already shown on another tab" in n for n in out.notes)
    assert not any(f.found_by == "placement" and "shown on" in f.issue and "IA Lead" in f.tab for f in out.flags)


# --- extra CY exhibits follow the PY's grid, never one long column --------

_IN = 914_400


def _slot(x, y, w=5, h=6):
    """A box in inches: left, top, width, height."""
    from agent.ooxml.layout import Slot
    return Slot(int(x * _IN), int(y * _IN), int(w * _IN), int(h * _IN))


def test_extras_beside_a_single_py_picture_go_side_by_side():
    # A PY that showed one picture: extra pages used to stack in one column
    # under it. They go across, starting beside it.
    from agent.mirror.apply import continue_grid

    cells = continue_grid([_slot(6, 1)], [], 3)
    assert cells[0].y == _slot(6, 1).y and cells[0].x > _slot(6, 1).x  # beside the PY picture
    assert len({c.x for c in cells}) == 2  # two columns, not one


def test_extras_reuse_the_pys_column_positions():
    from agent.mirror.apply import continue_grid

    py = [_slot(6, 1), _slot(11.5, 1.3)]  # a row of two, tops not exactly level
    cells = continue_grid(py, [], 2)
    assert [c.x for c in cells] == [py[0].x, py[1].x]
    assert all(c.y > max(p.bottom for p in py) for c in cells)


def test_extras_fill_the_free_places_in_the_pys_last_row_first():
    from agent.mirror.apply import continue_grid

    py = [_slot(0, 1), _slot(5.5, 1), _slot(11, 1), _slot(0, 8)]
    cells = continue_grid(py, [], 3)
    assert [(c.x, c.y) for c in cells[:2]] == [(py[1].x, py[3].y), (py[2].x, py[3].y)]
    assert cells[2].x == py[0].x and cells[2].y > py[3].bottom


def test_extras_never_sit_on_another_element():
    from agent.mirror.apply import continue_grid

    py = [_slot(0, 1), _slot(5.5, 1)]
    legend = _slot(0, 7.2, 12, 2)  # e.g. a tickmark legend under the pictures
    cells = continue_grid(py, [legend], 4)
    assert not any(c.overlaps(legend) or any(c.overlaps(o) for o in cells if o is not c) for c in cells)


def test_extra_support_pages_are_laid_out_across_on_a_real_tab(tmp_path: Path):
    # End to end: a PY with one picture per row, and a model that adds
    # every extra page to the selection tab. A real run laid those pages out
    # in a single column; they must come out side by side.
    _py, out, _s = _run(tmp_path, stub=Stub(paste_everything=True), picture_cells=("A4", "A40"),
                        extra_support=("cy_remittance.png", "cy_po.png", "cy_receipt.png"))
    work = tmp_path / "grid_check"
    ox.extract_template(str(out.path), str(work))
    tab = next(t for t in build_inventory(str(work)).tabs if t.name == "1")
    xs = [p.box.x for p in tab.by_kind("picture") if p.box.y > min(q.box.bottom for q in tab.by_kind("picture"))]
    assert len(set(xs)) >= 2, xs


# --- last year's content never passes for this year's ---------------------


class FailingEdits(Stub):
    """The edit call for one tab fails `times` times (bad JSON); every
    other call answers normally."""

    def __init__(self, tab: str, times: int, **kw):
        super().__init__(**kw)
        self.tab, self.times, self.edit_calls = tab, times, 0

    def create(self, **kw):
        user = kw["messages"][0]["content"]
        if user.startswith(f"PY TAB {self.tab!r}"):
            self.edit_calls += 1
            if self.times > 0:
                self.times -= 1

                class _B:
                    type, text = "text", "sorry, no JSON here"

                class _R:
                    content, usage = [_B()], None

                return _R()
        return super().create(**kw)


def _tab_colours(path: Path) -> dict[str, str | None]:
    wb = openpyxl.load_workbook(path)
    return {ws.title: (ws.sheet_properties.tabColor.rgb if ws.sheet_properties.tabColor else None)
            for ws in wb.worksheets}


def test_a_failed_tab_edit_is_retried_once(tmp_path: Path):
    stub = FailingEdits("1", times=1)
    _py, out, _s = _run(tmp_path, stub=stub)
    assert stub.edit_calls == 2
    assert _tab_colours(out.path)["1"] is None
    assert not any("NOT UPDATED" in f.issue for f in out.flags)
    assert any("succeeded on retry" in n for n in out.notes)


def test_a_tab_whose_edit_fails_is_red_and_listed_first_on_the_summary(tmp_path: Path):
    # A real run left two of five selection tabs as last year's testing,
    # with nothing in the workbook saying so.
    _py, out, _s = _run(tmp_path, stub=FailingEdits("1", times=2), summary=True)
    assert _tab_colours(out.path)["1"] == "FFFF0000"
    assert any(f.severity == "high" and f.tab == "1" and "NOT UPDATED" in f.issue for f in out.flags)
    summary = openpyxl.load_workbook(out.path)["Summary"]
    first = [c.value for c in summary[3]]
    assert first[0] == "NOT UPDATED: tab 1" and first[3] == "Not updated"
    assert "edit failed" in first[2]


def test_without_an_evidence_plan_py_tabs_with_ia_notes_are_kept_empty_and_flagged(tmp_path: Path):
    # No evidence map (the planning call failed): a PY evidence tab carrying
    # IA's notes is kept by name but emptied of last year's content, coloured
    # amber, listed on the Follow Up tab, and the missing plan is flagged.
    py = make_py(tmp_path)
    work = tmp_path / "py_two"
    ox.extract_template(str(py), str(work))
    ox.clone_sheet(str(work), ox.resolve_sheets(str(work))["1"], "2", keep_drawing=True)
    py2 = tmp_path / "PY2.xlsx"
    ox.repackage(str(work), str(py2))
    structure = {"tabs": [{"name": "IA Lead", "kind": "edit"}, {"name": "1", "kind": "selection"},
                          {"name": "2", "kind": "py_evidence"}],
                 "py_selections": [{"py_id": "1", "tabs": ["1"]}],
                 "selection_rows": [{"tab": "1", "header_row": 1, "data_rows": [2]}],
                 "selection_table": None, "population": None, "cy_tab_names": [["1"]], "notes": []}
    _py, out, _s = _run(tmp_path, stub=Stub(structure=structure), py=py2, summary=True)
    wb = openpyxl.load_workbook(out.path)
    assert wb.sheetnames.index("2") == wb.sheetnames.index("1") + 1      # same place
    assert not [c.value for row in wb["2"].iter_rows() for c in row if c.value is not None]
    assert wb["2"].sheet_properties.tabColor.rgb == "FFFFC000"
    follow = [[c.value for c in r] for r in wb["Follow Up"].iter_rows(min_row=2)]
    assert any(r[2] == "Missing support" and "tab 2" in r[3] for r in follow)
    assert any(f.found_by == "evidence" and f.severity == "high" for f in out.flags)


def test_set_tab_color_handles_every_sheetpr_shape(tmp_path: Path):
    shapes = ['<worksheet xmlns="x"><sheetData/></worksheet>',
              '<worksheet xmlns="x"><sheetPr/><sheetData/></worksheet>',
              '<worksheet xmlns="x"><sheetPr codeName="S1"><pageSetUpPr fitToPage="1"/></sheetPr><sheetData/></worksheet>',
              '<worksheet xmlns="x"><sheetPr><tabColor rgb="FF00FF00"/></sheetPr><sheetData/></worksheet>']
    for i, xml in enumerate(shapes):
        path = tmp_path / f"s{i}.xml"
        path.write_text(xml)
        ox.set_tab_color(str(path), "FFFF0000")
        out = path.read_text()
        assert out.count("<tabColor") == 1 and 'rgb="FFFF0000"' in out
        assert out.index("<sheetPr") < out.index("<tabColor") < out.index("<sheetData")


# --- Excel support reaches the workpaper as pictures -----------------------


def _support_workbook(path: Path, *, with_picture: bool = False) -> Path:
    wb = openpyxl.Workbook()
    inv = wb.active
    inv.title = "Invoice"
    for row in (["Field", "Value"], ["INVOICE", "Invoice 9850995"], ["Total", 14945.60]):
        inv.append(row)
    inv["A1"].font = openpyxl.styles.Font(bold=True)
    appr = wb.create_sheet("Approval")
    for row in (["Field", "Value"], ["APPROVAL", "Approved by Jane Doe"], ["Date", "06/20/2026"]):
        appr.append(row)
    if with_picture:
        _page(path.parent / "pasted.png", ["SCREENSHOT", "Workflow approved"])
        appr.add_image(XLImage(str(path.parent / "pasted.png")), "E2")
    wb.save(path)
    return path


def test_macro_enabled_workbooks_are_read(tmp_path: Path):
    from agent.extraction import extract_excel
    from agent.tools import _searchable_text

    text = " ".join(_searchable_text(i) for i in extract_excel(_support_workbook(tmp_path / "s.xlsm")))
    assert "Invoice 9850995" in text


def _excel_run(tmp_path: Path, samples=("1",), locations=("Invoice!A2:B3", "Approval!A2:B3"), with_picture=False):
    book = _support_workbook(tmp_path / "support.xlsx", with_picture=with_picture)
    ws = openpyxl.load_workbook(book)
    inv = ws["Invoice"]
    inv["B3"].number_format = "#,##0.00"
    inv["C1"], inv["C2"] = "Invoice Date", __import__("datetime").date(2026, 6, 15)
    inv["C2"].number_format = "mm/dd/yyyy"
    inv.merge_cells("D1:E1")
    inv["D1"] = "Merged heading"
    inv.column_dimensions["B"].width = 30
    ws.save(book)
    results = {}
    for step in ("TS-1",):
        c = _conclusion(step, list(samples))
        for i, cite in enumerate(c.evidence_citations):
            cite.source_file = "support.xlsx"
            cite.location = locations[i % len(locations)]
        results[step] = {"conclusion": c, "audit_log": []}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=len(samples), samples=[
        SampleItem(sample_id=s_, test_step_id="TS-1", identifying_details="x", key_fields={"Doc#": "9850995"})
        for s_ in samples])}
    spec = {"control_id": "C", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "t"}],
            "cy_support_files": ["support.xlsx"]}
    return mirror_workpaper(spec, results, make_py(tmp_path), tmp_path / "CY.xlsx", tmp_path, manifests,
                            Stub(), "m", summary_rows_fn=None)


def test_excel_support_is_copied_in_as_real_cells(tmp_path: Path):
    # The reviewer wants Excel support as data in Excel, not as a picture.
    out = _excel_run(tmp_path)
    wb = openpyxl.load_workbook(out.path)
    assert wb.sheetnames == ["Follow Up", "IA Lead", "1", "Invoice", "Approval"]
    inv = wb["Invoice"]
    assert inv["B2"].value == "Invoice 9850995"
    assert inv["B3"].value == pytest.approx(14945.60) and inv["B3"].number_format == "#,##0.00"
    assert inv["C2"].value.date() == __import__("datetime").date(2026, 6, 15)
    assert inv["C2"].number_format == "mm/dd/yyyy"
    assert inv["A1"].font.b                                   # formatting kept
    assert "D1:E1" in {str(m) for m in inv.merged_cells.ranges}
    assert inv.column_dimensions["B"].width == pytest.approx(30)
    # The rows the agent relied on are highlighted; the header is not.
    assert inv["A2"].fill.fgColor.rgb == "FFFFF2CC" and inv["A3"].fill.fgColor.rgb == "FFFFF2CC"
    assert inv["A1"].fill.fill_type is None
    # No picture of the Excel support, and nothing of last year's left.
    assert not any("NOT UPDATED" in f.issue for f in out.flags)
    assert any("copied in as cells" in n for n in out.notes)


def test_a_support_sheet_several_selections_rely_on_is_copied_once(tmp_path: Path):
    out = _excel_run(tmp_path, samples=("1", "2"))
    names = openpyxl.load_workbook(out.path).sheetnames
    assert names.count("Invoice") == 1 and names.count("Approval") == 1
    assert names.index("Invoice") == names.index("1") + 1   # after the first selection relying on it


def test_a_screenshot_pasted_in_a_support_workbook_stays_a_picture(tmp_path: Path):
    out = _excel_run(tmp_path, locations=("Invoice!A2:B3", "Approval!image1"), with_picture=True)
    assert (tmp_path / "_exhibits" / "support - Approval - picture 1.png").exists()
    # Only what the testing relied on comes in: here, the picture.
    assert "Approval" not in openpyxl.load_workbook(out.path).sheetnames


def test_support_tab_names_are_valid_and_unique():
    from agent.mirror.excel_support import tab_name

    taken = {"cy invoice"}
    assert tab_name("CY Invoice", taken) == "CY Invoice (2)"
    assert tab_name("CY A/B: [draft]?", taken) == "CY A_B_ _draft__"
    long = tab_name("CY " + "x" * 40, taken)
    assert len(long) == 31


# --- this year's support replaces last year's, tab for tab -----------------


def _close_workbook_py(tmp: Path) -> Path:
    """A PY shaped like a branch close workbook: IA's notes written on a
    support tab, last year's branch in the report data, and a tab that has
    no CY version this year."""
    py = make_py(tmp)
    work = tmp / "py_close"
    ox.extract_template(str(py), str(work))
    ox.clone_sheet(str(work), ox.resolve_sheets(str(work))["1"], "Sign Offs", keep_drawing=True)
    sst = ox.SharedStrings(str(work))

    def plain(rows):
        body = "".join(ox.row_xml(r, [ox.cell_xml(f"{ox.col_index_to_letter(c)}{r}", v, sst=sst)
                                      for c, v in enumerate(vals, start=1)])
                       for r, vals in enumerate(rows, start=1))
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<worksheet xmlns='
                '"http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + body + "</sheetData></worksheet>")

    ox.add_sheet(str(work), plain([["PO Number", "Branch", "Open Amount"], ["PO-1001", "38050", 1200.0]]), "Open PO Report")
    ox.add_sheet(str(work), plain([["Macro", "Purpose"], ["Refresh", "Branch 38050 refresh"]]), "Macros")
    sst.write()
    out = tmp / "PY_close.xlsx"
    ox.repackage(str(work), str(out))
    return out


def _cy_close_book(path: Path) -> Path:
    wb = openpyxl.Workbook()
    so = wb.active
    so.title = "Sign Offs"
    for row in (["Workbook Sign Offs"], ["Branch Number:", "44510"], ["Accountant, Operations", "Jane Doe"]):
        so.append(row)
    po = wb.create_sheet("Open PO 4451 Jul")
    for row in (["PO Number", "Branch", "Open Amount"], ["PO-2002", "44510", 880.0]):
        po.append(row)
    je = wb.create_sheet("NON-REVERSING JE TEMPLATE")
    je.append(["JE Name", "Requested By"])
    wb.save(path)
    return path


_CLOSE_STRUCTURE = {"tabs": [{"name": "IA Lead", "kind": "edit"}, {"name": "1", "kind": "selection"},
                             {"name": "Sign Offs", "kind": "py_evidence"}, {"name": "Open PO Report", "kind": "py_evidence"},
                             {"name": "Macros", "kind": "py_evidence"}],
                    "py_selections": [{"py_id": "1", "tabs": ["1"]}],
                    "selection_rows": [{"tab": "1", "header_row": 1, "data_rows": [2]}],
                    "selection_table": None, "population": None, "cy_tab_names": [["1"]], "notes": []}


def _close_run(tmp: Path, evidence_map):
    _page(tmp / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
    _page(tmp / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
    _cy_close_book(tmp / "cy_close.xlsx")
    results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1"]), "audit_log": []}}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=1, samples=[
        SampleItem(sample_id="1", test_step_id="TS-1", identifying_details="x", key_fields={"Doc#": "9850995"})])}
    spec = {"control_id": "C", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "t"}],
            "cy_support_files": ["cy_invoice.png", "cy_approval.png", "cy_close.xlsx"], "evidence_map": evidence_map}
    return mirror_workpaper(spec, results, _close_workbook_py(tmp), tmp / "CY.xlsx", tmp, manifests,
                            Stub(structure=_CLOSE_STRUCTURE), "m", summary_rows_fn=lambda n: [])


def _close_map(*extra, ignored=True):
    ev = [{"id": "E1", "what": "branch sign-offs", "py_tab": "Sign Offs", "py_pictures": False,
           "how_py_used": "Ops Accountant sign-off", "purpose": "testing",
           "cy": [{"file": "cy_close.xlsx", "sheet": "Sign Offs"}], "note": ""},
          {"id": "E2", "what": "Open PO report", "py_tab": "Open PO Report", "py_pictures": False,
           "how_py_used": "POs over $1K needing accrual", "purpose": "testing",
           "cy": [{"file": "cy_close.xlsx", "sheet": "Open PO 4451 Jul"}], "note": ""}, *extra]
    return {"steps": [{"test_step_id": "TS-1", "py_narrative": "n", "py_result": "satisfied",
                       "evidence": [e["id"] for e in ev]}],
            "evidence": ev, "notes": [],
            "ignored_cy": [{"file": "cy_close.xlsx", "sheet": "NON-REVERSING JE TEMPLATE",
                            "why": "an unrelated template"}] if ignored else []}


def test_only_the_evidence_the_testing_needs_comes_in_and_no_py_content_remains(tmp_path: Path):
    # A real run kept ~60 tabs of last year's branch close workbook and
    # brought in unrelated CY sheets. Only the evidence last year's testing
    # used comes in, each in its PY tab's place, holding this year's data.
    out = _close_run(tmp_path, _close_map())
    wb = openpyxl.load_workbook(out.path)
    assert wb.sheetnames == ["Summary", "Follow Up", "IA Lead", "1", "Sign Offs", "Open PO Report"]
    assert wb["Open PO Report"]["B2"].value == "44510" and wb["Sign Offs"]["B2"].value == "44510"
    every_cell = [str(c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.value is not None]
    assert not any("38050" in v for v in every_cell)          # nothing of last year's branch anywhere
    follow = [[c.value for c in r] for r in wb["Follow Up"].iter_rows(min_row=2)]
    assert any(r[2] == "Ignored upload" and "NON-REVERSING JE TEMPLATE" in r[3] for r in follow)
    # IA's notes on the evidence tab are kept and rewritten for this year.
    work = tmp_path / "check"
    ox.extract_template(str(out.path), str(work))
    signoffs = next(t for t in build_inventory(str(work)).tabs if t.name == "Sign Offs")
    text = " ".join(i.text for i in signoffs.items if i.text)
    assert "Test Step 1" in text and "9850995" in text and "9578365" not in text


def test_evidence_last_year_used_but_not_uploaded_is_kept_empty_and_followed_up(tmp_path: Path):
    extra = {"id": "E3", "what": "macro run log", "py_tab": "Macros", "py_pictures": False,
             "how_py_used": "confirmed the refresh ran", "purpose": "testing", "cy": [], "note": ""}
    out = _close_run(tmp_path, _close_map(extra, ignored=False))
    wb = openpyxl.load_workbook(out.path)
    assert "Macros" in wb.sheetnames and wb["Macros"].sheet_properties.tabColor.rgb == "FFFFC000"
    assert not [c.value for row in wb["Macros"].iter_rows() for c in row if c.value is not None]
    follow = [[c.value for c in r] for r in wb["Follow Up"].iter_rows(min_row=2)]
    assert any(r[1] == "TS-1" and r[2] == "Missing support" and "macro run log" in r[3] for r in follow)


# --- last year's evidence is never kept; formulas stay live ----------------


def test_an_undecided_py_picture_is_removed_not_kept(tmp_path: Path):
    # Last year's evidence never carries over: a picture the editor did not
    # decide on goes, rather than staying as last year's support.
    _py, out, _s = _run(tmp_path, stub=Stub(reply=json.dumps({"elements": [], "pictures": []})))
    work = tmp_path / "pics"
    ox.extract_template(str(out.path), str(work))
    tab = next(t for t in build_inventory(str(work)).tabs if t.name == "1")
    assert not tab.by_kind("picture")
    assert not any("NOT UPDATED" in f.issue for f in out.flags)


def test_cy_support_formulas_stay_live_and_follow_their_tabs(tmp_path: Path):
    book = _cy_close_book(tmp_path / "book.xlsx")
    wb = openpyxl.load_workbook(book)
    tot = wb.create_sheet("Totals")
    tot["A1"], tot["B1"] = "Open PO total", "=SUM('Open PO 4451 Jul'!C2:C2)"
    tot["A2"], tot["B2"] = "Elsewhere", "=[1]Other!A1"
    wb.save(book)
    from agent.mirror.excel_support import copy_sheet, forget_books

    work = tmp_path / "w"
    ox.extract_template(str(make_py(tmp_path)), str(work))
    sst = ox.SharedStrings(str(work))
    forget_books()
    name, notes = copy_sheet(str(work), sst, book, "Totals", "Totals", None, set(),
                             {"Open PO 4451 Jul": "Open PO Report", "Totals": "Totals"})
    sst.write()
    ox.repackage(str(work), str(tmp_path / "o.xlsx"))
    ws = openpyxl.load_workbook(tmp_path / "o.xlsx")[name]
    assert ws["B1"].value == "=SUM('Open PO Report'!C2:C2)"       # live, renamed to the tab it landed on
    assert not str(ws["B2"].value or "").startswith("=")         # another workbook: its value instead
    assert any("copied as their values" in n for n in notes)


class FormulaEdits(Stub):
    """The lead tab's editor re-points its formula."""

    def __init__(self, formula: str, **kw):
        super().__init__(**kw)
        self.formula = formula

    def create(self, **kw):
        user = kw["messages"][0]["content"]
        if user.startswith("PY TAB 'IA Lead'"):
            class _B:
                type, text = "text", json.dumps({"elements": [], "pictures": [], "cells": [
                    {"ref": "B5", "action": "formula", "formula": self.formula},
                    {"ref": "B5", "action": "replace", "value": "typed over"}]})

            class _R:
                content, usage = [_B()], None

            return _R()
        return super().create(**kw)


def _py_with_lead_formula(tmp: Path) -> Path:
    from agent.mirror.apply import set_cells

    py = _close_workbook_py(tmp)
    work = tmp / "lead_f"
    ox.extract_template(str(py), str(work))
    sst = ox.SharedStrings(str(work))
    lead = ox.resolve_sheets(str(work))["IA Lead"]
    set_cells(str(work / "xl" / "worksheets" / f"sheet{lead}.xml"),
              {"B5": {"formula": "SUM('Open PO Report'!C2:C2)"}}, sst, {})
    sst.write()
    out = tmp / "PY_f.xlsx"
    ox.repackage(str(work), str(out))
    return out


def test_ia_formulas_are_re_pointed_and_checked(tmp_path: Path):
    for formula, bad in (("=SUM('Open PO Report'!C2:C3)", False), ("=SUM('Gone'!C2:C3)", True)):
        d = tmp_path / ("bad" if bad else "good")
        d.mkdir()
        _page(d / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
        _page(d / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
        _cy_close_book(d / "cy_close.xlsx")
        results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1"]), "audit_log": []}}
        manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=1, samples=[
            SampleItem(sample_id="1", test_step_id="TS-1", identifying_details="x", key_fields={"Doc#": "9850995"})])}
        spec = {"control_id": "C", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "t"}],
                "cy_support_files": ["cy_invoice.png", "cy_approval.png", "cy_close.xlsx"]}
        spec["evidence_map"] = _close_map()
        stub = FormulaEdits(formula, structure=_CLOSE_STRUCTURE)
        out = mirror_workpaper(spec, results, _py_with_lead_formula(d), d / "CY.xlsx", d, manifests, stub, "m",
                               summary_rows_fn=None)
        cell = openpyxl.load_workbook(out.path)["IA Lead"]["B5"].value
        assert cell == formula                               # re-pointed, and never typed over
        flagged = [f for f in out.flags if f.found_by == "formulas"]
        assert bool(flagged) == bad, flagged


def test_a_tickmark_can_be_placed_on_a_cell_of_this_years_data(tmp_path: Path):
    from agent.mirror.rewrite import validate

    tab = next(t for t in build_inventory(_extracted(make_py(tmp_path), tmp_path / "v")).tabs if t.name == "1")
    outline = tab.by_kind("outline")[0]
    plan = validate({"elements": [{"id": outline.id, "action": "place", "on": {"cell": "C7"}}]}, tab, set())
    assert plan.elements[outline.id]["on"] == {"cell": "C7"}
    plan = validate({"elements": [{"id": outline.id, "action": "place", "on": {"cell": "not a cell"}}]}, tab, set())
    assert plan.elements[outline.id]["action"] == "keep"


def _extracted(path: Path, work: Path) -> str:
    ox.extract_template(str(path), str(work))
    return str(work)


# --- hidden tabs are ignored ------------------------------------------------


def _hide(work: Path, name: str) -> None:
    wb = work / "xl" / "workbook.xml"
    xml = wb.read_text()
    xml = re.sub(rf'(<sheet\b[^>]*\bname="{re.escape(name)}")', r'\1 state="hidden"', xml, count=1)
    wb.write_text(xml)


def test_hidden_py_tabs_are_left_out_unless_a_visible_formula_uses_them(tmp_path: Path):
    from agent.mirror.apply import set_cells

    py = make_py(tmp_path)
    work = tmp_path / "py_hidden"
    ox.extract_template(str(py), str(work))
    sst = ox.SharedStrings(str(work))

    def plain(rows):
        body = "".join(ox.row_xml(r, [ox.cell_xml(f"{ox.col_index_to_letter(c)}{r}", v, sst=sst)
                                      for c, v in enumerate(vals, start=1)])
                       for r, vals in enumerate(rows, start=1))
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<worksheet xmlns='
                '"http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + body + "</sheetData></worksheet>")

    ox.add_sheet(str(work), plain([["Old copy", "Invoice 9578365"]]), "Old Copy")
    ox.add_sheet(str(work), plain([["Approver list"], ["Ryan Capito"]]), "Lookup")
    lead = ox.resolve_sheets(str(work))["IA Lead"]
    set_cells(str(work / "xl" / "worksheets" / f"sheet{lead}.xml"), {"B9": {"formula": "Lookup!A2"}}, sst, {})
    sst.write()
    _hide(work, "Old Copy")
    _hide(work, "Lookup")
    py2 = tmp_path / "PY_hidden.xlsx"
    ox.repackage(str(work), str(py2))

    stub = Stub()
    _py, out, _s = _run(tmp_path, stub=stub, py=py2)
    wb = openpyxl.load_workbook(out.path)
    assert "Old Copy" not in wb.sheetnames                       # hidden and unused: left out
    assert "Lookup" in wb.sheetnames and wb["Lookup"].sheet_state == "hidden"   # a formula needs it
    assert wb["Lookup"]["A2"].value == "Ryan Capito"              # untouched
    assert not any("Old Copy" in p or "'Lookup'" in p for p in stub.prompts)   # the model never saw them
    follow = [[c.value for c in r] for r in wb["Follow Up"].iter_rows(min_row=2)]
    assert any(r[2] == "Hidden tab kept" and "Lookup" in r[3] for r in follow)


def test_every_row_the_testing_selected_is_highlighted_in_the_workpaper(tmp_path: Path):
    _support_workbook(tmp_path / "support.xlsx")
    c = _conclusion("TS-1", ["1"])
    c.evidence_citations[0].source_file, c.evidence_citations[0].location = "support.xlsx", "Invoice!A2:B2"
    c.evidence_citations[1].source_file, c.evidence_citations[1].location = "support.xlsx", "Invoice!A2:B2"
    c.relied_rows = [{"source_file": "support.xlsx", "sheet": "Invoice", "rows": [3]}]
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=1, samples=[
        SampleItem(sample_id="1", test_step_id="TS-1", identifying_details="x", key_fields={"Doc#": "9850995"})])}
    spec = {"control_id": "C", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "t"}],
            "cy_support_files": ["support.xlsx"]}
    out = mirror_workpaper(spec, {"TS-1": {"conclusion": c, "audit_log": []}}, make_py(tmp_path), tmp_path / "CY.xlsx",
                           tmp_path, manifests, Stub(), "m", summary_rows_fn=None)
    inv = openpyxl.load_workbook(out.path)["Invoice"]
    assert inv["A2"].fill.fgColor.rgb == "FFFFF2CC"      # cited
    assert inv["A3"].fill.fgColor.rgb == "FFFFF2CC"      # selected by the filter, never cited by hand
    assert inv["A1"].fill.fill_type is None


# --- pictures go on the tab the plan puts them on; long reports' last page --


def _pdf_report(path: Path, pages: int, last_line: str) -> Path:
    from reportlab.pdfgen import canvas as _canvas

    c = _canvas.Canvas(str(path))
    for n in range(pages):
        c.drawString(72, 720, f"Open Po page {n + 1} of {pages}")
        if n == pages - 1:
            c.drawString(72, 120, last_line)
        c.showPage()
    c.save()
    return path


def test_each_tab_is_offered_only_its_own_evidence_and_long_reports_their_last_page(tmp_path: Path):
    _pdf_report(tmp_path / "po.pdf", 49, "Grand Total 1,200.00")
    # The evidence tab carrying IA's notes holds the Open PO report, its PDF
    # (to tie the totals) and a screenshot.
    evidence_map = _close_map()
    evidence_map["evidence"][0]["cy"] = [{"file": "cy_close.xlsx", "sheet": "Open PO 4451 Jul"},
                                         {"file": "po.pdf", "sheet": None}, {"file": "cy_approval.png", "sheet": None}]
    evidence_map["evidence"][1]["cy"] = []
    _page(tmp_path / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
    _page(tmp_path / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
    _cy_close_book(tmp_path / "cy_close.xlsx")
    results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1"]), "audit_log": []}}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=1, samples=[
        SampleItem(sample_id="1", test_step_id="TS-1", identifying_details="x", key_fields={"Doc#": "9850995"})])}
    spec = {"control_id": "C", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "t"}],
            "cy_support_files": ["cy_invoice.png", "cy_approval.png", "cy_close.xlsx", "po.pdf"],
            "evidence_map": evidence_map}
    stub = Stub(structure=_CLOSE_STRUCTURE)
    mirror_workpaper(spec, results, _close_workbook_py(tmp_path), tmp_path / "CY.xlsx", tmp_path, manifests, stub,
                     "m", summary_rows_fn=lambda n: [])
    prompt = {re.match(r"PY TAB '([^']+)'", p).group(1): p for p in stub.prompts if p.startswith("PY TAB")}
    exhibits = {tab: set(re.findall(r"^- X\d+: (\S+) p\.", p, re.M)) for tab, p in prompt.items()}
    assert exhibits["Sign Offs"] == {"cy_approval.png", "po.pdf"}     # only its own evidence
    assert "cy_approval.png" not in exhibits["1"] and "po.pdf" not in exhibits["1"]
    tab = prompt["Sign Offs"]
    assert "po.pdf p.49" in tab and "Grand Total 1,200.00" in tab       # the last page, with its ending
    assert "FIGURES COMPUTED BY CODE" in tab and "Open Amount = 880.00" in tab


# --- IA's own work is kept; its formulas read this year's data; marks stay in sight ---


def _drawing_of(path: Path, tab_name: str, work: Path) -> str:
    ox.extract_template(str(path), str(work))
    tab = next(t for t in build_inventory(str(work)).tabs if t.name == tab_name)
    return tab.drawing_xml


def test_pictures_are_drawn_behind_the_tickmarks(tmp_path: Path):
    # A page with no PY slot was written last, so Excel drew it on top of a
    # tickmark that had been placed on it: there, but hidden.
    _py, out, _s = _run(tmp_path, stub=Stub(paste_everything=True), extra_support=("cy_remittance.png",))
    xml = _drawing_of(out.path, "1", tmp_path / "z")
    pics = [m.start() for m in re.finditer(r"<(?:\w+:)?pic>", xml)]
    marks = [m.start() for m in re.finditer(r'name="(?:TextBox 4|Rectangle 5)"', xml)]
    assert len(pics) == 3 and marks and max(pics) < min(marks)


def test_a_tickmark_whose_value_is_not_found_stays_beside_its_page_and_is_followed_up(tmp_path: Path):
    _py, out, _s = _run(tmp_path, stub=Stub(anchor="99,999.99", relocate_answer=""), summary=True)
    work = tmp_path / "beside"
    ox.extract_template(str(out.path), str(work))
    tab = next(t for t in build_inventory(str(work)).tabs if t.name == "1")
    label = next(i for i in tab.items if i.text.strip() == "TM1")
    invoice = min(tab.by_kind("picture"), key=lambda p: p.box.x)
    assert label.box.x >= invoice.box.right                       # in sight, beside the page
    assert any(f.found_by == "tickmark" and "99,999.99" in f.issue for f in out.flags)
    follow = [[c.value for c in r] for r in openpyxl.load_workbook(out.path)["Follow Up"].iter_rows(min_row=2)]
    assert any(r[2] == "Tickmark not placed" and "TM1" in r[3] for r in follow), follow


def _words(*spec):
    from agent.ooxml.imaging import WordBox
    return [WordBox(t, x, y, 10 * len(t), 20) for t, x, y in spec]


def _placed(words):
    from agent.mirror.apply import PlacedExhibit
    from agent.mirror.rewrite import Exhibit
    from agent.ooxml.layout import Slot
    return PlacedExhibit(Exhibit("X1", "r.pdf", 0, ""), Slot(0, 0, 1000, 1000), Image.new("RGB", (1000, 1000)), words)


def test_a_figure_is_found_however_it_is_written_and_never_inside_another():
    from agent.mirror.apply import _locate

    page = _placed(_words(("180", 100, 100), ("1,680.99", 300, 100), ("80.00", 500, 300)))
    hit = _locate(page, "80%")
    assert hit is not None and hit.y >= 300 - 6 - 1              # the 80.00, not "180" or "1,680.99"


def test_a_value_shown_more_than_once_is_found_by_its_row_and_column():
    # A report repeats the same figure on several lines: the row label and
    # column heading the editor names pick the one meant.
    from agent.mirror.apply import _locate

    page = _placed(_words(("%", 600, 50), ("Comp", 620, 50), ("Spent", 800, 50),
                          ("Childrens", 100, 10),            # the row label's words recur in the title
                          ("Sod", 20, 200), ("80", 620, 200), ("80", 800, 200),
                          ("Childrens", 100, 600), ("80", 620, 600), ("100", 800, 600)))
    hit = _locate(page, "80", row="150083 UNMH Childrens Psychiatric Ctr", column="% Comp")
    assert hit is not None and abs(hit.y - (600 - 6)) <= 1 and abs(hit.x - (620 - 6)) <= 1


def test_what_sat_under_a_shorter_page_moves_up_and_nothing_else_does():
    from agent.mirror.apply import close_gaps
    from agent.mirror.inventory import DrawingItem

    def item(i, kind, s):
        return DrawingItem(i, i, kind, s, (0, 0))

    top = item("p1", "picture", _slot(0, 0, 12, 17))       # last year's tall page
    below = item("p2", "picture", _slot(0, 18, 12, 8))
    note = item("t1", "text", _slot(0, 27, 6, 1))           # under both
    side = item("t2", "text", _slot(13, 1, 6, 2))           # beside, not under
    shift = close_gaps([(top, _slot(0, 0, 12, 8))], [top, below, note, side])
    nine = _slot(0, 9).y
    assert shift == {"p2": nine, "t1": nine}
    # Under two pictures side by side, one shorter and one not: it stays.
    left, right = item("a", "picture", _slot(0, 0, 6, 10)), item("b", "picture", _slot(6.5, 0, 6, 10))
    wide = item("w", "text", _slot(0, 11, 12, 1))
    assert close_gaps([(left, _slot(0, 0, 6, 5)), (right, _slot(6.5, 0, 6, 10))], [left, right, wide]) == {}


def _map_with(tab_entry: dict) -> dict:
    return _close_map(tab_entry, ignored=False)


def test_ia_testing_cells_on_an_evidence_tab_are_kept_and_updated_never_cleared(tmp_path: Path):
    # A real run cleared IA's whole testing table on a tab whose evidence
    # this year was a PDF. The plan says the cells are IA's: they stay, and
    # the editor is asked to update them.
    e3 = {"id": "E3", "what": "refresh log", "py_tab": "Macros", "py_pictures": True, "how_py_used": "u",
          "purpose": "testing", "py_cells": "ia_testing", "cy": [{"file": "cy_invoice.png", "sheet": None}]}
    stub_out = _close_run(tmp_path, _map_with(e3))
    wb = openpyxl.load_workbook(stub_out.path)
    assert wb["Macros"]["A1"].value == "Macro"
    # Unsaid, a PDF this year means the same: IA's cells.
    d = tmp_path / "unsaid"
    d.mkdir()
    out = _close_run(d, _map_with({**e3, "py_cells": ""}))
    assert openpyxl.load_workbook(out.path)["Macros"]["A1"].value == "Macro"
    # Said to be the report itself: last year's is cleared.
    d = tmp_path / "report"
    d.mkdir()
    out = _close_run(d, _map_with({**e3, "py_cells": "report"}))
    assert openpyxl.load_workbook(out.path)["Macros"]["A1"].value is None


def test_a_sheet_for_a_tab_of_ia_testing_comes_in_beside_it(tmp_path: Path):
    # IA's own table is not overwritten by this year's report: the report
    # comes in as its own tab, next to it.
    ev = _close_map()
    ev["evidence"][1]["py_cells"] = "both"
    out = _close_run(tmp_path, ev)
    wb = openpyxl.load_workbook(out.path)
    names = wb.sheetnames
    assert wb["Open PO Report"]["A2"].value == "PO-1001"          # IA's tab, not replaced
    nxt = names[names.index("Open PO Report") + 1]
    assert wb[nxt]["B2"].value == "44510"                         # this year's sheet, beside it


def test_formulas_reading_another_tab_are_checked_for_what_they_read():
    from types import SimpleNamespace as NS

    from agent.mirror.build import _check_formulas

    def cell(text, formula=""):
        return NS(text=text, formula=formula)

    inv = NS(tabs=[NS(name="Margin", cells={"F12": cell("Total"), "F13": cell("1,234.00"), "G2": cell("")})])
    flags = _check_formulas([("T", "B1", "='Margin'!F12/2"), ("T", "B2", "='Margin'!F13/2"),
                             ("T", "B3", "=SUM('Margin'!G1:G9)"), ("T", "B4", "=#REF!*2"),
                             ("T", "B5", "='Margin'!F12")], inv)
    issues = {f.item: f.issue for f in flags}
    assert "not a number" in issues["B1"] and "B2" not in issues
    assert "empty" in issues["B3"] and "#REF!" in issues["B4"]
    assert "B5" not in issues                                     # a label read as a label is fine


def _py_lead_reading(tmp: Path, formula: str) -> Path:
    from agent.mirror.apply import set_cells

    py = _close_workbook_py(tmp)
    work = tmp / "lead_r"
    ox.extract_template(str(py), str(work))
    sst = ox.SharedStrings(str(work))
    lead = ox.resolve_sheets(str(work))["IA Lead"]
    set_cells(str(work / "xl" / "worksheets" / f"sheet{lead}.xml"), {"B5": {"formula": formula}}, sst, {})
    sst.write()
    out = tmp / "PY_r.xlsx"
    ox.repackage(str(work), str(out))
    return out


def _lead_run(tmp: Path, formula: str):
    _page(tmp / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
    _page(tmp / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
    _cy_close_book(tmp / "cy_close.xlsx")
    results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1"]), "audit_log": []}}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=1, samples=[
        SampleItem(sample_id="1", test_step_id="TS-1", identifying_details="x", key_fields={"Doc#": "9850995"})])}
    spec = {"control_id": "C", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "t"}],
            "cy_support_files": ["cy_invoice.png", "cy_approval.png", "cy_close.xlsx"], "evidence_map": _close_map()}
    stub = Stub(structure=_CLOSE_STRUCTURE)
    out = mirror_workpaper(spec, results, _py_lead_reading(tmp, formula), tmp / "CY.xlsx", tmp, manifests, stub, "m",
                           summary_rows_fn=lambda n: [])
    return out, stub


def test_the_editor_sees_this_years_data_on_the_tabs_its_formulas_read(tmp_path: Path):
    out, stub = _lead_run(tmp_path, "'Open PO Report'!C2*2")
    prompt = next(p for p in stub.prompts if p.startswith("PY TAB 'IA Lead'"))
    assert "OTHER TABS THIS TAB'S FORMULAS READ" in prompt
    assert "B5 reads Open PO Report!C2 (last year: row label 'PO-1001', column heading 'Open Amount')" in prompt
    assert "44510" in prompt and "38050" not in prompt.split("OTHER TABS")[1].split("CY FACTS")[0]


def test_a_py_tab_that_ia_formulas_read_is_kept_and_listed_not_deleted(tmp_path: Path):
    # Deleting it turned IA's recalculation into #REF!. It stays (still last
    # year's), red, and on the Follow Up list.
    out, _stub = _lead_run(tmp_path, "'Macros'!B2")
    wb = openpyxl.load_workbook(out.path)
    assert "Macros" in wb.sheetnames and wb["Macros"].sheet_properties.tabColor.rgb == "FFFF0000"
    follow = [[c.value for c in r] for r in wb["Follow Up"].iter_rows(min_row=2)]
    assert any(r[2] == "Not updated" and "Macros" in r[3] and "formulas" in r[4] for r in follow), follow


def test_a_tickmark_keeps_the_row_and_column_it_was_given():
    from agent.mirror.rewrite import validate

    tab = next(t for t in build_inventory(_extracted(make_py(Path(__import__("tempfile").mkdtemp())),
                                                     Path(__import__("tempfile").mkdtemp()) / "v")).tabs
               if t.name == "1")
    outline = tab.by_kind("outline")[0]
    plan = validate({"elements": [{"id": outline.id, "action": "place",
                                   "on": {"exhibit": "X1", "anchor": "80", "row": "Total", "column": "% Comp"}}]},
                    tab, {"X1"})
    assert plan.elements[outline.id]["on"] == {"exhibit": "X1", "anchor": "80", "row": "Total", "column": "% Comp"}


# --- what IA's formulas calculate to, worked out before the text is written ---


def test_formula_results_are_calculated_as_excel_shows_them(tmp_path: Path):
    from agent.mirror.formula_values import FormulaValues, display, store_results

    wb = openpyxl.Workbook()
    ma = wb.active
    ma.title = "Margin Analysis"
    ma["K40"], ma["K41"] = 71, 100
    t = wb.create_sheet("Test 3")
    t["B2"] = "='Margin Analysis'!K40/'Margin Analysis'!K41"
    t["B2"].number_format = "0.0%"
    t["C2"], t["D2"], t["E2"] = "=B2/0", "=XLOOKUP(1,A1:A2,A1:A2)", '=IF(B2>0.5,"OK","Diff")'
    wb.save(tmp_path / "f.xlsx")
    work = tmp_path / "w"
    ox.extract_template(str(tmp_path / "f.xlsx"), str(work))
    fv = FormulaValues(str(work))
    b2, c2, d2, e2 = (fv.result("Test 3", r) for r in ("B2", "C2", "D2", "E2"))
    assert (b2.kind, b2.shown) == ("ok", "71.0%")
    assert (c2.kind, c2.value) == ("error", "#DIV/0!")
    assert d2.kind == "unknown" and "XLOOKUP" in d2.why                 # never a guess
    assert e2.shown == "OK"
    assert display(1234.5, "#,##0.00") == "1,234.50" and display(0.7156, "0.00%") == "71.56%"
    sheet = work / "xl" / "worksheets" / f"sheet{ox.resolve_sheets(str(work))['Test 3']}.xml"
    store_results(str(sheet), {"B2": b2, "C2": c2, "D2": d2, "E2": e2})
    ox.repackage(str(work), str(tmp_path / "out.xlsx"))
    vals = openpyxl.load_workbook(tmp_path / "out.xlsx", data_only=True)["Test 3"]
    assert vals["B2"].value == 0.71 and vals["C2"].value == "#DIV/0!" and vals["E2"].value == "OK"
    assert openpyxl.load_workbook(tmp_path / "out.xlsx")["Test 3"]["B2"].value.startswith("=")   # still live


class CompareRow(Stub):
    """IA's lead tab compares a figure to this year's report through a
    formula. The editor writes the comment; the text check reads it against
    the results."""

    def __init__(self, repoint: bool, **kw):
        super().__init__(**kw)
        self.repoint = repoint
        self.check_prompts: list[str] = []

    def create(self, **kw):
        user, system = kw["messages"][0]["content"], kw["system"]
        self.prompts.append(user)
        if "after IA's formulas" in system:
            self.check_prompts.append(user)
            fixed = []
            if "-> 1760" in user:
                fixed = [{"ref": "C6", "value": "Agreed to the Open PO Report total of 1,760.00."}]
            return self._reply({"elements": [], "cells": fixed, "notes": ["C6 said not compared"] if fixed else []})
        if user.startswith("PY TAB 'IA Lead'"):
            cells = [{"ref": "C6", "action": "replace", "value": "Not compared; the CY evidence does not show it."}]
            if self.repoint:
                cells.append({"ref": "B5", "action": "formula", "formula": "='Open PO Report'!C2*2"})
            return self._reply({"elements": [], "pictures": [], "cells": cells})
        return super().create(**kw)

    @staticmethod
    def _reply(obj):
        class _B:
            type, text = "text", json.dumps(obj)

        class _R:
            content, usage = [_B()], None
        return _R()


def _compare_run(tmp: Path, stub) -> tuple:
    from agent.mirror.apply import set_cells

    py = _close_workbook_py(tmp)
    work = tmp / "lead_c"
    ox.extract_template(str(py), str(work))
    sst = ox.SharedStrings(str(work))
    lead = ox.resolve_sheets(str(work))["IA Lead"]
    set_cells(str(work / "xl" / "worksheets" / f"sheet{lead}.xml"),
              {"B5": {"formula": "'Open PO Report'!C2"}, "C6": "Agreed to the report."}, sst, {})
    sst.write()
    ox.repackage(str(work), str(tmp / "PY_c.xlsx"))
    _page(tmp / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
    _page(tmp / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
    _cy_close_book(tmp / "cy_close.xlsx")
    results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1"]), "audit_log": []}}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=1, samples=[
        SampleItem(sample_id="1", test_step_id="TS-1", identifying_details="x", key_fields={"Doc#": "9850995"})])}
    spec = {"control_id": "C", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "t"}],
            "cy_support_files": ["cy_invoice.png", "cy_approval.png", "cy_close.xlsx"], "evidence_map": _close_map()}
    out = mirror_workpaper(spec, results, tmp / "PY_c.xlsx", tmp / "CY.xlsx", tmp, manifests, stub, "m",
                           summary_rows_fn=lambda n: [])
    return out, stub


def test_the_editor_is_told_what_each_formula_calculates_to_this_year(tmp_path: Path):
    # The real run: 71.0% came only from Excel's recalculation, so the
    # comment said the figures were not compared.
    out, stub = _compare_run(tmp_path, CompareRow(repoint=False, structure=_CLOSE_STRUCTURE))
    prompt = next(p for p in stub.prompts if p.startswith("PY TAB 'IA Lead'"))
    assert "B5: ='Open PO Report'!C2 -> last year showed" in prompt and "calculates to 880" in prompt
    assert not stub.check_prompts                      # nothing re-pointed: no second look needed
    vals = openpyxl.load_workbook(out.path, data_only=True)["IA Lead"]
    assert vals["B5"].value == 880                     # this year's result stored in the file


def test_text_is_checked_against_the_results_of_re_pointed_formulas(tmp_path: Path):
    out, stub = _compare_run(tmp_path, CompareRow(repoint=True, structure=_CLOSE_STRUCTURE))
    assert stub.check_prompts and "B5: ='Open PO Report'!C2*2 -> 1760" in stub.check_prompts[0]
    ws = openpyxl.load_workbook(out.path)["IA Lead"]
    assert ws["B5"].value == "='Open PO Report'!C2*2"
    assert any("corrected to agree" in n for n in out.notes)
    assert ws["C6"].value == "Agreed to the Open PO Report total of 1,760.00."


def test_a_formula_that_calculates_to_an_error_or_cannot_be_calculated_is_followed_up():
    from types import SimpleNamespace as NS

    from agent.mirror.build import _check_formulas
    from agent.mirror.formula_values import Result

    class FV:
        def result(self, tab, ref):
            return {"B1": Result("#DIV/0!", "error", "#DIV/0!"), "B2": Result(None, "unknown", "?", "Excel function "
                    "XLOOKUP is not one the agent can calculate"), "B3": Result(0, "ok", "0")}[ref]

    inv = NS(tabs=[NS(name="T", cells={})])
    py = {"T": NS(cells={"B3": NS(text="71.56%")})}
    flags = _check_formulas([("T", "B1", "=A1/0"), ("T", "B2", "=XLOOKUP(1,A:A,B:B)"), ("T", "B3", "=A1-A2")],
                            inv, FV(), py)
    issues = {f.item: f for f in flags}
    assert "#DIV/0!" in issues["B1"].issue and issues["B1"].severity == "high"
    assert "calculates to 0 this year (last year 71.56%)" in issues["B3"].issue
    assert "XLOOKUP" in issues["-"].issue and issues["-"].severity == "medium"


# --- evidence matched by what it proves: this year's may differ in form ---


def _rec_book(path: Path) -> Path:
    """This year's rec, for a different account than last year's: a summary
    whose formulas draw on its own detail tabs (one hidden) and on a file
    that was not uploaded."""
    wb = openpyxl.Workbook()
    summ = wb.active
    summ.title = "Rec Summary"
    summ.append(["Balance per GL", 5000])
    summ.append(["Balance per support", "='Accrual Detail'!B4"])
    summ.append(["Aged items", "=Aging!B2"])
    summ.append(["Per TB", "=[1]TB!C9"])
    det = wb.create_sheet("Accrual Detail")
    for row in (["Vendor", "Amount"], ["Acme", 3000], ["Globex", 2000], ["Total", "=SUM(B2:B3)"]):
        det.append(row)
    ag = wb.create_sheet("Aging")
    ag.append(["Bucket", "Amount"])
    ag.append(["0-30", 5000])
    ag.sheet_state = "hidden"
    wb.create_sheet("Old Notes").append(["scratch"])
    wb.save(path)
    return path


def _equivalent_run(tmp: Path, macros_entry: dict, stub=None):
    _rec_book(tmp / "rec.xlsx")
    _page(tmp / "cy_invoice.png", ["INVOICE", "Invoice 9850995", "Total 14,945.60"])
    _page(tmp / "cy_approval.png", ["APPROVAL", "Approved by Jane Doe", "on 06/20/2026"])
    _cy_close_book(tmp / "cy_close.xlsx")
    m = _close_map({"id": "E3", "what": "prepaid amortization schedule (last year's account)", "py_tab": "Macros",
                    "py_pictures": False, "how_py_used": "agreed the schedule total to the rec", "purpose": "testing",
                    "py_cells": "report", "proves": "the support agrees to the rec's balance per support",
                    "match": "equivalent", **macros_entry},
                   {"id": "E4", "what": "controller sign-off", "py_tab": None, "how_py_used": "timely review",
                    "purpose": "testing", "proves": "the rec was reviewed within 30 days of month end",
                    "match": "equivalent", "cy": []}, ignored=False)
    m["external_links"] = [{"file": "rec.xlsx", "links": ["TB Sept.xlsx"]}]
    results = {"TS-1": {"conclusion": _conclusion("TS-1", ["1"]), "audit_log": []}}
    manifests = {"TS-1": SamplePopulationManifest(test_step_id="TS-1", sample_size=1, samples=[
        SampleItem(sample_id="1", test_step_id="TS-1", identifying_details="x", key_fields={"Doc#": "9850995"})])}
    spec = {"control_id": "C", "test_steps": [{"test_step_id": "TS-1", "test_step_text": "t"}],
            "cy_support_files": ["cy_invoice.png", "cy_approval.png", "cy_close.xlsx", "rec.xlsx",
                                 *[c["file"] for c in macros_entry.get("cy", []) if c["file"].endswith(".pdf")]],
            "evidence_map": m}
    return mirror_workpaper(spec, results, _close_workbook_py(tmp), tmp / "CY.xlsx", tmp, manifests,
                            stub or Stub(structure=_CLOSE_STRUCTURE), "m", summary_rows_fn=lambda n: [])


def test_equivalent_evidence_comes_in_as_it_is_where_last_years_stood(tmp_path: Path):
    # A rec control tested on another account: last year's support tab is
    # not hunted for (it was kept empty and amber); this year's tabs that
    # prove the same thing come in, in its place, the hidden one too.
    out = _equivalent_run(tmp_path, {"cy": [{"file": "rec.xlsx", "sheet": "Accrual Detail"},
                                            {"file": "rec.xlsx", "sheet": "Aging"}]})
    wb = openpyxl.load_workbook(out.path)
    names = wb.sheetnames
    assert "Macros" not in names and "Old Notes" not in names
    i = names.index("Open PO Report")
    assert names[i + 1:i + 3] == ["Accrual Detail", "Aging"]           # where last year's stood
    assert wb["Aging"]["B2"].value == 5000
    assert not any(wb[n].sheet_properties.tabColor is not None and wb[n].sheet_properties.tabColor.rgb == "FFFFC000"
                   for n in names)
    follow = [[c.value for c in r] for r in wb["Follow Up"].iter_rows(min_row=2)]
    assert not any(r[2] == "Missing support" for r in follow), follow
    assert any(r[2] == "Not shown this year" and "reviewed within 30 days" in r[3] for r in follow)
    assert any(r[2] == "Linked file not provided" and "TB Sept.xlsx" in r[4] for r in follow)


def test_equivalent_evidence_that_is_a_pdf_is_shown_on_a_tab_named_for_it(tmp_path: Path):
    _pdf_report(tmp_path / "Rec Support Sept.pdf", 2, "Total 5,000.00")
    out = _equivalent_run(tmp_path, {"cy": [{"file": "Rec Support Sept.pdf", "sheet": None}]},
                          stub=Stub(structure=_CLOSE_STRUCTURE, paste_everything=True))
    wb = openpyxl.load_workbook(out.path)
    assert "Macros" not in wb.sheetnames and "Rec Support Sept" in wb.sheetnames
    assert not [c.value for row in wb["Rec Support Sept"].iter_rows() for c in row if c.value is not None]
    work = tmp_path / "pdfchk"
    ox.extract_template(str(out.path), str(work))
    tab = next(t for t in build_inventory(str(work)).tabs if t.name == "Rec Support Sept")
    assert tab.by_kind("picture")                                       # this year's pages shown


def test_the_planner_sees_hidden_sheets_and_what_each_sheet_draws_on(tmp_path: Path):
    from agent.evidence_map import cy_overview, workbook_links

    _rec_book(tmp_path / "rec.xlsx")
    text, sheets = cy_overview(["rec.xlsx"], tmp_path)
    assert "sheet 'Aging' (hidden)" in text and "uses ['Accrual Detail', 'Aging']" in text
    assert sheets["rec.xlsx"] == {"Rec Summary", "Accrual Detail", "Aging", "Old Notes"}
    _uses, files = workbook_links(tmp_path / "rec.xlsx")
    assert files == ["external workbook 1"]


def test_the_testing_agent_is_told_what_to_prove_not_which_tabs_to_find():
    from agent.evidence_map import plan_for_step, verify_map

    raw = {"steps": [{"test_step_id": "TS-1", "evidence": ["E1", "E2"]}],
           "evidence": [{"id": "E1", "what": "prepaid schedule", "py_tab": "Prepaid", "how_py_used": "tied to rec",
                         "proves": "the support agrees to the rec", "match": "equivalent",
                         "cy": [{"file": "rec.xlsx", "sheet": "Accrual Detail"}]},
                        {"id": "E2", "what": "Open PO report", "py_tab": None, "how_py_used": "u", "cy": []}]}
    m = verify_map(raw, {"TS-1"}, {"Prepaid"}, {"rec.xlsx": {"Accrual Detail"}})
    assert [e["match"] for e in m["evidence"]] == ["equivalent", "same"]       # unsaid is the old behaviour
    plan = plan_for_step(m, "TS-1")
    assert "To be proven: the support agrees to the rec" in plan and "an example is not a list of tabs" in plan
    assert "This year's version: NOT FOUND" in plan


def test_equivalent_evidence_on_ias_own_testing_tab_never_removes_it(tmp_path: Path):
    # A real run (an account reconciliation): the plan called the evidence on
    # IA's selection tab "equivalent"; the tab was taken for business support,
    # removed, and the build failed looking for it. IA's tab stays, rewritten,
    # with this year's evidence beside it.
    for label, cy in (("sheet", [{"file": "rec.xlsx", "sheet": "Accrual Detail"}]),
                      ("pdf and sheet", [{"file": "Rec.pdf", "sheet": None},
                                         {"file": "rec.xlsx", "sheet": "Accrual Detail"}])):
        d = tmp_path / label.replace(" ", "_")
        d.mkdir()
        _pdf_report(d / "Rec.pdf", 1, "Total 5,000.00")
        out = _equivalent_run(d, {"py_tab": "1", "py_cells": "", "cy": cy})
        names = openpyxl.load_workbook(out.path).sheetnames
        assert "1" in names and "Accrual Detail" in names, (label, names)
        assert names.index("Accrual Detail") == names.index("1") + 1


def test_tab_names_are_made_unique():
    from agent.ooxml.build_workpaper import unique_tab_names

    assert unique_tab_names(["Approval row_1", "Approval row_1", "approval ROW_1"], {"Summary"}) == \
        ["Approval row_1", "Approval row_1 (2)", "approval ROW_1 (3)"]
    long = "A" * 31
    assert unique_tab_names([long, long], set()) == [long, "A" * 27 + " (2)"]
    assert unique_tab_names(["Summary"], {"Summary"}) == ["Summary (2)"]


def test_one_of_ias_marks_is_repeated_for_each_further_item(tmp_path: Path):
    # Last year marked two items, a box and a note each; this year has more.
    class Repeats(Stub):
        def create(self, **kw):
            user = kw["messages"][0]["content"]
            if user.startswith("PY TAB '1'"):
                plan = self._edit(user, self.anchor)
                plan["elements"] += [
                    {"id": "R1", "action": "repeat", "copy_of": "105", "on": {"exhibit": "X1", "anchor": "9850995"}},
                    {"id": "R2", "action": "repeat", "copy_of": "104", "on": {"beside": "R1"},
                     "paragraphs": ["<s0>TM2</s0>"]},
                    {"id": "R3", "action": "repeat", "copy_of": "nope", "on": {"beside": "R1"}}]
                self.prompts.append(user)
                return Repeats._r(json.dumps(plan))
            return super().create(**kw)

        @staticmethod
        def _r(text):
            class _B:
                type = "text"
            b = _B()
            b.text = text

            class _R:
                content, usage = [b], None
            return _R()

    _py, out, _s = _run(tmp_path, stub=Repeats())
    work = tmp_path / "rep"
    ox.extract_template(str(out.path), str(work))
    tab = next(t for t in build_inventory(str(work)).tabs if t.name == "1")
    labels = {i.text.strip(): i for i in tab.items if i.text.strip() in ("TM1", "TM2")}
    assert set(labels) == {"TM1", "TM2"}
    outlines = [i for i in tab.items if i.kind == "outline"]
    assert len(outlines) == 2 and outlines[0].box.y != outlines[1].box.y       # two values marked
    ids = re.findall(r'<(?:\w+:)?cNvPr\b[^>]*?\bid="(\d+)"', tab.drawing_xml)
    assert len(ids) == len(set(ids))                                           # every shape id unique
    tm2 = labels["TM2"].box
    tm2_box = next(o.box for o in outlines if o.box.y <= tm2.y <= o.box.bottom)  # level with its own box
    assert tm2.x >= tm2_box.right - 10                                          # and beside it
