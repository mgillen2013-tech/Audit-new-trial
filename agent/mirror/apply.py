"""Write the CY edits into a copy of the PY. No judgment here -- only edits.

Every change is made IN the PY's own XML: a text box keeps its anchor,
fill, outline, font and paragraph settings and only its runs change; a
picture keeps its slot and is fitted inside it; a tickmark keeps its shape
and offset from its label and only moves. Anything the plan does not
mention is left exactly as the PY had it.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from typing import Any
from xml.sax.saxutils import escape

from agent.mirror.inventory import DrawingItem, Paragraph, TabInventory
from agent.mirror.rewrite import Exhibit, TabPlan, parse_tagged
from agent.ooxml import imaging
from agent.ooxml import ooxml_utils as ox
from agent.ooxml.layout import GAP, Slot, _fit

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


@dataclass
class ApplyReport:
    unplaced: list[str] = field(default_factory=list)
    removed: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    # (item id, PY text, CY text, PY lead-ins, CY lead-ins) for verification
    text_changes: list[tuple] = field(default_factory=list)
    # Where each element ended up: placed | kept | removed | unplaced
    status: dict[str, str] = field(default_factory=dict)
    # For placed elements: what they were placed on ({"exhibit", "anchor"} / {"heading"} / {"beside"})
    placed_on: dict[str, dict] = field(default_factory=dict)
    # Tickmarks whose value was not found: (label, value wanted, document, what was done)
    unplaced_marks: list[tuple[str, str, str, str]] = field(default_factory=list)
    # CY documents shown on this tab, as (source file, page)
    shown: list[tuple[str, int]] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Anchors
# ---------------------------------------------------------------------------


def _shape_xml(anchor_xml: str) -> str:
    m = re.search(r"<((?:\w+:)?(?:sp|pic|cxnSp))\b.*?</\1>", anchor_xml, re.S)
    return m.group(0) if m else ""


def _absolute(anchor_xml: str, box: Slot) -> str:
    """The same shape, re-anchored at an absolute position and size."""
    shape = _shape_xml(anchor_xml)
    shape = re.sub(r"<a:off\b[^>]*/>", f'<a:off x="{box.x}" y="{box.y}"/>', shape, count=1)
    shape = re.sub(r"<a:ext\b(?=[^>]*\bcx=)[^>]*/>", f'<a:ext cx="{box.cx}" cy="{box.cy}"/>', shape, count=1)
    return (f'<xdr:absoluteAnchor><xdr:pos x="{box.x}" y="{box.y}"/>'
            f'<xdr:ext cx="{box.cx}" cy="{box.cy}"/>{shape}<xdr:clientData/></xdr:absoluteAnchor>')


# ---------------------------------------------------------------------------
# Text
# ---------------------------------------------------------------------------


_PLAIN_RPR = '<a:rPr lang="en-US"/>'


def _run_xml(rpr: str, text: str) -> str:
    parts = text.split("\n")
    out = []
    for i, part in enumerate(parts):
        if i:
            out.append("<a:br/>")
        if part:
            out.append(f'<a:r>{rpr or _PLAIN_RPR}<a:t xml:space="preserve">{escape(part)}</a:t></a:r>')
    return "".join(out)


def rebuild_text(anchor_xml: str, item: DrawingItem, tab: TabInventory, paragraphs: list[str]) -> str:
    """Replace a text box's paragraphs, keeping everything else about it.

    Each new paragraph takes the PY paragraph's settings at the same
    position (alignment, spacing); a paragraph beyond the PY's count takes
    the last one's. Each run takes the format of its style tag, which is a
    format lifted verbatim from this box.
    """
    rpr_for = {s.key: s.rpr_xml for s in tab.styles.values()}
    valid = set(rpr_for)
    py_paras: list[Paragraph] = item.paragraphs or [Paragraph("", [])]
    body_paras = []
    for i, tagged in enumerate(paragraphs):
        ref = py_paras[min(i, len(py_paras) - 1)]
        default = next((k for k, _t in ref.runs if k != "br"), next(iter(valid), "s0"))
        runs = parse_tagged(tagged, valid, default)
        if runs:
            body_paras.append(f"<a:p>{ref.ppr_xml}" + "".join(_run_xml(rpr_for.get(k, ""), t) for k, t in runs) + "</a:p>")
        else:
            end = ref.end_rpr_xml or next((p.end_rpr_xml for p in py_paras if p.end_rpr_xml), "")
            body_paras.append(f"<a:p>{ref.ppr_xml}{end}</a:p>")
    tx = re.search(r"(<(?:\w+:)?txBody>)(.*?)(</(?:\w+:)?txBody>)", anchor_xml, re.S)
    if not tx:
        return anchor_xml
    head = re.match(r"\s*(<a:bodyPr\b[^>]*?(?:/>|>.*?</a:bodyPr>))?\s*(<a:lstStyle\b[^>]*?(?:/>|>.*?</a:lstStyle>))?", tx.group(2), re.S)
    body_pr = head.group(1) or "<a:bodyPr/>"
    lst = head.group(2) or "<a:lstStyle/>"
    # Longer than the PY text: let it spill visibly rather than be clipped
    # off the bottom of the box, where nobody would know it was there.
    new_len = sum(len(re.sub(r"</?s\d+>", "", p)) for p in paragraphs)
    if new_len > len(item.text) * 1.15:
        body_pr = body_pr.replace('vertOverflow="clip"', 'vertOverflow="overflow"')
    new_tx = f"{tx.group(1)}{body_pr}{lst}{''.join(body_paras)}{tx.group(3)}"
    return anchor_xml[: tx.start()] + new_tx + anchor_xml[tx.end():]


# ---------------------------------------------------------------------------
# Cells
# ---------------------------------------------------------------------------


def set_cells(sheet_path: str, values: dict[str, Any], sst: ox.SharedStrings,
              styles_by_ref: dict[str, int | None]) -> None:
    """Set (or clear, value None) individual cells, keeping each cell's
    format and every other cell of the sheet as it is.

    The PY cell decides the KIND of value too: where the PY held text, CY
    text is written ("07/01/2026" stays text); where it held a number or
    date, the CY value is written as one, so the PY's number or date format
    applies. Writing a date into a text-formatted PY cell shows a serial
    number; writing text into a date cell loses the format.
    """
    if not values:
        return
    with open(sheet_path, encoding="utf-8") as fh:
        xml = fh.read()
    xml = re.sub(r"<sheetData\s*/>", "<sheetData></sheetData>", xml, count=1)
    by_row: dict[int, dict[str, Any]] = {}
    for ref, v in values.items():
        m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
        if m:
            by_row.setdefault(int(m.group(2)), {})[m.group(1)] = v
    for row, cols in sorted(by_row.items()):
        row_re = re.compile(rf'<row\b[^>]*?\br="{row}"[^>]*?(?:/>|>(.*?)</row>)', re.S)
        m = row_re.search(xml)
        cells: dict[str, str] = {}
        if m and m.group(1):
            for c in re.finditer(r'<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?(?:/>|>.*?</c>)', m.group(1), re.S):
                cells[c.group(1)] = c.group(0)
        for col, value in cols.items():
            ref = f"{col}{row}"
            old_style = re.search(r'\bs="(\d+)"', cells.get(col, ""))
            style = int(old_style.group(1)) if old_style else styles_by_ref.get(ref)
            was_text = bool(re.search(r'\bt="(?:s|str|inlineStr)"', cells.get(col, "")))
            if isinstance(value, dict) and "formula" in value:
                # A formula, recalculated when Excel opens the file.
                cells[col] = (f'<c r="{ref}"' + (f' s="{style}"' if style is not None else "")
                              + f'><f>{escape(value["formula"].lstrip("="))}</f></c>')
            elif value is None or value == "":
                cells[col] = f'<c r="{ref}"' + (f' s="{style}"' if style is not None else "") + "/>"
            elif was_text and not isinstance(value, (int, float)) and not hasattr(value, "year"):
                cells[col] = ox.cell_xml(ref, str(value), style=style, sst=sst)
            else:
                cells[col] = ox.cell_xml(ref, _typed(value), style=style, sst=sst)
        ordered = "".join(cells[c] for c in sorted(cells, key=ox.col_letter_to_index))
        if m:
            open_tag = re.sub(r'\sspans="[^"]*"', "", re.match(r"<row\b[^>]*?(?=/?>)", m.group(0)).group(0))
            xml = xml[: m.start()] + f"{open_tag}>{ordered}</row>" + xml[m.end():]
        else:
            later = [x for x in re.finditer(r'<row\b[^>]*?\br="(\d+)"', xml) if int(x.group(1)) > row]
            at = later[0].start() if later else xml.index("</sheetData>")
            xml = xml[:at] + f'<row r="{row}">{ordered}</row>' + xml[at:]
    with open(sheet_path, "w", encoding="utf-8") as fh:
        fh.write(xml)


def _typed(value: Any) -> Any:
    """Numbers as numbers and dates as dates, so the PY cell's own number or
    date format applies; text as text."""
    if isinstance(value, (int, float)) or hasattr(value, "year"):
        return value
    s = str(value).strip()
    import datetime as _dt

    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return _dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    plain = s.replace(",", "").replace("$", "")
    if re.fullmatch(r"-?\d+(?:\.\d+)?", plain) and not (len(plain) > 1 and plain.startswith("0") and "." not in plain):
        return float(plain) if "." in plain else int(plain)
    return s


def recalc_on_open(work_dir: str, sheet_path: str) -> None:
    """Drop cached formula results on this sheet and ask Excel to
    recalculate on open, so an IA recalculation never shows PY numbers."""
    with open(sheet_path, encoding="utf-8") as fh:
        xml = fh.read()
    xml = re.sub(r"(<c\b[^>]*>\s*<f\b[^>]*?(?:/>|>.*?</f>))\s*<v>.*?</v>", r"\1", xml, flags=re.S)
    with open(sheet_path, "w", encoding="utf-8") as fh:
        fh.write(xml)
    wb_path = os.path.join(work_dir, "xl", "workbook.xml")
    with open(wb_path, encoding="utf-8") as fh:
        wb = fh.read()
    if "<calcPr" in wb:
        if "fullCalcOnLoad" not in wb:
            wb = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', wb, count=1)
    else:
        wb = wb.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>', 1) if "<extLst" not in wb else \
            wb.replace("<extLst", '<calcPr fullCalcOnLoad="1"/><extLst', 1)
    with open(wb_path, "w", encoding="utf-8") as fh:
        fh.write(wb)


# ---------------------------------------------------------------------------
# Embedded objects
# ---------------------------------------------------------------------------


def remove_embedded_objects(work_dir: str, sheet_num: int) -> bool:
    """Remove a tab's embedded files (the PY's attached emails). They are
    PY evidence; a CY workpaper carrying them would present last year's
    support as this year's."""
    sheet_path = os.path.join(work_dir, "xl", "worksheets", f"sheet{sheet_num}.xml")
    with open(sheet_path, encoding="utf-8") as fh:
        xml = fh.read()
    if "<oleObjects" not in xml and "oleObject" not in xml:
        return False
    xml = re.sub(r"<mc:AlternateContent\b(?:(?!</mc:AlternateContent>).)*?<oleObjects?\b.*?</mc:AlternateContent>", "", xml, flags=re.S)
    xml = re.sub(r"<oleObjects\b.*?</oleObjects>", "", xml, flags=re.S)
    # The VML that drew the object's icon goes too, unless it also holds
    # cell comments (which are not PY evidence and stay).
    rels_path = os.path.join(work_dir, "xl", "worksheets", "_rels", f"sheet{sheet_num}.xml.rels")
    if os.path.exists(rels_path):
        with open(rels_path, encoding="utf-8") as fh:
            rels = fh.read()
        for rel in re.finditer(r"<Relationship\b[^>]*/>", rels):
            tag = rel.group(0)
            rid = re.search(r'\bId="([^"]+)"', tag).group(1)
            target = re.search(r'\bTarget="([^"]+)"', tag).group(1)
            if "vmlDrawing" in target:
                vml_path = ox._part_path(work_dir, "xl/worksheets", target)
                vml = open(vml_path, encoding="utf-8", errors="ignore").read() if os.path.exists(vml_path) else ""
                if 'ObjectType="Note"' not in vml:
                    xml = re.sub(rf'<legacyDrawing\b[^>]*r:id="{re.escape(rid)}"[^>]*/>', "", xml)
                    rels = rels.replace(tag, "")
            elif target.endswith((".bin", ".emf", ".wmf")) and "printerSettings" not in target:
                if not re.search(rf'r:id="{re.escape(rid)}"', xml):
                    rels = rels.replace(tag, "")
        with open(rels_path, "w", encoding="utf-8") as fh:
            fh.write(rels)
    with open(sheet_path, "w", encoding="utf-8") as fh:
        fh.write(xml)
    return True


# ---------------------------------------------------------------------------
# One selection tab's drawing
# ---------------------------------------------------------------------------


def _crop(image, crop: dict | None, notes: list[str], label: str):
    """Cut a CY page down to the part the PY showed, as the model named it
    (first and last line of that part). Full width, so nothing to either
    side of a value is lost. Not found: the whole page, and a note."""
    if not crop or not (crop.get("from") or crop.get("to")):
        return image
    try:
        words = imaging.ocr_words(image)
    except Exception:  # noqa: BLE001
        return image
    tops = []
    for key in ("from", "to"):
        text = str(crop.get(key) or "").strip()
        if not text:
            continue
        token = text.split()[0]
        try:
            _x, y, _w, h = imaging.find_anchor_box(words, token)
            tops.append((y, y + h))
        except ValueError:
            notes.append(f"{label}: crop line {text!r} not found; the whole page is shown")
            return image
    if not tops:
        return image
    pad = 20
    y0 = max(0, min(t for t, _b in tops) - pad)
    y1 = min(image.height, max(b for _t, b in tops) + pad)
    return image.crop((0, y0, image.width, y1)) if y1 - y0 > 20 else image


@dataclass
class PlacedExhibit:
    exhibit: Exhibit
    box: Slot
    image: Any  # PIL image
    words: list | None = None


def _number(text: str) -> float | None:
    """A figure however it is written: "80", "80%", "80.00", "$1,234",
    "(1,234)" and "1,234-" (a JDE negative) all read as numbers."""
    s = text.strip().strip(".,:;")
    neg = s.startswith("(") and s.endswith(")") or s.endswith("-")
    s = s.strip("()").rstrip("-").replace("$", "").replace(",", "").rstrip("%")
    if not re.fullmatch(r"-?\d+(?:\.\d+)?", s):
        return None
    return -float(s) if neg else float(s)


def _candidates(words: list, needle: str) -> list:
    """Words that are the value asked for: the exact text first, then the same
    figure written another way, then text containing it. Containing alone
    took "80" to be the first "180" or "1,680" on the page."""
    exact = [w for w in words if w.text.strip(".,:;") == needle]
    if exact:
        return exact
    value = _number(needle)
    if value is not None:
        same = [w for w in words if _number(w.text) == value]
        if same:
            return same
    return [w for w in words if needle in w.text]


def _hint_centres(words: list, hint: str, axis: str) -> list[float]:
    """Where a row label (its line) or a column heading (its x) sits --
    every place its most telling word appears; a row label's words often
    recur in the page title."""
    tokens = sorted((t for t in re.split(r"\s+", hint.strip()) if len(t.strip("%#$")) > 1), key=len, reverse=True)
    for t in tokens or [hint.strip()]:
        hits = [w for w in words if t and t.lower() in w.text.lower()]
        if hits:
            return [w.top + w.height / 2 if axis == "y" else w.left + w.width / 2 for w in hits]
    return []


def _locate(placed: PlacedExhibit, anchor: str, row: str = "", column: str = "") -> Slot | None:
    """The anchor text's box on a placed exhibit, in sheet EMU. When the
    value appears more than once, the row label and column heading the
    editor named pick the one meant."""
    if placed.words is None:
        try:
            placed.words = imaging.ocr_words(placed.image)
        except Exception:  # noqa: BLE001
            placed.words = []
    scale = placed.box.cx / placed.image.width

    def to_sheet(px, py, pw, ph) -> Slot:
        return Slot(placed.box.x + int(px * scale), placed.box.y + int(py * scale),
                    max(1, int(pw * scale)), max(1, int(ph * scale)))

    tokens = anchor.split()
    if len(tokens) > 1:
        try:
            return to_sheet(*imaging.find_anchor_box(placed.words, tokens[0], extra_words=len(tokens) - 1))
        except ValueError:
            pass
    attempts = [tokens[0]] if len(tokens) == 1 else tokens[1:]
    for t in tokens:
        stripped = t.strip("$()").replace(",", "")
        if stripped and stripped != t:
            attempts.append(stripped)
    ys = _hint_centres(placed.words, row, "y") if row else []
    xs = _hint_centres(placed.words, column, "x") if column else []
    for needle in attempts:
        found = _candidates(placed.words, needle)
        if not found:
            continue

        def miss(w) -> float:
            d = 0.0
            if ys:
                d += min(abs(w.top + w.height / 2 - y) for y in ys)
            if xs:
                d += min(abs(w.left + w.width / 2 - x) for x in xs)
            return d

        w = min(found, key=lambda w: (miss(w), w.top, w.left))
        pad = 6
        return to_sheet(w.left - pad, w.top - pad, w.width + 2 * pad, w.height + 2 * pad)
    return None


def _ocr_lines(words: list) -> list[str]:
    """OCR words regrouped into reading-order lines, for a second look."""
    rows: list[list] = []
    for w in sorted(words, key=lambda w: (w.top, w.left)):
        if rows and abs(rows[-1][0].top - w.top) <= max(4, w.height // 2):
            rows[-1].append(w)
        else:
            rows.append([w])
    return [" ".join(x.text for x in sorted(r, key=lambda w: w.left)) for r in rows]


def _with_flips(xml: str, flip_h: bool, flip_v: bool) -> str:
    def fix(m: re.Match) -> str:
        tag = re.sub(r'\sflip[HV]="[^"]*"', "", m.group(0))
        attrs = (' flipH="1"' if flip_h else "") + (' flipV="1"' if flip_v else "")
        return tag[:-1] + attrs + ">" if not tag.endswith("/>") else tag[:-2] + attrs + "/>"
    return re.sub(r"<a:xfrm\b[^>]*>", fix, xml, count=1)


def apply_tab(
    work_dir: str,
    tab: TabInventory,
    plan: TabPlan,
    exhibits: dict[str, Exhibit],
    support_dir: str,
    *,
    data_row_cell_box,   # (heading) -> Slot | None
    relocate=None,       # (exhibit, anchor, page lines) -> better anchor | None
    cell_ref_box=None,   # ("F12") -> Slot | None
) -> ApplyReport:
    """Carry out the model's decisions for one tab's drawing. Nothing here
    decides what an element is; an element the plan does not mention is
    left exactly as the PY had it."""
    report = ApplyReport()
    xml = tab.drawing_xml
    rels_path = os.path.join(work_dir, "xl", "drawings", "_rels", f"{tab.drawing_part}.rels")
    rels = open(rels_path, encoding="utf-8").read() if os.path.exists(rels_path) else (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
    media_dir = os.path.join(work_dir, "xl", "media")
    os.makedirs(media_dir, exist_ok=True)
    by_id = {i.id: i for i in tab.items}
    final: dict[str, str] = {}          # element id -> replacement anchor XML ("" = removed)
    appended: list[str] = []          # CY pictures with no PY slot
    appended_frames: list[str] = []   # and their frames

    def anchor_of(item: DrawingItem) -> str:
        return xml[item.span[0]: item.span[1]]

    def _load(x: Exhibit):
        return imaging.load_and_prepare(os.path.join(support_dir, x.source_file), x.page)[0]

    def _new_media(image) -> str:
        n = 1
        while os.path.exists(os.path.join(media_dir, f"image{n}.png")):
            n += 1
        image.save(os.path.join(media_dir, f"image{n}.png"))
        rid = f"rIdMirror{n}"
        nonlocal rels
        rels = rels.replace("</Relationships>", f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/'
                            f'officeDocument/2006/relationships/image" Target="../media/image{n}.png"/></Relationships>', 1)
        return rid

    # --- pictures: CY exhibits into the PY's slots (frames follow) ---
    placed: dict[str, PlacedExhibit] = {}
    new_box: dict[str, Slot] = {}
    frames = tab.by_kind("frame")
    pictures = tab.by_kind("picture")
    used_frames: set[str] = set()
    fitted: list[tuple] = []   # (PY picture, its frame, CY exhibit, image, box fitted in the PY slot)
    for pic in pictures:
        frame = next((f for f in frames if f.id not in used_frames and _overlap(f.box, pic.box) > 0.8), None)
        if frame:
            used_frames.add(frame.id)
        decision = plan.pictures.get(pic.id)
        if decision is None:
            # Last year's evidence is never kept: undecided, it goes.
            final[pic.id] = ""
            if frame:
                final[frame.id] = ""
            report.removed.append(f"PY exhibit {pic.name!r} (not decided on; last year's evidence is not kept)")
            continue
        exhibit = exhibits.get(decision["exhibit"]) if decision.get("exhibit") else None
        if exhibit is None:
            final[pic.id] = ""
            if frame:
                final[frame.id] = ""
            report.removed.append(f"PY exhibit {pic.name!r} (no CY counterpart)")
            continue
        try:
            image = _crop(_load(exhibit), decision.get("crop"), report.notes, f"{exhibit.source_file} p.{exhibit.page + 1}")
        except Exception as exc:  # noqa: BLE001
            final[pic.id] = ""
            if frame:
                final[frame.id] = ""
            report.unplaced.append(f"{exhibit.source_file} p.{exhibit.page + 1} could not be read: {exc}")
            continue
        w, h = _fit(image.width, image.height, pic.box.cx, pic.box.cy)
        fitted.append((pic, frame, exhibit, image, Slot(pic.box.x, pic.box.y, w, h)))

    # A CY page shorter than last year's slot leaves a hole under it: what
    # sat below the slot moves up by the difference, so the tab keeps the
    # PY's spacing rather than its slot sizes.
    shift = {k: v for k, v in close_gaps([(pic, box) for pic, _f, _x, _im, box in fitted], tab.items).items()
             if _movable(anchor_of(by_id[k]))}

    def moved(item: DrawingItem) -> Slot:
        return Slot(item.box.x, item.box.y - shift.get(item.id, 0), item.box.cx, item.box.cy)

    for pic, frame, exhibit, image, box in fitted:
        box = Slot(box.x, box.y - shift.get(pic.id, 0), box.cx, box.cy)
        rid = _new_media(image)
        final[pic.id] = _absolute(re.sub(r'r:embed="[^"]*"', f'r:embed="{rid}"', anchor_of(pic), count=1), box)
        if frame:
            final[frame.id] = _absolute(anchor_of(frame), box)
        placed[exhibit.id] = PlacedExhibit(exhibit, box, image)
        report.shown.append((exhibit.source_file, exhibit.page))
        new_box[pic.id] = box

    # --- CY exhibits with no PY slot: continue the PY's own picture grid ---
    if plan.extra_exhibits:
        others = [moved(i) for i in tab.items if i.kind not in ("picture", "frame")
                  and plan.elements.get(i.id, {}).get("action") != "remove"]
        shown_boxes = [new_box[p.id] for p in pictures if p.id in new_box] or [p.box for p in pictures]
        cells = continue_grid(shown_boxes, others, len(plan.extra_exhibits))
        frame_xml = anchor_of(frames[0]) if frames else ""
        pic_xml = anchor_of(pictures[0]) if pictures else ""
        for n, x_id in enumerate(plan.extra_exhibits):
            exhibit = exhibits[x_id]
            try:
                image = _load(exhibit)
            except Exception as exc:  # noqa: BLE001
                report.unplaced.append(f"{exhibit.source_file} p.{exhibit.page + 1} could not be read: {exc}")
                continue
            cell = cells[n]
            w, h = _fit(image.width, image.height, cell.cx, cell.cy)
            box = Slot(cell.x, cell.y, w, h)
            rid = _new_media(image)
            if pic_xml:
                anchor = re.sub(r'r:embed="[^"]*"', f'r:embed="{rid}"', pic_xml, count=1)
                anchor = re.sub(r'(<(?:\w+:)?cNvPr\b[^>]*\bid=")\d+(")', rf"\g<1>{90000 + n}\2", anchor, count=1)
            else:
                anchor = _fresh_pic(rid, 90000 + n)
            appended.append(_absolute(anchor, box))
            if frame_xml:
                fr = re.sub(r'(<(?:\w+:)?cNvPr\b[^>]*\bid=")\d+(")', rf"\g<1>{91000 + n}\2", frame_xml, count=1)
                appended_frames.append(_absolute(fr, box))
            placed[exhibit.id] = PlacedExhibit(exhibit, box, image)
            report.shown.append((exhibit.source_file, exhibit.page))

    # --- elements: exactly what the model decided ---
    body: dict[str, str] = {}
    for eid, d in plan.elements.items():
        item = by_id.get(eid)
        if item is None:
            continue
        xml_ = anchor_of(item)
        if d.get("paragraphs") and item.kind == "text":
            xml_ = rebuild_text(xml_, item, tab, d["paragraphs"])
            report.text_changes.append((eid, item.text, "\n".join(
                re.sub(r"</?s\d+>", "", p).replace("<br/>", "\n") for p in d["paragraphs"]).strip(),
                _labels(item, tab), _cy_labels(d["paragraphs"], item, tab)))
        elif item.kind == "text":
            report.text_changes.append((eid, item.text, "" if d["action"] == "remove" else item.text,
                                        _labels(item, tab), _labels(item, tab)))
        if item.kind == "object" and d["action"] != "remove":
            # An embedded file is last year's evidence: never kept.
            d = {**d, "action": "remove"}
            plan.elements[eid] = d
        body[eid] = xml_
        report.status.setdefault(eid, {"remove": "removed", "place": "pending"}.get(d["action"], "kept"))
        if d["action"] == "remove":
            final[eid] = ""
            report.removed.append(f"{item.kind} {item.name!r}")
        elif d["action"] in ("keep", "replace"):
            if shift.get(eid) and _movable(anchor_of(item)):
                final[eid] = _absolute(xml_, moved(item))
            elif xml_ != anchor_of(item):
                final[eid] = xml_
        if item.kind == "object":
            report.notes.append(f"embedded file {item.name!r} removed: it is last year's -- attach the CY equivalent")

    # Placements: direct targets first, then "beside" (which needs the
    # other element's new position), then lines between elements.
    pending = {eid: d for eid, d in plan.elements.items() if d["action"] == "place" and eid in by_id}
    # Repeats: one of IA's marks again, for each item this year has beyond
    # last year's -- a copy of the PY element (its look, its offset from its
    # box), placed like any other. Last year tied two reconciling items with
    # a box and a "Refer tab..." note each; this year has ten.
    repeated: list[str] = []
    next_id = max([int(x) for x in re.findall(r'<(?:\w+:)?cNvPr\b[^>]*?\bid="(\d+)"', xml)] + [0]) + 1
    for rid, d in plan.repeats.items():
        src = by_id.get(d["copy_of"])
        if src is None or rid in by_id:
            continue
        clone = anchor_of(src)
        if d.get("paragraphs") and src.kind == "text":
            clone = rebuild_text(clone, src, tab, d["paragraphs"])
        clone = re.sub(r'(<(?:\w+:)?cNvPr\b[^>]*?\bid=")\d+(")', rf"\g<1>{next_id}\2", clone, count=1)
        clone = re.sub(r'(<(?:\w+:)?cNvPr\b[^>]*?\bname=")[^"]*(")', rf"\g<1>{escape(src.name)} {next_id}\2", clone,
                       count=1)
        next_id += 1
        by_id[rid] = DrawingItem(rid, f"{src.name} {next_id - 1}", src.kind, src.box, (-1, -1), src.paragraphs)
        body[rid] = clone
        pending[rid] = {"action": "place", "on": d["on"]}
        repeated.append(rid)
    every = {**plan.elements, **{r: pending[r] for r in repeated}}
    aside: dict[str, int] = {}   # labels left beside each exhibit, for stacking
    labelled = {d["on"]["beside"] for d in pending.values() if "beside" in d["on"]}
    for _pass in range(4):
        for eid, d in list(pending.items()):
            item, on = by_id[eid], d["on"]
            target: Slot | None = None
            if "exhibit" in on:
                hints = {"row": on.get("row", ""), "column": on.get("column", "")}
                hit = _locate(placed[on["exhibit"]], on["anchor"], **hints) if on["exhibit"] in placed else None
                if hit is None and relocate is not None and on["exhibit"] in placed:
                    # A second look: the page's own words, and the value
                    # wanted -- which exact text on this page is it?
                    px = placed[on["exhibit"]]
                    lines = _ocr_lines(px.words or [])
                    better = relocate(px.exhibit, on["anchor"], lines)
                    if better and better != on["anchor"]:
                        hit = _locate(px, better, **hints)
                        if hit is not None:
                            report.notes.append(f"{item.kind} {item.text[:12] or item.name!r}: placed on {better!r} "
                                                f"(a second look; first asked for {on['anchor']!r})")
                            on = {**on, "anchor": better}
                if hit is not None:
                    pad = 45_720
                    rect = Slot(hit.x - pad, hit.y - pad, hit.cx + 2 * pad, hit.cy + 2 * pad)
                    target = rect if item.kind != "text" else Slot(rect.right + 45_720, rect.y, item.box.cx, item.box.cy)
            elif "heading" in on:
                cell = data_row_cell_box(on["heading"])
                if cell is not None:
                    target = cell if item.kind != "text" else Slot(cell.right + 45_720, cell.y, item.box.cx, item.box.cy)
            elif "cell" in on:
                cell = cell_ref_box(on["cell"]) if cell_ref_box is not None else None
                if cell is not None:
                    pad = 22_860
                    rect = Slot(cell.x - pad, cell.y - pad, cell.cx + 2 * pad, cell.cy + 2 * pad)
                    target = rect if item.kind != "text" else Slot(rect.right + 45_720, rect.y, item.box.cx, item.box.cy)
            elif "beside" in on:
                other = on["beside"]
                if other in pending:
                    continue  # wait for it
                # Beside something that was removed or could not be placed is
                # nowhere: drawing it at the other element's OLD position put a
                # label on last year's spot and counted it as placed.
                if report.status.get(other) in ("removed", "unplaced"):
                    ref_new = None
                else:
                    ref_new = new_box.get(other, moved(by_id[other]) if other in by_id else None)
                if ref_new is not None:
                    target = _label_spot(item.box, by_id[other].box, ref_new)
            pending.pop(eid)
            if target is None:
                report.status[eid] = "unplaced"
                what = item.text.strip()[:20] or item.name
                # The value a "beside" label was for is its outline's.
                via = every.get(on.get("beside", ""), {}).get("on", {}) if "beside" in on else on
                ex_id = via.get("exhibit")
                if ex_id in placed and item.kind == "text":
                    # A tickmark label whose value was not found stays in
                    # sight, beside the top of the page it belongs on, for
                    # the reviewer to put on the value -- removing it lost
                    # the tick without a trace.
                    px = placed[ex_id]
                    n = aside.get(ex_id, 0)
                    aside[ex_id] = n + 1
                    spot = Slot(px.box.right + 91_440, px.box.y + n * (item.box.cy + 45_720), item.box.cx, item.box.cy)
                    final[eid] = _absolute(body.get(eid, anchor_of(item)), spot)
                    where = f"left beside {px.exhibit.source_file} p.{px.exhibit.page + 1}"
                else:
                    final[eid] = ""
                    where = "removed"
                report.unplaced.append(f"{item.kind} {what!r}: target {on} not found on the CY evidence ({where})")
                # One line per tickmark: its label, or an outline nobody labels.
                if item.kind == "text" or eid not in labelled:
                    doc = placed[ex_id].exhibit if ex_id in placed else None
                    report.unplaced_marks.append(
                        (what, via.get("anchor") or via.get("cell") or via.get("heading") or "",
                         f"{doc.source_file} p.{doc.page + 1}" if doc else "this tab", where))
                continue
            new_box[eid] = target
            report.status[eid] = "placed"
            report.placed_on[eid] = on
            final[eid] = _absolute(body.get(eid, anchor_of(item)), target)
    for eid in pending:  # circular "beside" references
        report.unplaced.append(f"element {eid}: placed beside an element that was never placed; left where it was")

    for eid, d in plan.elements.items():
        if d["action"] != "connect" or eid not in by_id:
            continue
        a = new_box.get(d["from"], moved(by_id[d["from"]]))
        b = new_box.get(d["to"], moved(by_id[d["to"]]))
        x1, y1 = a.x + a.cx // 2, a.y + a.cy // 2
        # To the nearest edge of the target, so the arrowhead touches it.
        x2 = b.x if x1 < b.x else (b.right if x1 > b.right else b.x + b.cx // 2)
        y2 = b.y if y1 < b.y else (b.bottom if y1 > b.bottom else b.y + b.cy // 2)
        box = Slot(min(x1, x2), min(y1, y2), max(1, abs(x2 - x1)), max(1, abs(y2 - y1)))
        final[eid] = _with_flips(_absolute(anchor_of(by_id[eid]), box), x2 < x1, y2 < y1)

    if any(by_id[e].kind == "object" for e, d in plan.elements.items() if d["action"] == "remove" and e in by_id):
        remove_embedded_objects(work_dir, tab.sheet_num)

    # Write back, last span first so earlier spans stay valid. Pictures
    # (and their frames) go to the back of the drawing: Excel draws in
    # order, and a page written after the tickmarks covered them -- a
    # placed tickmark was there but hidden behind the screenshot.
    on_top = [final.pop(r) for r in repeated if final.get(r)]
    for r in repeated:
        final.pop(r, None)
    to_back = {eid for eid in final if final[eid] and by_id[eid].kind in ("picture", "frame")}
    for eid in sorted(final, key=lambda e: -by_id[e].span[0]):
        s0, e0 = by_id[eid].span
        xml = xml[:s0] + ("" if eid in to_back else final[eid]) + xml[e0:]
    in_order = sorted(to_back, key=lambda e: by_id[e].span[0])
    back = ([final[e] for e in in_order if by_id[e].kind == "picture"] + appended
            + [final[e] for e in in_order if by_id[e].kind == "frame"] + appended_frames)
    if back:
        root_tag = re.search(r"<((?:\w+:)?wsDr)\b[^>]*?(/?)>", xml)
        if root_tag and root_tag.group(2):   # an empty drawing: <xdr:wsDr .../>
            opened = root_tag.group(0)[:-2] + ">"
            xml = xml[: root_tag.start()] + opened + f"</{root_tag.group(1)}>" + xml[root_tag.end():]
            at = root_tag.start() + len(opened)
        else:
            at = root_tag.end() if root_tag else 0
        xml = xml[:at] + "".join(back) + xml[at:]
    if on_top:   # repeated marks: drawn last, over the pages they mark
        close = re.search(r"</(?:\w+:)?wsDr>\s*$", xml)
        at = close.start() if close else len(xml)
        xml = xml[:at] + "".join(on_top) + xml[at:]
    # Shapes written here use the xdr:, a: and r: prefixes. A drawing from a
    # non-Excel writer may declare none of them (a default namespace
    # instead); undeclared, they make the part malformed.
    root = re.search(r"<((?:\w+:)?wsDr)\b[^>]*>", xml)
    if root:
        decls = ""
        for prefix, uri in (("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"),
                            ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"), ("r", R_NS)):
            if f"xmlns:{prefix}=" not in root.group(0):
                decls += f' xmlns:{prefix}="{uri}"'
        if decls:
            xml = xml[: root.start()] + f"<{root.group(1)}{decls}" + xml[root.start() + 1 + len(root.group(1)):]

    with open(os.path.join(work_dir, "xl", "drawings", tab.drawing_part), "w", encoding="utf-8") as fh:
        fh.write(xml)
    os.makedirs(os.path.dirname(rels_path), exist_ok=True)
    with open(rels_path, "w", encoding="utf-8") as fh:
        fh.write(rels)
    return report


def rewrite_texts(work_dir: str, tab: TabInventory, paragraphs_by_id: dict[str, list[str]]) -> list[str]:
    """Replace the paragraphs of some text elements on a tab as it now
    stands (each keeps its box, position and formats); everything else on
    the drawing is untouched. Returns the ids rewritten."""
    if not tab.drawing_part or not paragraphs_by_id:
        return []
    xml = tab.drawing_xml
    by_id = {i.id: i for i in tab.items}
    done = []
    for eid in sorted((e for e in paragraphs_by_id if e in by_id), key=lambda e: -by_id[e].span[0]):
        s0, e0 = by_id[eid].span
        xml = xml[:s0] + rebuild_text(xml[s0:e0], by_id[eid], tab, paragraphs_by_id[eid]) + xml[e0:]
        done.append(eid)
    with open(os.path.join(work_dir, "xl", "drawings", tab.drawing_part), "w", encoding="utf-8") as fh:
        fh.write(xml)
    return done


def _labels(item: DrawingItem, tab: TabInventory) -> list[str]:
    """Each paragraph's lead-in, where the PY set it apart by FORMAT (a bold
    or coloured first run followed by a differently formatted one) -- e.g.
    "Test Step 1: ". Derived from the PY's formatting, not from a list of
    words, so it works whatever a PY calls its sections."""
    out = []
    for p in item.paragraphs:
        runs = [(k, t) for k, t in p.runs if k != "br"]
        if len(runs) >= 2 and runs[0][0] != runs[1][0]:
            st = tab.styles.get(runs[0][0])
            if st and (st.bold or (st.color and st.color.upper() != "000000")):
                out.append(runs[0][1].strip())
    return out


def _cy_labels(paragraphs: list[str], item: DrawingItem, tab: TabInventory) -> list[str]:
    from agent.mirror.rewrite import parse_tagged

    valid = set(tab.styles)
    out = []
    for p in paragraphs:
        runs = parse_tagged(p, valid, "")
        if len(runs) >= 2 and runs[0][0] != runs[1][0]:
            st = tab.styles.get(runs[0][0])
            if st and (st.bold or (st.color and st.color.upper() != "000000")):
                out.append(runs[0][1].strip())
    return out


def _label_spot(py_label: Slot, py_box: Slot, new_box: Slot) -> Slot:
    """Where the label goes beside the moved box: on the SAME SIDE of it as
    in the PY, at the same gap. Copying the raw PY offset put labels on top
    of the value whenever the CY box was wider than the PY's."""
    lcx, lcy = py_label.x + py_label.cx / 2, py_label.y + py_label.cy / 2
    if lcx >= py_box.right:                       # right of the box
        x = new_box.right + max(0, py_label.x - py_box.right)
    elif lcx <= py_box.x:                         # left of the box
        x = new_box.x - max(0, py_box.x - py_label.right) - py_label.cx
    else:                                         # over it horizontally
        x = new_box.x + (py_label.x - py_box.x)
    if lcy >= py_box.bottom:                      # below
        y = new_box.bottom + max(0, py_label.y - py_box.bottom)
    elif lcy <= py_box.y:                         # above
        y = new_box.y - max(0, py_box.y - py_label.bottom) - py_label.cy
    else:                                         # level with it
        y = new_box.y + (new_box.cy - py_label.cy) // 2
    # Never on top of the value: if the PY label overlapped its box (both
    # axes "over"), move it to the right of the new box.
    candidate = Slot(int(max(0, x)), int(max(0, y)), py_label.cx, py_label.cy)
    if candidate.overlaps(new_box):
        candidate = Slot(new_box.right + 45_720, new_box.y + (new_box.cy - py_label.cy) // 2, py_label.cx, py_label.cy)
    return candidate


def _movable(anchor_xml: str) -> bool:
    """An anchor that can be re-written at a new position: one plain shape,
    picture or line (not a group, not a wrapped embedded object)."""
    return not anchor_xml.lstrip().startswith("<mc:") and bool(_shape_xml(anchor_xml)) \
        and not re.search(r"<(?:\w+:)?grpSp\b", anchor_xml)


def close_gaps(fitted: list[tuple[DrawingItem, Slot]], items: list[DrawingItem],
               min_gap: int = 228_600) -> dict[str, int]:
    """How far up each element moves when this year's pages are shorter than
    last year's picture slots: {element id: EMU}.

    An element moves by the space freed above it -- the least of the
    pictures directly above it (a page shorter than its slot frees its slot's
    difference, and passes on what it moved itself). Under two pictures side
    by side, one shorter and one not, it does not move. Elements beside a
    picture, and those under nothing, stay where they are.
    """
    shrink = {pic.id: max(0, pic.box.cy - box.cy) for pic, box in fitted}
    pictures = [i for i in items if i.kind == "picture"]
    tol = 91_440
    moved: dict[str, int] = {}
    for it in sorted(items, key=lambda i: (i.box.y, i.box.x)):
        above = [p for p in pictures if p.id != it.id and p.box.bottom <= it.box.y + tol
                 and p.box.x < it.box.right and it.box.x < p.box.right]
        if not above:
            continue
        d = min(moved.get(p.id, 0) + shrink.get(p.id, 0) for p in above)
        if d >= min_gap:
            moved[it.id] = d
    return moved


def continue_grid(pictures: list[Slot], obstacles: list[Slot], count: int) -> list[Slot]:
    """Where `count` more exhibits go when the CY has more than the PY had
    picture slots: in the PY's own layout.

    The layout is read from the PY pictures: their typical size, their rows
    and the gaps between them. Extras go side by side -- first in the free
    positions of the PY's last row, then in new rows below at the same x
    positions, at the PY's own gaps between pictures. A PY with one picture
    per row still gets them across, beside its pictures. Nothing is put on
    top of another element of the tab (IA's text, its marks): a position
    that would be is moved down past it.
    """
    if count <= 0:
        return []
    inch = 914_400
    if pictures:
        cell_w = sorted(p.cx for p in pictures)[len(pictures) // 2]
        cell_h = sorted(p.cy for p in pictures)[len(pictures) // 2]
    else:
        cell_w, cell_h = int(5.5 * inch), 7 * inch

    # Rows: pictures whose tops are within an inch of each other.
    bands: list[list[Slot]] = []
    for s in sorted(pictures, key=lambda s: (s.y, s.x)):
        if bands and s.y - bands[-1][0].y <= inch:
            bands[-1].append(s)
        else:
            bands.append([s])
    # Side by side: two pictures level with each other at some point (their
    # tops need not line up). Its columns are the pictures' x positions.
    side_by_side = any(a.y < b.bottom and b.y < a.bottom and (a.right <= b.x or b.right <= a.x)
                       for i, a in enumerate(pictures) for b in pictures[i + 1:])
    xs: list[int] = []
    for x in sorted(s.x for s in pictures):
        if not xs or x - xs[-1] > inch:
            xs.append(x)
    if side_by_side:
        columns = xs
    else:
        # One picture per row: the extras still go across, beside them. A
        # real run stacked them in one line under a PY like this and the
        # reviewer read it as not mirroring the PY (it once ran a tab 29
        # inches deep).
        start = xs[0] if xs else 0
        columns = [start, start + cell_w + GAP]
    # The PY's own gaps: across between its columns, down between rows.
    across = [b - a - cell_w for a, b in zip(columns, columns[1:]) if b - a > cell_w] if side_by_side else []
    down = [min(s.y for s in b) - max(s.bottom for s in a) for a, b in zip(bands, bands[1:])
            if min(s.y for s in b) > max(s.bottom for s in a)]
    gap_y = sorted(down)[len(down) // 2] if down else GAP
    gap_y = max(GAP, min(gap_y, inch))
    if across:
        gap_x = max(GAP, sorted(across)[len(across) // 2])
        columns = [columns[0] + k * (cell_w + gap_x) for k in range(len(columns))]
    elif side_by_side:
        columns = [columns[0] + k * (cell_w + GAP) for k in range(len(columns))]

    taken: list[Slot] = list(pictures)
    cells: list[Slot] = []

    def clear(box: Slot) -> Slot:
        moved = True
        while moved:
            moved = False
            for other in (*obstacles, *taken):
                if box.overlaps(other):
                    box = Slot(box.x, other.bottom + gap_y, box.cx, box.cy)
                    moved = True
        return box

    # The free positions of the PY's last row, left to right.
    if bands and len(columns) > 1:
        last = bands[-1]
        top = min(s.y for s in last)
        for x in columns:
            if len(cells) == count:
                break
            if any(s.x < x + cell_w and x < s.right for s in last):
                continue
            box = clear(Slot(x, top, cell_w, cell_h))
            cells.append(box)
            taken.append(box)

    # Then new rows, each starting below everything already in the grid.
    while len(cells) < count:
        top = max([b.bottom for b in taken] + [500_000]) + gap_y
        for x in columns:
            if len(cells) == count:
                break
            box = clear(Slot(x, top, cell_w, cell_h))
            cells.append(box)
            taken.append(box)
    return cells


def _overlap(a: Slot, b: Slot) -> float:
    from agent.mirror.inventory import _overlap_ratio

    return _overlap_ratio(a, b)


def _fresh_pic(rid: str, shape_id: int) -> str:
    return (f'<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/>'
            f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{shape_id}" name="Picture {shape_id}"/>'
            f'<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip xmlns:r="{R_NS}" r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:absoluteAnchor>')
