"""Excel support -> real cells in the workpaper.

Support the testing agent read from a workbook is copied into the CY
workpaper as a tab of its own: every cell's value (as the workbook last
calculated it), its number format, font, fill, border and alignment, the
column widths, row heights and merged cells. A reviewer gets the data in
Excel form, not a picture of it. The rows the agent relied on are lightly
highlighted where they carry no fill of their own.

A screenshot pasted inside a support workbook is a picture by nature; it
is taken out as an image file and shown like any other picture support.

All writing is raw OOXML into the unzipped package (openpyxl only READS
the support file), like every other change to the workpaper: openpyxl
cannot write the PY without dropping its drawings.
"""

from __future__ import annotations

import datetime as dt
import os
import re
from io import BytesIO
from pathlib import Path
from xml.sax.saxutils import escape

from agent.ooxml import ooxml_utils as ox

EXCEL_SUFFIXES = (".xlsx", ".xlsm")
EXHIBIT_DIR = "_exhibits"
HIGHLIGHT = "FFFFF2CC"   # a light yellow: "the agent relied on this row"
_MAX_ROWS, _MAX_COLS = 5000, 100
_LOC_RE = re.compile(r"^(?P<sheet>.+?)!(?:image(?P<img>\d+)|(?P<a>[A-Z]+\d+)(?::(?P<b>[A-Z]+\d+))?)$")


def parse_location(location: str, file_name: str = "") -> tuple[str, int | None, tuple[int, int] | None] | None:
    """'Sheet1!B3:D9' -> ('Sheet1', None, (3, 9)); 'Sheet1!image2' ->
    ('Sheet1', 2, None); anything unreadable -> None. A leading file name
    ('Recon.xlsx!Sheet1!B3') is ignored."""
    loc = (location or "").strip()
    if file_name and loc.lower().startswith(file_name.lower() + "!"):
        loc = loc.split("!", 1)[1]
    m = _LOC_RE.match(loc)
    if not m:
        return None
    if m.group("img"):
        return m.group("sheet"), int(m.group("img")), None
    rows = [int(re.sub(r"[A-Z]+", "", m.group(k))) for k in ("a", "b") if m.group(k)]
    return m.group("sheet"), None, (min(rows), max(rows))


def _clean(text: str) -> str:
    return re.sub(r'[\\/:*?"<>|\r\n]+', "_", text).strip()


def save_pasted_picture(path: Path, sheet: str, index: int, out_dir: Path) -> str | None:
    """A screenshot pasted on a support worksheet, as an image file in the
    support folder. Returns its name relative to the folder, or None."""
    import openpyxl
    from PIL import Image

    wb = openpyxl.load_workbook(path)
    if sheet not in wb.sheetnames:
        return None
    images = getattr(wb[sheet], "_images", [])
    if not 1 <= index <= len(images):
        return None
    (out_dir / EXHIBIT_DIR).mkdir(parents=True, exist_ok=True)
    name = f"{EXHIBIT_DIR}/{_clean(path.stem)} - {_clean(sheet)} - picture {index}.png"
    Image.open(BytesIO(images[index - 1]._data())).convert("RGB").save(out_dir / name)
    return name


def tab_name(wanted: str, taken: set[str]) -> str:
    """A valid, unused Excel tab name: no []:*?/\\, at most 31 characters,
    unique ignoring case."""
    base = re.sub(r"[\[\]:*?/\\]", "_", wanted).strip("'") or "CY support"
    name, n = base[:31], 2
    while name.lower() in taken:
        suffix = f" ({n})"
        name, n = base[:31 - len(suffix)] + suffix, n + 1
    taken.add(name.lower())
    return name


# ── styles ──────────────────────────────────────────────────────────────


class _StyleBook:
    """Cell formats appended to the workpaper's styles.xml. Existing
    entries are never touched or renumbered -- every PY tab addresses its
    formats by position."""

    def __init__(self, work_dir: str):
        self.path = os.path.join(work_dir, "xl", "styles.xml")
        with open(self.path, encoding="utf-8") as fh:
            self.xml = fh.read()
        self.counts = {t: int(m.group(1)) if (m := re.search(rf'<{t}\b[^>]*\bcount="(\d+)"', self.xml)) else 0
                       for t in ("fonts", "fills", "borders", "cellXfs")}
        ids = [int(i) for i in re.findall(r'<numFmt\b[^>]*numFmtId="(\d+)"', self.xml)]
        self.next_fmt = max([163] + ids) + 1
        self.new = {"fonts": [], "fills": [], "borders": [], "cellXfs": [], "numFmts": []}
        self.memo: dict[tuple, int] = {}
        self.part_memo: dict[tuple, int] = {}

    def _part(self, kind: str, xml: str) -> int:
        key = (kind, xml)
        if key not in self.part_memo:
            self.part_memo[key] = self.counts[kind] + len(self.new[kind])
            self.new[kind].append(xml)
        return self.part_memo[key]

    def _fmt(self, code: str) -> int:
        from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE

        if not code or code == "General":
            return 0
        if code in BUILTIN_FORMATS_REVERSE:
            return BUILTIN_FORMATS_REVERSE[code]
        key = ("numFmts", code)
        if key not in self.part_memo:
            self.part_memo[key] = self.next_fmt
            self.new["numFmts"].append(f'<numFmt numFmtId="{self.next_fmt}" formatCode="{escape(code, {chr(34): "&quot;"})}"/>')
            self.next_fmt += 1
        return self.part_memo[key]

    def xf(self, cell, highlight: bool) -> int:
        font, fill, border, align = cell.font, cell.fill, cell.border, cell.alignment
        rgb = lambda c: c.rgb if c is not None and isinstance(getattr(c, "rgb", None), str) and len(c.rgb) == 8 else None  # noqa: E731
        fill_rgb = rgb(fill.fgColor) if getattr(fill, "fill_type", None) == "solid" else None
        if fill_rgb is None and highlight:
            fill_rgb = HIGHLIGHT
        sides = [(s, getattr(getattr(border, s, None), "style", None)) for s in ("left", "right", "top", "bottom")]
        key = (font.b, font.i, font.u, font.sz, rgb(font.color), font.name, fill_rgb, tuple(sides),
               cell.number_format, align.horizontal, align.vertical, align.wrap_text)
        if key in self.memo:
            return self.memo[key]
        color = f'<color rgb="{rgb(font.color)}"/>' if rgb(font.color) else ""
        font_id = self._part("fonts", "<font>" + ("<b/>" if font.b else "") + ("<i/>" if font.i else "")
                             + ("<u/>" if font.u else "") + f'<sz val="{font.sz or 11}"/>{color}'
                             + f'<name val="{escape(font.name or "Calibri")}"/></font>')
        fill_id = self._part("fills", f'<fill><patternFill patternType="solid"><fgColor rgb="{fill_rgb}"/>'
                                      f'<bgColor indexed="64"/></patternFill></fill>') if fill_rgb else 0
        border_id = (self._part("borders", "<border>" + "".join(
            f'<{s} style="{st}"/>' if st else f"<{s}/>" for s, st in sides) + "<diagonal/></border>")
            if any(st for _s, st in sides) else 0)
        attrs = "".join(f' {k}="{v}"' for k, v in (("horizontal", align.horizontal), ("vertical", align.vertical))
                        if v) + (' wrapText="1"' if align.wrap_text else "")
        self.memo[key] = self._part("cellXfs",
            f'<xf numFmtId="{self._fmt(cell.number_format)}" fontId="{font_id}" fillId="{fill_id}" '
            f'borderId="{border_id}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" '
            f'applyBorder="1" applyAlignment="1">' + (f"<alignment{attrs}/>" if attrs else "") + "</xf>")
        return self.memo[key]

    def write(self) -> None:
        xml = self.xml
        # An empty list may be written in short form (<numFmts count="1" />):
        # open it up so there is a closing tag to add before.
        for kind in ("numFmts", "fonts", "fills", "borders", "cellXfs"):
            xml = re.sub(rf"<{kind}\b([^>]*?)\s*/>", rf"<{kind}\1></{kind}>", xml)
        for kind in ("fonts", "fills", "borders", "cellXfs"):
            if not self.new[kind]:
                continue
            xml = xml.replace(f"</{kind}>", "".join(self.new[kind]) + f"</{kind}>", 1)
            xml = re.sub(rf'(<{kind}\b[^>]*\bcount=")\d+(")', rf"\g<1>{self.counts[kind] + len(self.new[kind])}\2",
                         xml, count=1)
        if self.new["numFmts"]:
            if "<numFmts" in xml:
                n = int(re.search(r'<numFmts\b[^>]*\bcount="(\d+)"', xml).group(1))
                xml = xml.replace("</numFmts>", "".join(self.new["numFmts"]) + "</numFmts>", 1)
                xml = re.sub(r'(<numFmts\b[^>]*\bcount=")\d+(")', rf"\g<1>{n + len(self.new['numFmts'])}\2", xml, count=1)
            else:
                block = f'<numFmts count="{len(self.new["numFmts"])}">' + "".join(self.new["numFmts"]) + "</numFmts>"
                xml = re.sub(r"(<styleSheet\b[^>]*>)", rf"\1{block}", xml, count=1)
        with open(self.path, "w", encoding="utf-8") as fh:
            fh.write(xml)


# ── the tab ─────────────────────────────────────────────────────────────


def _formula_xml(ref: str, formula: str, cached, style: int) -> str:
    """A live formula with the value Excel last calculated for it."""
    f = f"<f>{escape(formula.lstrip('='))}</f>"
    if isinstance(cached, bool):
        return f'<c r="{ref}" s="{style}" t="b">{f}<v>{int(cached)}</v></c>'
    if isinstance(cached, (int, float)):
        return f'<c r="{ref}" s="{style}">{f}<v>{cached}</v></c>'
    if isinstance(cached, (dt.datetime, dt.date)):
        moment = cached if isinstance(cached, dt.datetime) else dt.datetime.combine(cached, dt.time())
        serial = (moment.replace(tzinfo=None) - dt.datetime(1899, 12, 30)).total_seconds() / 86400
        return f'<c r="{ref}" s="{style}">{f}<v>{serial:g}</v></c>'
    if isinstance(cached, str) and cached:
        kind = "e" if cached.startswith("#") else "str"
        return f'<c r="{ref}" s="{style}" t="{kind}">{f}<v>{escape(cached)}</v></c>'
    return f'<c r="{ref}" s="{style}">{f}</c>'


def _value_xml(ref: str, value, style: int, sst: ox.SharedStrings) -> str:
    if value is None:
        return f'<c r="{ref}" s="{style}"/>'
    if isinstance(value, bool):
        return f'<c r="{ref}" s="{style}" t="b"><v>{int(value)}</v></c>'
    if isinstance(value, (dt.datetime, dt.date)):
        start = dt.datetime(1899, 12, 30)
        moment = value if isinstance(value, dt.datetime) else dt.datetime.combine(value, dt.time())
        return f'<c r="{ref}" s="{style}"><v>{(moment.replace(tzinfo=None) - start).total_seconds() / 86400:g}</v></c>'
    if isinstance(value, dt.time):
        return f'<c r="{ref}" s="{style}"><v>{(value.hour * 3600 + value.minute * 60 + value.second) / 86400:g}</v></c>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}" s="{style}"><v>{value}</v></c>'
    return f'<c r="{ref}" s="{style}" t="s"><v>{sst.get_or_add(str(value))}</v></c>'


_BOOKS: dict[tuple[str, bool], object] = {}


def load_book(path: Path, formulas: bool = False):
    """Each support workbook is read once per run, however many of its
    sheets are copied (a branch close workbook can have sixty): once for
    the values Excel last calculated, once for the formulas."""
    import openpyxl

    key = (str(path), formulas)
    if key not in _BOOKS:
        _BOOKS[key] = openpyxl.load_workbook(path, data_only=not formulas)
    return _BOOKS[key]


_LOCAL_REF = re.compile(r"[A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?|[A-Z]{1,3}:[A-Z]{1,3}|\d+:\d+")


def translate_formula(formula: str, sheet_map: dict[str, str]) -> str | None:
    """The formula with every sheet it refers to renamed to the tab that
    sheet became in the workpaper, or None when it cannot stay live: it
    refers to another workbook, a sheet that was not brought in, a range
    across several sheets, or a named range."""
    from openpyxl.formula.tokenizer import Token, Tokenizer

    try:
        tokens = Tokenizer(formula).items
    except Exception:  # noqa: BLE001
        return None
    out = []
    for t in tokens:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            v = t.value
            if "[" in v:
                return None
            if "!" in v:
                sheet, ref = v.rsplit("!", 1)
                name = sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet
                if name not in sheet_map:
                    return None
                out.append("'" + sheet_map[name].replace("'", "''") + "'!" + ref)
                continue
            if not _LOCAL_REF.fullmatch(v.replace("$", "")):
                return None
        out.append(t.value)
    return "=" + "".join(out)


def forget_books() -> None:
    _BOOKS.clear()


def sheet_body(work_dir: str, sst: ox.SharedStrings, ws, highlight_rows: set[int], fws=None,
               sheet_map: dict[str, str] | None = None) -> tuple[dict[str, str], list[str]]:
    """The sheet's cells as OOXML parts: {"dimension", "cols", "sheetData",
    "mergeCells"} (cols/mergeCells may be ""), plus notes. The formats it
    uses are appended to the workpaper's styles.xml.

    fws is the same sheet read with its formulas: a formula stays live when
    every sheet it refers to came into the workpaper too (sheet_map: CY
    sheet name -> tab name), and becomes its last value otherwise."""
    notes: list[str] = []
    as_values = 0
    max_row, max_col = min(ws.max_row, _MAX_ROWS), min(ws.max_column, _MAX_COLS)
    if ws.max_row > _MAX_ROWS or ws.max_column > _MAX_COLS:
        notes.append(f"sheet {ws.title!r} is larger than {_MAX_ROWS} rows x {_MAX_COLS} columns; "
                     "only that much was copied")
    styles = _StyleBook(work_dir)
    rows = []
    sheet_map = {ws.title: ws.title, **(sheet_map or {})}
    for r in range(1, max_row + 1):
        cells = []
        for c in range(1, max_col + 1):
            ref, cell = f"{ox.col_index_to_letter(c)}{r}", ws.cell(r, c)
            style = styles.xf(cell, r in highlight_rows)
            raw = fws.cell(r, c).value if fws is not None else None
            if isinstance(raw, str) and raw.startswith("="):
                live = translate_formula(raw, sheet_map)
                if live is not None:
                    cells.append(_formula_xml(ref, live, cell.value, style))
                    continue
                as_values += 1
            cells.append(_value_xml(ref, cell.value, style, sst))
        dim = ws.row_dimensions.get(r) if hasattr(ws.row_dimensions, "get") else None
        height = f' ht="{dim.height}" customHeight="1"' if dim is not None and dim.height else ""
        rows.append(f'<row r="{r}"{height}>' + "".join(cells) + "</row>")
    styles.write()

    cols = []
    for letter, dim in ws.column_dimensions.items():
        if not dim.width and not dim.hidden:
            continue
        lo, hi = (dim.min or ox.col_letter_to_index(letter)), (dim.max or ox.col_letter_to_index(letter))
        if lo > max_col:
            continue
        cols.append(f'<col min="{lo}" max="{min(hi, max_col)}" width="{dim.width or 9.14}" customWidth="1"'
                    + (' hidden="1"' if dim.hidden else "") + "/>")
    cols.sort(key=lambda c: int(re.search(r'min="(\d+)"', c).group(1)))
    merges = [str(m) for m in ws.merged_cells.ranges]
    last = f"{ox.col_index_to_letter(max(max_col, 1))}{max(max_row, 1)}"
    if as_values:
        notes.append(f"sheet {ws.title!r}: {as_values} formula(s) refer to another workbook, a sheet not brought "
                     "in, or a named range, and were copied as their values")
    return {
        "dimension": f'<dimension ref="A1:{last}"/>',
        "cols": "<cols>" + "".join(cols) + "</cols>" if cols else "",
        "sheetData": f"<sheetData>{''.join(rows)}</sheetData>",
        "mergeCells": (f'<mergeCells count="{len(merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in merges)
                       + "</mergeCells>") if merges else "",
    }, notes


def _sheet(src: Path, sheet: str, formulas: bool = False):
    wb = load_book(src, formulas)
    return wb[sheet] if sheet in wb.sheetnames else wb.worksheets[0]


def copy_sheet(work_dir: str, sst: ox.SharedStrings, src: Path, sheet: str, name: str,
               after_tab: str | None, highlight_rows: set[int],
               sheet_map: dict[str, str] | None = None) -> tuple[str, list[str]]:
    """Copy one support sheet into the workpaper as a new tab placed after
    `after_tab`. Returns (the tab's name, notes)."""
    body, notes = sheet_body(work_dir, sst, _sheet(src, sheet), highlight_rows,
                             _sheet(src, sheet, formulas=True), sheet_map)
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           + body["dimension"] + '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
           '<sheetFormatPr defaultRowHeight="15"/>' + body["cols"] + body["sheetData"] + body["mergeCells"]
           + '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')
    return ox.add_sheet(work_dir, xml, name, after=after_tab), [f"{src.name}: {n}" for n in notes]


# Elements of a worksheet that describe its CELLS. When a tab's cells are
# replaced with this year's, every one of these described last year's cells
# and goes; everything else (tab colour, views, page setup, the drawing with
# IA's notes and tickmarks) stays.
_CELL_BOUND = ("dimension", "cols", "sheetData", "mergeCells", "conditionalFormatting", "dataValidations",
               "hyperlinks", "autoFilter", "sortState", "tableParts", "legacyDrawing", "phoneticPr")
_AFTER_MERGES = ("phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
                 "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties",
                 "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
                 "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst")


def replace_cells(work_dir: str, sheet_num: int, sst: ox.SharedStrings, src: Path | None, sheet: str,
                  highlight_rows: set[int], sheet_map: dict[str, str] | None = None) -> list[str]:
    """Replace a PY tab's cells with a CY support sheet's, keeping the tab
    itself: its name, position, colour, page setup and its drawing (IA's
    notes, tickmarks and pictures, which are then edited like any tab).
    With no src the tab is emptied: its name and place stay, so formulas
    and links pointing at it keep working until this year's version is in."""
    path = os.path.join(work_dir, "xl", "worksheets", f"sheet{sheet_num}.xml")
    with open(path, encoding="utf-8") as fh:
        xml = fh.read()
    notes: list[str] = []
    if src is None:
        body = {"dimension": '<dimension ref="A1"/>', "cols": "", "sheetData": "<sheetData/>", "mergeCells": ""}
    else:
        body, more = sheet_body(work_dir, sst, _sheet(src, sheet), highlight_rows,
                                _sheet(src, sheet, formulas=True), sheet_map)
        notes += more
    # Mark where the cells sit, then remove everything that described them.
    xml = re.sub(r"<sheetData\b[^>]*/>|<sheetData\b[^>]*>.*?</sheetData>", "\x00CELLS\x00", xml, count=1, flags=re.S)
    for tag in _CELL_BOUND:
        if tag == "sheetData":
            continue
        xml = re.sub(rf"<{tag}\b[^>]*/>|<{tag}\b[^>]*>.*?</{tag}>", "", xml, flags=re.S)
    if "<legacyDrawing" not in xml and re.search(r'Type="[^"]*/comments"', _rels(work_dir, sheet_num)):
        notes.append("last year's cell comments on this tab were removed")
    _drop_rels(work_dir, sheet_num, ("/comments", "/vmlDrawing", "/table"))
    # x14 extensions hold more rules about last year's cells.
    xml = re.sub(r"<extLst>(?:(?!<extLst>).)*?</extLst>(\s*</worksheet>)", r"\1", xml, flags=re.S)
    xml = xml.replace("\x00CELLS\x00", body["cols"] + body["sheetData"], 1)
    xml = re.sub(r"(<sheetPr\b[^>]*/>|<sheetPr\b[^>]*>.*?</sheetPr>)", r"\1" + body["dimension"], xml, count=1, flags=re.S) \
        if "<sheetPr" in xml else re.sub(r"(<worksheet\b[^>]*>)", r"\1" + body["dimension"], xml, count=1)
    if body["mergeCells"]:
        following = re.search(r"<(?:%s)\b" % "|".join(_AFTER_MERGES), xml)
        at = following.start() if following else xml.rindex("</worksheet>")
        xml = xml[:at] + body["mergeCells"] + xml[at:]
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(xml)
    return notes


def _rels(work_dir: str, sheet_num: int) -> str:
    path = os.path.join(work_dir, "xl", "worksheets", "_rels", f"sheet{sheet_num}.xml.rels")
    if not os.path.exists(path):
        return ""
    with open(path, encoding="utf-8") as fh:
        return fh.read()


def _drop_rels(work_dir: str, sheet_num: int, kinds: tuple[str, ...]) -> None:
    """Remove the tab's relationships of these kinds, and the parts they
    pointed at with their content-type entries."""
    path = os.path.join(work_dir, "xl", "worksheets", "_rels", f"sheet{sheet_num}.xml.rels")
    rels = _rels(work_dir, sheet_num)
    if not rels:
        return
    ct_path = os.path.join(work_dir, "[Content_Types].xml")
    with open(ct_path, encoding="utf-8") as fh:
        ct = fh.read()
    for m in list(re.finditer(r"<Relationship\b[^>]*/>", rels)):
        rel = m.group(0)
        kind = re.search(r'Type="([^"]*)"', rel)
        if not kind or not kind.group(1).endswith(kinds):
            continue
        target = re.search(r'Target="([^"]*)"', rel).group(1)
        part = ox._part_path(work_dir, os.path.join(work_dir, "xl", "worksheets"), target)
        if os.path.exists(part):
            os.remove(part)
            part_rels = os.path.join(os.path.dirname(part), "_rels", os.path.basename(part) + ".rels")
            if os.path.exists(part_rels):
                os.remove(part_rels)
        name = "/" + os.path.relpath(part, work_dir).replace(os.sep, "/")
        ct = re.sub(rf'<Override\b[^>]*PartName="{re.escape(name)}"[^>]*/>', "", ct)
        rels = rels.replace(rel, "")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(rels)
    with open(ct_path, "w", encoding="utf-8") as fh:
        fh.write(ct)
