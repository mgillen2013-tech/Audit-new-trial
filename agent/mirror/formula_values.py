"""What IA's formulas calculate to with this year's data, worked out in code.

The workpaper keeps IA's recalculations as live formulas and asks Excel to
recalculate them on open -- so while the workpaper is being written, nobody
knows their results. A real run wrote "Cost to Complete % per the MA was not
compared to the Cost at Completion report" beside a row whose formulas
compared 71.6% to 71.0%: the editor never saw the 71.0%, which only Excel
calculated.

Here the workbook as it stands is calculated (pycel: Excel's formulas in
Python, evaluated only for the cells asked about and what they read), so
the editors write from the same figures the reviewer will see, the checks
see #DIV/0! and zeros as they are, and the results are stored in the file.
A function the calculator does not know is "unknown", never a guess.
"""

from __future__ import annotations

import logging
import os
import re
import tempfile
from dataclasses import dataclass
from typing import Any

from agent.ooxml import ooxml_utils as ox

ERRORS = ("#DIV/0!", "#REF!", "#N/A", "#VALUE!", "#NAME?", "#NUM!", "#NULL!")


@dataclass
class Result:
    value: Any          # the number, text or bool; the error text for an error; None if unknown
    kind: str           # "ok" | "error" | "unknown"
    shown: str          # as the cell displays it, given its number format
    why: str = ""       # for "unknown": what stopped it


def display(value: Any, number_format: str = "General") -> str:
    """The value as Excel would show it in a cell of that format."""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        fmt = number_format or "General"
        if "%" in fmt:
            dec = len(m.group(1)) if (m := re.search(r"0\.(0+)%", fmt)) else 0
            return f"{value * 100:.{dec}f}%"
        dec = len(m.group(1)) if (m := re.search(r"0\.(0+)", fmt)) else None
        if dec is None:
            return f"{value:,.0f}" if "," in fmt else f"{round(value, 6):g}"
        return f"{value:,.{dec}f}" if "," in fmt else f"{value:.{dec}f}"
    return "" if value is None else str(value)


class FormulaValues:
    """Results of the workbook's formulas as it stands in `work_dir`.

    Call touch() after writing cells: the next result() re-reads the
    workbook. Reading is lazy -- nothing is calculated until asked for.
    """

    def __init__(self, work_dir: str):
        self.work = work_dir
        self._xl = None
        self._dirty = True
        self._dir = tempfile.mkdtemp(prefix="formula_values_")
        self._cache: dict[tuple[str, str], Result] = {}
        self.failed = ""
        for name in ("pycel", "pycel.excelformula", "pycel.excelcompiler", "pycel.excelutil"):
            logging.getLogger(name).setLevel(logging.CRITICAL)

    def touch(self) -> None:
        self._dirty = True

    def _load(self) -> bool:
        if not self._dirty and (self._xl is not None or self.failed):
            return self._xl is not None
        self._cache.clear()
        self._xl, self.failed = None, ""
        try:
            from pycel import ExcelCompiler

            path = os.path.join(self._dir, "now.xlsx")
            ox.repackage(self.work, path)
            self._xl = ExcelCompiler(filename=path, cycles=False)
        except Exception as exc:  # noqa: BLE001 -- no results is reported, never a crash
            self.failed = f"{type(exc).__name__}: {exc}"[:200]
        self._dirty = False
        return self._xl is not None

    def result(self, tab: str, ref: str) -> Result:
        if not self._load():
            return Result(None, "unknown", "?", self.failed or "the workbook could not be calculated")
        key = (tab, ref)
        if key in self._cache:
            return self._cache[key]
        fmt = "General"
        try:
            fmt = self._xl.excel.workbook[tab][ref].number_format or "General"
        except Exception:  # noqa: BLE001
            pass
        try:
            value = self._xl.evaluate("'" + tab.replace("'", "''") + "'!" + ref)
            if isinstance(value, str) and value in ERRORS:
                out = Result(value, "error", value)
            else:
                out = Result(value, "ok", display(value, fmt))
        except Exception as exc:  # noqa: BLE001 -- an unknown function, a circular reference...
            text = str(exc)
            m = re.search(r"Function (\w+) is not implemented", text)
            why = f"Excel function {m.group(1)} is not one the agent can calculate" if m else \
                f"it could not be calculated ({type(exc).__name__})"
            out = Result(None, "unknown", "?", why)
        self._cache[key] = out
        return out


def store_results(sheet_path: str, results: dict[str, Result]) -> None:
    """Write calculated results into the formula cells as their cached values
    (Excel still recalculates on open), so whatever reads the file before
    Excel does -- the checks, a preview -- sees this year's figures."""
    if not results:
        return
    with open(sheet_path, encoding="utf-8") as fh:
        xml = fh.read()

    def fix(m: re.Match) -> str:
        ref = m.group(2)
        r = results.get(ref)
        if r is None or r.kind == "unknown":
            return m.group(0)
        attrs = re.sub(r'\st="[^"]*"', "", m.group(1))
        body = re.sub(r"<v>.*?</v>|<v\s*/>", "", m.group(3), flags=re.S)
        v = r.value
        if r.kind == "error":
            attrs, val = attrs + ' t="e"', v
        elif isinstance(v, bool):
            attrs, val = attrs + ' t="b"', str(int(v))
        elif isinstance(v, (int, float)):
            val = repr(float(v)) if isinstance(v, float) else str(v)
        elif v is None or v == "":
            return f"<c{attrs}>{body}</c>"
        else:
            attrs, val = attrs + ' t="str"', _esc(str(v))
        return f"<c{attrs}>{body}<v>{val}</v></c>"

    xml = re.sub(r'<c(\b[^>/]*?\br="([A-Z]+\d+)"[^>/]*)>((?:(?!</c>).)*?<f\b(?:(?!</c>).)*?)</c>', fix, xml, flags=re.S)
    with open(sheet_path, "w", encoding="utf-8") as fh:
        fh.write(xml)


def _esc(s: str) -> str:
    from xml.sax.saxutils import escape

    return escape(s)


__all__ = ["ERRORS", "FormulaValues", "Result", "display", "store_results"]
