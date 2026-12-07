"""Reading workbooks robustly: real .xlsx, .xlsx mis-named as .xls, or legacy .xls."""
from __future__ import annotations

import io
import re
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

_NUM = re.compile(r"-?\d+(?:\.\d+)?")
_MISSING = {"", "-", "na", "n/a", "nan", "none", "null", "nil"}


class InputError(Exception):
    """Raised for problems the user must fix in the input files."""


def load_workbook(path: Path) -> tuple[Workbook, str]:
    """Open a workbook regardless of extension. Returns (workbook, real_format)."""
    data = Path(path).read_bytes()
    if data[:2] == b"PK":                                   # OOXML zip
        return openpyxl.load_workbook(io.BytesIO(data)), "xlsx"
    if data[:8] == bytes.fromhex("D0CF11E0A1B11AE1"):      # legacy BIFF .xls
        try:
            import xlrd
        except ImportError as exc:  # pragma: no cover
            raise InputError("Legacy .xls needs `pip install xlrd`") from exc
        book = xlrd.open_workbook(file_contents=data)
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for sh in book.sheets():
            ws = wb.create_sheet(sh.name)
            for r in range(sh.nrows):
                ws.append(sh.row_values(r))
        return wb, "xls"
    raise InputError(f"{path.name}: not an Excel workbook")


def norm_header(text: object) -> str:
    return re.sub(r"[^a-z0-9]", "", str(text or "").lower())


def find_header(ws: Worksheet, aliases: dict[str, list[str]],
                required: list[str], scan_rows: int = 15) -> tuple[int, dict[str, int]]:
    """Locate the header row and map logical field -> 1-based column index."""
    wanted = {f: {norm_header(a) for a in al} for f, al in aliases.items()}
    best_row, best_map = None, {}
    for r in range(1, min(scan_rows, ws.max_row) + 1):
        cols: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            h = norm_header(ws.cell(r, c).value)
            if not h:
                continue
            for field, names in wanted.items():
                if field not in cols and h in names:
                    cols[field] = c
                    break
        if len(cols) > len(best_map):
            best_row, best_map = r, cols
    missing = [f for f in required if f not in best_map]
    if best_row is None or missing:
        raise InputError(f"Sheet '{ws.title}': could not find column(s) {missing}. "
                         f"Add the header name to config.yaml aliases.")
    return best_row, best_map


def pick_sheet(wb: Workbook, aliases: dict, required: list[str]) -> tuple[Worksheet, int, dict]:
    errors = []
    for ws in wb.worksheets:
        try:
            row, cols = find_header(ws, aliases, required)
            return ws, row, cols
        except InputError as e:
            errors.append(str(e))
    raise InputError("; ".join(errors))


def to_number(value: object) -> Optional[float]:
    """Parse numbers written as 55, '55', '₹ 1,200', ' 55.0 '. Formulas -> None."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    if s.lower() in _MISSING or s.startswith("="):
        return None
    m = _NUM.search(s.replace(",", ""))
    return float(m.group()) if m else None


def tidy(n: Optional[float]):
    """Write integers back as int so Excel shows 55 rather than 55.0."""
    if n is None:
        return None
    return int(n) if float(n).is_integer() else round(n, 2)
