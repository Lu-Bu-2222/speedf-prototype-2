"""Calculate formula mappings with the installed Excel, so worksheet functions match Excel."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from openpyxl.utils.datetime import from_excel

_OUTER_FUNC = re.compile(r"^=?\s*(?:[+\-]\s*)*([A-Za-z][A-Za-z0-9.]*)\s*\(")
_DATE_RESULT = {
    "TODAY",
    "NOW",
    "DATE",
    "TIME",
    "DATEVALUE",
    "TIMEVALUE",
    "EDATE",
    "EOMONTH",
    "WORKDAY",
    "WORKDAY.INTL",
}

_EXCEL_ERRORS = {
    "#N/A",
    "#VALUE!",
    "#REF!",
    "#DIV/0!",
    "#NUM!",
    "#NAME?",
    "#NULL!",
    "#GETTING_DATA",
    "#SPILL!",
    "#CALC!",
    "#BUSY!",
    "#CONNECT!",
    "#BLOCKED!",
    "#FIELD!",
    "#UNKNOWN!",
    "#PYTHON!",
}

# pywin32 returns these integers for Excel error values.
_CVERR = {
    -2146826288: "#NULL!",
    -2146826281: "#DIV/0!",
    -2146826273: "#VALUE!",
    -2146826265: "#REF!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
}


class ExcelCalcError(Exception):
    pass


def _is_error_text(text: str) -> bool:
    return text.strip().upper() in _EXCEL_ERRORS


def _error_name(value: Any) -> str | None:
    if isinstance(value, int) and not isinstance(value, bool) and value in _CVERR:
        return _CVERR[value]
    if isinstance(value, tuple):
        for item in value:
            name = _error_name(item)
            if name:
                return name
    return None


def _outer_func(formula: str) -> str:
    match = _OUTER_FUNC.match(formula.strip())
    return match.group(1).upper() if match else ""


def _format_is_date(number_format: str) -> bool:
    token = (number_format or "").lower()
    if not token or "general" in token:
        return False
    return any(mark in token for mark in ("d", "y", "am/pm", "a/p", "h:"))


def _coerce_dates(value: Any, formula: str, number_format: str) -> Any:
    if isinstance(value, tuple):
        return tuple(_coerce_dates(item, formula, number_format) for item in value)
    if _is_datetime(value) or isinstance(value, bool) or not isinstance(value, (int, float)):
        return value
    if _outer_func(formula) not in _DATE_RESULT and not _format_is_date(number_format):
        return value
    try:
        return from_excel(float(value))
    except Exception:
        return value


def _has_decimal(value: Any) -> bool:
    if type(value).__name__ == "Decimal":
        return True
    if isinstance(value, tuple):
        return any(_has_decimal(item) for item in value)
    return False


def _is_datetime(value: Any) -> bool:
    return hasattr(value, "year") and hasattr(value, "hour") and not isinstance(value, (str, bytes, int, float))


def _format_datetime(value: Any) -> str:
    year, month, day = int(value.year), int(value.month), int(value.day)
    hour, minute, second = int(value.hour), int(value.minute), int(value.second)
    clock = f"{hour:02d}:{minute:02d}:{second:02d}"
    if (year, month, day) in {(1899, 12, 30), (1899, 12, 31), (1900, 1, 0)} and (hour or minute or second):
        return clock
    if hour == minute == second == 0:
        return f"{month}/{day}/{year}"
    return f"{month}/{day}/{year} {clock}"


def _unwrap(value: Any) -> Any:
    if hasattr(value, "Value") and not isinstance(value, (str, bytes, tuple)):
        try:
            value = value.Value
        except Exception:
            return value
    while isinstance(value, tuple) and len(value) == 1:
        item = value[0]
        if isinstance(item, tuple) and len(item) == 1:
            value = item[0]
            continue
        if not isinstance(item, tuple):
            value = item
            continue
        break
    return value


def _as_rows(value: Any) -> tuple | None:
    if not isinstance(value, tuple):
        return None
    if value and all(isinstance(item, tuple) for item in value):
        return value
    return (value,)


def present_formula(value: Any, fmt: str, decimals: int) -> tuple[str, Any]:
    from filler import format_value

    value = _unwrap(value)
    rows = _as_rows(value)
    if rows is None:
        text = _present_scalar(value, fmt, decimals, format_value)
        if isinstance(value, bool) or _is_datetime(value) or value is None:
            return text, text
        if isinstance(value, (int, float)):
            return text, float(value)
        return text, value if isinstance(value, str) else text
    lines = []
    for row in rows:
        cells = row if isinstance(row, tuple) else (row,)
        lines.append(", ".join(_present_scalar(_unwrap(item), fmt, decimals, format_value) for item in cells))
    text = ", ".join(lines) if all(len(row) == 1 for row in rows) else " | ".join(lines)
    return text, text


def _present_scalar(value: Any, fmt: str, decimals: int, format_value) -> str:
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if _is_datetime(value):
        return _format_datetime(value)
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        if fmt == "plain" and float(value).is_integer():
            return str(int(value))
        return format_value(value, fmt, decimals)
    if type(value).__name__ == "Decimal":
        return format_value(float(value), fmt, decimals)
    return str(value)


class ExcelFormulaSession:
    """One hidden Excel instance for every formula mapping in a generate or preview."""

    def __init__(self, path: Path) -> None:
        import pythoncom
        import win32com.client

        self._pythoncom = pythoncom
        self._app = None
        self._book = None
        self._closed = False
        pythoncom.CoInitialize()
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            self._app = app
            try:
                app.Visible = False
            except Exception:
                pass
            try:
                app.DisplayAlerts = False
            except Exception:
                pass
            try:
                app.AskToUpdateLinks = False
            except Exception:
                pass
            try:
                app.ScreenUpdating = False
            except Exception:
                pass
            try:
                app.EnableEvents = False
            except Exception:
                pass
            try:
                app.Interactive = False
            except Exception:
                pass
            # 3 = msoAutomationSecurityForceDisable. Worksheet formulas still calculate.
            try:
                app.AutomationSecurity = 3
            except Exception:
                pass
            try:
                app.Calculation = -4105  # xlCalculationAutomatic
            except Exception:
                pass
            book = app.Workbooks.Open(
                str(Path(path).resolve()),
                UpdateLinks=0,
                ReadOnly=True,
                IgnoreReadOnlyRecommended=True,
                Notify=False,
            )
        except Exception as exc:
            self.close()
            raise ExcelCalcError(
                "Microsoft Excel is required to calculate worksheet formulas. "
                f"Excel could not open the workbook ({exc})."
            ) from exc
        self._book = book

    def calculate(self, sheet_spec: Any, expression: str, fmt: str, decimals: int) -> tuple[str, Any]:
        formula = (expression or "").strip()
        if not formula:
            raise ExcelCalcError("Formula is empty.")
        if not formula.startswith("="):
            formula = "=" + formula
        ws = self._worksheet(sheet_spec)
        try:
            raw = self._calculate_on_sheet(ws, formula)
        except ExcelCalcError:
            raise
        except Exception as exc:
            raise ExcelCalcError(f"Could not calculate {formula}: {exc}") from exc
        return present_formula(raw, fmt, decimals)

    def close(self) -> None:
        if self._closed:
            return
        self._closed = True
        book, app = self._book, self._app
        self._book = None
        self._app = None
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            self._pythoncom.CoUninitialize()
        except Exception:
            pass

    def _worksheet(self, sheet_spec: Any):
        book = self._book
        if sheet_spec is None or sheet_spec == "":
            return book.Worksheets(1)
        if isinstance(sheet_spec, int):
            try:
                return book.Worksheets(sheet_spec + 1)
            except Exception as exc:
                raise ExcelCalcError(f"Sheet index {sheet_spec} was not found.") from exc
        name = str(sheet_spec)
        for index in range(1, book.Worksheets.Count + 1):
            ws = book.Worksheets(index)
            if str(ws.Name).lower() == name.lower():
                return ws
        raise ExcelCalcError(f"Sheet {name!r} was not found.")

    def _calculate_on_sheet(self, ws, formula: str) -> Any:
        cell = self._scratch_cell(ws)
        cell.NumberFormat = "General"
        try:
            try:
                cell.Formula2 = formula
            except Exception:
                cell.Formula = formula
            text = str(cell.Text or "").strip()
            if _is_error_text(text):
                if text.upper() == "#SPILL!":
                    raw = self._evaluate(ws, formula)
                    name = _error_name(raw)
                    if name:
                        raise ExcelCalcError(f"{formula} returned {name}")
                    return _coerce_dates(raw, formula, "General")
                raise ExcelCalcError(f"{formula} returned {text}")
            number_format = str(cell.NumberFormat or "General")
            raw = self._read_cell(cell)
            if _has_decimal(raw):
                self._reset_general(cell)
                raw = self._read_cell(cell)
                number_format = "General"
            name = _error_name(raw)
            if name:
                raise ExcelCalcError(f"{formula} returned {name}")
            return _coerce_dates(raw, formula, number_format)
        finally:
            self._clear(cell)

    def _read_cell(self, cell) -> Any:
        try:
            if bool(cell.HasSpill):
                return cell.SpillingToRange.Value
        except Exception:
            pass
        return cell.Value

    @staticmethod
    def _reset_general(cell) -> None:
        try:
            if bool(cell.HasSpill):
                cell.SpillingToRange.NumberFormat = "General"
                return
        except Exception:
            pass
        try:
            cell.NumberFormat = "General"
        except Exception:
            pass

    def _scratch_cell(self, ws):
        used = ws.UsedRange
        col = int(used.Column) + int(used.Columns.Count)
        row = int(used.Row)
        if col > 16384:
            col = 16384
            row = int(used.Row) + int(used.Rows.Count)
        if row > 1048576:
            row = 1048576
        return ws.Cells(row, col)

    def _evaluate(self, ws, formula: str) -> Any:
        value = ws.Evaluate(formula)
        return _unwrap(value)

    @staticmethod
    def _clear(cell) -> None:
        try:
            if bool(cell.HasSpill):
                cell.SpillingToRange.Clear()
                return
        except Exception:
            pass
        try:
            cell.Clear()
        except Exception:
            pass
