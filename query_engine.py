"""Filter a table by column name, then aggregate (SUMIF-style)."""

from __future__ import annotations

from typing import Any


class QueryError(Exception):
    pass

OPS = ("eq", "ne", "contains", "empty", "not_empty", "gt", "gte", "lt", "lte")
AGG_FNS = ("sum", "count", "count_nonempty", "average", "min", "max")


def _norm(value: Any) -> str:
    return str(value or "").strip()


def _header_map(names: list[Any]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for index, raw in enumerate(names):
        key = _norm(raw)
        if not key:
            continue
        low = key.lower()
        if low in mapping:
            raise QueryError(f"Duplicate column header {key!r}. Rename one of the columns.")
        mapping[low] = index
    if not mapping:
        raise QueryError("No column headers found on that sheet / header row.")
    return mapping


def _col_index(headers: dict[str, int], name: str) -> int:
    key = _norm(name)
    if not key:
        raise QueryError("A filter or aggregate is missing a column name.")
    if key.lower() not in headers:
        available = ", ".join(sorted({k for k in headers}))
        raise QueryError(f"Column {name!r} not found. Headers: {available}")
    return headers[key.lower()]


def _as_number(value: Any) -> float | None:
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("$", "").replace("%", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _compare(cell: Any, op: str, expected: str) -> bool:
    if op == "empty":
        return cell is None or str(cell).strip() == ""
    if op == "not_empty":
        return not (cell is None or str(cell).strip() == "")

    left_num = _as_number(cell)
    right_num = _as_number(expected)
    numeric = left_num is not None and right_num is not None
    left_text = _norm(cell).lower()
    right_text = _norm(expected).lower()

    if op == "eq":
        return left_num == right_num if numeric else left_text == right_text
    if op == "ne":
        return left_num != right_num if numeric else left_text != right_text
    if op == "contains":
        return right_text in left_text
    if op == "gt":
        return numeric and left_num > right_num
    if op == "gte":
        return numeric and left_num >= right_num
    if op == "lt":
        return numeric and left_num < right_num
    if op == "lte":
        return numeric and left_num <= right_num
    raise QueryError(f"Unknown filter operator {op!r}.")


def _load_table(ws, header_row: int) -> tuple[dict[str, int], list[list[Any]]]:
    rows = list(ws.iter_rows(values_only=True))
    if header_row < 1 or header_row > len(rows):
        raise QueryError(f"Header row {header_row} is outside the sheet.")
    headers = _header_map(list(rows[header_row - 1]))
    data = [list(row) for row in rows[header_row:] if any(cell not in (None, "") for cell in row)]
    return headers, data


def run_query(ws, spec: dict[str, Any]) -> tuple[float, int]:
    """Return (aggregate value, matched row count)."""
    header_row = int(spec.get("header_row") or 1)
    filters = spec.get("filters") or []
    aggregate = spec.get("aggregate") or {}
    fn = (aggregate.get("fn") or "sum").lower()
    column = aggregate.get("column") or ""
    if fn not in AGG_FNS:
        raise QueryError(f"Unknown aggregate {fn!r}. Use: {', '.join(AGG_FNS)}")

    headers, data = _load_table(ws, header_row)

    matched: list[list[Any]] = []
    for row in data:
        ok = True
        for rule in filters:
            col = rule.get("column") or ""
            op = (rule.get("op") or "eq").lower()
            if op not in OPS:
                raise QueryError(f"Unknown filter operator {op!r}.")
            value = rule.get("value", "")
            idx = _col_index(headers, col)
            cell = row[idx] if idx < len(row) else None
            if not _compare(cell, op, str(value)):
                ok = False
                break
        if ok:
            matched.append(row)

    if fn == "count":
        return float(len(matched)), len(matched)

    idx = _col_index(headers, column)
    numbers: list[float] = []
    nonempty = 0
    for row in matched:
        cell = row[idx] if idx < len(row) else None
        if cell not in (None, ""):
            nonempty += 1
        num = _as_number(cell)
        if num is not None:
            numbers.append(num)

    if fn == "count_nonempty":
        return float(nonempty), len(matched)
    if not numbers:
        return 0.0, len(matched)
    if fn == "sum":
        return float(sum(numbers)), len(matched)
    if fn == "average":
        return float(sum(numbers) / len(numbers)), len(matched)
    if fn == "min":
        return float(min(numbers)), len(matched)
    if fn == "max":
        return float(max(numbers)), len(matched)
    raise QueryError(f"Unknown aggregate {fn!r}.")
