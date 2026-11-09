"""Read Excel cells, evaluate mapped expressions, and fill a Word template."""

from __future__ import annotations

import json
import re
import shutil
import zipfile
from dataclasses import dataclass
from functools import partial
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape as xml_escape
from xml.sax.saxutils import unescape as xml_unescape

from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from openpyxl import load_workbook

from excel_calc import ExcelCalcError, ExcelFormulaSession
from query_engine import QueryError, run_query

ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _configure_xml_parsers() -> None:
    """Allow large / messy Office XML that the default parser rejects."""
    huge = {"resolve_entities": False, "huge_tree": True}

    import openpyxl.xml.functions as xf

    xf.safe_parser = etree.XMLParser(**huge)
    xf.fromstring = partial(etree.fromstring, parser=xf.safe_parser)

    def _iterparse(source, *args, **kwargs):
        kwargs.pop("parser", None)
        kwargs["huge_tree"] = True
        kwargs.setdefault("resolve_entities", False)
        return etree.iterparse(source, *args, **kwargs)

    xf.iterparse = _iterparse

    import openpyxl.reader.excel as excel_reader
    import openpyxl.reader.strings as strings_reader
    import openpyxl.reader.workbook as workbook_reader
    import openpyxl.styles.stylesheet as stylesheet
    import openpyxl.worksheet._reader as sheet_reader

    excel_reader.fromstring = xf.fromstring
    workbook_reader.fromstring = xf.fromstring
    stylesheet.fromstring = xf.fromstring
    strings_reader.iterparse = xf.iterparse
    sheet_reader.iterparse = xf.iterparse


_configure_xml_parsers()


def _xml_safe(text: str) -> str:
    return ILLEGAL_XML.sub("", str(text))


def _is_xml_limit_error(exc: BaseException) -> bool:
    msg = str(exc).lower()
    name = type(exc).__name__.lower()
    return (
        "attvalue" in msg
        or "length too long" in msg
        or name in {"xmlsyntaxerror", "parseerror", "expaterror"}
    )

# Sheet2!A1  or  'Cost Sheet'!A1  or  A1
CELL_REF = re.compile(
    r"(?:(?:'([^']+)'|([A-Za-z0-9_][A-Za-z0-9_. ]*))!)?([A-Za-z]+[0-9]+)\b"
)
SAFE_EXPR = re.compile(r"^[\d\.\s\+\-\*/\(\)]+$")
_SUM_CALL = re.compile(r"\bSUM\s*\(([^()]*)\)", re.IGNORECASE)
SETTINGS_PATH = Path(__file__).resolve().parent / "settings.json"


class FillError(Exception):
    pass


@dataclass
class Resolved:
    text: str
    raw: Any
    dest: str | None = None
    warning: str | None = None
    number_format: str | None = None


def load_decimals() -> int:
    try:
        data = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
        value = int(data.get("decimals", 2))
    except Exception:
        value = 2
    return value if value in (0, 1, 2) else 2


def save_decimals(decimals: int) -> None:
    decimals = decimals if decimals in (0, 1, 2) else 2
    SETTINGS_PATH.write_text(json.dumps({"decimals": decimals}, indent=2) + "\n", encoding="utf-8")


def load_mappings(path: Path) -> dict[str, Any]:
    with path.open(encoding="utf-8") as f:
        data = json.load(f)
    if "placeholders" not in data:
        raise FillError("mappings.json is missing a 'placeholders' object.")
    return data


def save_mappings(path: Path, mappings: dict[str, Any]) -> None:
    path.write_text(json.dumps(mappings, indent=2) + "\n", encoding="utf-8")


def _worksheet(wb, sheet_spec: Any):
    if sheet_spec is None or sheet_spec == "":
        return wb.worksheets[0]
    if isinstance(sheet_spec, int):
        try:
            return wb.worksheets[sheet_spec]
        except IndexError as exc:
            raise FillError(
                f"Sheet index {sheet_spec} not found. Available: {', '.join(wb.sheetnames)}"
            ) from exc
    name = str(sheet_spec)
    for existing in wb.sheetnames:
        if existing.lower() == name.lower():
            return wb[existing]
    raise FillError(f"Sheet {name!r} not found. Available: {', '.join(wb.sheetnames)}")


def _split_ref(token: str) -> tuple[str | None, str]:
    match = CELL_REF.fullmatch(token.strip())
    if not match:
        raise FillError(f"Not a valid cell reference: {token}")
    quoted, plain, cell = match.groups()
    sheet = quoted or plain
    return sheet, cell.upper()


def _cell_number(wb, default_sheet: Any, ref: str) -> float:
    sheet_name, cell = _split_ref(ref)
    ws = _worksheet(wb, sheet_name if sheet_name else default_sheet)
    label = f"{ws.title}!{cell}"
    value = ws[cell].value
    if value is None:
        raise FillError(f"Cell {label} is empty.")
    if isinstance(value, str) and value.startswith("="):
        raise FillError(
            f"Cell {label} is a formula ({value}). Open the workbook in Excel, "
            "save it, then try again so cached values are available."
        )
    try:
        return float(value)
    except (TypeError, ValueError) as exc:
        raise FillError(f"Cell {label} is not a number (got {value!r}).") from exc


def _strip_abs(ref: str) -> str:
    return ref.replace("$", "")


def _sum_range(ws, start: str, end: str) -> float:
    from openpyxl.utils import range_boundaries

    min_col, min_row, max_col, max_row = range_boundaries(f"{_strip_abs(start)}:{_strip_abs(end)}")
    total = 0.0
    for row in ws.iter_rows(
        min_row=min_row,
        max_row=max_row,
        min_col=min_col,
        max_col=max_col,
        values_only=True,
    ):
        for value in row:
            if isinstance(value, bool):
                continue
            if isinstance(value, (int, float)):
                total += float(value)
    return total


def _sum_token(wb, default_sheet: Any, token: str) -> float:
    token = token.strip()
    sheet_name = None
    body = token
    if "!" in token:
        sheet_part, body = token.rsplit("!", 1)
        sheet_name = sheet_part.strip().strip("'")
        body = body.strip()
    ws = _worksheet(wb, sheet_name if sheet_name else default_sheet)
    if ":" in body:
        left, right = body.split(":", 1)
        return _sum_range(ws, left.strip(), right.strip())
    ref = body if sheet_name is None else f"{sheet_name}!{body}"
    return _cell_number(wb, default_sheet, _strip_abs(ref))


def _expand_sum(wb, default_sheet: Any, expression: str) -> str:
    while True:
        match = _SUM_CALL.search(expression)
        if not match:
            return expression
        inside = match.group(1)
        if not inside.strip():
            raise FillError("SUM() needs a range or cells, for example SUM(A1:A10).")
        total = 0.0
        for part in inside.split(","):
            part = part.strip()
            if part:
                total += _sum_token(wb, default_sheet, part)
        expression = expression[: match.start()] + repr(float(total)) + expression[match.end() :]


def _eval_expression(wb, default_sheet: Any, expression: str) -> float:
    expression = expression.strip()
    if expression.startswith("="):
        expression = expression[1:].strip()
    expression = _expand_sum(wb, default_sheet, expression)

    def replace_ref(match: re.Match[str]) -> str:
        token = match.group(0)
        return repr(_cell_number(wb, default_sheet, token))

    substituted = CELL_REF.sub(replace_ref, expression)
    if not SAFE_EXPR.match(substituted.replace("e", "").replace("E", "")):
        # Allow scientific notation from repr of floats, then re-check digits/ops.
        compact = re.sub(r"\d+(\.\d+)?([eE][+\-]?\d+)?", "0", substituted)
        if not SAFE_EXPR.match(compact):
            raise FillError(f"Expression is not allowed: {expression}")
    try:
        result = eval(substituted, {"__builtins__": {}}, {})  # noqa: S307
    except ZeroDivisionError as exc:
        raise FillError(f"Division by zero in expression: {expression}") from exc
    except Exception as exc:
        raise FillError(f"Could not evaluate {expression}: {exc}") from exc
    if not isinstance(result, (int, float)):
        raise FillError(f"Expression did not return a number: {expression}")
    return float(result)


def _number_format(kind: str, decimals: int) -> str | None:
    if kind == "currency":
        pattern = '"$"#,##0'
    elif kind == "number":
        pattern = "#,##0"
    else:
        return None
    if decimals:
        return pattern + "." + ("0" * decimals)
    return pattern


def format_value(value: Any, kind: str, decimals: int | None = None) -> str:
    if decimals is None:
        decimals = load_decimals()
    if decimals not in (0, 1, 2):
        decimals = 2
    if kind in {"currency", "number"}:
        try:
            number = float(value)
        except (TypeError, ValueError):
            return str(value)
        if kind == "currency":
            body = f"{abs(number):,.{decimals}f}"
            return f"-${body}" if number < 0 else f"${body}"
        return f"{number:,.{decimals}f}"
    return str(value)


def resolve_placeholders(excel_path: Path, mappings: dict[str, Any]) -> dict[str, str]:
    return {key: item.text for key, item in resolve_all(excel_path, mappings).items()}


def resolve_all(excel_path: Path, mappings: dict[str, Any]) -> dict[str, Resolved]:
    default_sheet = mappings.get("sheet", 0)
    try:
        wb = load_workbook(excel_path, data_only=True, read_only=True, keep_links=False)
    except Exception as exc:
        if _is_xml_limit_error(exc):
            raise FillError(
                "Could not read the Excel file. Its internal XML is too large or damaged. "
                "In Excel use File → Save As a new .xlsx, or copy the needed sheets into a blank workbook."
            ) from exc
        raise FillError(f"Could not open Excel file: {exc}") from exc
    formula_session = None
    formula_start_error: Exception | None = None
    placeholders = mappings.get("placeholders") or {}
    if any(isinstance(spec, dict) and spec.get("type") == "formula" for spec in placeholders.values()):
        try:
            formula_session = ExcelFormulaSession(excel_path)
        except Exception as exc:
            formula_start_error = exc
    try:
        out: dict[str, Resolved] = {}
        decimals = load_decimals()
        for placeholder, spec in mappings["placeholders"].items():
            kind = spec.get("type", "cell")
            fmt = spec.get("format", "plain")
            sheet = spec.get("sheet", default_sheet)
            dest = (spec.get("dest") or "").strip() or None
            warning = None
            number_format = _number_format(fmt, decimals)
            if kind == "cell":
                value = _cell_number(wb, sheet, spec["cell"])
            elif kind == "formula":
                expression = spec.get("expression", "")
                if formula_session is not None:
                    try:
                        text, value = formula_session.calculate(sheet, expression, fmt, decimals)
                    except ExcelCalcError as exc:
                        raise FillError(str(exc)) from exc
                else:
                    try:
                        value = _eval_expression(wb, sheet, expression)
                    except FillError as exc:
                        extra = ""
                        if formula_start_error is not None:
                            extra = f" Microsoft Excel could not calculate it ({formula_start_error})."
                        raise FillError(str(exc) + extra) from exc
                    text = format_value(value, fmt, decimals)
                out[placeholder] = Resolved(
                    text=_xml_safe(text),
                    raw=value,
                    dest=dest,
                    warning=warning,
                    number_format=number_format,
                )
                continue
            elif kind == "text":
                sheet_name, cell = _split_ref(spec["cell"])
                ws = _worksheet(wb, sheet_name if sheet_name else sheet)
                raw = ws[cell].value
                text = "" if raw is None else _xml_safe(str(raw))
                out[placeholder] = Resolved(text=text, raw=raw, dest=dest, number_format=number_format)
                continue
            elif kind == "query":
                try:
                    ws = _worksheet(wb, sheet)
                    value, matched = run_query(ws, spec)
                    if matched == 0:
                        warning = f"{placeholder}: filters matched 0 rows (wrote 0)."
                except QueryError as exc:
                    raise FillError(str(exc)) from exc
            else:
                raise FillError(f"Unknown mapping type {kind!r} for {placeholder}.")
            out[placeholder] = Resolved(
                text=_xml_safe(format_value(value, fmt, decimals)),
                raw=value,
                dest=dest,
                warning=warning,
                number_format=number_format,
            )
        return out
    finally:
        try:
            wb.close()
        finally:
            if formula_session is not None:
                formula_session.close()


def _replace_text(text: str, replacements: dict[str, str]) -> str:
    # Longer keys first so $XXXX is not partially eaten by $XXX.
    for key in sorted(replacements, key=len, reverse=True):
        text = text.replace(key, replacements[key])
    return text


def _apply_replacements_to_nodes(texts: list[str], replacements: dict[str, str]) -> tuple[list[str], int]:
    """Replace placeholders without moving text into a different run.

    Putting the whole paragraph into the first run makes that run's bold/italic
    apply to text that was not bold before.
    """
    full = "".join(texts)
    if not full or not replacements:
        return texts, 0
    spans: list[tuple[int, int, str]] = []
    occupied = bytearray(len(full))
    for key in sorted(replacements, key=len, reverse=True):
        if not key:
            continue
        start = 0
        while True:
            idx = full.find(key, start)
            if idx < 0:
                break
            end = idx + len(key)
            if not any(occupied[idx:end]):
                spans.append((idx, end, replacements[key]))
                occupied[idx:end] = b"\x01" * (end - idx)
            start = end
    if not spans:
        return texts, 0
    spans.sort()
    ranges: list[tuple[int, int]] = []
    cursor = 0
    for text in texts:
        ranges.append((cursor, cursor + len(text)))
        cursor += len(text)

    def node_index(pos: int) -> int:
        for index, (start, end) in enumerate(ranges):
            if start <= pos < end:
                return index
        return max(len(ranges) - 1, 0)

    parts: list[list[str]] = [[] for _ in texts]
    pos = 0
    span_i = 0
    length = len(full)
    while pos < length:
        if span_i < len(spans) and pos == spans[span_i][0]:
            start, end, value = spans[span_i]
            parts[node_index(start)].append(value)
            pos = end
            span_i += 1
            continue
        owner = node_index(pos)
        node_end = ranges[owner][1]
        next_span = spans[span_i][0] if span_i < len(spans) else length
        end = min(node_end, next_span)
        if end <= pos:
            end = pos + 1
        parts[owner].append(full[pos:end])
        pos = end
    return ["".join(item) for item in parts], len(spans)


def _replace_in_element(element, replacements: dict[str, str]) -> int:
    nodes = element.findall(".//" + qn("w:t"))
    if not nodes:
        return 0
    updated, hits = _apply_replacements_to_nodes([node.text or "" for node in nodes], replacements)
    if not hits:
        return 0
    for node, text in zip(nodes, updated):
        node.text = text
        if text[:1] == " " or (text and text[-1] == " "):
            if node.get(qn("xml:space")) is None:
                node.set(qn("xml:space"), "preserve")
    return hits


def _walk_paragraphs(document: Document):
    for paragraph in document.paragraphs:
        yield paragraph
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    yield paragraph
    for section in document.sections:
        for header in (section.header, section.first_page_header, section.even_page_header):
            for paragraph in header.paragraphs:
                yield paragraph
        for footer in (section.footer, section.first_page_footer, section.even_page_footer):
            for paragraph in footer.paragraphs:
                yield paragraph


def fill_document(template_path: Path, output_path: Path, replacements: dict[str, str]) -> int:
    try:
        document = Document(str(template_path))
        hits = 0
        roots = [document.element]
        for section in document.sections:
            for part in (
                section.header,
                section.first_page_header,
                section.even_page_header,
                section.footer,
                section.first_page_footer,
                section.even_page_footer,
            ):
                roots.append(part._element)
        seen: set[int] = set()
        for root in roots:
            if id(root) in seen:
                continue
            seen.add(id(root))
            for paragraph in root.findall(".//" + qn("w:p")):
                hits += _replace_in_element(paragraph, replacements)
        if hits == 0:
            return _fill_document_zip(template_path, output_path, replacements)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        document.save(str(output_path))
        return hits
    except FillError:
        raise
    except Exception:
        return _fill_document_zip(template_path, output_path, replacements)


_OFFICE_TEXT = re.compile(r"(<((?:w|a):t)\b[^>]*>)(.*?)(</\2>)", re.DOTALL)


def _replace_office_text_xml(xml: str, replacements: dict[str, str]) -> tuple[str, int]:
    """Replace $tags inside w:t / a:t nodes and leave the surrounding run tags alone."""
    matches = list(_OFFICE_TEXT.finditer(xml))
    if not matches:
        return xml, 0
    texts = [xml_unescape(match.group(3)) for match in matches]
    updated, hits = _apply_replacements_to_nodes(texts, replacements)
    if not hits:
        return xml, 0
    out = xml
    for match, text in zip(reversed(matches), reversed(updated)):
        out = out[: match.start(3)] + xml_escape(text) + out[match.end(3) :]
    return out, hits


def _fill_document_zip(template_path: Path, output_path: Path, replacements: dict[str, str]) -> int:
    """Fill placeholders inside the .docx zip when python-docx cannot parse the XML."""
    hits = 0
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(template_path) as zin, zipfile.ZipFile(output_path, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                text, n = _replace_office_text_xml(data.decode("utf-8"), replacements)
                hits += n
                data = text.encode("utf-8")
            zout.writestr(item, data)
    if hits == 0:
        raise FillError(
            "Could not process the Word template (XML too large or unusual). "
            "Copy the text into a new blank .docx and save that as the template."
        )
    return hits


def fill_presentation(template_path: Path, output_path: Path, replacements: dict[str, str]) -> int:
    """Fill $tags inside a .pptx (same placeholder idea as Word)."""
    if template_path.suffix.lower() != ".pptx":
        raise FillError("Excel → Slides needs a .pptx PowerPoint template.")
    hits = 0
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(template_path) as zin, zipfile.ZipFile(output_path, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            name = item.filename.replace("\\", "/")
            if name.startswith("ppt/") and name.endswith(".xml"):
                text, n = _replace_office_text_xml(data.decode("utf-8"), replacements)
                hits += n
                data = text.encode("utf-8")
            zout.writestr(item, data)
    if hits == 0:
        raise FillError(
            "No $placeholders were found in the PowerPoint template. "
            "Put tags like $XXX in text boxes on the slides."
        )
    return hits


_W_TEXT = re.compile(r"<w:t\b[^>]*>(.*?)</w:t>", re.DOTALL)
_W_PARA = re.compile(r"</w:p>")


def preview_docx_text(path: Path, max_chars: int = 8000) -> str:
    """Read visible Word text from the .docx zip without the full XML parser."""
    try:
        with zipfile.ZipFile(path) as archive:
            xml = archive.read("word/document.xml").decode("utf-8", errors="replace")
    except KeyError as exc:
        raise FillError("This Word file has no document.xml part.") from exc
    except Exception as exc:
        raise FillError(f"Could not read Word file: {exc}") from exc

    lines: list[str] = []
    for para in _W_PARA.split(xml):
        pieces = _W_TEXT.findall(para)
        if not pieces:
            continue
        joined = ILLEGAL_XML.sub("", xml_unescape("".join(pieces))).strip()
        if joined:
            lines.append(joined)
        if sum(len(item) for item in lines) >= max_chars:
            break
    if not lines:
        return "(No readable text in this document.)"
    body = "\n\n".join(lines)
    if len(body) > max_chars:
        return body[:max_chars].rstrip() + "\n\n…"
    return body


def fill_workbook(template_path: Path, output_path: Path, resolved: dict[str, Resolved]) -> int:
    """Copy an Excel template and write mapping values into destination cells / $tags."""
    if output_path.resolve() == template_path.resolve():
        raise FillError("Output cannot overwrite the Excel template.")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(template_path, output_path)
    wb = load_workbook(output_path)
    hits = 0
    try:
        texts = {key: item.text for key, item in resolved.items()}
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if not isinstance(cell.value, str):
                        continue
                    original = cell.value
                    updated = _replace_text(original, texts)
                    if updated != original:
                        cell.value = updated
                        hits += 1
        for item in resolved.values():
            if not item.dest:
                continue
            sheet_name, cell_ref = _split_ref(item.dest)
            ws = _worksheet(wb, sheet_name if sheet_name else 0)
            ws[cell_ref] = item.raw
            if item.number_format and isinstance(item.raw, (int, float)):
                ws[cell_ref].number_format = item.number_format
            hits += 1
        wb.save(output_path)
    finally:
        wb.close()
    if hits == 0:
        raise FillError(
            "Nothing was written. For Excel → Excel, set Write to (for example Summary!B12) "
            "or put $tags in the template cells."
        )
    return hits


def generate(
    excel_path: Path,
    template_path: Path,
    output_path: Path,
    mappings_path: Path,
    progress: Any | None = None,
) -> tuple[dict[str, str], int]:
    def note(message: str) -> None:
        if callable(progress):
            progress(message)

    note("Reading mappings")
    mappings = load_mappings(mappings_path)
    job = (mappings.get("job_type") or "word").lower()
    note("Reading Excel and calculating mappings")
    resolved = resolve_all(excel_path, mappings)
    replacements = {key: item.text for key, item in resolved.items()}
    try:
        if job == "excel":
            note("Writing the Excel file")
            hits = fill_workbook(template_path, output_path, resolved)
        elif job == "pdf":
            note("Writing the PDF (Office may open in the background)")
            hits = _generate_pdf(template_path, output_path, replacements, resolved)
        elif job == "slides":
            note("Writing the PowerPoint file")
            hits = fill_presentation(template_path, output_path, replacements)
        else:
            note("Writing the Word file")
            hits = fill_document(template_path, output_path, replacements)
    except FillError:
        raise
    except Exception as exc:
        if _is_xml_limit_error(exc):
            raise FillError(
                "Could not process the template. Save a fresh copy in Excel or Word and try again."
            ) from exc
        raise FillError(f"Could not write output: {exc}") from exc
    return replacements, hits


def _generate_pdf(
    template_path: Path,
    output_path: Path,
    replacements: dict[str, str],
    resolved: dict[str, Resolved],
) -> int:
    suffix = template_path.suffix.lower()
    if suffix == ".pdf":
        return fill_pdf_form(template_path, output_path, replacements)
    if suffix in {".docx"}:
        from preview_render import render_docx_to_pdf

        temp = output_path.with_suffix(".tmp.docx")
        hits = fill_document(template_path, temp, replacements)
        render_docx_to_pdf(temp, output_path)
        temp.unlink(missing_ok=True)
        return hits
    if suffix in {".xlsx", ".xlsm"}:
        from preview_render import render_xlsx_to_pdf

        temp = output_path.with_suffix(".tmp.xlsx")
        hits = fill_workbook(template_path, temp, resolved)
        render_xlsx_to_pdf(temp, output_path)
        temp.unlink(missing_ok=True)
        return hits
    raise FillError("Excel → PDF needs a .pdf, .docx, or .xlsx template.")


def _pdf_literal(text: str) -> bytes:
    escaped = text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
    return escaped.encode("latin-1", errors="replace")


def _replace_pdf_stream_text(writer, replacements: dict[str, str]) -> int:
    """Replace a $tag that is stored as one piece of PDF text, keeping its font."""
    hits = 0
    for page in writer.pages:
        try:
            contents = page.get_contents()
        except Exception:
            contents = None
        if contents is None:
            continue
        try:
            data = contents.get_data()
        except Exception:
            continue
        updated = data
        for key in sorted(replacements, key=len, reverse=True):
            raw = key.encode("latin-1", errors="ignore")
            count = updated.count(raw) if raw else 0
            if count:
                updated = updated.replace(raw, _pdf_literal(replacements[key]))
                hits += count
        if updated != data:
            contents.set_data(updated)
    return hits


def _replace_pdf_visible_text(path: Path, replacements: dict[str, str]) -> int:
    """Find $tags drawn on the page and replace that text. Scanned images have no text to edit."""
    try:
        import pymupdf as fitz
    except ImportError as exc:
        raise FillError(
            "This PDF has no matching form fields, and editable text replacement needs PyMuPDF."
        ) from exc

    def tag_rects(page, key: str) -> list:
        found = []
        try:
            blocks = page.get_text("rawdict").get("blocks", [])
        except Exception:
            blocks = []
        for block in blocks:
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                chars = []
                for span in line.get("spans", []):
                    chars.extend(span.get("chars") or [])
                text = "".join(char.get("c", "") for char in chars)
                start = 0
                while True:
                    idx = text.find(key, start)
                    if idx < 0:
                        break
                    boxes = [fitz.Rect(chars[i]["bbox"]) for i in range(idx, idx + len(key))]
                    rect = boxes[0]
                    for box in boxes[1:]:
                        rect |= box
                    found.append(rect)
                    start = idx + len(key)
        if found:
            return found
        return list(page.search_for(key) or [])

    document = fitz.open(str(path))
    hits = 0
    temp = path.with_suffix(".redraw.pdf")
    try:
        for page in document:
            placed: list[tuple] = []
            for key in sorted(replacements, key=len, reverse=True):
                for rect in tag_rects(page, key):
                    placed.append((rect, replacements[key]))
                    # Inset the wipe so the white box does not erase the next letter.
                    wipe = fitz.Rect(rect.x0, rect.y0 + 0.4, max(rect.x0 + 1, rect.x1 - 1.5), rect.y1 - 0.2)
                    page.add_redact_annot(wipe, fill=(1, 1, 1))
            if not placed:
                continue
            page.apply_redactions(images=0)
            for rect, value in placed:
                size = max(6, min(rect.height * 0.85, 28))
                # Keep the new text inside the original tag so it does not cover the words beside it.
                if value and rect.width > 1:
                    used = fitz.get_text_length(value, fontname="helv", fontsize=size)
                    if used > rect.width * 0.9:
                        size = max(5, size * (rect.width * 0.9) / used)
                page.insert_text(
                    (rect.x0, rect.y1 - 1),
                    value,
                    fontsize=size,
                    fontname="helv",
                    color=(0, 0, 0),
                )
                hits += 1
        if hits:
            document.save(str(temp), garbage=4, deflate=True)
    finally:
        document.close()
    if hits and temp.is_file():
        temp.replace(path)
    elif temp.is_file():
        temp.unlink()
    return hits


def fill_pdf_form(template_path: Path, output_path: Path, replacements: dict[str, str]) -> int:
    try:
        from pypdf import PdfReader, PdfWriter
    except ImportError as exc:
        raise FillError("PDF filling requires pypdf. Install it in this prototype’s .venv.") from exc

    reader = PdfReader(str(template_path))
    writer = PdfWriter()
    writer.append(reader)
    fields = writer.get_fields() or {}
    payload: dict[str, str] = {}
    for key, value in replacements.items():
        payload[key] = value
        payload[key.lstrip("$")] = value
    hits = 0
    if fields:
        usable = {name: payload[name] for name in fields if name in payload}
        hits = len(usable)
        if usable:
            for page in writer.pages:
                writer.update_page_form_field_values(page, usable, auto_regenerate=False)
    stream_hits = _replace_pdf_stream_text(writer, replacements)
    hits += stream_hits
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("wb") as handle:
        writer.write(handle)
    if stream_hits == 0:
        try:
            hits += _replace_pdf_visible_text(output_path, replacements)
        except FillError:
            if hits == 0:
                raise
        except Exception as exc:
            if hits == 0:
                raise FillError(f"Could not edit the PDF text: {exc}") from exc
    if hits == 0:
        raise FillError(
            "No matching text was found in this PDF. FriendlyFill can fill PDF form fields and "
            "replace $tags that are real text on the page. It cannot edit a scan or a photo of a page. "
            "Put tags like $XXX in the PDF text, or use a Word template with Excel → PDF."
        )
    return hits

