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


class FillError(Exception):
    pass


@dataclass
class Resolved:
    text: str
    raw: Any
    dest: str | None = None
    warning: str | None = None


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


def _eval_expression(wb, default_sheet: Any, expression: str) -> float:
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


def format_value(value: Any, kind: str) -> str:
    if kind == "currency":
        return f"${value:,.2f}"
    if kind == "number":
        if float(value).is_integer():
            return str(int(value))
        return f"{value:,.4f}".rstrip("0").rstrip(".")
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
    try:
        out: dict[str, Resolved] = {}
        for placeholder, spec in mappings["placeholders"].items():
            kind = spec.get("type", "cell")
            fmt = spec.get("format", "plain")
            sheet = spec.get("sheet", default_sheet)
            dest = (spec.get("dest") or "").strip() or None
            warning = None
            if kind == "cell":
                value = _cell_number(wb, sheet, spec["cell"])
            elif kind == "formula":
                value = _eval_expression(wb, sheet, spec["expression"])
            elif kind == "text":
                sheet_name, cell = _split_ref(spec["cell"])
                ws = _worksheet(wb, sheet_name if sheet_name else sheet)
                raw = ws[cell].value
                text = "" if raw is None else _xml_safe(str(raw))
                out[placeholder] = Resolved(text=text, raw=raw, dest=dest)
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
                text=_xml_safe(format_value(value, fmt)),
                raw=value,
                dest=dest,
                warning=warning,
            )
        return out
    finally:
        wb.close()


def _replace_text(text: str, replacements: dict[str, str]) -> str:
    # Longer keys first so $XXXX is not partially eaten by $XXX.
    for key in sorted(replacements, key=len, reverse=True):
        text = text.replace(key, replacements[key])
    return text


def _set_element_text(element, text: str) -> None:
    """Replace all w:t nodes in a paragraph/cell element with a single string."""
    texts = element.findall(".//" + qn("w:t"))
    if not texts:
        return
    texts[0].text = text
    if texts[0].get(qn("xml:space")) is None and (text.startswith(" ") or text.endswith(" ")):
        texts[0].set(qn("xml:space"), "preserve")
    for extra in texts[1:]:
        extra.text = ""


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
        for paragraph in _walk_paragraphs(document):
            original = paragraph.text
            updated = _replace_text(original, replacements)
            if updated != original:
                hits += 1
                _set_element_text(paragraph._element, updated)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        document.save(str(output_path))
        return hits
    except FillError:
        raise
    except Exception:
        return _fill_document_zip(template_path, output_path, replacements)


def _replace_split_placeholder(xml: str, needle: str, value: str) -> tuple[str, int]:
    if needle in xml:
        return xml.replace(needle, value), xml.count(needle)
    pattern = r"(?:<[^>]+>)*".join(re.escape(ch) for ch in needle)
    count = 0

    def repl(_match: re.Match[str]) -> str:
        nonlocal count
        count += 1
        return value

    return re.sub(pattern, repl, xml), count


def _fill_document_zip(template_path: Path, output_path: Path, replacements: dict[str, str]) -> int:
    """Fill placeholders inside the .docx zip when python-docx cannot parse the XML."""
    escaped = {key: xml_escape(_xml_safe(val)) for key, val in replacements.items()}
    hits = 0
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(template_path) as zin, zipfile.ZipFile(output_path, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                for key in sorted(escaped, key=len, reverse=True):
                    text, n = _replace_split_placeholder(text, key, escaped[key])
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
    escaped = {key: xml_escape(_xml_safe(val)) for key, val in replacements.items()}
    hits = 0
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(template_path) as zin, zipfile.ZipFile(output_path, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            name = item.filename.replace("\\", "/")
            if name.startswith("ppt/") and name.endswith(".xml"):
                text = data.decode("utf-8")
                for key in sorted(escaped, key=len, reverse=True):
                    text, n = _replace_split_placeholder(text, key, escaped[key])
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
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("wb") as handle:
        writer.write(handle)
    if hits == 0:
        raise FillError(
            "No matching PDF form fields. Name the fields like $EE or EE, or use Excel → Word "
            "and pick Excel → PDF with a Word template."
        )
    return hits

