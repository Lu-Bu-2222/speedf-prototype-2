"""Fill a temp file and render pages the way Office prints them."""

from __future__ import annotations

import tempfile
from pathlib import Path

from PIL import Image

PREVIEW_DIR = Path(tempfile.gettempdir()) / "speedyf-preview"


def fill_preview_document(
    excel_path: Path,
    template_path: Path,
    mappings_path: Path,
) -> tuple[Path, dict[str, str], int]:
    from filler import generate, load_mappings

    PREVIEW_DIR.mkdir(parents=True, exist_ok=True)
    mappings = load_mappings(mappings_path)
    job = (mappings.get("job_type") or "word").lower()
    suffix = {"word": ".docx", "excel": ".xlsx", "pdf": ".pdf", "slides": ".pptx"}.get(job, template_path.suffix)
    dest = PREVIEW_DIR / f"preview-filled{suffix}"
    replacements, hits = generate(excel_path, template_path, dest, mappings_path)
    return dest, replacements, hits


def _office_pdf(app_name: str, open_fn, export_fn, source: Path, pdf_path: Path, error_hint: str) -> None:
    from filler import FillError
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = None
    doc = None
    try:
        app = win32com.client.DispatchEx(app_name)
        try:
            app.Visible = False
        except Exception:
            # PowerPoint refuses to hide. Keep it minimized so preview can still export.
            try:
                app.Visible = True
                app.WindowState = 2
            except Exception:
                pass
        try:
            app.DisplayAlerts = 0
        except Exception:
            try:
                app.DisplayAlerts = 1
            except Exception:
                pass
        try:
            app.ScreenUpdating = False
        except Exception:
            pass
        try:
            app.AutomationSecurity = 3
        except Exception:
            pass
        doc = open_fn(app, source)
        if pdf_path.exists():
            pdf_path.unlink()
        export_fn(doc, pdf_path)
    except Exception as exc:
        raise FillError(f"{error_hint} ({exc})") from exc
    finally:
        try:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    doc.Close()
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def render_docx_to_pdf(docx_path: Path, pdf_path: Path) -> None:
    def open_doc(word, source: Path):
        return word.Documents.Open(
            FileName=str(source.resolve()),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
        )

    def export(doc, dest: Path) -> None:
        doc.ExportAsFixedFormat(
            OutputFileName=str(dest.resolve()),
            ExportFormat=17,
            OpenAfterExport=False,
            OptimizeFor=1,
            Item=0,
            IncludeDocProps=False,
            KeepIRM=False,
            CreateBookmarks=0,
            DocStructureTags=False,
            BitmapMissingFonts=True,
            UseISO19005_1=False,
        )

    _office_pdf(
        "Word.Application",
        open_doc,
        export,
        docx_path,
        pdf_path,
        "Could not render a Word-accurate preview. Make sure Microsoft Word is installed.",
    )


def render_xlsx_to_pdf(xlsx_path: Path, pdf_path: Path) -> None:
    def open_book(excel, source: Path):
        excel.DisplayAlerts = False
        return excel.Workbooks.Open(str(source.resolve()), ReadOnly=True)

    def export(book, dest: Path) -> None:
        book.ExportAsFixedFormat(0, str(dest.resolve()))

    _office_pdf(
        "Excel.Application",
        open_book,
        export,
        xlsx_path,
        pdf_path,
        "Could not render an Excel-accurate preview. Make sure Microsoft Excel is installed.",
    )


def _pdf_to_images(pdf_path: Path, scale: float = 1.6) -> list[Image.Image]:
    import pypdfium2 as pdfium
    from filler import FillError

    document = pdfium.PdfDocument(str(pdf_path))
    pages: list[Image.Image] = []
    try:
        for index in range(len(document)):
            page = document[index]
            bitmap = page.render(scale=scale)
            pages.append(bitmap.to_pil().convert("RGB"))
    finally:
        document.close()
    if not pages:
        raise FillError("The PDF preview had no pages.")
    return pages


def render_docx_pages(docx_path: Path, scale: float = 1.6) -> list[Image.Image]:
    PREVIEW_DIR.mkdir(parents=True, exist_ok=True)
    pdf_path = PREVIEW_DIR / "preview.pdf"
    render_docx_to_pdf(docx_path, pdf_path)
    return _pdf_to_images(pdf_path, scale)


def render_xlsx_pages(xlsx_path: Path, scale: float = 1.6) -> list[Image.Image]:
    PREVIEW_DIR.mkdir(parents=True, exist_ok=True)
    pdf_path = PREVIEW_DIR / "preview-excel.pdf"
    render_xlsx_to_pdf(xlsx_path, pdf_path)
    return _pdf_to_images(pdf_path, scale)


def render_pdf_pages(pdf_path: Path, scale: float = 1.6) -> list[Image.Image]:
    return _pdf_to_images(pdf_path, scale)


def render_pptx_to_pdf(pptx_path: Path, pdf_path: Path) -> None:
    def open_deck(app, source: Path):
        try:
            app.DisplayAlerts = 1
        except Exception:
            pass
        return app.Presentations.Open(
            str(source.resolve()),
            ReadOnly=True,
            Untitled=False,
            WithWindow=False,
        )

    def export(deck, dest: Path) -> None:
        target = str(dest.resolve())
        try:
            deck.ExportAsFixedFormat(target, 2)
        except Exception:
            deck.SaveAs(target, 32)

    _office_pdf(
        "PowerPoint.Application",
        open_deck,
        export,
        pptx_path,
        pdf_path,
        "Could not render a PowerPoint-accurate preview. Make sure Microsoft PowerPoint is installed.",
    )


def render_pptx_pages(pptx_path: Path, scale: float = 1.6) -> list[Image.Image]:
    PREVIEW_DIR.mkdir(parents=True, exist_ok=True)
    pdf_path = PREVIEW_DIR / "preview-slides.pdf"
    render_pptx_to_pdf(pptx_path, pdf_path)
    return _pdf_to_images(pdf_path, scale)


def render_output_pages(path: Path) -> list[Image.Image]:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return render_docx_pages(path)
    if suffix in {".xlsx", ".xlsm"}:
        return render_xlsx_pages(path)
    if suffix == ".pptx":
        return render_pptx_pages(path)
    if suffix == ".pdf":
        return render_pdf_pages(path)
    from filler import FillError

    raise FillError(f"Cannot preview {suffix} files.")
