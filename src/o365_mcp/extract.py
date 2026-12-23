"""Text extraction from file bytes (spec §3.6, research 04).

docx (python-docx), xlsx/xlsm (openpyxl, read-only, cached values), pptx (python-pptx),
pdf (pdfplumber; pypdfium2 above ``PDF_PLUMBER_MAX_PAGES``), eml (stdlib ``email``),
html and plain text. Everything runs on in-memory bytes, nothing touches the disk and
nothing prints to stdout (stdio MCP). Tables become Markdown tables.

The result is sliced by ``offset`` / ``max_chars``; ``truncated`` and ``next_offset``
say whether there is more. A PDF without a text layer returns the warning
``no_text_layer``. Legacy formats raise ``UnsupportedFormat`` with ``pdf_fallback=True``
so the caller can try Graph ``?format=pdf`` (drive items only, 2 MB).
"""

from __future__ import annotations

import datetime as dt
import email
import email.policy
import io
import logging
import zipfile
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, field
from typing import Any

from .htmltext import html_to_text

MAX_CHARS_DEFAULT = 50_000
MAX_CHARS_LIMIT = 200_000
XLSX_MAX_ROWS = 5_000  # per sheet
PDF_PLUMBER_MAX_PAGES = 50  # above: pypdfium2 (fast, no table detection)
SCAN_CHARS_PER_PAGE = 20

NO_TEXT_LAYER = "no_text_layer"

# Formats Graph can convert to PDF (?format=pdf) that we do not read locally.
PDF_FALLBACK_EXTENSIONS = frozenset(
    {"doc", "xls", "ppt", "rtf", "odt", "ods", "odp", "msg", "pps", "dot", "epub", "loop"}
)
TEXT_EXTENSIONS = frozenset({"txt", "csv", "tsv", "md", "markdown", "json", "xml", "log", "yaml"})
_CONTENT_TYPES = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
    "application/vnd.ms-excel.sheet.macroenabled.12": "xlsm",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": "pptx",
    "application/pdf": "pdf",
    "message/rfc822": "eml",
    "text/html": "html",
    "text/plain": "txt",
    "text/csv": "csv",
    "application/msword": "doc",
    "application/vnd.ms-excel": "xls",
    "application/vnd.ms-powerpoint": "ppt",
    "application/rtf": "rtf",
}

for _noisy in ("pdfminer", "pdfplumber"):
    logging.getLogger(_noisy).setLevel(logging.ERROR)


class UnsupportedFormat(ValueError):
    def __init__(self, fmt: str, *, pdf_fallback: bool = False) -> None:
        super().__init__(f"cannot extract text from '{fmt or 'unknown'}' files")
        self.format = fmt
        self.pdf_fallback = pdf_fallback


class ExtractionError(ValueError):
    """The file is damaged, encrypted or otherwise unreadable."""


@dataclass
class Extracted:
    text: str
    format: str
    warnings: list[str] = field(default_factory=list)
    meta: dict[str, Any] = field(default_factory=dict)

    def page(self, *, offset: int = 0, max_chars: int = MAX_CHARS_DEFAULT) -> dict[str, Any]:
        """Slice for the tool output."""
        max_chars = max(1, min(int(max_chars), MAX_CHARS_LIMIT))
        offset = max(0, int(offset))
        chunk = self.text[offset : offset + max_chars]
        end = offset + len(chunk)
        truncated = end < len(self.text)
        out: dict[str, Any] = {
            "format": self.format,
            "text": chunk,
            "chars": len(chunk),
            "total_chars": len(self.text),
            "truncated": truncated,
        }
        if offset:
            out["offset"] = offset
        if truncated:
            out["next_offset"] = end
        if self.warnings:
            out["warnings"] = list(self.warnings)
        out.update(self.meta)
        return out


# --- format detection ----------------------------------------------------------


def detect_format(name: str | None, content_type: str | None = None) -> str:
    ext = ""
    if name and "." in name:
        ext = name.rsplit(".", 1)[-1].lower().strip()
    if ext in ("htm", "xhtml"):
        ext = "html"
    if ext:
        return ext
    ct = (content_type or "").split(";", 1)[0].strip().lower()
    return _CONTENT_TYPES.get(ct, "")


_OOXML_PARTS = (("word/", "docx"), ("xl/", "xlsx"), ("ppt/", "pptx"))
_OLE2 = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def sniff_format(data: bytes) -> str:
    """Format from the content itself: PDF, OOXML (zip parts) or legacy OLE2 Office."""
    if data[:5] == b"%PDF-" or (b"%PDF-" in data[:1024] and data[:2] != b"PK"):
        return "pdf"
    if data[:4] == b"PK\x03\x04":
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                names = zf.namelist()
        except zipfile.BadZipFile:
            return ""
        for prefix, fmt in _OOXML_PARTS:
            if any(n.startswith(prefix) for n in names):
                return fmt
        return "zip"
    if data[:8] == _OLE2:
        return "ole2"
    return ""


# --- helpers ---------------------------------------------------------------------


def _cell(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0, 0):
            return value.date().isoformat()
        return value.isoformat(sep=" ", timespec="minutes")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    return str(value)


def md_table(rows: Iterable[Iterable[Any]]) -> str:
    """Rows -> Markdown table; the first row is the header."""
    clean = [[_cell(c).replace("|", "\\|").replace("\n", " ").strip() for c in r] for r in rows]
    clean = [r for r in clean if any(r)]
    if not clean:
        return ""
    width = max(len(r) for r in clean)
    clean = [r + [""] * (width - len(r)) for r in clean]
    lines = ["| " + " | ".join(clean[0]) + " |", "|" + " --- |" * width]
    lines += ["| " + " | ".join(r) + " |" for r in clean[1:]]
    return "\n".join(lines)


def _join(parts: Iterable[str]) -> str:
    return "\n\n".join(p for p in (s.strip() for s in parts) if p)


# --- docx ------------------------------------------------------------------------------


def _docx(data: bytes) -> Extracted:
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = docx.Document(io.BytesIO(data))
    parts: list[str] = []
    for block in doc.iter_inner_content():
        if isinstance(block, Paragraph):
            text = block.text
            style = (block.style.name if block.style is not None else "") or ""
            if style.startswith("Heading") and style[-1:].isdigit() and text.strip():
                text = "#" * min(int(style[-1]), 6) + " " + text
            elif style.startswith("List") and text.strip():
                text = "- " + text
            parts.append(text)
        elif isinstance(block, Table):
            parts.append(md_table([cell.text for cell in row.cells] for row in block.rows))
    return Extracted(_join(parts), "docx")


# --- xlsx ------------------------------------------------------------------------------


def _xlsx(data: bytes, fmt: str, sheet: str | None) -> Extracted:
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        names = list(wb.sheetnames)
        selected = names
        if sheet:
            match = [n for n in names if n.lower() == sheet.lower()]
            if not match:
                raise ExtractionError(f"sheet '{sheet}' not found; sheets: {names}")
            selected = match
        parts: list[str] = []
        warnings: list[str] = []
        for name in selected:
            ws = wb[name]
            rows: list[tuple[Any, ...]] = []
            cut = False
            for row in ws.iter_rows(values_only=True):
                if not any(v is not None and str(v).strip() for v in row):
                    continue
                if len(rows) >= XLSX_MAX_ROWS:
                    cut = True
                    break
                rows.append(row)
            if rows:
                width = max(
                    (max((i for i, v in enumerate(r) if v is not None), default=-1) + 1)
                    for r in rows
                )
                rows = [r[:width] for r in rows]
            parts.append(f"## {name}\n\n{md_table(rows)}".rstrip())
            if cut:
                warnings.append(f"sheet '{name}': only the first {XLSX_MAX_ROWS} rows")
        return Extracted(_join(parts), fmt, warnings, {"sheets": names})
    finally:
        wb.close()


# --- pptx ------------------------------------------------------------------------------


def _shape_texts(shapes: Iterable[Any]) -> Iterator[str]:
    for shape in shapes:
        if getattr(shape, "shape_type", None) == 6 or hasattr(shape, "shapes"):  # group
            inner = getattr(shape, "shapes", None)
            if inner is not None:
                yield from _shape_texts(inner)
                continue
        if getattr(shape, "has_table", False):
            yield md_table([cell.text for cell in row.cells] for row in shape.table.rows)
        elif getattr(shape, "has_text_frame", False):
            yield shape.text_frame.text


def _pptx(data: bytes) -> Extracted:
    from pptx import Presentation

    prs = Presentation(io.BytesIO(data))
    parts: list[str] = []
    for i, slide in enumerate(prs.slides, start=1):
        body = _join(_shape_texts(slide.shapes))
        notes = ""
        if slide.has_notes_slide:
            frame = slide.notes_slide.notes_text_frame
            notes = frame.text.strip() if frame is not None else ""
        section = f"## Slide {i}\n\n{body}".rstrip()
        if notes:
            section += f"\n\nNotes: {notes}"
        parts.append(section)
    return Extracted(_join(parts), "pptx", meta={"slides": len(prs.slides)})


# --- pdf -------------------------------------------------------------------------------


def _parse_pages(spec: str | None, total: int) -> list[int]:
    """'1-3,7' -> zero-based page indexes within the document."""
    if not spec:
        return list(range(total))
    out: list[int] = []
    for part in spec.replace(" ", "").split(","):
        if not part:
            continue
        lo, _, hi = part.partition("-")
        try:
            a = int(lo)
            b = int(hi) if hi else a
        except ValueError as exc:
            raise ExtractionError(f"invalid pages '{spec}'") from exc
        out.extend(i - 1 for i in range(max(1, a), min(total, b) + 1))
    return sorted(set(out))


def _pdf(data: bytes, pages: str | None) -> Extracted:
    import pdfplumber
    from pdfminer.pdfdocument import PDFPasswordIncorrect

    try:
        pdf = pdfplumber.open(io.BytesIO(data))
    except PDFPasswordIncorrect as exc:
        raise ExtractionError("PDF is password protected") from exc
    except Exception as exc:
        raise ExtractionError(f"PDF cannot be read: {type(exc).__name__}") from exc
    with pdf:
        total = len(pdf.pages)
        selected = _parse_pages(pages, total)
        if len(selected) > PDF_PLUMBER_MAX_PAGES:
            pdf.close()
            return _pdfium(data, total, selected)
        parts: list[str] = []
        chars = 0
        images = 0
        for idx in selected:
            page = pdf.pages[idx]
            tables = page.find_tables()
            rest = page
            for t in tables:
                rest = rest.outside_bbox(t.bbox)
            text = rest.extract_text() or ""
            md = [md_table(t.extract()) for t in tables]
            chars += len(text.strip()) + sum(len(m) for m in md)
            images += len(page.images)
            parts.append(f"## Page {idx + 1}\n\n" + _join([text, *md]))
            page.close()
    warnings: list[str] = []
    if selected and chars / len(selected) < SCAN_CHARS_PER_PAGE:
        warnings.append(NO_TEXT_LAYER)
    meta = {"total_pages": total, "pages": [i + 1 for i in selected], "images": images}
    return Extracted(_join(parts), "pdf", warnings, meta)


def _pdfium(data: bytes, total: int, selected: list[int]) -> Extracted:
    import pypdfium2 as pdfium

    doc = pdfium.PdfDocument(data)
    try:
        parts: list[str] = []
        chars = 0
        for idx in selected:
            page = doc[idx]
            textpage = page.get_textpage()
            text = textpage.get_text_bounded() or ""
            textpage.close()
            page.close()
            chars += len(text.strip())
            parts.append(f"## Page {idx + 1}\n\n{text}")
    finally:
        doc.close()
    warnings = [
        "tables are not detected for PDFs above "
        f"{PDF_PLUMBER_MAX_PAGES} pages; use `pages` for detail"
    ]
    if selected and chars / len(selected) < SCAN_CHARS_PER_PAGE:
        warnings.insert(0, NO_TEXT_LAYER)
    meta = {"total_pages": total, "pages": [i + 1 for i in selected]}
    return Extracted(_join(parts), "pdf", warnings, meta)


# --- eml, html, text -----------------------------------------------------------------


def _eml(data: bytes) -> Extracted:
    msg = email.message_from_bytes(data, policy=email.policy.default)
    head = [f"{h}: {msg[h]}" for h in ("From", "To", "Cc", "Date", "Subject") if msg[h] is not None]
    body = ""
    part = msg.get_body(preferencelist=("plain", "html"))  # type: ignore[attr-defined]
    if part is not None:
        content = part.get_content()
        body = html_to_text(content) if part.get_content_type() == "text/html" else content
    names = [
        p.get_filename()
        for p in msg.iter_attachments()
        if p.get_filename()  # type: ignore[attr-defined]
    ]
    meta = {"attachments": names} if names else {}
    return Extracted(_join(["\n".join(head), body]), "eml", meta=meta)


def _decode(data: bytes) -> str:
    for enc in ("utf-8-sig", "cp1250", "latin-1"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


# --- entry point -------------------------------------------------------------------------

LOCAL_FORMATS = frozenset({"pdf", "docx", "xlsx", "xlsm", "pptx", "eml", "html"}) | TEXT_EXTENSIONS


def check_supported(name: str | None, content_type: str | None = None) -> str:
    """Raise UnsupportedFormat before a download when the name/type already tells.

    An unknown format (no extension, unknown content type) passes: the bytes decide
    (e.g. the PDF signature).
    """
    fmt = detect_format(name, content_type)
    if fmt in PDF_FALLBACK_EXTENSIONS:
        raise UnsupportedFormat(fmt, pdf_fallback=True)
    if fmt and fmt not in LOCAL_FORMATS:
        raise UnsupportedFormat(fmt)
    return fmt


def extract(
    data: bytes,
    *,
    name: str | None = None,
    content_type: str | None = None,
    pages: str | None = None,
    sheet: str | None = None,
) -> Extracted:
    """Extract text. Raises UnsupportedFormat or ExtractionError."""
    fmt = detect_format(name, content_type)
    sniffed = sniff_format(data)
    warnings: list[str] = []
    if sniffed in ("pdf", "docx", "xlsx", "pptx") and sniffed != fmt:
        if not (fmt == "xlsm" and sniffed == "xlsx"):
            if fmt:
                warnings.append(f"content is {sniffed}, not {fmt} as the name says")
            fmt = sniffed
    elif sniffed == "ole2" and fmt in ("pdf", "docx", "xlsx", "xlsm", "pptx", ""):
        raise UnsupportedFormat(fmt or "ole2", pdf_fallback=True)
    result = _extract(data, fmt, pages, sheet)
    result.warnings[:0] = warnings
    return result


def _extract(data: bytes, fmt: str, pages: str | None, sheet: str | None) -> Extracted:
    if fmt == "pdf":
        return _pdf(data, pages)
    if fmt in PDF_FALLBACK_EXTENSIONS:
        raise UnsupportedFormat(fmt, pdf_fallback=True)
    try:
        if fmt == "docx":
            return _docx(data)
        if fmt in ("xlsx", "xlsm"):
            return _xlsx(data, fmt, sheet)
        if fmt == "pptx":
            return _pptx(data)
    except ExtractionError:
        raise
    except Exception as exc:  # zip/xml errors of damaged or encrypted OOXML files
        raise ExtractionError(f"{fmt} cannot be read: {type(exc).__name__}: {exc}"[:300]) from exc
    if fmt == "eml":
        return _eml(data)
    if fmt == "html":
        return Extracted(html_to_text(_decode(data)), "html")
    if fmt in TEXT_EXTENSIONS:
        return Extracted(_decode(data), fmt)
    raise UnsupportedFormat(fmt)
