"""extract.py and htmltext.py on sample files (all content fictitious)."""

from __future__ import annotations

import datetime as dt
import io
from email.message import EmailMessage
from pathlib import Path

import pytest

from o365_mcp import extract as ex
from o365_mcp.htmltext import body_text, html_to_text

FIX = Path(__file__).parent / "fixtures"
DIA = "ľščťžýáíéúäôň ĽŠČŤŽÝÁÍÉÚÄÔŇ"
ROWS = [
    ("Úloha", "Kto", "Termín"),
    ("Návrh", "Adela", "2026-01-15"),
    ("Kontrola", "Ľubo", "2026-01-20"),
]


def make_docx() -> bytes:
    import docx

    d = docx.Document()
    d.add_heading("Zápisnica", level=1)
    d.add_paragraph(f"Text s diakritikou: {DIA}")
    t = d.add_table(rows=0, cols=3)
    for row in ROWS:
        cells = t.add_row().cells
        for c, v in zip(cells, row, strict=True):
            c.text = v
    d.add_paragraph("Záver za tabuľkou.")
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def make_xlsx(rows: int = 3) -> bytes:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Rozpočet"
    ws.append(["Položka", "Suma", "Dátum"])
    ws.append(["Školenie ľudí", 1200.0, dt.datetime(2026, 1, 15)])
    ws.append(["Licencie", 3.5, None])
    for i in range(rows - 3):
        ws.append([f"r{i}", i, None])
    ws2 = wb.create_sheet("Druhý")
    ws2.append(["a|b", "x"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def make_pptx() -> bytes:
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[5])
    assert s.shapes.title is not None
    s.shapes.title.text = f"Prehľad {DIA}"
    tbl = s.shapes.add_table(3, 3, Inches(1), Inches(2), Inches(6), Inches(2)).table
    for r, row in enumerate(ROWS):
        for c, v in enumerate(row):
            tbl.cell(r, c).text = v
    frame = s.notes_slide.notes_text_frame
    assert frame is not None
    frame.text = "Poznámka rečníka"
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# --- formats ---------------------------------------------------------------------


def test_docx_keeps_order_headings_diacritics_and_table():
    r = ex.extract(make_docx(), name="zapis.docx")
    assert r.format == "docx"
    assert r.text.startswith("# Zápisnica")
    assert DIA in r.text
    assert "| Úloha | Kto | Termín |" in r.text
    assert "| Kontrola | Ľubo | 2026-01-20 |" in r.text
    assert r.text.index("Termín") < r.text.index("Záver za tabuľkou")


def test_xlsx_sheets_numbers_dates_and_pipe_escape():
    r = ex.extract(make_xlsx(), name="b.xlsx")
    assert "## Rozpočet" in r.text and "## Druhý" in r.text
    assert "| Školenie ľudí | 1200 | 2026-01-15 |" in r.text  # no 1200.0, no time
    assert "| Licencie | 3.5 |" in r.text
    assert "NaN" not in r.text and "None" not in r.text
    assert "a\\|b" in r.text
    assert r.meta["sheets"] == ["Rozpočet", "Druhý"]
    only = ex.extract(make_xlsx(), name="b.xlsx", sheet="druhý")
    assert "Rozpočet" not in only.text


def test_xlsx_row_limit(monkeypatch):
    monkeypatch.setattr(ex, "XLSX_MAX_ROWS", 10)
    r = ex.extract(make_xlsx(rows=50), name="b.xlsx")
    assert any("first 10 rows" in w for w in r.warnings)


def test_xlsx_unknown_sheet():
    with pytest.raises(ex.ExtractionError, match="not found"):
        ex.extract(make_xlsx(), name="b.xlsx", sheet="nope")


def test_pptx_text_table_and_notes():
    r = ex.extract(make_pptx(), name="deck.pptx")
    assert "## Slide 1" in r.text
    assert f"Prehľad {DIA}" in r.text
    assert "| Návrh | Adela | 2026-01-15 |" in r.text
    assert "Notes: Poznámka rečníka" in r.text
    assert r.meta["slides"] == 1


def test_pdf_text_diacritics_and_table():
    r = ex.extract((FIX / "sample.pdf").read_bytes(), name="z.pdf")
    assert r.format == "pdf"
    assert DIA in r.text
    assert "| Kontrola | Ľubo | 2026-01-20 |" in r.text
    assert "## Page 2" in r.text and "záver a ďalšie kroky" in r.text
    assert r.meta["total_pages"] == 2
    assert ex.NO_TEXT_LAYER not in r.warnings


def test_pdf_pages_selection():
    r = ex.extract((FIX / "sample.pdf").read_bytes(), name="z.pdf", pages="2")
    assert "## Page 1" not in r.text and "## Page 2" in r.text
    assert r.meta["pages"] == [2]


def test_large_pdf_goes_through_pdfium(monkeypatch):
    monkeypatch.setattr(ex, "PDF_PLUMBER_MAX_PAGES", 1)
    r = ex.extract((FIX / "sample.pdf").read_bytes(), name="z.pdf")
    assert DIA in r.text
    assert any("tables are not detected" in w for w in r.warnings)


def test_scan_returns_no_text_layer():
    r = ex.extract((FIX / "scan.pdf").read_bytes(), name="sken.pdf")
    assert r.warnings[0] == ex.NO_TEXT_LAYER
    assert r.page()["warnings"][0] == ex.NO_TEXT_LAYER


def test_pdf_detected_by_magic_without_name():
    r = ex.extract((FIX / "sample.pdf").read_bytes())
    assert r.format == "pdf"


def test_eml_headers_and_html_body():
    m = EmailMessage()
    m["From"] = "adele@contoso.com"
    m["To"] = "megan@fabrikam.com"
    m["Subject"] = "Ponuka"
    m.set_content("plain")
    m.add_alternative(f"<p>Dobrý deň, <b>{DIA}</b></p>", subtype="html")
    m.add_attachment(b"x", maintype="application", subtype="octet-stream", filename="a.bin")
    r = ex.extract(m.as_bytes(), name="mail.eml")
    assert "Subject: Ponuka" in r.text
    assert r.meta["attachments"] == ["a.bin"]


def test_text_and_html_and_cp1250():
    assert ex.extract("ľšč".encode("cp1250"), name="a.txt").text == "ľšč"
    assert ex.extract(b"<p>Ahoj</p><p>svet</p>", name="a.html").text == "Ahoj\n\nsvet"


def test_legacy_formats_ask_for_pdf_fallback_and_unknown_fails():
    with pytest.raises(ex.UnsupportedFormat) as e:
        ex.extract(b"x", name="old.doc")
    assert e.value.pdf_fallback is True
    with pytest.raises(ex.UnsupportedFormat) as e2:
        ex.extract(b"x", name="photo.png")
    assert e2.value.pdf_fallback is False


def test_damaged_ooxml_is_extraction_error():
    with pytest.raises(ex.ExtractionError):
        ex.extract(b"not a zip", name="x.docx")


def test_content_type_detection():
    ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    assert ex.detect_format(None, ct) == "docx"
    assert ex.detect_format("Report.PDF") == "pdf"


# --- max_chars / truncated ---------------------------------------------------------


def test_max_chars_truncated_and_next_offset():
    r = ex.Extracted("a" * 120, "txt")
    p1 = r.page(max_chars=50)
    assert p1["chars"] == 50 and p1["truncated"] is True and p1["next_offset"] == 50
    p3 = r.page(offset=100, max_chars=50)
    assert p3["chars"] == 20 and p3["truncated"] is False and "next_offset" not in p3
    assert r.page()["truncated"] is False
    assert r.page(max_chars=10**9)["chars"] == 120  # clamped to MAX_CHARS_LIMIT, still all


# --- HTML -> text --------------------------------------------------------------------


def test_html_to_text_outlook_like():
    html = """<html><head><style>p{color:red}</style><!--[if mso]>x<![endif]--></head>
    <body><p>Dobrý&nbsp;deň,</p><p>pozri <a href="https://contoso.com/x">odkaz</a>.<br>Riadok 2</p>
    <ul><li>prvý</li><li>druhý</li></ul>
    <table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table>
    <script>alert(1)</script></body></html>"""
    t = html_to_text(html)
    assert "color" not in t and "alert" not in t and "mso" not in t
    assert "Dobrý deň," in t
    assert "odkaz (https://contoso.com/x)." in t
    assert "Riadok 2" in t
    assert "- prvý\n- druhý" in t
    assert "A | B\n1 | 2" in t


def test_html_to_text_teams_message():
    html = (
        '<p><at id="0">Adele Vance</at> pozri <emoji id="1" alt="👍" title="Like"></emoji></p>'
        '<attachment id="abc"></attachment>'
    )
    assert html_to_text(html) == "Adele Vance pozri 👍\n\n[attachment]"


def test_body_text():
    assert body_text({"contentType": "html", "content": "<b>x</b>"}) == "x"
    assert body_text({"contentType": "text", "content": " y "}) == "y"
    assert body_text(None) == ""


def test_check_supported_before_download():
    assert ex.check_supported("a.docx") == "docx"
    assert ex.check_supported(None, None) == ""  # unknown: the bytes decide
    with pytest.raises(ex.UnsupportedFormat) as e:
        ex.check_supported("old.xls")
    assert e.value.pdf_fallback
    with pytest.raises(ex.UnsupportedFormat):
        ex.check_supported("photo.png")


def test_content_wins_over_a_wrong_extension():
    """Seen live: a .pdf in SharePoint that is really a docx (zip)."""
    r = ex.extract(make_docx(), name="contract.pdf", content_type="application/pdf")
    assert r.format == "docx"
    assert "Zápisnica" in r.text
    assert r.warnings[0] == "content is docx, not pdf as the name says"
    p = ex.extract((FIX / "sample.pdf").read_bytes(), name="report.docx")
    assert p.format == "pdf" and DIA in p.text


def test_sniff_format():
    assert ex.sniff_format(make_xlsx()) == "xlsx"
    assert ex.sniff_format(make_pptx()) == "pptx"
    assert ex.sniff_format(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1rest") == "ole2"
    assert ex.sniff_format(b"hello") == ""
    with pytest.raises(ex.UnsupportedFormat) as e:
        ex.extract(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1rest", name="old-but-renamed.docx")
    assert e.value.pdf_fallback


def test_request_urls_are_never_logged():
    import logging

    import o365_mcp.graph  # noqa: F401  (sets the levels on import)

    assert logging.getLogger("httpx").getEffectiveLevel() >= logging.WARNING
    assert logging.getLogger("httpcore").getEffectiveLevel() >= logging.WARNING
