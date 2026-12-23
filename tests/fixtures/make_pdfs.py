"""Regenerate the PDF fixtures (not run by the tests; the PDFs are committed).

    uvx --with fpdf2==2.8.5 --with matplotlib python tests/fixtures/make_pdfs.py

Uses the DejaVu Sans font shipped with matplotlib (free license). All text is fictitious.
"""

from __future__ import annotations

import io
from pathlib import Path

import matplotlib
from fpdf import FPDF
from PIL import Image, ImageDraw

HERE = Path(__file__).parent
FONT = Path(matplotlib.get_data_path()) / "fonts" / "ttf" / "DejaVuSans.ttf"
DIACRITICS = "ľščťžýáíéúäôň ĽŠČŤŽÝÁÍÉÚÄÔŇ „úvodzovky“ – pomlčka"


def text_pdf() -> None:
    pdf = FPDF()
    pdf.add_font("dv", fname=str(FONT))
    pdf.add_font("dv", style="B", fname=str(FONT.with_name("DejaVuSans-Bold.ttf")))
    pdf.set_font("dv", size=12)
    pdf.add_page()
    pdf.multi_cell(0, 8, "Zápisnica z porady Contoso\n" + DIACRITICS)
    with pdf.table() as table:
        for row in (
            ("Úloha", "Kto", "Termín"),
            ("Návrh", "Adela", "2026-01-15"),
            ("Kontrola", "Ľubo", "2026-01-20"),
            ("Schválenie", "Šimon", "2026-01-31"),
        ):
            r = table.row()
            for cell in row:
                r.cell(cell)
    pdf.add_page()
    pdf.multi_cell(0, 8, "Druhá strana: záver a ďalšie kroky.")
    pdf.output(str(HERE / "sample.pdf"))


def scan_pdf() -> None:
    img = Image.new("RGB", (1240, 1754), "white")
    draw = ImageDraw.Draw(img)
    for i in range(20):
        draw.rectangle((100, 100 + i * 70, 1100, 130 + i * 70), fill="black")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    pdf = FPDF()
    pdf.add_page()
    pdf.image(buf, x=0, y=0, w=210)
    pdf.output(str(HERE / "scan.pdf"))


if __name__ == "__main__":
    text_pdf()
    scan_pdf()
