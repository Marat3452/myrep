from pathlib import Path

import pytest
from docx import Document
from fpdf import FPDF

from document_parser import extract_docx, extract_pdf, parse_document


def test_extract_docx_text_and_tables(tmp_path: Path) -> None:
    doc_path = tmp_path / "sample.docx"

    document = Document()
    document.add_paragraph("Intro paragraph")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "H1"
    table.cell(0, 1).text = "H2"
    table.cell(1, 0).text = "A1"
    table.cell(1, 1).text = "A2"
    document.add_paragraph("Closing paragraph")
    document.save(doc_path)

    content = extract_docx(doc_path)

    assert "Intro paragraph" in content
    assert "H1\tH2" in content
    assert "A1\tA2" in content
    assert "Closing paragraph" in content


def _build_pdf(path: Path) -> None:
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", size=12)
    pdf.cell(0, 10, "Hello PDF", ln=1)

    table_data = [["C1", "C2"], ["D1", "D2"]]
    col_width = 40
    row_height = 10
    for row in table_data:
        for cell in row:
            pdf.cell(col_width, row_height, txt=cell, border=1)
        pdf.ln(row_height)

    pdf.output(str(path))


def test_extract_pdf_text_and_tables(tmp_path: Path) -> None:
    pdf_path = tmp_path / "sample.pdf"
    _build_pdf(pdf_path)

    content = extract_pdf(pdf_path)

    assert "Hello PDF" in content
    assert "C1\tC2" in content
    assert "D1\tD2" in content


def test_parse_document_dispatches(tmp_path: Path) -> None:
    docx_path = tmp_path / "dispatch.docx"
    Document().save(docx_path)

    pdf_path = tmp_path / "dispatch.pdf"
    _build_pdf(pdf_path)

    assert parse_document(docx_path) == ""
    assert "Hello PDF" in parse_document(pdf_path)

    with pytest.raises(ValueError):
        parse_document(tmp_path / "unknown.txt")
