"""Utilities to extract text and tables from DOCX and PDF files."""
from __future__ import annotations

import argparse
from pathlib import Path
from typing import Iterable, List

import pdfplumber
from docx import Document
from docx.document import Document as _Document
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table, _Cell, _Row
from docx.text.paragraph import Paragraph


def iter_block_items(parent: _Document | _Cell | _Row) -> Iterable[Paragraph | Table]:
    """Yield paragraphs and tables in document order for a given parent.

    The implementation mirrors the approach recommended in the python-docx
    documentation, ensuring that tables appear in their original position
    relative to paragraphs.
    """

    if isinstance(parent, _Document):
        parent_elm = parent.element.body
    elif isinstance(parent, _Cell):
        parent_elm = parent._tc
    elif isinstance(parent, _Row):
        parent_elm = parent._tr
    else:
        raise TypeError(f"Unsupported parent type: {type(parent)!r}")

    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def extract_docx(path: Path) -> str:
    """Extract text and tables from a DOCX file.

    The output preserves the order in which paragraphs and tables appear,
    with table rows rendered as tab-separated values.
    """

    document = Document(path)
    lines: List[str] = []

    for block in iter_block_items(document):
        if isinstance(block, Paragraph):
            text = block.text
            if text:
                lines.append(text)
        elif isinstance(block, Table):
            for row in block.rows:
                cells = [cell.text.strip() for cell in row.cells]
                lines.append("\t".join(cells))
            lines.append("")

    return "\n".join(lines).strip()


def extract_pdf(path: Path) -> str:
    """Extract text and tables from a PDF file.

    Tables are rendered as tab-separated rows. Text and tables are grouped
    by page to make the output easier to navigate.
    """

    lines: List[str] = []
    with pdfplumber.open(path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            page_text = page.extract_text() or ""
            if page_text.strip():
                lines.append(f"[Page {page_number} text]")
                lines.extend(page_text.strip().splitlines())
                lines.append("")

            tables = page.extract_tables() or []
            for table_index, table in enumerate(tables, start=1):
                lines.append(f"[Page {page_number} table {table_index}]")
                for row in table:
                    cells = [cell.strip() if cell else "" for cell in row]
                    lines.append("\t".join(cells))
                lines.append("")

    return "\n".join(line for line in lines if line.strip() or line == "").strip()


def parse_document(path: Path) -> str:
    """Parse a DOCX or PDF file and return extracted content as text."""

    if not path.exists():
        raise FileNotFoundError(path)

    suffix = path.suffix.lower()
    if suffix == ".docx":
        return extract_docx(path)
    if suffix == ".pdf":
        return extract_pdf(path)

    raise ValueError(f"Unsupported file type: {suffix}")


def write_output(content: str, output_path: Path) -> None:
    """Write extracted content to a UTF-8 encoded text file."""

    output_path.write_text(content, encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract text and tables from DOCX or PDF files and save to a .txt file.",
    )
    parser.add_argument("input", type=Path, help="Path to a .docx or .pdf file")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Optional path to the output .txt file (defaults to the input name with .txt)",
    )
    args = parser.parse_args()

    input_path: Path = args.input
    output_path: Path = args.output or input_path.with_suffix(".txt")

    content = parse_document(input_path)
    write_output(content, output_path)
    print(f"Extracted content written to {output_path}")


if __name__ == "__main__":
    main()
