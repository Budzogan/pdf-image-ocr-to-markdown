"""python-docx conversion tests."""

import tempfile
import unittest
from pathlib import Path

from docx import Document

from scan_to_markdown_docling import _convert_with_python_docx


class DocxConversionTests(unittest.TestCase):
    def test_heading_paragraph_list_and_table(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            folder = Path(temp_dir)
            src = folder / "sample.docx"
            doc = Document()
            doc.add_heading("Hello Heading", level=1)
            doc.add_paragraph("A normal paragraph.")
            doc.add_paragraph("First item.", style="List Number")
            doc.add_paragraph("Second item.", style="List Number")
            table = doc.add_table(rows=2, cols=2)
            table.cell(0, 0).text = "H1"
            table.cell(0, 1).text = "H2"
            table.cell(1, 0).text = "A"
            table.cell(1, 1).text = "B"
            doc.save(src)

            md = _convert_with_python_docx(src, folder / "sample_images")

        self.assertIn("# Hello Heading\n\nA normal paragraph.", md)
        self.assertIn("\n\n1. First item.\n1. Second item.\n\n", md)
        self.assertIn("| H1 | H2 |\n| --- | --- |\n| A | B |", md)
