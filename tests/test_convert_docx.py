"""python-docx conversion tests."""

import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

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

    def test_tracked_changes_and_content_controls_are_not_lost(self):
        def wrap(element, tag):
            wrapper = OxmlElement(tag)
            element.addprevious(wrapper)
            if tag == "w:sdt":
                content = OxmlElement("w:sdtContent")
                wrapper.append(content)
                content.append(element)
            else:
                wrapper.append(element)

        document = Document()
        paragraph = document.add_paragraph("Kept ")
        wrap(paragraph.add_run("inserted ")._r, "w:ins")
        wrap(paragraph.add_run("control")._r, "w:sdt")
        wrap(paragraph.add_run(" moved-away")._r, "w:moveFrom")
        wrap(document.add_paragraph("Block control")._p, "w:sdt")
        table = document.add_table(rows=2, cols=1)
        table.cell(0, 0).text = "Header"
        wrap(table.cell(1, 0).paragraphs[0].add_run("Cell insert")._r, "w:ins")
        wrap(table.rows[1]._tr, "w:sdt")

        self.assertEqual(
            self.convert(document),
            "Kept inserted control\n\nBlock control\n\n| Header |\n| --- |\n| Cell insert |\n",
        )

    def test_list_marker_follows_word_numbering(self):
        def add_item(document, text, num_id):
            paragraph = document.add_paragraph(text, style="List Paragraph")
            num_pr = paragraph._p.get_or_add_pPr().get_or_add_numPr()
            num_pr.get_or_add_ilvl().val = 0
            num_pr.get_or_add_numId().val = num_id

        def num_id_of(document, style):
            return document.styles[style].element.pPr.numPr.find(qn("w:numId")).val

        document = Document()
        add_item(document, "Numbered", num_id_of(document, "List Number"))
        add_item(document, "Bulleted", num_id_of(document, "List Bullet"))
        add_item(document, "Plain", 0)

        self.assertEqual(self.convert(document), "1. Numbered\n- Bulleted\n\nPlain\n")

    def convert(self, document):
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "sample.docx"
            document.save(source)
            return _convert_with_python_docx(source, Path(temp_dir) / "images")
