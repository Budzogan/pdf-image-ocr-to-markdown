"""PDF routing tests using generated PDFs and a stubbed OCR pipeline."""

import ctypes
import io
import tempfile
import unittest
from contextlib import closing
from pathlib import Path
from unittest.mock import patch

import pypdfium2
import pypdfium2.raw as pdfium
from PIL import Image

import scan_to_markdown_docling as converter


def make_pdf(path, pages):
    with pypdfium2.PdfDocument.new() as pdf:
        for index, (text, scanned) in enumerate(pages):
            if scanned:
                scan_bytes = io.BytesIO()
                Image.new("RGB", (240, 240), "white").save(scan_bytes, format="PDF")
                with pypdfium2.PdfDocument(scan_bytes.getvalue()) as scan:
                    pdf.import_pages(scan)
                page = pdf[index]
            else:
                page = pdf.new_page(240, 240)
            with closing(page):
                if text:
                    obj = pdfium.FPDFPageObj_NewTextObj(pdf, b"Helvetica", 12)
                    encoded = ctypes.create_string_buffer((text + "\0").encode("utf-16-le"))
                    if not pdfium.FPDFText_SetText(obj, ctypes.cast(encoded, pdfium.FPDF_WIDESTRING)):
                        raise RuntimeError("Could not create fixture text")
                    pdfium.FPDFPageObj_Transform(obj, 1, 0, 0, 1, 20, 200)
                    page.insert_obj(pypdfium2.PdfObject(obj, pdf=pdf))
                    page.gen_content()
        pdf.save(path)


class PdfRoutingTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root / "sample.pdf"

    def test_short_text_and_blank_pages_stay_on_text_path(self):
        make_pdf(self.source, [("Hi", False), ("", False), ("End", False)])
        with patch.object(converter, "_run_ocr") as ocr:
            output = converter.convert_document_to_markdown(self.source)
        ocr.assert_not_called()
        self.assertEqual(Path(output).read_text(encoding="utf-8"), "<!-- Page 1 -->\n\nHi\n\n<!-- Page 3 -->\n\nEnd")

    def test_late_scanned_page_with_embedded_header_routes_to_ocr(self):
        make_pdf(self.source, [("Digital page", False)] * 6 + [("Page 7", True)])

        def write_ocr(source, output, images, unsafe, full_page):
            output.write_text("OCR output", encoding="utf-8")

        with patch.object(converter, "_run_ocr", side_effect=write_ocr) as ocr:
            output = converter.convert_document_to_markdown(self.source)

        ocr.assert_called_once()
        self.assertEqual(Path(output).read_text(encoding="utf-8"), "OCR output")

    def test_forced_text_and_full_page_ocr_override_auto_routing(self):
        make_pdf(self.source, [("Hi", False), ("", True)])
        output = converter.convert_document_to_markdown(self.source, self.root / "text", pdf_mode="text")
        self.assertIn("Hi", Path(output).read_text(encoding="utf-8"))

        def write_ocr(source, output, images, unsafe, full_page):
            self.assertTrue(full_page)
            output.write_text("OCR output", encoding="utf-8")

        with patch.object(converter, "_run_ocr", side_effect=write_ocr) as ocr:
            converter.convert_document_to_markdown(self.source, self.root / "ocr", force_full_ocr=True)
        ocr.assert_called_once()

    def test_forced_text_tries_pdfplumber_after_pdfium_failure(self):
        make_pdf(self.source, [("Hi", False)])
        with patch.object(converter, "_convert_pdf_with_pdfium", side_effect=RuntimeError("unreadable")):
            output = converter.convert_document_to_markdown(self.source, pdf_mode="text")
        self.assertIn("Hi", Path(output).read_text(encoding="utf-8"))
