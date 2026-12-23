"""Check the Docling result and output contracts without loading OCR models."""

import sys
import tempfile
import unittest
from enum import Enum
from importlib.util import find_spec
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch
from urllib.parse import unquote

from PIL import Image

import scan_to_markdown_docling as converter


class Status(Enum):
    SUCCESS = "success"
    PARTIAL_SUCCESS = "partial_success"


@unittest.skipUnless(find_spec("docling"), "Docling is not installed")
class DoclingPipelineOptionsTests(unittest.TestCase):
    def test_pictures_are_generated_for_pdfs_and_images(self):
        from docling.datamodel.base_models import InputFormat

        with patch.dict(converter._DOCLING_CONVERTER_CACHE, clear=True):
            backend = converter._build_docling_converter(threads=1)

        for input_format in (InputFormat.PDF, InputFormat.IMAGE):
            options = backend.format_to_options[input_format].pipeline_options
            self.assertTrue(options.generate_picture_images)


@unittest.skipUnless(find_spec("docling_core"), "Docling is not installed")
class PictureSavingTests(unittest.TestCase):
    def test_short_picture_names_with_links_that_resolve(self):
        from docling_core.types.doc import (
            BoundingBox,
            DoclingDocument,
            ImageRef,
            ImageRefMode,
            ProvenanceItem,
            Size,
        )

        document = DoclingDocument(name="scan")
        document.add_page(page_no=7, size=Size(width=100, height=100))
        document.add_picture(
            image=ImageRef.from_pil(Image.new("RGB", (8, 8)), dpi=72),
            prov=ProvenanceItem(page_no=7, bbox=BoundingBox(l=0, t=0, r=8, b=8), charspan=(0, 0)),
        )

        with tempfile.TemporaryDirectory() as temp:
            images = Path(temp) / "Meeting (draft) #1_images"
            converter._save_pictures(document, images)
            markdown = document.export_to_markdown(image_mode=ImageRefMode.REFERENCED)
            link = markdown.split("](", 1)[1].split(")", 1)[0]

            self.assertEqual([path.name for path in images.iterdir()], ["page7_1.png"])
            self.assertTrue((Path(temp) / unquote(link)).is_file(), link)


class DoclingExportTests(unittest.TestCase):
    def setUp(self):
        modules = {
            "docling.datamodel.base_models": SimpleNamespace(ConversionStatus=Status),
            "docling_core.types.doc": SimpleNamespace(ImageRefMode=SimpleNamespace(REFERENCED="referenced")),
        }
        self.addCleanup(patch.stopall)
        patch.dict(sys.modules, modules).start()
        self.document = Mock(pictures=[])
        self.document.export_to_markdown.return_value = "Markdown"
        self.result = SimpleNamespace(status=Status.SUCCESS, errors=[], document=self.document)
        backend = Mock()
        backend.convert.return_value = self.result
        patch.object(converter, "_build_docling_converter", return_value=backend).start()

    def export(self):
        converter._convert_with_docling(
            Path("scan.pdf"),
            Path("staging/scan.md"),
            Path("staging/scan_images"),
            threads=1,
            unsafe=False,
            force_full_ocr=False,
            total_pages=2,
        )

    def test_exports_markdown_with_referenced_pictures(self):
        with patch.object(Path, "write_text") as write_text:
            self.export()

        self.document.export_to_markdown.assert_called_once_with(image_mode="referenced")
        write_text.assert_called_once_with("Markdown", encoding="utf-8")

    def test_partial_conversion_fails_before_markdown_export(self):
        self.result.status = Status.PARTIAL_SUCCESS
        self.result.errors = ["Page 2 failed"]

        with self.assertRaisesRegex(RuntimeError, "partial_success.*Page 2 failed"):
            self.export()

        self.document.export_to_markdown.assert_not_called()
