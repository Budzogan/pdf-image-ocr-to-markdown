"""Check the Docling result and output contracts without loading OCR models."""

import sys
import unittest
from enum import Enum
from importlib.util import find_spec
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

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


class DoclingExportTests(unittest.TestCase):
    def setUp(self):
        modules = {
            "docling.datamodel.base_models": SimpleNamespace(ConversionStatus=Status),
            "docling_core.types.doc": SimpleNamespace(ImageRefMode=SimpleNamespace(REFERENCED="referenced")),
        }
        self.addCleanup(patch.stopall)
        patch.dict(sys.modules, modules).start()
        self.document = Mock()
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

    def test_writes_relative_image_paths(self):
        self.export()

        self.document.save_as_markdown.assert_called_once_with(
            Path("staging/scan.md"),
            artifacts_dir=Path("scan_images"),
            image_mode="referenced",
        )

    def test_partial_conversion_fails_before_markdown_export(self):
        self.result.status = Status.PARTIAL_SUCCESS
        self.result.errors = ["Page 2 failed"]

        with self.assertRaisesRegex(RuntimeError, "partial_success.*Page 2 failed"):
            self.export()

        self.document.save_as_markdown.assert_not_called()
