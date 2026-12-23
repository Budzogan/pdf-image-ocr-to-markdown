"""Page-by-page OCR of mixed PDFs, with generated PDFs and a stubbed Docling."""

import os
import re
import subprocess
import sys
import tempfile
import unittest
from enum import Enum
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from PIL import Image

import scan_to_markdown_docling as converter
from test_pdf_has_embedded_text import make_pdf

ROOT = Path(__file__).resolve().parents[1]
DIGITAL = ("Digital text", False)
SCAN = ("", True)


class Status(Enum):
    SUCCESS = "success"
    PARTIAL_SUCCESS = "partial_success"


class FakeDocling:
    """Stand-in for DocumentConverter that records the requested pages."""

    def __init__(self):
        self.calls = []
        self.failing_page = None
        self.empty_pages = set()
        self.picture_pages = set()

    def convert(self, source, **options):
        self.calls.append(options)
        page = options.get("page_range", (0, 0))[0]
        text = "" if page in self.empty_pages else f"OCR of page {page}\n"

        pictures = []
        if page in self.picture_pages:
            pictures.append(
                SimpleNamespace(
                    prov=[SimpleNamespace(page_no=page)],
                    image=SimpleNamespace(uri=None),
                    get_image=lambda document: Image.new("RGB", (4, 4)),
                )
            )

        def export_to_markdown(image_mode):
            return text + "".join(f"\n![Image]({picture.image.uri.as_posix()})\n" for picture in pictures)

        return SimpleNamespace(
            status=Status.PARTIAL_SUCCESS if page == self.failing_page else Status.SUCCESS,
            errors=[],
            document=SimpleNamespace(pictures=pictures, export_to_markdown=export_to_markdown),
        )

    @property
    def pages(self):
        return [call["page_range"] for call in self.calls]


class PageOcrTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root / "sample.pdf"
        self.out = self.root / "out"
        self.docling = FakeDocling()

        modules = {
            "docling.datamodel.base_models": SimpleNamespace(ConversionStatus=Status),
            "docling_core.types.doc": SimpleNamespace(ImageRefMode=SimpleNamespace(REFERENCED="referenced")),
        }
        self.addCleanup(patch.stopall)
        patch.dict(sys.modules, modules).start()
        patch("importlib.util.find_spec", return_value=True).start()
        patch.object(converter, "_build_docling_converter", return_value=self.docling).start()
        self.guardrails = patch.object(
            converter,
            "_get_runtime_guardrails",
            return_value={"threads": 1, "cpu_warning": None, "available_ram_gb": 16.0},
        ).start()

    def convert(self, pages, **options):
        make_pdf(self.source, pages)
        return Path(converter.convert_document_to_markdown(self.source, self.out, **options))

    def test_only_scanned_pages_are_ocred_and_merged_in_page_order(self):
        output = self.convert([DIGITAL, SCAN, ("", False), SCAN, SCAN, DIGITAL])

        self.assertEqual(self.docling.pages, [(2, 2), (4, 4), (5, 5)])
        self.assertEqual(
            output.read_text(encoding="utf-8"),
            "<!-- Page 1 -->\n\nDigital text\n\n"
            "<!-- Page 2 -->\n\nOCR of page 2\n\n"
            "<!-- Page 4 -->\n\nOCR of page 4\n\n"
            "<!-- Page 5 -->\n\nOCR of page 5\n\n"
            "<!-- Page 6 -->\n\nDigital text",
        )
        self.assertEqual([path.name for path in self.out.iterdir()], ["sample.md"])

    def test_pictures_from_all_ocr_pages_are_published_with_the_markdown(self):
        self.docling.picture_pages = {2, 3}

        output = self.convert([DIGITAL, SCAN, SCAN])

        links = re.findall(r"!\[Image\]\((.+?)\)", output.read_text(encoding="utf-8"))
        self.assertEqual(len(links), 2)
        for link in links:
            self.assertTrue((self.out / link).is_file(), link)

    def test_page_with_no_ocr_result_gets_no_page_comment(self):
        self.docling.empty_pages = {2}

        output = self.convert([DIGITAL, SCAN])

        self.assertEqual(output.read_text(encoding="utf-8"), "<!-- Page 1 -->\n\nDigital text")

    def test_page_limit_counts_only_pages_that_need_ocr(self):
        with patch.object(converter, "SAFE_MAX_PDF_PAGES", 2):
            self.convert([DIGITAL] * 4 + [SCAN] * 2)

        self.assertEqual(self.docling.pages, [(5, 5), (6, 6)])
        # Docling would apply its own limit to the whole document.
        self.assertEqual({call["max_num_pages"] for call in self.docling.calls}, {sys.maxsize})

    def test_too_many_scanned_pages_are_rejected_unless_unsafe(self):
        with patch.object(converter, "SAFE_MAX_PDF_PAGES", 2):
            with self.assertRaisesRegex(RuntimeError, "3 pages that need OCR"):
                self.convert([SCAN] * 3)
            self.assertEqual(self.docling.calls, [])

            self.convert([SCAN] * 3, unsafe=True)

        self.assertEqual(len(self.docling.calls), 3)

    def test_file_size_and_ram_checks_still_apply(self):
        with patch.object(converter, "SAFE_MAX_PDF_MB", 0):
            with self.assertRaisesRegex(RuntimeError, "MB"):
                self.convert([DIGITAL, SCAN])
        self.guardrails.side_effect = RuntimeError("not enough RAM")
        with self.assertRaisesRegex(RuntimeError, "not enough RAM"):
            self.convert([DIGITAL, SCAN])
        self.assertEqual(self.docling.calls, [])

    def test_failure_on_one_page_leaves_existing_output_untouched(self):
        self.out.mkdir()
        target = self.out / "sample.md"
        target.write_text("Keep this", encoding="utf-8")
        self.docling.failing_page = 4

        with self.assertRaisesRegex(RuntimeError, "partial_success for sample.pdf page 4"):
            self.convert([DIGITAL, SCAN, DIGITAL, SCAN], overwrite=True)

        self.assertEqual(target.read_text(encoding="utf-8"), "Keep this")
        self.assertEqual(list(self.out.iterdir()), [target])

    def test_ocr_mode_still_sends_the_whole_document_to_docling(self):
        output = self.convert([DIGITAL, SCAN], pdf_mode="ocr")
        self.assertEqual(self.guardrails.call_args.kwargs["pages_in_one_call"], 2)

        self.assertEqual(len(self.docling.calls), 1)
        self.assertNotIn("page_range", self.docling.calls[0])
        self.assertEqual(output.read_text(encoding="utf-8"), "OCR of page 0\n")


class LargeDocumentRamTests(unittest.TestCase):
    def check(self, pages, free_gb, unsafe=False):
        memory = SimpleNamespace(total=16 * 1024**3, available=free_gb * 1024**3)
        with patch("psutil.virtual_memory", return_value=memory):
            converter._get_runtime_guardrails(unsafe=unsafe, pages_in_one_call=pages)

    def test_long_single_call_ocr_needs_six_gb_free(self):
        with self.assertRaisesRegex(RuntimeError, "76 pages.*at least 6 GB"):
            self.check(76, 5)
        self.check(75, 5)
        self.check(76, 6)
        self.check(76, 5, unsafe=True)
        self.check(None, 5)


class DigitalPdfImportTests(unittest.TestCase):
    def test_digital_pdf_converts_without_importing_docling(self):
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / "digital.pdf"
            make_pdf(source, [DIGITAL, ("", False)])
            code = (
                "import sys\n"
                "class Block:\n"
                "    def find_spec(self, name, path=None, target=None):\n"
                "        if name.split('.')[0].startswith('docling'):\n"
                "            raise AssertionError('imported ' + name)\n"
                "sys.meta_path.insert(0, Block())\n"
                "import scan_to_markdown_docling as converter\n"
                "converter.convert_document_to_markdown(sys.argv[1])\n"
            )
            result = subprocess.run(
                [sys.executable, "-c", code, str(source)],
                cwd=ROOT,
                capture_output=True,
                text=True,
                env={**os.environ, "PYTHONPATH": str(ROOT), "PYTHONUTF8": "1"},
            )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
