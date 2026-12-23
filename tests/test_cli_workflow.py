"""CLI and output regression tests with real DOCX files."""

import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from urllib.parse import unquote
from unittest.mock import patch

from docx import Document
from PIL import Image

import scan_to_markdown_docling as converter

SCRIPT = Path(converter.__file__).with_name("convert_to_markdown.py")


def make_docx(path, *paragraphs):
    document = Document()
    for paragraph in paragraphs:
        document.add_paragraph(paragraph)
    document.save(path)


class CliWorkflowTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.out = self.root / "out"

    def run_cli(self, *args):
        return subprocess.run(
            [sys.executable, str(SCRIPT), *map(str, args)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            env={**os.environ, "PYTHONUTF8": "1"},
        )

    def test_batch_continues_after_corrupt_file_and_rejects_name_collisions(self):
        (self.root / "00-corrupt.docx").write_bytes(b"invalid")
        make_docx(self.root / "Clash.docx", "Wrong artifact")
        (self.root / "clash.pdf").touch()
        (self.root / "fake.pdf").mkdir()
        make_docx(self.root / "valid.docx", "First paragraph.", "Second paragraph.")

        result = self.run_cli(self.root, self.out, "--overwrite")

        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        self.assertIn("00-corrupt.docx", result.stderr)
        self.assertIn("multiple inputs map", result.stderr)
        self.assertIn("1 converted, 0 skipped, 3 failed.", result.stdout)
        self.assertEqual([path.name for path in self.out.iterdir()], ["valid.md"])
        self.assertEqual(
            (self.out / "valid.md").read_text(encoding="utf-8"),
            "First paragraph.\n\nSecond paragraph.\n",
        )

    def test_batch_rerun_skips_existing_output(self):
        make_docx(self.root / "old.docx", "Old.")
        self.assertEqual(self.run_cli(self.root, self.out).returncode, 0)
        (self.out / "old.md").write_text("Edited by hand", encoding="utf-8")
        make_docx(self.root / "new.docx", "New.")

        result = self.run_cli(self.root, self.out)

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn("1 converted, 1 skipped, 0 failed.", result.stdout)
        self.assertEqual((self.out / "old.md").read_text(encoding="utf-8"), "Edited by hand")
        self.assertEqual((self.out / "new.md").read_text(encoding="utf-8"), "New.\n")

    def test_saves_without_hard_link_support(self):
        source = self.root / "report.docx"
        make_docx(source, "Content.")

        with patch.object(converter.os, "link", side_effect=OSError("unsupported")):
            output = converter.convert_document_to_markdown(source, self.out)

        self.assertEqual(Path(output).read_text(encoding="utf-8"), "Content.\n")
        self.assertEqual([path.name for path in self.out.iterdir()], ["report.md"])

    def test_fallback_never_replaces_a_file_created_during_conversion(self):
        source = self.root / "report.docx"
        make_docx(source, "Content.")
        target = self.out.resolve() / "report.md"

        def create_then_fail(staged, destination):
            target.write_text("Other run", encoding="utf-8")
            raise OSError("unsupported")

        with patch.object(converter.os, "link", side_effect=create_then_fail):
            with self.assertRaises(FileExistsError):
                converter.convert_document_to_markdown(source, self.out)

        self.assertEqual(target.read_text(encoding="utf-8"), "Other run")

    def test_existing_markdown_requires_overwrite(self):
        source = self.root / "report.docx"
        make_docx(source, "New content.")
        self.out.mkdir()
        target = self.out / "report.md"
        target.write_text("Keep this", encoding="utf-8")

        refused = self.run_cli(source, self.out)
        self.assertEqual(refused.returncode, 1)
        self.assertIn("--overwrite", refused.stderr)
        self.assertEqual(target.read_text(encoding="utf-8"), "Keep this")

        replaced = self.run_cli(source, "--overwrite", self.out)
        self.assertEqual(replaced.returncode, 0, replaced.stderr)
        self.assertEqual(target.read_text(encoding="utf-8"), "New content.\n")

    def test_failed_conversion_leaves_existing_output_intact(self):
        source = self.root / "report.jpg"
        source.touch()
        self.out.mkdir()
        target = self.out / "report.md"
        target.write_text("Keep this", encoding="utf-8")

        def fail_ocr(source, output, images, unsafe, full_page):
            output.write_text("Unfinished markdown", encoding="utf-8")
            images.mkdir()
            (images / "partial.png").touch()
            raise RuntimeError("conversion interrupted")

        with patch.object(converter, "_run_ocr", side_effect=fail_ocr):
            with self.assertRaisesRegex(RuntimeError, "conversion interrupted"):
                converter.convert_document_to_markdown(source, self.out, overwrite=True)

        self.assertEqual(target.read_text(encoding="utf-8"), "Keep this")
        self.assertEqual(list(self.out.iterdir()), [target])

    def test_docx_picture_links_resolve_for_names_with_spaces_and_parentheses(self):
        image = self.root / "test.png"
        Image.new("RGB", (16, 16)).save(image)
        source = self.root / "Meeting (draft).docx"
        document = Document()
        document.add_paragraph("Notes")
        document.add_picture(str(image))
        document.save(source)

        result = self.run_cli(source, self.out)
        self.assertEqual(result.returncode, 0, result.stderr)
        markdown = (self.out / "Meeting (draft).md").read_text(encoding="utf-8")
        image_link = markdown.split("](", 1)[1].split(")", 1)[0]
        self.assertIn("Meeting%20%28draft%29", image_link)
        self.assertEqual((self.out / unquote(image_link)).read_bytes(), image.read_bytes())
