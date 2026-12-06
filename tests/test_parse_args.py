"""CLI argument parsing tests."""

import io
import unittest
from contextlib import redirect_stderr
from pathlib import Path

from scan_to_markdown_docling import OUTPUT_DIR, _parse_args


class ParseArgsTests(unittest.TestCase):
    def test_defaults(self):
        args = _parse_args([])
        self.assertIsNone(args.input_path)
        self.assertEqual(args.output_dir, OUTPUT_DIR)
        self.assertEqual(args.pdf_mode, "auto")
        self.assertFalse(args.overwrite)

    def test_legacy_pdf_mode_options(self):
        for flags, mode in [
            (["--pdf-text"], "text"),
            (["--pdf-ocr"], "ocr"),
            (["--pdf-mode", "TEXT"], "text"),
            (["--pdf-mode=ocr"], "ocr"),
        ]:
            with self.subTest(flags=flags):
                self.assertEqual(_parse_args(flags).pdf_mode, mode)

    def test_options_between_positionals(self):
        args = _parse_args(["report.pdf", "--overwrite", "--unsafe", "--force-full-ocr", "out"])
        self.assertEqual(args.input_path, "report.pdf")
        self.assertEqual(args.output_dir, Path("out"))
        self.assertTrue(args.overwrite)
        self.assertTrue(args.unsafe)
        self.assertTrue(args.force_full_ocr)

    def test_usage_errors_exit_with_code_two(self):
        for flags in [
            ["--pdf-mode"],
            ["--pdf-mode=unknown"],
            ["--overwrit"],
            ["input.pdf", "output", "unexpected"],
            ["--force-full-ocr", "--pdf-text"],
        ]:
            with self.subTest(flags=flags), redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as exc:
                _parse_args(flags)
            self.assertEqual(exc.exception.code, 2)
