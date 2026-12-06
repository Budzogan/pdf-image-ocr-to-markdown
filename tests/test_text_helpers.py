"""Markdown and text helper tests."""

import unittest

from scan_to_markdown_docling import _escape_markdown_cell, _normalize_pdf_text_to_markdown


class TextHelpersTests(unittest.TestCase):
    def test_normalize_pdf_text_to_markdown(self):
        self.assertEqual(_normalize_pdf_text_to_markdown("Hello   world\n\n  Next line  "), "Hello world\n\nNext line")
        self.assertEqual(_normalize_pdf_text_to_markdown("One\n\n\n"), "One")
        self.assertEqual(_normalize_pdf_text_to_markdown(""), "")
        self.assertEqual(_normalize_pdf_text_to_markdown(None), "")

    def test_escape_markdown_cell(self):
        self.assertEqual(_escape_markdown_cell(None), "")
        self.assertEqual(_escape_markdown_cell("a|b"), "a\\|b")
        self.assertEqual(_escape_markdown_cell("a\nb"), "a<br>b")
        self.assertEqual(_escape_markdown_cell("a\\b"), "a\\\\b")
        self.assertEqual(_escape_markdown_cell("  spaced  "), "spaced")
