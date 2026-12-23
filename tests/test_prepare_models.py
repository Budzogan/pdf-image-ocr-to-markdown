"""Model preparation must only request what the converter uses."""

import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import prepare_docling_models


class PrepareModelsTests(unittest.TestCase):
    def run_main(self, download_models):
        module = SimpleNamespace(download_models=download_models)
        with tempfile.TemporaryDirectory() as temp:
            with patch.dict(sys.modules, {"docling.utils.model_downloader": module}):
                prepare_docling_models.main([temp])
            self.assertTrue((Path(temp) / ".prepared").is_file())

    def test_requests_only_the_models_the_converter_uses(self):
        calls = []

        def download_models(
            output_dir=None, *, progress=False, with_layout=True, with_tableformer=True,
            with_code_formula=True, with_rapidocr=True, rapidocr_models=None,
        ):
            calls.append((with_layout, with_tableformer, with_code_formula, with_rapidocr, rapidocr_models))

        self.run_main(download_models)

        self.assertEqual(calls, [(True, True, False, True, ["onnxruntime:ch"])])

    def test_works_with_a_downloader_that_cannot_select_ocr_models(self):
        calls = []

        def download_models(
            output_dir=None, *, progress=False, with_layout=True, with_tableformer=True, with_rapidocr=True,
        ):
            calls.append(output_dir)

        self.run_main(download_models)

        self.assertEqual(len(calls), 1)
