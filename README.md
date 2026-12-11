# PDF, image and DOCX to Markdown

A local converter for making scanned PDFs, photographs and Word documents usable as Markdown. It complements the lighter [pdf-docx-to-markdown](https://github.com/Budzogan/pdf-docx-to-markdown) project by adding on-device OCR and layout extraction. Document conversion takes place on your computer. Installing OCR dependencies and downloading model weights require an internet connection.

| Input | Processing |
| --- | --- |
| Digital PDF | Extracts embedded text, normally with PDFium, and writes original page numbers in Markdown comments |
| Scanned or mixed PDF | Uses Docling with RapidOCR on the CPU when automatic routing detects scanned content or OCR is requested |
| PNG, JPG, JPEG, TIFF, TIF, BMP, WebP | Uses Docling OCR and layout extraction |
| DOCX | Uses python-docx for document-body paragraphs, headings, basic lists, tables and inline images |

## Install

Python 3.11 or 3.12 is recommended. Run these commands from the repository root.

On Windows, put the files beside [CONVERT_TO_MARKDOWN.bat](CONVERT_TO_MARKDOWN.bat) and run it. The launcher creates a local `.venv` and installs the OCR-capable dependencies. If Python is missing, it tries to install Python 3.11 with Winget. Results go to `md_output\`.

For command-line setup, create a virtual environment with `python -m venv .venv`. Activate it with `source .venv/bin/activate` on Linux or macOS, `.venv\Scripts\Activate.ps1` in PowerShell, or `.venv\Scripts\activate.bat` in Command Prompt. Install one dependency set:

```bash
# Embedded PDF text and DOCX
python -m pip install -r requirements-text.txt

# All input types, including OCR
python -m pip install -r requirements.txt
```

Docling downloads OCR models on first use. While online, run `python prepare_models.py` to prefetch them into `docling_models/`. To reuse a cache elsewhere, set `DOCLING_ARTIFACTS_PATH` before running the converter.

## Convert

```bash
# One document, with output in md_output/ beside the script
python convert_to_markdown.py "report.pdf"

# A folder of inputs, with an explicit destination
python convert_to_markdown.py "./documents" "./converted"

# Replace existing Markdown only after conversion succeeds
python convert_to_markdown.py --overwrite "report.pdf"

# Force the OCR pipeline
python convert_to_markdown.py --pdf-ocr "scan.pdf"

# OCR the full page, including areas with existing text
python convert_to_markdown.py --force-full-ocr "scan.pdf"

# Extract embedded text only
python convert_to_markdown.py --pdf-text "report.pdf"
```

`--pdf-mode` also accepts `auto`, `text` and `ocr`. Use `--help` for flags and `--system-report` for CPU, memory and model cache information. With no input argument the converter scans its own folder. Folder mode is non-recursive and continues when an input fails. Same-stem inputs need separate destinations or a rename. Keep referenced `*_images` folders with the Markdown. A successful rerun can create a new image folder.

Existing Markdown is protected by default. Exit codes are `0` for success, `1` if conversion failed, `2` for invalid arguments and `130` for interruption.

## OCR limits

Automatic PDF detection checks every page for scans. For missed content on a mixed document, use `--pdf-ocr`. Use `--force-full-ocr` if OCR also needs to cover existing text areas. Extraction quality depends on scan quality and page layout.

The OCR path uses up to four CPU threads. It checks for at least 8 GiB reported RAM and 4 GiB available RAM, and limits PDFs to 150 MiB and 150 pages and images to 25 MiB. `--unsafe` bypasses those resource checks.

## Development

```bash
python -m pip install -r requirements-dev.txt
python -m pytest
```

The suite generates PDF and DOCX fixtures and substitutes the OCR path in routing tests. It can run without fetching model weights. With lightweight dependencies installed, `python -m unittest discover -s tests` is also available. [GitHub Actions](.github/workflows/test.yml) tests Ubuntu and Windows.

## Handover for the next AI

- The CLI entry is [convert_to_markdown.py](convert_to_markdown.py). The implementation lives in [scan_to_markdown_docling.py](scan_to_markdown_docling.py), with model prefetch in [prepare_docling_models.py](prepare_docling_models.py). The lightweight path keeps Docling imports lazy. Preserve that boundary when changing dependencies or imports.
- Protect existing Markdown, referenced images and staged conversion outputs through successful, failed and interrupted runs. Keep auto routing across all pages, explicit text/OCR overrides and same-stem conflict handling visible in the CLI tests.
- Start with [routing tests](tests/test_pdf_has_embedded_text.py), [CLI workflow tests](tests/test_cli_workflow.py), [import isolation](tests/test_import_isolation.py) and [Docling export tests](tests/test_docling_export.py). Changes that affect real OCR quality also need a focused run on a small synthetic or publicly shareable scan with the model cache set up. [736b5da](https://github.com/Budzogan/pdf-image-ocr-to-markdown/commit/736b5da3) is the baseline for the December routing and output-protection changes.
- For issue reports use a shareable sample, OS and Python version, exact command and output. [Report an issue](https://github.com/Budzogan/pdf-image-ocr-to-markdown/issues)

## License

The repository is [MIT licensed](LICENSE). Dependencies and model weights have separate licenses. [Docling documentation](https://docling-project.github.io/docling/)
