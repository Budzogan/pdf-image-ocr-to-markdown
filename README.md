# PDF, image and DOCX to Markdown

Convert documents to Markdown on your computer. Digital PDFs use PDFium and
Word files use python-docx. Scanned PDFs, mixed PDFs and images can use Docling
with RapidOCR on the CPU. **Your documents stay on your machine.** Installing
OCR dependencies and downloading model weights requires internet access.

| Input | What you get |
| --- | --- |
| Digital PDF | Extracted text with original page numbers in Markdown comments |
| Scanned or mixed PDF | OCR and layout extraction with Docling |
| PNG, JPG, JPEG, TIFF, TIF, BMP, WebP | OCR and layout extraction with Docling |
| DOCX | Paragraphs, headings, basic lists, tables and inline images |

## Install

Python 3.11 or 3.12 is recommended. Run these commands from the repository folder.

**Windows double-click setup.** Put your files beside `CONVERT_TO_MARKDOWN.bat`
and run it. The launcher creates a local `.venv`, installs the OCR-capable
dependencies and runs the converter. If Python is missing, it tries to install
Python 3.11 through Winget. Results go to `md_output\`.

**Command-line setup.** Create a virtual environment on Windows, macOS or Linux.

```bash
python -m venv .venv
```

Activate it with `source .venv/bin/activate` on macOS/Linux,
`.venv\Scripts\Activate.ps1` in PowerShell, or
`.venv\Scripts\activate.bat` in Command Prompt.

Install the dependencies for your files:

```bash
# Digital PDFs and DOCX only
python -m pip install -r requirements-text.txt

# PDFs, DOCX and local OCR for scans and images
python -m pip install -r requirements.txt
```

Docling downloads models when you first use OCR. To prefetch the models into
this repository's `docling_models` folder while online, run
`python prepare_models.py`. For a model folder prepared elsewhere, set
`DOCLING_ARTIFACTS_PATH` to that folder before running the converter.

## Convert

```bash
# One document, using the default md_output folder beside the script
python convert_to_markdown.py "report.pdf"

# A folder of documents and a custom destination
python convert_to_markdown.py "./documents" "./converted"

# Replace existing Markdown after conversion succeeds
python convert_to_markdown.py --overwrite "report.pdf"

# Force OCR when automatic detection misses scanned content
python convert_to_markdown.py --pdf-ocr "scan.pdf"

# OCR the full page, including any areas with existing text
python convert_to_markdown.py --force-full-ocr "scan.pdf"

# Extract embedded text only
python convert_to_markdown.py --pdf-text "report.pdf"
```

With no input argument, the converter processes supported files beside the
script. Folder conversion is non-recursive and continues after an individual
file fails. If two inputs would produce the same Markdown filename, convert them
to separate destinations. Existing Markdown is protected by default. Keep any
exported `*_images` folders alongside the Markdown that references them.
Re-conversion can produce a new image folder.

Use `--help` for all options and `--system-report` for available memory and OCR
threads. The converter returns exit code 1 if any conversion fails, 2 for invalid
arguments and 130 after Ctrl+C.

## OCR limits

Automatic PDF detection checks every page for signs that OCR is needed. It can
miss a scan with substantial embedded text or an unusual layout. Use
`--pdf-ocr` if content is missing in automatic mode, or `--force-full-ocr` if
Docling also misses part of the page. Digital PDF extraction preserves text
rather than complex page layout. OCR quality depends on scan clarity, language
and document layout. DOCX conversion covers the document body and basic formatting.

OCR runs with up to four CPU threads. It requires at least 8 GiB reported RAM
and 4 GiB available RAM by default. The OCR path also limits PDFs to 150 MiB and
150 pages, and images to 25 MiB. `--unsafe` bypasses those limits.

## Contribute

```bash
python -m pip install -r requirements-dev.txt
python -m pytest
```

The test suite uses generated PDF and DOCX files and stubs OCR routing, so it
runs without downloading OCR models. With the lightweight dependencies installed,
you can also run it with `python -m unittest discover -s tests`. For a bug report, include your operating
system, Python version, the command and its output. If you can reproduce it
with a public or synthetic document, attach that sample.

[Report a bug or suggest an improvement](https://github.com/Budzogan/pdf-image-ocr-to-markdown/issues)

This repository is [MIT licensed](LICENSE). Dependencies and model weights have
their own licenses. [Docling documentation](https://docling-project.github.io/docling/).
