# PDF, image and DOCX to Markdown

A local converter for making scanned PDFs, photographs and Word documents usable as Markdown. It complements the lighter [pdf-docx-to-markdown](https://github.com/Budzogan/pdf-docx-to-markdown) project by adding on-device OCR and layout extraction. Document conversion takes place on your computer. Installing OCR dependencies and downloading model weights require an internet connection.

| Input | Processing |
| --- | --- |
| Digital PDF | Extracts embedded text, normally with PDFium, and writes original page numbers in Markdown comments |
| Scanned or mixed PDF | Uses Docling with RapidOCR on the CPU for the pages detected as scanned, and embedded text extraction for the rest. `--pdf-ocr` and `--force-full-ocr` send the whole document to Docling |
| PNG, JPG, JPEG, TIFF, TIF, BMP, WebP | Uses Docling OCR and layout extraction |
| DOCX | Uses python-docx for document-body paragraphs, headings, basic lists, tables and inline images. Tracked changes are read as accepted; text boxes are not extracted |

## Install

Python 3.10 or later is required; 3.11 or 3.12 is recommended. Run these commands from the repository root.

On Windows, put the files beside [CONVERT_TO_MARKDOWN.bat](CONVERT_TO_MARKDOWN.bat) and run it. The launcher creates a local `.venv` and installs the OCR-capable dependencies. If Python is missing, it tries to install Python 3.11 with Winget. Results go to `md_output\`.

For command-line setup, create a virtual environment with `python -m venv .venv`. Activate it with `source .venv/bin/activate` on Linux or macOS, `.venv\Scripts\Activate.ps1` in PowerShell, or `.venv\Scripts\activate.bat` in Command Prompt. Install one dependency set:

```bash
# Embedded PDF text and DOCX
python -m pip install -r requirements-text.txt

# All input types, including OCR
python -m pip install -r requirements.txt
```

Docling downloads its layout, table and OCR models on first use, from Hugging Face and ModelScope. To fetch them in advance, run `python prepare_models.py` while online; it saves them in `docling_models/`. To reuse a cache elsewhere, set `DOCLING_ARTIFACTS_PATH` before running the converter.

### Linux

You need Python 3.10 or later, about 3 GB of free disk space for the libraries and models, and 8 GB of RAM for OCR. There is no launcher script, so run these steps in order.

```bash
# 1. System packages (Ubuntu and Debian)
sudo apt update && sudo apt install git python3-venv

# 2. Get the code
git clone https://github.com/Budzogan/pdf-image-ocr-to-markdown.git
cd pdf-image-ocr-to-markdown

# 3. Create and activate a virtual environment
python3 -m venv .venv
source .venv/bin/activate

# 4. Install the CPU build of PyTorch first. The converter does not use a GPU,
#    and the default build adds several GB of NVIDIA libraries.
python -m pip install torch torchvision --index-url https://download.pytorch.org/whl/cpu

# 5. Install the converter's libraries
python -m pip install -r requirements.txt

# 6. Download the OCR models (optional; otherwise downloaded on first use)
python prepare_models.py

# 7. Convert
python convert_to_markdown.py "report.pdf"
```

The result is saved in `md_output/`. In a new terminal, run `source .venv/bin/activate` from the project folder again before converting. For embedded PDF text and DOCX only, skip steps 4 and 6 and install `requirements-text.txt` in step 5.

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

`--pdf-mode` also accepts `auto`, `text` and `ocr`. Use `--help` for flags and `--system-report` for CPU, memory and model cache information. With no input argument the converter scans its own folder. Folder mode is non-recursive, continues when an input fails, and skips inputs whose Markdown already exists (use `--overwrite` to convert them again). Same-stem inputs need separate destinations or a rename. Keep referenced `*_images` folders with the Markdown. A successful rerun can create a new image folder.

Existing Markdown is protected by default. Exit codes are `0` for success, `1` if conversion failed, `2` for invalid arguments and `130` for interruption.

## Automatic PDF handling

Automatic mode checks every page and runs OCR only on those that look scanned: pages with images or vector graphics but no embedded text, and pages with under 100 characters of text and an image covering at least half the page. The results are merged in page order, with a `<!-- Page N -->` comment before each page that has content. Each scanned page is converted on its own, so a paragraph or table that continues onto the next page stays split. If OCR fails on any page, the whole conversion fails and existing output is left unchanged. A PDF with no text and no scanned pages produces an empty Markdown file and a warning.

For content that automatic detection misses, use `--pdf-ocr`. Use `--force-full-ocr` if OCR also needs to cover existing text areas. Extraction quality depends on scan quality and page layout.

## Pictures

Pictures that Docling detects are saved at 144 dpi in the `*_images` folder and linked from the Markdown.

## OCR limits

The OCR path uses up to four CPU threads. It checks for at least 8 GiB reported RAM and 4 GiB available RAM, and limits PDFs to 150 MiB and 150 OCR pages and images to 25 MiB. In automatic mode only the scanned pages count towards the page limit; with `--pdf-ocr` or `--force-full-ocr` every page counts. `--unsafe` bypasses those resource checks.

Docling keeps page renders in memory until a conversion call ends. Automatic mode converts one PDF page per call, but `--pdf-ocr` and `--force-full-ocr` hold every page at once. In a test with 150 scanned A4 pages, one such conversion peaked at about 4.7 GiB of memory with picture export and 3.4 GiB without. Safe mode therefore requires 6 GiB of free RAM, not 4, when more than 75 pages go to Docling in one call.

## Development

```bash
python -m pip install -r requirements-dev.txt
python -m pytest
```

The suite generates PDF and DOCX fixtures and substitutes the OCR path in routing tests. It can run without fetching model weights, and tests that need Docling are skipped when it is not installed. CI installs only the lightweight dependencies, so it does not run real OCR. With lightweight dependencies installed, `python -m unittest discover -s tests` is also available. [GitHub Actions](.github/workflows/test.yml) tests Ubuntu and Windows.

For issue reports use a shareable sample, OS and Python version, exact command and output. [Report an issue](https://github.com/Budzogan/pdf-image-ocr-to-markdown/issues)

## License

The repository is [MIT licensed](LICENSE). Dependencies and model weights have separate licenses. [Docling documentation](https://docling-project.github.io/docling/)
