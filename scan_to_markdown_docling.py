import argparse
import logging
import os
import re
import shutil
import sys
import threading
import time
from collections import Counter
from contextlib import closing, contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import quote
from uuid import uuid4

SUPPORTED_EXTENSIONS = {
    ".bmp",
    ".docx",
    ".jpeg",
    ".jpg",
    ".pdf",
    ".png",
    ".tif",
    ".tiff",
    ".webp",
}
IMAGE_EXTENSIONS = {".bmp", ".jpeg", ".jpg", ".png", ".tif", ".tiff", ".webp"}
SCRIPT_DIR = Path(__file__).parent
OUTPUT_DIR = SCRIPT_DIR / "md_output"
MODEL_DIR = SCRIPT_DIR / "docling_models"
DISPLAY_SCRIPT_NAME = "convert_to_markdown.py"

MIN_TOTAL_RAM_GB = 8
MIN_AVAILABLE_RAM_GB = 4
# One Docling call keeps every page render, so long documents need more free RAM.
LARGE_OCR_PAGES = 75
LARGE_OCR_MIN_AVAILABLE_RAM_GB = 6
LOW_RAM_WARNING_GB = 8
SAFE_MAX_PDF_MB = 150
SAFE_MAX_PDF_PAGES = 150
SAFE_MAX_IMAGE_MB = 25
SCAN_IMAGE_MIN_PAGE_FRACTION = 0.5
SCAN_IMAGE_MIN_TEXT_CHARS = 100
LOW_CPU_WARNING_THREADS = 4
_DOCLING_CONVERTER_CACHE = {}


class _DoclingProgressMonitor:
    _PAGE_PROGRESS_RE = re.compile(r"Finished converting pages (\d+)/(\d+)")

    def __init__(self, total_pages=None):
        self.total_pages = total_pages
        self.pages_done = 0
        self.stage = "starting"
        self._lock = threading.Lock()
        self._stop_event = threading.Event()
        self._thread = None
        self._start_time = None
        self._line_length = 0
        self._logger_states = []
        self._handler = self._build_handler()

    def _build_handler(self):
        monitor = self

        class ProgressHandler(logging.Handler):
            def emit(self, record):
                message = record.getMessage()
                match = monitor._PAGE_PROGRESS_RE.search(message)
                if not match:
                    return

                pages_done = int(match.group(1))
                total_pages = int(match.group(2))
                with monitor._lock:
                    monitor.pages_done = pages_done
                    monitor.total_pages = total_pages
                    monitor.stage = "processing"

        handler = ProgressHandler()
        handler.setLevel(logging.DEBUG)
        return handler

    def start(self):
        self._start_time = time.monotonic()
        for logger_name in ("docling.pipeline.base_pipeline", "RapidOCR", "onnxruntime"):
            logger = logging.getLogger(logger_name)
            handler_levels = [handler.level for handler in logger.handlers]
            self._logger_states.append(
                (logger, logger.level, logger.propagate, logger.disabled, handler_levels)
            )
            if logger_name == "docling.pipeline.base_pipeline":
                logger.setLevel(logging.DEBUG)
                logger.addHandler(self._handler)
            else:
                logger.setLevel(logging.WARNING)
                logger.disabled = True
                for handler in logger.handlers:
                    handler.setLevel(logging.WARNING)

        self._thread = threading.Thread(target=self._render_loop, daemon=True)
        self._thread.start()

    def stop(self, success=True):
        with self._lock:
            if success:
                self.stage = "done"
                if self.total_pages and self.pages_done < self.total_pages:
                    self.pages_done = self.total_pages
            else:
                self.stage = "failed"

        self._stop_event.set()
        if self._thread is not None:
            self._thread.join(timeout=2)

        self._print_line(final=True)
        if self._line_length:
            sys.stdout.write("\n")
            sys.stdout.flush()

        for logger, level, propagate, disabled, handler_levels in self._logger_states:
            if logger is logging.getLogger("docling.pipeline.base_pipeline"):
                logger.removeHandler(self._handler)
            logger.setLevel(level)
            logger.propagate = propagate
            logger.disabled = disabled
            for handler, handler_level in zip(logger.handlers, handler_levels):
                handler.setLevel(handler_level)

    def _render_loop(self):
        while not self._stop_event.wait(0.5):
            self._print_line(final=False)

    def _print_line(self, final=False):
        with self._lock:
            elapsed = 0 if self._start_time is None else int(time.monotonic() - self._start_time)
            mins, secs = divmod(elapsed, 60)
            timer = f"{mins:02d}:{secs:02d}"

            if self.total_pages:
                percent = 100 if final and self.stage == "done" else min(
                    99, int((self.pages_done / self.total_pages) * 100)
                )
                label = self.stage.capitalize()
                line = (
                    f"  Progress: {percent:3d}% ({self.pages_done}/{self.total_pages} pages) "
                    f"| {label} | Elapsed {timer}"
                )
            else:
                label = self.stage.capitalize()
                suffix = " | Complete" if final and self.stage == "done" else ""
                line = f"  Progress: working | {label} | Elapsed {timer}{suffix}"

        padded = line.ljust(self._line_length)
        self._line_length = max(self._line_length, len(line))
        sys.stdout.write("\r" + padded)
        sys.stdout.flush()


@contextmanager
def _docling_progress(total_pages=None):
    if not sys.stdout.isatty():
        yield
        return

    monitor = _DoclingProgressMonitor(total_pages=total_pages)
    monitor.start()
    success = False
    try:
        yield
        success = True
    finally:
        monitor.stop(success=success)


def convert_document_to_markdown(
    input_path,
    output_dir=None,
    unsafe=False,
    force_full_ocr=False,
    pdf_mode="auto",
    overwrite=False,
):
    source = Path(input_path).expanduser().absolute()
    if not source.exists():
        raise FileNotFoundError(f"Input does not exist: {source}")
    if not source.is_file():
        raise ValueError(f"Input is not a file: {source}")

    suffix = source.suffix.lower()
    if suffix not in SUPPORTED_EXTENSIONS:
        raise ValueError(f"Unsupported file type: {suffix or '(no extension)'}")

    target_dir = Path(output_dir).expanduser().resolve() if output_dir else source.parent
    md_path = target_dir / f"{source.stem}.md"
    if md_path.is_symlink() or (md_path.exists() and not md_path.is_file()):
        raise FileExistsError(f"Output is not a regular file: {md_path}")
    if md_path.exists() and not overwrite:
        raise FileExistsError(f"Output already exists: {md_path}. Use --overwrite to replace it.")
    target_dir.mkdir(parents=True, exist_ok=True)

    print(f"\nConverting {source.name} ({source.stat().st_size / (1024 * 1024):.2f} MB)")
    started = time.monotonic()
    with TemporaryDirectory(prefix=".convert-", dir=target_dir) as temporary_dir:
        staging_dir = Path(temporary_dir)
        staged_md = staging_dir / md_path.name
        # A new asset path keeps previously exported Markdown and concurrent runs intact.
        assets_name = f"{source.stem}-{uuid4().hex[:12]}_images"
        staged_assets = staging_dir / assets_name
        published_assets = target_dir / assets_name

        if suffix == ".docx":
            print("  Extracting DOCX with python-docx...")
            staged_md.write_text(_convert_with_python_docx(source, staged_assets), encoding="utf-8")
        elif suffix == ".pdf":
            _convert_pdf(source, staged_md, staged_assets, unsafe, force_full_ocr, pdf_mode)
        else:
            _run_ocr(source, staged_md, staged_assets, unsafe, force_full_ocr)

        if staged_assets.is_dir() and any(staged_assets.iterdir()):
            staged_assets.rename(published_assets)
        try:
            if overwrite:
                staged_md.replace(md_path)
            else:
                _publish_new_file(staged_md, md_path)
        except OSError:
            if published_assets.is_dir():
                shutil.rmtree(published_assets)
            raise

    print(f"  Saved {md_path} ({time.monotonic() - started:.1f}s)")
    return str(md_path)


def _publish_new_file(staged, target):
    """Move staged output into place without ever replacing an existing file."""
    try:
        # A hard link is atomic and fails if the target exists.
        os.link(staged, target)
        return
    except FileExistsError:
        raise
    except OSError:
        pass  # exFAT, FAT32 and some network shares have no hard links.

    created = False
    try:
        with staged.open("rb") as reader, target.open("xb") as writer:
            created = True
            shutil.copyfileobj(reader, writer)
    except BaseException:
        if created:
            target.unlink(missing_ok=True)
        raise


def _convert_pdf(source, md_path, images_dir, unsafe, force_full_ocr, pdf_mode):
    if pdf_mode not in {"auto", "text", "ocr"}:
        raise ValueError(f"Unsupported PDF mode: {pdf_mode}")
    if pdf_mode == "text" and force_full_ocr:
        raise ValueError("Text mode cannot be combined with --force-full-ocr.")

    if pdf_mode == "text":
        markdown = _convert_pdf_with_text_extractors(source)
        if not markdown:
            raise ValueError("No embedded text could be extracted. Use --pdf-ocr for scans.")
        md_path.write_text(markdown, encoding="utf-8")
        return

    if pdf_mode == "auto" and not force_full_ocr:
        try:
            pages, scanned = _read_pdf_pages(source, detect_scans=True)
        except Exception as exc:
            print(f"  PDFium could not read {source.name}: {exc}", file=sys.stderr)
        else:
            if scanned:
                pages.update(_run_ocr_pages(source, scanned, md_path, images_dir, unsafe))
            elif pages:
                print("  Extractor: PDFium")
            else:
                print("  No text or scanned pages found. The Markdown is empty; try --pdf-ocr.")
            md_path.write_text(_join_pages(pages), encoding="utf-8")
            return

    _run_ocr(source, md_path, images_dir, unsafe, force_full_ocr)


def _require_docling():
    from importlib.util import find_spec

    if find_spec("docling") is None:
        raise RuntimeError("OCR needs Docling. Install it with python -m pip install -r requirements.txt.")


def _run_ocr(source, md_path, images_dir, unsafe, force_full_ocr):
    _require_docling()
    total_pages = _preflight_source(source, unsafe=unsafe)
    runtime = _get_runtime_guardrails(unsafe=unsafe, pages_in_one_call=total_pages)
    print("  Processing with Docling OCR...")
    _print_runtime_status(runtime)
    _convert_with_docling(
        source, md_path, images_dir, runtime["threads"], unsafe, force_full_ocr, total_pages
    )


def _run_ocr_pages(source, page_numbers, md_path, images_dir, unsafe):
    """OCR the listed pages of a PDF and return {page number: markdown}."""
    _require_docling()
    _preflight_source(source, unsafe=unsafe, ocr_page_count=len(page_numbers))
    runtime = _get_runtime_guardrails(unsafe=unsafe)
    print(f"  Processing {len(page_numbers)} scanned page(s) with Docling OCR...")
    _print_runtime_status(runtime)

    pages = {}
    # One call per page: within a single call Docling can join a paragraph
    # across pages, which would lose the page boundary.
    for position, number in enumerate(page_numbers, start=1):
        print(f"  OCR page {number} ({position}/{len(page_numbers)})")
        # Staged beside md_path so relative image links stay the same.
        page_md = md_path.with_name(f"page-{number}.md")
        _convert_with_docling(
            source, page_md, images_dir, runtime["threads"], unsafe, False, None, page_number=number
        )
        markdown = page_md.read_text(encoding="utf-8").strip()
        page_md.unlink()
        if markdown:
            pages[number] = markdown
    return pages


def _get_runtime_guardrails(unsafe=False, pages_in_one_call=None):
    import psutil

    vm = psutil.virtual_memory()
    total_ram_gb = vm.total / (1024**3)
    available_ram_gb = vm.available / (1024**3)
    cpu_count = os.cpu_count() or 2
    threads = max(1, min(4, cpu_count // 2 or 1))
    cpu_warning = None

    if cpu_count <= LOW_CPU_WARNING_THREADS:
        cpu_warning = (
            f"Only {cpu_count} CPU thread(s) detected. OCR should still work, "
            "but it may run noticeably slower on this system."
        )

    if total_ram_gb < MIN_TOTAL_RAM_GB and not unsafe:
        raise RuntimeError(
            f"This system has {total_ram_gb:.1f} GB RAM. "
            f"At least {MIN_TOTAL_RAM_GB} GB is recommended for the Docling OCR mode. "
            "Use --unsafe only if you accept the risk."
        )

    if available_ram_gb < MIN_AVAILABLE_RAM_GB and not unsafe:
        raise RuntimeError(
            f"Only {available_ram_gb:.1f} GB RAM is free. OCR safe mode needs at least "
            f"{MIN_AVAILABLE_RAM_GB} GB free. Close other apps or use --unsafe."
        )

    large = pages_in_one_call is not None and pages_in_one_call > LARGE_OCR_PAGES
    if large and available_ram_gb < LARGE_OCR_MIN_AVAILABLE_RAM_GB and not unsafe:
        raise RuntimeError(
            f"Only {available_ram_gb:.1f} GB RAM is free. OCR of {pages_in_one_call} pages in one run "
            f"needs at least {LARGE_OCR_MIN_AVAILABLE_RAM_GB} GB free. Close other apps or use --unsafe."
        )

    if available_ram_gb < LOW_RAM_WARNING_GB:
        threads = max(1, min(2, threads))

    return {
        "threads": threads,
        "cpu_count": cpu_count,
        "cpu_warning": cpu_warning,
        "total_ram_gb": total_ram_gb,
        "available_ram_gb": available_ram_gb,
    }


def _preflight_source(source, unsafe=False, ocr_page_count=None):
    size_mb = source.stat().st_size / (1024 * 1024)
    suffix = source.suffix.lower()

    if suffix in IMAGE_EXTENSIONS:
        if size_mb > SAFE_MAX_IMAGE_MB and not unsafe:
            raise RuntimeError(
                f"{source.name} is {size_mb:.1f} MB. "
                f"Safe mode blocks image files over {SAFE_MAX_IMAGE_MB} MB. "
                "Use --unsafe to override."
            )
        return

    if suffix != ".pdf":
        return

    if size_mb > SAFE_MAX_PDF_MB and not unsafe:
        raise RuntimeError(
            f"{source.name} is {size_mb:.1f} MB. "
            f"Safe mode blocks PDFs over {SAFE_MAX_PDF_MB} MB. "
            "Use --unsafe to override."
        )

    if ocr_page_count is None:
        page_count, what = _get_pdf_page_count(source), "pages"
    else:
        page_count, what = ocr_page_count, "pages that need OCR"
    if page_count > SAFE_MAX_PDF_PAGES and not unsafe:
        raise RuntimeError(
            f"{source.name} has {page_count} {what}. "
            f"Safe mode blocks OCR of more than {SAFE_MAX_PDF_PAGES} pages. "
            "Use --unsafe to override."
        )

    return page_count


def _get_pdf_page_count(source):
    import pypdfium2

    with pypdfium2.PdfDocument(source) as pdf:
        return len(pdf)


def _page_looks_scanned(page, text):
    from pypdfium2.raw import FPDF_PAGEOBJ_IMAGE, FPDF_PAGEOBJ_PATH, FPDF_PAGEOBJ_SHADING

    if not text:
        # A genuinely blank page can be skipped. Image and vector pages need OCR.
        content_types = (FPDF_PAGEOBJ_IMAGE, FPDF_PAGEOBJ_PATH, FPDF_PAGEOBJ_SHADING)
        return next(page.get_objects(filter=content_types), None) is not None

    if len(" ".join(text.split())) >= SCAN_IMAGE_MIN_TEXT_CHARS:
        return False

    x0, y0, x1, y1 = page.get_bbox()
    page_area = (x1 - x0) * (y1 - y0)
    for image in page.get_objects(filter=(FPDF_PAGEOBJ_IMAGE,)):
        left, bottom, right, top = image.get_bounds()
        width = max(0, min(right, x1) - max(left, x0))
        height = max(0, min(top, y1) - max(bottom, y0))
        if page_area > 0 and width * height >= SCAN_IMAGE_MIN_PAGE_FRACTION * page_area:
            return True

    return False


def _convert_pdf_with_text_extractors(source):
    try:
        markdown = _convert_pdf_with_pdfium(source)
    except Exception as exc:
        print(f"  PDFium could not read {source.name}: {exc}", file=sys.stderr)
    else:
        if markdown:
            print("  Extractor: PDFium")
            return markdown

    markdown = _convert_pdf_with_pdfplumber(source)
    if markdown:
        print("  Extractor: pdfplumber")
    return markdown


def _convert_pdf_with_pdfium(source):
    pages, _ = _read_pdf_pages(source)
    return _join_pages(pages)


def _read_pdf_pages(source, detect_scans=False):
    """Return ({page number: embedded text}, [page numbers that need OCR])."""
    import pypdfium2

    pages = {}
    scanned = []
    with pypdfium2.PdfDocument(source) as pdf:
        for number, page in enumerate(pdf, start=1):
            with closing(page), closing(page.get_textpage()) as text_page:
                text = _normalize_pdf_text_to_markdown(text_page.get_text_bounded())
                if detect_scans and _page_looks_scanned(page, text):
                    scanned.append(number)
                elif text:
                    pages[number] = text

    return pages, scanned


def _join_pages(pages):
    return "\n\n".join(f"<!-- Page {number} -->\n\n{pages[number]}" for number in sorted(pages))


def _convert_pdf_with_pdfplumber(source):
    import pdfplumber

    md_lines = []
    with pdfplumber.open(str(source)) as pdf:
        for page_index, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            page_markdown = _normalize_pdf_text_to_markdown(text)
            if page_markdown:
                if md_lines:
                    md_lines.append("")
                md_lines.append(f"<!-- Page {page_index} -->")
                md_lines.append("")
                md_lines.append(page_markdown)
    return "\n".join(md_lines).strip()


def _normalize_pdf_text_to_markdown(text):
    if not text:
        return ""

    normalized_lines = []
    for raw_line in text.splitlines():
        line = re.sub(r"\s+", " ", raw_line).strip()
        if not line:
            if normalized_lines and normalized_lines[-1] != "":
                normalized_lines.append("")
            continue
        normalized_lines.append(line)

    while normalized_lines and normalized_lines[-1] == "":
        normalized_lines.pop()

    return "\n".join(normalized_lines).strip()


def _build_docling_converter(threads, force_full_ocr=False):
    cache_key = (threads, force_full_ocr)
    cached = _DOCLING_CONVERTER_CACHE.get(cache_key)
    if cached is not None:
        return cached

    from docling.datamodel.accelerator_options import AcceleratorDevice, AcceleratorOptions
    from docling.datamodel.base_models import InputFormat
    from docling.datamodel.pipeline_options import PdfPipelineOptions, RapidOcrOptions
    from docling.document_converter import DocumentConverter, ImageFormatOption, PdfFormatOption

    pipeline_options = PdfPipelineOptions()
    if not os.environ.get("DOCLING_ARTIFACTS_PATH") and (MODEL_DIR / ".prepared").is_file():
        pipeline_options.artifacts_path = MODEL_DIR
    pipeline_options.enable_remote_services = False
    pipeline_options.do_ocr = True
    pipeline_options.do_code_enrichment = False
    pipeline_options.do_formula_enrichment = False
    pipeline_options.do_picture_description = False
    pipeline_options.do_picture_classification = False
    pipeline_options.do_chart_extraction = False
    pipeline_options.generate_page_images = False
    pipeline_options.generate_picture_images = True
    # 144 dpi pictures. Docling keeps page renders until a conversion call ends.
    pipeline_options.images_scale = 2.0
    pipeline_options.ocr_options = RapidOcrOptions(backend="onnxruntime", force_full_page_ocr=force_full_ocr)
    pipeline_options.accelerator_options = AcceleratorOptions(
        num_threads=threads,
        device=AcceleratorDevice.CPU,
    )

    converter = DocumentConverter(
        allowed_formats=[InputFormat.IMAGE, InputFormat.PDF],
        format_options={
            InputFormat.PDF: PdfFormatOption(pipeline_options=pipeline_options),
            InputFormat.IMAGE: ImageFormatOption(pipeline_options=pipeline_options),
        },
    )
    _DOCLING_CONVERTER_CACHE[cache_key] = converter
    return converter


def _convert_with_docling(
    source, md_path, images_dir, threads, unsafe, force_full_ocr, total_pages, page_number=None
):
    from docling.datamodel.base_models import ConversionStatus
    from docling_core.types.doc import ImageRefMode

    converter = _build_docling_converter(threads=threads, force_full_ocr=force_full_ocr)
    limited_pdf = source.suffix.lower() == ".pdf" and not unsafe
    name = source.name
    limits = {
        "max_num_pages": SAFE_MAX_PDF_PAGES if limited_pdf else sys.maxsize,
        "max_file_size": SAFE_MAX_PDF_MB * 1024 * 1024 if limited_pdf else sys.maxsize,
    }
    if page_number is not None:
        # Docling compares max_num_pages with the whole document, not page_range.
        # The OCR page limit has already been checked by _preflight_source.
        limits.update(max_num_pages=sys.maxsize, page_range=(page_number, page_number))
        name = f"{source.name} page {page_number}"

    with _docling_progress(total_pages=total_pages):
        result = converter.convert(str(source), raises_on_error=False, **limits)
        if result.status != ConversionStatus.SUCCESS:
            details = "; ".join(str(error) for error in result.errors[:3])
            message = f"Docling reported {result.status.value} for {name}."
            raise RuntimeError(f"{message} {details}".rstrip())

    _save_pictures(result.document, images_dir)
    md_path.write_text(
        result.document.export_to_markdown(image_mode=ImageRefMode.REFERENCED), encoding="utf-8"
    )


def _save_pictures(document, images_dir):
    """Save pictures under short names and point the document at them.

    Docling's own export uses 81-character names, which can push a path past
    the 260-character limit on Windows.
    """
    for index, picture in enumerate(document.pictures, start=1):
        image = picture.get_image(document)
        if image is None:
            continue
        # The page number keeps names unique across page-by-page calls.
        page = picture.prov[0].page_no if picture.prov else 0
        name = f"page{page}_{index}.png"
        images_dir.mkdir(exist_ok=True)
        image.save(images_dir / name, format="PNG")
        picture.image.uri = Path(images_dir.name) / name


def _convert_with_python_docx(source, images_dir):
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(str(source))
    _accept_docx_revisions_and_unwrap(doc.element.body)
    numbering = _get_docx_numbering(doc)
    md_lines = []
    heading_map = {"Title": "# ", "Subtitle": "## "}
    heading_map.update({f"Heading {level}": "#" * level + " " for level in range(1, 7)})

    image_map = {}
    for rel in doc.part.rels.values():
        if rel.reltype != RELATIONSHIP_TYPE.IMAGE or rel.is_external:
            continue
        extension = Path(str(rel.target_part.partname)).suffix
        img_filename = f"img_{len(image_map) + 1}{extension}"
        images_dir.mkdir(parents=True, exist_ok=True)
        (images_dir / img_filename).write_bytes(rel.target_part.blob)
        image_map[rel.rId] = img_filename

    in_list = False
    for element in doc.element.body:
        if element.tag == qn("w:p"):
            para = Paragraph(element, doc)
            content = _extract_docx_paragraph_content(para, images_dir.name, image_map).strip()
            if not content:
                continue

            style = para.style
            style_name = style.name if style else ""
            style_id = style.style_id if style else ""
            heading = heading_map.get(style_name, "")
            num_pr = element.find(f"./{qn('w:pPr')}/{qn('w:numPr')}")
            num_id = num_pr.find(qn("w:numId")) if num_pr is not None else None
            num_id = num_id.get(qn("w:val")) if num_id is not None else None
            # numId 0 is how Word switches numbering off for a paragraph.
            is_list = (
                not heading
                and num_id != "0"
                and (num_pr is not None or style_id.startswith(("ListBullet", "ListNumber")))
            )
            if md_lines and not (in_list and is_list):
                md_lines.append("")

            if is_list:
                ilvl = num_pr.find(qn("w:ilvl")) if num_pr is not None else None
                level = int(ilvl.get(qn("w:val"), 0)) if ilvl is not None else 0
                number_format = _get_docx_number_format(numbering, num_id, str(level))
                if number_format is None:
                    number_format = "decimal" if style_id.startswith("ListNumber") else "bullet"
                marker = "-" if number_format in ("bullet", "none") else "1."
                md_lines.append(f"{'    ' * level}{marker} {content}")
            else:
                md_lines.append(f"{heading}{content}")
            in_list = is_list

        elif element.tag == qn("w:tbl"):
            rows = Table(element, doc).rows
            if not rows:
                continue
            if md_lines:
                md_lines.append("")
            header = [_escape_markdown_cell(cell.text) for cell in rows[0].cells]
            md_lines.append("| " + " | ".join(header) + " |")
            md_lines.append("| " + " | ".join(["---"] * len(header)) + " |")
            for row in rows[1:]:
                cells = [_escape_markdown_cell(cell.text) for cell in row.cells]
                md_lines.append("| " + " | ".join(cells) + " |")
            in_list = False

    return "\n".join(md_lines) + "\n" if md_lines else ""


def _accept_docx_revisions_and_unwrap(body):
    """Edit the in-memory XML so python-docx sees the document's current text.

    python-docx skips anything inside content controls, tracked insertions and
    similar wrappers, so lift their children up and drop deleted content.
    """
    from docx.oxml.ns import qn

    removed = {qn("w:del"), qn("w:moveFrom")}
    wrappers = {qn(f"w:{name}") for name in ("sdt", "ins", "moveTo", "smartTag", "customXml", "fldSimple")}
    properties = {qn(f"w:{name}") for name in ("sdtPr", "sdtEndPr", "smartTagPr", "customXmlPr", "fldData")}

    # Reverse document order handles nested wrappers from the inside out.
    for element in reversed(list(body.iter())):
        parent = element.getparent()
        if element.tag in removed:
            parent.remove(element)
        elif element.tag in wrappers:
            children = []
            for child in element:
                if child.tag == qn("w:sdtContent"):
                    children.extend(child)
                elif child.tag not in properties:
                    children.append(child)
            for child in children:
                element.addprevious(child)
            parent.remove(element)


def _get_docx_numbering(doc):
    from docx.opc.constants import RELATIONSHIP_TYPE

    try:
        return doc.part.part_related_by(RELATIONSHIP_TYPE.NUMBERING).element
    except KeyError:
        return None


def _get_docx_number_format(numbering, num_id, level):
    """Return Word's number format for a list level, or None if it is not defined."""
    from docx.oxml.ns import qn

    if numbering is None or num_id is None:
        return None

    def find_by(parent, tag, attribute, value):
        return next((item for item in parent.findall(qn(tag)) if item.get(qn(attribute)) == value), None)

    num = find_by(numbering, "w:num", "w:numId", num_id)
    if num is None:
        return None

    definition = None
    override = find_by(num, "w:lvlOverride", "w:ilvl", level)
    if override is not None:
        definition = override.find(qn("w:lvl"))
    if definition is None:
        reference = num.find(qn("w:abstractNumId"))
        if reference is None:
            return None
        abstract = find_by(numbering, "w:abstractNum", "w:abstractNumId", reference.get(qn("w:val")))
        if abstract is None:
            return None
        definition = find_by(abstract, "w:lvl", "w:ilvl", level)
    if definition is None:
        return None

    number_format = definition.find(qn("w:numFmt"))
    return number_format.get(qn("w:val")) if number_format is not None else None


def _extract_docx_paragraph_content(para, images_name, image_map):
    from docx.oxml.ns import qn
    from docx.text.run import Run

    parts = []
    for item in para.iter_inner_content():
        if not isinstance(item, Run):
            parts.append(item.text)
            continue
        if item.text:
            parts.append(item.text)

        for blip in item._element.findall(".//" + qn("a:blip")):
            img_filename = image_map.get(blip.get(qn("r:embed")))
            if img_filename:
                rel_path = quote(f"{images_name}/{img_filename}")
                parts.append(f" ![{img_filename}]({rel_path}) ")

    return "".join(parts)


def _escape_markdown_cell(cell):
    if cell is None:
        return ""

    text = str(cell).replace("\r\n", "\n").replace("\r", "\n").strip()
    text = text.replace("\\", "\\\\")
    text = text.replace("\n", "<br>")
    text = text.replace("|", "\\|")
    return text


def _print_system_report():
    runtime = _get_runtime_guardrails(unsafe=True)
    print(f"CPU threads   : {runtime['cpu_count']}")
    print(f"Total RAM     : {runtime['total_ram_gb']:.1f} GB")
    print(f"Available RAM : {runtime['available_ram_gb']:.1f} GB")
    print(f"OCR threads   : {runtime['threads']}")
    model_path = os.environ.get("DOCLING_ARTIFACTS_PATH")
    if not model_path:
        model_path = MODEL_DIR if (MODEL_DIR / ".prepared").is_file() else "Docling default cache"
    print(f"Model cache   : {model_path}")
    if runtime["cpu_warning"]:
        print(f"CPU note      : {runtime['cpu_warning']}")


def _print_runtime_status(runtime):
    print(
        "  Safe mode: CPU-only, "
        f"{runtime['threads']} threads, "
        f"{runtime['available_ram_gb']:.1f} GB RAM free"
    )
    if runtime["cpu_warning"]:
        print(f"  CPU note : {runtime['cpu_warning']}")
    print("  Stop     : Press Ctrl+C to cancel if it is too slow")


def _parse_args(argv):
    parser = argparse.ArgumentParser(
        prog=DISPLAY_SCRIPT_NAME,
        description="Convert PDFs, images and DOCX files to Markdown locally.",
        allow_abbrev=False,
    )
    parser.add_argument("input_path", nargs="?", help="file or folder (default: this script's folder)")
    parser.add_argument(
        "output_dir", nargs="?", type=Path, default=OUTPUT_DIR, help="output folder (default: md_output)"
    )
    parser.add_argument("--system-report", action="store_true", help="show CPU, memory and model cache information")
    parser.add_argument("--unsafe", action="store_true", help="bypass OCR memory, size and page limits")
    parser.add_argument("--overwrite", action="store_true", help="replace existing Markdown after a successful conversion")
    parser.add_argument("--force-full-ocr", action="store_true", help="use OCR on the entire page")
    parser.add_argument(
        "--pdf-mode", type=str.lower, choices=("auto", "text", "ocr"), default="auto",
        help="choose PDF processing mode",
    )
    parser.add_argument("--pdf-text", dest="pdf_mode", action="store_const", const="text", help="alias for --pdf-mode text")
    parser.add_argument("--pdf-ocr", dest="pdf_mode", action="store_const", const="ocr", help="alias for --pdf-mode ocr")
    args = parser.parse_intermixed_args(argv)
    if args.pdf_mode == "text" and args.force_full_ocr:
        parser.error("--force-full-ocr conflicts with text PDF mode")
    return args


def _convert_file(source, args):
    try:
        convert_document_to_markdown(
            source,
            args.output_dir,
            unsafe=args.unsafe,
            force_full_ocr=args.force_full_ocr,
            pdf_mode=args.pdf_mode,
            overwrite=args.overwrite,
        )
    except Exception as exc:
        print(f"ERROR: {source.name}: {exc}", file=sys.stderr)
        return False

    return True


def main(argv=None):
    args = _parse_args(sys.argv[1:] if argv is None else argv)
    if args.system_report:
        _print_system_report()
        return 0

    source = Path(args.input_path).expanduser() if args.input_path else SCRIPT_DIR
    if not source.is_dir():
        return 0 if _convert_file(source, args) else 1

    files = sorted(
        (file for file in source.iterdir() if file.is_file() and file.suffix.lower() in SUPPORTED_EXTENSIONS),
        key=lambda file: (file.name.casefold(), file.name),
    )
    if not files:
        print(f"No supported files found in {source}")
        return 0

    output_names = Counter(file.stem.casefold() for file in files)
    converted = 0
    skipped = 0
    for file in files:
        if output_names[file.stem.casefold()] > 1:
            print(
                f"ERROR: {file.name}: multiple inputs map to the same Markdown name. "
                "Convert them to separate folders.",
                file=sys.stderr,
            )
            continue
        existing = Path(args.output_dir).expanduser() / f"{file.stem}.md"
        if not args.overwrite and existing.is_file() and not existing.is_symlink():
            print(f"Skipped {file.name}: {existing.name} already exists. Use --overwrite to replace it.")
            skipped += 1
            continue
        converted += _convert_file(file, args)

    failed = len(files) - converted - skipped
    print(f"\n{converted} converted, {skipped} skipped, {failed} failed.")
    return 1 if failed else 0
