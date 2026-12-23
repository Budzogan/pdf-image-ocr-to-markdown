import argparse
import inspect
from pathlib import Path

from scan_to_markdown_docling import MODEL_DIR


def main(argv=None):
    parser = argparse.ArgumentParser(description="Download the models used for local Docling OCR.")
    parser.add_argument("model_dir", nargs="?", type=Path, default=MODEL_DIR)
    args = parser.parse_args(argv)

    from docling.utils.model_downloader import download_models

    model_dir = args.model_dir.expanduser().resolve()
    print(f"Preparing Docling models in {model_dir}")

    # Which models exist differs between Docling releases, so switch off every
    # optional one and then enable the three the converter uses.
    parameters = inspect.signature(download_models).parameters
    options = {name: False for name in parameters if name.startswith("with_")}
    options.update(with_layout=True, with_tableformer=True, with_rapidocr=True)
    if "rapidocr_models" in parameters:
        options["rapidocr_models"] = ["onnxruntime:ch"]

    download_models(output_dir=model_dir, progress=True, **options)
    (model_dir / ".prepared").touch()
    print(f"Docling models are ready in {model_dir}")
