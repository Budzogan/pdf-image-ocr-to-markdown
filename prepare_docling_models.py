import argparse
from pathlib import Path

from scan_to_markdown_docling import MODEL_DIR


def main(argv=None):
    parser = argparse.ArgumentParser(description="Download the models used for local Docling OCR.")
    parser.add_argument("model_dir", nargs="?", type=Path, default=MODEL_DIR)
    args = parser.parse_args(argv)

    from docling.datamodel.pipeline_options import LayoutOptions
    from docling.models.stages.layout.layout_model import LayoutModel
    from docling.models.stages.ocr.rapid_ocr_model import RapidOcrModel
    from docling.models.stages.table_structure.table_structure_model import TableStructureModel

    model_dir = args.model_dir.expanduser().resolve()
    print(f"Preparing Docling models in {model_dir}")
    LayoutModel.download_models(
        local_dir=model_dir / LayoutOptions().model_spec.model_repo_folder,
        progress=True,
    )
    TableStructureModel.download_models(
        local_dir=model_dir / TableStructureModel._model_repo_folder,
        progress=True,
    )
    RapidOcrModel.download_models(
        backend="onnxruntime",
        local_dir=model_dir / RapidOcrModel._model_repo_folder,
        progress=True,
    )
    (model_dir / ".prepared").touch()
    print(f"Docling models are ready in {model_dir}")
