"""Export PowerPoint PPTX to PDF via Microsoft PowerPoint COM and render slide PNGs via PyMuPDF.

Uses native Microsoft PowerPoint on Windows (ppSaveAsPDF = 32) so Hebrew RTL
OpenXML paragraphs, right-to-left tables, Segoe UI glyphs, and Consolas Python
code render with exact PowerPoint fidelity.

Original module authored for Assignment 3. All code and comments are in English.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

import pymupdf
from pptx import Presentation

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import DELIVERABLES_DIR

PP_SAVE_AS_PDF = 32
PP_FIXED_FORMAT_TYPE_PDF = 2


def export_pptx_to_pdf(pptx_path: Path, pdf_path: Path) -> dict[str, Any]:
    """Export a PowerPoint .pptx file to .pdf via Windows COM automation without editing content."""
    import pythoncom
    import win32com.client

    pptx_abs = pptx_path.resolve()
    pdf_abs = pdf_path.resolve()
    if not pptx_abs.is_file():
        raise FileNotFoundError(f"Source PPTX not found: {pptx_abs}")

    pdf_abs.parent.mkdir(parents=True, exist_ok=True)
    if pdf_abs.exists():
        pdf_abs.unlink()

    expected_slides = len(Presentation(str(pptx_abs)).slides)

    pythoncom.CoInitialize()
    app = None
    pres = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        # Open read-only without flashing a visible presentation window
        pres = app.Presentations.Open(str(pptx_abs), ReadOnly=True, Untitled=False, WithWindow=False)
        pres.SaveAs(str(pdf_abs), PP_SAVE_AS_PDF)
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    if not pdf_abs.is_file() or pdf_abs.stat().st_size == 0:
        raise RuntimeError(f"PowerPoint COM export failed to produce PDF: {pdf_abs}")

    with pymupdf.open(str(pdf_abs)) as doc:
        pdf_pages = len(doc)

    if pdf_pages != expected_slides:
        raise RuntimeError(
            f"PDF page count ({pdf_pages}) does not match PPTX slide count ({expected_slides})."
        )

    return {
        "pptx_path": str(pptx_abs),
        "pdf_path": str(pdf_abs),
        "pdf_size_bytes": pdf_abs.stat().st_size,
        "pptx_slides": expected_slides,
        "pdf_pages": pdf_pages,
        "page_count_matches": pdf_pages == expected_slides,
        "export_method": "Microsoft PowerPoint COM (SaveAs ppSaveAsPDF=32)",
    }


def render_pdf_to_pngs(pdf_path: Path, render_dir: Path, zoom: float = 2.0) -> list[Path]:
    """Render every page of a PDF to PNG images for slide-by-slide visual inspection."""
    pdf_abs = pdf_path.resolve()
    render_dir.mkdir(parents=True, exist_ok=True)
    for old_png in render_dir.glob("slide_*.png"):
        old_png.unlink(missing_ok=True)

    outputs: list[Path] = []
    matrix = pymupdf.Matrix(zoom, zoom)
    with pymupdf.open(str(pdf_abs)) as doc:
        for idx, page in enumerate(doc, start=1):
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            out_png = render_dir / f"slide_{idx:02d}.png"
            pix.save(str(out_png))
            outputs.append(out_png)
    return outputs


def export_and_render(
    pptx_path: Path = DELIVERABLES_DIR / "four_levels_presentation.pptx",
    pdf_path: Path = DELIVERABLES_DIR / "four_levels_presentation.pdf",
    render_dir: Path = DELIVERABLES_DIR / "renders",
    zoom: float = 2.0,
) -> dict[str, Any]:
    """Export PPTX to PDF and render all pages to PNGs."""
    export_info = export_pptx_to_pdf(pptx_path, pdf_path)
    png_paths = render_pdf_to_pngs(pdf_path, render_dir, zoom=zoom)
    export_info["rendered_png_count"] = len(png_paths)
    export_info["render_dir"] = str(render_dir.resolve())
    return export_info


def main() -> int:
    parser = argparse.ArgumentParser(description="Export PPTX to PDF via PowerPoint COM and render PNG slides.")
    parser.add_argument("--pptx", type=Path, default=DELIVERABLES_DIR / "four_levels_presentation.pptx")
    parser.add_argument("--pdf", type=Path, default=DELIVERABLES_DIR / "four_levels_presentation.pdf")
    parser.add_argument("--render-dir", type=Path, default=DELIVERABLES_DIR / "renders")
    parser.add_argument("--zoom", type=float, default=2.0)
    args = parser.parse_args()

    info = export_and_render(args.pptx, args.pdf, args.render_dir, zoom=args.zoom)
    print(json.dumps(info, indent=2, ensure_ascii=False))
    return 0 if info["page_count_matches"] and info["rendered_png_count"] == info["pptx_slides"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
