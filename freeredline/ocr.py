from __future__ import annotations

"""
OCR helpers with a simple on-disk cache.

We store OCR text outputs under `ocr_text/` (or a custom folder) so repeated
comparisons on the same scanned PDFs/images don't re-run OCR.
"""

import hashlib
import shutil
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class OcrResult:
    text: str
    text_path: Path


def ocr_image_file_cached(
    image_path: Path,
    *,
    ocr_dir: Path,
    lang: str,
) -> OcrResult:
    # Cache is keyed by absolute path + size + mtime to avoid stale results when a file changes.
    out_dir = _default_ocr_subdir(ocr_dir, image_path)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_txt = out_dir / "image.txt"
    if out_txt.exists():
        return OcrResult(text=out_txt.read_text(encoding="utf-8", errors="replace"), text_path=out_txt)

    text = _ocr_image_file(image_path, lang=lang)
    out_txt.write_text(text, encoding="utf-8")
    return OcrResult(text=text, text_path=out_txt)


def ocr_pdf_page_cached(
    pdf_path: Path,
    page_index_1based: int,
    *,
    ocr_dir: Path,
    lang: str,
    dpi: int,
) -> OcrResult:
    out_dir = _default_ocr_subdir(ocr_dir, pdf_path)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_txt = out_dir / f"page_{page_index_1based:04d}.txt"
    if out_txt.exists():
        return OcrResult(text=out_txt.read_text(encoding="utf-8", errors="replace"), text_path=out_txt)

    text = _ocr_pdf_page(pdf_path, page_index_1based=page_index_1based, lang=lang, dpi=dpi)
    out_txt.write_text(text, encoding="utf-8")
    return OcrResult(text=text, text_path=out_txt)


def _default_ocr_subdir(base_dir: Path, input_path: Path) -> Path:
    st = input_path.stat()
    key = f"{str(input_path.resolve())}|{st.st_size}|{st.st_mtime_ns}".encode("utf-8", errors="ignore")
    short = hashlib.sha1(key).hexdigest()[:12]
    safe_stem = "".join(ch if ch.isalnum() or ch in {"-", "_"} else "_" for ch in input_path.stem)[:60]
    return base_dir / f"{safe_stem}_{short}"


def _ocr_image_file(image_path: Path, *, lang: str) -> str:
    _ensure_tesseract()
    try:
        from PIL import Image
        import pytesseract
    except Exception as e:  # pragma: no cover
        raise RuntimeError(
            "OCR requires extra deps. Install: python -m pip install -e \".[ocr]\""
        ) from e

    with Image.open(str(image_path)) as img:
        # pytesseract calls the `tesseract` binary under the hood.
        return pytesseract.image_to_string(img, lang=lang)


def _ocr_pdf_page(pdf_path: Path, *, page_index_1based: int, lang: str, dpi: int) -> str:
    _ensure_tesseract()
    try:
        import fitz  # PyMuPDF
        from PIL import Image
        import pytesseract
    except Exception as e:  # pragma: no cover
        raise RuntimeError(
            "OCR for PDFs requires extra deps. Install: python -m pip install -e \".[ocr]\""
        ) from e

    doc = fitz.open(str(pdf_path))
    try:
        page = doc.load_page(page_index_1based - 1)
        # Render the page to an RGB bitmap, then OCR that.
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        return pytesseract.image_to_string(img, lang=lang)
    finally:
        doc.close()


def _ensure_tesseract() -> None:
    # Keep this check early so failures are actionable.
    if shutil.which("tesseract"):
        return
    raise RuntimeError(
        "tesseract OCR not found on PATH. Install Tesseract OCR (and language packs), then re-run."
    )
