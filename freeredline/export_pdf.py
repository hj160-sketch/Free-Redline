from __future__ import annotations

"""
PDF export support.

Internally we render a DOCX redline (with Word-style shading/strike/underline),
then convert it to PDF. There isn't a fully cross-platform, dependency-free way
to produce a "Word-like" PDF, so we support two common routes:

1) Windows + Microsoft Word via docx2pdf
2) LibreOffice (soffice) in headless mode
"""

import shutil
import subprocess
from pathlib import Path


def docx_to_pdf(docx_path: Path, pdf_path: Path) -> None:
    """
    Best-effort DOCX -> PDF conversion.

    - On Windows with MS Word installed: uses docx2pdf if available.
    - Otherwise tries LibreOffice (soffice) if available.
    """
    docx_path = Path(docx_path)
    pdf_path = Path(pdf_path)
    pdf_path.parent.mkdir(parents=True, exist_ok=True)

    # Route 1: docx2pdf (requires Word on Windows).
    try:
        from docx2pdf import convert  # type: ignore

        convert(str(docx_path), str(pdf_path))
        if not pdf_path.exists():
            raise RuntimeError("docx2pdf did not produce output PDF.")
        return
    except Exception:
        pass

    # Route 2: LibreOffice headless conversion.
    soffice = shutil.which("soffice")
    if soffice:
        # LibreOffice writes PDF into outdir with same stem.
        outdir = pdf_path.parent
        subprocess.run(
            [
                soffice,
                "--headless",
                "--nologo",
                "--nofirststartwizard",
                "--convert-to",
                "pdf",
                "--outdir",
                str(outdir),
                str(docx_path),
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        produced = outdir / f"{docx_path.stem}.pdf"
        if produced.exists():
            if produced.resolve() != pdf_path.resolve():
                produced.replace(pdf_path)
            return
        raise RuntimeError("LibreOffice conversion did not produce output PDF.")

    raise RuntimeError(
        "PDF export requires either:\n"
        "- Windows + MS Word + docx2pdf (pip install .[pdf])\n"
        "- or LibreOffice (soffice) on PATH\n"
    )
