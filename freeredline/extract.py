from __future__ import annotations

import csv
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import Path

from .docx_revision import docx_xml_to_text


@dataclass(frozen=True)
class DocxStyledBlock:
    text: str
    style_signature: str


def extract_blocks(
    path: str,
    *,
    ocr: str = "auto",  # "auto" | "off" | "on"
    ocr_dir: str = "ocr_text",
    ocr_lang: str = "eng",
    ocr_dpi: int = 300,
    ocr_min_chars: int = 20,
    docx_revision: str = "final",  # "final" | "original"
) -> list[str]:
    # Central extractor used by CLI/GUI. We keep "blocks" as simple strings so
    # the diff layer can stay format-agnostic.
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".docx":
        return extract_docx_blocks(p, revision=docx_revision)
    if ext == ".pdf":
        return extract_pdf_blocks(
            p,
            ocr=ocr,
            ocr_dir=Path(ocr_dir),
            ocr_lang=ocr_lang,
            ocr_dpi=ocr_dpi,
            ocr_min_chars=ocr_min_chars,
        )
    if ext == ".txt":
        return extract_txt_blocks(p)
    if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        return extract_excel_blocks(p)
    if ext == ".csv":
        return extract_csv_blocks(p)
    if ext in {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}:
        return extract_image_blocks(p, ocr=ocr, ocr_dir=Path(ocr_dir), ocr_lang=ocr_lang)
    if ext == ".xls":
        raise ValueError("Unsupported file type: .xls (please convert to .xlsx)")
    raise ValueError(f"Unsupported file type: {p.suffix}")


def extract_txt_blocks(path: Path) -> list[str]:
    text = path.read_text(encoding="utf-8", errors="replace")
    blocks = [b.rstrip() for b in text.splitlines()]
    return _normalize_blocks(blocks)


def extract_csv_blocks(path: Path) -> list[str]:
    # CSV is treated as a single-sheet spreadsheet; each non-empty row is a block.
    blocks: list[str] = ["[Sheet CSV]"]
    rows = _read_csv_rows(path)
    for row_index, row in enumerate(rows, start=1):
        cells = [_excel_cell_to_text(v) for v in row]
        cells = _trim_trailing_empty_cells(cells)
        if not any(cells):
            continue
        blocks.append(f"R{row_index}\t" + "\t".join(cells))
    return _normalize_blocks(blocks)


def extract_excel_blocks(path: Path) -> list[str]:
    # Represent each worksheet as block lines:
    #   [Sheet <name>]
    #   R<row_no>\t<cell1>\t<cell2>...
    # This keeps row context while remaining compatible with existing diff/render pipeline.
    try:
        from openpyxl import load_workbook
    except Exception as e:  # pragma: no cover
        raise RuntimeError("Excel support requires openpyxl. Install: python -m pip install -e .") from e

    wb = load_workbook(filename=str(path), read_only=True, data_only=False)
    blocks: list[str] = []
    try:
        for ws in wb.worksheets:
            blocks.append(f"[Sheet {ws.title}]")
            for row_index, row in enumerate(ws.iter_rows(values_only=True), start=1):
                cells = [_excel_cell_to_text(v) for v in row]
                cells = _trim_trailing_empty_cells(cells)
                if not any(cells):
                    continue
                blocks.append(f"R{row_index}\t" + "\t".join(cells))
    finally:
        wb.close()

    return _normalize_blocks(blocks)


def extract_docx_blocks(path: Path, *, revision: str = "final") -> list[str]:
    from docx import Document
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(str(path))
    blocks: list[str] = []

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            para = Paragraph(child, doc)
            # Parse underlying XML so Track Changes can be interpreted as Final/Original.
            blocks.append(docx_xml_to_text(para._p.xml, revision=revision))
        elif isinstance(child, CT_Tbl):
            table = Table(child, doc)
            for row in table.rows:
                cell_texts: list[str] = []
                for cell in row.cells:
                    # A cell contains multiple paragraphs; keep them together.
                    parts = [docx_xml_to_text(p._p.xml, revision=revision) for p in cell.paragraphs]
                    cell_texts.append(" ".join(" ".join(parts).split()))
                cells = cell_texts
                blocks.append("\t".join(cells))
        else:
            continue

    return _normalize_blocks(blocks)


def extract_docx_styled_blocks(path: Path, *, revision: str = "final") -> list[DocxStyledBlock]:
    # DOCX extractor that keeps paragraph text plus a compact style fingerprint.
    # Used for optional "format-change highlight" detection.
    from docx import Document
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(str(path))
    blocks: list[DocxStyledBlock] = []

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            para = Paragraph(child, doc)
            text = docx_xml_to_text(para._p.xml, revision=revision)
            sig = _paragraph_style_signature(para)
            blocks.append(DocxStyledBlock(text=text, style_signature=sig))
            continue

        if isinstance(child, CT_Tbl):
            table = Table(child, doc)
            for row in table.rows:
                cell_texts: list[str] = []
                cell_sigs: list[str] = []
                for cell in row.cells:
                    parts = [docx_xml_to_text(p._p.xml, revision=revision) for p in cell.paragraphs]
                    cell_texts.append(" ".join(" ".join(parts).split()))
                    para_sigs = [_paragraph_style_signature(p) for p in cell.paragraphs]
                    cell_sigs.append("|".join(para_sigs))
                blocks.append(
                    DocxStyledBlock(
                        text="\t".join(cell_texts),
                        style_signature="\t".join(cell_sigs),
                    )
                )
            continue

    return _normalize_docx_styled_blocks(blocks)


def extract_pdf_blocks(
    path: Path,
    include_page_markers: bool = True,
    *,
    ocr: str = "auto",  # "auto" | "off" | "on"
    ocr_dir: Path = Path("ocr_text"),
    ocr_lang: str = "eng",
    ocr_dpi: int = 300,
    ocr_min_chars: int = 20,
) -> list[str]:
    import pdfplumber

    blocks: list[str] = []
    with pdfplumber.open(str(path)) as pdf:
        for page_index, page in enumerate(pdf.pages, start=1):
            if include_page_markers:
                blocks.append(f"[Page {page_index}]")

            # First try text extraction. If the page is scanned, this often returns an empty string.
            text = page.extract_text() or ""
            use_ocr = False
            if ocr not in {"auto", "off", "on"}:
                raise ValueError("ocr must be one of: auto, off, on")
            if ocr == "on":
                use_ocr = True
            elif ocr == "auto":
                if len(text.strip()) < ocr_min_chars:
                    use_ocr = True

            if use_ocr:
                from .ocr import ocr_pdf_page_cached

                res = ocr_pdf_page_cached(
                    path,
                    page_index_1based=page_index,
                    ocr_dir=ocr_dir,
                    lang=ocr_lang,
                    dpi=ocr_dpi,
                )
                text = res.text

            blocks.extend(_text_to_paragraph_blocks(text))

    return _normalize_blocks(blocks)


def extract_image_blocks(path: Path, *, ocr: str, ocr_dir: Path, ocr_lang: str) -> list[str]:
    if ocr == "off":
        raise ValueError("Image inputs require OCR. Use --ocr auto or --ocr on.")
    from .ocr import ocr_image_file_cached

    res = ocr_image_file_cached(path, ocr_dir=ocr_dir, lang=ocr_lang)
    blocks = _text_to_paragraph_blocks(res.text)
    return _normalize_blocks(blocks)


def _normalize_blocks(blocks: list[str]) -> list[str]:
    # Keep intentional blank lines inside docs, but trim noisy leading/trailing empties.
    while blocks and not blocks[0].strip():
        blocks.pop(0)
    while blocks and not blocks[-1].strip():
        blocks.pop()
    return blocks


def _normalize_docx_styled_blocks(blocks: list[DocxStyledBlock]) -> list[DocxStyledBlock]:
    out = list(blocks)
    while out and not out[0].text.strip():
        out.pop(0)
    while out and not out[-1].text.strip():
        out.pop()
    return out


def _text_to_paragraph_blocks(text: str) -> list[str]:
    # Turn raw extracted text into paragraph-like blocks by collapsing consecutive
    # non-empty lines; empty lines split paragraphs.
    if not text or not text.strip():
        return []

    lines = [ln.rstrip() for ln in text.splitlines()]
    out: list[str] = []
    para: list[str] = []
    for ln in lines:
        if not ln.strip():
            if para:
                out.append(" ".join(para).strip())
                para = []
            continue
        para.append(" ".join(ln.split()))
    if para:
        out.append(" ".join(para).strip())
    return out


def _read_csv_rows(path: Path) -> list[list[str]]:
    # Try UTF-8 with BOM first, then relaxed fallback for local office exports.
    for enc in ("utf-8-sig", "gb18030", "utf-8"):
        try:
            with path.open("r", encoding=enc, newline="") as f:
                return [list(row) for row in csv.reader(f)]
        except UnicodeDecodeError:
            continue
    with path.open("r", encoding="utf-8", errors="replace", newline="") as f:
        return [list(row) for row in csv.reader(f)]


def _trim_trailing_empty_cells(cells: list[str]) -> list[str]:
    out = list(cells)
    while out and not out[-1]:
        out.pop()
    return out


def _excel_cell_to_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date, time)):
        return value.isoformat(sep=" ")
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value)
    return str(value)


def _paragraph_style_signature(paragraph) -> str:
    # Build a stable paragraph-level style signature.
    # We aggregate run style by character count to avoid false positives caused
    # only by run splitting/merging.
    try:
        p_style = (paragraph.style.name or "").strip()
    except Exception:
        p_style = ""
    try:
        alignment = paragraph.paragraph_format.alignment
        p_align = str(alignment) if alignment is not None else ""
    except Exception:
        p_align = ""

    style_counts: dict[str, int] = {}
    for run in paragraph.runs:
        txt = run.text or ""
        if not txt:
            continue
        key = _run_style_signature(run)
        style_counts[key] = style_counts.get(key, 0) + len(txt)

    if not style_counts:
        style_counts["plain"] = 0

    run_sig = ";".join(f"{k}:{style_counts[k]}" for k in sorted(style_counts))
    return f"p={p_style}|a={p_align}|r={run_sig}"


def _run_style_signature(run) -> str:
    font = run.font
    color = ""
    if font is not None and font.color is not None and font.color.rgb is not None:
        color = str(font.color.rgb)
    highlight = ""
    if font is not None and font.highlight_color is not None:
        highlight = str(font.highlight_color)
    name = font.name or "" if font is not None else ""
    size = ""
    if font is not None and font.size is not None:
        try:
            size = str(round(float(font.size.pt), 2))
        except Exception:
            size = str(font.size)

    # Tri-state flags: True / False / inherited(None)
    bold = _tri_state(run.bold)
    italic = _tri_state(run.italic)
    underline = _tri_state(run.underline if isinstance(run.underline, bool) else None)
    strike = _tri_state(run.font.strike if run.font is not None else None)

    return (
        f"b={bold}|i={italic}|u={underline}|s={strike}|"
        f"c={color}|h={highlight}|fn={name}|sz={size}"
    )


def _tri_state(value: object) -> str:
    if value is True:
        return "1"
    if value is False:
        return "0"
    return ""
