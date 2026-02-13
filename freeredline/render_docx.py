from __future__ import annotations

from dataclasses import dataclass

from .diff import BlockDiff, diff_text
from .color_utils import hex_to_rgb, lighten_hex, normalize_hex_color


@dataclass(frozen=True)
class DocxStats:
    insert_blocks: int
    delete_blocks: int
    replace_blocks: int


def render_docx(
    block_diffs: list[BlockDiff],
    *,
    title: str = "FreeRedline",
    insert_color: str = "#1a73e8",
    delete_color: str = "#d93025",
):
    from docx import Document
    from docx.shared import RGBColor

    # Normalize user-provided colors early so we can safely derive fills.
    insert_color = normalize_hex_color(insert_color)
    delete_color = normalize_hex_color(delete_color)

    ins_rgb = hex_to_rgb(insert_color)
    del_rgb = hex_to_rgb(delete_color)
    ins_color = RGBColor(ins_rgb[0], ins_rgb[1], ins_rgb[2])
    del_color = RGBColor(del_rgb[0], del_rgb[1], del_rgb[2])
    fmt_color_hex = "#16a34a"

    # Pastel background fills so text remains readable (similar to many legal redline tools).
    ins_fill = lighten_hex(insert_color, 0.82)[1:].upper()
    del_fill = lighten_hex(delete_color, 0.88)[1:].upper()
    fmt_fill = lighten_hex(fmt_color_hex, 0.82)[1:].upper()

    insert_blocks = sum(1 for b in block_diffs if b.tag == "insert")
    delete_blocks = sum(1 for b in block_diffs if b.tag == "delete")
    replace_blocks = sum(1 for b in block_diffs if b.tag == "replace")
    format_blocks = sum(1 for b in block_diffs if b.tag == "format")

    doc = Document()
    doc.add_heading(title, level=1)
    doc.add_paragraph(f"Blocks: +{insert_blocks} / -{delete_blocks} / ~{replace_blocks}")

    legend = doc.add_paragraph()
    _add_text(
        legend,
        "Added",
        ins=True,
        ins_color=ins_color,
        del_color=del_color,
        ins_fill=ins_fill,
        del_fill=del_fill,
    )
    legend.add_run("  ")
    _add_text(
        legend,
        "Deleted",
        dele=True,
        ins_color=ins_color,
        del_color=del_color,
        ins_fill=ins_fill,
        del_fill=del_fill,
    )
    legend.add_run("  ")
    _add_text(
        legend,
        "Format changed",
        ins_color=ins_color,
        del_color=del_color,
        ins_fill=ins_fill,
        del_fill=del_fill,
        fmt_fill=fmt_fill,
    )

    # Keep report meta on a dedicated first page, then start redline body
    # from the next page so the document content does not start below header blocks.
    doc.add_page_break()

    added_chars = 0
    deleted_chars = 0

    for bd in block_diffs:
        if bd.tag == "equal":
            p = doc.add_paragraph()
            _add_text(
                p,
                bd.new,
                ins_color=ins_color,
                del_color=del_color,
                ins_fill=ins_fill,
                del_fill=del_fill,
            )
            continue

        if bd.tag == "insert":
            p = doc.add_paragraph()
            _set_changed_line_marker(p, insert_color)
            _add_text(
                p,
                bd.new,
                ins=True,
                ins_color=ins_color,
                del_color=del_color,
                ins_fill=ins_fill,
                del_fill=del_fill,
            )
            added_chars += len(bd.new)
            continue

        if bd.tag == "delete":
            p = doc.add_paragraph()
            _set_changed_line_marker(p, delete_color)
            _add_text(
                p,
                bd.old,
                dele=True,
                ins_color=ins_color,
                del_color=del_color,
                ins_fill=ins_fill,
                del_fill=del_fill,
            )
            deleted_chars += len(bd.old)
            continue

        if bd.tag == "replace":
            p = doc.add_paragraph()
            if _is_page_marker(bd.old) and _is_page_marker(bd.new):
                _add_text(
                    p,
                    bd.new,
                    ins_color=ins_color,
                    del_color=del_color,
                    ins_fill=ins_fill,
                    del_fill=del_fill,
                )
                continue
            _set_changed_line_marker(p, delete_color)
            for op in diff_text(bd.old, bd.new):
                if op.tag == "equal":
                    _add_text(
                        p,
                        op.text,
                        ins_color=ins_color,
                        del_color=del_color,
                        ins_fill=ins_fill,
                        del_fill=del_fill,
                    )
                elif op.tag == "insert":
                    _add_text(
                        p,
                        op.text,
                        ins=True,
                        ins_color=ins_color,
                        del_color=del_color,
                        ins_fill=ins_fill,
                        del_fill=del_fill,
                    )
                    added_chars += len(op.text)
                elif op.tag == "delete":
                    _add_text(
                        p,
                        op.text,
                        dele=True,
                        ins_color=ins_color,
                        del_color=del_color,
                        ins_fill=ins_fill,
                        del_fill=del_fill,
                    )
                    deleted_chars += len(op.text)
                else:
                    raise ValueError(f"Unknown DiffOp tag: {op.tag}")
            continue

        if bd.tag == "format":
            p = doc.add_paragraph()
            _set_changed_line_marker(p, fmt_color_hex)
            _add_text(
                p,
                bd.new,
                ins_color=ins_color,
                del_color=del_color,
                ins_fill=ins_fill,
                del_fill=del_fill,
                fmt_fill=fmt_fill,
            )
            continue

        raise ValueError(f"Unknown BlockDiff tag: {bd.tag}")

    # User-requested final summary page: clear totals at the end of every redline DOCX.
    doc.add_page_break()
    doc.add_heading("Redline Summary", level=1)
    doc.add_paragraph(f"Added blocks: {insert_blocks}")
    doc.add_paragraph(f"Deleted blocks: {delete_blocks}")
    doc.add_paragraph(f"Replaced blocks: {replace_blocks}")
    doc.add_paragraph(f"Format-changed blocks: {format_blocks}")
    doc.add_paragraph(f"Added characters: {added_chars}")
    doc.add_paragraph(f"Deleted characters: {deleted_chars}")

    return doc, DocxStats(
        insert_blocks=insert_blocks, delete_blocks=delete_blocks, replace_blocks=replace_blocks
    )


def _is_page_marker(s: str) -> bool:
    return s.startswith("[Page ") and s.endswith("]")


def _add_run(
    paragraph,
    text: str,
    *,
    ins: bool,
    dele: bool,
    ins_color,
    del_color,
    ins_fill: str,
    del_fill: str,
    fmt_fill: str | None = None,
):
    run = paragraph.add_run(text)
    if ins:
        run.font.underline = True
        run.font.color.rgb = ins_color
        _set_run_fill(run, ins_fill)
    if dele:
        run.font.strike = True
        run.font.color.rgb = del_color
        _set_run_fill(run, del_fill)
    if fmt_fill:
        _set_run_fill(run, fmt_fill)
    return run


def _add_text(
    paragraph,
    text: str,
    *,
    ins: bool = False,
    dele: bool = False,
    ins_color,
    del_color,
    ins_fill: str,
    del_fill: str,
    fmt_fill: str | None = None,
) -> None:
    parts = text.split("\n")
    for idx, part in enumerate(parts):
        _add_run(
            paragraph,
            part,
            ins=ins,
            dele=dele,
            ins_color=ins_color,
            del_color=del_color,
            ins_fill=ins_fill,
            del_fill=del_fill,
            fmt_fill=fmt_fill,
        )
        if idx != len(parts) - 1:
            paragraph.add_run().add_break()


def _set_run_fill(run, fill_hex: str) -> None:
    # Background shading (works in Word). python-docx doesn't expose this nicely,
    # so we set w:shd in run properties.
    from docx.oxml.ns import qn
    from docx.oxml.shared import OxmlElement

    rpr = run._r.get_or_add_rPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    rpr.append(shd)


def _set_changed_line_marker(paragraph, marker_color: str) -> None:
    # Add a left vertical border for changed paragraphs.
    # This shows up in DOCX and in PDF converted from DOCX.
    from docx.oxml.ns import qn
    from docx.oxml.shared import OxmlElement

    ppr = paragraph._p.get_or_add_pPr()

    # Keep only one left marker per paragraph.
    for child in list(ppr):
        if child.tag == qn("w:pBdr"):
            ppr.remove(child)

    p_bdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "12")
    left.set(qn("w:space"), "6")
    left.set(qn("w:color"), marker_color.lstrip("#").upper())
    p_bdr.append(left)
    ppr.append(p_bdr)
