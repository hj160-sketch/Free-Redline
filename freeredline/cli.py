from __future__ import annotations

import argparse
import sys
import tempfile
import shutil
from pathlib import Path

from .diff import diff_blocks
from .extract import extract_blocks, extract_pdf_blocks
from .export_pdf import docx_to_pdf
from .render_docx import render_docx
from .render_html import render_html
from .render_markdown import render_markdown


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="freeredline")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_cmp = sub.add_parser("compare", help="Compare two files and generate a redline report.")
    p_cmp.add_argument("old_file")
    p_cmp.add_argument("new_file")
    p_cmp.add_argument("--out", default=None, help="Output path (.html/.md/.docx/.pdf).")
    p_cmp.add_argument(
        "--format",
        choices=["html", "markdown", "docx", "pdf"],
        default=None,
        help="Output format (default: inferred from --out; else html).",
    )
    p_cmp.add_argument(
        "--engine",
        choices=["auto", "highlight", "word_track_changes"],
        default="auto",
        help="Compare engine: auto (default), highlight, or word_track_changes (DOCX only).",
    )
    p_cmp.add_argument(
        "--pdf-pages",
        choices=["all", "changed"],
        default="all",
        help="When format=pdf and engine=word_track_changes: all pages or changed pages only.",
    )
    p_cmp.add_argument(
        "--docx-pages",
        choices=["all", "changed"],
        default="all",
        help="When format=docx and engine=word_track_changes: all pages or changed pages only.",
    )
    p_cmp.add_argument(
        "--no-page-markers",
        action="store_true",
        help="For PDFs, do not insert [Page N] markers.",
    )
    p_cmp.add_argument(
        "--ocr",
        choices=["auto", "off", "on"],
        default="auto",
        help="OCR mode for PDFs/images: auto (fallback), off, on (force).",
    )
    p_cmp.add_argument("--ocr-dir", default="ocr_text", help="Folder to store OCR text outputs.")
    p_cmp.add_argument("--ocr-lang", default="eng", help="Tesseract language(s), e.g. eng or eng+chi_sim.")
    p_cmp.add_argument("--ocr-dpi", type=int, default=300, help="PDF render DPI for OCR.")
    p_cmp.add_argument(
        "--ocr-min-chars",
        type=int,
        default=20,
        help="In auto mode, run OCR if extracted text has fewer than this many characters.",
    )
    p_cmp.add_argument(
        "--docx-revision",
        choices=["final", "original"],
        default="final",
        help="How to read DOCX with tracked changes: final (default) or original.",
    )
    p_cmp.add_argument("--ins-color", default="#1a73e8", help="Insertion color (#RRGGBB).")
    p_cmp.add_argument("--del-color", default="#d93025", help="Deletion color (#RRGGBB).")
    p_cmp.add_argument("--title", default="FreeRedline Report")

    args = parser.parse_args(argv)

    if args.cmd == "compare":
        return _cmd_compare(args)
    raise ValueError(f"Unknown command: {args.cmd}")


def _cmd_compare(args: argparse.Namespace) -> int:
    old_path = Path(args.old_file)
    new_path = Path(args.new_file)
    if not old_path.exists():
        print(f"Old file not found: {old_path}", file=sys.stderr)
        return 2
    if not new_path.exists():
        print(f"New file not found: {new_path}", file=sys.stderr)
        return 2

    out_path = Path(args.out) if args.out else _default_out_path(old_path, new_path, args.format)
    fmt = args.format or _infer_format(out_path) or "html"

    engine = args.engine
    if engine == "auto":
        engine = "highlight"

    if engine == "word_track_changes":
        if old_path.suffix.lower() != ".docx" or new_path.suffix.lower() != ".docx":
            print("word_track_changes engine only supports DOCX vs DOCX.", file=sys.stderr)
            return 2
        if fmt in {"html", "markdown"}:
            print(
                "word_track_changes engine does not output HTML/Markdown. Use --format docx or --format pdf.",
                file=sys.stderr,
            )
            return 2

        from .word_compare import (
            RedlineSummary,
            append_summary_page_docx,
            compare_docx_with_track_changes,
            export_changed_pages_docx,
            export_changed_pages_pdf,
            export_docx_to_pdf_with_word,
        )

        if fmt == "docx":
            with tempfile.TemporaryDirectory(prefix="freeredline_wordcompare_") as td:
                full_docx = Path(td) / "compare_redline_full.docx"
                result = compare_docx_with_track_changes(old_path, new_path, full_docx)
                summary = RedlineSummary(
                    insert_blocks=result.stats.insert_blocks,
                    delete_blocks=result.stats.delete_blocks,
                    replace_blocks=result.stats.replace_blocks,
                    revision_count=result.stats.revision_count,
                    changed_pages=len(result.changed_pages),
                )
                append_summary_page_docx(full_docx, summary=summary)
                if args.docx_pages == "changed":
                    ok_docx = export_changed_pages_docx(full_docx, out_path, result.changed_pages)
                    if not ok_docx:
                        print("No changed pages detected; changed-pages DOCX was not generated.", file=sys.stderr)
                        return 2
                    append_summary_page_docx(out_path, summary=summary)
                else:
                    shutil.copy2(full_docx, out_path)
            print(
                f"Wrote {out_path} "
                f"(revisions={result.stats.revision_count}, changed_pages={len(result.changed_pages)})"
            )
            return 0

        if fmt == "pdf":
            with tempfile.TemporaryDirectory(prefix="freeredline_wordcompare_") as td:
                tmp_docx = Path(td) / "compare_redline_full.docx"
                result = compare_docx_with_track_changes(old_path, new_path, tmp_docx)
                summary = RedlineSummary(
                    insert_blocks=result.stats.insert_blocks,
                    delete_blocks=result.stats.delete_blocks,
                    replace_blocks=result.stats.replace_blocks,
                    revision_count=result.stats.revision_count,
                    changed_pages=len(result.changed_pages),
                )
                append_summary_page_docx(tmp_docx, summary=summary)
                if args.pdf_pages == "changed":
                    ok = export_changed_pages_pdf(tmp_docx, out_path, result.changed_pages, summary=summary)
                    if not ok:
                        print("No changed pages detected; changed-pages PDF was not generated.", file=sys.stderr)
                        return 2
                else:
                    export_docx_to_pdf_with_word(tmp_docx, out_path)
            print(
                f"Wrote {out_path} "
                f"(revisions={result.stats.revision_count}, changed_pages={len(result.changed_pages)})"
            )
            return 0

    # Extract to block lists first, then run a sequence matcher over blocks.
    old_blocks = _extract(
        old_path,
        include_page_markers=not args.no_page_markers,
        ocr=args.ocr,
        ocr_dir=args.ocr_dir,
        ocr_lang=args.ocr_lang,
        ocr_dpi=args.ocr_dpi,
        ocr_min_chars=args.ocr_min_chars,
        docx_revision=args.docx_revision,
    )
    new_blocks = _extract(
        new_path,
        include_page_markers=not args.no_page_markers,
        ocr=args.ocr,
        ocr_dir=args.ocr_dir,
        ocr_lang=args.ocr_lang,
        ocr_dpi=args.ocr_dpi,
        ocr_min_chars=args.ocr_min_chars,
        docx_revision=args.docx_revision,
    )
    diffs = diff_blocks(old_blocks, new_blocks)

    if fmt == "html":
        html_doc, stats = render_html(
            diffs, title=args.title, insert_color=args.ins_color, delete_color=args.del_color
        )
        out_path.write_text(html_doc, encoding="utf-8")
        print(f"Wrote {out_path} (+{stats.insert_blocks} / -{stats.delete_blocks} / ~{stats.replace_blocks})")
        return 0

    if fmt == "markdown":
        md_text, stats = render_markdown(diffs, title=args.title)
        out_path.write_text(md_text, encoding="utf-8")
        print(f"Wrote {out_path} (+{stats.insert_blocks} / -{stats.delete_blocks} / ~{stats.replace_blocks})")
        return 0

    if fmt == "docx":
        doc, stats = render_docx(
            diffs, title=args.title, insert_color=args.ins_color, delete_color=args.del_color
        )
        doc.save(str(out_path))
        print(f"Wrote {out_path} (+{stats.insert_blocks} / -{stats.delete_blocks} / ~{stats.replace_blocks})")
        return 0

    if fmt == "pdf":
        with tempfile.TemporaryDirectory(prefix="freeredline_") as td:
            tmp_docx = Path(td) / "redline.docx"
            doc, stats = render_docx(
                diffs, title=args.title, insert_color=args.ins_color, delete_color=args.del_color
            )
            doc.save(str(tmp_docx))
            docx_to_pdf(tmp_docx, out_path)
        print(f"Wrote {out_path} (+{stats.insert_blocks} / -{stats.delete_blocks} / ~{stats.replace_blocks})")
        return 0

    print(f"Unsupported format: {fmt}", file=sys.stderr)
    return 2


def _extract(
    path: Path,
    *,
    include_page_markers: bool,
    ocr: str,
    ocr_dir: str,
    ocr_lang: str,
    ocr_dpi: int,
    ocr_min_chars: int,
    docx_revision: str,
) -> list[str]:
    if path.suffix.lower() == ".pdf":
        return extract_pdf_blocks(
            path,
            include_page_markers=include_page_markers,
            ocr=ocr,
            ocr_dir=Path(ocr_dir),
            ocr_lang=ocr_lang,
            ocr_dpi=ocr_dpi,
            ocr_min_chars=ocr_min_chars,
        )
    return extract_blocks(
        str(path),
        ocr=ocr,
        ocr_dir=ocr_dir,
        ocr_lang=ocr_lang,
        ocr_dpi=ocr_dpi,
        ocr_min_chars=ocr_min_chars,
        docx_revision=docx_revision,
    )


def _infer_format(out_path: Path) -> str | None:
    ext = out_path.suffix.lower()
    if ext == ".html":
        return "html"
    if ext == ".md":
        return "markdown"
    if ext == ".docx":
        return "docx"
    if ext == ".pdf":
        return "pdf"
    return None


def _default_out_path(old_path: Path, new_path: Path, fmt: str | None) -> Path:
    fmt = fmt or "html"
    # Default output name follows the "modified" (new) document name.
    stem = f"{new_path.stem}_redline"
    ext = ".md" if fmt == "markdown" else (".html" if fmt == "html" else (".pdf" if fmt == "pdf" else ".docx"))
    return Path.cwd() / f"{stem}{ext}"


if __name__ == "__main__":
    raise SystemExit(main())
