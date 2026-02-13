from __future__ import annotations

"""
Browser-based UI (local web app).

Goal: give non-technical users a "click to use" experience:
  - choose two files
  - pick colors + compare first
  - choose export format after compare
  - run compare
  - preview result (HTML)
  - download DOCX/PDF

We intentionally keep this lightweight: a single Flask app with no build step.
"""

import time
import uuid
import webbrowser
import socket
import shutil
import os
from datetime import datetime
from dataclasses import dataclass
from pathlib import Path
from typing import Any

if __package__ in {None, ""}:
    # Allow running both as package module and direct script entry.
    from freeredline.diff import BlockDiff, diff_blocks
    from freeredline.extract import extract_blocks, extract_docx_styled_blocks, extract_pdf_blocks
    from freeredline.export_pdf import docx_to_pdf
    from freeredline.render_git_html import render_git_html
    from freeredline.render_docx import render_docx
    from freeredline.render_html import render_html
    from freeredline.render_markdown import render_markdown
else:
    from .diff import BlockDiff, diff_blocks
    from .extract import extract_blocks, extract_docx_styled_blocks, extract_pdf_blocks
    from .export_pdf import docx_to_pdf
    from .render_git_html import render_git_html
    from .render_docx import render_docx
    from .render_html import render_html
    from .render_markdown import render_markdown


def main() -> None:
    try:
        from flask import Flask
    except Exception as e:  # pragma: no cover
        raise RuntimeError("Web UI requires Flask. Install: python -m pip install -e \".[ui]\"") from e

    app = create_app()

    host = "127.0.0.1"
    port = _pick_available_port(host, preferred=7860)
    url = f"http://{host}:{port}/"
    print(f"FreeRedline UI: {url}")
    try:
        webbrowser.open(url)
    except Exception:
        pass

    # dev server is fine for local single-user usage
    app.run(host=host, port=port, debug=False)


def _pick_available_port(host: str, *, preferred: int) -> int:
    # Keep the familiar 7860 when free, otherwise fall back to an ephemeral port.
    if _port_available(host, preferred):
        return preferred
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        sock.bind((host, 0))
        return int(sock.getsockname()[1])
    finally:
        sock.close()


def _port_available(host: str, port: int) -> bool:
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        sock.bind((host, port))
        return True
    except OSError:
        return False
    finally:
        sock.close()


@dataclass(frozen=True)
class _CompareResult:
    report_id: str
    stats: dict[str, int]
    preview_url: str
    downloads: dict[str, str]
    note: str | None = None


def _resolve_runtime_output_dir() -> Path:
    # Optional override for portable/debug use.
    env_dir = (os.environ.get("FREEREDLINE_OUTPUTS_DIR") or "").strip()
    if env_dir:
        return Path(env_dir).expanduser()

    # Keep old behavior when current working directory is writable.
    cwd_dir = Path.cwd() / "freeredline_outputs"
    if _is_writable_dir(cwd_dir):
        return cwd_dir

    # Installed EXE under Program Files is usually read-only for standard users.
    local_app_data = (os.environ.get("LOCALAPPDATA") or "").strip()
    if local_app_data:
        return Path(local_app_data) / "FreeRedline" / "freeredline_outputs"

    return Path.home() / ".freeredline" / "freeredline_outputs"


def _is_writable_dir(path: Path) -> bool:
    try:
        path.mkdir(parents=True, exist_ok=True)
        probe = path / ".freeredline_write_test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return True
    except Exception:
        return False


def _create_app():
    from flask import Flask, jsonify, request, send_from_directory

    app = Flask("freeredline")

    base_dir = _resolve_runtime_output_dir()
    try:
        base_dir.mkdir(parents=True, exist_ok=True)
    except Exception:
        # Last-resort fallback for locked-down install locations.
        local_app_data = (os.environ.get("LOCALAPPDATA") or "").strip()
        if local_app_data:
            base_dir = Path(local_app_data) / "FreeRedline" / "freeredline_outputs"
        else:
            base_dir = Path.home() / ".freeredline" / "freeredline_outputs"
        base_dir.mkdir(parents=True, exist_ok=True)

    @app.get("/")
    def index():
        return _INDEX_HTML

    @app.get("/static/app.css")
    def css():
        return _APP_CSS, 200, {"Content-Type": "text/css; charset=utf-8"}

    @app.get("/static/app.js")
    def js():
        return _APP_JS, 200, {"Content-Type": "application/javascript; charset=utf-8"}

    @app.get("/static/logo.svg")
    def logo():
        return _APP_LOGO_SVG, 200, {"Content-Type": "image/svg+xml; charset=utf-8"}

    @app.post("/api/compare")
    def api_compare():
        try:
            old_f = request.files.get("old_file")
            new_f = request.files.get("new_file")
            if not old_f or not new_f:
                return jsonify({"error": "Please upload both old_file and new_file."}), 400

            opts = _parse_options(request.form)

            report_id = time.strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:8]
            report_dir = base_dir / report_id
            upload_dir = report_dir / "inputs"
            report_dir.mkdir(parents=True, exist_ok=True)
            upload_dir.mkdir(parents=True, exist_ok=True)

            old_path = upload_dir / _safe_name(old_f.filename or "old")
            new_path = upload_dir / _safe_name(new_f.filename or "new")
            old_f.save(old_path)
            new_f.save(new_path)
            generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            old_display_name = old_path.name
            new_display_name = new_path.name

            # Default output name follows requested convention: Redline + filename.
            default_out_base = f"Redline_{new_path.stem}"
            out_base = _safe_stem(opts["output_name"]) if opts["output_name"] else _safe_stem(default_out_base)

            # Always generate an HTML preview (for quick in-app inspection).
            block_diffs, stats = _compare_paths(old_path, new_path, opts)
            preview_html, _ = render_html(
                block_diffs,
                title="FreeRedline Preview",
                insert_color=opts["ins_color"],
                delete_color=opts["del_color"],
            )

            (report_dir / "preview.html").write_text(preview_html, encoding="utf-8")

            downloads: dict[str, str] = {
                "html": f"/r/{report_id}/preview.html",
            }
            generated_files: dict[str, Path] = {
                "html": report_dir / "preview.html",
            }
            note: str | None = None

            # Output generation:
            # - highlight engine: token/highlight renderer
            # - word_track_changes engine: Word-native compare + revisions
            fmt = opts["format"]
            engine = opts["compare_engine"]
            # Word export can explicitly request Track Changes mode.
            if fmt == "docx" and opts.get("docx_track_changes"):
                engine = "word_track_changes"
            if engine == "auto":
                # Keep default behavior predictable: always use text highlight.
                # Users can explicitly select Word Track Changes when needed.
                engine = "highlight"
            if engine == "word_track_changes":
                if fmt in {"html", "markdown"}:
                    return (
                        jsonify(
                            {
                                "error": "Word Track Changes mode only outputs DOCX/PDF. "
                                "Please choose Word or PDF format.",
                            }
                        ),
                        400,
                    )
                if old_path.suffix.lower() != ".docx" or new_path.suffix.lower() != ".docx":
                    return (
                        jsonify(
                            {
                                "error": "Word Track Changes mode only supports DOCX vs DOCX.",
                            }
                        ),
                        400,
                    )

                (
                    RedlineSummary,
                    append_summary_page_docx,
                    compare_docx_with_track_changes,
                    export_changed_pages_docx,
                    export_changed_pages_pdf,
                    export_docx_to_pdf_with_word,
                ) = _import_word_compare_symbols()

                tmp_full_docx = report_dir / f"{out_base}._full_redline_tmp.docx"
                docx_path = report_dir / f"{out_base}.docx"
                compare_result = compare_docx_with_track_changes(
                    old_path,
                    new_path,
                    tmp_full_docx,
                    include_format_changes=opts["format_change_highlight"],
                    speed_mode=opts["track_changes_mode"],
                )
                summary = RedlineSummary(
                    insert_blocks=compare_result.stats.insert_blocks,
                    delete_blocks=compare_result.stats.delete_blocks,
                    replace_blocks=compare_result.stats.replace_blocks,
                    revision_count=compare_result.stats.revision_count,
                    changed_pages=len(compare_result.changed_pages),
                )
                append_summary_page_docx(tmp_full_docx, summary=summary)

                # Prefer Word-native revision stats when this engine is selected.
                stats = {
                    "insert_blocks": compare_result.stats.insert_blocks,
                    "delete_blocks": compare_result.stats.delete_blocks,
                    "replace_blocks": compare_result.stats.replace_blocks,
                    "revision_count": compare_result.stats.revision_count,
                    "changed_pages": len(compare_result.changed_pages),
                }

                try:
                    if fmt in {"docx", "pdf"}:
                        if opts["docx_pages"] == "changed":
                            ok_docx = export_changed_pages_docx(
                                docx_path=tmp_full_docx,
                                out_docx=docx_path,
                                changed_pages=compare_result.changed_pages,
                            )
                            if ok_docx:
                                append_summary_page_docx(docx_path, summary=summary)
                                downloads["docx"] = f"/r/{report_id}/{docx_path.name}"
                                generated_files["docx"] = docx_path
                            else:
                                msg = "No changed pages detected. Changed-pages DOCX was not generated."
                                note = msg if not note else f"{note} {msg}"
                        else:
                            shutil.copy2(tmp_full_docx, docx_path)
                            downloads["docx"] = f"/r/{report_id}/{docx_path.name}"
                            generated_files["docx"] = docx_path

                    if fmt == "pdf":
                        pdf_path = report_dir / f"{out_base}.pdf"
                        if opts["pdf_pages"] == "changed":
                            ok_pdf = export_changed_pages_pdf(
                                docx_path=tmp_full_docx,
                                out_pdf=pdf_path,
                                changed_pages=compare_result.changed_pages,
                                summary=summary,
                            )
                            if ok_pdf:
                                try:
                                    _stamp_pdf_header(
                                        pdf_path,
                                        old_name=old_display_name,
                                        new_name=new_display_name,
                                        generated_at=generated_at,
                                    )
                                except Exception as header_err:
                                    note = _append_note(note, f"PDF header skipped: {header_err}")
                                downloads["pdf"] = f"/r/{report_id}/{pdf_path.name}"
                                generated_files["pdf"] = pdf_path
                            else:
                                msg = "No changed pages detected. Changed-pages PDF was not generated."
                                note = msg if not note else f"{note} {msg}"
                        else:
                            export_docx_to_pdf_with_word(tmp_full_docx, pdf_path)
                            try:
                                _stamp_pdf_header(
                                    pdf_path,
                                    old_name=old_display_name,
                                    new_name=new_display_name,
                                    generated_at=generated_at,
                                )
                            except Exception as header_err:
                                note = _append_note(note, f"PDF header skipped: {header_err}")
                            downloads["pdf"] = f"/r/{report_id}/{pdf_path.name}"
                            generated_files["pdf"] = pdf_path
                finally:
                    try:
                        if tmp_full_docx.exists():
                            tmp_full_docx.unlink()
                    except Exception:
                        pass
            else:
                if fmt == "markdown":
                    md_text, _ = render_markdown(
                        block_diffs,
                        title="FreeRedline Report",
                    )
                    md_path = report_dir / f"{out_base}.md"
                    md_path.write_text(md_text, encoding="utf-8")
                    downloads["markdown"] = f"/r/{report_id}/{md_path.name}"
                    generated_files["markdown"] = md_path
                if fmt in {"docx", "pdf"}:
                    doc, _ = render_docx(
                        block_diffs,
                        title="FreeRedline Report",
                        insert_color=opts["ins_color"],
                        delete_color=opts["del_color"],
                    )
                    docx_path = report_dir / f"{out_base}.docx"
                    doc.save(str(docx_path))
                    downloads["docx"] = f"/r/{report_id}/{docx_path.name}"
                    generated_files["docx"] = docx_path

                    if fmt == "pdf":
                        pdf_path = report_dir / f"{out_base}.pdf"
                        docx_to_pdf(docx_path, pdf_path)
                        try:
                            _stamp_pdf_header(
                                pdf_path,
                                old_name=old_display_name,
                                new_name=new_display_name,
                                generated_at=generated_at,
                            )
                        except Exception as header_err:
                            note = _append_note(note, f"PDF header skipped: {header_err}")
                        downloads["pdf"] = f"/r/{report_id}/{pdf_path.name}"
                        generated_files["pdf"] = pdf_path

            saved_copies = _save_selected_output_copy(
                generated_files=generated_files,
                selected_format=fmt,
                output_dir=opts["output_dir"],
                output_name=opts["output_name"],
                default_output_dir=opts["new_file_dir_hint"],
            )
            if saved_copies:
                saved_text = ", ".join(str(p) for p in saved_copies)
                msg = f"Saved to: {saved_text}"
                note = msg if not note else f"{note} {msg}"

            result = _CompareResult(
                report_id=report_id,
                stats=stats,
                preview_url=f"/r/{report_id}/preview.html",
                downloads=downloads,
                note=note,
            )
            return jsonify(
                {
                    "report_id": result.report_id,
                    "stats": result.stats,
                    "preview_url": result.preview_url,
                    "downloads": result.downloads,
                    "note": result.note,
                }
            )
        except Exception as e:
            return jsonify({"error": str(e)}), 500

    @app.post("/api/ocr")
    def api_ocr():
        try:
            uploaded = request.files.get("ocr_file")
            if not uploaded:
                return jsonify({"error": "Please upload a PDF file."}), 400

            opts = _parse_ocr_options(request.form)

            report_id = time.strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:8]
            report_dir = base_dir / report_id
            upload_dir = report_dir / "inputs"
            report_dir.mkdir(parents=True, exist_ok=True)
            upload_dir.mkdir(parents=True, exist_ok=True)

            src_name = _safe_name(uploaded.filename or "ocr_input.pdf")
            src_path = upload_dir / src_name
            uploaded.save(src_path)

            if src_path.suffix.lower() != ".pdf":
                return jsonify({"error": "OCR tab currently supports PDF upload only."}), 400

            blocks = _extract_for_path(
                src_path,
                ocr=opts["ocr"],
                ocr_dir=opts["ocr_dir"],
                ocr_lang=opts["ocr_lang"],
                ocr_dpi=opts["ocr_dpi"],
                ocr_min_chars=opts["ocr_min_chars"],
                docx_revision="final",
            )
            preview_text = _blocks_to_ocr_text(blocks)

            out_base = f"{src_path.stem}_ocr"
            downloads: dict[str, str] = {}
            if opts["output_mode"] in {"txt", "both"}:
                txt_path = report_dir / f"{out_base}.txt"
                txt_path.write_text(preview_text, encoding="utf-8")
                downloads["txt"] = f"/r/{report_id}/{txt_path.name}"

            if opts["output_mode"] in {"docx", "both"}:
                docx_path = report_dir / f"{out_base}.docx"
                _write_ocr_docx(preview_text, docx_path)
                downloads["docx"] = f"/r/{report_id}/{docx_path.name}"

            stats = {
                "pages": sum(1 for b in blocks if b.startswith("[Page ") and b.endswith("]")),
                "chars": len(preview_text),
            }
            return jsonify(
                {
                    "report_id": report_id,
                    "preview_text": preview_text,
                    "stats": stats,
                    "downloads": downloads,
                }
            )
        except Exception as e:
            return jsonify({"error": str(e)}), 500

    @app.post("/api/git_diff")
    def api_git_diff():
        try:
            old_f = request.files.get("old_file")
            new_f = request.files.get("new_file")
            if not old_f or not new_f:
                return jsonify({"error": "Please upload both old_file and new_file."}), 400

            opts = _parse_options(request.form)

            report_id = time.strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:8]
            report_dir = base_dir / report_id
            upload_dir = report_dir / "inputs"
            report_dir.mkdir(parents=True, exist_ok=True)
            upload_dir.mkdir(parents=True, exist_ok=True)

            old_path = upload_dir / _safe_name(old_f.filename or "old")
            new_path = upload_dir / _safe_name(new_f.filename or "new")
            old_f.save(old_path)
            new_f.save(new_path)
            generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            old_display_name = old_path.name
            new_display_name = new_path.name

            default_out_base = f"Redline_{new_path.stem}"
            out_base = _safe_stem(opts["output_name"]) if opts["output_name"] else _safe_stem(default_out_base)

            block_diffs, _ = _compare_paths(old_path, new_path, opts)
            git_html, git_stats = render_git_html(
                block_diffs,
                title="FreeRedline Git-Style Diff",
                insert_color=opts["ins_color"],
                delete_color=opts["del_color"],
            )

            preview_name = "git_preview.html"
            preview_path = report_dir / preview_name
            preview_path.write_text(git_html, encoding="utf-8")

            html_path = report_dir / f"{out_base}.html"
            html_path.write_text(git_html, encoding="utf-8")

            fmt = opts["format"]
            if fmt not in {"html", "docx", "pdf"}:
                fmt = "html"

            downloads: dict[str, str] = {
                "html": f"/r/{report_id}/{html_path.name}",
            }
            note: str | None = None
            generated_files: dict[str, Path] = {
                "html": html_path,
            }

            if fmt in {"docx", "pdf"}:
                git_docx_path = report_dir / f"{out_base}.docx"
                doc, _ = render_docx(
                    block_diffs,
                    title="FreeRedline Git Diff Report",
                    insert_color=opts["ins_color"],
                    delete_color=opts["del_color"],
                )
                doc.save(str(git_docx_path))
                downloads["docx"] = f"/r/{report_id}/{git_docx_path.name}"
                generated_files["docx"] = git_docx_path

                if fmt == "pdf":
                    git_pdf_path = report_dir / f"{out_base}.pdf"
                    docx_to_pdf(git_docx_path, git_pdf_path)
                    try:
                        _stamp_pdf_header(
                            git_pdf_path,
                            old_name=old_display_name,
                            new_name=new_display_name,
                            generated_at=generated_at,
                        )
                    except Exception as header_err:
                        note = _append_note(note, f"PDF header skipped: {header_err}")
                    downloads["pdf"] = f"/r/{report_id}/{git_pdf_path.name}"
                    generated_files["pdf"] = git_pdf_path

            saved_copies = _save_selected_output_copy(
                generated_files=generated_files,
                selected_format=fmt,
                output_dir=opts["output_dir"],
                output_name=opts["output_name"],
                default_output_dir=opts["new_file_dir_hint"],
            )
            if saved_copies:
                saved_text = ", ".join(str(p) for p in saved_copies)
                note = f"Saved to: {saved_text}"

            return jsonify(
                {
                    "report_id": report_id,
                    "stats": {
                        "insert_blocks": git_stats.insert_lines,
                        "delete_blocks": git_stats.delete_lines,
                        "replace_blocks": git_stats.replace_lines,
                    },
                    "preview_url": f"/r/{report_id}/{preview_name}",
                    "downloads": downloads,
                    "note": note,
                }
            )
        except Exception as e:
            return jsonify({"error": str(e)}), 500

    @app.get("/r/<report_id>/<path:filename>")
    def report_file(report_id: str, filename: str):
        # Serve output files from the per-report directory.
        # report_id is a flat id; filename is relative inside that dir.
        if "/" in report_id or "\\" in report_id:
            return "Not found", 404
        report_dir = base_dir / report_id
        if not report_dir.exists():
            return "Not found", 404
        return send_from_directory(report_dir, filename, as_attachment=False)

    return app


# Public alias so the desktop wrapper can reuse the same Flask app.
def create_app():
    return _create_app()


def _import_word_compare_symbols():
    # Compare flow may run from different entry styles (module/script/EXE).
    try:
        from freeredline.word_compare import (
            RedlineSummary,
            append_summary_page_docx,
            compare_docx_with_track_changes,
            export_changed_pages_docx,
            export_changed_pages_pdf,
            export_docx_to_pdf_with_word,
        )
    except ModuleNotFoundError as e:
        # Only fall back when package name resolution failed.
        missing = (getattr(e, "name", "") or "").strip()
        if missing not in {"freeredline", "freeredline.word_compare"}:
            raise
        if __package__ in {None, ""}:
            raise
        from .word_compare import (
            RedlineSummary,
            append_summary_page_docx,
            compare_docx_with_track_changes,
            export_changed_pages_docx,
            export_changed_pages_pdf,
            export_docx_to_pdf_with_word,
        )

    return (
        RedlineSummary,
        append_summary_page_docx,
        compare_docx_with_track_changes,
        export_changed_pages_docx,
        export_changed_pages_pdf,
        export_docx_to_pdf_with_word,
    )


def _parse_options(form: Any) -> dict[str, Any]:
    # Defaults match CLI/GUI.
    fmt = (form.get("format") or "docx").strip().lower()
    if fmt not in {"html", "markdown", "docx", "pdf"}:
        fmt = "docx"

    compare_engine = (form.get("compare_engine") or "auto").strip().lower()
    if compare_engine not in {"auto", "highlight", "word_track_changes"}:
        compare_engine = "auto"

    page_scope = (form.get("page_scope") or "").strip().lower()
    if page_scope not in {"all", "changed"}:
        page_scope = ""

    pdf_pages = (form.get("pdf_pages") or page_scope or "all").strip().lower()
    if pdf_pages not in {"all", "changed"}:
        pdf_pages = "all"

    docx_pages = (form.get("docx_pages") or page_scope or "all").strip().lower()
    if docx_pages not in {"all", "changed"}:
        docx_pages = "all"

    ocr_mode = (form.get("ocr") or "auto").strip().lower()
    if ocr_mode not in {"auto", "off", "on"}:
        ocr_mode = "auto"

    docx_rev = (form.get("docx_revision") or "final").strip().lower()
    if docx_rev not in {"final", "original"}:
        docx_rev = "final"

    track_changes_mode = (form.get("track_changes_mode") or "fast").strip().lower()
    if track_changes_mode not in {"fast", "full"}:
        track_changes_mode = "fast"

    return {
        "format": fmt,
        "compare_engine": compare_engine,
        "pdf_pages": pdf_pages,
        "docx_pages": docx_pages,
        "output_dir": (form.get("output_dir") or "").strip(),
        "output_name": (form.get("output_name") or "").strip(),
        "new_file_dir_hint": (form.get("new_file_dir_hint") or "").strip(),
        "docx_track_changes": _to_bool(form.get("docx_track_changes"), default=False),
        "ocr": ocr_mode,
        "ocr_lang": _normalize_ocr_lang_choice(form.get("ocr_lang")),
        "ocr_dir": (form.get("ocr_dir") or "ocr_text").strip(),
        "ocr_dpi": _to_int(form.get("ocr_dpi"), default=300),
        "ocr_min_chars": _to_int(form.get("ocr_min_chars"), default=20),
        "docx_revision": docx_rev,
        "track_changes_mode": track_changes_mode,
        "format_change_highlight": _to_bool(form.get("format_change_highlight"), default=False),
        "ins_color": (form.get("ins_color") or "#1a73e8").strip(),
        "del_color": (form.get("del_color") or "#d93025").strip(),
    }


def _parse_ocr_options(form: Any) -> dict[str, Any]:
    output_mode = (form.get("ocr_output_mode") or "both").strip().lower()
    if output_mode not in {"txt", "docx", "both"}:
        output_mode = "both"

    ocr_mode = (form.get("ocr") or "on").strip().lower()
    if ocr_mode not in {"auto", "off", "on"}:
        ocr_mode = "on"

    return {
        "output_mode": output_mode,
        "ocr": ocr_mode,
        "ocr_lang": _normalize_ocr_lang_choice(form.get("ocr_lang")),
        "ocr_dir": (form.get("ocr_dir") or "ocr_text").strip(),
        "ocr_dpi": _to_int(form.get("ocr_dpi"), default=300),
        "ocr_min_chars": _to_int(form.get("ocr_min_chars"), default=20),
    }


def _to_int(value: Any, *, default: int) -> int:
    try:
        return int(value)
    except Exception:
        return default


def _to_bool(value: Any, *, default: bool) -> bool:
    raw = (str(value) if value is not None else "").strip().lower()
    if raw in {"1", "true", "yes", "on"}:
        return True
    if raw in {"0", "false", "no", "off"}:
        return False
    return default


def _normalize_ocr_lang_choice(value: Any) -> str:
    # UI dropdown choices + backward-compatible free-text codes.
    raw = (str(value or "auto")).strip().lower()
    if raw in {"auto", "detect", "auto_detect"}:
        # Best-effort auto for EN/ZH documents.
        return "eng+chi_sim"
    if raw in {"english", "en"}:
        return "eng"
    if raw in {"chinese", "zh", "zh-cn", "cn"}:
        return "chi_sim"
    if raw in {"mixed", "mix", "en+zh", "zh+en"}:
        return "eng+chi_sim"
    return raw or "eng"


def _compare_paths(old_path: Path, new_path: Path, opts: dict[str, Any]):
    # Use per-report OCR cache to keep output self-contained.
    # Users also asked for "store OCR text in a folder"; this still happens via ocr_dir.
    ocr_dir = opts["ocr_dir"]
    enable_format_highlight = bool(opts.get("format_change_highlight"))
    use_docx_format_mode = (
        enable_format_highlight
        and old_path.suffix.lower() == ".docx"
        and new_path.suffix.lower() == ".docx"
    )

    if use_docx_format_mode:
        old_styled = extract_docx_styled_blocks(old_path, revision=opts["docx_revision"])
        new_styled = extract_docx_styled_blocks(new_path, revision=opts["docx_revision"])
        old_blocks = [b.text for b in old_styled]
        new_blocks = [b.text for b in new_styled]
        diffs = diff_blocks(old_blocks, new_blocks)
        diffs = _mark_docx_format_only_changes(diffs, old_styled, new_styled)
    else:
        old_blocks = _extract_for_path(
            old_path,
            ocr=opts["ocr"],
            ocr_dir=ocr_dir,
            ocr_lang=opts["ocr_lang"],
            ocr_dpi=opts["ocr_dpi"],
            ocr_min_chars=opts["ocr_min_chars"],
            docx_revision=opts["docx_revision"],
        )
        new_blocks = _extract_for_path(
            new_path,
            ocr=opts["ocr"],
            ocr_dir=ocr_dir,
            ocr_lang=opts["ocr_lang"],
            ocr_dpi=opts["ocr_dpi"],
            ocr_min_chars=opts["ocr_min_chars"],
            docx_revision=opts["docx_revision"],
        )
        diffs = diff_blocks(old_blocks, new_blocks)

    stats = {
        "insert_blocks": sum(1 for d in diffs if d.tag == "insert"),
        "delete_blocks": sum(1 for d in diffs if d.tag == "delete"),
        "replace_blocks": sum(1 for d in diffs if d.tag == "replace"),
        "format_blocks": sum(1 for d in diffs if d.tag == "format"),
    }
    return diffs, stats


def _mark_docx_format_only_changes(
    diffs: list[BlockDiff],
    old_styled: list[Any],
    new_styled: list[Any],
) -> list[BlockDiff]:
    # Transform equal blocks to "format" when text stays equal but DOCX style
    # fingerprint differs. This lets UI render green highlight as a non-textual change.
    out: list[BlockDiff] = []
    old_idx = 0
    new_idx = 0

    for bd in diffs:
        if bd.tag == "equal":
            old_sig = old_styled[old_idx].style_signature if old_idx < len(old_styled) else ""
            new_sig = new_styled[new_idx].style_signature if new_idx < len(new_styled) else ""
            if bd.new.strip() and old_sig != new_sig:
                out.append(BlockDiff("format", bd.old, bd.new))
            else:
                out.append(bd)
            old_idx += 1
            new_idx += 1
            continue

        out.append(bd)
        if bd.tag in {"delete", "replace"} and bd.old:
            old_idx += 1
        if bd.tag in {"insert", "replace"} and bd.new:
            new_idx += 1

    return out


def _extract_for_path(
    path: Path,
    *,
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
            include_page_markers=True,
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


def _safe_name(name: str) -> str:
    # Keep filenames simple and avoid path traversal.
    s = name.replace("\\", "/").split("/")[-1]
    s = "".join(ch if ch.isalnum() or ch in {"-", "_", ".", " "} else "_" for ch in s).strip()
    return s[:120] or "file"


def _safe_stem(name: str) -> str:
    base = _safe_name(name)
    if "." in base:
        base = base.rsplit(".", 1)[0]
    base = base.strip(" .")
    return base or "output"


def _build_pdf_header_text(*, old_name: str, new_name: str, generated_at: str) -> str:
    return f'{old_name} compared to "{new_name}" | Redline compare date: {generated_at}'


def _stamp_pdf_header(
    pdf_path: Path,
    *,
    old_name: str,
    new_name: str,
    generated_at: str,
) -> None:
    import fitz

    pdf_path = pdf_path.resolve()
    tmp_path = pdf_path.with_name(f"{pdf_path.stem}._header_tmp.pdf")
    header_text = _build_pdf_header_text(
        old_name=old_name,
        new_name=new_name,
        generated_at=generated_at,
    )
    doc = fitz.open(str(pdf_path))
    try:
        for page in doc:
            width = float(page.rect.width)
            header_rect = fitz.Rect(36, 10, max(36, width - 36), 28)
            page.insert_textbox(
                header_rect,
                header_text,
                fontsize=8,
                fontname="helv",
                color=(0.35, 0.40, 0.52),
                align=fitz.TEXT_ALIGN_RIGHT,
            )
        doc.save(str(tmp_path), garbage=4, deflate=True)
    finally:
        doc.close()

    tmp_path.replace(pdf_path)


def _append_note(existing_note: str | None, message: str) -> str:
    return message if not existing_note else f"{existing_note} {message}"


def _save_selected_output_copy(
    *,
    generated_files: dict[str, Path],
    selected_format: str,
    output_dir: str,
    output_name: str,
    default_output_dir: str,
) -> list[Path]:
    resolved_dir = output_dir.strip() or default_output_dir.strip()
    if not resolved_dir:
        return []

    target_dir = Path(resolved_dir).expanduser()
    target_dir.mkdir(parents=True, exist_ok=True)

    preferred_key = selected_format if selected_format in {"docx", "pdf", "html", "markdown"} else "docx"
    key = preferred_key if preferred_key in generated_files else None
    if key is None:
        for candidate in ("docx", "pdf", "markdown", "html"):
            if candidate in generated_files:
                key = candidate
                break
    if key is None:
        return []

    stem = _safe_stem(output_name) if output_name.strip() else _safe_stem(generated_files[key].stem)
    ext = ".md" if key == "markdown" else (".html" if key == "html" else (".pdf" if key == "pdf" else ".docx"))
    dst = target_dir / f"{stem}{ext}"
    shutil.copy2(generated_files[key], dst)
    return [dst]


def _blocks_to_ocr_text(blocks: list[str]) -> str:
    lines: list[str] = []
    for block in blocks:
        if block.startswith("[Page ") and block.endswith("]"):
            if lines and lines[-1] != "":
                lines.append("")
            lines.append(block)
            continue
        lines.append(block)
    return "\n".join(lines).strip()


def _write_ocr_docx(text: str, out_path: Path) -> None:
    from docx import Document

    doc = Document()
    doc.add_heading("OCR Text Result", level=1)
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            doc.add_paragraph("")
            continue
        if stripped.startswith("[Page ") and stripped.endswith("]"):
            doc.add_heading(stripped, level=2)
            continue
        doc.add_paragraph(stripped)
    doc.save(str(out_path))


_INDEX_HTML = """<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>FreeRedline</title>
  <link rel="stylesheet" href="/static/app.css" />
</head>
<body>
  <div class="topbar">
    <div class="brandWrap">
      <img src="/static/logo.svg" alt="FreeRedline logo" class="brandLogo" />
      <div class="brand">FreeRedline</div>
    </div>
    <div class="sub" data-i18n="top_subtitle">Word / PDF / Excel Redline Compare</div>
    <div class="topRight">
      <label for="langSelect" data-i18n="language">Language</label>
      <select id="langSelect">
        <option value="en" data-i18n="lang_english">English</option>
        <option value="zh" data-i18n="lang_chinese">Chinese</option>
        <option value="ja" data-i18n="lang_japanese">Japanese</option>
      </select>
    </div>
  </div>

  <div class="layout">
    <aside class="side">
      <div class="modeTabs">
        <button id="tabCompare" class="tabBtn active" data-i18n="tab_compare">Compare</button>
        <button id="tabGit" class="tabBtn" data-i18n="tab_git">Git Diff</button>
        <button id="tabOcr" class="tabBtn" data-i18n="tab_ocr">OCR</button>
      </div>

      <div id="comparePanel">
        <div class="card">
          <div class="h" data-i18n="files">Files</div>
          <label class="field">
            <div class="k" data-i18n="old_file">Old file</div>
            <div id="oldDrop" class="dropZone">
              <div class="dropMain" data-i18n="drop_here">Drop file here or click to choose</div>
              <div id="oldDropName" class="dropName" data-i18n="drop_empty">No file selected</div>
            </div>
            <input id="oldFile" class="fileInputHidden" type="file" />
          </label>
          <label class="field">
            <div class="k" data-i18n="new_file">New file</div>
            <div id="newDrop" class="dropZone">
              <div class="dropMain" data-i18n="drop_here">Drop file here or click to choose</div>
              <div id="newDropName" class="dropName" data-i18n="drop_empty">No file selected</div>
            </div>
            <input id="newFile" class="fileInputHidden" type="file" />
          </label>
        </div>

        <div class="card">
          <div class="h" data-i18n="output">Output</div>
          <label class="field">
            <div class="k" data-i18n="output_path">Output path</div>
            <input id="outputDir" class="mono" placeholder="Auto: source file folder" />
          </label>
          <label class="field">
            <div class="k" data-i18n="output_name">Save file name</div>
            <input id="outputName" class="mono" placeholder="Redline_filename" />
          </label>
          <label class="field">
            <div class="k" data-i18n="page_scope">Pages</div>
            <select id="pageScope">
              <option value="all" data-i18n="all_pages" selected>All pages</option>
              <option value="changed" data-i18n="changed_pages_only">Changed pages only</option>
            </select>
          </label>

          <label class="field row color-row">
            <div class="k" data-i18n="insert_color">Insert color</div>
            <input id="insColor" type="color" value="#1a73e8" />
          </label>
          <label class="field row color-row">
            <div class="k" data-i18n="delete_color">Delete color</div>
            <input id="delColor" type="color" value="#d93025" />
          </label>
        </div>

        <div class="card">
          <div class="h" data-i18n="document_options">Document Options</div>
          <label class="field">
            <div class="k" data-i18n="compare_engine">Compare engine</div>
            <select id="compareEngine">
              <option value="auto" data-i18n="engine_auto" selected>Auto (Highlight engine)</option>
              <option value="word_track_changes" data-i18n="engine_word">Word Track Changes (DOCX only, keeps formatting)</option>
              <option value="highlight" data-i18n="engine_highlight">Text Highlight (all file types)</option>
            </select>
          </label>
          <label class="field">
            <div class="k" data-i18n="track_changes_speed">Track Changes speed</div>
            <select id="trackChangesMode">
              <option value="fast" data-i18n="track_speed_fast" selected>Fast (recommended)</option>
              <option value="full" data-i18n="track_speed_full">Full (more detail, slower)</option>
            </select>
          </label>
          <label class="field">
            <div class="k" data-i18n="docx_revision">DOCX revision</div>
            <select id="docxRevision">
              <option value="final" data-i18n="revision_final" selected>Final (default)</option>
              <option value="original" data-i18n="revision_original">Original</option>
            </select>
          </label>
          <label class="field row toggle-row">
            <div class="k" data-i18n="fmt_change_highlight">Highlight format changes (DOCX only)</div>
            <input id="fmtChangeHighlight" type="checkbox" />
          </label>

          <label class="field">
            <div class="k" data-i18n="ocr">OCR</div>
            <select id="ocr">
              <option value="auto" data-i18n="ocr_auto" selected>Auto (when needed)</option>
              <option value="off" data-i18n="ocr_off">Off</option>
              <option value="on" data-i18n="ocr_on">On (force)</option>
            </select>
          </label>

          <details class="more">
            <summary data-i18n="advanced">Advanced</summary>
            <label class="field">
              <div class="k" data-i18n="ocr_language">OCR language</div>
              <select id="ocrLang">
                <option value="auto" data-i18n="ocr_lang_auto" selected>Auto detect</option>
                <option value="eng" data-i18n="ocr_lang_en">English</option>
                <option value="chi_sim" data-i18n="ocr_lang_zh">Chinese</option>
                <option value="eng+chi_sim" data-i18n="ocr_lang_mixed">Mixed (EN+ZH)</option>
              </select>
            </label>
            <label class="field">
              <div class="k" data-i18n="ocr_cache_folder">OCR cache folder</div>
              <input id="ocrDir" class="mono" value="ocr_text" />
            </label>
            <label class="field row">
              <div class="k" data-i18n="pdf_ocr_dpi">PDF OCR DPI</div>
              <input id="ocrDpi" class="mono" type="number" min="72" max="600" value="300" />
            </label>
            <label class="field row">
              <div class="k" data-i18n="auto_ocr_min_chars">Auto OCR min chars</div>
              <input id="ocrMinChars" class="mono" type="number" min="0" max="1000" value="20" />
            </label>
          </details>
        </div>

        <div class="card">
          <button id="runBtn" class="btn primary" data-i18n="compare">Compare</button>
          <label class="field exportRow">
            <div class="k" data-i18n="export_after_compare">Export after compare</div>
            <div class="inlineActions">
              <select id="exportFormat">
                <option value="docx" data-i18n="fmt_docx" selected>Word (DOCX)</option>
                <option value="pdf" data-i18n="fmt_pdf">PDF</option>
              </select>
              <button id="exportBtn" class="btn" data-i18n="export_now" disabled>Export</button>
            </div>
          </label>
          <label id="docxTrackRow" class="field">
            <div class="k" data-i18n="docx_track_changes">Word track changes</div>
            <select id="docxTrackChanges">
              <option value="off" data-i18n="track_changes_no" selected>No (color highlight)</option>
              <option value="on" data-i18n="track_changes_yes">Yes (Track Changes)</option>
            </select>
          </label>
          <div id="status" class="status" data-status-key="ready" data-i18n="ready">Ready</div>
          <div id="downloads" class="downloads"></div>
        </div>
      </div>

      <div id="gitPanel" class="hidden">
        <div class="card">
          <div class="h" data-i18n="git_files">Git Diff Files</div>
          <label class="field">
            <div class="k" data-i18n="old_file">Old file</div>
            <div id="gitOldDrop" class="dropZone">
              <div class="dropMain" data-i18n="drop_here">Drop file here or click to choose</div>
              <div id="gitOldDropName" class="dropName" data-i18n="drop_empty">No file selected</div>
            </div>
            <input id="gitOldFile" class="fileInputHidden" type="file" />
          </label>
          <label class="field">
            <div class="k" data-i18n="new_file">New file</div>
            <div id="gitNewDrop" class="dropZone">
              <div class="dropMain" data-i18n="drop_here">Drop file here or click to choose</div>
              <div id="gitNewDropName" class="dropName" data-i18n="drop_empty">No file selected</div>
            </div>
            <input id="gitNewFile" class="fileInputHidden" type="file" />
          </label>
        </div>

        <div class="card">
          <div class="h" data-i18n="git_options">Git Diff Options</div>
          <label class="field">
            <div class="k" data-i18n="export_type">Export type</div>
            <select id="gitFormat">
              <option value="html" data-i18n="fmt_html" selected>HTML</option>
              <option value="docx" data-i18n="fmt_docx">Word (DOCX)</option>
              <option value="pdf" data-i18n="fmt_pdf">PDF</option>
            </select>
          </label>
          <label class="field">
            <div class="k" data-i18n="output_path">Output path</div>
            <input id="gitOutputDir" class="mono" placeholder="e.g. D:\\RedlineOutput" />
          </label>
          <label class="field">
            <div class="k" data-i18n="output_name">Save file name</div>
            <input id="gitOutputName" class="mono" placeholder="modified_doc_gitdiff" />
          </label>
          <label class="field row color-row">
            <div class="k" data-i18n="insert_color">Insert color</div>
            <input id="gitInsColor" type="color" value="#1a73e8" />
          </label>
          <label class="field row color-row">
            <div class="k" data-i18n="delete_color">Delete color</div>
            <input id="gitDelColor" type="color" value="#d93025" />
          </label>
          <label class="field">
            <div class="k" data-i18n="ocr">OCR</div>
            <select id="gitOcr">
              <option value="auto" data-i18n="ocr_auto" selected>Auto (when needed)</option>
              <option value="off" data-i18n="ocr_off">Off</option>
              <option value="on" data-i18n="ocr_on">On (force)</option>
            </select>
          </label>
          <details class="more">
            <summary data-i18n="advanced">Advanced</summary>
            <label class="field">
              <div class="k" data-i18n="ocr_language">OCR language</div>
              <select id="gitOcrLang">
                <option value="auto" data-i18n="ocr_lang_auto" selected>Auto detect</option>
                <option value="eng" data-i18n="ocr_lang_en">English</option>
                <option value="chi_sim" data-i18n="ocr_lang_zh">Chinese</option>
                <option value="eng+chi_sim" data-i18n="ocr_lang_mixed">Mixed (EN+ZH)</option>
              </select>
            </label>
            <label class="field">
              <div class="k" data-i18n="ocr_cache_folder">OCR cache folder</div>
              <input id="gitOcrDir" class="mono" value="ocr_text" />
            </label>
            <label class="field row">
              <div class="k" data-i18n="pdf_ocr_dpi">PDF OCR DPI</div>
              <input id="gitOcrDpi" class="mono" type="number" min="72" max="600" value="300" />
            </label>
            <label class="field row">
              <div class="k" data-i18n="auto_ocr_min_chars">Auto OCR min chars</div>
              <input id="gitOcrMinChars" class="mono" type="number" min="0" max="1000" value="20" />
            </label>
            <label class="field">
              <div class="k" data-i18n="docx_revision">DOCX revision</div>
              <select id="gitDocxRevision">
                <option value="final" data-i18n="revision_final" selected>Final (default)</option>
                <option value="original" data-i18n="revision_original">Original</option>
              </select>
            </label>
          </details>
        </div>

        <div class="card">
          <button id="gitRunBtn" class="btn primary" data-i18n="git_compare">Run Git Diff</button>
          <div id="gitStatus" class="status" data-status-key="git_ready" data-i18n="git_ready">Ready for Git Diff</div>
          <div id="gitDownloads" class="downloads"></div>
        </div>
      </div>

      <div id="ocrPanel" class="hidden">
        <div class="card">
          <div class="h" data-i18n="ocr_tool">OCR</div>
          <label class="field">
            <div class="k" data-i18n="ocr_upload_pdf">Upload PDF</div>
            <div id="ocrDrop" class="dropZone">
              <div class="dropMain" data-i18n="drop_here">Drop file here or click to choose</div>
              <div id="ocrDropName" class="dropName" data-i18n="drop_empty">No file selected</div>
            </div>
            <input id="ocrFile" class="fileInputHidden" type="file" accept=".pdf,application/pdf" />
          </label>
          <label class="field">
            <div class="k" data-i18n="ocr_output_mode">Output files</div>
            <select id="ocrOutputMode">
              <option value="both" data-i18n="ocr_output_both" selected>Word + Text</option>
              <option value="docx" data-i18n="ocr_output_word">Word (.docx)</option>
              <option value="txt" data-i18n="ocr_output_text">Text (.txt)</option>
            </select>
          </label>
          <label class="field">
            <div class="k" data-i18n="ocr_language">OCR language</div>
            <select id="ocrOnlyLang">
              <option value="auto" data-i18n="ocr_lang_auto" selected>Auto detect</option>
              <option value="eng" data-i18n="ocr_lang_en">English</option>
              <option value="chi_sim" data-i18n="ocr_lang_zh">Chinese</option>
              <option value="eng+chi_sim" data-i18n="ocr_lang_mixed">Mixed (EN+ZH)</option>
            </select>
          </label>
          <label class="field row">
            <div class="k" data-i18n="pdf_ocr_dpi">PDF OCR DPI</div>
            <input id="ocrOnlyDpi" class="mono" type="number" min="72" max="600" value="300" />
          </label>
          <label class="field">
            <div class="k" data-i18n="ocr_cache_folder">OCR cache folder</div>
            <input id="ocrOnlyDir" class="mono" value="ocr_text" />
          </label>
        </div>
        <div class="card">
          <button id="ocrRunBtn" class="btn primary" data-i18n="ocr_extract">Run OCR</button>
          <div id="ocrStatus" class="status" data-status-key="ocr_ready" data-i18n="ocr_ready">Ready for OCR</div>
          <div id="ocrDownloads" class="downloads"></div>
        </div>
      </div>
    </aside>

    <main class="main">
      <div id="compareMain">
        <div class="previewTop">
          <div class="h" data-i18n="preview">Preview</div>
          <div class="hint" data-i18n="preview_hint">Preview appears here after compare (HTML). Then choose DOCX/PDF export from the left panel.</div>
        </div>
        <iframe id="preview" class="preview" title="preview"></iframe>
      </div>
      <div id="gitMain" class="hidden">
        <div class="previewTop">
          <div class="h" data-i18n="git_preview_title">Git-Style Diff Preview</div>
          <div class="hint" data-i18n="git_preview_hint">Line-by-line diff plus intra-line word highlights.</div>
        </div>
        <iframe id="gitPreview" class="preview" title="git preview"></iframe>
      </div>
      <div id="ocrMain" class="hidden">
        <div class="previewTop">
          <div class="h" data-i18n="ocr_preview_title">OCR Text Preview</div>
          <div class="hint" data-i18n="ocr_preview_hint">Extracted text appears here. Use left panel links to download TXT or DOCX.</div>
        </div>
        <textarea id="ocrPreviewText" class="ocrPreview" readonly placeholder=""></textarea>
      </div>
    </main>
  </div>

  <script src="/static/app.js"></script>
</body>
</html>
"""


_APP_LOGO_SVG = """<svg width="512" height="512" viewBox="0 0 512 512" fill="none" xmlns="http://www.w3.org/2000/svg">
<rect x="18" y="18" width="476" height="476" rx="96" fill="#0B1120"/>
<rect x="112" y="88" width="242" height="336" rx="28" fill="#EFF5FF"/>
<path d="M354 120L402 168V424H354V120Z" fill="#DCE8FD"/>
<rect x="140" y="150" width="190" height="18" rx="9" fill="#CADAF8"/>
<rect x="140" y="190" width="170" height="18" rx="9" fill="#CADAF8"/>
<rect x="140" y="226" width="190" height="18" rx="9" fill="#CADAF8"/>
<rect x="140" y="262" width="160" height="18" rx="9" fill="#CADAF8"/>
<rect x="140" y="306" width="96" height="20" rx="10" fill="#2F8CFF"/>
<rect x="250" y="306" width="102" height="20" rx="10" fill="#EA3943"/>
<rect x="390" y="168" width="24" height="192" rx="10" fill="#EA3943"/>
</svg>
"""


_APP_CSS = """
:root{
  --bg:#0b1220;
  --panel:#0f1a30;
  --card:#111f3a;
  --text:#e8eefc;
  --muted:#9fb0d0;
  --line:rgba(255,255,255,.08);
  --accent:#6aa6ff;
  --btn:#1a73e8;
}
*{box-sizing:border-box}
html,body{height:100%}
body{
  margin:0;
  font-family:system-ui,-apple-system,Segoe UI,Arial,sans-serif;
  color:var(--text);
  background:linear-gradient(180deg,var(--bg),#070b14 60%);
  overflow:hidden;
}
.topbar{
  height:56px;
  padding:0 16px;
  display:flex;
  align-items:center;
  gap:12px;
  border-bottom:1px solid var(--line);
  background:#0f1a30;
  position:sticky;
  top:0;
  z-index:50;
}
.brandWrap{
  display:flex;
  align-items:center;
  gap:10px;
}
.brandLogo{
  width:28px;
  height:28px;
  border-radius:8px;
  box-shadow:0 0 0 1px rgba(255,255,255,.08);
}
.brand{font-weight:700; letter-spacing:.2px}
.sub{color:var(--muted); font-size:13px}
.topRight{
  margin-left:auto;
  display:flex;
  align-items:center;
  gap:8px;
}
.topRight label{
  color:var(--muted);
  font-size:12px;
}
.topRight select{
  width:auto;
  min-width:110px;
  padding:6px 8px;
  border-radius:9px;
}
.layout{
  height:calc(100vh - 56px);
  display:grid;
  grid-template-columns: 360px 1fr;
  overflow:hidden;
  min-height:0;
}
.side{
  padding:0 14px 14px;
  border-right:1px solid var(--line);
  background:#0f1a30;
  overflow-y:auto;
  overflow-x:hidden;
  position:relative;
  min-height:0;
}
.modeTabs{
  display:grid;
  grid-template-columns:1fr 1fr 1fr;
  gap:8px;
  margin:0 -14px 12px;
  padding:10px 14px 8px;
  position:sticky;
  top:0;
  z-index:30;
  background:#0f1a30;
  border-bottom:1px solid rgba(255,255,255,.06);
}
.tabBtn{
  border:1px solid var(--line);
  background:rgba(7,10,18,.6);
  color:var(--text);
  border-radius:10px;
  padding:8px 10px;
  cursor:pointer;
  font-weight:600;
}
.tabBtn.active{
  background:linear-gradient(180deg,rgba(26,115,232,.96),rgba(12,85,186,.96));
  border-color:rgba(255,255,255,.14);
}
.main{
  padding:14px;
  overflow:hidden;
  display:flex;
  flex-direction:column;
  gap:10px;
  min-height:0;
}
.hidden{display:none !important}
#compareMain{height:100%; display:flex; flex-direction:column; gap:10px}
#gitMain{height:100%; display:flex; flex-direction:column; gap:10px}
#ocrMain{height:100%; display:flex; flex-direction:column; gap:10px}
.card{
  background:rgba(17,31,58,.82);
  border:1px solid var(--line);
  border-radius:12px;
  padding:12px;
  margin-bottom:12px;
}
.h{font-size:13px; font-weight:700; margin-bottom:10px}
.field{display:block; margin:10px 0}
.field.row{display:grid; grid-template-columns: 1fr auto 1fr; gap:10px; align-items:center}
.field.row.color-row{grid-template-columns: 1fr auto}
.field.row.toggle-row{grid-template-columns: 1fr auto}
.field.row.toggle-row .k{margin-bottom:0}
.field.row.toggle-row input[type=checkbox]{width:18px; height:18px; accent-color:#22c55e}
.exportRow .k{margin-bottom:8px}
.inlineActions{
  display:grid;
  grid-template-columns:1fr auto;
  gap:8px;
  align-items:center;
}
.inlineActions .btn{
  width:auto;
  min-width:96px;
  padding:8px 14px;
}
.k{color:var(--muted); font-size:12px; margin-bottom:6px}
.fileInputHidden{display:none !important}
input[type=file].fileInputHidden{display:none !important}
.dropZone{
  border:1.5px dashed rgba(140,198,255,.95);
  border-radius:10px;
  padding:10px 12px;
  background:rgba(120,184,255,.28);
  cursor:pointer;
  transition:border-color .15s ease, background .15s ease, box-shadow .15s ease, transform .12s ease;
  box-shadow:0 0 0 1px rgba(140,198,255,.2) inset;
}
.dropZone:hover{
  border-color:rgba(168,214,255,1);
  background:rgba(88,156,255,.48);
  box-shadow:0 0 0 1px rgba(168,214,255,.42) inset;
  transform:translateY(-1px);
}
.dropZone.dragOver{
  border-color:rgba(190,226,255,1);
  background:rgba(62,138,255,.60);
  box-shadow:0 0 0 1px rgba(190,226,255,.5) inset;
}
.dropMain{
  color:var(--text);
  font-size:13px;
}
.dropName{
  margin-top:4px;
  color:var(--muted);
  font-size:12px;
  word-break:break-all;
}
input[type=file], input[type=text], input[type=number], select{
  width:100%;
  padding:8px 10px;
  border-radius:10px;
  border:1px solid var(--line);
  background:rgba(7,10,18,.6);
  color:var(--text);
  outline:none;
}
input[type=color]{
  width:44px;
  height:34px;
  border:1px solid var(--line);
  border-radius:10px;
  background:transparent;
  padding:0;
}
.mono{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace}
.btn{
  width:100%;
  padding:10px 12px;
  border-radius:12px;
  border:1px solid var(--line);
  background:rgba(12,18,34,.8);
  color:var(--text);
  cursor:pointer;
}
.btn.primary{
  background:linear-gradient(180deg,rgba(26,115,232,.96),rgba(12,85,186,.96));
  border-color:rgba(255,255,255,.12);
}
.btn:disabled{opacity:.55; cursor:not-allowed}
.status{margin-top:10px; color:var(--muted); font-size:12px}
.downloads{margin-top:10px; display:flex; gap:8px; flex-wrap:wrap}
.downloads a{
  color:var(--text);
  text-decoration:none;
  border:1px solid var(--line);
  padding:6px 10px;
  border-radius:999px;
  background:rgba(7,10,18,.6);
  font-size:12px;
}
.previewTop{display:flex; align-items:baseline; gap:12px}
.hint{color:var(--muted); font-size:12px}
.preview{
  width:100%;
  height:100%;
  border-radius:12px;
  border:1px solid var(--line);
  background:white;
}
.ocrPreview{
  width:100%;
  height:100%;
  resize:none;
  border-radius:12px;
  border:1px solid var(--line);
  background:rgba(250,251,255,.98);
  color:#16213d;
  padding:12px;
  font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;
  line-height:1.45;
}
.more summary{cursor:pointer; color:var(--muted); font-size:12px; margin-top:4px}
"""


_APP_JS = r"""
const $ = (id) => document.getElementById(id);
const EXPORT_TIMEOUT_MS = 4 * 60 * 1000;

const I18N = {
  en: {
    top_subtitle: "Word / PDF / Excel Redline Compare",
    language: "Language",
    lang_english: "English",
    lang_chinese: "中文",
    lang_japanese: "日语",
    files: "Files",
    old_file: "Old file",
    new_file: "New file",
    drop_here: "Drop file here or click to choose",
    drop_empty: "No file selected",
    output: "Output",
    output_path: "Output path",
    output_name: "Save file name",
    export_type: "Export type",
    format: "Format",
    fmt_docx: "Word (DOCX)",
    fmt_pdf: "PDF",
    fmt_markdown: "Markdown (.md)",
    fmt_html: "HTML",
    page_scope: "Pages",
    pdf_pages: "PDF pages",
    docx_pages: "DOCX pages",
    all_pages: "All pages",
    changed_pages_only: "Changed pages only",
    insert_color: "Insert color",
    delete_color: "Delete color",
    document_options: "Document Options",
    compare_engine: "Compare engine",
    engine_auto: "Auto (Highlight engine)",
    engine_word: "Word Track Changes (DOCX only, keeps formatting)",
    engine_highlight: "Text Highlight (all file types)",
    track_changes_speed: "Track Changes speed",
    track_speed_fast: "Fast (recommended)",
    track_speed_full: "Full (more detail, slower)",
    docx_revision: "DOCX revision",
    revision_final: "Final (default)",
    revision_original: "Original",
    fmt_change_highlight: "Highlight format changes (DOCX only)",
    ocr: "OCR",
    ocr_auto: "Auto (when needed)",
    ocr_off: "Off",
    ocr_on: "On (force)",
    advanced: "Advanced",
    ocr_language: "OCR language",
    ocr_lang_auto: "Auto detect",
    ocr_lang_en: "English",
    ocr_lang_zh: "Chinese",
    ocr_lang_mixed: "Mixed (EN+ZH)",
    ocr_cache_folder: "OCR cache folder",
    pdf_ocr_dpi: "PDF OCR DPI",
    auto_ocr_min_chars: "Auto OCR min chars",
    compare: "Compare",
    preview: "Preview",
    preview_hint: "Preview appears here after compare (HTML). Then choose DOCX/PDF export from the left panel.",
    ready: "Ready",
    choose_files: "Please choose both files.",
    comparing: "Comparing...",
    exporting: "Exporting...",
    export_done: "Export completed",
    export_timeout: "Export timed out",
    export_timeout_diag_1: "Word export exceeded 4 minutes; Word COM may be blocked by a hidden dialog.",
    export_timeout_diag_2: "Close any WINWORD process in Task Manager, then retry export.",
    export_timeout_diag_3: "If file is very large, try Changed pages only first.",
    export_timeout_diag_4: "If Track Changes keeps timing out, switch to color highlight export.",
    compare_first_export: "Please run compare first, then export.",
    export_ready: "ready to export",
    done: "Done",
    format_changes: "format changes",
    revisions: "revisions",
    changed_pages: "changed pages",
    download: "Download",
    error: "Error",
    compare_failed: "Compare failed",
    tab_compare: "Compare",
    tab_git: "Git Diff",
    tab_ocr: "OCR",
    git_files: "Git Diff Files",
    git_options: "Git Diff Options",
    git_compare: "Run Git Diff",
    git_ready: "Ready for Git Diff",
    git_processing: "Running Git Diff...",
    git_done: "Git Diff completed",
    git_failed: "Git Diff failed",
    git_preview_title: "Git-Style Diff Preview",
    git_preview_hint: "Line-by-line diff plus intra-line word highlights.",
    ocr_tool: "OCR Tool",
    ocr_upload_pdf: "Upload PDF",
    ocr_output_mode: "Output files",
    ocr_output_both: "Word + Text",
    ocr_output_word: "Word (.docx)",
    ocr_output_text: "Text (.txt)",
    ocr_extract: "Run OCR",
    ocr_ready: "Ready for OCR",
    ocr_preview_title: "OCR Text Preview",
    ocr_preview_hint: "Extracted text appears here. Use left panel links to download TXT or DOCX.",
    ocr_choose_file: "Please choose a PDF file.",
    ocr_processing: "Running OCR...",
    ocr_failed: "OCR failed",
    ocr_done: "OCR completed",
    ocr_pages: "pages",
    ocr_chars: "chars",
    export_after_compare: "Export after compare",
    export_now: "Export",
    docx_track_changes: "Word track changes",
    track_changes_no: "No (color highlight)",
    track_changes_yes: "Yes (Track Changes)",
  },
  zh: {
    top_subtitle: "Word / PDF / Excel 红线对比",
    language: "语言",
    lang_english: "English",
    lang_chinese: "中文",
    lang_japanese: "日语",
    files: "文件",
    old_file: "旧版本文件",
    new_file: "新版本文件",
    drop_here: "把文件拖到这里，或点击选择",
    drop_empty: "未选择文件",
    output: "输出",
    output_path: "输出路径",
    output_name: "保存文件名",
    export_type: "导出文件类型",
    format: "格式",
    fmt_docx: "Word（DOCX）",
    fmt_pdf: "PDF",
    fmt_markdown: "Markdown（.md）",
    fmt_html: "HTML",
    page_scope: "页面范围",
    pdf_pages: "PDF页面",
    docx_pages: "DOCX页面",
    all_pages: "全部页面",
    changed_pages_only: "仅变更页面",
    insert_color: "新增颜色",
    delete_color: "删除颜色",
    document_options: "文档选项",
    compare_engine: "对比引擎",
    engine_auto: "自动（使用文本高亮引擎）",
    engine_word: "Word Track Changes（仅 DOCX，尽量保留格式）",
    engine_highlight: "文本高亮（所有文件类型）",
    track_changes_speed: "Track Changes 速度",
    track_speed_fast: "快速（推荐）",
    track_speed_full: "完整（更详细，更慢）",
    docx_revision: "DOCX 修订视图",
    revision_final: "最终版（默认）",
    revision_original: "原始版",
    fmt_change_highlight: "高亮格式变更（仅 DOCX）",
    ocr: "OCR",
    ocr_auto: "自动（需要时）",
    ocr_off: "关闭",
    ocr_on: "开启（强制）",
    advanced: "高级",
    ocr_language: "OCR语言",
    ocr_lang_auto: "自动识别",
    ocr_lang_en: "英文",
    ocr_lang_zh: "中文",
    ocr_lang_mixed: "中英混合",
    ocr_cache_folder: "OCR缓存目录",
    pdf_ocr_dpi: "PDF OCR DPI",
    auto_ocr_min_chars: "自动OCR最小字符数",
    compare: "开始对比",
    preview: "预览",
    preview_hint: "对比后会在这里显示预览（HTML），然后在左侧选择导出 DOCX/PDF。",
    ready: "准备就绪",
    choose_files: "请先选择两个文件。",
    comparing: "正在对比...",
    exporting: "正在导出...",
    export_done: "导出完成",
    export_timeout: "导出超时",
    export_timeout_diag_1: "Word 导出超过 4 分钟，可能被隐藏弹窗阻塞。",
    export_timeout_diag_2: "请在任务管理器结束 WINWORD 进程后重试。",
    export_timeout_diag_3: "如果文档很大，建议先导出“仅变更页面”。",
    export_timeout_diag_4: "若 Track Changes 仍超时，可切换为颜色高亮导出。",
    compare_first_export: "请先完成对比，再导出。",
    export_ready: "可导出",
    done: "完成",
    format_changes: "格式变更",
    revisions: "修订数",
    changed_pages: "变更页数",
    download: "下载",
    error: "错误",
    compare_failed: "对比失败",
    tab_compare: "对比",
    tab_git: "Git风对比",
    tab_ocr: "OCR",
    git_files: "Git对比文件",
    git_options: "Git对比选项",
    git_compare: "开始Git对比",
    git_ready: "Git 对比准备就绪",
    git_processing: "正在执行 Git 对比...",
    git_done: "Git 对比完成",
    git_failed: "Git 对比失败",
    git_preview_title: "Git风格对比预览",
    git_preview_hint: "逐行 diff + 行内逐词高亮。",
    ocr_tool: "OCR工具",
    ocr_upload_pdf: "上传PDF",
    ocr_output_mode: "输出文件",
    ocr_output_both: "Word + 文本",
    ocr_output_word: "Word（.docx）",
    ocr_output_text: "文本（.txt）",
    ocr_extract: "开始OCR",
    ocr_ready: "OCR 准备就绪",
    ocr_preview_title: "OCR 文本预览",
    ocr_preview_hint: "识别出的文本会显示在这里。可在左侧下载 TXT 或 DOCX。",
    ocr_choose_file: "请先选择一个 PDF 文件。",
    ocr_processing: "正在执行 OCR...",
    ocr_failed: "OCR 失败",
    ocr_done: "OCR 完成",
    ocr_pages: "页",
    ocr_chars: "字符",
    export_after_compare: "对比后导出",
    export_now: "导出",
    docx_track_changes: "Word修订模式",
    track_changes_no: "否（红蓝高亮）",
    track_changes_yes: "是（Track Changes）",
  },
  ja: {
    top_subtitle: "Word / PDF / Excel 赤入れ比較",
    language: "言語",
    lang_english: "English",
    lang_chinese: "中文",
    lang_japanese: "日本語",
    files: "ファイル",
    old_file: "旧版ファイル",
    new_file: "新版ファイル",
    drop_here: "ここにファイルをドロップ、またはクリックして選択",
    drop_empty: "ファイル未選択",
    output: "出力",
    output_path: "出力先パス",
    output_name: "保存ファイル名",
    export_type: "エクスポート形式",
    format: "形式",
    fmt_docx: "Word（DOCX）",
    fmt_pdf: "PDF",
    fmt_markdown: "Markdown（.md）",
    fmt_html: "HTML",
    page_scope: "ページ範囲",
    pdf_pages: "PDFページ",
    docx_pages: "DOCXページ",
    all_pages: "全ページ",
    changed_pages_only: "変更ページのみ",
    insert_color: "追加色",
    delete_color: "削除色",
    document_options: "文書オプション",
    compare_engine: "比較エンジン",
    engine_auto: "自動（ハイライトエンジン）",
    engine_word: "Word Track Changes（DOCXのみ、書式維持）",
    engine_highlight: "テキストハイライト（全形式）",
    track_changes_speed: "Track Changes 速度",
    track_speed_fast: "高速（推奨）",
    track_speed_full: "完全（詳細重視・低速）",
    docx_revision: "DOCX表示モード",
    revision_final: "最終版（既定）",
    revision_original: "原稿版",
    fmt_change_highlight: "書式変更をハイライト（DOCXのみ）",
    ocr: "OCR",
    ocr_auto: "自動（必要時）",
    ocr_off: "オフ",
    ocr_on: "オン（強制）",
    advanced: "詳細",
    ocr_language: "OCR言語",
    ocr_lang_auto: "自動判定",
    ocr_lang_en: "英語",
    ocr_lang_zh: "中国語",
    ocr_lang_mixed: "英中混在",
    ocr_cache_folder: "OCRキャッシュフォルダ",
    pdf_ocr_dpi: "PDF OCR DPI",
    auto_ocr_min_chars: "自動OCR最小文字数",
    compare: "比較開始",
    preview: "プレビュー",
    preview_hint: "比較後のプレビュー（HTML）をここに表示します。左側で DOCX/PDF を選んでエクスポートできます。",
    ready: "準備完了",
    choose_files: "2つのファイルを選択してください。",
    comparing: "比較中...",
    exporting: "エクスポート中...",
    export_done: "エクスポート完了",
    export_timeout: "エクスポートがタイムアウトしました",
    export_timeout_diag_1: "Word エクスポートが 4 分を超えました。非表示ダイアログで停止している可能性があります。",
    export_timeout_diag_2: "タスク マネージャーで WINWORD を終了して再実行してください。",
    export_timeout_diag_3: "ファイルが大きい場合は、まず「変更ページのみ」で出力してください。",
    export_timeout_diag_4: "Track Changes で続けて失敗する場合は、色ハイライト出力に切り替えてください。",
    compare_first_export: "先に比較を実行してからエクスポートしてください。",
    export_ready: "エクスポート可能",
    done: "完了",
    format_changes: "書式変更",
    revisions: "修正数",
    changed_pages: "変更ページ数",
    download: "ダウンロード",
    error: "エラー",
    compare_failed: "比較に失敗しました",
    tab_compare: "比較",
    tab_git: "Git差分",
    tab_ocr: "OCR",
    git_files: "Git差分ファイル",
    git_options: "Git差分オプション",
    git_compare: "Git差分を実行",
    git_ready: "Git差分の準備完了",
    git_processing: "Git差分を実行中...",
    git_done: "Git差分が完了しました",
    git_failed: "Git差分に失敗しました",
    git_preview_title: "Gitスタイル差分プレビュー",
    git_preview_hint: "行単位diff + 行内単語ハイライト。",
    ocr_tool: "OCRツール",
    ocr_upload_pdf: "PDFをアップロード",
    ocr_output_mode: "出力ファイル",
    ocr_output_both: "Word + テキスト",
    ocr_output_word: "Word（.docx）",
    ocr_output_text: "テキスト（.txt）",
    ocr_extract: "OCR実行",
    ocr_ready: "OCR準備完了",
    ocr_preview_title: "OCRテキストプレビュー",
    ocr_preview_hint: "抽出テキストをここに表示します。左側からTXT/DOCXをダウンロードできます。",
    ocr_choose_file: "PDFファイルを選択してください。",
    ocr_processing: "OCR 実行中...",
    ocr_failed: "OCRに失敗しました",
    ocr_done: "OCR完了",
    ocr_pages: "ページ",
    ocr_chars: "文字",
    export_after_compare: "比較後にエクスポート",
    export_now: "エクスポート",
    docx_track_changes: "Wordの変更履歴",
    track_changes_no: "いいえ（色ハイライト）",
    track_changes_yes: "はい（Track Changes）",
  }
};

let currentLang = localStorage.getItem("freeredline_lang") || "en";

function t(key) {
  const table = I18N[currentLang] || I18N.en;
  return table[key] || I18N.en[key] || key;
}

function applyLanguage(lang) {
  if (!I18N[lang]) lang = "en";
  currentLang = lang;
  localStorage.setItem("freeredline_lang", lang);
  document.documentElement.lang = lang === "zh" ? "zh-CN" : (lang === "ja" ? "ja" : "en");

  document.querySelectorAll("[data-i18n]").forEach((el) => {
    const key = el.getAttribute("data-i18n");
    if (key) {
      el.textContent = t(key);
    }
  });

  if ($("langSelect").value !== lang) {
    $("langSelect").value = lang;
  }

  const statusKey = $("status").getAttribute("data-status-key");
  if (statusKey) {
    setStatusByKey(statusKey);
  }
  const ocrStatusKey = $("ocrStatus").getAttribute("data-status-key");
  if (ocrStatusKey) {
    setOcrStatusByKey(ocrStatusKey);
  }
  const gitStatusKey = $("gitStatus").getAttribute("data-status-key");
  if (gitStatusKey) {
    setGitStatusByKey(gitStatusKey);
  }
  refreshDropFileName("oldFile", "oldDropName");
  refreshDropFileName("newFile", "newDropName");
  refreshDropFileName("gitOldFile", "gitOldDropName");
  refreshDropFileName("gitNewFile", "gitNewDropName");
  refreshDropFileName("ocrFile", "ocrDropName");
}

function setStatus(text, statusKey = null) {
  $("status").textContent = text;
  if (statusKey) {
    $("status").setAttribute("data-status-key", statusKey);
  } else {
    $("status").removeAttribute("data-status-key");
  }
}

function setStatusByKey(statusKey) {
  setStatus(t(statusKey), statusKey);
}

function setOcrStatus(text, statusKey = null) {
  $("ocrStatus").textContent = text;
  if (statusKey) {
    $("ocrStatus").setAttribute("data-status-key", statusKey);
  } else {
    $("ocrStatus").removeAttribute("data-status-key");
  }
}

function setOcrStatusByKey(statusKey) {
  setOcrStatus(t(statusKey), statusKey);
}

function setGitStatus(text, statusKey = null) {
  $("gitStatus").textContent = text;
  if (statusKey) {
    $("gitStatus").setAttribute("data-status-key", statusKey);
  } else {
    $("gitStatus").removeAttribute("data-status-key");
  }
}

function setGitStatusByKey(statusKey) {
  setGitStatus(t(statusKey), statusKey);
}

function setDownloads(downloads) {
  const box = $("downloads");
  box.innerHTML = "";
  const entries = Object.entries(downloads || {});
  if (!entries.length) return;
  for (const [k, url] of entries) {
    const a = document.createElement("a");
    a.href = url;
    a.target = "_blank";
    a.rel = "noopener";
    a.textContent = `${t("download")} ${k.toUpperCase()}`;
    box.appendChild(a);
  }
}

function setOcrDownloads(downloads) {
  const box = $("ocrDownloads");
  box.innerHTML = "";
  const entries = Object.entries(downloads || {});
  if (!entries.length) return;
  for (const [k, url] of entries) {
    const a = document.createElement("a");
    a.href = url;
    a.target = "_blank";
    a.rel = "noopener";
    a.textContent = `${t("download")} ${k.toUpperCase()}`;
    box.appendChild(a);
  }
}

function setGitDownloads(downloads) {
  const box = $("gitDownloads");
  box.innerHTML = "";
  const entries = Object.entries(downloads || {});
  if (!entries.length) return;
  for (const [k, url] of entries) {
    const a = document.createElement("a");
    a.href = url;
    a.target = "_blank";
    a.rel = "noopener";
    a.textContent = `${t("download")} ${k.toUpperCase()}`;
    box.appendChild(a);
  }
}

function activateMode(mode) {
  const isCompare = mode === "compare";
  const isGit = mode === "git";
  const isOcr = mode === "ocr";
  $("comparePanel").classList.toggle("hidden", !isCompare);
  $("gitPanel").classList.toggle("hidden", !isGit);
  $("ocrPanel").classList.toggle("hidden", !isOcr);
  $("compareMain").classList.toggle("hidden", !isCompare);
  $("gitMain").classList.toggle("hidden", !isGit);
  $("ocrMain").classList.toggle("hidden", !isOcr);
  $("tabCompare").classList.toggle("active", isCompare);
  $("tabGit").classList.toggle("active", isGit);
  $("tabOcr").classList.toggle("active", isOcr);
}

function refreshDropFileName(inputId, labelId) {
  const input = $(inputId);
  const label = $(labelId);
  if (!input || !label) return;
  const file = input.files && input.files[0] ? input.files[0] : null;
  label.textContent = file ? file.name : t("drop_empty");
}

function assignSingleFile(input, file) {
  try {
    const dt = new DataTransfer();
    dt.items.add(file);
    input.files = dt.files;
    input.dispatchEvent(new Event("change", { bubbles: true }));
    return true;
  } catch (_e) {
    return false;
  }
}

function bindDropZone(zoneId, inputId, labelId, onChange = null) {
  const zone = $(zoneId);
  const input = $(inputId);
  const label = $(labelId);
  if (!zone || !input || !label) return;

  const update = () => {
    refreshDropFileName(inputId, labelId);
    if (onChange) onChange();
  };

  zone.addEventListener("click", () => input.click());
  input.addEventListener("change", update);

  const activate = (e) => {
    e.preventDefault();
    e.stopPropagation();
    zone.classList.add("dragOver");
  };
  const deactivate = (e) => {
    e.preventDefault();
    e.stopPropagation();
    zone.classList.remove("dragOver");
  };
  zone.addEventListener("dragenter", activate);
  zone.addEventListener("dragover", activate);
  zone.addEventListener("dragleave", deactivate);
  zone.addEventListener("drop", (e) => {
    deactivate(e);
    const files = e.dataTransfer && e.dataTransfer.files ? e.dataTransfer.files : null;
    if (!files || !files.length) return;
    if (!assignSingleFile(input, files[0])) {
      input.click();
    }
  });

  refreshDropFileName(inputId, labelId);
}

function forceHideNativeFileInputs() {
  ["oldFile", "newFile", "gitOldFile", "gitNewFile", "ocrFile"].forEach((id) => {
    const input = $(id);
    if (!input) return;
    input.classList.add("fileInputHidden");
    input.style.display = "none";
  });
}

let compareCompleted = false;

function markCompareAsStale() {
  compareCompleted = false;
  $("exportBtn").disabled = true;
  setDownloads({});
}

function updateDocxTrackControl() {
  const isDocx = $("exportFormat").value === "docx";
  $("docxTrackRow").classList.toggle("hidden", !isDocx);
}

function getComparePreviewFormat() {
  return "html";
}

function buildCompareForm(selectedFormat, previewOnly = false) {
  const form = new FormData();
  form.append("old_file", $("oldFile").files[0]);
  form.append("new_file", $("newFile").files[0]);
  form.append("output_dir", $("outputDir").value);
  form.append("output_name", $("outputName").value);
  form.append("new_file_dir_hint", detectFileDirectory("newFile") || "");
  form.append("format", selectedFormat);
  form.append("page_scope", $("pageScope").value);
  form.append("pdf_pages", $("pageScope").value);
  form.append("docx_pages", $("pageScope").value);
  if (previewOnly) {
    form.append("compare_engine", "highlight");
    form.append("docx_track_changes", "off");
  } else {
    form.append("compare_engine", $("compareEngine").value);
    form.append("docx_track_changes", $("docxTrackChanges").value);
  }
  form.append("track_changes_mode", $("trackChangesMode").value);
  form.append("format_change_highlight", $("fmtChangeHighlight").checked ? "on" : "off");
  form.append("ins_color", $("insColor").value);
  form.append("del_color", $("delColor").value);
  form.append("docx_revision", $("docxRevision").value);
  form.append("ocr", $("ocr").value);
  form.append("ocr_lang", $("ocrLang").value);
  form.append("ocr_dir", $("ocrDir").value);
  form.append("ocr_dpi", $("ocrDpi").value);
  form.append("ocr_min_chars", $("ocrMinChars").value);
  return form;
}

function buildStatusSummary(data, doneKey = "done") {
  const s = data.stats || {};
  let msg = `${t(doneKey)}. +${s.insert_blocks||0} / -${s.delete_blocks||0} / ~${s.replace_blocks||0}`;
  if (s.format_blocks !== undefined) {
    msg += ` | ${t("format_changes")}: ${s.format_blocks}`;
  }
  if (s.revision_count !== undefined) {
    msg += ` | ${t("revisions")}: ${s.revision_count}`;
  }
  if (s.changed_pages !== undefined) {
    msg += ` | ${t("changed_pages")}: ${s.changed_pages}`;
  }
  if (data.note) {
    msg += ` | ${data.note}`;
  }
  return msg;
}

function filterPrimaryDownload(downloads, preferredFormat) {
  if (!downloads || typeof downloads !== "object") return {};
  if (downloads[preferredFormat]) {
    return { [preferredFormat]: downloads[preferredFormat] };
  }
  if (downloads.docx || downloads.pdf) {
    const out = {};
    if (downloads.docx) out.docx = downloads.docx;
    if (downloads.pdf) out.pdf = downloads.pdf;
    return out;
  }
  return downloads;
}

async function fetchJsonWithTimeout(url, options, timeoutMs) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const res = await fetch(url, { ...options, signal: controller.signal });
    const data = await res.json();
    return { res, data };
  } finally {
    clearTimeout(timer);
  }
}

function buildExportTimeoutDiagnosis() {
  const notes = [
    t("export_timeout_diag_1"),
    t("export_timeout_diag_2"),
    t("export_timeout_diag_3"),
  ];
  if ($("docxTrackChanges").value === "on") {
    notes.push(t("export_timeout_diag_4"));
  }
  return notes.join(" | ");
}

function detectFileDirectory(inputId) {
  const input = $(inputId);
  if (!input || !input.files || !input.files[0]) return "";
  const file = input.files[0];

  const candidates = [];
  if (typeof file.path === "string" && file.path.trim()) {
    candidates.push(file.path.trim());
  }
  if (typeof input.value === "string" && input.value.trim()) {
    candidates.push(input.value.trim());
  }

  for (const rawPath of candidates) {
    let normalized = rawPath.replace(/\//g, "\\");
    const fakePrefix = "C:\\fakepath\\";
    if (normalized.toLowerCase().startsWith(fakePrefix.toLowerCase())) {
      continue;
    }
    const cut = normalized.lastIndexOf("\\");
    if (cut > 1) {
      return normalized.slice(0, cut);
    }
  }
  return "";
}

$("langSelect").addEventListener("change", (e) => applyLanguage(e.target.value));
applyLanguage(currentLang);
$("tabCompare").addEventListener("click", () => activateMode("compare"));
$("tabGit").addEventListener("click", () => activateMode("git"));
$("tabOcr").addEventListener("click", () => activateMode("ocr"));
$("exportFormat").addEventListener("change", updateDocxTrackControl);
activateMode("compare");
forceHideNativeFileInputs();
bindDropZone("oldDrop", "oldFile", "oldDropName", markCompareAsStale);
bindDropZone("newDrop", "newFile", "newDropName", () => {
  suggestOutputNameFromNewFile();
  markCompareAsStale();
});
bindDropZone("gitOldDrop", "gitOldFile", "gitOldDropName");
bindDropZone("gitNewDrop", "gitNewFile", "gitNewDropName", suggestGitOutputNameFromNewFile);
bindDropZone("ocrDrop", "ocrFile", "ocrDropName");
updateDocxTrackControl();
markCompareAsStale();

function suggestOutputNameFromNewFile() {
  const newFile = $("newFile").files[0];
  if (!newFile || !newFile.name) return;

  const currentName = ($("outputName").value || "").trim();
  if (!currentName) {
    const idx = newFile.name.lastIndexOf(".");
    const stem = idx > 0 ? newFile.name.slice(0, idx) : newFile.name;
    $("outputName").value = `Redline_${stem}`;
  }

  const currentDir = ($("outputDir").value || "").trim();
  if (!currentDir) {
    const detectedDir = detectFileDirectory("newFile");
    if (detectedDir) {
      $("outputDir").value = detectedDir;
    }
  }
}

function suggestGitOutputNameFromNewFile() {
  const newFile = $("gitNewFile").files[0];
  if (!newFile || !newFile.name) return;

  const currentName = ($("gitOutputName").value || "").trim();
  if (!currentName) {
    const idx = newFile.name.lastIndexOf(".");
    const stem = idx > 0 ? newFile.name.slice(0, idx) : newFile.name;
    $("gitOutputName").value = `Redline_${stem}`;
  }

  const currentDir = ($("gitOutputDir").value || "").trim();
  if (!currentDir) {
    const detectedDir = detectFileDirectory("gitNewFile");
    if (detectedDir) {
      $("gitOutputDir").value = detectedDir;
    }
  }
}

$("runBtn").addEventListener("click", async () => {
  const oldFile = $("oldFile").files[0];
  const newFile = $("newFile").files[0];
  if (!oldFile || !newFile) {
    setStatusByKey("choose_files");
    return;
  }

  $("runBtn").disabled = true;
  $("exportBtn").disabled = true;
  compareCompleted = false;
  setStatusByKey("comparing");
  setDownloads({});

  const form = buildCompareForm(getComparePreviewFormat(), true);

  try {
    const res = await fetch("/api/compare", { method: "POST", body: form });
    const data = await res.json();
    if (!res.ok) {
      throw new Error(data.error || t("compare_failed"));
    }

    compareCompleted = true;
    $("exportBtn").disabled = false;
    setStatus(`${buildStatusSummary(data)} | ${t("export_ready")}`);
    setDownloads({});
    $("preview").src = data.preview_url + "?t=" + Date.now();
  } catch (e) {
    compareCompleted = false;
    $("exportBtn").disabled = true;
    setStatus(`${t("error")}: ` + (e && e.message ? e.message : String(e)));
  } finally {
    $("runBtn").disabled = false;
  }
});

$("exportBtn").addEventListener("click", async () => {
  if (!compareCompleted) {
    setStatusByKey("compare_first_export");
    return;
  }

  const oldFile = $("oldFile").files[0];
  const newFile = $("newFile").files[0];
  if (!oldFile || !newFile) {
    setStatusByKey("choose_files");
    return;
  }

  const exportFormat = $("exportFormat").value;
  $("runBtn").disabled = true;
  $("exportBtn").disabled = true;
  setStatusByKey("exporting");
  setDownloads({});

  const form = buildCompareForm(exportFormat, false);

  try {
    const { res, data } = await fetchJsonWithTimeout(
      "/api/compare",
      { method: "POST", body: form },
      EXPORT_TIMEOUT_MS
    );
    if (!res.ok) {
      throw new Error(data.error || t("compare_failed"));
    }

    setDownloads(filterPrimaryDownload(data.downloads, exportFormat));
    setStatus(`${buildStatusSummary(data, "export_done")} | ${exportFormat.toUpperCase()}`);
    $("preview").src = data.preview_url + "?t=" + Date.now();
  } catch (e) {
    if (e && e.name === "AbortError") {
      setStatus(`${t("error")}: ${t("export_timeout")} (4 min) | ${buildExportTimeoutDiagnosis()}`);
      return;
    }
    setStatus(`${t("error")}: ` + (e && e.message ? e.message : String(e)));
  } finally {
    $("runBtn").disabled = false;
    $("exportBtn").disabled = !compareCompleted;
  }
});

$("gitRunBtn").addEventListener("click", async () => {
  const oldFile = $("gitOldFile").files[0];
  const newFile = $("gitNewFile").files[0];
  if (!oldFile || !newFile) {
    setGitStatusByKey("choose_files");
    return;
  }

  $("gitRunBtn").disabled = true;
  setGitStatusByKey("git_processing");
  setGitDownloads({});

  const form = new FormData();
  form.append("old_file", oldFile);
  form.append("new_file", newFile);
  form.append("format", $("gitFormat").value);
  form.append("output_dir", $("gitOutputDir").value);
  form.append("output_name", $("gitOutputName").value);
  form.append("new_file_dir_hint", detectFileDirectory("gitNewFile") || "");
  form.append("ins_color", $("gitInsColor").value);
  form.append("del_color", $("gitDelColor").value);
  form.append("ocr", $("gitOcr").value);
  form.append("ocr_lang", $("gitOcrLang").value);
  form.append("ocr_dir", $("gitOcrDir").value);
  form.append("ocr_dpi", $("gitOcrDpi").value);
  form.append("ocr_min_chars", $("gitOcrMinChars").value);
  form.append("docx_revision", $("gitDocxRevision").value);

  try {
    const res = await fetch("/api/git_diff", { method: "POST", body: form });
    const data = await res.json();
    if (!res.ok) {
      throw new Error(data.error || t("git_failed"));
    }
    const s = data.stats || {};
    let msg = `${t("git_done")}. +${s.insert_blocks||0} / -${s.delete_blocks||0} / ~${s.replace_blocks||0}`;
    if (data.note) {
      msg += ` | ${data.note}`;
    }
    setGitStatus(msg);
    setGitDownloads(data.downloads || {});
    $("gitPreview").src = data.preview_url + "?t=" + Date.now();
    activateMode("git");
  } catch (e) {
    setGitStatus(`${t("error")}: ` + (e && e.message ? e.message : String(e)));
  } finally {
    $("gitRunBtn").disabled = false;
  }
});

$("ocrRunBtn").addEventListener("click", async () => {
  const ocrFile = $("ocrFile").files[0];
  if (!ocrFile) {
    setOcrStatusByKey("ocr_choose_file");
    return;
  }

  $("ocrRunBtn").disabled = true;
  setOcrStatusByKey("ocr_processing");
  setOcrDownloads({});
  $("ocrPreviewText").value = "";

  const form = new FormData();
  form.append("ocr_file", ocrFile);
  form.append("ocr_output_mode", $("ocrOutputMode").value);
  form.append("ocr_lang", $("ocrOnlyLang").value || "eng");
  form.append("ocr_dir", $("ocrOnlyDir").value || "ocr_text");
  form.append("ocr_dpi", $("ocrOnlyDpi").value || "300");
  form.append("ocr", "on");

  try {
    const res = await fetch("/api/ocr", { method: "POST", body: form });
    const data = await res.json();
    if (!res.ok) {
      throw new Error(data.error || t("ocr_failed"));
    }

    const s = data.stats || {};
    const msg = `${t("ocr_done")}. ${t("ocr_pages")}: ${s.pages || 0} | ${t("ocr_chars")}: ${s.chars || 0}`;
    setOcrStatus(msg);
    setOcrDownloads(data.downloads || {});
    $("ocrPreviewText").value = data.preview_text || "";
    activateMode("ocr");
  } catch (e) {
    setOcrStatus(`${t("error")}: ` + (e && e.message ? e.message : String(e)));
  } finally {
    $("ocrRunBtn").disabled = false;
  }
});
"""


if __name__ == "__main__":
    main()

