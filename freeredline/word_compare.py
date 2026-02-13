from __future__ import annotations

"""
Word-native compare helpers.

This path is used when users want true Track Changes behavior and maximum
format retention. It requires Microsoft Word on Windows.
"""

from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class WordCompareStats:
    insert_blocks: int
    delete_blocks: int
    replace_blocks: int
    revision_count: int


@dataclass(frozen=True)
class WordCompareResult:
    stats: WordCompareStats
    changed_pages: list[int]


@dataclass(frozen=True)
class RedlineSummary:
    insert_blocks: int
    delete_blocks: int
    replace_blocks: int
    revision_count: int
    changed_pages: int


def compare_docx_with_track_changes(
    old_docx: Path,
    new_docx: Path,
    out_docx: Path,
    *,
    author: str = "FreeRedline",
    include_format_changes: bool = True,
    speed_mode: str = "fast",
) -> WordCompareResult:
    """
    Compare two DOCX files using Microsoft Word's CompareDocuments feature.
    """
    old_docx = old_docx.resolve()
    new_docx = new_docx.resolve()
    out_docx = out_docx.resolve()
    out_docx.parent.mkdir(parents=True, exist_ok=True)

    try:
        import pythoncom
        from win32com.client import DispatchEx, constants
    except Exception as e:  # pragma: no cover
        raise RuntimeError(
            "Word Track Changes mode requires pywin32 and Microsoft Word on Windows."
        ) from e

    pythoncom.CoInitialize()
    word = DispatchEx("Word.Application")
    _configure_word_app(word)

    old_doc = None
    new_doc = None
    compared = None

    try:
        old_doc = _open_doc_readonly(word, old_docx)
        new_doc = _open_doc_readonly(word, new_docx)

        compare_destination_new = _word_const(constants, "wdCompareDestinationNew", 2)
        granularity_word = _word_const(constants, "wdGranularityWordLevel", 1)
        mode = (speed_mode or "fast").strip().lower()
        if mode not in {"fast", "full"}:
            mode = "fast"
        compare_formatting = bool(include_format_changes)
        compare_whitespace = mode == "full"
        compare_headers = mode == "full"
        compare_footnotes = mode == "full"
        compare_textboxes = mode == "full"
        compare_fields = mode == "full"
        compare_comments = mode == "full"
        compare_moves = mode == "full"
        compared = word.CompareDocuments(
            old_doc,
            new_doc,
            compare_destination_new,
            granularity_word,
            compare_formatting,  # CompareFormatting
            True,   # CompareCaseChanges
            compare_whitespace,  # CompareWhitespace
            True,   # CompareTables
            compare_headers,  # CompareHeaders
            compare_footnotes,  # CompareFootnotes
            compare_textboxes,  # CompareTextboxes
            compare_fields,  # CompareFields
            compare_comments,  # CompareComments
            compare_moves,  # CompareMoves
            author,
            True,   # IgnoreAllComparisonWarnings
        )

        # Ensure revisions are visible when users open the generated DOCX/PDF.
        with _ignore_exceptions():
            compared.ShowRevisions = True
        with _ignore_exceptions():
            compared.PrintRevisions = True
        with _ignore_exceptions():
            view = compared.Windows(1).View
            view.ShowRevisionsAndComments = True
            view.RevisionsView = _word_const(constants, "wdRevisionsViewFinal", 0)

        stats = _collect_revision_stats(compared, constants)
        changed_pages = _collect_changed_pages(compared, constants)

        compared.SaveAs2(str(out_docx), FileFormat=_word_const(constants, "wdFormatDocumentDefault", 16))
        return WordCompareResult(stats=stats, changed_pages=changed_pages)
    finally:
        # Close in reverse order and avoid save prompts.
        if compared is not None:
            try:
                compared.Close(False)
            except Exception:
                pass
        if new_doc is not None:
            try:
                new_doc.Close(False)
            except Exception:
                pass
        if old_doc is not None:
            try:
                old_doc.Close(False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def append_summary_page_docx(
    docx_path: Path,
    *,
    summary: RedlineSummary,
) -> None:
    """
    Append a final summary page to an existing DOCX using Word automation.
    This keeps Word-native revision markup intact.
    """
    docx_path = docx_path.resolve()
    if not docx_path.exists():
        raise FileNotFoundError(f"DOCX not found for summary append: {docx_path}")

    try:
        import pythoncom
        from win32com.client import DispatchEx, constants
    except Exception as e:  # pragma: no cover
        raise RuntimeError(
            "Appending DOCX summary requires pywin32 and Microsoft Word on Windows."
        ) from e

    pythoncom.CoInitialize()
    word = DispatchEx("Word.Application")
    _configure_word_app(word)
    doc = None
    try:
        doc = _open_doc_writable(word, docx_path)
        doc.TrackRevisions = False

        end_range = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        end_range.InsertBreak(_word_const(constants, "wdPageBreak", 7))

        summary_text = (
            "Redline Summary\r"
            f"Inserted changes: {summary.insert_blocks}\r"
            f"Deleted changes: {summary.delete_blocks}\r"
            f"Replaced/other changes: {summary.replace_blocks}\r"
            f"Total revisions: {summary.revision_count}\r"
            f"Changed pages: {summary.changed_pages}\r"
        )
        write_range = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        write_range.InsertAfter(summary_text)

        doc.Save()
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def export_docx_to_pdf_with_word(docx_path: Path, out_pdf: Path) -> None:
    docx_path = docx_path.resolve()
    out_pdf = out_pdf.resolve()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)

    try:
        import pythoncom
        from win32com.client import DispatchEx, constants
    except Exception as e:  # pragma: no cover
        raise RuntimeError(
            "PDF export via Word requires pywin32 and Microsoft Word on Windows."
        ) from e

    pythoncom.CoInitialize()
    word = DispatchEx("Word.Application")
    _configure_word_app(word)
    doc = None
    try:
        doc = _open_doc_readonly(word, docx_path)
        doc.ExportAsFixedFormat(
            OutputFileName=str(out_pdf),
            ExportFormat=_word_const(constants, "wdExportFormatPDF", 17),
            OpenAfterExport=False,
            OptimizeFor=_word_const(constants, "wdExportOptimizeForPrint", 0),
            Range=_word_const(constants, "wdExportAllDocument", 0),
            Item=_word_const(constants, "wdExportDocumentWithMarkup", 7),
            CreateBookmarks=_word_const(constants, "wdExportCreateHeadingBookmarks", 1),
        )
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def export_changed_pages_pdf(
    docx_path: Path,
    out_pdf: Path,
    changed_pages: list[int],
    *,
    summary: RedlineSummary | None = None,
) -> bool:
    """
    Export only pages with revisions from a DOCX.
    Returns True when output PDF is generated, False when no changed pages exist.
    """
    unique_pages = sorted({int(p) for p in changed_pages if int(p) > 0})
    if not unique_pages:
        return False

    out_pdf = out_pdf.resolve()
    tmp_full_pdf = out_pdf.with_name(out_pdf.stem + "._all_pages_tmp.pdf")
    export_docx_to_pdf_with_word(docx_path, tmp_full_pdf)

    try:
        try:
            import fitz  # PyMuPDF
        except Exception as e:  # pragma: no cover
            raise RuntimeError(
                "Changed-pages PDF export requires PyMuPDF. Install: python -m pip install -e \".[ocr]\""
            ) from e

        src = fitz.open(str(tmp_full_pdf))
        dst = fitz.open()
        try:
            page_count = src.page_count
            for page in unique_pages:
                if page <= page_count:
                    dst.insert_pdf(src, from_page=page - 1, to_page=page - 1)
            if dst.page_count == 0:
                return False
            if summary is not None:
                _append_summary_page_to_pdf(dst, summary)
            out_pdf.parent.mkdir(parents=True, exist_ok=True)
            dst.save(str(out_pdf))
            return True
        finally:
            dst.close()
            src.close()
    finally:
        try:
            if tmp_full_pdf.exists():
                tmp_full_pdf.unlink()
        except Exception:
            pass


def export_changed_pages_docx(
    docx_path: Path,
    out_docx: Path,
    changed_pages: list[int],
) -> bool:
    """
    Export only changed pages from a redline DOCX into a new DOCX.
    Returns True when output is generated, False when no changed pages exist.
    """
    unique_pages = sorted({int(p) for p in changed_pages if int(p) > 0})
    if not unique_pages:
        return False

    docx_path = docx_path.resolve()
    out_docx = out_docx.resolve()
    out_docx.parent.mkdir(parents=True, exist_ok=True)

    try:
        import pythoncom
        from win32com.client import DispatchEx, constants
    except Exception as e:  # pragma: no cover
        raise RuntimeError(
            "Changed-pages DOCX export requires pywin32 and Microsoft Word on Windows."
        ) from e

    pythoncom.CoInitialize()
    word = DispatchEx("Word.Application")
    _configure_word_app(word)
    src = None
    dst = None
    try:
        src = _open_doc_readonly(word, docx_path)
        dst = word.Documents.Add()

        # Remove the default empty paragraph in new documents.
        dst.Range(0, dst.Content.End).Delete()

        page_count = int(src.ComputeStatistics(_word_const(constants, "wdStatisticPages", 2)))
        inserted_any = False

        for page in unique_pages:
            if page > page_count:
                continue
            page_range = _page_range(src, page, page_count, constants)
            if inserted_any:
                insert_at = dst.Range(dst.Content.End - 1, dst.Content.End - 1)
                insert_at.InsertBreak(_word_const(constants, "wdPageBreak", 7))
            page_range.Copy()
            target = dst.Range(dst.Content.End - 1, dst.Content.End - 1)
            target.Paste()
            inserted_any = True

        if not inserted_any:
            return False

        dst.SaveAs2(str(out_docx), FileFormat=_word_const(constants, "wdFormatDocumentDefault", 16))
        return True
    finally:
        if dst is not None:
            try:
                dst.Close(False)
            except Exception:
                pass
        if src is not None:
            try:
                src.Close(False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def _page_range(doc, page_num: int, total_pages: int, constants):
    goto_page = _word_const(constants, "wdGoToPage", 1)
    goto_abs = _word_const(constants, "wdGoToAbsolute", 1)
    start_rng = doc.GoTo(What=goto_page, Which=goto_abs, Count=page_num)
    start_pos = int(start_rng.Start)
    if page_num < total_pages:
        next_rng = doc.GoTo(What=goto_page, Which=goto_abs, Count=page_num + 1)
        end_pos = int(next_rng.Start)
    else:
        end_pos = int(doc.Content.End)
    return doc.Range(start_pos, end_pos)


def _configure_word_app(word) -> None:
    # Keep Word fully headless and reduce hidden prompt risks.
    word.Visible = False
    word.DisplayAlerts = 0
    with _ignore_exceptions():
        word.ScreenUpdating = False
    with _ignore_exceptions():
        word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
    with _ignore_exceptions():
        word.Options.CheckSpellingAsYouType = False
    with _ignore_exceptions():
        word.Options.CheckGrammarAsYouType = False


def _open_doc_readonly(word, path: Path):
    # Use named args to avoid conversion/protected-view prompts blocking automation.
    return word.Documents.Open(
        FileName=str(path),
        ConfirmConversions=False,
        ReadOnly=True,
        AddToRecentFiles=False,
        Revert=False,
        OpenAndRepair=True,
        NoEncodingDialog=True,
    )


def _open_doc_writable(word, path: Path):
    return word.Documents.Open(
        FileName=str(path),
        ConfirmConversions=False,
        ReadOnly=False,
        AddToRecentFiles=False,
        Revert=False,
        OpenAndRepair=True,
        NoEncodingDialog=True,
    )


def _append_summary_page_to_pdf(pdf_doc, summary: RedlineSummary) -> None:
    # Add a final plain summary page to the generated PDF.
    page = pdf_doc.new_page()
    text = (
        "Redline Summary\n\n"
        f"Inserted changes: {summary.insert_blocks}\n"
        f"Deleted changes: {summary.delete_blocks}\n"
        f"Replaced/other changes: {summary.replace_blocks}\n"
        f"Total revisions: {summary.revision_count}\n"
        f"Changed pages: {summary.changed_pages}\n"
    )
    rect = page.rect
    textbox = rect + (40, 70, -40, -40)
    page.insert_textbox(
        textbox,
        text,
        fontsize=12,
        fontname="helv",
        color=(0.12, 0.14, 0.20),
        align=0,
    )


def _collect_changed_pages(compared_doc, constants) -> list[int]:
    page_info_code = _word_const(constants, "wdActiveEndAdjustedPageNumber", 1)
    pages: set[int] = set()
    for revision in compared_doc.Revisions:
        try:
            page = int(revision.Range.Information(page_info_code))
            if page > 0:
                pages.add(page)
        except Exception:
            continue
    return sorted(pages)


def _collect_revision_stats(compared_doc, constants) -> WordCompareStats:
    revision_insert = _word_const(constants, "wdRevisionInsert", 1)
    revision_delete = _word_const(constants, "wdRevisionDelete", 2)
    revision_moved_to = _word_const(constants, "wdRevisionMovedTo")
    revision_moved_from = _word_const(constants, "wdRevisionMovedFrom")
    insert_types = {revision_insert}
    delete_types = {revision_delete}
    if revision_moved_to is not None:
        insert_types.add(revision_moved_to)
    if revision_moved_from is not None:
        delete_types.add(revision_moved_from)

    inserted = 0
    deleted = 0
    replaced = 0
    total = 0

    for revision in compared_doc.Revisions:
        total += 1
        rtype = int(revision.Type)
        if rtype in insert_types:
            inserted += 1
        elif rtype in delete_types:
            deleted += 1
        else:
            # Formatting/comment/table/other revisions.
            replaced += 1

    return WordCompareStats(
        insert_blocks=inserted,
        delete_blocks=deleted,
        replace_blocks=replaced,
        revision_count=total,
    )


def _word_const(constants, name: str, fallback: int | None = None) -> int | None:
    """
    Read a Word COM constant with a safe fallback.

    Some Office builds expose fewer names in `win32com.client.constants`,
    causing errors like `wdCompareDestinationNew`. We prefer COM value when
    present, otherwise fall back to known numeric enum values.
    """
    try:
        return int(getattr(constants, name))
    except Exception:
        return fallback


class _ignore_exceptions:
    def __enter__(self):
        return None

    def __exit__(self, exc_type, exc, tb):
        return True
