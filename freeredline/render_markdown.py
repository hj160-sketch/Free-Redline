from __future__ import annotations

import html
from dataclasses import dataclass

from .diff import BlockDiff, diff_text


@dataclass(frozen=True)
class MarkdownStats:
    insert_blocks: int
    delete_blocks: int
    replace_blocks: int
    format_blocks: int


def render_markdown(
    block_diffs: list[BlockDiff],
    *,
    title: str = "FreeRedline",
) -> tuple[str, MarkdownStats]:
    insert_blocks = sum(1 for b in block_diffs if b.tag == "insert")
    delete_blocks = sum(1 for b in block_diffs if b.tag == "delete")
    replace_blocks = sum(1 for b in block_diffs if b.tag == "replace")
    format_blocks = sum(1 for b in block_diffs if b.tag == "format")

    lines: list[str] = [
        f"# {_esc(title)}",
        "",
        f"Blocks: +{insert_blocks} / -{delete_blocks} / ~{replace_blocks}",
    ]
    if format_blocks:
        lines.append(f"Format-changed blocks: {format_blocks}")
    lines.extend(["", "Legend: <ins>Added</ins> <del>Deleted</del> <mark>Format changed</mark>", ""])

    for bd in block_diffs:
        if bd.tag in {"equal", "insert", "delete"}:
            txt = bd.new if bd.tag != "delete" else bd.old
            if _is_page_marker(txt):
                lines.extend([f"## {_esc(txt)}", ""])
                continue

        if bd.tag == "equal":
            lines.extend([_esc_preserve_newlines(bd.new), ""])
            continue
        if bd.tag == "insert":
            lines.extend([f"<ins>{_esc_preserve_newlines(bd.new)}</ins>", ""])
            continue
        if bd.tag == "delete":
            lines.extend([f"<del>{_esc_preserve_newlines(bd.old)}</del>", ""])
            continue
        if bd.tag == "replace":
            if _is_page_marker(bd.old) and _is_page_marker(bd.new):
                lines.extend([f"## {_esc(bd.new)}", ""])
            else:
                lines.extend([_render_inline_redline(bd.old, bd.new), ""])
            continue
        if bd.tag == "format":
            lines.extend([f"<mark>{_esc_preserve_newlines(bd.new)}</mark>", ""])
            continue
        raise ValueError(f"Unknown BlockDiff tag: {bd.tag}")

    lines.extend(
        [
            "---",
            "",
            "## Redline Summary",
            "",
            f"- Inserted blocks: {insert_blocks}",
            f"- Deleted blocks: {delete_blocks}",
            f"- Replaced blocks: {replace_blocks}",
            f"- Format-changed blocks: {format_blocks}",
            "",
        ]
    )

    return (
        "\n".join(lines),
        MarkdownStats(
            insert_blocks=insert_blocks,
            delete_blocks=delete_blocks,
            replace_blocks=replace_blocks,
            format_blocks=format_blocks,
        ),
    )


def _render_inline_redline(old: str, new: str) -> str:
    parts: list[str] = []
    for op in diff_text(old, new):
        if op.tag == "equal":
            parts.append(_esc(op.text))
        elif op.tag == "insert":
            parts.append(f"<ins>{_esc(op.text)}</ins>")
        elif op.tag == "delete":
            parts.append(f"<del>{_esc(op.text)}</del>")
        else:
            raise ValueError(f"Unknown DiffOp tag: {op.tag}")
    return "".join(parts)


def _esc(s: str) -> str:
    return html.escape(s, quote=False)


def _esc_preserve_newlines(s: str) -> str:
    return _esc(s).replace("\n", "<br/>")


def _is_page_marker(s: str) -> bool:
    return s.startswith("[Page ") and s.endswith("]")
