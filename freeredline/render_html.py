from __future__ import annotations

import html
from dataclasses import dataclass

from .diff import BlockDiff, diff_text
from .color_utils import lighten_hex, normalize_hex_color


@dataclass(frozen=True)
class HtmlStats:
    insert_blocks: int
    delete_blocks: int
    replace_blocks: int


def render_html(
    block_diffs: list[BlockDiff],
    *,
    title: str = "FreeRedline",
    insert_color: str = "#1a73e8",
    delete_color: str = "#d93025",
) -> tuple[str, HtmlStats]:
    insert_blocks = sum(1 for b in block_diffs if b.tag == "insert")
    delete_blocks = sum(1 for b in block_diffs if b.tag == "delete")
    replace_blocks = sum(1 for b in block_diffs if b.tag == "replace")
    format_blocks = sum(1 for b in block_diffs if b.tag == "format")

    insert_color = normalize_hex_color(insert_color)
    delete_color = normalize_hex_color(delete_color)
    ins_bg = lighten_hex(insert_color, 0.85)
    del_bg = lighten_hex(delete_color, 0.90)

    # We keep the core CSS static and pass colors via CSS variables so the HTML
    # stays simple and copy/paste friendly.
    css = """
    body { font-family: system-ui, -apple-system, Segoe UI, Arial, sans-serif; margin: 24px; }
    .meta { color: #444; margin-bottom: 16px; }
    .legend { margin: 12px 0 18px; font-size: 14px; color: #333; }
    .p { white-space: pre-wrap; line-height: 1.5; margin: 0 0 10px; }
    .p.page { font-weight: 600; color: #222; margin-top: 16px; }
    ins { text-decoration: underline; color: var(--ins-fg); background: var(--ins-bg); }
    del { text-decoration: line-through; color: var(--del-fg); background: var(--del-bg); }
    .fmt { background: var(--fmt-bg); border-radius: 3px; padding: 0 1px; }
    """

    body_parts: list[str] = []
    for bd in block_diffs:
        if bd.tag in {"equal", "insert", "delete"}:
            txt = bd.new if bd.tag != "delete" else bd.old
            if _is_page_marker(txt):
                if bd.tag == "delete":
                    body_parts.append(_div(f"<del>{_esc(txt)}</del>", cls="p page"))
                else:
                    body_parts.append(_div(_esc(txt), cls="p page"))
                continue

        if bd.tag == "equal":
            body_parts.append(_div(_esc(bd.new), cls="p"))
        elif bd.tag == "insert":
            body_parts.append(_div(f"<ins>{_esc(bd.new)}</ins>", cls="p"))
        elif bd.tag == "delete":
            body_parts.append(_div(f"<del>{_esc(bd.old)}</del>", cls="p"))
        elif bd.tag == "replace":
            if _is_page_marker(bd.old) and _is_page_marker(bd.new):
                body_parts.append(_div(_esc(bd.new), cls="p page"))
            else:
                body_parts.append(_div(_render_inline_redline(bd.old, bd.new), cls="p"))
        elif bd.tag == "format":
            body_parts.append(_div(f'<span class="fmt">{_esc(bd.new)}</span>', cls="p"))
        else:
            raise ValueError(f"Unknown BlockDiff tag: {bd.tag}")

    html_doc = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>{_esc(title)}</title>
  <style>
    :root {{
      --ins-fg: {insert_color};
      --del-fg: {delete_color};
      --ins-bg: {ins_bg};
      --del-bg: {del_bg};
      --fmt-bg: #d7f5df;
    }}
    {css}
  </style>
</head>
<body>
  <h1>{_esc(title)}</h1>
  <div class="meta">Blocks: +{insert_blocks} / -{delete_blocks} / ~{replace_blocks}</div>
  <div class="legend"><ins>Added</ins> <del>Deleted</del> <span class="fmt">Format changed</span> (replace = delete + add)</div>
  {"".join(body_parts)}
  <hr />
  <h2>Redline Summary</h2>
  <div class="meta">Inserted blocks: {insert_blocks}</div>
  <div class="meta">Deleted blocks: {delete_blocks}</div>
  <div class="meta">Replaced blocks: {replace_blocks}</div>
  <div class="meta">Format-changed blocks: {format_blocks}</div>
</body>
</html>
"""

    return html_doc, HtmlStats(
        insert_blocks=insert_blocks, delete_blocks=delete_blocks, replace_blocks=replace_blocks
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


def _is_page_marker(s: str) -> bool:
    return s.startswith("[Page ") and s.endswith("]")


def _div(inner: str, *, cls: str) -> str:
    return f'<div class="{cls}">{inner}</div>'
