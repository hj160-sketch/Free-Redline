from __future__ import annotations

import html
from dataclasses import dataclass

from .color_utils import lighten_hex, normalize_hex_color
from .diff import BlockDiff, diff_text


@dataclass(frozen=True)
class GitHtmlStats:
    insert_lines: int
    delete_lines: int
    replace_lines: int


def render_git_html(
    block_diffs: list[BlockDiff],
    *,
    title: str = "FreeRedline Git Diff",
    insert_color: str = "#1a73e8",
    delete_color: str = "#d93025",
) -> tuple[str, GitHtmlStats]:
    # Use soft line backgrounds + stronger token-level backgrounds.
    insert_color = normalize_hex_color(insert_color)
    delete_color = normalize_hex_color(delete_color)
    ins_line_bg = lighten_hex(insert_color, 0.90)
    del_line_bg = lighten_hex(delete_color, 0.92)
    ins_word_bg = lighten_hex(insert_color, 0.74)
    del_word_bg = lighten_hex(delete_color, 0.76)
    muted_bg = "#ffffff"

    insert_lines = sum(1 for b in block_diffs if b.tag == "insert")
    delete_lines = sum(1 for b in block_diffs if b.tag == "delete")
    replace_lines = sum(1 for b in block_diffs if b.tag == "replace")

    rows: list[str] = []
    old_line_no = 0
    new_line_no = 0

    for bd in block_diffs:
        if bd.tag == "equal":
            text = bd.new
            if _is_page_marker(text):
                rows.append(_row_page_marker(text))
                continue
            old_line_no += 1
            new_line_no += 1
            rows.append(_row(line=f"O{old_line_no} / N{new_line_no}", sign=" ", content_html=_esc(text), row_cls="eq"))
            continue

        if bd.tag == "delete":
            text = bd.old
            old_line_no += 1
            rows.append(_row(line=f"O{old_line_no}", sign="-", content_html=_esc(text), row_cls="del"))
            continue

        if bd.tag == "insert":
            text = bd.new
            new_line_no += 1
            rows.append(_row(line=f"N{new_line_no}", sign="+", content_html=_esc(text), row_cls="ins"))
            continue

        if bd.tag == "replace":
            if _is_page_marker(bd.old) and _is_page_marker(bd.new):
                rows.append(_row_page_marker(bd.new))
                continue

            old_line_no += 1
            new_line_no += 1
            old_html, new_html = _render_intraline_pair(bd.old, bd.new)

            # Replacements are rendered vertically (top delete, bottom insert),
            # not side-by-side.
            rows.append(_row(line=f"O{old_line_no}", sign="-", content_html=old_html, row_cls="del"))
            rows.append(_row(line=f"N{new_line_no}", sign="+", content_html=new_html, row_cls="ins"))
            continue

        if bd.tag == "format":
            old_line_no += 1
            new_line_no += 1
            rows.append(
                _row(
                    line=f"O{old_line_no} / N{new_line_no}",
                    sign="~",
                    content_html=f'<span class="wd-fmt">{_esc(bd.new)}</span>',
                    row_cls="fmt",
                )
            )
            continue

        raise ValueError(f"Unknown BlockDiff tag: {bd.tag}")

    html_doc = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>{_esc(title)}</title>
  <style>
    :root {{
      --ins-fg: {insert_color};
      --del-fg: {delete_color};
      --ins-line: {ins_line_bg};
      --del-line: {del_line_bg};
      --ins-word: {ins_word_bg};
      --del-word: {del_word_bg};
      --eq-line: {muted_bg};
    }}
    body {{ font-family: Inter, Segoe UI, Arial, sans-serif; margin: 20px; color: #0f172a; background: #ffffff; }}
    .meta {{ color: #475569; margin: 6px 0 16px; }}
    .wrap {{ border: 1px solid #d8dee9; border-radius: 12px; overflow: hidden; }}
    .head {{ display: grid; grid-template-columns: 110px 42px 1fr; background: #eef2ff; font-size: 12px; font-weight: 700; color: #334155; }}
    .head div {{ padding: 8px 10px; border-right: 1px solid #d8dee9; }}
    .head div:last-child {{ border-right: 0; }}
    .rows {{ display: flex; flex-direction: column; }}
    .row {{ display: grid; grid-template-columns: 110px 42px 1fr; border-top: 1px solid #edf1f7; min-height: 30px; }}
    .ln {{ color: #64748b; font-size: 12px; text-align: right; padding: 6px 10px; background: #fafbff; border-right: 1px solid #edf1f7; }}
    .sg {{ text-align: center; font-size: 13px; font-weight: 700; padding: 6px 8px; border-right: 1px solid #edf1f7; }}
    .c {{ white-space: pre-wrap; word-break: break-word; padding: 6px 10px; line-height: 1.45; font-size: 13px; }}
    .row.eq .c {{ background: var(--eq-line); }}
    .row.ins .c {{ background: var(--ins-line); border-left: 4px solid var(--ins-fg); }}
    .row.del .c {{ background: var(--del-line); border-left: 4px solid var(--del-fg); }}
    .row.fmt .c {{ background: #e7f8ea; border-left: 4px solid #16a34a; }}
    .row.ins .sg {{ color: var(--ins-fg); }}
    .row.del .sg {{ color: var(--del-fg); }}
    .row.fmt .sg {{ color: #166534; }}
    .wd-ins {{ background: var(--ins-word); color: #0b1f48; border-radius: 3px; }}
    .wd-del {{ background: var(--del-word); color: #4a0b0b; border-radius: 3px; }}
    .wd-fmt {{ background: #c9f2d3; border-radius: 3px; }}
    .row.pm {{ background: #f5f7ff; font-weight: 700; color: #1e293b; }}
    .row.pm .ln, .row.pm .sg {{ background: #f5f7ff; }}
  </style>
</head>
<body>
  <h1>{_esc(title)}</h1>
  <div class="meta">Lines: +{insert_lines} / -{delete_lines} / ~{replace_lines}</div>
  <div class="wrap">
    <div class="head">
      <div>Line</div><div>Type</div><div>Content</div>
    </div>
    <div class="rows">
      {"".join(rows)}
    </div>
  </div>
</body>
</html>
"""

    return html_doc, GitHtmlStats(
        insert_lines=insert_lines,
        delete_lines=delete_lines,
        replace_lines=replace_lines,
    )


def _render_intraline_pair(old_text: str, new_text: str) -> tuple[str, str]:
    old_parts: list[str] = []
    new_parts: list[str] = []
    for op in diff_text(old_text, new_text):
        if op.tag == "equal":
            token = _esc(op.text)
            old_parts.append(token)
            new_parts.append(token)
        elif op.tag == "delete":
            old_parts.append(f'<span class="wd-del">{_esc(op.text)}</span>')
        elif op.tag == "insert":
            new_parts.append(f'<span class="wd-ins">{_esc(op.text)}</span>')
        else:
            raise ValueError(f"Unknown DiffOp tag: {op.tag}")
    return "".join(old_parts), "".join(new_parts)


def _row(*, line: str, sign: str, content_html: str, row_cls: str) -> str:
    return (
        f'<div class="row {row_cls}">'
        f'<div class="ln">{_esc(line)}</div>'
        f'<div class="sg">{_esc(sign)}</div>'
        f'<div class="c">{content_html}</div>'
        f"</div>"
    )


def _row_page_marker(text: str) -> str:
    esc = _esc(text)
    return (
        '<div class="row pm">'
        '<div class="ln"></div><div class="sg"></div><div class="c">' + esc + "</div>"
        "</div>"
    )


def _is_page_marker(s: str) -> bool:
    return s.startswith("[Page ") and s.endswith("]")


def _esc(s: str) -> str:
    return html.escape(s, quote=False)
