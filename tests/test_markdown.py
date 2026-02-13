from freeredline.diff import BlockDiff
from freeredline.render_markdown import render_markdown


def test_render_markdown_includes_summary_and_markups():
    diffs = [
        BlockDiff("equal", "same", "same"),
        BlockDiff("insert", "", "added"),
        BlockDiff("delete", "removed", ""),
        BlockDiff("replace", "old", "new"),
        BlockDiff("format", "style", "style"),
    ]
    md, stats = render_markdown(diffs, title="T")

    assert "# T" in md
    assert "<ins>added</ins>" in md
    assert "<del>removed</del>" in md
    assert "<mark>style</mark>" in md
    assert "Format-changed blocks: 1" in md
    assert stats.insert_blocks == 1
    assert stats.delete_blocks == 1
    assert stats.replace_blocks == 1
    assert stats.format_blocks == 1
