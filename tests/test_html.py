from freeredline.diff import BlockDiff
from freeredline.render_html import render_html


def test_render_html_contains_ins_del():
    html_doc, stats = render_html(
        [
            BlockDiff("equal", "a", "a"),
            BlockDiff("insert", "", "b"),
            BlockDiff("delete", "c", ""),
            BlockDiff("replace", "foo", "bar"),
        ],
        title="T",
    )
    assert "<ins>" in html_doc
    assert "<del>" in html_doc
    assert stats.insert_blocks == 1
    assert stats.delete_blocks == 1

