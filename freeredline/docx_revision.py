from __future__ import annotations

"""
Helpers for reading DOCX files that have Track Changes enabled.

python-docx's `Paragraph.text` does not reliably reflect "Final" vs "Original"
when the document contains revision markup (w:ins/w:del etc). For legal redlines
it's common that users compare what they *see* in Word (Final), so we parse the
underlying XML and decide which nodes to include.
"""

import xml.etree.ElementTree as ET


def docx_xml_to_text(docx_xml: str, *, revision: str) -> str:
    """Return the visible text for a DOCX XML fragment.

    `docx_xml` is typically a paragraph's XML (`Paragraph._p.xml`), but this also
    works for larger containers (e.g. a table cell XML) since we just walk the
    tree and pick text-ish nodes.

    revision:
      - "final": include insertions/moveTo; exclude deletions/moveFrom
      - "original": exclude insertions/moveTo; include deletions/moveFrom
    """
    if revision not in {"final", "original"}:
        raise ValueError("revision must be 'final' or 'original'")

    # ElementTree keeps namespace URIs in tags. We only need local names.
    root = ET.fromstring(docx_xml)
    return _node_to_text(root, revision=revision)


def _node_to_text(node: ET.Element, *, revision: str) -> str:
    parts: list[str] = []

    def local(tag: str) -> str:
        return tag.rsplit("}", 1)[-1] if "}" in tag else tag

    def walk(el: ET.Element) -> None:
        name = local(el.tag)

        # Revision containers. In "Final" view Word shows inserted text and hides deleted text.
        if name in {"ins", "moveTo"} and revision == "original":
            return
        if name in {"del", "moveFrom"} and revision == "final":
            return

        # Text-ish nodes.
        #
        # - w:t      normal visible text
        # - w:delText text for deletions (only visible in Original view)
        # - w:tab    tab char
        # - w:br/cr  line break / carriage return
        if name == "t" and el.text:
            parts.append(el.text)
        elif name == "delText" and revision == "original" and el.text:
            parts.append(el.text)
        elif name == "tab":
            parts.append("\t")
        elif name in {"br", "cr"}:
            parts.append("\n")

        for ch in list(el):
            walk(ch)

    walk(node)
    return "".join(parts)
