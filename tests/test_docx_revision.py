from freeredline.docx_revision import docx_xml_to_text


def test_docx_revision_final_includes_ins_excludes_del():
    xml = """<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:r><w:t>A</w:t></w:r>
      <w:ins><w:r><w:t>+</w:t></w:r></w:ins>
      <w:del><w:r><w:delText>-</w:delText></w:r></w:del>
      <w:r><w:t>B</w:t></w:r>
    </w:p>"""
    assert docx_xml_to_text(xml, revision="final") == "A+B"


def test_docx_revision_original_excludes_ins_includes_del():
    xml = """<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:r><w:t>A</w:t></w:r>
      <w:ins><w:r><w:t>+</w:t></w:r></w:ins>
      <w:del><w:r><w:delText>-</w:delText></w:r></w:del>
      <w:r><w:t>B</w:t></w:r>
    </w:p>"""
    assert docx_xml_to_text(xml, revision="original") == "A-B"

