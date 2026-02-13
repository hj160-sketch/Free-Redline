from freeredline.diff import diff_text, tokenize


def test_tokenize_mixed_english_punct():
    assert tokenize("Hello, world!") == ["Hello", ",", " ", "world", "!"]


def test_tokenize_cjk_chars():
    assert tokenize("你好世界") == ["你", "好", "世", "界"]


def test_diff_text_basic_replace():
    ops = diff_text("Hello world", "Hello brave world")
    tags = [op.tag for op in ops]
    assert "insert" in tags

