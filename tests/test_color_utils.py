import pytest

from freeredline.color_utils import hex_to_rgb, lighten_hex, normalize_hex_color, rgb_to_hex


def test_normalize_hex_color():
    assert normalize_hex_color("#AAbbCC") == "#aabbcc"
    assert normalize_hex_color("aabbcc") == "#aabbcc"
    with pytest.raises(ValueError):
        normalize_hex_color("#abc")


def test_hex_rgb_roundtrip():
    assert hex_to_rgb("#000000") == (0, 0, 0)
    assert rgb_to_hex((26, 115, 232)) == "#1a73e8"


def test_lighten_hex():
    assert lighten_hex("#000000", 1.0) == "#ffffff"
    assert lighten_hex("#ffffff", 0.2) == "#ffffff"
    assert lighten_hex("#000000", 0.0) == "#000000"

