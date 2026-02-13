from __future__ import annotations

"""
Small color helpers shared by HTML/DOCX renderers.

We use hex colors as the public API (#RRGGBB) because it's easy to type, copy,
and pick from GUI color choosers.
"""


def normalize_hex_color(value: str) -> str:
    s = value.strip()
    if s.startswith("#"):
        s = s[1:]
    if len(s) != 6 or any(ch not in "0123456789abcdefABCDEF" for ch in s):
        raise ValueError(f"Invalid hex color: {value!r} (expected #RRGGBB)")
    return "#" + s.lower()


def hex_to_rgb(value: str) -> tuple[int, int, int]:
    s = normalize_hex_color(value)[1:]
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    r, g, b = rgb
    if not (0 <= r <= 255 and 0 <= g <= 255 and 0 <= b <= 255):
        raise ValueError(f"RGB out of range: {rgb}")
    return f"#{r:02x}{g:02x}{b:02x}"


def lighten_hex(value: str, amount: float) -> str:
    """
    Blend a color towards white.

    amount=0 -> original
    amount=1 -> white
    """
    if not (0.0 <= amount <= 1.0):
        raise ValueError("amount must be between 0 and 1")
    r, g, b = hex_to_rgb(value)
    r2 = round(r + (255 - r) * amount)
    g2 = round(g + (255 - g) * amount)
    b2 = round(b + (255 - b) * amount)
    return rgb_to_hex((r2, g2, b2))
