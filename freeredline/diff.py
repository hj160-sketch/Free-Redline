from __future__ import annotations

"""
Diff helpers.

This project mostly compares legal prose, so we do a token-based diff that keeps
whitespace/punctuation, and treats CJK characters as individual tokens.
"""

from dataclasses import dataclass
from difflib import SequenceMatcher


@dataclass(frozen=True)
class DiffOp:
    tag: str  # "equal" | "insert" | "delete"
    text: str


@dataclass(frozen=True)
class BlockDiff:
    tag: str  # "equal" | "insert" | "delete" | "replace" | "format"
    old: str
    new: str


def _is_cjk(ch: str) -> bool:
    code = ord(ch)
    return (
        0x4E00 <= code <= 0x9FFF  # CJK Unified Ideographs
        or 0x3400 <= code <= 0x4DBF  # CJK Unified Ideographs Extension A
        or 0x3040 <= code <= 0x30FF  # Hiragana/Katakana
        or 0xAC00 <= code <= 0xD7AF  # Hangul
    )


def tokenize(text: str) -> list[str]:
    # Tokenizer tuned for legal documents:
    # - keep whitespace tokens (so spacing changes can be highlighted)
    # - keep punctuation as separate tokens
    # - CJK chars become their own tokens to avoid "everything replaced" diffs
    tokens: list[str] = []
    buf: list[str] = []
    mode: str | None = None  # "ws" | "word"

    def flush() -> None:
        nonlocal buf, mode
        if buf:
            tokens.append("".join(buf))
            buf = []
            mode = None

    for ch in text:
        if ch.isspace():
            if mode != "ws":
                flush()
                mode = "ws"
            buf.append(ch)
            continue

        if _is_cjk(ch):
            flush()
            tokens.append(ch)
            continue

        if ch.isalnum() or ch == "_":
            if mode != "word":
                flush()
                mode = "word"
            buf.append(ch)
            continue

        flush()
        tokens.append(ch)

    flush()
    return tokens


def diff_text(old: str, new: str) -> list[DiffOp]:
    old_tokens = tokenize(old)
    new_tokens = tokenize(new)
    sm = SequenceMatcher(a=old_tokens, b=new_tokens, autojunk=False)

    ops: list[DiffOp] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            ops.append(DiffOp("equal", "".join(old_tokens[i1:i2])))
        elif tag == "delete":
            ops.append(DiffOp("delete", "".join(old_tokens[i1:i2])))
        elif tag == "insert":
            ops.append(DiffOp("insert", "".join(new_tokens[j1:j2])))
        elif tag == "replace":
            ops.append(DiffOp("delete", "".join(old_tokens[i1:i2])))
            ops.append(DiffOp("insert", "".join(new_tokens[j1:j2])))
        else:
            raise ValueError(f"Unexpected opcode tag: {tag}")
    return [op for op in ops if op.text]


def diff_blocks(old_blocks: list[str], new_blocks: list[str]) -> list[BlockDiff]:
    sm = SequenceMatcher(a=old_blocks, b=new_blocks, autojunk=False)
    out: list[BlockDiff] = []

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                out.append(BlockDiff("equal", old_blocks[i1 + k], new_blocks[j1 + k]))
            continue

        if tag == "delete":
            for block in old_blocks[i1:i2]:
                out.append(BlockDiff("delete", block, ""))
            continue

        if tag == "insert":
            for block in new_blocks[j1:j2]:
                out.append(BlockDiff("insert", "", block))
            continue

        if tag == "replace":
            old_chunk = old_blocks[i1:i2]
            new_chunk = new_blocks[j1:j2]
            n = max(len(old_chunk), len(new_chunk))
            for idx in range(n):
                o = old_chunk[idx] if idx < len(old_chunk) else ""
                ntext = new_chunk[idx] if idx < len(new_chunk) else ""
                if o and ntext:
                    out.append(BlockDiff("replace", o, ntext))
                elif o:
                    out.append(BlockDiff("delete", o, ""))
                else:
                    out.append(BlockDiff("insert", "", ntext))
            continue

        raise ValueError(f"Unexpected opcode tag: {tag}")

    return out
