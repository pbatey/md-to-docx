"""Property test: note mode renders comment bodies in source order.

Only the block-level part of Property 5 is covered here: the ``comment``
blocks produced by ``parse_markdown``. The "MdComment style on rendered
paragraphs" part depends on tasks 5.2/5.3 (document building) and is not
tested yet.
"""

from hypothesis import given, settings
from hypothesis import strategies as st

from md_to_docx.md_to_docx import parse_markdown

# Feature: markdown-comments, Property 5: Note mode renders bodies in order

# Letters and spaces only: no markdown, comment, code or frontmatter syntax.
_word = st.text(alphabet="abcXYZ", min_size=1, max_size=5)
_line = st.lists(_word, min_size=1, max_size=3).map(" ".join)


@st.composite
def bodies(draw):
    """Return (body_text, expected_paragraphs) with a non-empty body."""
    paras = [
        draw(st.lists(_line, min_size=1, max_size=3))
        for _ in range(draw(st.integers(1, 3)))
    ]
    expected = ["\n".join(p) for p in paras]
    seps = [
        draw(st.sampled_from(["\n\n", "\n \n", "\n\t\n", "\n\n\n"])) for _ in paras[1:]
    ]
    text = expected[0]
    for sep, para in zip(seps, expected[1:], strict=False):
        text += sep + para
    return text, expected


@st.composite
def block_comment(draw):
    body, expected = draw(bodies())
    kind = draw(st.sampled_from(["html", "obsidian"]))
    multiline = draw(st.booleans()) or "\n" in body
    o, c = ("<!--", "-->") if kind == "html" else ("%%", "%%")
    sep = "\n" if multiline else " "
    return f"{o}{sep}{body}{sep}{c}", expected


@st.composite
def inline_paragraph(draw):
    """A paragraph with one or more single-line inline comments."""
    parts, expected = [], []
    for _ in range(draw(st.integers(1, 2))):
        parts.append(draw(_line))
        kind = draw(st.sampled_from(["html", "obsidian"]))
        o, c = ("<!--", "-->") if kind == "html" else ("%%", "%%")
        flat = draw(_line)
        parts.append(f"{o}{flat}{c}")
        expected.append(flat)
    parts.append(draw(_line))
    return " ".join(parts), expected


@st.composite
def documents(draw):
    chunks, expected = [], []
    for _ in range(draw(st.integers(1, 5))):
        which = draw(st.sampled_from(["block", "inline", "plain"]))
        if which == "block":
            text, exp = draw(block_comment())
            chunks.append(text)
            expected.extend(exp)
        elif which == "inline":
            text, exp = draw(inline_paragraph())
            chunks.append(text)
            expected.extend(exp)
        else:
            chunks.append(draw(_line))
    if not expected:
        text, exp = draw(block_comment())
        chunks.append(text)
        expected.extend(exp)
    return "\n\n".join(chunks) + draw(st.sampled_from(["", "\n"])), expected


@settings(max_examples=200)
@given(documents())
def test_note_mode_renders_bodies_in_order(doc):
    """**Validates: Requirements 3.1, 3.2, 3.3, 3.5, 3.9, 4.1**"""
    text, expected = doc
    blocks = parse_markdown(text, "note")
    got = [p for b in blocks if b["type"] == "comment" for p in b["paragraphs"]]
    assert got == expected
    for p in got:
        assert "<!--" not in p and "-->" not in p and "%%" not in p
        assert "\x02" not in p and "\x03" not in p
