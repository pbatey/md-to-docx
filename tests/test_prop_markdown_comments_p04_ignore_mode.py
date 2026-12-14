"""Property test: ignore mode removes comments and leaves the rest."""

from hypothesis import given, settings
from hypothesis import strategies as st

from md_to_docx.md_to_docx import apply_comments, parse_markdown

# Feature: markdown-comments, Property 4: Ignore mode removes comments and leaves the rest

# Plain text has no markup characters, so it never forms a comment or block syntax.
_word = st.text(alphabet="abcdefgh", min_size=1, max_size=6)
_line = st.lists(_word, min_size=1, max_size=4).map(" ".join)

# Bodies use uppercase letters only, so they never occur in the plain text.
_body = st.text(alphabet="QXZ ", min_size=1, max_size=8).filter(lambda s: s.strip())


def _wrap(kind, body):
    return f"<!--{body}-->" if kind == "html" else f"%%{body}%%"


_kind = st.sampled_from(["html", "obsidian"])


@st.composite
def inline_case(draw):
    lines = draw(st.lists(_line, min_size=1, max_size=5))
    idx = draw(st.integers(0, len(lines) - 1))
    pos = draw(st.integers(0, len(lines[idx])))
    comment = _wrap(draw(_kind), draw(_body))
    original = "\n".join(lines) + draw(st.sampled_from(["", "\n"]))
    modified_lines = list(lines)
    modified_lines[idx] = lines[idx][:pos] + comment + lines[idx][pos:]
    modified = "\n".join(modified_lines) + original[len("\n".join(lines)) :]
    return original, modified


@st.composite
def block_case(draw):
    paragraphs = draw(st.lists(_line, min_size=1, max_size=4))
    slot = draw(st.integers(0, len(paragraphs)))
    body = draw(_body)
    comment = _wrap(draw(_kind), body)
    base = "\n\n".join(paragraphs)
    with_comment = list(paragraphs)
    with_comment.insert(slot, comment)
    return base, "\n\n".join(with_comment), body.strip()


@settings(max_examples=100)
@given(inline_case())
def test_inline_comments_removed(case):
    """**Validates: Requirements 2.1, 2.2**"""
    original, modified = case
    assert apply_comments(modified, "ignore") == original


@settings(max_examples=100)
@given(block_case())
def test_block_comments_leave_same_blocks(case):
    """**Validates: Requirements 2.1, 2.3**"""
    base, modified, body = case
    blocks = parse_markdown(modified, "ignore")
    assert blocks == parse_markdown(base, "ignore")
    assert body not in repr(blocks)
