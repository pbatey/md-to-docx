"""Property test for the comment scanner round trip and recognition."""

from hypothesis import given, settings
from hypothesis import strategies as st

from md_to_docx.md_to_docx import find_comments

# Feature: markdown-comments, Property 1: Scanner round trip and recognition

# Plain text avoids backticks, '<', '%' and '-' so it can never form a
# delimiter, a code span, a fence or a frontmatter marker.
_plain = st.text(alphabet="abc XYZ\n\t.>!", max_size=20)

# HTML bodies may hold '%' (Obsidian delimiters) but no '-', so they never
# contain or complete a '-->' closer.
_html_body = st.text(alphabet="ab \n\t%`", max_size=20)

# Obsidian bodies may hold HTML delimiters but no '%'.
_obsidian_body = st.text(alphabet="ab \n\t<!->`", max_size=20)

_comment = st.one_of(
    st.tuples(st.just("html"), _html_body),
    st.tuples(st.just("obsidian"), _obsidian_body),
)

_DELIMS = {"html": ("<!--", "-->"), "obsidian": ("%%", "%%")}


@st.composite
def documents(draw):
    """Return (text, expected) where expected lists (kind, stripped body, start, end)."""
    comments = draw(st.lists(_comment, max_size=6))
    parts = [draw(_plain)]
    expected = []
    pos = len(parts[0])
    for kind, body in comments:
        opener, closer = _DELIMS[kind]
        raw = opener + body + closer
        expected.append((kind, body.strip(), pos, pos + len(raw)))
        plain = draw(_plain)
        parts.extend([raw, plain])
        pos += len(raw) + len(plain)
    return "".join(parts), expected


@settings(max_examples=200)
@given(documents())
def test_scanner_round_trip_and_recognition(doc):
    """**Validates: Requirements 1.1, 1.2, 1.3, 1.7**"""
    text, expected = doc
    found = find_comments(text)

    assert [(c.kind, c.body, c.start, c.end) for c in found] == expected
    assert all(c.closed for c in found)

    # Plain segments plus delimited comments reproduce the input.
    rebuilt = []
    prev = 0
    for c in found:
        rebuilt.append(text[prev : c.start])
        opener, closer = _DELIMS[c.kind]
        raw = text[c.start : c.end]
        assert raw.startswith(opener) and raw.endswith(closer)
        rebuilt.append(raw)
        prev = c.end
    rebuilt.append(text[prev:])
    assert "".join(rebuilt) == text
