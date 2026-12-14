"""Property test: comment-like text inside code is never scanned."""

from hypothesis import given, settings
from hypothesis import strategies as st

from md_to_docx.md_to_docx import apply_comments, find_comments

# Feature: markdown-comments, Property 2: Code is never scanned

# Plain text has no backticks, '<', '%' or '-', so it creates no comment,
# code span, fence or frontmatter marker of its own.
_plain = st.text(alphabet="abc XYZ.!", max_size=15)

_body = st.text(alphabet="ab \t", max_size=8)
_comment_like = st.one_of(
    _body.map(lambda b: f"<!--{b}-->"),
    _body.map(lambda b: f"%%{b}%%"),
    _body.map(lambda b: f"<!--{b}"),  # unclosed
    _body.map(lambda b: f"%%{b}"),  # unclosed
    _body.map(lambda b: f"<!--{b}\n-->"),
)


@st.composite
def inline_code(draw):
    # Inline spans must stay within one paragraph (no blank lines) and must
    # not contain a backtick run, so keep comment text on a single line.
    n = draw(st.integers(1, 3))
    fence = "`" * n
    content = (
        draw(_plain)
        + draw(_comment_like.filter(lambda s: "\n" not in s))
        + draw(_plain)
    )
    return f"{fence}{content}{fence}"


@st.composite
def fenced_code(draw):
    lang = draw(st.text(alphabet="abc", max_size=4))
    lines = draw(
        st.lists(
            st.one_of(_plain, _comment_like.map(lambda s: s.replace("\n", " "))),
            min_size=1,
            max_size=4,
        )
    )
    # Ensure at least one comment-like line inside the block.
    lines.append(draw(_comment_like).replace("\n", " "))
    return f"```{lang}\n" + "\n".join(lines) + "\n```"


@st.composite
def documents(draw):
    parts = []
    for _ in range(draw(st.integers(1, 4))):
        if draw(st.booleans()):
            parts.append(draw(_plain) + draw(inline_code()) + draw(_plain))
        else:
            parts.append(draw(fenced_code()))
    return "\n\n".join(parts) + draw(st.sampled_from(["", "\n"]))


@settings(max_examples=200)
@given(documents())
def test_code_is_never_scanned(text):
    """**Validates: Requirements 1.4, 1.5, 7.3, 7.6**"""
    assert find_comments(text) == []
    assert apply_comments(text, "ignore") == text
    assert apply_comments(text, "note") == text
