"""Property test: text without comment delimiters parses the same in every mode."""

from hypothesis import given, settings
from hypothesis import strategies as st

from md_to_docx.md_to_docx import parse_markdown

# Feature: markdown-comments, Property 3: Comment-free text is unchanged

_words = st.text(alphabet="abc XYZ.!?,-_*`[]()#>|", max_size=15)

_lines = st.one_of(
    _words,
    _words.map(lambda s: "# " + s),
    _words.map(lambda s: "- " + s),
    _words.map(lambda s: "1. " + s),
    _words.map(lambda s: "> " + s),
    _words.map(lambda s: "**" + s + "**"),
    _words.map(lambda s: "`" + s + "`"),
    st.just("---"),
    st.just("```"),
    st.just("| a | b |"),
    st.just("|---|---|"),
    st.just("<div>x</div>"),
    st.just(""),
)

documents = (
    st.lists(_lines, max_size=12)
    .map("\n".join)
    .filter(lambda t: "<!--" not in t and "%%" not in t)
)


@settings(max_examples=200)
@given(documents)
def test_comment_free_text_is_unchanged(text):
    """**Validates: Requirements 7.1**"""
    baseline = parse_markdown(text)
    assert parse_markdown(text, comments="ignore") == baseline
    assert parse_markdown(text, comments="note") == baseline
