"""Property test: CLI comments mode overrides style mode, which overrides the default."""

from hypothesis import given, settings
from hypothesis import strategies as st

from md_to_docx.md_to_docx import resolve_comments_mode

_modes = st.sampled_from(["ignore", "note"])
_cli = st.one_of(st.none(), _modes)
_style_mode = st.one_of(st.none(), _modes)  # None means absent


# Feature: markdown-comments, Property 6: Mode precedence
# **Validates: Requirements 6.1, 6.2**
@settings(max_examples=100)
@given(cli_value=_cli, style_mode=_style_mode)
def test_mode_precedence(cli_value, style_mode):
    style = {} if style_mode is None else {"comments": {"mode": style_mode}}
    expected = cli_value or style_mode or "ignore"
    assert resolve_comments_mode(cli_value, style) == expected
