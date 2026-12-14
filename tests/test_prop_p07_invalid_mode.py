"""Property test for rejection of an invalid comments.mode in a style file."""

import json
import os
import tempfile

import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from md_to_docx.md_to_docx import StyleError, load_style

# BMP only, no surrogates, so JSON \uXXXX escapes are valid YAML double-quoted escapes.
_modes = st.one_of(
    st.text(
        alphabet=st.characters(max_codepoint=0xFFFF, exclude_categories=["Cs"]),
        max_size=20,
    ),
    st.sampled_from(
        ["Ignore", "NOTE", "ignore ", " note", "none", "off", "on", "", "notes"]
    ),
).filter(lambda s: s not in ("ignore", "note"))


# Feature: markdown-comments, Property 7: Invalid mode is rejected
# **Validates: Requirements 6.5**
@settings(max_examples=200, deadline=None)
@given(_modes)
def test_invalid_comments_mode_raises_style_error(mode):
    fd, path = tempfile.mkstemp(suffix=".yaml")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(f"comments:\n  mode: {json.dumps(mode)}\n")
        with pytest.raises(StyleError) as exc:
            load_style(path)
        assert "comments.mode" in str(exc.value)
    finally:
        os.unlink(path)
