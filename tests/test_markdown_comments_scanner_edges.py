"""Edge-case tests for the comment scanner (unclosed, inline-only, empty)."""

import pytest

from md_to_docx.md_to_docx import _replace_comments, apply_comments, find_comments


@pytest.mark.parametrize(
    "text, kind, body",
    [
        ("before <!-- never closed\nmore", "html", "never closed\nmore"),
        ("before %% never closed\nmore", "obsidian", "never closed\nmore"),
    ],
)
def test_unclosed_comment_runs_to_end_of_text(text, kind, body):
    """**Validates: Requirements 1.6**"""
    (c,) = find_comments(text)
    assert c.kind == kind
    assert c.closed is False
    assert c.end == len(text)
    assert c.body == body


def test_closed_comment_reports_closed():
    (c,) = find_comments("a <!-- x --> b")
    assert c.closed is True


@pytest.mark.parametrize(
    "line", ["<!-- x --> <!-- y -->", "%% x %% %% y %%", "<!-- x --> %% y %%"]
)
def test_line_with_only_inline_comments_disappears(line):
    """**Validates: Requirements 2.4**"""
    # Two comments on one line are inline comments; once removed the line is
    # whitespace only, so it is dropped rather than left as an empty paragraph.
    out = apply_comments(f"a\n{line}\nb", "ignore")
    assert out.splitlines() == ["a", "b"]
    assert "\n\n" not in out


@pytest.mark.parametrize(
    "text", ["a <!-- --> b", "a <!---->\n\nb", "%%%%", "x\n\n%% %%\n\ny"]
)
def test_empty_body_produces_no_note(text):
    """**Validates: Requirements 3.6**"""
    out, bodies = _replace_comments(text, "note")
    assert bodies == []
    assert "\x02" not in out and "\x03" not in out
