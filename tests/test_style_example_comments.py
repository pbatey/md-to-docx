"""Smoke test: style.example.yaml documents the comment settings.

Validates: Requirements 8.1
"""

from pathlib import Path

from md_to_docx.md_to_docx import load_style

EXAMPLE = Path(__file__).resolve().parent.parent / "style.example.yaml"


def test_example_style_has_comment_sections():
    style = load_style(EXAMPLE)
    assert style["comments"] == {"mode": "ignore"}
    comment = style["comment"]
    assert comment["bar_color"] == "E36C09"
    assert comment["bar_width_pt"] == 2.25
    assert comment["bar_gap_pt"] == 12
    assert comment["indent_in"] == 0.25
    assert comment["space_after_pt"] == 4
