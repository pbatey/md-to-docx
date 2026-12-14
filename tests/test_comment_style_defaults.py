"""Example and smoke tests for the markdown-comments style defaults.

Covers the default mode, the ``comment`` section defaults versus ``blockquote``,
partial YAML overrides, and ``--dump-config`` output.
"""

import pytest
import yaml

from md_to_docx import DEFAULT_STYLE, load_style, main
from md_to_docx import md_to_docx as mod
from md_to_docx.md_to_docx import resolve_comments_mode

SHARED_KEYS = ("bar_width_pt", "bar_gap_pt", "indent_in", "space_after_pt")


def test_default_mode_is_ignore():
    assert DEFAULT_STYLE["comments"]["mode"] == "ignore"
    assert load_style()["comments"]["mode"] == "ignore"
    assert resolve_comments_mode(None, load_style()) == "ignore"


def test_comment_bar_color_differs_from_blockquote():
    assert DEFAULT_STYLE["comment"]["bar_color"] == "E36C09"
    assert (
        DEFAULT_STYLE["comment"]["bar_color"]
        != DEFAULT_STYLE["blockquote"]["bar_color"]
    )


@pytest.mark.parametrize("key", SHARED_KEYS)
def test_comment_geometry_defaults_match_blockquote(key):
    assert DEFAULT_STYLE["comment"][key] == DEFAULT_STYLE["blockquote"][key]


def test_comment_section_has_only_expected_keys():
    assert set(DEFAULT_STYLE["comment"]) == {"bar_color", *SHARED_KEYS}


def test_comment_display_name_differs_from_blockquote_if_defined():
    names = mod.STYLE_DISPLAY_NAMES
    if not hasattr(mod, "STYLE_COMMENT"):
        pytest.skip("STYLE_COMMENT not defined yet")
    assert names[mod.STYLE_COMMENT] != names[mod.STYLE_QUOTE]


def test_partial_comment_override_keeps_other_defaults(tmp_path):
    f = tmp_path / "s.yaml"
    f.write_text("comment:\n  bar_color: 00FF00\n  indent_in: 0.5\n", encoding="utf-8")
    cfg = load_style(str(f))
    assert cfg["comment"]["bar_color"] == "00FF00"
    assert cfg["comment"]["indent_in"] == 0.5
    for key in ("bar_width_pt", "bar_gap_pt", "space_after_pt"):
        assert cfg["comment"][key] == DEFAULT_STYLE["comment"][key]
    # Other sections are untouched.
    assert cfg["blockquote"] == DEFAULT_STYLE["blockquote"]
    assert cfg["comments"]["mode"] == "ignore"


def test_partial_comments_mode_override(tmp_path):
    f = tmp_path / "s.yaml"
    f.write_text("comments:\n  mode: note\n", encoding="utf-8")
    cfg = load_style(str(f))
    assert cfg["comments"]["mode"] == "note"
    assert cfg["comment"] == DEFAULT_STYLE["comment"]


def test_dump_config_contains_comment_sections(monkeypatch, capsys):
    monkeypatch.setattr("sys.argv", ["md-to-docx", "--dump-config"])
    with pytest.raises(SystemExit) as exc:
        main()
    assert exc.value.code == 0
    out = capsys.readouterr().out
    assert "comments:" in out
    assert "comment:" in out
    parsed = yaml.safe_load(out)
    assert parsed["comments"] == DEFAULT_STYLE["comments"]
    assert parsed["comment"] == DEFAULT_STYLE["comment"]
