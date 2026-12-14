"""CLI tests for ``--comments`` (Requirements 5.1-5.5), driven through ``main()``."""

import re
import sys
import zipfile

import pytest

from md_to_docx.md_to_docx import build_parser, main

SRC = "Intro\n\n<!-- secret note -->\n\nOutro\n"


def run(args, monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["md-to-docx", *map(str, args)])
    code = 0
    try:
        main()
    except SystemExit as exc:
        code = exc.code if exc.code is not None else 0
    cap = capsys.readouterr()
    return code, cap.out, cap.err


def write(path, text):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")
    return path


def doc_xml(docx):
    with zipfile.ZipFile(docx) as z:
        return z.read("word/document.xml").decode("utf-8")


def text_of(docx):
    return "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", doc_xml(docx)))


def test_parse_comments_values():
    parser = build_parser()
    assert parser.parse_args(["--comments", "note"]).comments == "note"
    assert parser.parse_args(["--comments", "ignore"]).comments == "ignore"
    assert parser.parse_args([]).comments is None


def test_invalid_value_rejected_lists_valid(tmp_path, monkeypatch, capsys):
    src = write(tmp_path / "a.md", SRC)
    out = tmp_path / "a.docx"
    code, _, err = run(["--comments", "bogus", src, out], monkeypatch, capsys)
    assert code != 0
    assert "ignore" in err and "note" in err
    assert not out.exists()


def test_help_lists_option(monkeypatch, capsys):
    code, out, _ = run(["--help"], monkeypatch, capsys)
    assert code == 0
    assert "--comments" in out
    assert "ignore" in out and "note" in out
    # Both comment syntaxes are shown literally (argparse %-escaping).
    assert "<!-- -->" in out
    assert "%% %%" in " ".join(out.split())


@pytest.mark.parametrize(
    "args,present",
    [([], False), (["--comments", "ignore"], False), (["--comments", "note"], True)],
)
def test_single_file_mode(args, present, tmp_path, monkeypatch, capsys):
    src = write(tmp_path / "a.md", SRC)
    out = tmp_path / "a.docx"
    code, _, _ = run([*args, src, out], monkeypatch, capsys)
    assert code == 0
    assert ("secret note" in text_of(out)) is present


def test_recursive_note_applies_to_every_file(tmp_path, monkeypatch, capsys):
    root = tmp_path / "in"
    write(root / "a.md", "A\n\n<!-- note one -->\n")
    write(root / "sub" / "b.md", "B\n\n%% note two %%\n")
    code, _, _ = run(["-r", root, "--comments", "note"], monkeypatch, capsys)
    assert code == 0
    assert "note one" in text_of(root / "a.docx")
    assert "note two" in text_of(root / "sub" / "b.docx")
    assert "Comment Note" in doc_xml(root / "a.docx") or "MdComment" in doc_xml(
        root / "a.docx"
    )


def test_recursive_default_omits_notes(tmp_path, monkeypatch, capsys):
    root = tmp_path / "in"
    write(root / "a.md", "A\n\n<!-- note one -->\n")
    write(root / "sub" / "b.md", "B\n\n%% note two %%\n")
    code, _, _ = run(["-r", root], monkeypatch, capsys)
    assert code == 0
    assert "note one" not in text_of(root / "a.docx")
    assert "note two" not in text_of(root / "sub" / "b.docx")
