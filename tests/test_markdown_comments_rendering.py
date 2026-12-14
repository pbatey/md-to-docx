"""Example tests for rendering markdown comments into the .docx."""

import zipfile
from pathlib import Path
from types import SimpleNamespace

from md_to_docx.md_to_docx import LinkContext, convert_file

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _convert(tmp_path: Path, md: str, mode: str, link_ctx=None) -> Path:
    src = tmp_path / "doc.md"
    src.write_text(md, encoding="utf-8")
    out = tmp_path / "doc.docx"
    opts = SimpleNamespace(allow_remote_images=False, style_path=None, comments=mode)
    ctx = link_ctx or LinkContext(
        enabled=False, source_path=str(src), source_dir=tmp_path
    )
    convert_file(src, out, opts, ctx, announce=False)
    return out


def _part(docx: Path, name: str) -> str:
    with zipfile.ZipFile(docx) as z:
        return z.read(name).decode("utf-8")


def _paragraphs(docx: Path):
    from lxml import etree

    root = etree.fromstring(_part(docx, "word/document.xml").encode("utf-8"))
    return root.findall(f".//{W}body/{W}p")


def _style(p):
    el = p.find(f"{W}pPr/{W}pStyle")
    return None if el is None else el.get(f"{W}val")


def _text(p):
    return "".join(t.text or "" for t in p.iter(f"{W}t"))


def test_two_line_comment_has_line_break(tmp_path):
    out = _convert(tmp_path, "<!--\nline one\nline two\n-->\n", "note")
    notes = [p for p in _paragraphs(out) if _style(p) == "MdComment"]
    assert len(notes) == 1
    assert len(notes[0].findall(f".//{W}br")) == 1
    assert _text(notes[0]) == "line oneline two"


def test_markdown_in_comment_is_literal(tmp_path):
    out = _convert(tmp_path, "<!-- **bold** -->\n", "note")
    notes = [p for p in _paragraphs(out) if _style(p) == "MdComment"]
    assert [_text(p) for p in notes] == ["**bold**"]
    assert not notes[0].findall(f".//{W}b")


def test_inline_comment_note_follows_its_paragraph(tmp_path):
    out = _convert(tmp_path, "Hello <!-- remark --> world\n\nNext para\n", "note")
    paras = [p for p in _paragraphs(out) if _text(p)]
    texts = [_text(p) for p in paras]
    assert texts[0].replace("  ", " ") == "Hello world"
    assert "remark" not in texts[0]
    assert texts[1] == "remark"
    assert _style(paras[1]) == "MdComment"
    assert texts[2] == "Next para"


def test_mdcomment_style_xml(tmp_path):
    from lxml import etree

    out = _convert(tmp_path, "<!-- note -->\n", "note")
    root = etree.fromstring(_part(out, "word/styles.xml").encode("utf-8"))
    style = next(
        s for s in root.findall(f"{W}style") if s.get(f"{W}styleId") == "MdComment"
    )
    assert style.find(f"{W}pPr/{W}pBdr/{W}left") is not None
    assert style.find(f"{W}pPr/{W}ind").get(f"{W}left")
    assert style.find(f"{W}pPr/{W}spacing").get(f"{W}after") is not None


def test_no_mdcomment_style_without_comments_in_note_mode(tmp_path):
    out = _convert(tmp_path, "# Title\n\nPlain text.\n", "note")
    assert "MdComment" not in _part(out, "word/styles.xml")
    assert "MdComment" not in _part(out, "word/document.xml")


def test_no_warning_for_missing_sibling_link_inside_comment(tmp_path):
    warnings = []
    ctx = LinkContext(
        enabled=True,
        source_path=str(tmp_path / "doc.md"),
        source_dir=tmp_path,
        warn=warnings.append,
    )
    md = "<!-- see [x](missing.md) -->\n\n%% [[Nope]] and [y](gone.md) %%\n"
    for mode in ("note", "ignore"):
        _convert(tmp_path, md, mode, link_ctx=ctx)
    assert warnings == []


def test_ignore_mode_leaves_comment_text_out_of_document(tmp_path):
    md = "Before <!-- secret1 --> after\n\n<!--\nsecret2\n-->\n\n%% secret3 %%\n"
    out = _convert(tmp_path, md, "ignore")
    xml = _part(out, "word/document.xml")
    for s in ("secret1", "secret2", "secret3"):
        assert s not in xml
    assert "MdComment" not in xml
