"""Links inside headings render as hyperlinks, not raw Markdown text."""

from docx import Document
from docx.oxml.ns import qn

from md_to_docx import build_docx, parse_markdown
from md_to_docx.md_to_docx import LinkContext


def _build(tmp_path, md, enabled=True):
    out = tmp_path / "out.docx"
    ctx = LinkContext(enabled=enabled, warn=lambda _m: None)
    build_docx(parse_markdown(md), str(out), link_ctx=ctx, announce=False)
    return Document(str(out))


def _heading(doc):
    return next(p for p in doc.paragraphs if p.style.name.startswith("Heading"))


def test_sibling_link_in_heading_is_hyperlink(tmp_path):
    p = _heading(_build(tmp_path, "# [Agent Lifecycle](agent-lifecycle/index.md)\n"))
    links = p._p.findall(qn("w:hyperlink"))
    assert len(links) == 1
    assert p.text == "Agent Lifecycle"
    assert "](" not in p.text


def test_external_link_in_heading_is_hyperlink(tmp_path):
    p = _heading(_build(tmp_path, "## See [Example](https://example.com) now\n"))
    assert len(p._p.findall(qn("w:hyperlink"))) == 1
    assert p.text == "See Example now"


def test_heading_keeps_its_bookmark(tmp_path):
    p = _heading(_build(tmp_path, "# [Home](index.md)\n"))
    assert p._p.find(qn("w:bookmarkStart")) is not None


def test_plain_heading_unchanged(tmp_path):
    p = _heading(_build(tmp_path, "# Plain **text**\n"))
    assert p.text == "Plain **text**"
    assert not p._p.findall(qn("w:hyperlink"))
