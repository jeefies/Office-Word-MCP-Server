import json

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn

from conftest import run
from word_document_server.core.layout import UPDATE_FIELDS_SUCCESSORS
from word_document_server.tools import comment_tools, content_tools
from word_document_server.tools import reference_tools as rt


def _mixed_paragraph(doc):
    p = doc.add_paragraph("Visit ")
    b = p.add_run("our bold site")
    b.bold = True
    p.add_run(" today, our site again.")
    doc.add_paragraph("second paragraph")


def _hyperlinks(paragraph):
    return paragraph._p.findall(qn("w:hyperlink"))


# ----------------------------------------------------------------------------- hyperlinks

def test_hyperlink_new_paragraph(make_doc):
    path = make_doc()
    res = run(rt.add_hyperlink(path, "https://example.com/a?b=1&c=2", text="Example 链接"))
    assert "Hyperlink to" in res, res
    doc = Document(path)
    p = doc.paragraphs[-1]
    (link,) = _hyperlinks(p)
    rel = doc.part.rels[link.get(qn("r:id"))]
    assert rel.reltype == RT.HYPERLINK and rel.is_external
    assert rel.target_ref == "https://example.com/a?b=1&c=2"
    assert p.text == "Example 链接"
    assert "Hyperlink" in [s.name for s in doc.styles]


def test_hyperlink_on_existing_text_splits_runs_and_keeps_formatting(make_doc):
    path = make_doc(builder=_mixed_paragraph)
    res = run(rt.add_hyperlink(path, "https://a.example", paragraph_index=0, target_text="bold"))
    assert "added at 'bold'" in res, res
    doc = Document(path)
    p = doc.paragraphs[0]
    assert p.text == "Visit our bold site today, our site again."
    (link,) = _hyperlinks(p)
    linked_runs = link.findall(qn("w:r"))
    assert "".join(r.findtext(qn("w:t")) for r in linked_runs) == "bold"
    assert all(r.find(qn("w:rPr")).find(qn("w:b")) is not None for r in linked_runs)
    # the bold run was split into "our " / "bold" / " site", all still bold
    direct = [r for r in p.runs]
    assert [r.text for r in direct] == ["Visit ", "our ", " site", " today, our site again."]
    assert direct[1].bold and direct[2].bold and not direct[3].bold


def test_hyperlink_second_occurrence_across_runs(make_doc):
    path = make_doc(builder=_mixed_paragraph)
    # first occurrence of "site" is inside the bold run, second in the plain run
    run(rt.add_hyperlink(path, "https://b.example", paragraph_index=0, target_text="site", occurrence=2))
    # a target spanning two runs ("Visit our") is joined into one link
    run(rt.add_hyperlink(path, "https://c.example", paragraph_index=0, target_text="Visit our"))
    doc = Document(path)
    p = doc.paragraphs[0]
    assert p.text == "Visit our bold site today, our site again."
    links = _hyperlinks(p)
    texts = ["".join(t.text for t in l.iter(qn("w:t"))) for l in links]
    assert texts == ["Visit our", "site"]


def test_hyperlink_append_and_errors(make_doc):
    path = make_doc(builder=_mixed_paragraph)
    run(rt.add_hyperlink(path, "mailto:someone@example.com", text=" (mail)", paragraph_index=1,
                         color="FF0000", underline=False))
    p = Document(path).paragraphs[1]
    assert p.text == "second paragraph (mail)"
    r = _hyperlinks(p)[0].find(qn("w:r"))
    assert r.find(qn("w:rPr")).find(qn("w:color")).get(qn("w:val")) == "FF0000"
    assert "not found" in run(rt.add_hyperlink(path, "https://x.y", paragraph_index=0, target_text="zzz"))
    assert "absolute link" in run(rt.add_hyperlink(path, "example.com", text="x"))
    assert "paragraph_index is required" in run(rt.add_hyperlink(path, "https://x.y", target_text="our"))
    assert "Provide text" in run(rt.add_hyperlink(path, "https://x.y"))
    assert "Invalid paragraph_index" in run(rt.add_hyperlink(path, "https://x.y", text="t", paragraph_index=9))
    # text that is already a hyperlink cannot be linked again
    run(rt.add_hyperlink(path, "https://a.example", paragraph_index=0, target_text="bold"))
    assert "special element" in run(rt.add_hyperlink(path, "https://x.y", paragraph_index=0, target_text="our bold"))


# ----------------------------------------------------------------------------- comments

def test_comments_whole_paragraph_and_target_text(make_doc):
    path = make_doc(builder=_mixed_paragraph)
    res = run(rt.add_comment(path, 1, "整段的批注"))
    assert "Comment 0" in res, res
    res = run(rt.add_comment(path, 0, "Check this link\nSecond line", target_text="bold site",
                             author="Reviewer", initials="RV"))
    assert "Comment 1" in res and "'bold site'" in res, res
    doc = Document(path)
    assert doc.paragraphs[0].text == "Visit our bold site today, our site again."
    # range markers wrap exactly "bold site"
    p = doc.paragraphs[0]._p
    children = list(p)
    start = [i for i, c in enumerate(children) if c.tag == qn("w:commentRangeStart")][0]
    end = [i for i, c in enumerate(children) if c.tag == qn("w:commentRangeEnd")][0]
    covered = "".join(t.text for c in children[start:end] for t in c.iter(qn("w:t")))
    assert covered == "bold site"

    # existing reader tools see both comments
    data = json.loads(run(comment_tools.get_all_comments(path)))
    texts = {c["text"] for c in data["comments"]}
    assert any("整段的批注" in t for t in texts)
    assert any("Check this link" in t and "Second line" in t for t in texts)
    by_author = json.loads(run(comment_tools.get_comments_by_author(path, "Reviewer")))
    assert by_author["total_comments"] == 1


def test_comment_errors_and_empty_paragraph(make_doc):
    path = make_doc(builder=lambda d: (d.add_paragraph(""), d.add_paragraph("x")))
    assert "Comment 0" in run(rt.add_comment(path, 0, "on an empty paragraph"))
    assert "must not be empty" in run(rt.add_comment(path, 1, ""))
    assert "not found" in run(rt.add_comment(path, 1, "c", target_text="missing"))
    assert "Invalid paragraph_index" in run(rt.add_comment(path, 7, "c"))


# ----------------------------------------------------------------------------- TOC

def _report(doc):
    doc.add_paragraph("Report title")
    doc.add_heading("第一章 引言", 1)
    p = doc.add_paragraph("Body with ")
    p.add_run("bold").bold = True
    doc.add_heading("1.1 背景", 2)
    doc.add_heading("1.1.1 Too deep", 3)
    t = doc.add_table(rows=2, cols=2)
    t.cell(1, 1).text = "cell"
    doc.add_heading("第二章 方法", 1)


def test_toc_inserts_field_without_destroying_content(make_doc):
    path = make_doc(builder=_report)
    before = Document(path)
    n_before = len(before.paragraphs)
    res = run(rt.add_table_of_contents(path, title="目录", max_level=2, insert_at_paragraph_index=1))
    assert "3 heading(s)" in res, res
    doc = Document(path)
    texts = [p.text for p in doc.paragraphs]
    # title, 3 entries, page-break paragraph inserted before "第一章 引言"
    assert texts[0] == "Report title"
    assert texts[1:5] == ["目录", "第一章 引言", "1.1 背景", "第二章 方法"]
    assert texts[6] == "第一章 引言"
    assert len(doc.paragraphs) == n_before + 5
    assert doc.paragraphs[1].style.name == "TOC Heading"
    # original formatting and table survived
    body = doc.paragraphs[7]
    assert body.runs[1].text == "bold" and body.runs[1].bold
    assert doc.tables[0].cell(1, 1).text == "cell"
    # the field
    instr = "".join(t.text for t in doc.element.body.iter(qn("w:instrText")))
    assert instr.strip() == 'TOC \\o "1-2" \\h \\z \\u'
    fld = [f.get(qn("w:fldCharType")) for f in doc.element.body.iter(qn("w:fldChar"))]
    assert fld == ["begin", "separate", "end"]
    # update-on-open flag placed before w:compat (schema order)
    settings = doc.settings.element
    tags = [c.tag for c in settings]
    assert qn("w:updateFields") in tags
    assert tags.index(qn("w:updateFields")) < tags.index(qn("w:compat"))
    successors = {qn(t) for t in UPDATE_FIELDS_SUCCESSORS}
    assert not any(t in successors for t in tags[: tags.index(qn("w:updateFields"))])


def test_toc_no_headings_end_of_doc_and_legacy_wrapper(make_doc):
    path = make_doc(builder=lambda d: d.add_paragraph("only body"))
    res = run(rt.add_table_of_contents(path, title="", insert_at_paragraph_index=-1,
                                       page_break_after=False, update_on_open=False))
    assert "No headings found" in res, res
    doc = Document(path)
    assert doc.paragraphs[0].text == "only body"
    assert "Update Field" in doc.paragraphs[1].text
    assert doc.settings.element.find(qn("w:updateFields")) is None
    assert "Invalid insert_at_paragraph_index" in run(
        rt.add_table_of_contents(path, insert_at_paragraph_index=50))

    # legacy content_tools.add_table_of_contents no longer rebuilds the document
    path2 = make_doc("legacy.docx", builder=_report)
    run(content_tools.add_table_of_contents(path2, "Contents", 3))
    doc2 = Document(path2)
    assert doc2.paragraphs[0].text == "Contents"
    assert len(doc2.tables) == 1
    assert any(r.bold and r.text == "bold" for p in doc2.paragraphs for r in p.runs)


def test_update_document_fields_reports_missing_file(tmp_path):
    assert "does not exist" in run(rt.update_document_fields(str(tmp_path / "x.docx")))


@pytest.mark.parametrize("bad", ["", None])
def test_add_comment_requires_text(make_doc, bad):
    path = make_doc(builder=lambda d: d.add_paragraph("x"))
    assert "must not be empty" in run(rt.add_comment(path, 0, bad))
