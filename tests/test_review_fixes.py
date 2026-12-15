"""Regression tests for the code-review findings of 2026-12-15 (no Word needed)."""
import base64
import io
import json
import zipfile

import pytest
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from conftest import assert_sectpr_schema_order, run
from word_document_server.core import word_com
from word_document_server.core.layout import UPDATE_FIELDS_SUCCESSORS, ensure_settings_flag
from word_document_server.tools import content_tools as ct
from word_document_server.tools import layout_tools as lt
from word_document_server.tools import reference_tools as rt

PNG_1PX = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")


def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn(k), v)
    return e


def _t(text):
    t = _el("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    return t


def _tags(parent):
    return [c.tag.split("}")[1] for c in parent if c.tag != qn("w:pPr")]


# ----------------------------------------------------------------------------- 1: lossless split

def _break_paragraph(doc):
    p = doc.add_paragraph()
    r = p.add_run()
    r.bold = True
    r._r.append(_t("End"))
    r._r.append(_el("w:br", **{"w:type": "page"}))
    r._r.append(_t("Chapter 2"))
    r._r.append(_el("w:noBreakHyphen"))
    r._r.append(_t("x"))
    r._r.append(_el("w:br", **{"w:type": "column"}))
    r._r.append(_t("tail"))


def test_split_keeps_page_column_breaks_and_nonbreaking_hyphen(make_doc):
    path = make_doc(builder=_break_paragraph)
    assert "Hyperlink" in run(rt.add_hyperlink(path, "https://a.example", paragraph_index=0,
                                               target_text="Chapter"))
    assert "Comment" in run(rt.add_comment(path, 0, "c", target_text="2-x"))
    p = Document(path).paragraphs[0]._p
    breaks = [b.get(qn("w:type")) for b in p.iter(qn("w:br"))]
    assert breaks == ["page", "column"]
    assert len(list(p.iter(qn("w:noBreakHyphen")))) == 1
    texts = "".join(t.text for t in p.iter(qn("w:t")))
    assert texts == "EndChapter 2xtail"
    # the page break stays before the link, the link holds exactly "Chapter"
    link = p.find(qn("w:hyperlink"))
    assert "".join(t.text for t in link.iter(qn("w:t"))) == "Chapter"
    body = list(p.iter())
    assert body.index(p.find(".//" + qn("w:br"))) < body.index(link)
    # all pieces kept the bold formatting
    assert all(r.find(qn("w:rPr")).find(qn("w:b")) is not None for r in p.iter(qn("w:r")) if r.find(qn("w:t")) is not None)


# ----------------------------------------------------------------------------- 3: zero-length elements keep their place

def _foo_img_bar(doc):
    p = doc.add_paragraph()
    p.add_run("foo")
    p.add_run().add_picture(io.BytesIO(PNG_1PX))
    p._p.append(_el("w:bookmarkStart", **{"w:id": "7", "w:name": "mark"}))
    p.add_run("bar")
    p._p.append(_el("w:bookmarkEnd", **{"w:id": "7"}))
    p.add_run(" end")


def test_link_across_image_and_bookmark_keeps_order(make_doc):
    path = make_doc(builder=_foo_img_bar)
    assert "Hyperlink" in run(rt.add_hyperlink(path, "https://a.example", paragraph_index=0,
                                               target_text="foobar"))
    p = Document(path).paragraphs[0]._p
    link = p.find(qn("w:hyperlink"))
    # foo, image run, bookmarkStart, bar - in the original order, all inside the link
    inner = [(c.tag.split("}")[1], "".join(t.text for t in c.iter(qn("w:t"))),
              c.find(".//" + qn("w:drawing")) is not None) for c in link]
    assert inner == [("r", "foo", False), ("r", "", True), ("bookmarkStart", "", False), ("r", "bar", False)]
    assert _tags(p) == ["hyperlink", "bookmarkEnd", "r"]


def test_comment_across_image_keeps_order(make_doc):
    path = make_doc(builder=_foo_img_bar)
    run(rt.add_comment(path, 0, "c", target_text="foobar"))
    p = Document(path).paragraphs[0]._p
    tags = _tags(p)
    start, end = tags.index("commentRangeStart"), tags.index("commentRangeEnd")
    covered = list(p)[start + 1:end + 1]  # +1 for pPr
    assert any(c.find(".//" + qn("w:drawing")) is not None for c in covered)


def _with_field(doc):
    p = doc.add_paragraph("Page ")
    for kind in ("begin",):
        p.add_run()._r.append(_el("w:fldChar", **{"w:fldCharType": kind}))
    it = _el("w:instrText")
    it.text = " PAGE "
    p.add_run()._r.append(it)
    p.add_run()._r.append(_el("w:fldChar", **{"w:fldCharType": "separate"}))
    p.add_run("12")
    p.add_run()._r.append(_el("w:fldChar", **{"w:fldCharType": "end"}))
    p.add_run(" here")


def test_link_refuses_field_but_comment_may_span_it(make_doc):
    path = make_doc(builder=_with_field)
    before = Path(path).read_bytes()
    assert "field" in run(rt.add_hyperlink(path, "https://a.example", paragraph_index=0, target_text="Page 12"))
    assert "field" in run(rt.add_hyperlink(path, "https://a.example", paragraph_index=0, target_text="1"))
    assert Path(path).read_bytes() == before
    assert "Comment" in run(rt.add_comment(path, 0, "c", target_text="Page 12 here"))
    p = Document(path).paragraphs[0]._p
    assert [f.get(qn("w:fldCharType")) for f in p.iter(qn("w:fldChar"))] == ["begin", "separate", "end"]


# ----------------------------------------------------------------------------- 10: comment on a link-only paragraph

def test_comment_whole_paragraph_covers_hyperlink(make_doc):
    path = make_doc()
    run(rt.add_hyperlink(path, "https://example.com", text="https://example.com"))
    idx = len(Document(path).paragraphs) - 1
    run(rt.add_comment(path, idx, "check"))
    p = Document(path).paragraphs[idx]._p
    tags = _tags(p)
    assert tags.index("commentRangeStart") < tags.index("hyperlink") < tags.index("commentRangeEnd")
    data = json.loads(run(__import__("word_document_server.tools.comment_tools", fromlist=["x"]).get_all_comments(path)))
    assert data["comments"][0]["text"].strip() == "check"


# ----------------------------------------------------------------------------- 8: TOC entries use 'toc N' styles

def _intro_doc(doc):
    doc.add_heading("Introduction", 1)
    doc.add_paragraph("old body")
    doc.add_heading("Details", 2)
    doc.add_heading("Next", 1)


def test_toc_entries_are_styled_and_skipped_by_text_tools(make_doc):
    path = make_doc(builder=_intro_doc)
    run(rt.add_table_of_contents(path, title="Contents"))
    doc = Document(path)
    styles = [p.style.name for p in doc.paragraphs[1:4]]
    assert styles == ["toc 1", "toc 2", "toc 1"]
    assert doc.styles["toc 2"].paragraph_format.left_indent is not None
    res = run(ct.replace_paragraph_block_below_header_tool(path, "Introduction", ["new body"]))
    assert "replaced" in res.lower() or "success" in res.lower(), res
    doc = Document(path)
    texts = [p.text for p in doc.paragraphs]
    assert texts[:4] == ["Contents", "Introduction", "Details", "Next"]  # TOC untouched
    assert "new body" in texts and "old body" not in texts
    assert [f.get(qn("w:fldCharType")) for f in doc.element.body.iter(qn("w:fldChar"))] == ["begin", "separate", "end"]
    # search_and_replace also leaves the TOC alone
    run(ct.search_and_replace(path, "Details", "Specifics"))
    texts = [p.text for p in Document(path).paragraphs]
    assert texts[2] == "Details" and "Specifics" in texts


# ----------------------------------------------------------------------------- 11: unequal columns

def test_columns_one_clears_unequal_column_definitions(make_doc):
    def build(doc):
        sectPr = doc.sections[0]._sectPr
        cols = sectPr.find(qn("w:cols"))
        cols.set(qn("w:num"), "2")
        cols.set(qn("w:equalWidth"), "0")
        cols.append(_el("w:col", **{"w:w": "3000", "w:space": "500"}))
        cols.append(_el("w:col", **{"w:w": "5000"}))
        cols.attrib.pop(qn("w:num"))  # Word omits w:num for unequal columns
    path = make_doc(builder=build)
    assert json.loads(run(lt.get_page_setup(path)))["sections"][0]["columns"] == 2
    run(lt.set_page_setup(path, columns=1))
    cols = Document(path).sections[0]._sectPr.find(qn("w:cols"))
    assert cols.findall(qn("w:col")) == [] and cols.get(qn("w:equalWidth")) is None
    assert cols.get(qn("w:num")) == "1"
    assert json.loads(run(lt.get_page_setup(path)))["sections"][0]["columns"] == 1


# ----------------------------------------------------------------------------- 5/6: numbering restarts

def _pg_start(doc, i):
    pg = doc.sections[i]._sectPr.find(qn("w:pgNumType"))
    return None if pg is None else pg.get(qn("w:start"))


def test_section_break_does_not_duplicate_numbering_restart(make_doc):
    path = make_doc(builder=lambda d: [d.add_paragraph(str(i)) for i in range(4)])
    run(lt.set_page_setup(path, page_number_start=1, page_number_format="lowerRoman"))
    run(lt.add_section_break(path, paragraph_index=1))
    run(lt.add_section_break(path))  # appended break
    doc = Document(path)
    assert [_pg_start(doc, i) for i in range(3)] == ["1", None, None]
    fmt = doc.sections[1]._sectPr.find(qn("w:pgNumType")).get(qn("w:fmt"))
    assert fmt == "lowerRoman"  # the format is still inherited
    assert_sectpr_schema_order(doc)


def test_page_number_start_without_section_index_only_restarts_section_0(make_doc):
    path = make_doc(builder=lambda d: [d.add_paragraph(str(i)) for i in range(4)])
    run(lt.add_section_break(path, paragraph_index=0))
    run(lt.add_section_break(path, paragraph_index=1))
    run(lt.set_page_setup(path, page_number_start=3, page_number_format="decimal"))
    doc = Document(path)
    assert [_pg_start(doc, i) for i in range(3)] == ["3", None, None]
    assert all(doc.sections[i]._sectPr.find(qn("w:pgNumType")).get(qn("w:fmt")) == "decimal" for i in range(3))
    run(lt.set_page_setup(path, section_index=2, page_number_start=1))
    assert [_pg_start(Document(path), i) for i in range(3)] == ["3", None, "1"]


# ----------------------------------------------------------------------------- 7: odd/even and first page

def test_page_numbers_cover_even_pages_and_report_first_page(make_doc):
    path = make_doc()
    run(lt.set_page_setup(path, odd_even_pages_different=True, different_first_page=True))
    res = run(lt.add_page_numbers(path, "- {PAGE} -"))
    assert "even pages" in res and "different first page" in res, res
    hf = json.loads(run(lt.get_headers_footers(path)))["sections"][0]
    assert hf["footer_default"]["text"] == "- {PAGE} -"
    assert hf["footer_even"]["text"] == "- {PAGE} -"
    plain = make_doc("plain.docx")
    res = run(lt.add_page_numbers(plain))
    assert "even pages" not in res and "NOTE" not in res


# ----------------------------------------------------------------------------- 2/3/4: Word job plumbing

def _flagged_doc(path, dirty=True):
    doc = Document()
    doc.add_heading("H", 1)
    doc.save(path)
    run(lt.add_page_numbers(path))  # dirty PAGE field in the footer
    run(rt.add_table_of_contents(path, update_on_open=True))
    if not dirty:
        pass


def test_prepare_copy_strips_update_requests_without_touching_source(tmp_path):
    src = str(tmp_path / "src.docx")
    _flagged_doc(src)
    before = Path(src).read_bytes()
    dst = str(tmp_path / "dst.docx")
    assert word_com.prepare_copy_for_word(src, dst) is True
    assert Path(src).read_bytes() == before
    with zipfile.ZipFile(dst) as z:
        for name in z.namelist():
            if name.startswith("word/") and name.endswith(".xml"):
                xml = z.read(name).decode("utf-8")
                assert "w:dirty" not in xml, name
                assert "updateFields" not in xml, name
    Document(dst)  # still a valid package
    clean = str(tmp_path / "clean.docx")
    Document().save(clean)
    assert word_com.prepare_copy_for_word(clean, str(tmp_path / "c2.docx")) is False


def test_failed_update_leaves_original_untouched(tmp_path, monkeypatch):
    path = str(tmp_path / "doc.docx")
    _flagged_doc(path)
    before = Path(path).read_bytes()
    monkeypatch.setattr(word_com, "word_com_available", lambda: (True, ""))

    def boom(job, timeout=180, lock_timeout=None):
        raise word_com.WordAutomationError("Word automation failed: simulated")

    monkeypatch.setattr(word_com, "run_in_private_word", boom)
    res = run(rt.update_document_fields(path))
    assert "simulated" in res
    assert Path(path).read_bytes() == before
    assert Document(path).settings.element.find(qn("w:updateFields")) is not None


def test_watchdog_flags_timeout_only_after_a_real_kill():
    state = {"timed_out": False}
    word_com._kill(4_000_000_000 % 2_147_483_647, state)  # no such process
    assert state["timed_out"] is False


def test_lock_is_acquired_with_timeout(monkeypatch):
    if not word_com.word_com_available()[0]:
        pytest.skip("pywin32/Word not available")
    word_com._LOCK.acquire()
    try:
        with pytest.raises(word_com.WordAutomationError, match="still running"):
            word_com.run_in_private_word(lambda w: None, timeout=5, lock_timeout=0.2)
    finally:
        word_com._LOCK.release()
