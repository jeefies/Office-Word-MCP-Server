"""
End-to-end rendering tests with the real Microsoft Word (Windows only).

A document is built only through the MCP tool functions, fields are updated by Word,
the file is exported to PDF by Word, and the PDF is inspected page by page.
Word refuses to open malformed OOXML, so these tests also validate the XML we write.
"""
import re

import pytest
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

from conftest import requires_word, run
from word_document_server.tools import content_tools as ct
from word_document_server.tools import document_tools as dt
from word_document_server.tools import extended_document_tools as et
from word_document_server.tools import layout_tools as lt
from word_document_server.tools import reference_tools as rt

pypdf = pytest.importorskip("pypdf")
pytestmark = requires_word

A4 = (595.3, 841.9)


def _page_texts(pdf_path):
    reader = pypdf.PdfReader(pdf_path)
    return reader, [re.sub(r"\s+", " ", p.extract_text() or "") for p in reader.pages]


def _size(page):
    box = page.mediabox
    return float(box.width), float(box.height)


@pytest.fixture(scope="module")
def rendered(tmp_path_factory):
    d = tmp_path_factory.mktemp("render")
    path = str(d / "report.docx")
    assert "created" in run(dt.create_document(path))
    run(lt.set_page_setup(path, paper_size="A4", margin_top=2.54, margin_bottom=2.54,
                          margin_left=3.18, margin_right=3.18))
    # cover (paragraph 0) + page break (paragraph 1)
    run(ct.add_paragraph(path, "COVER PAGE 封面", font_size=28, bold=True))
    run(ct.add_page_break(path))
    for ch, name in ((1, "引言"), (2, "方法")):
        run(ct.add_heading(path, f"第{ch}章 {name}", 1, font_name="黑体"))
        for i in range(22):
            run(ct.add_paragraph(path, f"Chapter {ch} paragraph {i}. " + "正文内容测试。" * 12,
                                 font_name="宋体"))
    run(ct.add_paragraph(path, "See the project homepage for details."))
    link_para = len(Document(path).paragraphs) - 1
    run(rt.add_hyperlink(path, "https://example.com/word-mcp", paragraph_index=link_para,
                         target_text="project homepage"))
    run(rt.add_comment(path, link_para, "Reviewer note", target_text="details", author="Tester"))

    # landscape section with a wide table
    run(lt.add_section_break(path, orientation="landscape"))
    run(ct.add_heading(path, "第3章 宽表", 1))
    run(ct.add_paragraph(path, "LANDSCAPE SECTION"))
    run(ct.add_table(path, 3, 8, [[f"c{r}{c}" for c in range(8)] for r in range(3)]))

    # portrait appendix with its own roman numbering
    run(lt.add_section_break(path, orientation="portrait"))
    run(ct.add_heading(path, "附录 A", 1))
    run(ct.add_paragraph(path, "APPENDIX BODY"))

    # headers / footers
    run(lt.set_header_footer(path, "header", "MCP 测试报告\t\t{DATE}", border_line=True, font_size=9))
    run(lt.set_header_footer(path, "header", "", page_type="first"))
    run(lt.set_header_footer(path, "footer", "", page_type="first"))
    run(lt.add_page_numbers(path, "第 {PAGE} 页 共 {NUMPAGES} 页"))
    run(lt.add_page_numbers(path, "附录-{PAGE}", section_index=2, start_at=1, number_format="upperRoman"))

    # TOC right after the cover page break
    assert "heading(s)" in run(rt.add_table_of_contents(path, title="目录", insert_at_paragraph_index=2))

    pre_pdf = str(d / "before_update.pdf")
    pre = run(et.convert_to_pdf(path, pre_pdf))
    upd = run(rt.update_document_fields(path))
    pdf = str(d / "report.pdf")
    conv = run(et.convert_to_pdf(path, pdf))
    return {"path": path, "pdf": pdf, "pre": pre, "pre_pdf": pre_pdf, "update": upd, "convert": conv}


def test_word_accepts_and_converts(rendered):
    assert rendered["pre"].startswith("Document successfully converted to PDF: "), rendered["pre"]
    assert "Fields updated" in rendered["update"], rendered["update"]
    assert "1 table(s) of contents" in rendered["update"]
    assert rendered["convert"].startswith("Document successfully converted to PDF: "), rendered["convert"]
    # update cleared the "update fields on open" flag
    assert Document(rendered["path"]).settings.element.find(qn("w:updateFields")) is None


def test_page_sizes_and_orientation(rendered):
    reader, texts = _page_texts(rendered["pdf"])
    landscape = [i for i, t in enumerate(texts) if "LANDSCAPE SECTION" in t]
    assert len(landscape) == 1
    for i, page in enumerate(reader.pages):
        w, h = _size(page)
        expected = (A4[1], A4[0]) if i == landscape[0] else A4
        assert (w, h) == pytest.approx(expected, abs=1.5), (i, w, h)


def test_cover_has_no_header_or_footer(rendered):
    _, texts = _page_texts(rendered["pdf"])
    assert "COVER PAGE" in texts[0]
    assert "MCP 测试报告" not in texts[0] and "第 1 页" not in texts[0]


def test_header_and_page_x_of_y(rendered):
    _, texts = _page_texts(rendered["pdf"])
    appendix_start = next(i for i, t in enumerate(texts) if "APPENDIX BODY" in t)
    # NUMPAGES counts the whole document
    total = len(texts)
    for i in range(1, appendix_start):
        assert "MCP 测试报告" in texts[i], (i, texts[i][:120])
        assert re.search(r"\d{4}-\d{2}-\d{2}", texts[i])
        assert f"第 {i + 1} 页 共 {total} 页" in texts[i], (i, texts[i][:200])


def test_appendix_restarts_with_roman_numbers(rendered):
    _, texts = _page_texts(rendered["pdf"])
    appendix_start = next(i for i, t in enumerate(texts) if "APPENDIX BODY" in t)
    assert "附录-I" in texts[appendix_start]
    assert "第 " not in texts[appendix_start].split("APPENDIX BODY")[-1]


def _squash(text):
    """pypdf inserts spaces between CJK and digits ("第 2 章"); compare without whitespace."""
    return re.sub(r"\s+", "", text)


def test_toc_has_real_page_numbers(rendered):
    _, texts = _page_texts(rendered["pdf"])
    flat = [_squash(t) for t in texts]
    assert "目录" in flat[1]
    for heading in ("第1章引言", "第2章方法", "第3章宽表"):
        actual = next(i for i, t in enumerate(flat[2:], start=2) if heading in t) + 1
        m = re.search(re.escape(heading) + r"[.\u2026]*(\d+)", flat[1])
        assert m, (heading, flat[1][:400])
        assert int(m.group(1)) == actual, (heading, m.group(1), actual)
    # the appendix section restarts numbering in upper-case Roman numerals
    assert re.search(r"附录A[.\u2026]*I(?![VXI])", flat[1]), flat[1][:400]
    # before the update was run, convert_to_pdf already honoured "update fields on open"
    _, before = _page_texts(rendered["pre_pdf"])
    assert re.search(r"第2章方法[.\u2026]*\d+", _squash(before[1]))


def test_convert_does_not_modify_source(tmp_path):
    from word_document_server.core.layout import UPDATE_FIELDS_SUCCESSORS, ensure_settings_flag
    path = str(tmp_path / "flagged.docx")
    doc = Document()
    doc.add_heading("Heading", 1)
    doc.save(path)
    run(rt.add_table_of_contents(path))
    data = Path(path).read_bytes()
    assert "successfully converted" in run(et.convert_to_pdf(path))
    assert Path(path).read_bytes() == data  # untouched, flag still there for the user's Word
    assert Document(path).settings.element.find(qn("w:updateFields")) is not None


def _wait_until(pred, seconds=15):
    import time
    end = time.time() + seconds
    while time.time() < end:
        if pred():
            return True
        time.sleep(0.5)
    return pred()


def test_watchdog_stops_only_our_word():
    """A job that overruns its timeout: only that private WINWORD.EXE is killed."""
    import time
    from word_document_server.core import word_com

    before = word_com._winword_pids()
    seen = {}

    def job(word):
        seen["pid"] = word_com._pid_of(word)
        time.sleep(6)  # simulate Word stuck on a modal dialog
        return word.Documents.Count  # COM call on the killed process fails

    with pytest.raises(word_com.WordTimeout):
        word_com.run_in_private_word(job, timeout=3)
    assert seen["pid"] and seen["pid"] not in before
    assert seen["pid"] not in word_com._winword_pids()
    assert before <= word_com._winword_pids()  # Word instances that were already running survive


def test_refuses_to_run_without_identified_pid(monkeypatch):
    from word_document_server.core import word_com

    before = word_com._winword_pids()
    monkeypatch.setattr(word_com, "_pid_of", lambda word: None)
    monkeypatch.setattr(word_com, "_pid_by_wmi", lambda before, started: None)
    ran = []
    with pytest.raises(word_com.WordAutomationError, match="Could not identify"):
        word_com.run_in_private_word(lambda w: ran.append(1), timeout=30)
    assert ran == []
    assert _wait_until(lambda: word_com._winword_pids() <= before)  # it quit its Word anyway


def test_wmi_fallback_identifies_our_word(monkeypatch):
    from word_document_server.core import word_com

    found = {}
    real = word_com._pid_by_wmi

    def spy(before, started):
        found["pid"] = real(before, started)
        return found["pid"]

    monkeypatch.setattr(word_com, "_pid_of", lambda word: None)
    monkeypatch.setattr(word_com, "_pid_by_wmi", spy)
    assert word_com.run_in_private_word(lambda w: w.Documents.Count, timeout=60) == 0
    assert found["pid"]


def test_dirty_fields_without_update_flag_do_not_block_export(tmp_path):
    """Page-number and TOC fields carry w:dirty even with update_on_open=False."""
    path = str(tmp_path / "dirty.docx")
    run(dt.create_document(path))
    run(ct.add_heading(path, "Only Heading", 1))
    run(lt.add_page_numbers(path, "P{PAGE}"))
    run(rt.add_table_of_contents(path, title="TOC", update_on_open=False))
    assert Document(path).settings.element.find(qn("w:updateFields")) is None
    pdf = str(tmp_path / "dirty.pdf")
    import time
    t = time.time()
    assert "successfully converted" in run(et.convert_to_pdf(path, pdf))
    assert time.time() - t < 90
    _, texts = _page_texts(pdf)
    flat = re.sub(r"\s+", "", " ".join(texts))
    assert re.search(r"OnlyHeading[.\u2026]*2", flat), flat[:300]  # TOC page numbers were filled in


def test_split_link_keeps_page_break_in_rendering(tmp_path):
    from docx.oxml import OxmlElement
    path = str(tmp_path / "breaks.docx")
    doc = Document()
    r = doc.add_paragraph().add_run("Before")
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r._r.append(br)
    t = OxmlElement("w:t")
    t.text = "Chapter Two"
    r._r.append(t)
    doc.save(path)
    run(rt.add_hyperlink(path, "https://example.com/ch2", paragraph_index=0, target_text="Chapter"))
    pdf = str(tmp_path / "breaks.pdf")
    assert "successfully converted" in run(et.convert_to_pdf(path, pdf))
    reader, texts = _page_texts(pdf)
    assert len(texts) == 2 and "Before" in texts[0] and "Chapter Two" in texts[1]


def test_hyperlink_is_clickable_in_pdf(rendered):
    reader, _ = _page_texts(rendered["pdf"])
    uris = []
    for page in reader.pages:
        for annot in page.get("/Annots") or []:
            a = annot.get_object().get("/A")
            if a and "/URI" in a:
                uris.append(a["/URI"])
    assert "https://example.com/word-mcp" in uris


def test_docx_parts_survive_word_save(rendered):
    doc = Document(rendered["path"])
    assert len(doc.sections) == 3
    comments = [c for c in doc.comments]
    assert any(c.author == "Tester" and "Reviewer note" in c.text for c in comments)
    assert doc.sections[0].different_first_page_header_footer


def test_private_word_does_not_touch_users_word(tmp_path, capfd):
    """A Word instance the user has open must survive convert_to_pdf / update_document_fields."""
    import pythoncom
    import win32com.client

    path = str(tmp_path / "mine.docx")
    run(dt.create_document(path))
    run(ct.add_paragraph(path, "x"))
    other = str(tmp_path / "users_open_doc.docx")
    run(dt.create_document(other))

    pythoncom.CoInitialize()
    user_word = win32com.client.DispatchEx("Word.Application")
    try:
        user_word.Visible = False
        user_doc = user_word.Documents.Open(other)
        assert "successfully converted" in run(et.convert_to_pdf(path, str(tmp_path / "mine.pdf")))
        assert "Fields updated" in run(rt.update_document_fields(path))
        # the "user's" Word is still alive with its document open
        assert user_word.Documents.Count == 1
        assert user_doc.Name == "users_open_doc.docx"
        # COM proxies were released before CoUninitialize
        assert "IUnknown" not in capfd.readouterr().err
    finally:
        try:
            user_word.Quit(0)
        finally:
            pythoncom.CoUninitialize()
