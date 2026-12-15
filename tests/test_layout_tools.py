import json

import pytest
from pathlib import Path
from docx import Document
from docx.enum.section import WD_ORIENTATION, WD_SECTION_START
from docx.oxml.ns import qn
from docx.shared import Cm

from conftest import assert_sectpr_schema_order, run
from word_document_server.core.layout import parse_template, text_with_fields
from word_document_server.tools import layout_tools as lt


def _setup(path, unit="cm"):
    return json.loads(run(lt.get_page_setup(path, unit)))


def _three_paragraphs(doc):
    for t in ("one", "two", "three"):
        doc.add_paragraph(t)


# ----------------------------------------------------------------------------- page setup

def test_get_page_setup_default_letter(make_doc):
    data = _setup(make_doc())
    s = data["sections"][0]
    assert s["paper_size"] == "LETTER" and s["orientation"] == "portrait"
    assert s["page_width"] == 21.59 and s["margin_left"] == 3.17
    assert data["odd_even_pages_different"] is False
    assert _setup(make_doc("b.docx"), "inch")["sections"][0]["page_width"] == 8.5


def test_set_a4_with_chinese_margins(make_doc):
    path = make_doc()
    res = run(lt.set_page_setup(path, paper_size="A4", margin_top=2.54, margin_bottom=2.54,
                                margin_left=3.18, margin_right=3.18, header_distance=1.5,
                                footer_distance=1.75, gutter=0.5))
    assert "updated" in res, res
    s = _setup(path)["sections"][0]
    assert s["paper_size"] == "A4" and s["orientation"] == "portrait"
    assert (s["page_width"], s["page_height"]) == (21.0, 29.7)
    assert (s["margin_top"], s["margin_left"], s["gutter"]) == (2.54, 3.18, 0.5)
    assert (s["header_distance"], s["footer_distance"]) == (1.5, 1.75)
    assert_sectpr_schema_order(Document(path))


def test_orientation_swaps_and_is_kept_when_paper_changes(make_doc):
    path = make_doc()
    run(lt.set_page_setup(path, paper_size="A4", orientation="landscape"))
    s = _setup(path)["sections"][0]
    assert s["orientation"] == "landscape" and (s["page_width"], s["page_height"]) == (29.7, 21.0)
    assert Document(path).sections[0].orientation == WD_ORIENTATION.LANDSCAPE
    run(lt.set_page_setup(path, paper_size="A3"))  # keeps landscape
    s = _setup(path)["sections"][0]
    assert s["paper_size"] == "A3" and (s["page_width"], s["page_height"]) == (42.0, 29.7)
    run(lt.set_page_setup(path, orientation="portrait"))
    s = _setup(path)["sections"][0]
    assert s["orientation"] == "portrait" and (s["page_width"], s["page_height"]) == (29.7, 42.0)


def test_custom_size_in_mm_and_case_insensitive_paper(make_doc):
    path = make_doc()
    run(lt.set_page_setup(path, page_width=100, page_height=150, unit="mm",
                          margin_left=10, margin_right=10, margin_top=10, margin_bottom=10))
    s = _setup(path, "mm")["sections"][0]
    # Word stores twips (1/1440 inch), so 100 mm round-trips as ~99.99 mm
    assert s["page_width"] == pytest.approx(100, abs=0.02)
    assert s["page_height"] == pytest.approx(150, abs=0.02)
    assert s["margin_left"] == pytest.approx(10, abs=0.02)
    assert s["paper_size"] is None
    run(lt.set_page_setup(path, paper_size="b5"))
    assert _setup(path)["sections"][0]["paper_size"] == "B5"


@pytest.mark.parametrize("kwargs, fragment", [
    ({"paper_size": "A9"}, "Unknown paper_size"),
    ({"orientation": "sideways"}, "orientation must be"),
    ({"margin_top": -1}, "must not be negative"),
    ({"page_width": 0}, "must be positive"),
    ({"unit": "furlong"}, "Unsupported unit"),
    ({"section_index": 5}, "Invalid section_index"),
    ({"columns": 0}, "columns must be"),
    ({"page_number_format": "klingon"}, "Unknown page_number_format"),
    ({"margin_left": 12, "margin_right": 12}, "no room for text"),
    ({"margin_top": 15, "margin_bottom": 15}, "no room for text"),
])
def test_set_page_setup_validation_leaves_file_unchanged(make_doc, kwargs, fragment):
    path = make_doc()
    before = Path(path).read_bytes()
    res = run(lt.set_page_setup(path, **kwargs))
    assert fragment in res, res
    assert Path(path).read_bytes() == before


def test_columns_numbering_and_flags(make_doc):
    path = make_doc(builder=_three_paragraphs)
    run(lt.set_page_setup(path, columns=2, column_spacing=1, different_first_page=True,
                          odd_even_pages_different=True, page_number_start=5,
                          page_number_format="upperRoman"))
    data = _setup(path)
    s = data["sections"][0]
    assert s["columns"] == 2 and s["column_spacing"] == 1.0
    assert s["different_first_page"] is True and data["odd_even_pages_different"] is True
    assert (s["page_number_start"], s["page_number_format"]) == (5, "upperRoman")
    doc = Document(path)
    assert_sectpr_schema_order(doc)
    run(lt.set_page_setup(path, columns=1, different_first_page=False, odd_even_pages_different=False))
    data = _setup(path)
    assert data["sections"][0]["columns"] == 1
    assert data["sections"][0]["different_first_page"] is False
    assert data["odd_even_pages_different"] is False


def test_missing_file_messages(tmp_path):
    missing = str(tmp_path / "nope.docx")
    for coro in (lt.get_page_setup(missing), lt.set_page_setup(missing, paper_size="A4"),
                 lt.add_section_break(missing), lt.get_headers_footers(missing),
                 lt.set_header_footer(missing, "header", "x"), lt.add_page_numbers(missing)):
        assert "does not exist" in run(coro)


# ----------------------------------------------------------------------------- sections

def test_section_break_at_end_landscape(make_doc):
    path = make_doc(builder=_three_paragraphs)
    run(lt.set_page_setup(path, paper_size="A4"))
    res = run(lt.add_section_break(path, orientation="landscape"))
    assert "New section index: 1" in res, res
    d = Document(path)
    d.add_paragraph("wide table goes here")
    d.save(path)
    data = _setup(path)["sections"]
    assert [s["orientation"] for s in data] == ["portrait", "landscape"]
    assert data[1]["paper_size"] == "A4" and data[1]["start_type"] == "new_page"
    doc = Document(path)
    assert doc.paragraphs[-1].text == "wide table goes here"
    assert_sectpr_schema_order(doc)


def test_section_break_after_paragraph_keeps_header_and_settings(make_doc):
    path = make_doc(builder=_three_paragraphs)
    run(lt.set_page_setup(path, paper_size="A4", margin_left=2))
    run(lt.set_header_footer(path, "header", "Shared header"))
    res = run(lt.add_section_break(path, "continuous", paragraph_index=0))
    assert "New section index: 1" in res, res
    doc = Document(path)
    assert len(doc.sections) == 2
    assert doc.paragraphs[0]._p.pPr.sectPr is not None  # break sits on paragraph 0
    assert [p.text for p in doc.paragraphs] == ["one", "two", "three"]
    assert doc.sections[1].start_type == WD_SECTION_START.CONTINUOUS
    assert doc.sections[0].start_type == WD_SECTION_START.NEW_PAGE
    for s in doc.sections:
        assert round(s.left_margin.cm, 2) == 2.0 and s.page_width == Document(path).sections[0].page_width
    # section 0 keeps the header definition, section 1 is linked to it (same appearance)
    assert not doc.sections[0].header.is_linked_to_previous
    assert doc.sections[1].header.is_linked_to_previous
    hf = json.loads(run(lt.get_headers_footers(path)))
    assert hf["sections"][0]["header_default"]["text"] == "Shared header"
    assert_sectpr_schema_order(doc)

    # a second break in the first section, and refusing a duplicate
    assert "already ends a section" in run(lt.add_section_break(path, paragraph_index=0))
    res = run(lt.add_section_break(path, "odd_page", paragraph_index=1))
    assert "New section index: 2" in res, res
    assert len(Document(path).sections) == 3


def test_section_break_validation(make_doc):
    path = make_doc(builder=_three_paragraphs)
    assert "Unknown start_type" in run(lt.add_section_break(path, "sometimes"))
    assert "Invalid paragraph_index" in run(lt.add_section_break(path, paragraph_index=99))
    assert "orientation must be" in run(lt.add_section_break(path, orientation="diagonal"))


def test_page_setup_per_section(make_doc):
    path = make_doc(builder=_three_paragraphs)
    run(lt.add_section_break(path, paragraph_index=1))
    run(lt.set_page_setup(path, section_index=-1, orientation="landscape", margin_top=1))
    data = _setup(path)["sections"]
    assert data[0]["orientation"] == "portrait" and data[1]["orientation"] == "landscape"
    assert data[0]["margin_top"] == 2.54 and data[1]["margin_top"] == 1.0
    run(lt.set_page_setup(path, paper_size="A4"))  # all sections
    data = _setup(path)["sections"]
    assert [s["paper_size"] for s in data] == ["A4", "A4"]
    assert [s["orientation"] for s in data] == ["portrait", "landscape"]


# ----------------------------------------------------------------------------- headers / footers

def test_template_parser():
    assert parse_template("第 {PAGE} 页 共 {NUMPAGES} 页") == [
        ("text", "第 "), ("field", "PAGE"), ("text", " 页 共 "), ("field", "NUMPAGES"), ("text", " 页")]
    assert parse_template("{{PAGE}} {UNKNOWN}") == [("text", "{PAGE} {UNKNOWN}")]
    assert parse_template("") == []


def test_footer_with_page_fields_roundtrip(make_doc):
    path = make_doc()
    res = run(lt.set_header_footer(path, "footer", "第 {PAGE} 页 共 {NUMPAGES} 页", font_name="宋体",
                                   font_size=9, alignment="right"))
    assert "set for all sections" in res, res
    doc = Document(path)
    footer = doc.sections[0].footer
    instr = [t.text.strip() for t in footer._element.iter(qn("w:instrText"))]
    assert instr == ["PAGE", "NUMPAGES"]
    types = [f.get(qn("w:fldCharType")) for f in footer._element.iter(qn("w:fldChar"))]
    assert types == ["begin", "separate", "end"] * 2
    p = footer.paragraphs[0]
    assert p.style.name == "Footer" and p.alignment == 2  # RIGHT
    assert all(r.font.size.pt == 9 for r in p.runs)
    assert p.runs[0]._element.rPr.rFonts.get(qn("w:eastAsia")) == "宋体"
    hf = json.loads(run(lt.get_headers_footers(path)))
    assert hf["sections"][0]["footer_default"]["text"] == "第 {PAGE} 页 共 {NUMPAGES} 页"


def test_header_three_part_tabs_multiline_border_and_literal_braces(make_doc):
    path = make_doc()
    run(lt.set_page_setup(path, paper_size="A4", margin_left=3, margin_right=3))
    run(lt.set_header_footer(path, "header", "Left\tMiddle {{x}}\t{DATE}\nSecond line",
                             border_line=True, color="#666666", bold=True))
    doc = Document(path)
    paras = doc.sections[0].header.paragraphs
    assert len(paras) == 2 and paras[1].text == "Second line"
    stops = {(round(t.position.cm, 2), str(t.alignment)) for t in paras[0].paragraph_format.tab_stops}
    assert (7.5, "CENTER (1)") in stops and (15.0, "RIGHT (2)") in stops
    assert paras[1]._p.pPr.find(qn("w:pBdr")) is not None  # line under the header
    assert paras[0].runs[0].font.color.rgb == paras[0].runs[0].font.color.rgb.from_string("666666")
    text = json.loads(run(lt.get_headers_footers(path)))["sections"][0]["header_default"]["text"]
    assert text == "Left\tMiddle {x}\t{DATE}\nSecond line"


def test_footer_border_on_top(make_doc):
    path = make_doc()
    run(lt.set_header_footer(path, "footer", "a\nb", border_line=True))
    paras = Document(path).sections[0].footer.paragraphs
    border = paras[0]._p.pPr.find(qn("w:pBdr"))
    assert border is not None and border[0].tag == qn("w:top")
    assert paras[1]._p.pPr.find(qn("w:pBdr")) is None


def test_first_and_even_page_variants_enable_flags(make_doc):
    path = make_doc()
    res = run(lt.set_header_footer(path, "header", "", page_type="first"))
    assert "cleared" in res and "different first page" in res, res
    res = run(lt.set_header_footer(path, "footer", "even {PAGE}", page_type="even"))
    assert "odd & even" in res, res
    run(lt.set_header_footer(path, "footer", "odd {PAGE}", page_type="odd"))
    doc = Document(path)
    s = doc.sections[0]
    assert s.different_first_page_header_footer and doc.settings.odd_and_even_pages_header_footer
    hf = json.loads(run(lt.get_headers_footers(path)))["sections"][0]
    assert hf["header_first"]["text"] == ""
    assert hf["footer_even"]["text"] == "even {PAGE}"
    assert hf["footer_default"]["text"] == "odd {PAGE}"


def test_per_section_header_and_relink(make_doc):
    path = make_doc(builder=_three_paragraphs)
    run(lt.add_section_break(path, paragraph_index=0))
    run(lt.add_section_break(path, paragraph_index=1))
    run(lt.set_header_footer(path, "header", "Main"))
    run(lt.set_header_footer(path, "header", "Appendix", section_index=2))
    hf = json.loads(run(lt.get_headers_footers(path)))["sections"]
    assert hf[0]["header_default"]["text"] == "Main"
    assert hf[1]["header_default"]["linked_to_previous"] is True
    assert hf[2]["header_default"] == {"linked_to_previous": False, "text": "Appendix"}
    # whole-document call relinks section 2
    run(lt.set_header_footer(path, "header", "Everywhere"))
    hf = json.loads(run(lt.get_headers_footers(path)))["sections"]
    assert hf[0]["header_default"]["text"] == "Everywhere"
    assert all(s["header_default"]["linked_to_previous"] for s in hf[1:])
    assert_sectpr_schema_order(Document(path))


def test_set_header_validation(make_doc):
    path = make_doc()
    assert "page_type must be" in run(lt.set_header_footer(path, "header", "x", page_type="last"))
    assert "alignment must be" in run(lt.set_header_footer(path, "header", "x", alignment="up"))
    assert "Invalid section_index" in run(lt.set_header_footer(path, "header", "x", section_index=3))
    assert "color must be" in run(lt.set_header_footer(path, "header", "x", color="notacolor"))


def test_add_page_numbers(make_doc):
    path = make_doc(builder=_three_paragraphs)
    run(lt.add_section_break(path, paragraph_index=1))
    res = run(lt.add_page_numbers(path, "- {PAGE} -", start_at=1, number_format="lowerRoman"))
    assert res.startswith("Page numbers added") and "lowerRoman" in res, res
    doc = Document(path)
    pg0 = doc.sections[0]._sectPr.find(qn("w:pgNumType"))
    pg1 = doc.sections[1]._sectPr.find(qn("w:pgNumType"))
    assert pg0.get(qn("w:start")) == "1" and pg0.get(qn("w:fmt")) == "lowerRoman"
    assert pg1.get(qn("w:start")) is None and pg1.get(qn("w:fmt")) == "lowerRoman"
    # restart arabic numbering in section 1
    run(lt.add_page_numbers(path, "{PAGE}", section_index=1, start_at=1, number_format="decimal",
                            alignment="right"))
    hf = json.loads(run(lt.get_headers_footers(path)))["sections"]
    assert hf[0]["footer_default"]["text"] == "- {PAGE} -"
    assert hf[1]["footer_default"]["text"] == "{PAGE}"
    assert_sectpr_schema_order(Document(path))
    assert "must contain {PAGE}" in run(lt.add_page_numbers(path, "no field"))
    assert "location must be" in run(lt.add_page_numbers(path, location="margin"))
    assert "Unknown number_format" in run(lt.add_page_numbers(path, number_format="x"))


def test_text_with_fields_handles_fldsimple_and_nested():
    doc = Document()
    p = doc.add_paragraph("A ")
    simple = p._p.makeelement(qn("w:fldSimple"), {qn("w:instr"): " NUMPAGES "})
    r = simple.makeelement(qn("w:r"), {})
    t = r.makeelement(qn("w:t"), {})
    t.text = "9"
    r.append(t)
    simple.append(r)
    p._p.append(simple)
    assert text_with_fields(p._p) == "A {NUMPAGES}"
