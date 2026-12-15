from docx import Document
from docx.oxml.ns import qn

from conftest import run
from word_document_server.tools import content_tools, format_tools
from word_document_server.utils.font_utils import (
    is_east_asian_font, set_run_font_name, set_style_font_name,
)


def _rfonts(run_):
    return run_._element.rPr.rFonts


def test_is_east_asian_font():
    for name in ["宋体", "黑体", "微软雅黑", "汉仪正圆-45W", "SimSun", "SimHei", "Microsoft YaHei",
                 "DengXian", "KaiTi", "FangSong_GB2312", "MS Mincho", "Source Han Serif SC",
                 "Noto Sans CJK SC"]:
        assert is_east_asian_font(name), name
    for name in ["Times New Roman", "Arial", "Calibri", "Helvetica", "Cambria Math", "", None]:
        assert not is_east_asian_font(name), name


def test_cjk_font_sets_east_asia_slot():
    doc = Document()
    r = doc.add_paragraph().add_run("中文 text")
    set_run_font_name(r, "宋体")
    f = _rfonts(r)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        assert f.get(qn(attr)) == "宋体"


def test_latin_font_leaves_east_asia_alone():
    doc = Document()
    r = doc.add_paragraph().add_run("x")
    set_run_font_name(r, "Times New Roman")
    f = _rfonts(r)
    assert f.get(qn("w:ascii")) == "Times New Roman"
    assert f.get(qn("w:eastAsia")) is None


def test_explicit_east_asia_and_theme_attrs_removed():
    doc = Document()
    r = doc.add_paragraph().add_run("x")
    rfonts = r._element.get_or_add_rPr().get_or_add_rFonts()
    rfonts.set(qn("w:asciiTheme"), "minorHAnsi")
    rfonts.set(qn("w:eastAsiaTheme"), "minorEastAsia")
    set_run_font_name(r, "Times New Roman", east_asia="SimSun")
    f = _rfonts(r)
    assert f.get(qn("w:asciiTheme")) is None and f.get(qn("w:eastAsiaTheme")) is None
    assert f.get(qn("w:eastAsia")) == "SimSun" and f.get(qn("w:ascii")) == "Times New Roman"


def test_style_font():
    doc = Document()
    style = doc.styles["Normal"]
    set_style_font_name(style, "黑体")
    assert style.element.rPr.rFonts.get(qn("w:eastAsia")) == "黑体"


def test_add_paragraph_tool_applies_cjk_font(make_doc):
    path = make_doc()
    run(content_tools.add_paragraph(path, "中文段落", font_name="宋体", font_size=12))
    run(content_tools.add_heading(path, "标题", level=1, font_name="黑体"))
    doc = Document(path)
    assert _rfonts(doc.paragraphs[-2].runs[0]).get(qn("w:eastAsia")) == "宋体"
    assert _rfonts(doc.paragraphs[-1].runs[0]).get(qn("w:eastAsia")) == "黑体"


def test_format_text_tool_applies_cjk_font(make_doc):
    path = make_doc(builder=lambda d: d.add_paragraph("前缀需要加粗的文字后缀"))
    res = run(format_tools.format_text(path, 0, 2, 8, font_name="SimHei", bold=True))
    assert "formatted" in res.lower() or "success" in res.lower(), res
    doc = Document(path)
    target = [r for r in doc.paragraphs[0].runs if r.text == "需要加粗的文"][0]
    assert _rfonts(target).get(qn("w:eastAsia")) == "SimHei"
    assert doc.paragraphs[0].text == "前缀需要加粗的文字后缀"
