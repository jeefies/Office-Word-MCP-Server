"""
Font helpers that handle East Asian (CJK) fonts correctly.

python-docx's ``font.name = X`` only writes ``w:rFonts/@w:ascii`` and ``@w:hAnsi``,
so Chinese/Japanese/Korean characters keep using the theme East Asian font.
These helpers mirror Word's UI behaviour:

* picking a CJK font (e.g. "宋体", "SimHei", "Microsoft YaHei") applies it to
  Latin *and* East Asian text (ascii / hAnsi / eastAsia / cs);
* picking a Latin font (e.g. "Times New Roman") only changes Latin text,
  unless an explicit ``east_asia`` font is also given.
"""
import re
from typing import Optional

from docx.oxml.ns import qn

# ASCII names of common CJK fonts (lower-case, spaces removed) and prefixes.
_CJK_FONT_NAMES = {
    "simsun", "nsimsun", "simhei", "kaiti", "kaiti_gb2312", "fangsong", "fangsong_gb2312",
    "microsoftyahei", "microsoftyaheiui", "microsoftjhenghei", "microsoftjhengheiui",
    "dengxian", "dengxianlight", "mingliu", "pmingliu", "mingliu_hkscs", "simkai", "simfang",
    "lisu", "youyuan", "stsong", "stheiti", "stkaiti", "stfangsong", "stzhongsong", "stxihei",
    "stxinwei", "stliti", "sthupo", "stcaiyun", "pingfangsc", "pingfangtc", "hiraginosansgb",
    "msmincho", "msgothic", "mspmincho", "mspgothic", "yugothic", "yumincho", "meiryo",
    "meiryoui", "malgungothic", "batang", "gulim", "dotum", "gungsuh",
}
_CJK_FONT_PREFIXES = (
    "sourcehansans", "sourcehanserif", "notosanscjk", "notoserifcjk", "notosanssc",
    "notoserifsc", "fz", "hy", "hanyi", "sthupo", "wenquanyi", "arphic",
)


def is_east_asian_font(font_name: Optional[str]) -> bool:
    """Return True if *font_name* looks like a CJK font."""
    if not font_name:
        return False
    if re.search(r"[^\x00-\x7f]", font_name):  # e.g. 宋体, 微软雅黑, 汉仪正圆-45W
        return True
    key = font_name.lower().replace(" ", "").replace("-", "")
    return key in _CJK_FONT_NAMES or key.startswith(_CJK_FONT_PREFIXES)


def _apply_rfonts(rPr, font_name: Optional[str], east_asia: Optional[str]) -> None:
    rFonts = rPr.get_or_add_rFonts()
    if font_name:
        rFonts.set(qn("w:ascii"), font_name)
        rFonts.set(qn("w:hAnsi"), font_name)
        rFonts.set(qn("w:cs"), font_name)
        # Explicit font overrides theme fonts, otherwise Word may ignore it.
        for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme"):
            rFonts.attrib.pop(qn(attr), None)
    ea = east_asia or (font_name if is_east_asian_font(font_name) else None)
    if ea:
        rFonts.set(qn("w:eastAsia"), ea)
        rFonts.attrib.pop(qn("w:eastAsiaTheme"), None)


def set_run_font_name(run, font_name: Optional[str], east_asia: Optional[str] = None) -> None:
    """Set the font of a python-docx ``Run`` (handles CJK fonts)."""
    if not font_name and not east_asia:
        return
    _apply_rfonts(run._element.get_or_add_rPr(), font_name, east_asia)


def set_style_font_name(style, font_name: Optional[str], east_asia: Optional[str] = None) -> None:
    """Set the font of a python-docx style (paragraph or character)."""
    if not font_name and not east_asia:
        return
    _apply_rfonts(style.element.get_or_add_rPr(), font_name, east_asia)
