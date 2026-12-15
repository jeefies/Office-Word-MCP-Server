"""
Page layout, section and header/footer helpers (OOXML level).

Everything here works on python-docx objects and never saves the document;
the tool layer (``tools/layout_tools.py``) handles I/O and user-facing messages.
"""
import copy
import datetime
import re
from typing import Dict, List, Optional, Tuple

from docx.enum.section import WD_ORIENTATION, WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Inches, Mm, Pt, RGBColor

from word_document_server.utils.font_utils import set_run_font_name

# --------------------------------------------------------------------------- units

_UNIT_FACTORY = {"cm": Cm, "mm": Mm, "inch": Inches, "in": Inches, "pt": Pt}
_EMU_PER_UNIT = {"cm": 360000, "mm": 36000, "inch": 914400, "in": 914400, "pt": 12700}


def normalize_unit(unit: Optional[str]) -> str:
    u = (unit or "cm").strip().lower()
    if u in ("inches", "\""):
        u = "inch"
    if u not in _UNIT_FACTORY:
        raise ValueError(f"Unsupported unit '{unit}'. Use one of: cm, mm, inch, pt")
    return u


def to_length(value: float, unit: str):
    return _UNIT_FACTORY[normalize_unit(unit)](float(value))


def from_length(length, unit: str, ndigits: int = 2) -> Optional[float]:
    if length is None:
        return None
    return round(int(length) / _EMU_PER_UNIT[normalize_unit(unit)], ndigits)


# --------------------------------------------------------------------------- paper

# Portrait (width, height) in millimetres.
PAPER_SIZES_MM: Dict[str, Tuple[float, float]] = {
    "A3": (297, 420),
    "A4": (210, 297),
    "A5": (148, 210),
    "B4": (257, 364),  # JIS B4, what Word calls "B4"
    "B5": (182, 257),  # JIS B5, what Word calls "B5"
    "LETTER": (215.9, 279.4),
    "LEGAL": (215.9, 355.6),
    "16K": (184, 260),  # 16开
}


def detect_paper_size(width, height) -> Optional[str]:
    """Return the paper name for a page size (either orientation), within 1 mm."""
    w_mm, h_mm = int(width) / 36000, int(height) / 36000
    short, long_ = sorted((w_mm, h_mm))
    for name, (pw, ph) in PAPER_SIZES_MM.items():
        if abs(short - pw) <= 1 and abs(long_ - ph) <= 1:
            return name
    return None


# --------------------------------------------------------------------------- sectPr

# Children of w:sectPr in schema order (CT_SectPr).
_SECTPR_ORDER = [
    "w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr", "w:type",
    "w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType",
    "w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection",
    "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange",
]


def get_or_add_sectpr_child(sectPr, tag: str):
    el = sectPr.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        successors = _SECTPR_ORDER[_SECTPR_ORDER.index(tag) + 1:]
        sectPr.insert_element_before(el, *successors)
    return el


SECTION_START_TYPES = {
    "new_page": WD_SECTION_START.NEW_PAGE,
    "continuous": WD_SECTION_START.CONTINUOUS,
    "odd_page": WD_SECTION_START.ODD_PAGE,
    "even_page": WD_SECTION_START.EVEN_PAGE,
    "new_column": WD_SECTION_START.NEW_COLUMN,
}
_START_TYPE_NAMES = {v: k for k, v in SECTION_START_TYPES.items()}

PAGE_NUMBER_FORMATS = {
    "decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter",
    "chineseCounting", "chineseCountingThousand", "ideographTraditional",
    "decimalEnclosedCircle", "decimalFullWidth", "numberInDash",
}


def resolve_section_indices(doc, section_index: Optional[int]) -> List[int]:
    n = len(doc.sections)
    if section_index is None:
        return list(range(n))
    idx = int(section_index)
    if idx < 0:
        idx += n
    if not 0 <= idx < n:
        raise IndexError(f"Invalid section_index {section_index}. Document has {n} section(s) (0-{n - 1}).")
    return [idx]


def get_columns(section) -> Tuple[int, Optional[int]]:
    cols = section._sectPr.find(qn("w:cols"))
    if cols is None:
        return 1, None
    explicit = cols.findall(qn("w:col"))
    equal = cols.get(qn("w:equalWidth"))
    if explicit and equal in ("0", "false", "off"):
        num = len(explicit)  # unequal columns: Word lays out the w:col children
    else:
        num = int(cols.get(qn("w:num"), "1") or 1)
    space = cols.get(qn("w:space"))
    return num, (int(space) if space is not None else None)


def set_columns(section, num: Optional[int], spacing_twips: Optional[int]) -> None:
    cols = get_or_add_sectpr_child(section._sectPr, "w:cols")
    if num is not None:
        # explicit w:col widths (unequal columns) would override w:num - drop them
        for child in list(cols):
            cols.remove(child)
        cols.attrib.pop(qn("w:equalWidth"), None)
        cols.set(qn("w:num"), str(int(num)))
    if spacing_twips is not None:
        cols.set(qn("w:space"), str(int(spacing_twips)))


def get_page_number_settings(section) -> Tuple[Optional[int], Optional[str]]:
    pg = section._sectPr.find(qn("w:pgNumType"))
    if pg is None:
        return None, None
    start = pg.get(qn("w:start"))
    return (int(start) if start is not None else None), pg.get(qn("w:fmt"))


def set_page_number_settings(section, start: Optional[int], fmt: Optional[str],
                             restart: bool = False) -> None:
    pg = get_or_add_sectpr_child(section._sectPr, "w:pgNumType")
    if start is not None:
        pg.set(qn("w:start"), str(int(start)))
    elif restart:
        pg.set(qn("w:start"), "1")
    if fmt is not None:
        pg.set(qn("w:fmt"), fmt)


def describe_section(doc, index: int, unit: str = "cm") -> Dict:
    s = doc.sections[index]
    cols, col_space = get_columns(s)
    pn_start, pn_fmt = get_page_number_settings(s)
    landscape = s.orientation == WD_ORIENTATION.LANDSCAPE or (
        s.page_width is not None and s.page_height is not None and s.page_width > s.page_height)
    info = {
        "section_index": index,
        "start_type": _START_TYPE_NAMES.get(s.start_type, str(s.start_type)),
        "paper_size": detect_paper_size(s.page_width, s.page_height) if s.page_width else None,
        "orientation": "landscape" if landscape else "portrait",
        "unit": unit,
        "page_width": from_length(s.page_width, unit),
        "page_height": from_length(s.page_height, unit),
        "margin_top": from_length(s.top_margin, unit),
        "margin_bottom": from_length(s.bottom_margin, unit),
        "margin_left": from_length(s.left_margin, unit),
        "margin_right": from_length(s.right_margin, unit),
        "gutter": from_length(s.gutter, unit),
        "header_distance": from_length(s.header_distance, unit),
        "footer_distance": from_length(s.footer_distance, unit),
        "columns": cols,
        "column_spacing": from_length(Emu(col_space * 635), unit) if col_space is not None else None,
        "different_first_page": bool(s.different_first_page_header_footer),
        "page_number_start": pn_start,
        "page_number_format": pn_fmt,
    }
    return info


def insert_section_break_after(doc, paragraph_index: int, start_type) -> None:
    """Insert a section break right after body paragraph *paragraph_index*.

    The section that ends at the break keeps the current settings and header/footer
    references; the new section after the break is linked to it (same appearance)
    and starts with *start_type*.  Mirrors python-docx's ``add_section``.
    """
    paragraphs = doc.paragraphs
    if not 0 <= paragraph_index < len(paragraphs):
        raise IndexError(f"Invalid paragraph_index {paragraph_index}. Document has "
                         f"{len(paragraphs)} paragraphs (0-{len(paragraphs) - 1}).")
    p = paragraphs[paragraph_index]._p
    if p.pPr is not None and p.pPr.sectPr is not None:
        raise ValueError(f"Paragraph {paragraph_index} already ends a section.")

    # The sectPr governing this paragraph is the next one in document order.
    governing = None
    for following in p.itersiblings():
        if following.tag == qn("w:p"):
            ppr = following.find(qn("w:pPr"))
            if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
                governing = ppr.find(qn("w:sectPr"))
                break
        elif following.tag == qn("w:sectPr"):
            governing = following
            break
    if governing is None:
        governing = doc.element.body.get_or_add_sectPr()

    ended = copy.deepcopy(governing)
    for attr in list(ended.attrib):
        if attr.startswith(qn("w:rsid")):
            del ended.attrib[attr]
    p.set_sectPr(ended)
    for ref in governing.xpath("w:headerReference|w:footerReference"):
        governing.remove(ref)
    governing.start_type = start_type
    continue_page_numbering(governing)


def continue_page_numbering(sectPr) -> None:
    """Drop a numbering restart (w:pgNumType/@w:start) so the section continues counting.

    Used for the section *after* a new break: the restart belongs to the section that
    already started before the break, otherwise both halves would restart at the same number.
    """
    pg = sectPr.find(qn("w:pgNumType"))
    if pg is not None:
        pg.attrib.pop(qn("w:start"), None)
        if not pg.attrib:
            sectPr.remove(pg)


def ensure_settings_flag(doc, tag: str, successors: List[str]) -> None:
    """Add an on/off flag element (e.g. w:updateFields) to settings.xml in schema order."""
    settings = doc.settings.element
    el = settings.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        settings.insert_element_before(el, *successors)
    el.set(qn("w:val"), "true")


def remove_settings_flag(doc, tag: str) -> None:
    settings = doc.settings.element
    for el in settings.findall(qn(tag)):
        settings.remove(el)


UPDATE_FIELDS_SUCCESSORS = [
    "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat", "w:docVars", "w:rsids",
    "m:mathPr", "w:attachedSchema", "w:themeFontLang", "w:clrSchemeMapping",
    "w:doNotIncludeSubdocsInStats", "w:doNotAutoCompressPictures", "w:forceUpgrade",
    "w:captions", "w:readModeInkLockDown", "w:smartTagType", "sl:schemaLibrary",
    "w:shapeDefaults", "w:doNotEmbedSmartTags", "w:decimalSymbol", "w:listSeparator",
]

# --------------------------------------------------------------------------- fields

FIELD_PLACEHOLDERS = {
    "PAGE": "PAGE",
    "NUMPAGES": "NUMPAGES",
    "SECTIONPAGES": "SECTIONPAGES",
    "DATE": 'DATE \\@ "yyyy-MM-dd"',
}
_TEMPLATE_RE = re.compile(r"\{\{|\}\}|\{(" + "|".join(FIELD_PLACEHOLDERS) + r")\}")


def parse_template(text: str) -> List[Tuple[str, str]]:
    """Split text into [('text', s) | ('field', NAME)] segments. ``{{``/``}}`` are literal braces."""
    out: List[Tuple[str, str]] = []
    pos = 0
    for m in _TEMPLATE_RE.finditer(text):
        if m.start() > pos:
            out.append(("text", text[pos:m.start()]))
        tok = m.group(0)
        if tok == "{{":
            out.append(("text", "{"))
        elif tok == "}}":
            out.append(("text", "}"))
        else:
            out.append(("field", m.group(1)))
        pos = m.end()
    if pos < len(text):
        out.append(("text", text[pos:]))
    # merge adjacent text segments
    merged: List[Tuple[str, str]] = []
    for kind, val in out:
        if merged and kind == "text" and merged[-1][0] == "text":
            merged[-1] = ("text", merged[-1][1] + val)
        else:
            merged.append((kind, val))
    return merged


def add_field_runs(paragraph, instr: str, cached: str, fmt=None) -> list:
    """Append a complex field (begin / instr / separate / result / end) to *paragraph*."""
    runs = []

    def _run():
        r = paragraph.add_run()
        if fmt:
            fmt(r)
        runs.append(r)
        return r

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")  # ask Word to recalculate when it opens the file
    _run()._r.append(begin)
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    _run()._r.append(it)
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    _run()._r.append(sep)
    _run().text = cached
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    _run()._r.append(end)
    return runs


def _field_placeholder(instr: str) -> str:
    parts = instr.strip().split()
    if not parts:
        return ""
    name = parts[0].upper()
    if name in FIELD_PLACEHOLDERS or name == "TOC":
        return "{" + name + "}"
    if name == "HYPERLINK":
        return ""  # hyperlink fields: keep the visible result text instead
    return "{FIELD:" + instr.strip() + "}"


def text_with_fields(element) -> str:
    """Visible text of an element; fields are rendered as {PAGE}, {NUMPAGES}, ...

    Paragraphs are separated by newlines.
    """
    out: List[str] = []
    # stack of [instr_parts, in_result, placeholder_emitted]
    stack: List[list] = []

    def emit(s: str):
        # Suppress cached results of fields we render as placeholders.
        if stack and stack[-1][1] and stack[-1][2]:
            return
        out.append(s)

    def walk(el):
        tag = el.tag
        if tag == qn("w:fldSimple"):
            ph = _field_placeholder(el.get(qn("w:instr"), ""))
            if ph:
                out.append(ph)
                return
        elif tag == qn("w:fldChar"):
            t = el.get(qn("w:fldCharType"))
            if t == "begin":
                stack.append([[], False, False])
            elif t == "separate" and stack:
                ph = _field_placeholder("".join(stack[-1][0]))
                stack[-1][1] = True
                if ph:
                    if not (len(stack) > 1 and stack[-2][1] and stack[-2][2]):
                        out.append(ph)
                    stack[-1][2] = True
            elif t == "end" and stack:
                frame = stack.pop()
                if not frame[1]:  # field without separate: emit placeholder now
                    ph = _field_placeholder("".join(frame[0]))
                    if ph:
                        out.append(ph)
            return
        elif tag == qn("w:instrText"):
            if stack:
                stack[-1][0].append(el.text or "")
            return
        elif tag == qn("w:t"):
            emit(el.text or "")
            return
        elif tag == qn("w:tab"):
            if el.getparent() is not None and el.getparent().tag == qn("w:r"):
                emit("\t")
            return
        elif tag in (qn("w:br"), qn("w:cr")):
            emit("\n")
            return
        elif tag in (qn("w:delText"), qn("w:pPr"), qn("w:rPr")):
            return
        for child in el:
            walk(child)
        if tag == qn("w:p"):
            out.append("\n")

    walk(element)
    return "".join(out).rstrip("\n")


# --------------------------------------------------------------------------- header / footer

PAGE_TYPES = ("default", "first", "even")
_ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def get_hdrftr(section, kind: str, page_type: str):
    if kind not in ("header", "footer"):
        raise ValueError("kind must be 'header' or 'footer'")
    if page_type not in PAGE_TYPES:
        raise ValueError(f"page_type must be one of {PAGE_TYPES}")
    prefix = {"default": "", "first": "first_page_", "even": "even_page_"}[page_type]
    return getattr(section, prefix + kind)


def _make_run_formatter(font_name, font_size, bold, italic, color):
    def fmt(run):
        if font_name:
            set_run_font_name(run, font_name)
        if font_size:
            run.font.size = Pt(float(font_size))
        if bold is not None:
            run.font.bold = bool(bold)
        if italic is not None:
            run.font.italic = bool(italic)
        if color:
            run.font.color.rgb = RGBColor.from_string(color.lstrip("#").upper())
    return fmt


def _set_paragraph_border(paragraph, side: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    b = OxmlElement(f"w:{side}")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), "6")
    b.set(qn("w:space"), "1")
    b.set(qn("w:color"), "auto")
    pBdr.append(b)
    # w:pBdr must come before w:shd/w:tabs/.../w:jc etc. in pPr
    pPr.insert_element_before(
        pBdr, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
        "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi",
        "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing",
        "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
        "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr",
        "w:pPrChange")


def write_hdrftr_content(doc, section, hf, kind: str, text: str, alignment: str = "center",
                         font_name=None, font_size=None, bold=None, italic=None, color=None,
                         border_line: bool = False) -> None:
    """Replace the content of header/footer *hf* with *text* (supports {PAGE} etc.)."""
    align = alignment.lower() if alignment else "center"
    if align not in _ALIGNMENTS:
        raise ValueError(f"alignment must be one of {list(_ALIGNMENTS)}")
    if color:
        try:
            RGBColor.from_string(color.lstrip("#").upper())
        except ValueError:
            raise ValueError(f"color must be a 6-digit hex RGB such as '666666', got '{color}'")

    el = hf._element
    for child in list(el):
        el.remove(child)

    style_name = "Header" if kind == "header" else "Footer"
    style = doc.styles[style_name] if style_name in [s.name for s in doc.styles] else None
    fmt = _make_run_formatter(font_name, font_size, bold, italic, color)
    text_width = None
    if section.page_width is not None:
        text_width = (section.page_width - (section.left_margin or 0)
                      - (section.right_margin or 0) - (section.gutter or 0))

    lines = (text or "").split("\n")
    paragraphs = []
    for line in lines:
        p = hf.add_paragraph()
        if style is not None:
            p.style = style
        p.alignment = _ALIGNMENTS[align]
        if "\t" in line and text_width:
            # left \t center \t right, aligned to the real text width of this section
            ts = p.paragraph_format.tab_stops
            ours = {int(text_width) // 2, int(text_width)}
            if style is not None:
                for stop in style.paragraph_format.tab_stops:
                    if int(stop.position) not in ours:
                        ts.add_tab_stop(stop.position, WD_TAB_ALIGNMENT.CLEAR)
            ts.add_tab_stop(Emu(int(text_width) // 2), WD_TAB_ALIGNMENT.CENTER)
            ts.add_tab_stop(Emu(int(text_width)), WD_TAB_ALIGNMENT.RIGHT)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for kind_, val in parse_template(line):
            if kind_ == "text":
                fmt(p.add_run(val))
            else:
                cached = datetime.date.today().isoformat() if val == "DATE" else "1"
                add_field_runs(p, FIELD_PLACEHOLDERS[val], cached, fmt)
        paragraphs.append(p)

    if border_line and paragraphs:
        if kind == "header":
            _set_paragraph_border(paragraphs[-1], "bottom")
        else:
            _set_paragraph_border(paragraphs[0], "top")


def describe_hdrftr(section, kind: str, page_type: str) -> Dict:
    hf = get_hdrftr(section, kind, page_type)
    linked = hf.is_linked_to_previous
    info = {"linked_to_previous": linked}
    if not linked:
        info["text"] = text_with_fields(hf._element)
    return info
