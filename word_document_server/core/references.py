"""
Text-range, hyperlink, comment and table-of-contents helpers (OOXML level).
"""
import copy
from typing import List, Optional, Tuple

from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, RGBColor
from docx.text.run import Run

from word_document_server.core.layout import (
    UPDATE_FIELDS_SUCCESSORS, ensure_settings_flag,
)

# --------------------------------------------------------------------------- text ranges
#
# Runs are split at the XML element level (w:t text is cut, every other child - page
# and column breaks, non-breaking hyphens, drawings, footnote references - is moved
# intact), so nothing is lost or rewritten. Never round-trip through Run.text: it maps
# page breaks to "" and w:noBreakHyphen to "-".

_RANGE_MARKUP = {
    qn("w:bookmarkStart"), qn("w:bookmarkEnd"), qn("w:proofErr"), qn("w:permStart"),
    qn("w:permEnd"), qn("w:commentRangeStart"), qn("w:commentRangeEnd"),
}
_FIELD_PARTS = {qn("w:fldChar"), qn("w:instrText"), qn("w:delInstrText")}


def _child_text(c) -> str:
    """Visible text of one w:r child, consistent with python-docx Paragraph.text."""
    tag = c.tag
    if tag == qn("w:t"):
        return c.text or ""
    if tag == qn("w:tab"):
        return "\t"
    if tag == qn("w:br"):
        return "\n" if c.get(qn("w:type")) in (None, "textWrapping") else ""
    if tag == qn("w:cr"):
        return "\n"
    if tag == qn("w:noBreakHyphen"):
        return "-"
    return ""


def _run_text(r) -> str:
    return "".join(_child_text(c) for c in r if c.tag != qn("w:rPr"))


def _visible_text(el) -> str:
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def _segments(paragraph) -> List[Tuple[object, int, int, bool]]:
    """(element, start, end, plain) for every child of w:p except w:pPr.

    *plain* is True for a run that is ordinary text outside any field, i.e. it may be
    split and moved into a hyperlink.
    """
    segs = []
    pos = 0
    depth = 0  # complex-field nesting level
    for child in paragraph._p:
        if child.tag == qn("w:pPr"):
            continue
        if child.tag == qn("w:r"):
            has_field = any(c.tag in _FIELD_PARTS for c in child)
            plain = depth == 0 and not has_field
            for fc in child.iter(qn("w:fldChar")):
                t = fc.get(qn("w:fldCharType"))
                if t == "begin":
                    depth += 1
                elif t == "end" and depth:
                    depth -= 1
            text = _run_text(child)
        else:
            plain = False
            text = _visible_text(child)
        segs.append((child, pos, pos + len(text), plain))
        pos += len(text)
    return segs


def paragraph_plain_text(paragraph) -> str:
    return "".join(_run_text(el) if el.tag == qn("w:r") else _visible_text(el)
                   for el, _, _, _ in _segments(paragraph))


def _split_run(r, k: int, zero_len_left: bool) -> None:
    """Split w:r *r* so that its first *k* characters stay in *r*; the rest move to a new run."""
    content = [c for c in r if c.tag != qn("w:rPr")]
    pos = 0
    right = []
    for c in content:
        n = len(_child_text(c))
        if right:
            right.append(c)
        elif c.tag == qn("w:t") and pos < k < pos + n:
            cut = k - pos
            tail = copy.deepcopy(c)
            c.text, tail.text = (c.text or "")[:cut], (c.text or "")[cut:]
            for t in (c, tail):
                t.set(qn("xml:space"), "preserve")
            right.append(tail)
        elif pos + n > k or (n == 0 and pos == k and not zero_len_left):
            right.append(c)
        pos += n
    new_r = copy.deepcopy(r)
    for c in list(new_r):
        if c.tag != qn("w:rPr"):
            new_r.remove(c)
    for c in right:
        if c.getparent() is r:
            r.remove(c)
        new_r.append(c)
    r.addnext(new_r)


def _split_at(paragraph, offset: int, zero_len_left: bool) -> None:
    for el, start, end, plain in _segments(paragraph):
        if start < offset < end:
            if not plain:
                raise ValueError("The text range cuts through a field, hyperlink or other "
                                 "special element; choose a different target_text.")
            _split_run(el, offset - start, zero_len_left)
            return


def isolate_text(paragraph, target_text: str, occurrence: int = 1) -> List[object]:
    """Split runs so *target_text* (n-th occurrence) starts and ends on run boundaries.

    Returns the contiguous paragraph children from the first to the last run of the
    range (inclusive), including any zero-length elements in between (drawings,
    bookmarks, ...), so callers never reorder content.
    """
    if not target_text:
        raise ValueError("target_text must not be empty")
    text = paragraph_plain_text(paragraph)
    start = -1
    for _ in range(max(1, int(occurrence))):
        start = text.find(target_text, start + 1)
        if start < 0:
            raise ValueError(f"'{target_text}' (occurrence {occurrence}) not found in paragraph")
    end = start + len(target_text)
    _split_at(paragraph, start, zero_len_left=True)   # markers at the start stay outside
    _split_at(paragraph, end, zero_len_left=False)    # markers at the end stay outside
    segs = _segments(paragraph)
    covered = [i for i, (el, s, e, _) in enumerate(segs) if s >= start and e <= end and e > s]
    first, last = covered[0], covered[-1]
    return [el for el, _, _, _ in segs[first:last + 1]]


def runs_of(paragraph, elements) -> List[Run]:
    return [Run(el, paragraph) for el in elements if el.tag == qn("w:r")]


def check_linkable(paragraph, elements) -> None:
    """Raise if *elements* cannot be moved into a w:hyperlink without breaking structure."""
    plain = {id(el): ok for el, _, _, ok in _segments(paragraph)}
    for el in elements:
        if el.tag == qn("w:r"):
            if not plain.get(id(el), False):
                raise ValueError("The text range contains a field or other special element; "
                                 "choose a different target_text.")
        elif el.tag not in _RANGE_MARKUP:
            raise ValueError("The text range contains a hyperlink, content control or other "
                             "special element; choose a different target_text.")


# --------------------------------------------------------------------------- hyperlinks

def ensure_hyperlink_style(doc):
    names = [s.name for s in doc.styles]
    if "Hyperlink" in names:
        return doc.styles["Hyperlink"]
    style = doc.styles.add_style("Hyperlink", WD_STYLE_TYPE.CHARACTER)
    style.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
    style.font.underline = True
    style.priority = 99
    style.unhide_when_used = True
    return style


def wrap_in_hyperlink(doc, paragraph, elements, url: str,
                      color: Optional[str] = None, underline: Optional[bool] = None):
    """Move the contiguous *elements* (in order) into a new external w:hyperlink."""
    if not any(el.tag == qn("w:r") for el in elements):
        raise ValueError("No text to turn into a hyperlink")
    check_linkable(paragraph, elements)
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), r_id)
    link.set(qn("w:history"), "1")
    elements[0].addprevious(link)
    style = ensure_hyperlink_style(doc)
    for el in elements:
        link.append(el)
    for run in runs_of(paragraph, elements):
        run.style = style
        if color:
            run.font.color.rgb = RGBColor.from_string(color.lstrip("#").upper())
        if underline is not None:
            run.font.underline = bool(underline)
    return link


def paragraph_comment_anchor(paragraph) -> List[Run]:
    """First and last run spanning the whole paragraph, including hyperlinks etc.

    If the paragraph starts or ends with a non-run element (e.g. a hyperlink), an empty
    run is inserted just outside it so the comment range covers the full content.
    """
    content = [c for c in paragraph._p if c.tag != qn("w:pPr")]
    if not content:
        return [paragraph.add_run("")]
    first, last = content[0], content[-1]
    if first.tag != qn("w:r"):
        new = OxmlElement("w:r")
        first.addprevious(new)
        first = new
    if last.tag != qn("w:r"):
        new = OxmlElement("w:r")
        last.addnext(new)
        last = new
    return [Run(first, paragraph), Run(last, paragraph)]


# --------------------------------------------------------------------------- comments

def add_comment_to_runs(doc, runs: List[Run], text: str, author: str, initials: str):
    lines = (text or "").split("\n")
    comment = doc.add_comment(runs, text=lines[0], author=author or "", initials=initials or "")
    for line in lines[1:]:
        comment.add_paragraph(line)
    return comment


# --------------------------------------------------------------------------- TOC

def _heading_level(paragraph) -> Optional[int]:
    name = paragraph.style.name if paragraph.style is not None else ""
    if name.lower().startswith("heading "):
        try:
            return int(name.split(" ")[1])
        except (IndexError, ValueError):
            pass
    pPr = paragraph._p.pPr
    if pPr is not None:
        lvl = pPr.find(qn("w:outlineLvl"))
        if lvl is not None:
            v = int(lvl.get(qn("w:val")))
            if v < 9:
                return v + 1
    return None


def collect_headings(doc, max_level: int) -> List[Tuple[int, str]]:
    out = []
    for p in doc.paragraphs:
        lvl = _heading_level(p)
        if lvl is not None and lvl <= max_level and p.text.strip():
            out.append((lvl, p.text.strip()))
    return out


def ensure_toc_style(doc, level: int):
    """Return the built-in 'toc N' paragraph style, creating it if the document lacks it.

    Word names these styles "toc 1".."toc 9" (python-docx has no alias for them) and uses
    them when it rebuilds the TOC; other tools recognise TOC paragraphs by this name.
    """
    for style in doc.styles:
        if style.type == WD_STYLE_TYPE.PARAGRAPH and style.name.lower() == f"toc {level}":
            return style
    style = doc.styles.add_style(f"toc {level}", WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = doc.styles["Normal"]
    style.next_paragraph_style = doc.styles["Normal"]
    style.paragraph_format.left_indent = Cm(0.74 * (level - 1))
    style.paragraph_format.space_after = Cm(0.18)
    style.priority = 39
    style.unhide_when_used = True
    return style


def insert_toc(doc, insert_at_paragraph_index: int, title: Optional[str], max_level: int,
               page_break_after: bool, update_on_open: bool) -> int:
    """Insert a real Word TOC field. Returns the number of headings pre-filled."""
    max_level = max(1, min(int(max_level), 9))
    headings = collect_headings(doc, max_level)
    paragraphs = doc.paragraphs
    anchor = None
    idx = insert_at_paragraph_index
    if idx is not None and idx < 0:
        idx += len(paragraphs) + 1  # -1 => end of document
    if idx is not None and 0 <= idx < len(paragraphs):
        anchor = paragraphs[idx]._p
    elif idx is not None and idx != len(paragraphs):
        raise IndexError(f"Invalid insert_at_paragraph_index {insert_at_paragraph_index}. "
                         f"Document has {len(paragraphs)} paragraphs.")

    style_names = {s.name for s in doc.styles}
    new_paras = []

    if title:
        tp = doc.add_paragraph(title)
        if "TOC Heading" in style_names:
            tp.style = doc.styles["TOC Heading"]
        else:
            tp.runs[0].bold = True
        new_paras.append(tp)

    instr = f'TOC \\o "1-{max_level}" \\h \\z \\u'
    entries = headings or [(1, "Right-click and choose 'Update Field' to build the table of contents.")]
    for i, (lvl, text) in enumerate(entries):
        p = doc.add_paragraph()
        p.style = ensure_toc_style(doc, lvl)
        if i == 0:
            begin = OxmlElement("w:fldChar")
            begin.set(qn("w:fldCharType"), "begin")
            begin.set(qn("w:dirty"), "true")
            p.add_run()._r.append(begin)
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = f" {instr} "
            p.add_run()._r.append(it)
            sep = OxmlElement("w:fldChar")
            sep.set(qn("w:fldCharType"), "separate")
            p.add_run()._r.append(sep)
        p.add_run(text)
        if i == len(entries) - 1:
            end = OxmlElement("w:fldChar")
            end.set(qn("w:fldCharType"), "end")
            p.add_run()._r.append(end)
        new_paras.append(p)

    if page_break_after:
        from docx.enum.text import WD_BREAK
        bp = doc.add_paragraph()
        bp.add_run().add_break(WD_BREAK.PAGE)
        new_paras.append(bp)

    if anchor is not None:
        for p in new_paras:
            anchor.addprevious(p._p)

    if update_on_open:
        ensure_settings_flag(doc, "w:updateFields", UPDATE_FIELDS_SUCCESSORS)
    return len(headings)
