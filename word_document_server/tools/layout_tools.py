"""
Page setup, section and header/footer tools for Word Document Server.
"""
import json
import os
from typing import Optional

from docx import Document
from docx.enum.section import WD_ORIENTATION

from word_document_server.core.layout import (
    PAGE_NUMBER_FORMATS, PAGE_TYPES, PAPER_SIZES_MM, SECTION_START_TYPES, describe_hdrftr,
    continue_page_numbering, describe_section, get_hdrftr, insert_section_break_after,
    normalize_unit,
    resolve_section_indices, set_columns, set_page_number_settings, to_length,
    write_hdrftr_content,
)
from docx.shared import Mm
from word_document_server.utils.file_utils import check_file_writeable, ensure_docx_extension


def _open(filename: str, write: bool):
    """Return (doc, filename, error_message)."""
    filename = ensure_docx_extension(filename)
    if not os.path.exists(filename):
        return None, filename, f"Document {filename} does not exist"
    if write:
        ok, err = check_file_writeable(filename)
        if not ok:
            return None, filename, f"Cannot modify document: {err}. Consider creating a copy first."
    try:
        return Document(filename), filename, None
    except Exception as e:
        return None, filename, f"Failed to open document {filename}: {e}"


# --------------------------------------------------------------------------- page setup

async def get_page_setup(filename: str, unit: str = "cm") -> str:
    """Return page setup of every section as JSON."""
    doc, filename, err = _open(filename, write=False)
    if err:
        return err
    try:
        unit = normalize_unit(unit)
        data = {
            "sections": [describe_section(doc, i, unit) for i in range(len(doc.sections))],
            "odd_even_pages_different": bool(doc.settings.odd_and_even_pages_header_footer),
        }
        return json.dumps(data, ensure_ascii=False, indent=2)
    except Exception as e:
        return f"Failed to read page setup: {e}"


async def set_page_setup(filename: str, section_index: Optional[int] = None,
                         paper_size: Optional[str] = None, orientation: Optional[str] = None,
                         page_width: Optional[float] = None, page_height: Optional[float] = None,
                         margin_top: Optional[float] = None, margin_bottom: Optional[float] = None,
                         margin_left: Optional[float] = None, margin_right: Optional[float] = None,
                         gutter: Optional[float] = None, header_distance: Optional[float] = None,
                         footer_distance: Optional[float] = None, columns: Optional[int] = None,
                         column_spacing: Optional[float] = None, unit: str = "cm",
                         different_first_page: Optional[bool] = None,
                         odd_even_pages_different: Optional[bool] = None,
                         page_number_start: Optional[int] = None,
                         page_number_format: Optional[str] = None) -> str:
    doc, filename, err = _open(filename, write=True)
    if err:
        return err
    try:
        unit = normalize_unit(unit)
        indices = resolve_section_indices(doc, section_index)
    except (ValueError, IndexError) as e:
        return str(e)

    # ---- validate inputs
    paper_key = None
    if paper_size:
        paper_key = paper_size.strip().upper().replace(" ", "")
        if paper_key not in PAPER_SIZES_MM:
            return f"Unknown paper_size '{paper_size}'. Supported: {', '.join(PAPER_SIZES_MM)}"
    if orientation:
        orientation = orientation.strip().lower()
        if orientation not in ("portrait", "landscape"):
            return "orientation must be 'portrait' or 'landscape'"
    if columns is not None and not 1 <= int(columns) <= 12:
        return "columns must be between 1 and 12"
    if page_number_format and page_number_format not in PAGE_NUMBER_FORMATS:
        return (f"Unknown page_number_format '{page_number_format}'. Supported: "
                f"{', '.join(sorted(PAGE_NUMBER_FORMATS))}")
    if page_number_start is not None and int(page_number_start) < 0:
        return "page_number_start must be >= 0"
    for name, val in (("page_width", page_width), ("page_height", page_height)):
        if val is not None and float(val) <= 0:
            return f"{name} must be positive"
    for name, val in (("margin_top", margin_top), ("margin_bottom", margin_bottom),
                      ("margin_left", margin_left), ("margin_right", margin_right),
                      ("gutter", gutter), ("header_distance", header_distance),
                      ("footer_distance", footer_distance), ("column_spacing", column_spacing)):
        if val is not None and float(val) < 0:
            return f"{name} must not be negative"

    L = lambda v: to_length(v, unit) if v is not None else None  # noqa: E731

    try:
        for i in indices:
            s = doc.sections[i]
            # ---- size & orientation
            w, h = s.page_width, s.page_height
            if paper_key:
                pw, ph = PAPER_SIZES_MM[paper_key]
                w, h = Mm(pw), Mm(ph)
                current_landscape = (s.page_width or 0) > (s.page_height or 0)
                target = orientation or ("landscape" if current_landscape else "portrait")
            else:
                target = orientation
            if page_width is not None:
                w = L(page_width)
            if page_height is not None:
                h = L(page_height)
            if target and w is not None and h is not None:
                if (target == "landscape") != (int(w) > int(h)):
                    w, h = h, w
            if w is not None:
                s.page_width = w
            if h is not None:
                s.page_height = h
            if target:
                s.orientation = WD_ORIENTATION.LANDSCAPE if target == "landscape" else WD_ORIENTATION.PORTRAIT
            elif page_width is not None or page_height is not None:
                s.orientation = (WD_ORIENTATION.LANDSCAPE if int(s.page_width) > int(s.page_height)
                                 else WD_ORIENTATION.PORTRAIT)

            # ---- margins
            if margin_top is not None:
                s.top_margin = L(margin_top)
            if margin_bottom is not None:
                s.bottom_margin = L(margin_bottom)
            if margin_left is not None:
                s.left_margin = L(margin_left)
            if margin_right is not None:
                s.right_margin = L(margin_right)
            if gutter is not None:
                s.gutter = L(gutter)
            if header_distance is not None:
                s.header_distance = L(header_distance)
            if footer_distance is not None:
                s.footer_distance = L(footer_distance)

            if s.page_width is not None and s.left_margin is not None and s.right_margin is not None:
                if int(s.left_margin) + int(s.right_margin) + int(s.gutter or 0) >= int(s.page_width):
                    return f"Section {i}: left + right margins (+ gutter) leave no room for text; nothing saved."
            if s.page_height is not None and s.top_margin is not None and s.bottom_margin is not None:
                if int(s.top_margin) + int(s.bottom_margin) >= int(s.page_height):
                    return f"Section {i}: top + bottom margins leave no room for text; nothing saved."

            # ---- columns
            if columns is not None or column_spacing is not None:
                twips = int(int(L(column_spacing)) / 635) if column_spacing is not None else None
                set_columns(s, columns, twips)

            # ---- header/footer flags & numbering
            if different_first_page is not None:
                s.different_first_page_header_footer = bool(different_first_page)
            # Without section_index a restart applies to the document start (section 0)
            # only; later sections keep counting. The number format applies everywhere.
            start_here = page_number_start if (section_index is not None or i == 0) else None
            if start_here is not None or page_number_format:
                set_page_number_settings(s, start_here, page_number_format)

        if odd_even_pages_different is not None:
            doc.settings.odd_and_even_pages_header_footer = bool(odd_even_pages_different)

        doc.save(filename)
        summary = [describe_section(doc, i, unit) for i in indices]
        return f"Page setup updated for section(s) {indices} in {filename}:\n" + json.dumps(
            summary, ensure_ascii=False, indent=2)
    except Exception as e:
        return f"Failed to set page setup: {e}"


async def add_section_break(filename: str, start_type: str = "new_page",
                            paragraph_index: Optional[int] = None,
                            orientation: Optional[str] = None) -> str:
    doc, filename, err = _open(filename, write=True)
    if err:
        return err
    key = (start_type or "new_page").strip().lower()
    if key not in SECTION_START_TYPES:
        return f"Unknown start_type '{start_type}'. Supported: {', '.join(SECTION_START_TYPES)}"
    if orientation:
        orientation = orientation.strip().lower()
        if orientation not in ("portrait", "landscape"):
            return "orientation must be 'portrait' or 'landscape'"
    try:
        if paragraph_index is None:
            new_section = doc.add_section(SECTION_START_TYPES[key])
            continue_page_numbering(new_section._sectPr)
            new_index = len(doc.sections) - 1
        else:
            insert_section_break_after(doc, int(paragraph_index), SECTION_START_TYPES[key])
            # the new section is the one containing paragraph_index + 1
            new_index = sum(
                1 for p in doc.paragraphs[: int(paragraph_index) + 1]
                if p._p.pPr is not None and p._p.pPr.sectPr is not None)
            new_section = doc.sections[new_index]
        if orientation:
            landscape = orientation == "landscape"
            w, h = new_section.page_width, new_section.page_height
            if w is not None and h is not None and (int(w) > int(h)) != landscape:
                new_section.page_width, new_section.page_height = h, w
            new_section.orientation = WD_ORIENTATION.LANDSCAPE if landscape else WD_ORIENTATION.PORTRAIT
        doc.save(filename)
        where = "at the end of the document" if paragraph_index is None else f"after paragraph {paragraph_index}"
        extra = f", orientation {orientation}" if orientation else ""
        return (f"Section break ({key}{extra}) added {where} in {filename}. New section index: "
                f"{new_index}; document now has {len(doc.sections)} sections. Content added with "
                f"add_paragraph etc. goes into the last section.")
    except (ValueError, IndexError) as e:
        return str(e)
    except Exception as e:
        return f"Failed to add section break: {e}"


# --------------------------------------------------------------------------- headers & footers

async def get_headers_footers(filename: str) -> str:
    doc, filename, err = _open(filename, write=False)
    if err:
        return err
    try:
        odd_even = bool(doc.settings.odd_and_even_pages_header_footer)
        sections = []
        for i, s in enumerate(doc.sections):
            entry = {"section_index": i, "different_first_page": bool(s.different_first_page_header_footer)}
            for kind in ("header", "footer"):
                for page_type in PAGE_TYPES:
                    if page_type == "first" and not s.different_first_page_header_footer:
                        continue
                    if page_type == "even" and not odd_even:
                        continue
                    entry[f"{kind}_{page_type}"] = describe_hdrftr(s, kind, page_type)
            sections.append(entry)
        return json.dumps({"odd_even_pages_different": odd_even, "sections": sections,
                           "note": "linked_to_previous=true means the section reuses the previous "
                                   "section's header/footer (for section 0: none defined). "
                                   "Fields are shown as {PAGE}, {NUMPAGES}, ..."},
                          ensure_ascii=False, indent=2)
    except Exception as e:
        return f"Failed to read headers/footers: {e}"


async def set_header_footer(filename: str, kind: str, text: str, section_index: Optional[int] = None,
                            page_type: str = "default", alignment: str = "center",
                            font_name: Optional[str] = None, font_size: Optional[float] = None,
                            bold: Optional[bool] = None, italic: Optional[bool] = None,
                            color: Optional[str] = None, border_line: bool = False) -> str:
    doc, filename, err = _open(filename, write=True)
    if err:
        return err
    page_type = (page_type or "default").strip().lower()
    if page_type in ("odd", "primary"):
        page_type = "default"
    if page_type not in PAGE_TYPES:
        return f"page_type must be one of: default, first, even"
    try:
        n = len(doc.sections)
        if section_index is None:
            targets = [0]
            if page_type != "first":
                # whole document: later sections link to section 0
                for i in range(1, n):
                    get_hdrftr(doc.sections[i], kind, page_type).is_linked_to_previous = True
        else:
            targets = resolve_section_indices(doc, section_index)

        notes = []
        for i in targets:
            s = doc.sections[i]
            if page_type == "first" and not s.different_first_page_header_footer:
                s.different_first_page_header_footer = True
                notes.append(f"enabled 'different first page' for section {i}")
            if page_type == "even" and not doc.settings.odd_and_even_pages_header_footer:
                doc.settings.odd_and_even_pages_header_footer = True
                notes.append("enabled 'different odd & even pages' for the document (default "
                             "header/footer now applies to odd pages; set the even one for both kinds)")
            hf = get_hdrftr(s, kind, page_type)
            hf.is_linked_to_previous = False
            write_hdrftr_content(doc, s, hf, kind, text, alignment, font_name, font_size, bold,
                                 italic, color, border_line)
        doc.save(filename)
        scope = "all sections" if section_index is None and page_type != "first" else f"section {targets[0]}"
        msg = f"{kind.capitalize()} ({page_type}) set for {scope} in {filename}"
        if not text:
            msg = f"{kind.capitalize()} ({page_type}) cleared for {scope} in {filename}"
        if notes:
            msg += "; " + "; ".join(notes)
        return msg
    except (ValueError, IndexError) as e:
        return str(e)
    except Exception as e:
        return f"Failed to set {kind}: {e}"


async def add_page_numbers(filename: str, template: str = "{PAGE}", location: str = "footer",
                           alignment: str = "center", section_index: Optional[int] = None,
                           start_at: Optional[int] = None, number_format: Optional[str] = None,
                           font_name: Optional[str] = None, font_size: Optional[float] = None) -> str:
    location = (location or "footer").strip().lower()
    if location not in ("header", "footer"):
        return "location must be 'header' or 'footer'"
    if "{PAGE}" not in template:
        return "template must contain {PAGE}, e.g. '{PAGE}' or '第 {PAGE} 页 共 {NUMPAGES} 页'"
    if number_format and number_format not in PAGE_NUMBER_FORMATS:
        return (f"Unknown number_format '{number_format}'. Supported: "
                f"{', '.join(sorted(PAGE_NUMBER_FORMATS))}")
    msg = await set_header_footer(filename, location, template, section_index, "default",
                                  alignment, font_name, font_size)
    if not msg.startswith(location.capitalize()):
        return msg
    doc, filename, err = _open(filename, write=False)
    if err:
        return err
    if doc.settings.odd_and_even_pages_header_footer:
        # 'default' only covers odd pages when odd/even pages differ
        even_msg = await set_header_footer(filename, location, template, section_index, "even",
                                           alignment, font_name, font_size)
        if not even_msg.startswith(location.capitalize()):
            return even_msg
        msg += "; also set on even pages (odd/even pages differ)"
    targets = range(len(doc.sections)) if section_index is None else resolve_section_indices(doc, section_index)
    first_page = [i for i in targets if doc.sections[i].different_first_page_header_footer]
    if first_page:
        msg += (f"; NOTE: section(s) {first_page} use a different first page, whose {location} "
                f"was left unchanged (e.g. a cover). Use set_{location}(page_type='first') to number it too")
    if start_at is not None or number_format:
        doc, filename, err = _open(filename, write=True)
        if err:
            return err
        if section_index is None:
            start_targets = [0]
            fmt_targets = list(range(len(doc.sections)))
        else:
            start_targets = fmt_targets = resolve_section_indices(doc, section_index)
        for i in fmt_targets:
            set_page_number_settings(doc.sections[i], start_at if i in start_targets else None,
                                     number_format)
        doc.save(filename)
        if start_at is not None:
            msg += f"; numbering starts at {start_at}"
        if number_format:
            msg += f"; number format {number_format}"
    return "Page numbers added: " + msg
