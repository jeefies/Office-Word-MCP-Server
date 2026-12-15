"""
Hyperlink, comment, table-of-contents and field-update tools for Word Document Server.
"""
import asyncio
import os
from typing import Optional

from word_document_server.core.references import (
    add_comment_to_runs, insert_toc, isolate_text, paragraph_comment_anchor, runs_of,
    wrap_in_hyperlink,
)
from word_document_server.core.word_com import update_fields
from word_document_server.tools.layout_tools import _open


def _get_paragraph(doc, paragraph_index: int):
    paragraphs = doc.paragraphs
    idx = int(paragraph_index)
    if not 0 <= idx < len(paragraphs):
        raise IndexError(f"Invalid paragraph_index {paragraph_index}. Document has "
                         f"{len(paragraphs)} paragraphs (0-{len(paragraphs) - 1}).")
    return paragraphs[idx]


async def add_hyperlink(filename: str, url: str, text: Optional[str] = None,
                        paragraph_index: Optional[int] = None, target_text: Optional[str] = None,
                        occurrence: int = 1, color: Optional[str] = None,
                        underline: Optional[bool] = None) -> str:
    if not url or ":" not in url:
        return "url must be an absolute link such as https://example.com or mailto:someone@example.com"
    doc, filename, err = _open(filename, write=True)
    if err:
        return err
    try:
        if target_text:
            if paragraph_index is None:
                return "paragraph_index is required when target_text is given"
            p = _get_paragraph(doc, paragraph_index)
            elements = isolate_text(p, target_text, occurrence)
            where = f"'{target_text}' in paragraph {paragraph_index}"
        else:
            if not text:
                return "Provide text (new link text) or target_text (existing text to link)"
            if paragraph_index is None:
                p = doc.add_paragraph()
                where = f"new paragraph {len(doc.paragraphs) - 1}"
            else:
                p = _get_paragraph(doc, paragraph_index)
                where = f"end of paragraph {paragraph_index}"
            elements = [p.add_run(text)._r]
        wrap_in_hyperlink(doc, p, elements, url, color, underline)
        doc.save(filename)
        return f"Hyperlink to {url} added at {where} in {filename}"
    except (ValueError, IndexError) as e:
        return str(e)
    except Exception as e:
        return f"Failed to add hyperlink: {e}"


async def add_comment(filename: str, paragraph_index: int, comment_text: str,
                      target_text: Optional[str] = None, occurrence: int = 1,
                      author: str = "AI Assistant", initials: str = "AI") -> str:
    if not comment_text:
        return "comment_text must not be empty"
    doc, filename, err = _open(filename, write=True)
    if err:
        return err
    try:
        p = _get_paragraph(doc, paragraph_index)
        if target_text:
            runs = runs_of(p, isolate_text(p, target_text, occurrence))
        else:
            runs = paragraph_comment_anchor(p)
        comment = add_comment_to_runs(doc, runs, comment_text, author, initials)
        doc.save(filename)
        anchor = f"'{target_text}'" if target_text else "the whole paragraph"
        return (f"Comment {comment.comment_id} by '{author}' added on {anchor} "
                f"(paragraph {paragraph_index}) in {filename}")
    except (ValueError, IndexError) as e:
        return str(e)
    except Exception as e:
        return f"Failed to add comment: {e}"


async def add_table_of_contents(filename: str, title: Optional[str] = "Table of Contents",
                                max_level: int = 3, insert_at_paragraph_index: int = 0,
                                page_break_after: bool = True, update_on_open: bool = True) -> str:
    doc, filename, err = _open(filename, write=True)
    if err:
        return err
    try:
        n = insert_toc(doc, insert_at_paragraph_index, title, max_level, page_break_after, update_on_open)
        doc.save(filename)
        msg = (f"Table of contents (levels 1-{max(1, min(int(max_level), 9))}) inserted in {filename}; "
               f"{n} heading(s) pre-filled without page numbers.")
        if n == 0:
            msg += " No headings found yet: the TOC will fill in once headings exist and fields are updated."
        msg += (" Call update_document_fields (needs Microsoft Word) to compute page numbers"
                + ("; otherwise Word offers to update fields when the file is opened." if update_on_open else "."))
        return msg
    except (ValueError, IndexError) as e:
        return str(e)
    except Exception as e:
        return f"Failed to add table of contents: {e}"


async def update_document_fields(filename: str, timeout_seconds: int = 180) -> str:
    doc, filename, err = _open(filename, write=True)
    if err:
        return err
    del doc
    ok, msg = await asyncio.to_thread(update_fields, os.path.abspath(filename), timeout_seconds)
    if not ok:
        return msg
    return f"Fields updated in {filename}: {msg}"
