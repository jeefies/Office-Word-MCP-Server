"""
Main entry point for the Word Document MCP Server.
Acts as the central controller for the MCP server that handles Word document operations.
Supports multiple transports: stdio, sse, and streamable-http using standalone FastMCP.
"""

import os
import sys
from dotenv import load_dotenv

# Load environment variables from .env file
print("Loading configuration from .env file...", file=sys.stderr)
load_dotenv()
# Set required environment variable for FastMCP 2.8.1+
os.environ.setdefault('FASTMCP_LOG_LEVEL', 'INFO')
from fastmcp import FastMCP
from mcp.types import ToolAnnotations
from word_document_server.tools import (
    document_tools,
    content_tools,
    format_tools,
    protection_tools,
    footnote_tools,
    extended_document_tools,
    comment_tools,
    layout_tools,
    reference_tools,
)
from word_document_server.tools.content_tools import replace_paragraph_block_below_header_tool
from word_document_server.tools.content_tools import replace_block_between_manual_anchors_tool

def get_transport_config():
    """
    Get transport configuration from environment variables.
    
    Returns:
        dict: Transport configuration with type, host, port, and other settings
    """
    # Default configuration
    config = {
        'transport': 'stdio',  # Default to stdio for backward compatibility
        'host': '0.0.0.0',
        'port': 8000,
        'path': '/mcp',
        'sse_path': '/sse'
    }
    
    # Override with environment variables if provided
    transport = os.getenv('MCP_TRANSPORT', 'stdio').lower()
    print(f"Transport: {transport}", file=sys.stderr)
    # Validate transport type
    valid_transports = ['stdio', 'streamable-http', 'sse']
    if transport not in valid_transports:
        print(f"Warning: Invalid transport '{transport}'. Falling back to 'stdio'.", file=sys.stderr)
        transport = 'stdio'
    
    config['transport'] = transport
    config['host'] = os.getenv('MCP_HOST', config['host'])
    # Use PORT from Render if available, otherwise fall back to MCP_PORT or default
    config['port'] = int(os.getenv('PORT', os.getenv('MCP_PORT', config['port'])))
    config['path'] = os.getenv('MCP_PATH', config['path'])
    config['sse_path'] = os.getenv('MCP_SSE_PATH', config['sse_path'])
    
    return config


def setup_logging(debug_mode):
    """
    Setup logging based on debug mode.
    
    Args:
        debug_mode (bool): Whether to enable debug logging
    """
    import logging
    
    if debug_mode:
        logging.basicConfig(
            level=logging.DEBUG,
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        )
        print("Debug logging enabled", file=sys.stderr)
    else:
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )


# Initialize FastMCP server
mcp = FastMCP("Word Document Server")


def register_tools():
    """Register all tools with the MCP server using FastMCP decorators."""
    
    # Document tools (create, copy, info, etc.)
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Create Word Document",
            destructiveHint=True,
        ),
    )
    def create_document(filename: str, title: str = None, author: str = None):
        """Create a new Word document with optional metadata."""
        return document_tools.create_document(filename, title, author)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Copy Word Document",
            destructiveHint=True,
        ),
    )
    def copy_document(source_filename: str, destination_filename: str = None):
        """Create a copy of a Word document."""
        return document_tools.copy_document(source_filename, destination_filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Document Info",
            readOnlyHint=True,
        ),
    )
    def get_document_info(filename: str):
        """Get information about a Word document."""
        return document_tools.get_document_info(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Document Text",
            readOnlyHint=True,
        ),
    )
    def get_document_text(filename: str):
        """Extract all text from a Word document."""
        return document_tools.get_document_text(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Document Outline",
            readOnlyHint=True,
        ),
    )
    def get_document_outline(filename: str):
        """Get the structure of a Word document."""
        return document_tools.get_document_outline(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="List Available Documents",
            readOnlyHint=True,
        ),
    )
    def list_available_documents(directory: str = "."):
        """List all .docx files in the specified directory."""
        return document_tools.list_available_documents(directory)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Document XML",
            readOnlyHint=True,
        ),
    )
    def get_document_xml(filename: str):
        """Get the raw XML structure of a Word document."""
        return document_tools.get_document_xml_tool(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Insert Header Near Text",
        ),
    )
    def insert_header_near_text(filename: str, target_text: str = None, header_title: str = None, position: str = 'after', header_style: str = 'Heading 1', target_paragraph_index: int = None):
        """Insert a header (with specified style) before or after the target paragraph. Specify by text or paragraph index. Args: filename (str), target_text (str, optional), header_title (str), position ('before' or 'after'), header_style (str, default 'Heading 1'), target_paragraph_index (int, optional)."""
        return content_tools.insert_header_near_text_tool(filename, target_text, header_title, position, header_style, target_paragraph_index)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Insert Line Near Text",
        ),
    )
    def insert_line_or_paragraph_near_text(filename: str, target_text: str = None, line_text: str = None, position: str = 'after', line_style: str = None, target_paragraph_index: int = None):
        """
        Insert a new line or paragraph (with specified or matched style) before or after the target paragraph. Specify by text or paragraph index. Args: filename (str), target_text (str, optional), line_text (str), position ('before' or 'after'), line_style (str, optional), target_paragraph_index (int, optional).
        """
        return content_tools.insert_line_or_paragraph_near_text_tool(filename, target_text, line_text, position, line_style, target_paragraph_index)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Insert List Near Text",
        ),
    )
    def insert_numbered_list_near_text(filename: str, target_text: str = None, list_items: list[str] = None, position: str = 'after', target_paragraph_index: int = None, bullet_type: str = 'bullet'):
        """Insert a bulleted or numbered list before or after the target paragraph. Specify by text or paragraph index. Args: filename (str), target_text (str, optional), list_items (list of str), position ('before' or 'after'), target_paragraph_index (int, optional), bullet_type ('bullet' for bullets or 'number' for numbered lists, default: 'bullet')."""
        return content_tools.insert_numbered_list_near_text_tool(filename, target_text, list_items, position, target_paragraph_index, bullet_type)
    # Content tools (paragraphs, headings, tables, etc.)
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Paragraph",
        ),
    )
    def add_paragraph(filename: str, text: str, style: str = None,
                      font_name: str = None, font_size: int = None,
                      bold: bool = None, italic: bool = None, color: str = None):
        """Add a paragraph to a Word document with optional formatting.

        Args:
            filename: Path to Word document
            text: Paragraph text content
            style: Optional paragraph style name
            font_name: Font family (e.g., 'Helvetica', 'Times New Roman')
            font_size: Font size in points (e.g., 14, 36)
            bold: Make text bold
            italic: Make text italic
            color: Text color as hex RGB (e.g., '000000')
        """
        return content_tools.add_paragraph(filename, text, style, font_name, font_size, bold, italic, color)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Heading",
        ),
    )
    def add_heading(filename: str, text: str, level: int = 1,
                    font_name: str = None, font_size: int = None,
                    bold: bool = None, italic: bool = None, border_bottom: bool = False):
        """Add a heading to a Word document with optional formatting.

        Args:
            filename: Path to Word document
            text: Heading text
            level: Heading level (1-9)
            font_name: Font family (e.g., 'Helvetica')
            font_size: Font size in points (e.g., 14)
            bold: Make heading bold
            italic: Make heading italic
            border_bottom: Add bottom border (for section headers)
        """
        return content_tools.add_heading(filename, text, level, font_name, font_size, bold, italic, border_bottom)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Picture",
        ),
    )
    def add_picture(filename: str, image_path: str, width: float = None):
        """Add an image to a Word document."""
        return content_tools.add_picture(filename, image_path, width)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Table",
        ),
    )
    def add_table(filename: str, rows: int, cols: int, data: list[list[str]] = None):
        """Add a table to a Word document."""
        return content_tools.add_table(filename, rows, cols, data)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Page Break",
        ),
    )
    def add_page_break(filename: str):
        """Add a page break to the document."""
        return content_tools.add_page_break(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Delete Paragraph",
            destructiveHint=True,
        ),
    )
    def delete_paragraph(filename: str, paragraph_index: int):
        """Delete a paragraph from a document."""
        return content_tools.delete_paragraph(filename, paragraph_index)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Search and Replace",
            destructiveHint=True,
        ),
    )
    def search_and_replace(filename: str, find_text: str, replace_text: str):
        """Search for text and replace all occurrences."""
        return content_tools.search_and_replace(filename, find_text, replace_text)
    
    # Format tools (styling, text formatting, etc.)
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Create Custom Style",
        ),
    )
    def create_custom_style(filename: str, style_name: str, bold: bool = None,
                          italic: bool = None, font_size: int = None,
                          font_name: str = None, color: str = None,
                          base_style: str = None):
        """Create a custom style in the document."""
        return format_tools.create_custom_style(
            filename, style_name, bold, italic, font_size, font_name, color, base_style
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Format Text",
        ),
    )
    def format_text(filename: str, paragraph_index: int, start_pos: int, end_pos: int,
                   bold: bool = None, italic: bool = None, underline: bool = None,
                   color: str = None, font_size: int = None, font_name: str = None):
        """Format a specific range of text within a paragraph."""
        return format_tools.format_text(
            filename, paragraph_index, start_pos, end_pos, bold, italic,
            underline, color, font_size, font_name
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Format Table",
        ),
    )
    def format_table(filename: str, table_index: int, has_header_row: bool = None,
                    border_style: str = None, shading: list[str] = None):
        """Format a table with borders, shading, and structure."""
        return format_tools.format_table(filename, table_index, has_header_row, border_style, shading)
    
    # New table cell shading tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Table Cell Shading",
        ),
    )
    def set_table_cell_shading(filename: str, table_index: int, row_index: int,
                              col_index: int, fill_color: str, pattern: str = "clear"):
        """Apply shading/filling to a specific table cell."""
        return format_tools.set_table_cell_shading(filename, table_index, row_index, col_index, fill_color, pattern)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Apply Alternating Row Colors",
        ),
    )
    def apply_table_alternating_rows(filename: str, table_index: int,
                                   color1: str = "FFFFFF", color2: str = "F2F2F2"):
        """Apply alternating row colors to a table for better readability."""
        return format_tools.apply_table_alternating_rows(filename, table_index, color1, color2)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Highlight Table Header",
        ),
    )
    def highlight_table_header(filename: str, table_index: int,
                             header_color: str = "4472C4", text_color: str = "FFFFFF"):
        """Apply special highlighting to table header row."""
        return format_tools.highlight_table_header(filename, table_index, header_color, text_color)
    
    # Cell merging tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Merge Table Cells",
        ),
    )
    def merge_table_cells(filename: str, table_index: int, start_row: int, start_col: int,
                        end_row: int, end_col: int):
        """Merge cells in a rectangular area of a table."""
        return format_tools.merge_table_cells(filename, table_index, start_row, start_col, end_row, end_col)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Merge Cells Horizontally",
        ),
    )
    def merge_table_cells_horizontal(filename: str, table_index: int, row_index: int,
                                   start_col: int, end_col: int):
        """Merge cells horizontally in a single row."""
        return format_tools.merge_table_cells_horizontal(filename, table_index, row_index, start_col, end_col)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Merge Cells Vertically",
        ),
    )
    def merge_table_cells_vertical(filename: str, table_index: int, col_index: int,
                                 start_row: int, end_row: int):
        """Merge cells vertically in a single column."""
        return format_tools.merge_table_cells_vertical(filename, table_index, col_index, start_row, end_row)
    
    # Cell alignment tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Cell Alignment",
        ),
    )
    def set_table_cell_alignment(filename: str, table_index: int, row_index: int, col_index: int,
                               horizontal: str = "left", vertical: str = "top"):
        """Set text alignment for a specific table cell."""
        return format_tools.set_table_cell_alignment(filename, table_index, row_index, col_index, horizontal, vertical)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Table Alignment",
        ),
    )
    def set_table_alignment_all(filename: str, table_index: int,
                              horizontal: str = "left", vertical: str = "top"):
        """Set text alignment for all cells in a table."""
        return format_tools.set_table_alignment_all(filename, table_index, horizontal, vertical)
    
    # Protection tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Protect Document",
        ),
    )
    def protect_document(filename: str, password: str):
        """Add password protection to a Word document."""
        return protection_tools.protect_document(filename, password)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Unprotect Document",
        ),
    )
    def unprotect_document(filename: str, password: str):
        """Remove password protection from a Word document."""
        return protection_tools.unprotect_document(filename, password)
    
    # Footnote tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote",
        ),
    )
    def add_footnote_to_document(filename: str, paragraph_index: int, footnote_text: str):
        """Add a footnote to a specific paragraph in a Word document."""
        return footnote_tools.add_footnote_to_document(filename, paragraph_index, footnote_text)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote After Text",
        ),
    )
    def add_footnote_after_text(filename: str, search_text: str, footnote_text: str,
                               output_filename: str = None):
        """Add a footnote after specific text with proper superscript formatting.
        This enhanced function ensures footnotes display correctly as superscript."""
        return footnote_tools.add_footnote_after_text(filename, search_text, footnote_text, output_filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote Before Text",
        ),
    )
    def add_footnote_before_text(filename: str, search_text: str, footnote_text: str,
                                output_filename: str = None):
        """Add a footnote before specific text with proper superscript formatting.
        This enhanced function ensures footnotes display correctly as superscript."""
        return footnote_tools.add_footnote_before_text(filename, search_text, footnote_text, output_filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote Enhanced",
        ),
    )
    def add_footnote_enhanced(filename: str, paragraph_index: int, footnote_text: str,
                             output_filename: str = None):
        """Enhanced footnote addition with guaranteed superscript formatting.
        Adds footnote at the end of a specific paragraph with proper style handling."""
        return footnote_tools.add_footnote_enhanced(filename, paragraph_index, footnote_text, output_filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Endnote",
        ),
    )
    def add_endnote_to_document(filename: str, paragraph_index: int, endnote_text: str):
        """Add an endnote to a specific paragraph in a Word document."""
        return footnote_tools.add_endnote_to_document(filename, paragraph_index, endnote_text)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Customize Footnote Style",
        ),
    )
    def customize_footnote_style(filename: str, numbering_format: str = "1, 2, 3",
                                start_number: int = 1, font_name: str = None,
                                font_size: int = None):
        """Customize footnote numbering and formatting in a Word document."""
        return footnote_tools.customize_footnote_style(
            filename, numbering_format, start_number, font_name, font_size
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Delete Footnote",
            destructiveHint=True,
        ),
    )
    def delete_footnote_from_document(filename: str, footnote_id: int = None,
                                     search_text: str = None, output_filename: str = None):
        """Delete a footnote from a Word document.
        Identify the footnote either by ID (1, 2, 3, etc.) or by searching for text near it."""
        return footnote_tools.delete_footnote_from_document(
            filename, footnote_id, search_text, output_filename
        )
    
    # Robust footnote tools - Production-ready with comprehensive validation
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote Robust",
        ),
    )
    def add_footnote_robust(filename: str, search_text: str = None,
                           paragraph_index: int = None, footnote_text: str = "",
                           validate_location: bool = True, auto_repair: bool = False):
        """Add footnote with robust validation and Word compliance.
        This is the production-ready version with comprehensive error handling."""
        return footnote_tools.add_footnote_robust_tool(
            filename, search_text, paragraph_index, footnote_text,
            validate_location, auto_repair
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Validate Footnotes",
            readOnlyHint=True,
        ),
    )
    def validate_document_footnotes(filename: str):
        """Validate all footnotes in document for coherence and compliance.
        Returns detailed report on ID conflicts, orphaned content, missing styles, etc."""
        return footnote_tools.validate_footnotes_tool(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Delete Footnote Robust",
            destructiveHint=True,
        ),
    )
    def delete_footnote_robust(filename: str, footnote_id: int = None,
                              search_text: str = None, clean_orphans: bool = True):
        """Delete footnote with comprehensive cleanup and orphan removal.
        Ensures complete removal from document.xml, footnotes.xml, and relationships."""
        return footnote_tools.delete_footnote_robust_tool(
            filename, footnote_id, search_text, clean_orphans
        )
    
    # Extended document tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Paragraph Text",
            readOnlyHint=True,
        ),
    )
    def get_paragraph_text_from_document(filename: str, paragraph_index: int):
        """Get text from a specific paragraph in a Word document."""
        return extended_document_tools.get_paragraph_text_from_document(filename, paragraph_index)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Find Text",
            readOnlyHint=True,
        ),
    )
    def find_text_in_document(filename: str, text_to_find: str, match_case: bool = True,
                             whole_word: bool = False):
        """Find occurrences of specific text in a Word document."""
        return extended_document_tools.find_text_in_document(
            filename, text_to_find, match_case, whole_word
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Convert to PDF",
            destructiveHint=True,
        ),
    )
    def convert_to_pdf(filename: str, output_filename: str = None):
        """Convert a Word document to PDF format."""
        return extended_document_tools.convert_to_pdf(filename, output_filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Replace Block Below Header",
        ),
    )
    def replace_paragraph_block_below_header(filename: str, header_text: str, new_paragraphs: list[str], detect_block_end_fn: str = None):
        """Reemplaza el bloque de párrafos debajo de un encabezado, evitando modificar TOC."""
        return replace_paragraph_block_below_header_tool(filename, header_text, new_paragraphs, detect_block_end_fn)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Replace Block Between Anchors",
        ),
    )
    def replace_block_between_manual_anchors(filename: str, start_anchor_text: str, new_paragraphs: list[str], end_anchor_text: str = None, match_fn: str = None, new_paragraph_style: str = None):
        """Replace all content between start_anchor_text and end_anchor_text (or next logical header if not provided)."""
        return replace_block_between_manual_anchors_tool(filename, start_anchor_text, new_paragraphs, end_anchor_text, match_fn, new_paragraph_style)

    # Comment tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get All Comments",
            readOnlyHint=True,
        ),
    )
    def get_all_comments(filename: str):
        """Extract all comments from a Word document."""
        return comment_tools.get_all_comments(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Comments by Author",
            readOnlyHint=True,
        ),
    )
    def get_comments_by_author(filename: str, author: str):
        """Extract comments from a specific author in a Word document."""
        return comment_tools.get_comments_by_author(filename, author)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Comments for Paragraph",
            readOnlyHint=True,
        ),
    )
    def get_comments_for_paragraph(filename: str, paragraph_index: int):
        """Extract comments for a specific paragraph in a Word document."""
        return comment_tools.get_comments_for_paragraph(filename, paragraph_index)
    # New table column width tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Column Width",
        ),
    )
    def set_table_column_width(filename: str, table_index: int, col_index: int,
                              width: float, width_type: str = "points"):
        """Set the width of a specific table column."""
        return format_tools.set_table_column_width(filename, table_index, col_index, width, width_type)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Column Widths",
        ),
    )
    def set_table_column_widths(filename: str, table_index: int, widths: list[float],
                               width_type: str = "points"):
        """Set the widths of multiple table columns."""
        return format_tools.set_table_column_widths(filename, table_index, widths, width_type)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Table Width",
        ),
    )
    def set_table_width(filename: str, table_index: int, width: float,
                       width_type: str = "points"):
        """Set the overall width of a table."""
        return format_tools.set_table_width(filename, table_index, width, width_type)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Auto-Fit Table Columns",
        ),
    )
    def auto_fit_table_columns(filename: str, table_index: int):
        """Set table columns to auto-fit based on content."""
        return format_tools.auto_fit_table_columns(filename, table_index)

    # New table cell text formatting and padding tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Format Cell Text",
        ),
    )
    def format_table_cell_text(filename: str, table_index: int, row_index: int, col_index: int,
                               text_content: str = None, bold: bool = None, italic: bool = None,
                               underline: bool = None, color: str = None, font_size: int = None,
                               font_name: str = None):
        """Format text within a specific table cell."""
        return format_tools.format_table_cell_text(filename, table_index, row_index, col_index,
                                                   text_content, bold, italic, underline, color, font_size, font_name)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Cell Padding",
        ),
    )
    def set_table_cell_padding(filename: str, table_index: int, row_index: int, col_index: int,
                               top: float = None, bottom: float = None, left: float = None,
                               right: float = None, unit: str = "points"):
        """Set padding/margins for a specific table cell."""
        return format_tools.set_table_cell_padding(filename, table_index, row_index, col_index,
                                                   top, bottom, left, right, unit)



    # ------------------------------------------------------------------
    # Page setup, sections, headers & footers
    # ------------------------------------------------------------------
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Page Setup",
            readOnlyHint=True,
        ),
    )
    def get_page_setup(filename: str, unit: str = "cm"):
        """Get page setup of every section as JSON: paper size, orientation, page width/height,
        margins, gutter, header/footer distance, columns, different-first-page flag,
        page-number start/format, and whether odd/even pages differ.

        Args:
            filename: Path to the Word document
            unit: Unit for lengths: 'cm' (default), 'mm', 'inch' or 'pt'
        """
        return layout_tools.get_page_setup(filename, unit)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Page Setup",
            idempotentHint=True,
        ),
    )
    def set_page_setup(filename: str, section_index: int = None, paper_size: str = None,
                       orientation: str = None, page_width: float = None, page_height: float = None,
                       margin_top: float = None, margin_bottom: float = None,
                       margin_left: float = None, margin_right: float = None,
                       gutter: float = None, header_distance: float = None,
                       footer_distance: float = None, columns: int = None,
                       column_spacing: float = None, unit: str = "cm",
                       different_first_page: bool = None, odd_even_pages_different: bool = None,
                       page_number_start: int = None, page_number_format: str = None):
        """Set page layout (Word: Layout > Page Setup). Only the parameters you pass are changed.

        Args:
            filename: Path to the Word document
            section_index: Section to change (0-based, -1 = last). Omit to change ALL sections.
            paper_size: A3, A4, A5, B4, B5, Letter, Legal or 16K (keeps current orientation unless orientation is given)
            orientation: 'portrait' or 'landscape' (width/height are swapped as needed)
            page_width: Custom page width in `unit`
            page_height: Custom page height in `unit`
            margin_top: Top margin in `unit`
            margin_bottom: Bottom margin in `unit`
            margin_left: Left margin in `unit`
            margin_right: Right margin in `unit`
            gutter: Binding gutter in `unit`
            header_distance: Distance from the top page edge to the header in `unit`
            footer_distance: Distance from the bottom page edge to the footer in `unit`
            columns: Number of text columns (1-12)
            column_spacing: Space between columns in `unit`
            unit: 'cm' (default), 'mm', 'inch' or 'pt'
            different_first_page: Use a separate header/footer on the first page of the section
            odd_even_pages_different: Use separate odd/even page headers/footers (whole document)
            page_number_start: Restart page numbering at this number for the section
            page_number_format: decimal, upperRoman, lowerRoman, upperLetter, lowerLetter,
                chineseCounting, chineseCountingThousand, ideographTraditional,
                decimalEnclosedCircle, decimalFullWidth or numberInDash
        """
        return layout_tools.set_page_setup(
            filename, section_index, paper_size, orientation, page_width, page_height,
            margin_top, margin_bottom, margin_left, margin_right, gutter, header_distance,
            footer_distance, columns, column_spacing, unit, different_first_page,
            odd_even_pages_different, page_number_start, page_number_format)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Section Break",
        ),
    )
    def add_section_break(filename: str, start_type: str = "new_page", paragraph_index: int = None,
                          orientation: str = None):
        """Insert a section break, e.g. to put a wide table on a landscape page or to restart
        page numbering. The new section initially shares the previous section's headers/footers.

        Args:
            filename: Path to the Word document
            start_type: 'new_page' (default), 'continuous', 'odd_page', 'even_page' or 'new_column'
            paragraph_index: Insert the break right after this paragraph (0-based).
                Omit to append the break at the end (later content goes into the new section).
            orientation: Optional 'portrait' or 'landscape' for the new section
        """
        return layout_tools.add_section_break(filename, start_type, paragraph_index, orientation)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Headers and Footers",
            readOnlyHint=True,
        ),
    )
    def get_headers_footers(filename: str):
        """Get header and footer text of every section (default / first-page / even-page variants
        that are in use) as JSON. Page fields are shown as {PAGE}, {NUMPAGES}, {SECTIONPAGES}, {DATE}.

        Args:
            filename: Path to the Word document
        """
        return layout_tools.get_headers_footers(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Header",
            idempotentHint=True,
        ),
    )
    def set_header(filename: str, text: str, section_index: int = None, page_type: str = "default",
                   alignment: str = "center", font_name: str = None, font_size: float = None,
                   bold: bool = None, italic: bool = None, color: str = None,
                   border_line: bool = False):
        """Set (replace) the page header text. Use text="" to clear it.

        Text may contain fields {PAGE}, {NUMPAGES}, {SECTIONPAGES}, {DATE} (use {{ and }} for
        literal braces), "\\n" for extra lines, and "\\t" to make a left/center/right
        three-part header, e.g. "Company\\tReport\\t{DATE}".

        Args:
            filename: Path to the Word document
            text: Header text (see above)
            section_index: Section to change (0-based, -1 = last). Omit for the whole document
                (later sections are linked to the first one); with page_type='first' it means section 0.
            page_type: 'default' (all/odd pages), 'first' (first page of the section; enables
                'different first page') or 'even' (even pages; enables 'different odd & even pages')
            alignment: 'left', 'center' (default), 'right' or 'justify'
            font_name: Font, e.g. 'Times New Roman' or '宋体' (CJK fonts also apply to Chinese text)
            font_size: Size in points
            bold: Bold text
            italic: Italic text
            color: Hex RGB such as '666666'
            border_line: Draw a line under the header
        """
        return layout_tools.set_header_footer(filename, "header", text, section_index, page_type,
                                              alignment, font_name, font_size, bold, italic, color,
                                              border_line)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Footer",
            idempotentHint=True,
        ),
    )
    def set_footer(filename: str, text: str, section_index: int = None, page_type: str = "default",
                   alignment: str = "center", font_name: str = None, font_size: float = None,
                   bold: bool = None, italic: bool = None, color: str = None,
                   border_line: bool = False):
        """Set (replace) the page footer text. Use text="" to clear it.

        Text may contain fields {PAGE}, {NUMPAGES}, {SECTIONPAGES}, {DATE} (use {{ and }} for
        literal braces), "\\n" for extra lines and "\\t" for left/center/right parts,
        e.g. "第 {PAGE} 页 / 共 {NUMPAGES} 页".

        Args:
            filename: Path to the Word document
            text: Footer text (see above)
            section_index: Section to change (0-based, -1 = last). Omit for the whole document
                (later sections are linked to the first one); with page_type='first' it means section 0.
            page_type: 'default' (all/odd pages), 'first' (first page of the section) or 'even'
            alignment: 'left', 'center' (default), 'right' or 'justify'
            font_name: Font, e.g. 'Times New Roman' or '宋体'
            font_size: Size in points
            bold: Bold text
            italic: Italic text
            color: Hex RGB such as '666666'
            border_line: Draw a line above the footer
        """
        return layout_tools.set_header_footer(filename, "footer", text, section_index, page_type,
                                              alignment, font_name, font_size, bold, italic, color,
                                              border_line)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Page Numbers",
            idempotentHint=True,
        ),
    )
    def add_page_numbers(filename: str, template: str = "{PAGE}", location: str = "footer",
                         alignment: str = "center", section_index: int = None, start_at: int = None,
                         number_format: str = None, font_name: str = None, font_size: float = None):
        """Add page numbers (replaces the existing footer/header text of that location).

        Args:
            filename: Path to the Word document
            template: Text containing {PAGE}; may also use {NUMPAGES} / {SECTIONPAGES},
                e.g. "{PAGE}", "Page {PAGE} of {NUMPAGES}", "第 {PAGE} 页 共 {NUMPAGES} 页", "- {PAGE} -"
            location: 'footer' (default) or 'header'
            alignment: 'left', 'center' (default) or 'right'
            section_index: Section (0-based); omit for the whole document
            start_at: Restart numbering at this number (section 0 when section_index is omitted)
            number_format: decimal, upperRoman, lowerRoman, upperLetter, lowerLetter,
                chineseCounting, ... (see set_page_setup)
            font_name: Optional font for the page number text
            font_size: Optional font size in points for the page number text
        """
        return layout_tools.add_page_numbers(filename, template, location, alignment, section_index,
                                             start_at, number_format, font_name, font_size)

    # ------------------------------------------------------------------
    # Hyperlinks, comments, table of contents, field update
    # ------------------------------------------------------------------
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Hyperlink",
        ),
    )
    def add_hyperlink(filename: str, url: str, text: str = None, paragraph_index: int = None,
                      target_text: str = None, occurrence: int = 1, color: str = None,
                      underline: bool = None):
        """Add an external hyperlink. Three modes:
        - target_text + paragraph_index: turn existing text in that paragraph into a link
        - text + paragraph_index: append new linked text at the end of that paragraph
        - text only: add a new paragraph containing the link at the end of the document

        Args:
            filename: Path to the Word document
            url: Absolute link, e.g. https://example.com or mailto:someone@example.com
            text: Link text for new links
            paragraph_index: Paragraph (0-based)
            target_text: Existing text to convert into a link
            occurrence: Which occurrence of target_text in the paragraph (1 = first)
            color: Optional hex RGB override (default uses the 'Hyperlink' style, blue underlined)
            underline: Optional underline override
        """
        return reference_tools.add_hyperlink(filename, url, text, paragraph_index, target_text,
                                             occurrence, color, underline)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Comment",
        ),
    )
    def add_comment(filename: str, paragraph_index: int, comment_text: str, target_text: str = None,
                    occurrence: int = 1, author: str = "AI Assistant", initials: str = "AI"):
        """Add a review comment (Word: Review > New Comment) to a paragraph or to specific text in it.

        Args:
            filename: Path to the Word document
            paragraph_index: Paragraph to comment on (0-based)
            comment_text: Comment body ("\\n" starts a new paragraph in the comment)
            target_text: Optional text within the paragraph to anchor the comment to
                (default: the whole paragraph)
            occurrence: Which occurrence of target_text (1 = first)
            author: Comment author name
            initials: Author initials
        """
        return reference_tools.add_comment(filename, paragraph_index, comment_text, target_text,
                                           occurrence, author, initials)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Table of Contents",
        ),
    )
    def add_table_of_contents(filename: str, title: str = "Table of Contents", max_level: int = 3,
                              insert_at_paragraph_index: int = 0, page_break_after: bool = True,
                              update_on_open: bool = True):
        """Insert a real Word table-of-contents field built from Heading 1..N paragraphs.
        Entries are pre-filled without page numbers; call update_document_fields afterwards
        (needs Microsoft Word) to compute page numbers, or Word offers to update on open.

        Args:
            filename: Path to the Word document
            title: Title paragraph above the TOC (e.g. '目录'); empty string for none
            max_level: Deepest heading level to include (1-9, default 3)
            insert_at_paragraph_index: Insert before this paragraph (0 = document start,
                -1 = end of document)
            page_break_after: Start the following content on a new page
            update_on_open: Ask Word to refresh fields when the document is opened
        """
        return reference_tools.add_table_of_contents(filename, title, max_level,
                                                     insert_at_paragraph_index, page_break_after,
                                                     update_on_open)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Update Document Fields",
            idempotentHint=True,
        ),
    )
    def update_document_fields(filename: str, timeout_seconds: int = 180):
        """Open the document in Microsoft Word (Windows only, runs hidden), update all tables of
        contents and fields (page numbers, NUMPAGES, dates, ...) and save. Close the document in
        Word first if it is open.

        Args:
            filename: Path to the Word document
            timeout_seconds: Give up waiting for Word after this many seconds
        """
        return reference_tools.update_document_fields(filename, timeout_seconds)


def run_server():
    """Run the Word Document MCP Server with configurable transport."""
    # Get transport configuration
    config = get_transport_config()
    
    # Setup logging
    # setup_logging(config['debug'])
    
    # Register all tools
    register_tools()
    
    # Print startup information
    transport_type = config['transport']
    print(f"Starting Word Document MCP Server with {transport_type} transport...", file=sys.stderr)
    
    # if config['debug']:
    #     print(f"Configuration: {config}")
    
    try:
        if transport_type == 'stdio':
            # Run with stdio transport (default, backward compatible)
            print("Server running on stdio transport", file=sys.stderr)
            mcp.run(transport='stdio')
            
        elif transport_type == 'streamable-http':
            # Run with streamable HTTP transport
            print(f"Server running on streamable-http transport at http://{config['host']}:{config['port']}{config['path']}", file=sys.stderr)
            mcp.run(
                transport='streamable-http',
                host=config['host'],
                port=config['port'],
                path=config['path']
            )
            
        elif transport_type == 'sse':
            # Run with SSE transport
            print(f"Server running on SSE transport at http://{config['host']}:{config['port']}{config['sse_path']}", file=sys.stderr)
            mcp.run(
                transport='sse',
                host=config['host'],
                port=config['port'],
                path=config['sse_path']
            )
            
    except KeyboardInterrupt:
        print("\nShutting down server...", file=sys.stderr)
    except Exception as e:
        print(f"Error starting server: {e}", file=sys.stderr)
        if config['debug']:
            import traceback
            traceback.print_exc()
        sys.exit(1)
    
    return mcp


def main():
    """Main entry point for the server."""
    run_server()


if __name__ == "__main__":
    main()
