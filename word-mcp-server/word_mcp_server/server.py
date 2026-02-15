"""
MCP Server for Microsoft Word.

Exposes tools that let an AI model control Word on the user's PC:
writing text, formatting, headings, line spacing, tables, find & replace, etc.
"""

import asyncio
import logging
from typing import Optional
from mcp.server.fastmcp import FastMCP
from word_mcp_server.word_client import WordClient

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# ------------------------------------------------------------------ #
#  Init
# ------------------------------------------------------------------ #

mcp = FastMCP("word-mcp-server")
word = WordClient()


# Helper: run blocking COM work on a thread so asyncio stays responsive
def _run(func, *args, **kwargs):
    return func(*args, **kwargs)


# ------------------------------------------------------------------ #
#  Text tools
# ------------------------------------------------------------------ #

@mcp.tool()
async def write_to_word(text: str) -> str:
    """
    Write / insert text into the active Word document at the current
    cursor position.  Supports newlines (\\n) for multi-line input.
    """
    try:
        await asyncio.to_thread(_run, word.write_text, text)
        return "Text written successfully."
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def new_paragraph() -> str:
    """Insert a paragraph break (like pressing Enter) at the cursor."""
    try:
        await asyncio.to_thread(_run, word.new_paragraph)
        return "Paragraph break inserted."
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def read_selection() -> str:
    """Read and return the currently selected text in Word."""
    try:
        text = await asyncio.to_thread(_run, word.get_selection)
        return text if text else "(No text selected)"
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def read_whole_document() -> str:
    """Read and return the entire text content of the active Word document."""
    try:
        return await asyncio.to_thread(_run, word.read_whole_doc)
    except Exception as e:
        return f"Error: {e}"


# ------------------------------------------------------------------ #
#  Heading & structure tools
# ------------------------------------------------------------------ #

@mcp.tool()
async def insert_heading(text: str, level: int = 1) -> str:
    """
    Insert a heading at the cursor position.
    level: 1 = biggest heading, up to 9 = smallest sub-heading.
    """
    try:
        await asyncio.to_thread(_run, word.insert_heading, text, level)
        return f"Heading {level} inserted."
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def insert_page_break() -> str:
    """Insert a page break at the current cursor position."""
    try:
        await asyncio.to_thread(_run, word.insert_page_break)
        return "Page break inserted."
    except Exception as e:
        return f"Error: {e}"


# ------------------------------------------------------------------ #
#  Font formatting tools
# ------------------------------------------------------------------ #

@mcp.tool()
async def format_selection(
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    underline: Optional[bool] = None,
    size: Optional[int] = None,
    font_name: Optional[str] = None,
    color: Optional[str] = None,
) -> str:
    """
    Apply formatting to the currently selected text.

    All parameters are optional — only the ones you specify will change:
    - bold: True/False
    - italic: True/False
    - underline: True/False
    - size: font size in points (e.g. 12, 14, 24)
    - font_name: e.g. "Arial", "Times New Roman", "Calibri"
    - color: e.g. "red", "blue", "black", "green", "orange", "purple"
    """
    try:
        await asyncio.to_thread(
            _run, word.format_selection,
            bold, italic, underline, size, font_name, color,
        )
        return "Formatting applied."
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def set_highlight(color: str = "yellow") -> str:
    """
    Highlight the selected text.
    Colors: yellow, green, cyan, pink, blue, red, violet, gray, none (to remove).
    """
    try:
        await asyncio.to_thread(_run, word.set_highlight, color)
        return f"Highlight ({color}) applied."
    except Exception as e:
        return f"Error: {e}"


# ------------------------------------------------------------------ #
#  Paragraph formatting tools
# ------------------------------------------------------------------ #

@mcp.tool()
async def set_line_spacing(spacing: float = 1.0) -> str:
    """
    Set line spacing for the selected paragraphs.
    Common values: 1.0 (single), 1.15, 1.5, 2.0 (double).
    """
    try:
        await asyncio.to_thread(_run, word.set_line_spacing, spacing)
        return f"Line spacing set to {spacing}."
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def set_alignment(alignment: str = "left") -> str:
    """
    Set paragraph alignment for the selected text.
    Options: 'left', 'center', 'right', 'justify'.
    """
    try:
        await asyncio.to_thread(_run, word.set_alignment, alignment)
        return f"Alignment set to {alignment}."
    except Exception as e:
        return f"Error: {e}"


# ------------------------------------------------------------------ #
#  Find & Replace
# ------------------------------------------------------------------ #

@mcp.tool()
async def find_and_replace(find_text: str, replace_text: str, replace_all: bool = True) -> str:
    """
    Find and replace text in the active document.
    - find_text: the text to search for
    - replace_text: the replacement text
    - replace_all: if True replaces every occurrence, otherwise just the first
    """
    try:
        result = await asyncio.to_thread(_run, word.find_and_replace, find_text, replace_text, replace_all)
        return f"Find & replace completed (matched: {result})."
    except Exception as e:
        return f"Error: {e}"


# ------------------------------------------------------------------ #
#  Table tools
# ------------------------------------------------------------------ #

@mcp.tool()
async def insert_table(rows: int, cols: int) -> str:
    """Insert a table at the cursor position with the specified rows and columns."""
    try:
        await asyncio.to_thread(_run, word.insert_table, rows, cols)
        return f"Table ({rows}×{cols}) inserted."
    except Exception as e:
        return f"Error: {e}"


# ------------------------------------------------------------------ #
#  Document management tools
# ------------------------------------------------------------------ #

@mcp.tool()
async def create_new_document() -> str:
    """Create a new blank Word document."""
    try:
        await asyncio.to_thread(_run, word.create_new_document)
        return "New document created."
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def save_document(path: Optional[str] = None) -> str:
    """
    Save the active document.
    If path is provided (e.g. 'C:/Users/me/report.docx'), saves to that location.
    Otherwise saves in-place.
    """
    try:
        await asyncio.to_thread(_run, word.save_document, path)
        return f"Document saved{' to ' + path if path else ''}."
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def list_open_documents() -> str:
    """List all currently open Word documents."""
    try:
        docs = await asyncio.to_thread(_run, word.list_open_documents)
        if not docs:
            return "No documents open."
        lines = [f"{d['index']}. {d['name']}  ({d['path']})" for d in docs]
        return "\n".join(lines)
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def switch_document(name: str) -> str:
    """
    Switch to a different open document by its filename.
    Use list_open_documents() first to see available names.
    """
    try:
        await asyncio.to_thread(_run, word.switch_document, name)
        return f"Switched to '{name}'."
    except Exception as e:
        return f"Error: {e}"


@mcp.tool()
async def get_document_info() -> str:
    """
    Get info about the active document:
    filename, path, word count, page count, and whether it's saved.
    """
    try:
        info = await asyncio.to_thread(_run, word.get_document_info)
        lines = [
            f"Name: {info['name']}",
            f"Path: {info['path']}",
            f"Pages: {info['page_count']}",
            f"Words: {info['word_count']}",
            f"Saved: {'Yes' if info['saved'] else 'No (unsaved changes)'}",
        ]
        return "\n".join(lines)
    except Exception as e:
        return f"Error: {e}"


# ------------------------------------------------------------------ #
#  Entry point
# ------------------------------------------------------------------ #

def main():
    mcp.run()


if __name__ == "__main__":
    main()
