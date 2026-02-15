"""
Word Client — COM automation wrapper for Microsoft Word.

Uses pywin32 to control Word via COM. All COM calls are wrapped with
CoInitialize/CoUninitialize for thread safety, since FastMCP dispatches
tool calls on asyncio threads that may differ from the creation thread.
"""

import win32com.client
import pythoncom
import logging
from typing import Optional

logger = logging.getLogger(__name__)

# Word constants (from the Word object model)
WD_ALIGN_LEFT = 0
WD_ALIGN_CENTER = 1
WD_ALIGN_RIGHT = 2
WD_ALIGN_JUSTIFY = 3

WD_LINE_SPACING_SINGLE = 0
WD_LINE_SPACING_1_5 = 1
WD_LINE_SPACING_DOUBLE = 2
WD_LINE_SPACING_EXACTLY = 4
WD_LINE_SPACING_MULTIPLE = 5

WD_COLOR_MAP = {
    "black": 0x000000,
    "red": 0x0000FF,
    "blue": 0xFF0000,
    "green": 0x00FF00,
    "yellow": 0x00FFFF,
    "white": 0xFFFFFF,
    "orange": 0x0080FF,
    "purple": 0xFF0080,
    "gray": 0x808080,
    "grey": 0x808080,
    "pink": 0xCBC0FF,
}

WD_HIGHLIGHT_MAP = {
    "yellow": 7,
    "green": 4,
    "cyan": 8,
    "pink": 5,
    "blue": 9,
    "red": 6,
    "darkblue": 11,
    "teal": 10,
    "violet": 12,
    "darkred": 13,
    "darkyellow": 14,
    "gray": 15,
    "grey": 15,
    "lightgray": 16,
    "lightgrey": 16,
    "black": 1,
    "white": 2,
    "none": 0,
}


class WordClient:
    """Manages a COM connection to Microsoft Word."""

    def __init__(self):
        self._word = None
        self._connected = False

    # ------------------------------------------------------------------ #
    #  Connection management
    # ------------------------------------------------------------------ #

    def _com_call(self, func, *args, **kwargs):
        """
        Wraps every COM interaction:
        1. Initializes COM for the current thread.
        2. Ensures we are connected to Word.
        3. Calls the function.
        4. Uninitializes COM.
        """
        pythoncom.CoInitialize()
        try:
            self._ensure_connected()
            return func(*args, **kwargs)
        except pythoncom.com_error as e:
            # Connection may have died — try to reconnect once
            logger.warning("COM error, attempting reconnect: %s", e)
            self._connected = False
            self._ensure_connected()
            return func(*args, **kwargs)
        finally:
            pythoncom.CoUninitialize()

    def _ensure_connected(self):
        """Connects to Word if not already connected."""
        if self._connected and self._word:
            return
        try:
            self._word = win32com.client.GetActiveObject("Word.Application")
            logger.info("Attached to existing Word instance.")
        except pythoncom.com_error:
            self._word = win32com.client.Dispatch("Word.Application")
            logger.info("Started new Word instance.")
        self._word.Visible = True

        # Ensure at least one document is open
        if self._word.Documents.Count == 0:
            self._word.Documents.Add()

        self._connected = True

    @property
    def _doc(self):
        """Always returns the currently active document (never stale)."""
        return self._word.ActiveDocument

    @property
    def _sel(self):
        """Shortcut to the current selection."""
        return self._word.Selection

    # ------------------------------------------------------------------ #
    #  Basic text operations
    # ------------------------------------------------------------------ #

    def write_text(self, text: str):
        """Insert text at the current cursor position."""
        def _do():
            self._sel.TypeText(text)
        self._com_call(_do)

    def new_paragraph(self):
        """Insert a paragraph break at the cursor."""
        def _do():
            self._sel.TypeParagraph()
        self._com_call(_do)

    def get_selection(self) -> str:
        """Return the currently selected text."""
        def _do():
            return self._sel.Text
        return self._com_call(_do)

    def read_whole_doc(self) -> str:
        """Return the entire document text."""
        def _do():
            return self._doc.Content.Text
        return self._com_call(_do)

    # ------------------------------------------------------------------ #
    #  Heading / structure
    # ------------------------------------------------------------------ #

    def insert_heading(self, text: str, level: int = 1):
        """Insert a heading (level 1–9) at the cursor."""
        def _do():
            sel = self._sel
            # Set the style to a heading style
            style_name = f"Heading {max(1, min(level, 9))}"
            sel.Style = style_name
            sel.TypeText(text)
            sel.TypeParagraph()
            # Reset to Normal after heading
            sel.Style = "Normal"
        self._com_call(_do)

    def insert_page_break(self):
        """Insert a page break at the cursor."""
        def _do():
            self._sel.InsertBreak(7)  # wdPageBreak = 7
        self._com_call(_do)

    # ------------------------------------------------------------------ #
    #  Font formatting
    # ------------------------------------------------------------------ #

    def format_selection(
        self,
        bold: Optional[bool] = None,
        italic: Optional[bool] = None,
        underline: Optional[bool] = None,
        size: Optional[int] = None,
        font_name: Optional[str] = None,
        color: Optional[str] = None,
    ):
        """Apply font formatting to the current selection."""
        def _do():
            font = self._sel.Font
            if bold is not None:
                font.Bold = 1 if bold else 0
            if italic is not None:
                font.Italic = 1 if italic else 0
            if underline is not None:
                font.Underline = 1 if underline else 0
            if size is not None:
                font.Size = size
            if font_name is not None:
                font.Name = font_name
            if color is not None:
                c = color.lower().strip()
                if c in WD_COLOR_MAP:
                    font.Color = WD_COLOR_MAP[c]
                else:
                    logger.warning("Unknown color '%s', skipping.", color)
        self._com_call(_do)

    def set_highlight(self, color: str = "yellow"):
        """Highlight the selected text with a color."""
        def _do():
            c = color.lower().strip()
            if c in WD_HIGHLIGHT_MAP:
                self._sel.Range.HighlightColorIndex = WD_HIGHLIGHT_MAP[c]
            else:
                logger.warning("Unknown highlight color '%s'.", color)
        self._com_call(_do)

    # ------------------------------------------------------------------ #
    #  Paragraph formatting
    # ------------------------------------------------------------------ #

    def set_line_spacing(self, spacing: float):
        """
        Set line spacing for the selected paragraphs.
        Common values: 1.0 (single), 1.5, 2.0 (double).
        """
        def _do():
            para_fmt = self._sel.ParagraphFormat
            para_fmt.LineSpacingRule = WD_LINE_SPACING_MULTIPLE  # 5
            para_fmt.LineSpacing = spacing * 12  # 12pt per single-space line
        self._com_call(_do)

    def set_alignment(self, alignment: str):
        """
        Set paragraph alignment.
        Accepts: 'left', 'center', 'right', 'justify'.
        """
        mapping = {
            "left": WD_ALIGN_LEFT,
            "center": WD_ALIGN_CENTER,
            "centre": WD_ALIGN_CENTER,
            "right": WD_ALIGN_RIGHT,
            "justify": WD_ALIGN_JUSTIFY,
            "justified": WD_ALIGN_JUSTIFY,
        }
        def _do():
            key = alignment.lower().strip()
            if key in mapping:
                self._sel.ParagraphFormat.Alignment = mapping[key]
            else:
                logger.warning("Unknown alignment '%s'.", alignment)
        self._com_call(_do)

    # ------------------------------------------------------------------ #
    #  Find & Replace
    # ------------------------------------------------------------------ #

    def find_and_replace(self, find_text: str, replace_text: str, replace_all: bool = True) -> int:
        """
        Find and replace text in the document.
        Returns the number of replacements made.
        """
        def _do():
            find = self._doc.Content.Find
            find.ClearFormatting()
            find.Replacement.ClearFormatting()
            find.Text = find_text
            find.Replacement.Text = replace_text
            replace_flag = 2 if replace_all else 1  # wdReplaceAll=2, wdReplaceOne=1
            result = find.Execute(Replace=replace_flag)
            return result
        return self._com_call(_do)

    # ------------------------------------------------------------------ #
    #  Tables
    # ------------------------------------------------------------------ #

    def insert_table(self, rows: int, cols: int):
        """Insert a table at the cursor position."""
        def _do():
            self._doc.Tables.Add(
                Range=self._sel.Range,
                NumRows=rows,
                NumColumns=cols,
            )
        self._com_call(_do)

    # ------------------------------------------------------------------ #
    #  Document management
    # ------------------------------------------------------------------ #

    def create_new_document(self):
        """Create a new blank document."""
        def _do():
            self._word.Documents.Add()
        self._com_call(_do)

    def save_document(self, path: Optional[str] = None):
        """
        Save the active document.
        If path is provided, does a SaveAs to that location.
        Otherwise, does a normal Save (will prompt if unsaved).
        """
        def _do():
            if path:
                self._doc.SaveAs2(path)
            else:
                self._doc.Save()
        self._com_call(_do)

    def list_open_documents(self) -> list[dict]:
        """Return info about all open documents."""
        def _do():
            docs = []
            for i in range(1, self._word.Documents.Count + 1):
                doc = self._word.Documents.Item(i)
                docs.append({
                    "index": i,
                    "name": doc.Name,
                    "path": doc.FullName,
                })
            return docs
        return self._com_call(_do)

    def switch_document(self, name: str):
        """Activate a document by name."""
        def _do():
            for i in range(1, self._word.Documents.Count + 1):
                doc = self._word.Documents.Item(i)
                if doc.Name.lower() == name.lower():
                    doc.Activate()
                    return
            raise ValueError(f"No open document named '{name}'.")
        self._com_call(_do)

    def get_document_info(self) -> dict:
        """Return metadata about the active document."""
        def _do():
            doc = self._doc
            stats = doc.ComputeStatistics(0)  # wdStatisticWords = 0
            pages = doc.ComputeStatistics(2)  # wdStatisticPages = 2
            return {
                "name": doc.Name,
                "path": doc.FullName,
                "word_count": stats,
                "page_count": pages,
                "saved": bool(doc.Saved),
            }
        return self._com_call(_do)
