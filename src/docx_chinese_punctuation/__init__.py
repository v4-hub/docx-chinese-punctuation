"""
docx-chinese-punctuation
========================

Fix Chinese/CJK full-width punctuation rendering in DOCX files.

When generating DOCX files with python-docx, docx-js, or similar libraries,
Chinese curly quotes and other CJK punctuation often render as half-width
characters in Microsoft Word. This tool post-processes DOCX files to split
text runs and inject w:hint="eastAsia", forcing Word to use the correct
East Asian glyph table.
"""

from .fixer import fix_docx, DEFAULT_EA_CHARS

__version__ = "1.0.0"
__all__ = ["fix_docx", "DEFAULT_EA_CHARS"]
