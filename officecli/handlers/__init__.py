"""
OfficeCLI Handlers - Document type-specific handlers.

Available handlers:
    - WordHandler: .docx file operations using python-docx
    - PptxHandler: .pptx file operations using python-pptx
"""

from .pptx_handler import PptxHandler
from .word_handler import WordHandler

__all__ = [
    "PptxHandler",
    "WordHandler",
]
