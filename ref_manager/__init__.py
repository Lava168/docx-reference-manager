"""
docx-reference-manager
~~~~~~~~~~~~~~~~~~~~~~

Automated reference citation reordering tool for .docx documents.
Scans the document body for [N]-style citations, renumbers them
sequentially by first appearance, and reorders the reference list
to match.

Compatible with Microsoft Word and WPS Office.
"""

__version__ = "1.0.0"

from .scanner import CitationScanner
from .reorder import ReferenceReorderer
from .analyzer import CitationAnalyzer

__all__ = ["CitationScanner", "ReferenceReorderer", "CitationAnalyzer"]
