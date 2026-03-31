"""
Citation scanner: find and extract [N]-style citations from .docx documents.
"""

import re
from dataclasses import dataclass, field
from typing import List, Dict, Optional, Tuple

from docx import Document

CITATION_PATTERN = re.compile(r"\[(\d+)\]")

# Common reference section headings (Chinese & English)
DEFAULT_REF_HEADINGS = [
    "参考文献",
    "References",
    "REFERENCES",
    "Bibliography",
    "BIBLIOGRAPHY",
    "Reference List",
    "引用文献",
    "文献",
]


@dataclass
class Citation:
    """A single citation occurrence in the document."""
    ref_num: int
    para_index: int
    char_offset: int


@dataclass
class ReferenceEntry:
    """A single entry in the reference list."""
    index: int          # 1-based reference number
    para_index: int     # paragraph index in the document
    text: str           # full text of the reference


@dataclass
class ScanResult:
    """Result of scanning a document for citations."""
    citations: List[Citation] = field(default_factory=list)
    ref_entries: List[ReferenceEntry] = field(default_factory=list)
    ref_section_start: int = -1
    body_para_count: int = 0
    total_para_count: int = 0


class CitationScanner:
    """
    Scans a .docx document for [N]-style citations in the body text
    and identifies the reference list section.
    """

    def __init__(
        self,
        ref_headings: Optional[List[str]] = None,
        citation_pattern: Optional[re.Pattern] = None,
    ):
        self.ref_headings = ref_headings or DEFAULT_REF_HEADINGS
        self.pattern = citation_pattern or CITATION_PATTERN

    def scan(self, doc: Document) -> ScanResult:
        """Scan the entire document and return structured results."""
        result = ScanResult(total_para_count=len(doc.paragraphs))
        result.ref_section_start = self._find_ref_section(doc)

        if result.ref_section_start < 0:
            result.body_para_count = len(doc.paragraphs)
        else:
            result.body_para_count = result.ref_section_start

        result.citations = self._scan_body_citations(
            doc, result.body_para_count
        )
        if result.ref_section_start >= 0:
            result.ref_entries = self._extract_ref_entries(
                doc, result.ref_section_start
            )

        return result

    def scan_file(self, path: str) -> ScanResult:
        """Convenience: open a .docx file and scan it."""
        doc = Document(path)
        return self.scan(doc)

    def _find_ref_section(self, doc: Document) -> int:
        """
        Find the paragraph index where the reference section begins.
        Returns -1 if not found.
        """
        for i, para in enumerate(doc.paragraphs):
            text = para.text.strip()
            if text in self.ref_headings:
                return i
        # Fallback: look for headings that *contain* a ref marker
        for i, para in enumerate(doc.paragraphs):
            text = para.text.strip()
            for heading in self.ref_headings:
                if text == heading or (
                    len(text) < len(heading) + 20 and heading in text
                ):
                    return i
        return -1

    def _scan_body_citations(
        self, doc: Document, body_end: int
    ) -> List[Citation]:
        """Extract all [N] citations from body paragraphs."""
        citations = []
        for i in range(body_end):
            text = doc.paragraphs[i].text
            for m in self.pattern.finditer(text):
                citations.append(Citation(
                    ref_num=int(m.group(1)),
                    para_index=i,
                    char_offset=m.start(),
                ))
        return citations

    def _extract_ref_entries(
        self, doc: Document, ref_start: int
    ) -> List[ReferenceEntry]:
        """
        Extract individual reference entries from the reference section.
        Supports formats like:
          [1] Author, Title...
          1. Author, Title...
          1  Author, Title...
        """
        entries = []
        num_pattern = re.compile(
            r"^\s*(?:\[(\d+)\]|(\d+)[.\s])\s*(.+)", re.DOTALL
        )

        for i in range(ref_start + 1, len(doc.paragraphs)):
            text = doc.paragraphs[i].text.strip()
            if not text:
                continue
            m = num_pattern.match(text)
            if m:
                num = int(m.group(1) or m.group(2))
                entries.append(ReferenceEntry(
                    index=num,
                    para_index=i,
                    text=text,
                ))
            elif entries:
                # Non-numbered paragraph after refs started — could be
                # a continuation or a different section. Stop if it looks
                # like a new heading.
                style = doc.paragraphs[i].style
                if style and "Heading" in (style.name or ""):
                    break
                if len(text) < 10:
                    break

        return entries

    def get_unique_citations(
        self, citations: List[Citation]
    ) -> List[int]:
        """Return unique citation numbers in order of first appearance."""
        seen = set()
        order = []
        for c in citations:
            if c.ref_num not in seen:
                seen.add(c.ref_num)
                order.append(c.ref_num)
        return order

    def get_citation_counts(
        self, citations: List[Citation]
    ) -> Dict[int, int]:
        """Return a dict mapping ref_num -> occurrence count."""
        counts: Dict[int, int] = {}
        for c in citations:
            counts[c.ref_num] = counts.get(c.ref_num, 0) + 1
        return counts
