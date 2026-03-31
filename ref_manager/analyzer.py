"""
Citation analyzer: generate reports on citation status and ordering.
"""

from dataclasses import dataclass, field
from typing import Dict, List, Optional

from docx import Document

from .scanner import CitationScanner, ScanResult


@dataclass
class AnalysisReport:
    """Comprehensive analysis of citations in a document."""
    total_citations: int = 0
    unique_citations: int = 0
    total_references: int = 0
    cited_refs: List[int] = field(default_factory=list)
    uncited_refs: List[int] = field(default_factory=list)
    citation_counts: Dict[int, int] = field(default_factory=dict)
    appearance_order: List[int] = field(default_factory=list)
    order_violations: int = 0
    is_sequential: bool = False
    ref_section_found: bool = False

    def to_text(self) -> str:
        """Format the report as a human-readable string."""
        lines = [
            "=" * 60,
            "  Citation Analysis Report",
            "=" * 60,
            "",
            f"  Reference section found:  {'Yes' if self.ref_section_found else 'No'}",
            f"  Total citations in body:  {self.total_citations}",
            f"  Unique citation numbers:  {self.unique_citations}",
            f"  References in list:       {self.total_references}",
            f"  Cited references:         {len(self.cited_refs)}",
            f"  Uncited references:       {len(self.uncited_refs)}",
            f"  Order violations:         {self.order_violations}",
            f"  Already sequential:       {'Yes' if self.is_sequential else 'No'}",
            "",
        ]

        if self.uncited_refs:
            lines.append("  Uncited references:")
            for n in self.uncited_refs:
                lines.append(f"    [{n}]")
            lines.append("")

        if self.order_violations > 0:
            lines.append("  First-appearance order:")
            for i, n in enumerate(self.appearance_order, 1):
                marker = " <-- out of order" if n != i else ""
                lines.append(f"    [{n}] (should be [{i}]){marker}")
            lines.append("")

        # Most-cited references
        if self.citation_counts:
            top = sorted(
                self.citation_counts.items(),
                key=lambda x: x[1],
                reverse=True,
            )[:10]
            lines.append("  Top cited references:")
            for num, cnt in top:
                lines.append(f"    [{num}]: {cnt} occurrences")
            lines.append("")

        lines.append("=" * 60)
        return "\n".join(lines)


class CitationAnalyzer:
    """
    Analyzes a .docx document and produces a detailed report
    about citation usage, ordering, and completeness.
    """

    def __init__(self, ref_headings: Optional[List[str]] = None):
        self.scanner = CitationScanner(ref_headings=ref_headings)

    def analyze(self, doc: Document) -> AnalysisReport:
        """Analyze an open Document object."""
        scan = self.scanner.scan(doc)
        return self._build_report(scan)

    def analyze_file(self, path: str) -> AnalysisReport:
        """Analyze a .docx file by path."""
        doc = Document(path)
        return self.analyze(doc)

    def _build_report(self, scan: ScanResult) -> AnalysisReport:
        report = AnalysisReport()
        report.ref_section_found = scan.ref_section_start >= 0
        report.total_citations = len(scan.citations)
        report.citation_counts = self.scanner.get_citation_counts(
            scan.citations
        )
        report.unique_citations = len(report.citation_counts)
        report.total_references = len(scan.ref_entries)

        appearance_order = self.scanner.get_unique_citations(scan.citations)
        report.appearance_order = appearance_order
        report.cited_refs = sorted(set(appearance_order))

        ref_nums_in_list = {e.index for e in scan.ref_entries}
        report.uncited_refs = sorted(
            ref_nums_in_list - set(appearance_order)
        )

        # Check ordering
        violations = 0
        for i, num in enumerate(appearance_order, 1):
            if num != i:
                violations += 1
        report.order_violations = violations
        report.is_sequential = violations == 0 and (
            len(appearance_order) == report.total_references
        )

        return report
