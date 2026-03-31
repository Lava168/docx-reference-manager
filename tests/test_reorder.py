"""
Tests for the reference reordering engine.
Creates temporary .docx files with known citation structures
and verifies correct reordering behavior.
"""

import os
import re
import tempfile

import pytest
from docx import Document
from docx.shared import Pt

from ref_manager.scanner import CitationScanner
from ref_manager.reorder import ReferenceReorderer
from ref_manager.analyzer import CitationAnalyzer


def _create_test_doc(body_paragraphs, references, ref_heading="参考文献"):
    """
    Create a temporary .docx with given body paragraphs and references.

    Args:
        body_paragraphs: List of body paragraph texts.
        references:      List of (num, text) tuples for the reference list.
        ref_heading:     Heading text for the reference section.

    Returns:
        Path to the temporary .docx file.
    """
    doc = Document()
    doc.add_heading("Test Document", level=1)

    for text in body_paragraphs:
        doc.add_paragraph(text)

    doc.add_paragraph(ref_heading)

    for num, text in references:
        doc.add_paragraph(f"[{num}] {text}")

    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    doc.save(path)
    return path


class TestCitationScanner:
    """Tests for CitationScanner."""

    def test_scan_basic(self):
        path = _create_test_doc(
            body_paragraphs=[
                "Introduction text [1].",
                "Methods section [2][3].",
                "Results show [1] again.",
            ],
            references=[
                (1, "Author A. Title A. 2020."),
                (2, "Author B. Title B. 2021."),
                (3, "Author C. Title C. 2022."),
            ],
        )
        try:
            scanner = CitationScanner()
            result = scanner.scan_file(path)
            assert len(result.citations) == 4  # [1], [2], [3], [1]
            assert result.ref_section_start > 0
            assert len(result.ref_entries) == 3
        finally:
            os.unlink(path)

    def test_unique_order(self):
        path = _create_test_doc(
            body_paragraphs=[
                "Text [3] and [1].",
                "More text [2].",
                "Final [3] again.",
            ],
            references=[
                (1, "Ref 1"),
                (2, "Ref 2"),
                (3, "Ref 3"),
            ],
        )
        try:
            scanner = CitationScanner()
            result = scanner.scan_file(path)
            order = scanner.get_unique_citations(result.citations)
            assert order == [3, 1, 2]
        finally:
            os.unlink(path)

    def test_no_ref_section(self):
        doc = Document()
        doc.add_paragraph("Text [1] here.")
        fd, path = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        doc.save(path)
        try:
            scanner = CitationScanner()
            result = scanner.scan_file(path)
            assert result.ref_section_start == -1
        finally:
            os.unlink(path)


class TestReferenceReorderer:
    """Tests for ReferenceReorderer."""

    def test_reorder_basic(self):
        path = _create_test_doc(
            body_paragraphs=[
                "First cite [3].",
                "Then [1] and [2].",
            ],
            references=[
                (1, "Ref One"),
                (2, "Ref Two"),
                (3, "Ref Three"),
            ],
        )
        try:
            fd, outpath = tempfile.mkstemp(suffix=".docx")
            os.close(fd)

            reorderer = ReferenceReorderer()
            result = reorderer.reorder(path, outpath)

            # [3] appeared first -> becomes [1]
            assert result.old_to_new[3] == 1
            assert result.old_to_new[1] == 2
            assert result.old_to_new[2] == 3

            # Verify the output document
            doc = Document(outpath)
            body_text = " ".join(
                p.text for p in doc.paragraphs[:5]
            )
            assert "[1]" in body_text
            assert "[2]" in body_text
            assert "[3]" in body_text
        finally:
            os.unlink(path)
            os.unlink(outpath)

    def test_already_ordered(self):
        path = _create_test_doc(
            body_paragraphs=[
                "First [1], then [2], finally [3].",
            ],
            references=[
                (1, "Ref A"),
                (2, "Ref B"),
                (3, "Ref C"),
            ],
        )
        try:
            fd, outpath = tempfile.mkstemp(suffix=".docx")
            os.close(fd)

            reorderer = ReferenceReorderer()
            result = reorderer.reorder(path, outpath)

            assert result.old_to_new == {1: 1, 2: 2, 3: 3}
        finally:
            os.unlink(path)
            os.unlink(outpath)

    def test_uncited_refs(self):
        path = _create_test_doc(
            body_paragraphs=[
                "Only cites [1] and [3].",
            ],
            references=[
                (1, "Ref A"),
                (2, "Ref B (uncited)"),
                (3, "Ref C"),
            ],
        )
        try:
            fd, outpath = tempfile.mkstemp(suffix=".docx")
            os.close(fd)

            reorderer = ReferenceReorderer()
            result = reorderer.reorder(path, outpath)

            assert result.uncited_refs == [2]
            assert result.old_to_new[1] == 1
            assert result.old_to_new[3] == 2
            assert result.old_to_new[2] == 3  # uncited goes last
        finally:
            os.unlink(path)
            os.unlink(outpath)

    def test_no_ref_section_raises(self):
        doc = Document()
        doc.add_paragraph("Text [1].")
        fd, path = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        doc.save(path)

        try:
            reorderer = ReferenceReorderer()
            with pytest.raises(ValueError, match="Cannot find"):
                reorderer.reorder(path)
        finally:
            os.unlink(path)


class TestCitationAnalyzer:
    """Tests for CitationAnalyzer."""

    def test_analyze_report(self):
        path = _create_test_doc(
            body_paragraphs=[
                "Cite [3], then [1], then [3] again.",
                "And [2] here.",
            ],
            references=[
                (1, "R1"),
                (2, "R2"),
                (3, "R3"),
                (4, "R4 uncited"),
            ],
        )
        try:
            analyzer = CitationAnalyzer()
            report = analyzer.analyze_file(path)

            assert report.total_citations == 4
            assert report.unique_citations == 3
            assert report.total_references == 4
            assert report.uncited_refs == [4]
            assert report.order_violations > 0
            assert not report.is_sequential

            text = report.to_text()
            assert "Uncited references" in text
        finally:
            os.unlink(path)

    def test_sequential_detection(self):
        path = _create_test_doc(
            body_paragraphs=["[1] then [2] then [3]."],
            references=[
                (1, "R1"),
                (2, "R2"),
                (3, "R3"),
            ],
        )
        try:
            analyzer = CitationAnalyzer()
            report = analyzer.analyze_file(path)
            assert report.is_sequential
            assert report.order_violations == 0
        finally:
            os.unlink(path)
