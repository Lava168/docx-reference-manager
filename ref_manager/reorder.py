"""
Reference reordering engine: renumber citations and reorder the reference list.
"""

import re
import copy
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from docx import Document
from lxml import etree
from docx.oxml.ns import qn

from .scanner import CitationScanner, ScanResult, CITATION_PATTERN


@dataclass
class ReorderResult:
    """Summary of what the reorder operation changed."""
    old_to_new: Dict[int, int] = field(default_factory=dict)
    citations_updated: int = 0
    refs_reordered: int = 0
    uncited_refs: List[int] = field(default_factory=list)
    output_path: str = ""


class ReferenceReorderer:
    """
    Core engine that:
    1. Scans body text for [N] citations
    2. Builds a first-appearance ordering
    3. Renumbers all citations sequentially
    4. Reorders the reference list to match

    Works with any .docx file (Word / WPS compatible).
    """

    def __init__(
        self,
        ref_headings: Optional[List[str]] = None,
        citation_pattern: Optional[re.Pattern] = None,
    ):
        self.scanner = CitationScanner(
            ref_headings=ref_headings,
            citation_pattern=citation_pattern,
        )
        self.pattern = citation_pattern or CITATION_PATTERN

    def reorder(
        self,
        input_path: str,
        output_path: Optional[str] = None,
    ) -> ReorderResult:
        """
        Main entry point: read a .docx, reorder references, save result.

        Args:
            input_path:  Path to the source .docx file.
            output_path: Path for the output file. If None, appends
                         '_reordered' to the input filename.

        Returns:
            ReorderResult with mapping and statistics.
        """
        if output_path is None:
            base = input_path.rsplit(".", 1)[0]
            output_path = f"{base}_reordered.docx"

        doc = Document(input_path)
        scan = self.scanner.scan(doc)

        if scan.ref_section_start < 0:
            raise ValueError(
                "Cannot find the reference section. "
                "Please ensure the document contains a heading such as "
                "'参考文献' or 'References'."
            )

        if not scan.citations:
            raise ValueError("No [N]-style citations found in the body text.")

        # Build appearance order and mapping
        appearance_order = self.scanner.get_unique_citations(scan.citations)
        ref_nums_in_list = {e.index for e in scan.ref_entries}
        old_to_new = self._build_mapping(
            appearance_order, ref_nums_in_list
        )

        # Apply changes
        citations_updated = self._replace_citations_in_body(
            doc, scan.body_para_count, old_to_new
        )
        refs_reordered = self._reorder_ref_list(
            doc, scan.ref_section_start, scan.ref_entries, old_to_new
        )

        doc.save(output_path)

        uncited = sorted(
            ref_nums_in_list - set(appearance_order)
        )

        return ReorderResult(
            old_to_new=old_to_new,
            citations_updated=citations_updated,
            refs_reordered=refs_reordered,
            uncited_refs=uncited,
            output_path=output_path,
        )

    def _build_mapping(
        self,
        appearance_order: List[int],
        all_ref_nums: set,
    ) -> Dict[int, int]:
        """
        Build old_num -> new_num mapping.
        Cited refs get sequential numbers by first appearance.
        Uncited refs are appended at the end.
        """
        mapping: Dict[int, int] = {}
        new_num = 1

        for old_num in appearance_order:
            mapping[old_num] = new_num
            new_num += 1

        uncited = sorted(all_ref_nums - set(appearance_order))
        for old_num in uncited:
            mapping[old_num] = new_num
            new_num += 1

        return mapping

    def _replace_citations_in_body(
        self,
        doc: Document,
        body_end: int,
        mapping: Dict[int, int],
    ) -> int:
        """
        Replace all [old] with [new] in body paragraphs.
        Operates at the run level to preserve formatting.
        Returns total number of replacements made.
        """
        count = 0

        for i in range(body_end):
            para = doc.paragraphs[i]
            for run in para.runs:
                original = run.text
                if not self.pattern.search(original):
                    continue

                def replacer(m):
                    old_num = int(m.group(1))
                    new_num = mapping.get(old_num, old_num)
                    return f"[{new_num}]"

                new_text = self.pattern.sub(replacer, original)
                if new_text != original:
                    run.text = new_text
                    count += original.count("[") - original.count("[[")

        return count

    def _reorder_ref_list(
        self,
        doc: Document,
        ref_start: int,
        ref_entries: list,
        mapping: Dict[int, int],
    ) -> int:
        """
        Reorder reference paragraphs to match the new numbering.
        Also updates the number prefix in each reference text.
        """
        if not ref_entries:
            return 0

        # Collect paragraph XML elements indexed by old ref number
        entry_map: Dict[int, Tuple[int, object]] = {}
        for entry in ref_entries:
            idx = entry.para_index
            elem = doc.paragraphs[idx]._element
            entry_map[entry.index] = (idx, copy.deepcopy(elem))

        # Build new order based on mapping
        sorted_by_new = sorted(
            entry_map.keys(),
            key=lambda old_num: mapping.get(old_num, old_num),
        )

        # Get the parent element and positional anchors
        ref_para_indices = sorted(e.para_index for e in ref_entries)
        body = doc.paragraphs[0]._element.getparent()

        # Remove old reference paragraphs (reverse order to preserve indices)
        for idx in reversed(ref_para_indices):
            elem = doc.paragraphs[idx]._element
            elem.getparent().remove(elem)

        # Find insertion point (after the ref heading)
        ref_heading_elem = doc.paragraphs[ref_start]._element
        insert_after = ref_heading_elem

        # Insert in new order with updated numbering
        count = 0
        num_pattern = re.compile(r"^\s*(?:\[(\d+)\]|(\d+)[.\s])")
        for old_num in sorted_by_new:
            _, elem_copy = entry_map[old_num]
            new_num = mapping.get(old_num, old_num)

            # Update the number in the text
            self._update_ref_number_in_element(
                elem_copy, old_num, new_num, num_pattern
            )

            insert_after.addnext(elem_copy)
            insert_after = elem_copy
            count += 1

        return count

    def _update_ref_number_in_element(
        self,
        elem,
        old_num: int,
        new_num: int,
        num_pattern: re.Pattern,
    ):
        """Update the reference number prefix in a paragraph's XML element."""
        for r_elem in elem.findall(qn("w:r")):
            t_elem = r_elem.find(qn("w:t"))
            if t_elem is not None and t_elem.text:
                text = t_elem.text
                # Replace [old] with [new]
                if f"[{old_num}]" in text:
                    t_elem.text = text.replace(
                        f"[{old_num}]", f"[{new_num}]", 1
                    )
                    return
                # Replace "old." or "old " prefix
                m = num_pattern.match(text)
                if m:
                    matched_num = int(m.group(1) or m.group(2))
                    if matched_num == old_num:
                        prefix_end = m.end()
                        t_elem.text = (
                            text[: m.start()]
                            + f"[{new_num}]"
                            + text[prefix_end:]
                        )
                        return
