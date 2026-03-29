# -*- coding: utf-8 -*-
from __future__ import annotations

from pathlib import Path
from typing import Dict, List

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from paper_core.canonical.models import CanonicalDocument
from paper_core.export.docx_exporter import _block_format_config, _iter_visible_runs


def _non_empty_runs(paragraph) -> List[object]:
    return list(_iter_visible_runs(paragraph))


def _length_pt(value: object) -> float | None:
    if value is None:
        return None
    pt_value = getattr(value, "pt", None)
    if pt_value is not None:
        return round(float(pt_value), 1)
    try:
        return round(float(value), 2)
    except (TypeError, ValueError):
        return None


def _length_cm(value: object) -> float | None:
    if value is None:
        return None
    cm_value = getattr(value, "cm", None)
    if cm_value is not None:
        return round(float(cm_value), 2)
    try:
        return round(float(value), 2)
    except (TypeError, ValueError):
        return None


def _run_font_attrs(run) -> Dict[str, str]:
    r_pr = getattr(run._element, "rPr", None)
    r_fonts = getattr(r_pr, "rFonts", None) if r_pr is not None else None
    if r_fonts is None:
        return {"ascii": "", "hAnsi": "", "eastAsia": "", "cs": ""}
    return {
        "ascii": r_fonts.get(qn("w:ascii"), ""),
        "hAnsi": r_fonts.get(qn("w:hAnsi"), ""),
        "eastAsia": r_fonts.get(qn("w:eastAsia"), ""),
        "cs": r_fonts.get(qn("w:cs"), ""),
    }


def audit_docx_format(docx_path: str, canonical_doc: CanonicalDocument, format_profile: Dict[str, object]) -> Dict[str, object]:
    doc = Document(docx_path)
    issues: List[Dict[str, object]] = []

    paragraph_attrs = {
        "space_before_pt": "space_before",
        "space_after_pt": "space_after",
        "first_line_indent_pt": "first_line_indent",
        "left_indent_pt": "left_indent",
        "right_indent_pt": "right_indent",
    }

    global_page_margin = format_profile.get("page_margin_cm")
    expected_page_margins = {
        "top_margin": format_profile.get("page_margin_top_cm", global_page_margin),
        "bottom_margin": format_profile.get("page_margin_bottom_cm", global_page_margin),
        "left_margin": format_profile.get("page_margin_left_cm", global_page_margin),
        "right_margin": format_profile.get("page_margin_right_cm", global_page_margin),
    }

    for section_index, section in enumerate(doc.sections):
        for key, expected_value in expected_page_margins.items():
            expected_cm = _length_cm(expected_value)
            if expected_cm is None:
                continue
            actual_cm = _length_cm(getattr(section, key, None))
            if actual_cm != expected_cm:
                issues.append(
                    {
                        "paragraph_index": -1,
                        "block_id": f"section_{section_index}",
                        "issue_type": key,
                        "expected": str(expected_cm),
                        "actual": str(actual_cm),
                        "text_preview": "",
                    }
                )

    for block in canonical_doc.blocks:
        paragraph_index = int(block.metadata.get("paragraph_index", block.order_index))
        paragraph = doc.paragraphs[paragraph_index]
        expected = _block_format_config(block.block_type, block.text, format_profile, metadata=block.metadata)
        if bool(block.metadata.get("has_numbering_list")) and paragraph.text.lstrip().startswith("["):
            expected = dict(expected)
            expected["alignment"] = WD_ALIGN_PARAGRAPH.LEFT
            expected["first_line_indent_pt"] = 0.0
        runs = _non_empty_runs(paragraph)

        if "alignment" in expected and paragraph.alignment != expected["alignment"]:
            issues.append(
                {
                    "paragraph_index": paragraph_index,
                    "block_id": block.block_id,
                    "issue_type": "alignment",
                    "expected": str(expected["alignment"]),
                    "actual": str(paragraph.alignment),
                    "text_preview": paragraph.text[:120],
                }
            )

        if "line_spacing_rule" in expected:
            actual_rule = paragraph.paragraph_format.line_spacing_rule
            if actual_rule != expected["line_spacing_rule"]:
                issues.append(
                    {
                        "paragraph_index": paragraph_index,
                        "block_id": block.block_id,
                        "issue_type": "line_spacing_rule",
                        "expected": str(expected["line_spacing_rule"]),
                        "actual": str(actual_rule),
                        "text_preview": paragraph.text[:120],
                    }
                )

        if "line_spacing_pt" in expected:
            actual_spacing = _length_pt(paragraph.paragraph_format.line_spacing)
            expected_spacing = _length_pt(expected["line_spacing_pt"])
            if actual_spacing != expected_spacing:
                issues.append(
                    {
                        "paragraph_index": paragraph_index,
                        "block_id": block.block_id,
                        "issue_type": "line_spacing_pt",
                        "expected": str(expected_spacing),
                        "actual": str(actual_spacing),
                        "text_preview": paragraph.text[:120],
                    }
                )
        elif "line_spacing" in expected:
            actual_spacing = _length_pt(paragraph.paragraph_format.line_spacing)
            expected_spacing = _length_pt(expected["line_spacing"])
            if actual_spacing != expected_spacing:
                issues.append(
                    {
                        "paragraph_index": paragraph_index,
                        "block_id": block.block_id,
                        "issue_type": "line_spacing",
                        "expected": str(expected_spacing),
                        "actual": str(actual_spacing),
                        "text_preview": paragraph.text[:120],
                    }
                )

        for issue_key, attr_name in paragraph_attrs.items():
            if issue_key not in expected:
                continue
            actual_value = _length_pt(getattr(paragraph.paragraph_format, attr_name, None))
            expected_value = _length_pt(expected[issue_key])
            if actual_value != expected_value:
                issues.append(
                    {
                        "paragraph_index": paragraph_index,
                        "block_id": block.block_id,
                        "issue_type": issue_key,
                        "expected": str(expected_value),
                        "actual": str(actual_value),
                        "text_preview": paragraph.text[:120],
                    }
                )

        for run in runs:
            font_attrs = _run_font_attrs(run)
            if "font_name" in expected:
                actual_name = font_attrs["ascii"] or font_attrs["hAnsi"] or run.font.name
                if actual_name != expected["font_name"]:
                    issues.append(
                        {
                            "paragraph_index": paragraph_index,
                            "block_id": block.block_id,
                            "issue_type": "font_name",
                            "expected": str(expected["font_name"]),
                            "actual": str(actual_name),
                            "text_preview": paragraph.text[:120],
                        }
                    )
                    break
            if "east_asia_font_name" in expected:
                actual_east_asia = font_attrs["eastAsia"] or run.font.name
                if actual_east_asia != expected["east_asia_font_name"]:
                    issues.append(
                        {
                            "paragraph_index": paragraph_index,
                            "block_id": block.block_id,
                            "issue_type": "east_asia_font_name",
                            "expected": str(expected["east_asia_font_name"]),
                            "actual": str(actual_east_asia),
                            "text_preview": paragraph.text[:120],
                        }
                    )
                    break
            if "symbol_font_name" in expected:
                actual_symbol = font_attrs["ascii"] or font_attrs["hAnsi"] or run.font.name
                if actual_symbol == expected["symbol_font_name"]:
                    continue
            if "font_size_pt" in expected:
                actual_size = round(run.font.size.pt, 1) if run.font.size else None
                expected_size = round(float(expected["font_size_pt"]), 1)
                if actual_size != expected_size:
                    issues.append(
                        {
                            "paragraph_index": paragraph_index,
                            "block_id": block.block_id,
                            "issue_type": "font_size_pt",
                            "expected": str(expected_size),
                            "actual": str(actual_size),
                            "text_preview": paragraph.text[:120],
                        }
                    )
                    break
            if "bold" in expected and bool(run.font.bold) != bool(expected["bold"]):
                issues.append(
                    {
                        "paragraph_index": paragraph_index,
                        "block_id": block.block_id,
                        "issue_type": "bold",
                        "expected": str(bool(expected["bold"])),
                        "actual": str(bool(run.font.bold)),
                        "text_preview": paragraph.text[:120],
                    }
                )
                break
            if "italic" in expected and bool(run.font.italic) != bool(expected["italic"]):
                issues.append(
                    {
                        "paragraph_index": paragraph_index,
                        "block_id": block.block_id,
                        "issue_type": "italic",
                        "expected": str(bool(expected["italic"])),
                        "actual": str(bool(run.font.italic)),
                        "text_preview": paragraph.text[:120],
                    }
                )
                break

    return {
        "docx_path": str(Path(docx_path).resolve()),
        "issue_count": len(issues),
        "issues": issues,
        "passed": len(issues) == 0,
    }
