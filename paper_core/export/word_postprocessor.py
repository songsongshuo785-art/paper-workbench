# -*- coding: utf-8 -*-
from __future__ import annotations

import re
import time
from pathlib import Path
from typing import Dict

from paper_core.canonical.models import CanonicalDocument


REFERENCE_INDEX_RE = re.compile(r"^\s*(?:\[(?P<bracket>\d+)\]|(?P<plain>\d+)\s*[.\u3001])\s*")
REFERENCE_LINE_RE = re.compile(r"^\[\d+\]")
FORMULA_NUMBER_RE = re.compile(r"\(\d+\)")
REFERENCE_HEADINGS = {"参考文献", "references"}


def postprocess_docx_with_word(
    docx_path: str,
    canonical_doc: CanonicalDocument,
    format_profile: Dict[str, object],
) -> Dict[str, object]:
    if not bool(format_profile.get("word_postprocess_if_available")):
        return {"applied": False, "reason": "disabled"}

    try:
        import win32com.client as win32
        from win32com.client import constants
    except ImportError:
        return {"applied": False, "reason": "word_com_unavailable"}

    path = str(Path(docx_path).resolve())
    try:
        word = win32.gencache.EnsureDispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
    except Exception:
        return {"applied": False, "reason": "word_open_failed"}

    doc = None
    for _ in range(5):
        try:
            doc = word.Documents.Open(path)
            break
        except Exception:
            time.sleep(0.5)

    if doc is None:
        word.Quit()
        return {"applied": False, "reason": "word_open_failed"}
    try:
        heading_count = 0
        reference_count = 0
        formula_count = 0
        errors: dict[str, str] = {}

        try:
            heading_count = _apply_title_and_heading_layout(doc, canonical_doc, format_profile)
        except Exception as exc:
            errors["heading"] = str(exc)

        try:
            reference_count = _apply_reference_layout(doc, canonical_doc, format_profile)
        except Exception as exc:
            errors["reference"] = str(exc)

        try:
            formula_count = _apply_formula_layout(doc, canonical_doc, format_profile, constants)
        except Exception as exc:
            errors["formula"] = str(exc)

        applied = bool(heading_count or reference_count or formula_count)
        if applied:
            try:
                doc.Save()
            except Exception as exc:
                errors["save"] = str(exc)

        result = {
            "applied": applied,
            "heading_count": heading_count,
            "reference_count": reference_count,
            "formula_count": formula_count,
        }
        if errors:
            result["errors"] = errors
        if not applied and errors:
            result["reason"] = "word_processing_failed"
        return result
    finally:
        try:
            try:
                doc.Close(False)
            except Exception:
                pass
        finally:
            try:
                word.Quit()
            except Exception:
                pass


def _apply_reference_layout(doc, canonical_doc: CanonicalDocument, format_profile: Dict[str, object]) -> int:
    left_indent_pt = _profile_float(format_profile, "reference_left_indent_pt", 24.0)
    hanging_indent_pt = _profile_float(format_profile, "reference_hanging_indent_pt", left_indent_pt)
    left_indent_chars = _profile_float(format_profile, "reference_left_indent_chars", 0.0)
    first_line_indent_chars = _profile_float(format_profile, "reference_first_line_indent_chars", 0.0)
    word_reference_lookup: dict[str, list[int]] = {}
    start_index = _find_reference_heading_index(doc)
    paragraph_total = int(_call_with_retry(lambda: doc.Paragraphs.Count))
    for paragraph_index in range(start_index, paragraph_total + 1):
        text = _call_with_retry(lambda idx=paragraph_index: doc.Paragraphs(idx).Range.Text).replace("\r", "")
        normalized = _normalize_reference_text(text)
        if REFERENCE_LINE_RE.match(normalized):
            word_reference_lookup.setdefault(normalized, []).append(paragraph_index)

    applied = 0

    for block in canonical_doc.blocks:
        if block.block_type != "reference":
            continue
        normalized = _normalize_reference_text(block.text)
        paragraph_matches = word_reference_lookup.get(normalized)
        if not paragraph_matches:
            continue
        paragraph_index = paragraph_matches.pop(0)
        try:
            changed = _call_with_retry(
                lambda idx=paragraph_index: _apply_reference_paragraph(
                    doc.Paragraphs(idx),
                    left_indent_pt,
                    hanging_indent_pt,
                    left_indent_chars,
                    first_line_indent_chars,
                )
            )
        except Exception:
            continue
        if changed:
            applied += 1

    return applied


def _apply_title_and_heading_layout(doc, canonical_doc: CanonicalDocument, format_profile: Dict[str, object]) -> int:
    applied = 0
    for block in canonical_doc.blocks:
        if block.block_type not in {"title", "heading"}:
            continue
        metadata = block.metadata or {}
        paragraph_index = metadata.get("paragraph_index")
        if paragraph_index is None:
            continue
        try:
            changed = _call_with_retry(
                lambda idx=int(paragraph_index) + 1, current_block=block: _apply_heading_like_paragraph(
                    doc.Paragraphs(idx),
                    current_block.block_type,
                    format_profile,
                    metadata,
                )
            )
        except Exception:
            continue
        if changed:
            applied += 1
    return applied


def _apply_formula_layout(doc, canonical_doc: CanonicalDocument, format_profile: Dict[str, object], constants) -> int:
    if str(format_profile.get("formula_word_layout", "")).strip().lower() != "borderless_table":
        return 0

    formula_matches: list[tuple[int, str]] = []
    word_formula_lookup: dict[str, int] = {}
    paragraph_total = int(_call_with_retry(lambda: doc.Paragraphs.Count))
    for paragraph_index in range(1, paragraph_total + 1):
        paragraph = _call_with_retry(lambda idx=paragraph_index: doc.Paragraphs(idx))
        text = _call_with_retry(lambda p=paragraph: p.Range.Text).replace("\r", "")
        match = FORMULA_NUMBER_RE.search(text)
        inline_count = int(_call_with_retry(lambda p=paragraph: p.Range.InlineShapes.Count))
        if match is None or inline_count != 1:
            continue
        label = match.group(0)
        word_formula_lookup.setdefault(label, paragraph_index)

    for block in canonical_doc.blocks:
        if block.block_type != "formula_placeholder":
            continue
        label = block.text.strip()
        paragraph_index = word_formula_lookup.get(label)
        if paragraph_index is None:
            continue
        formula_matches.append((paragraph_index, label))

    usable_width = float(doc.PageSetup.PageWidth - doc.PageSetup.LeftMargin - doc.PageSetup.RightMargin)
    side_width_pt = _profile_float(format_profile, "formula_side_cell_width_pt", 72.0)
    side_width_pt = min(side_width_pt, max(36.0, usable_width / 4))
    middle_width_pt = max(usable_width - side_width_pt * 2, usable_width / 2)
    line_spacing_pt = _profile_float(format_profile, "formula_placeholder_line_spacing_pt", 20.0)
    body_font_name = str(format_profile.get("body_font_name", "")).strip()
    east_asia_font_name = str(format_profile.get("body_east_asia_font_name", "")).strip()
    body_font_size = _profile_float(format_profile, "body_font_size_pt", 12.0)
    applied = 0

    for paragraph_index, label in sorted(formula_matches, reverse=True):
        try:
            changed = _call_with_retry(
                lambda idx=paragraph_index, value=label: _apply_formula_paragraph(
                    doc,
                    idx,
                    value,
                    constants,
                    side_width_pt,
                    middle_width_pt,
                    line_spacing_pt,
                    body_font_name,
                    east_asia_font_name,
                    body_font_size,
                )
            )
        except Exception:
            continue
        if changed:
            applied += 1

    return applied


def _profile_float(format_profile: Dict[str, object], key: str, default: float) -> float:
    value = format_profile.get(key, default)
    try:
        return float(value)
    except (TypeError, ValueError):
        return float(default)


def _normalize_reference_text(text: str) -> str:
    cleaned = text.strip().replace("\t", " ")
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    match = REFERENCE_INDEX_RE.match(cleaned)
    if not match:
        return cleaned
    index = match.group("bracket") or match.group("plain") or ""
    remainder = cleaned[match.end() :].strip()
    if not index:
        return cleaned
    return f"[{index}] {remainder}".strip()


def _find_reference_heading_index(doc) -> int:
    paragraph_total = int(_call_with_retry(lambda: doc.Paragraphs.Count))
    for paragraph_index in range(1, paragraph_total + 1):
        text = _call_with_retry(lambda idx=paragraph_index: doc.Paragraphs(idx).Range.Text).replace("\r", "").strip()
        normalized = re.sub(r"\s+", "", text or "").strip().lower()
        if normalized in REFERENCE_HEADINGS:
            return paragraph_index + 1
    return 1


def _apply_reference_paragraph(
    paragraph,
    left_indent_pt: float,
    hanging_indent_pt: float,
    left_indent_chars: float,
    first_line_indent_chars: float,
) -> bool:
    pf = paragraph.Range.ParagraphFormat
    pf.Alignment = 0
    pf.TabStops.ClearAll()
    pf.CharacterUnitLeftIndent = 0
    pf.CharacterUnitFirstLineIndent = 0

    if left_indent_chars or first_line_indent_chars:
        pf.CharacterUnitLeftIndent = left_indent_chars
        pf.CharacterUnitFirstLineIndent = first_line_indent_chars
        tab_position = max(float(pf.LeftIndent), left_indent_pt)
    else:
        pf.LeftIndent = left_indent_pt
        pf.FirstLineIndent = -hanging_indent_pt
        tab_position = left_indent_pt

    pf.TabStops.Add(Position=tab_position)
    return True


def _apply_heading_like_paragraph(paragraph, block_type: str, format_profile: Dict[str, object], metadata: Dict[str, object]) -> bool:
    level = _heading_level(metadata) if block_type == "heading" else 0
    prefixes = ["title"] if block_type == "title" else ([f"heading{level}", "heading"] if level > 0 else ["heading"])
    alignment_value = _alignment_from_profile(prefixes, format_profile, 1 if block_type == "title" else 0)
    left_indent_pt = _profile_float_from_prefixes(format_profile, prefixes, "left_indent_pt", 0.0)
    first_line_indent_pt = _profile_float_from_prefixes(format_profile, prefixes, "first_line_indent_pt", 0.0)

    pf = paragraph.Range.ParagraphFormat
    pf.Alignment = alignment_value
    pf.TabStops.ClearAll()
    pf.CharacterUnitLeftIndent = 0
    pf.CharacterUnitFirstLineIndent = 0
    pf.LeftIndent = left_indent_pt
    pf.FirstLineIndent = first_line_indent_pt
    return True


def _profile_float_from_prefixes(format_profile: Dict[str, object], prefixes: list[str], suffix: str, default: float) -> float:
    for prefix in prefixes:
        key = f"{prefix}_{suffix}"
        if key in format_profile:
            try:
                return float(format_profile[key])
            except (TypeError, ValueError):
                continue
    return float(default)


def _alignment_from_profile(prefixes: list[str], format_profile: Dict[str, object], default: int) -> int:
    value = ""
    for prefix in prefixes:
        key = f"{prefix}_alignment"
        if key in format_profile and str(format_profile[key]).strip():
            value = str(format_profile[key]).strip().lower()
            break
    return {
        "left": 0,
        "center": 1,
        "right": 2,
        "justify": 3,
        "distributed": 4,
    }.get(value, int(default))


def _heading_level(metadata: Dict[str, object]) -> int:
    style_name = str((metadata or {}).get("style_name", "")).strip().lower()
    if style_name.startswith("heading "):
        suffix = style_name.replace("heading ", "", 1).strip()
        try:
            return int(suffix)
        except ValueError:
            return 0
    return 0


def _apply_formula_paragraph(
    doc,
    paragraph_index: int,
    label: str,
    constants,
    side_width_pt: float,
    middle_width_pt: float,
    line_spacing_pt: float,
    body_font_name: str,
    east_asia_font_name: str,
    body_font_size: float,
) -> bool:
    paragraph = doc.Paragraphs(paragraph_index)
    if paragraph.Range.InlineShapes.Count != 1:
        return False
    try:
        if paragraph.Range.Information(constants.wdWithInTable):
            return False
    except Exception:
        return False

    paragraph.Range.InlineShapes(1).Range.Cut()
    paragraph.Range.Text = ""
    table = doc.Tables.Add(paragraph.Range, 1, 3)
    table.AllowAutoFit = False
    table.LeftPadding = 0
    table.RightPadding = 0
    table.TopPadding = 0
    table.BottomPadding = 0
    table.Borders.Enable = False
    for border_index in range(1, 7):
        table.Borders(border_index).LineStyle = constants.wdLineStyleNone

    row = table.Rows(1)
    row.AllowBreakAcrossPages = False
    row.HeightRule = constants.wdRowHeightAtLeast
    row.Height = line_spacing_pt

    table.Cell(1, 1).Width = side_width_pt
    table.Cell(1, 2).Width = middle_width_pt
    table.Cell(1, 3).Width = side_width_pt

    for cell_index in range(1, 4):
        cell = table.Cell(1, cell_index)
        cell.VerticalAlignment = constants.wdCellAlignVerticalCenter
        cell.Range.ParagraphFormat.LeftIndent = 0
        cell.Range.ParagraphFormat.FirstLineIndent = 0
        cell.Range.ParagraphFormat.SpaceBefore = 0
        cell.Range.ParagraphFormat.SpaceAfter = 0
        cell.Range.ParagraphFormat.LineSpacingRule = constants.wdLineSpaceAtLeast
        cell.Range.ParagraphFormat.LineSpacing = line_spacing_pt

    formula_cell = table.Cell(1, 2)
    formula_cell.Range.Paste()
    formula_cell.Range.ParagraphFormat.Alignment = constants.wdAlignParagraphCenter

    number_cell = table.Cell(1, 3)
    number_cell.Range.Text = label
    number_cell.Range.ParagraphFormat.Alignment = constants.wdAlignParagraphRight
    if body_font_name:
        number_cell.Range.Font.Name = body_font_name
    if east_asia_font_name:
        number_cell.Range.Font.NameFarEast = east_asia_font_name
    if body_font_size > 0:
        number_cell.Range.Font.Size = body_font_size
    return True


def _call_with_retry(action, attempts: int = 6, delay: float = 0.3):
    last_error = None
    for _ in range(attempts):
        try:
            return action()
        except Exception as exc:
            last_error = exc
            time.sleep(delay)
    if last_error is not None:
        raise last_error
    raise RuntimeError("COM action failed without an exception.")
