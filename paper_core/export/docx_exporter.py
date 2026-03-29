# -*- coding: utf-8 -*-
from __future__ import annotations

import re
import unicodedata
from pathlib import Path
from typing import Dict, Optional

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.run import Run

from paper_core.canonical.models import CanonicalDocument
from paper_core.export.word_postprocessor import postprocess_docx_with_word
from paper_core.ingest.docx_markup import apply_revised_text


TABLE_CAPTION_RE = re.compile(r"^\s*(?:表|Table)\s*\d+(?:\s*[-－—]\s*\d+)*\.?", re.IGNORECASE)
FIGURE_CAPTION_RE = re.compile(r"^\s*(?:图|Fig(?:ure)?\.?)\s*\d+(?:\s*[-－—]\s*\d+)*\.?", re.IGNORECASE)
CAPTION_PREFIX_RE = re.compile(
    r"^\s*(?:(?:表|图)|(?:Table|Fig(?:ure)?\.?))\s*\d+(?:\s*[-－—]\s*\d+)*\.?\s*",
    re.IGNORECASE,
)
REFERENCE_INDEX_RE = re.compile(r"^\s*(?:\[(?P<bracket>\d+)\]|(?P<plain>\d+)\s*[.\u3001])\s*")
REFERENCE_LABEL_RE = re.compile(r"^(\[\d+\])\s+")
HEADING_STYLE_RE = re.compile(r"Heading\s+(\d+)$", re.IGNORECASE)
CAPTION_MENTION_MARKERS = (
    "给出了",
    "展示了",
    "汇总了",
    "说明了",
    "比较了",
    "对比了",
    "列出了",
    "反映了",
    "呈现了",
)


def _alignment_value(name: str) -> Optional[int]:
    lookup = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    return lookup.get(name.lower())


def _line_spacing_rule_value(name: str) -> Optional[int]:
    lookup = {
        "single": WD_LINE_SPACING.SINGLE,
        "1.5": WD_LINE_SPACING.ONE_POINT_FIVE,
        "double": WD_LINE_SPACING.DOUBLE,
        "at_least": WD_LINE_SPACING.AT_LEAST,
        "exact": WD_LINE_SPACING.EXACTLY,
        "multiple": WD_LINE_SPACING.MULTIPLE,
    }
    return lookup.get(name.lower())


def _has_profile_value(value: object) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def _resolve_float(value: object) -> Optional[float]:
    if value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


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


def _reference_text_with_tab(text: str) -> str:
    return REFERENCE_LABEL_RE.sub(r"\1\t", text, count=1)


def _heading_level(metadata: Dict[str, object] | None) -> int:
    if not metadata:
        return 0
    style_name = str(metadata.get("style_name", "")).strip()
    match = HEADING_STYLE_RE.match(style_name)
    if not match:
        return 0
    try:
        return int(match.group(1))
    except ValueError:
        return 0


def _is_true_caption(text: str) -> bool:
    stripped = text.strip()
    if not CAPTION_PREFIX_RE.match(stripped):
        return False
    suffix = CAPTION_PREFIX_RE.sub("", stripped, count=1).strip()
    if not suffix:
        return False
    if any(mark in suffix for mark in ("。", "！", "？", "；", ":", "：")):
        return False
    if any(marker in suffix for marker in CAPTION_MENTION_MARKERS):
        return False
    return True


def _block_prefixes(block_type: str, text: str, metadata: Dict[str, object] | None = None) -> list[str]:
    if block_type == "title":
        return ["title"]
    if block_type == "heading":
        level = _heading_level(metadata)
        prefixes = []
        if level > 0:
            prefixes.append(f"heading{level}")
        prefixes.append("heading")
        return prefixes
    if block_type == "caption":
        if not _is_true_caption(text):
            return ["body"]
        if TABLE_CAPTION_RE.match(text):
            return ["table_caption", "caption"]
        if FIGURE_CAPTION_RE.match(text):
            return ["figure_caption", "caption"]
        return ["caption"]
    if block_type == "reference":
        return ["reference"]
    if block_type == "formula_placeholder":
        return ["formula_placeholder", "body"]
    return ["body"]


def _resolve_format_value(
    prefixes: list[str],
    key_suffix: str,
    format_profile: Dict[str, object],
    *,
    include_global: bool = True,
) -> object | None:
    for prefix in prefixes:
        key = f"{prefix}_{key_suffix}"
        if key in format_profile and _has_profile_value(format_profile[key]):
            return format_profile[key]
    if include_global and key_suffix in format_profile and _has_profile_value(format_profile[key_suffix]):
        return format_profile[key_suffix]
    return None


def _run_prefers_symbol_font(text: str) -> bool:
    trimmed = "".join(ch for ch in text.strip() if not ch.isspace())
    if not trimmed:
        return False

    symbol_like = 0
    for char in trimmed:
        category = unicodedata.category(char)
        codepoint = ord(char)
        is_greek = 0x0370 <= codepoint <= 0x03FF
        is_math = 0x2200 <= codepoint <= 0x22FF
        if category.startswith("S") or is_greek or is_math:
            symbol_like += 1
    return symbol_like > 0 and symbol_like >= max(1, len(trimmed) // 2)


def _block_format_config(
    block_type: str,
    text: str,
    format_profile: Dict[str, object],
    metadata: Dict[str, object] | None = None,
) -> Dict[str, object]:
    config: Dict[str, object] = {}
    prefixes = _block_prefixes(block_type, text, metadata)

    for key in ("font_name", "east_asia_font_name", "symbol_font_name"):
        value = _resolve_format_value(prefixes, key, format_profile)
        if isinstance(value, str) and value.strip():
            config[key] = value.strip()

    for key in (
        "font_size_pt",
        "line_spacing",
        "line_spacing_pt",
        "space_before_pt",
        "space_after_pt",
        "first_line_indent_pt",
        "hanging_indent_pt",
        "left_indent_pt",
        "right_indent_pt",
    ):
        value = _resolve_float(_resolve_format_value(prefixes, key, format_profile))
        if value is None:
            continue
        if key == "line_spacing" and value <= 0:
            continue
        config[key] = value

    for key in ("bold", "italic"):
        value = _resolve_format_value(prefixes, key, format_profile)
        if value is not None:
            config[key] = bool(value)

    if "bold" not in config and block_type in {"title", "heading"}:
        config["bold"] = True

    alignment = _resolve_format_value(prefixes, "alignment", format_profile)
    if isinstance(alignment, str):
        align_value = _alignment_value(alignment)
        if align_value is not None:
            config["alignment"] = align_value

    line_spacing_rule = _resolve_format_value(prefixes, "line_spacing_rule", format_profile)
    if isinstance(line_spacing_rule, str):
        rule_value = _line_spacing_rule_value(line_spacing_rule)
        if rule_value is not None:
            config["line_spacing_rule"] = rule_value

    first_line_indent_chars = _resolve_float(_resolve_format_value(prefixes, "first_line_indent_chars", format_profile))
    if first_line_indent_chars is not None and "first_line_indent_pt" not in config:
        font_size_pt = float(config.get("font_size_pt", 12.0))
        config["first_line_indent_pt"] = font_size_pt * first_line_indent_chars

    return config


def _table_body_format_config(format_profile: Dict[str, object]) -> Dict[str, object]:
    config: Dict[str, object] = {}
    prefixes = ["table_body", "body"]

    for key in ("font_name", "east_asia_font_name", "symbol_font_name"):
        value = _resolve_format_value(prefixes, key, format_profile)
        if isinstance(value, str) and value.strip():
            config[key] = value.strip()

    for key in (
        "font_size_pt",
        "line_spacing",
        "line_spacing_pt",
        "space_before_pt",
        "space_after_pt",
        "first_line_indent_pt",
        "hanging_indent_pt",
        "left_indent_pt",
        "right_indent_pt",
    ):
        value = _resolve_float(_resolve_format_value(prefixes, key, format_profile))
        if value is None:
            continue
        if key == "line_spacing" and value <= 0:
            continue
        config[key] = value

    alignment = _resolve_format_value(prefixes, "alignment", format_profile)
    if isinstance(alignment, str):
        align_value = _alignment_value(alignment)
        if align_value is not None:
            config["alignment"] = align_value

    line_spacing_rule = _resolve_format_value(prefixes, "line_spacing_rule", format_profile)
    if isinstance(line_spacing_rule, str):
        rule_value = _line_spacing_rule_value(line_spacing_rule)
        if rule_value is not None:
            config["line_spacing_rule"] = rule_value

    first_line_indent_chars = _resolve_float(_resolve_format_value(prefixes, "first_line_indent_chars", format_profile))
    if first_line_indent_chars is not None and "first_line_indent_pt" not in config:
        font_size_pt = float(config.get("font_size_pt", 12.0))
        config["first_line_indent_pt"] = font_size_pt * first_line_indent_chars

    return config


def _apply_embedded_object_overrides(config: Dict[str, object], format_profile: Dict[str, object]) -> None:
    for key in (
        "line_spacing_pt",
        "space_before_pt",
        "space_after_pt",
        "first_line_indent_pt",
        "hanging_indent_pt",
        "left_indent_pt",
        "right_indent_pt",
    ):
        value = _resolve_float(_resolve_format_value(["embedded_object"], key, format_profile, include_global=False))
        if value is not None:
            config[key] = value

    alignment = _resolve_format_value(["embedded_object"], "alignment", format_profile, include_global=False)
    if isinstance(alignment, str):
        align_value = _alignment_value(alignment)
        if align_value is not None:
            config["alignment"] = align_value

    line_spacing_rule = _resolve_format_value(["embedded_object"], "line_spacing_rule", format_profile, include_global=False)
    if isinstance(line_spacing_rule, str):
        rule_value = _line_spacing_rule_value(line_spacing_rule)
        if rule_value is not None:
            config["line_spacing_rule"] = rule_value


def _set_run_font_names(run, config: Dict[str, object]) -> None:
    latin_font_name = str(config.get("font_name", "")).strip()
    east_asia_font_name = str(config.get("east_asia_font_name", "")).strip()
    symbol_font_name = str(config.get("symbol_font_name", "")).strip()
    if not latin_font_name and not east_asia_font_name and not symbol_font_name:
        return

    active_latin_name = symbol_font_name if symbol_font_name and _run_prefers_symbol_font(run.text or "") else latin_font_name
    primary_name = active_latin_name or east_asia_font_name or symbol_font_name
    if primary_name:
        run.font.name = primary_name

    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)

    if active_latin_name:
        r_fonts.set(qn("w:ascii"), active_latin_name)
        r_fonts.set(qn("w:hAnsi"), active_latin_name)
        r_fonts.set(qn("w:cs"), active_latin_name)
    elif primary_name:
        r_fonts.set(qn("w:ascii"), primary_name)
        r_fonts.set(qn("w:hAnsi"), primary_name)
        r_fonts.set(qn("w:cs"), primary_name)

    if east_asia_font_name:
        r_fonts.set(qn("w:eastAsia"), east_asia_font_name)
    elif primary_name:
        r_fonts.set(qn("w:eastAsia"), primary_name)


def _iter_visible_runs(paragraph):
    for run_element in paragraph._p.iter(qn("w:r")):
        run = Run(run_element, paragraph)
        texts = [node.text for node in run_element.iter(qn("w:t")) if getattr(node, "text", None)]
        if not texts or not "".join(texts).strip():
            continue
        yield run


def _paragraph_has_reference_field(paragraph) -> bool:
    for node in paragraph._p.iter(qn("w:instrText")):
        text = getattr(node, "text", "") or ""
        if "REF ref_bib_" in text:
            return True
    return False


def _clear_run_vertical_alignment(run) -> None:
    r_pr = getattr(run._element, "rPr", None)
    if r_pr is None:
        return
    vert_align = getattr(r_pr, "vertAlign", None)
    if vert_align is not None:
        r_pr.remove(vert_align)


def _clear_paragraph_tabs(paragraph) -> None:
    for node in list(paragraph._p.iter(qn("w:tab"))):
        parent = node.getparent()
        if parent is not None:
            parent.remove(node)


def _clear_paragraph_tab_stops(paragraph) -> None:
    p_pr = paragraph._p.pPr
    if p_pr is None:
        return
    tabs = p_pr.tabs
    if tabs is not None:
        p_pr.remove(tabs)


def _set_left_tab_stop(paragraph, position_pt: float) -> None:
    _clear_paragraph_tab_stops(paragraph)
    p_pr = paragraph._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    left_tab = OxmlElement("w:tab")
    left_tab.set(qn("w:val"), "left")
    left_tab.set(qn("w:pos"), str(int(round(position_pt * 20))))
    tabs.append(left_tab)
    p_pr.insert(0, tabs)


def _create_run_tab() -> OxmlElement:
    run = OxmlElement("w:r")
    run.append(OxmlElement("w:tab"))
    return run


def _paragraph_object_run(paragraph):
    for run in paragraph.runs:
        if any(tag in str(node.tag) for node in run._element.iter() for tag in ("object", "OLEObject", "drawing", "oMath", "oMathPara")):
            return run
    return None


def _paragraph_number_run(paragraph):
    for run in paragraph.runs:
        if (run.text or "").strip():
            return run
    return None


def _apply_formula_layout(paragraph, doc: Document) -> None:
    object_run = _paragraph_object_run(paragraph)
    number_run = _paragraph_number_run(paragraph)
    if object_run is None or number_run is None:
        return

    _clear_paragraph_tabs(paragraph)
    _clear_paragraph_tab_stops(paragraph)

    section = doc.sections[0]
    usable_width_twips = int(section.page_width.twips - section.left_margin.twips - section.right_margin.twips)
    center_pos = int(usable_width_twips / 2)
    right_pos = int(usable_width_twips)

    p_pr = paragraph._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")

    center_tab = OxmlElement("w:tab")
    center_tab.set(qn("w:val"), "center")
    center_tab.set(qn("w:pos"), str(center_pos))
    tabs.append(center_tab)

    right_tab = OxmlElement("w:tab")
    right_tab.set(qn("w:val"), "right")
    right_tab.set(qn("w:pos"), str(right_pos))
    tabs.append(right_tab)

    p_pr.insert(0, tabs)
    object_run._element.addprevious(_create_run_tab())
    number_run._element.addprevious(_create_run_tab())
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.left_indent = Pt(0)


def _numbering_part_lookup(doc: Document) -> tuple[dict[str, str], dict[tuple[str, str], dict[str, str]]]:
    numbering_part = getattr(doc.part, "numbering_part", None)
    if numbering_part is None:
        return {}, {}

    root = numbering_part.element
    num_to_abstract: dict[str, str] = {}
    level_defs: dict[tuple[str, str], dict[str, str]] = {}

    for num in root.findall(qn("w:num")):
        num_id = num.get(qn("w:numId"))
        abstract = num.find(qn("w:abstractNumId"))
        abstract_id = abstract.get(qn("w:val")) if abstract is not None else None
        if num_id and abstract_id:
            num_to_abstract[num_id] = abstract_id

    for abstract_num in root.findall(qn("w:abstractNum")):
        abstract_id = abstract_num.get(qn("w:abstractNumId"))
        if not abstract_id:
            continue
        for level in abstract_num.findall(qn("w:lvl")):
            ilvl = level.get(qn("w:ilvl"))
            if ilvl is None:
                continue
            num_fmt = level.find(qn("w:numFmt"))
            lvl_text = level.find(qn("w:lvlText"))
            start = level.find(qn("w:start"))
            level_defs[(abstract_id, ilvl)] = {
                "numFmt": num_fmt.get(qn("w:val")) if num_fmt is not None else "",
                "lvlText": lvl_text.get(qn("w:val")) if lvl_text is not None else "",
                "start": start.get(qn("w:val")) if start is not None else "1",
            }

    return num_to_abstract, level_defs


def _paragraph_numbering_info(paragraph) -> tuple[str, str] | None:
    p_pr = paragraph._p.pPr
    if p_pr is None or p_pr.numPr is None:
        return None
    num_id = p_pr.numPr.numId.val if p_pr.numPr.numId is not None else None
    ilvl = p_pr.numPr.ilvl.val if p_pr.numPr.ilvl is not None else "0"
    if num_id is None:
        return None
    return str(num_id), str(ilvl)


def _clear_paragraph_numbering(paragraph) -> None:
    p_pr = paragraph._p.pPr
    if p_pr is None or p_pr.numPr is None:
        return
    p_pr.remove(p_pr.numPr)


def _next_flattened_list_label(
    numbering_info: tuple[str, str] | None,
    numbering_maps: tuple[dict[str, str], dict[tuple[str, str], dict[str, str]]],
    numbering_state: dict[str, list[int]],
) -> str | None:
    if numbering_info is None:
        return None

    num_id, ilvl = numbering_info
    num_to_abstract, level_defs = numbering_maps
    abstract_id = num_to_abstract.get(num_id)
    if abstract_id is None:
        return None

    level_key = (abstract_id, ilvl)
    level_def = level_defs.get(level_key)
    if not level_def or level_def.get("numFmt") != "decimal":
        return None

    try:
        level_index = int(ilvl)
    except ValueError:
        return None

    counters = numbering_state.setdefault(num_id, [])
    while len(counters) <= level_index:
        counters.append(0)

    start_value = 1
    try:
        start_value = int(level_def.get("start", "1") or "1")
    except ValueError:
        start_value = 1

    if counters[level_index] == 0:
        counters[level_index] = start_value
    else:
        counters[level_index] += 1

    for idx in range(level_index + 1, len(counters)):
        counters[idx] = 0

    lvl_text = level_def.get("lvlText") or f"%{level_index + 1}."
    label = lvl_text
    for idx in range(level_index + 1):
        label = label.replace(f"%{idx + 1}", str(counters[idx]))
    label = label.strip().rstrip(".").rstrip("、").strip()
    if not label:
        return None
    return f"[{label}]"


def _strip_paragraph_layout(config: Dict[str, object]) -> Dict[str, object]:
    compact = dict(config)
    for key in (
        "alignment",
        "line_spacing",
        "line_spacing_pt",
        "line_spacing_rule",
        "space_before_pt",
        "space_after_pt",
        "first_line_indent_pt",
        "hanging_indent_pt",
        "left_indent_pt",
        "right_indent_pt",
    ):
        compact.pop(key, None)
    return compact


def _iter_table_paragraphs(doc: Document):
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    yield paragraph


def _apply_table_formatting(doc: Document, format_profile: Dict[str, object]) -> None:
    config = _table_body_format_config(format_profile)
    if not config:
        return

    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for paragraph in cell.paragraphs:
                    if not paragraph.text.strip():
                        continue
                    _clear_paragraph_tabs(paragraph)
                    _apply_run_formatting(paragraph, config, apply_paragraph=True)


def _apply_paragraph_formatting(paragraph, config: Dict[str, object]) -> None:
    if "alignment" in config:
        paragraph.alignment = config["alignment"]

    paragraph_format = paragraph.paragraph_format
    if "line_spacing_rule" in config:
        paragraph_format.line_spacing_rule = config["line_spacing_rule"]
    if "line_spacing_pt" in config:
        paragraph_format.line_spacing = Pt(float(config["line_spacing_pt"]))
    elif "line_spacing" in config:
        paragraph_format.line_spacing = config["line_spacing"]
    if "space_before_pt" in config:
        paragraph_format.space_before = Pt(float(config["space_before_pt"]))
    if "space_after_pt" in config:
        paragraph_format.space_after = Pt(float(config["space_after_pt"]))
    if "first_line_indent_pt" in config:
        paragraph_format.first_line_indent = Pt(float(config["first_line_indent_pt"]))
    if "hanging_indent_pt" in config:
        paragraph_format.first_line_indent = Pt(-float(config["hanging_indent_pt"]))
    if "left_indent_pt" in config:
        paragraph_format.left_indent = Pt(float(config["left_indent_pt"]))
    if "right_indent_pt" in config:
        paragraph_format.right_indent = Pt(float(config["right_indent_pt"]))


def _apply_run_formatting(paragraph, config: Dict[str, object], *, apply_paragraph: bool = True) -> None:
    clear_vert_align = _paragraph_has_reference_field(paragraph)
    if not config and not clear_vert_align:
        return

    if config and apply_paragraph:
        _apply_paragraph_formatting(paragraph, config)

    for run in _iter_visible_runs(paragraph):
        if config:
            _set_run_font_names(run, config)
            if "font_size_pt" in config:
                run.font.size = Pt(float(config["font_size_pt"]))
            if "bold" in config:
                run.font.bold = bool(config["bold"])
            if "italic" in config:
                run.font.italic = bool(config["italic"])
        if clear_vert_align:
            _clear_run_vertical_alignment(run)


def _apply_document_formatting(doc: Document, format_profile: Dict[str, object]) -> None:
    if not format_profile:
        return

    global_page_margin = _resolve_float(format_profile.get("page_margin_cm"))
    top_margin = _resolve_float(format_profile.get("page_margin_top_cm", global_page_margin))
    bottom_margin = _resolve_float(format_profile.get("page_margin_bottom_cm", global_page_margin))
    left_margin = _resolve_float(format_profile.get("page_margin_left_cm", global_page_margin))
    right_margin = _resolve_float(format_profile.get("page_margin_right_cm", global_page_margin))

    for section in doc.sections:
        if top_margin is not None:
            section.top_margin = Cm(top_margin)
        if bottom_margin is not None:
            section.bottom_margin = Cm(bottom_margin)
        if left_margin is not None:
            section.left_margin = Cm(left_margin)
        if right_margin is not None:
            section.right_margin = Cm(right_margin)


def export_canonical_to_docx(
    canonical_doc: CanonicalDocument,
    output_path: str,
    format_profile: Optional[Dict[str, object]] = None,
) -> str:
    source_docx = canonical_doc.source_docx
    if not source_docx:
        raise FileNotFoundError("CanonicalDocument missing source_docx, cannot export docx.")

    doc = Document(source_docx)
    block_map = {}
    for block in canonical_doc.blocks:
        paragraph_index = int(block.metadata.get("paragraph_index", block.order_index))
        block_map[paragraph_index] = block

    if len(doc.paragraphs) != len(block_map):
        raise RuntimeError("Export failed: source docx paragraph count does not match canonical block count.")

    active_profile = format_profile or {}
    _apply_document_formatting(doc, active_profile)
    numbering_maps = _numbering_part_lookup(doc)
    numbering_state: dict[str, list[int]] = {}

    for paragraph_index, block in block_map.items():
        paragraph = doc.paragraphs[paragraph_index]
        display_text = block.text

        if block.block_type == "reference":
            display_text = _reference_text_with_tab(_normalize_reference_text(display_text))

        numbering_info = _paragraph_numbering_info(paragraph)
        flattened_label = _next_flattened_list_label(numbering_info, numbering_maps, numbering_state)
        if flattened_label:
            display_text = f"{flattened_label} {display_text}".strip()
            _clear_paragraph_numbering(paragraph)

        if flattened_label or block.block_type in {"reference", "formula_placeholder"}:
            _clear_paragraph_tabs(paragraph)

        apply_revised_text(paragraph, display_text)
        config = _block_format_config(block.block_type, display_text, active_profile, metadata=block.metadata)

        if flattened_label:
            config["first_line_indent_pt"] = 0.0
            config["left_indent_pt"] = 0.0
            config["alignment"] = WD_ALIGN_PARAGRAPH.LEFT

        if block.block_type == "reference":
            config["alignment"] = WD_ALIGN_PARAGRAPH.LEFT

        if bool(block.metadata.get("has_embedded_objects")):
            _apply_embedded_object_overrides(config, active_profile)

        _apply_run_formatting(
            paragraph,
            config,
        )
        if block.block_type == "reference":
            _set_left_tab_stop(paragraph, float(config.get("left_indent_pt", 24.0)))
        if block.block_type == "formula_placeholder" and bool(block.metadata.get("has_embedded_objects")):
            _apply_formula_layout(paragraph, doc)

    _apply_table_formatting(doc, active_profile)

    target = Path(output_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(target))
    if active_profile:
        try:
            postprocess_docx_with_word(str(target), canonical_doc, active_profile)
        except Exception:
            pass
    return str(target.resolve())
