# -*- coding: utf-8 -*-
from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List

from docx import Document

from paper_core.canonical.models import CanonicalBlock, CanonicalDocument, SectionNode
from paper_core.ingest.docx_markup import analyze_paragraph_markup


FORMULA_RE = re.compile(r"^\(\d+\)$")
CAPTION_RE = re.compile(r"^\s*(?:表|图|Table\b|Fig(?:ure)?\.)\s*\d", re.IGNORECASE)
DOCX_CANONICAL_PARSER_VERSION = "paper_core-docx-canonical-0.3"


def _sha1_text(text: str) -> str:
    return hashlib.sha1(text.encode("utf-8")).hexdigest()


@dataclass
class ParagraphView:
    index: int
    style_name: str
    section_path: str
    text: str
    visible_text: str
    is_heading: bool
    is_formula_placeholder: bool
    has_numbering_list: bool
    in_references: bool
    protected_tokens: List[Dict[str, str]]
    bookmarks: List[Dict[str, str]]
    embedded_objects: List[Dict[str, str]]
    has_word_fields: bool
    has_embedded_objects: bool
    field_count: int
    embedded_object_count: int


@dataclass
class IngestedDocx:
    doc: Document
    paragraphs: List[ParagraphView]
    heading_lines: List[str]
    formula_lines: List[str]


def _update_section_stack(section_stack: List[str], style_name: str, text: str) -> List[str]:
    if not style_name.startswith("Heading"):
        return section_stack
    try:
        level = int(style_name.split()[-1])
    except Exception:
        level = 1
    trimmed = list(section_stack[: max(level - 1, 0)])
    trimmed.append(text.strip())
    return trimmed


def load_docx(path: str) -> IngestedDocx:
    doc = Document(path)
    paragraphs: List[ParagraphView] = []
    heading_lines: List[str] = []
    formula_lines: List[str] = []
    section_stack: List[str] = []
    in_references = False
    for index, paragraph in enumerate(doc.paragraphs):
        markup = analyze_paragraph_markup(paragraph)
        text = markup.tokenized_text or paragraph.text.strip()
        style_name = paragraph.style.name or ""
        is_heading = style_name.startswith("Heading")
        has_numbering_list = bool(paragraph._p.pPr is not None and paragraph._p.pPr.numPr is not None)
        if is_heading:
            section_stack = _update_section_stack(section_stack, style_name, text)
            heading_lines.append(text)
            if text == "参考文献":
                in_references = True
        is_formula_placeholder = bool(FORMULA_RE.match(text))
        if is_formula_placeholder:
            formula_lines.append(text)
        paragraphs.append(
            ParagraphView(
                index=index,
                style_name=style_name,
                section_path=" > ".join(section_stack),
                text=text,
                visible_text=markup.visible_text,
                is_heading=is_heading,
                is_formula_placeholder=is_formula_placeholder,
                has_numbering_list=has_numbering_list,
                in_references=in_references,
                protected_tokens=markup.protected_tokens,
                bookmarks=markup.bookmarks,
                embedded_objects=markup.embedded_objects,
                has_word_fields=markup.has_word_fields,
                has_embedded_objects=markup.has_embedded_objects,
                field_count=markup.field_count,
                embedded_object_count=markup.embedded_object_count,
            )
        )
    return IngestedDocx(
        doc=doc,
        paragraphs=paragraphs,
        heading_lines=heading_lines,
        formula_lines=formula_lines,
    )


def load_docx_canonical(path: str, artifact_id: str = "") -> CanonicalDocument:
    ingested = load_docx(path)
    source_path = str(Path(path).resolve())

    root_section = SectionNode(
        section_id="section_root",
        parent_section_id="",
        section_title="ROOT",
        section_path="ROOT",
        order_index=0,
        level=0,
    )
    sections: List[SectionNode] = [root_section]
    section_lookup: Dict[str, SectionNode] = {root_section.section_id: root_section}
    section_stack: List[SectionNode] = [root_section]
    heading_counters: List[int] = []
    references: List[str] = []
    figures: List[str] = []
    tables: List[str] = []
    blocks: List[CanonicalBlock] = []
    title = ""

    for paragraph in ingested.paragraphs:
        style_name = paragraph.style_name or ""
        text = paragraph.text
        is_heading = paragraph.is_heading
        current_section = section_stack[-1]

        if is_heading:
            try:
                level = int(style_name.split()[-1])
            except Exception:
                level = 1
            level = max(level, 1)
            while len(heading_counters) < level:
                heading_counters.append(0)
            heading_counters = heading_counters[:level]
            heading_counters[level - 1] += 1
            for index in range(level, len(heading_counters)):
                heading_counters[index] = 0
            structural_key = ".".join(str(number) for number in heading_counters if number)
            expected_parent_depth = max(level - 1, 0)
            if len(section_stack) - 1 < expected_parent_depth:
                level = len(section_stack)
                expected_parent_depth = max(level - 1, 0)
                structural_key = ".".join(str(number) for number in heading_counters[:level] if number)
            parent_section = section_stack[expected_parent_depth] if expected_parent_depth < len(section_stack) else root_section
            section_id = f"section_{_sha1_text(f'{structural_key}|{parent_section.section_id}')[:12]}"
            section_path = paragraph.text if parent_section.section_id == root_section.section_id else f"{parent_section.section_path} > {paragraph.text}"
            node = SectionNode(
                section_id=section_id,
                parent_section_id=parent_section.section_id,
                section_title=paragraph.text,
                section_path=section_path,
                order_index=len(sections),
                level=level,
            )
            sections.append(node)
            section_lookup[node.section_id] = node
            section_lookup[parent_section.section_id].child_section_ids.append(node.section_id)
            if len(section_stack) >= level:
                section_stack = section_stack[:level]
            section_stack.append(node)
            current_section = node

        block_type = "paragraph"
        if paragraph.index == 0:
            block_type = "title"
            if text:
                title = text
        elif is_heading:
            block_type = "heading"
        elif paragraph.is_formula_placeholder:
            block_type = "formula_placeholder"
        elif paragraph.in_references:
            block_type = "reference"
        elif CAPTION_RE.match(text):
            block_type = "caption"

        block = CanonicalBlock(
            block_id=f"block_{paragraph.index:04d}_{_sha1_text(style_name + '|' + text)[:8]}",
            block_type=block_type,
            text=text,
            anchor={
                "anchor_type": "docx_paragraph",
                "paragraph_id": f"p{paragraph.index}",
                "source_path": source_path,
            },
            parent_section_id=current_section.section_id,
            order_index=paragraph.index,
            metadata={
                "style_name": style_name,
                "paragraph_index": paragraph.index,
                "section_path": current_section.section_path,
                "section_title": current_section.section_title,
                "is_heading": is_heading,
                "is_formula_placeholder": paragraph.is_formula_placeholder,
                "has_numbering_list": paragraph.has_numbering_list,
                "in_references": paragraph.in_references,
                "visible_text": paragraph.visible_text,
                "protected_tokens": [dict(item) for item in paragraph.protected_tokens],
                "bookmarks": [dict(item) for item in paragraph.bookmarks],
                "embedded_objects": [dict(item) for item in paragraph.embedded_objects],
                "has_word_fields": paragraph.has_word_fields,
                "has_embedded_objects": paragraph.has_embedded_objects,
                "field_count": paragraph.field_count,
                "embedded_object_count": paragraph.embedded_object_count,
            },
        )
        blocks.append(block)
        current_section.block_ids.append(block.block_id)
        if block.block_type == "reference":
            references.append(block.block_id)
        elif block.block_type == "caption":
            if re.match(r"^\s*(?:图|Fig(?:ure)?\.)", text, flags=re.IGNORECASE):
                figures.append(block.block_id)
            elif re.match(r"^\s*(?:表|Table\b)", text, flags=re.IGNORECASE):
                tables.append(block.block_id)

    outline = [section.section_title for section in sections if section.section_id != root_section.section_id]
    return CanonicalDocument(
        doc_id=f"doc_{_sha1_text(source_path)[:12]}",
        artifact_id=artifact_id,
        title=title,
        outline=outline,
        blocks=blocks,
        sections=sections,
        source_docx=source_path,
        references=references,
        figures=figures,
        tables=tables,
        crossrefs=[],
        metadata={"paragraph_count": len(blocks), "parser_version": DOCX_CANONICAL_PARSER_VERSION},
    )
