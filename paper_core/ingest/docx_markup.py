# -*- coding: utf-8 -*-
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml.etree import QName


TEXT_TAG = qn("w:t")
RUN_TAG = qn("w:r")
HYPERLINK_TAG = qn("w:hyperlink")
FLDCHAR_TAG = qn("w:fldChar")
INSTRTEXT_TAG = qn("w:instrText")
FLDCHAR_TYPE = qn("w:fldCharType")


def _local_name(element: object) -> str:
    try:
        return QName(element).localname  # type: ignore[arg-type]
    except Exception:
        return ""


def _descendants(element: object) -> List[object]:
    return list(getattr(element, "iter", lambda: [])())


def _has_descendant_named(element: object, names: set[str]) -> bool:
    return any(_local_name(node) in names for node in _descendants(element))


def _text_nodes(element: object) -> List[object]:
    return [node for node in _descendants(element) if _local_name(node) == "t"]


def _visible_text(element: object) -> str:
    return "".join((getattr(node, "text", "") or "") for node in _text_nodes(element))


def _run_has_object(run_element: object) -> bool:
    return _has_descendant_named(run_element, {"object", "OLEObject", "pict", "drawing", "oMath", "oMathPara"})


def _run_has_field_markup(run_element: object) -> bool:
    return _has_descendant_named(run_element, {"fldChar", "instrText"})


def _run_is_editable_text(run_element: object) -> bool:
    return bool(_text_nodes(run_element)) and not _run_has_object(run_element) and not _run_has_field_markup(run_element)


@dataclass
class EditableSlot:
    text_nodes: List[object] = field(default_factory=list)


@dataclass
class Segment:
    kind: str
    slot_index: int = -1
    token: str = ""


@dataclass
class ParagraphMarkup:
    tokenized_text: str
    visible_text: str
    protected_tokens: List[Dict[str, str]]
    bookmarks: List[Dict[str, str]]
    embedded_objects: List[Dict[str, str]]
    has_word_fields: bool
    has_embedded_objects: bool
    field_count: int
    embedded_object_count: int

    def to_metadata(self) -> Dict[str, object]:
        return {
            "tokenized_text": self.tokenized_text,
            "visible_text": self.visible_text,
            "protected_tokens": [dict(item) for item in self.protected_tokens],
            "bookmarks": [dict(item) for item in self.bookmarks],
            "embedded_objects": [dict(item) for item in self.embedded_objects],
            "has_word_fields": self.has_word_fields,
            "has_embedded_objects": self.has_embedded_objects,
            "field_count": self.field_count,
            "embedded_object_count": self.embedded_object_count,
        }


@dataclass
class ParagraphRuntime(ParagraphMarkup):
    slots: List[EditableSlot] = field(default_factory=list)
    segments: List[Segment] = field(default_factory=list)


def analyze_paragraph_markup(paragraph: Paragraph) -> ParagraphMarkup:
    runtime = analyze_paragraph_runtime(paragraph)
    return ParagraphMarkup(
        tokenized_text=runtime.tokenized_text,
        visible_text=runtime.visible_text,
        protected_tokens=[dict(item) for item in runtime.protected_tokens],
        bookmarks=[dict(item) for item in runtime.bookmarks],
        embedded_objects=[dict(item) for item in runtime.embedded_objects],
        has_word_fields=runtime.has_word_fields,
        has_embedded_objects=runtime.has_embedded_objects,
        field_count=runtime.field_count,
        embedded_object_count=runtime.embedded_object_count,
    )


def analyze_paragraph_runtime(paragraph: Paragraph) -> ParagraphRuntime:
    slots: List[EditableSlot] = [EditableSlot()]
    segments: List[Segment] = [Segment(kind="slot", slot_index=0)]
    protected_tokens: List[Dict[str, str]] = []
    bookmarks: List[Dict[str, str]] = []
    embedded_objects: List[Dict[str, str]] = []
    visible_text = paragraph.text.strip()
    field_count = 0
    embedded_object_count = 0
    has_word_fields = False
    has_embedded_objects = False

    def _append_token(kind: str, token_label: str, visible: str, extra: Dict[str, str] | None = None) -> None:
        token = f"[[{token_label}_{len(protected_tokens) + 1}]]"
        entry = {"token": token, "kind": kind, "visible_text": visible}
        if extra:
            entry.update(extra)
        protected_tokens.append(entry)
        segments.append(Segment(kind="token", token=token))
        slots.append(EditableSlot())
        segments.append(Segment(kind="slot", slot_index=len(slots) - 1))

    in_field = False
    field_nodes: List[object] = []

    for child in list(paragraph._p):
        child_name = _local_name(child)

        if child_name == "bookmarkStart":
            bookmarks.append(
                {
                    "name": getattr(child, "get", lambda *_: "")(qn("w:name")) or "",
                    "id": getattr(child, "get", lambda *_: "")(qn("w:id")) or "",
                }
            )
            continue

        if child_name == "hyperlink":
            hyperlink_text = _visible_text(child)
            if hyperlink_text:
                _append_token("hyperlink", "WORD_LINK", hyperlink_text)
            continue

        if child_name != "r":
            continue

        fld_char_elements = [node for node in _descendants(child) if _local_name(node) == "fldChar"]
        fld_char_types = [(getattr(node, "get", lambda *_: "")(FLDCHAR_TYPE) or "").lower() for node in fld_char_elements]

        if in_field:
            field_nodes.append(child)
            if _run_has_object(child):
                embedded_object_count += 1
                has_embedded_objects = True
            if "end" in fld_char_types:
                field_text = "".join(_visible_text(node) for node in field_nodes)
                instructions = [(_visible_text(node) or "").strip() for node in field_nodes if _run_has_field_markup(node)]
                _append_token(
                    "word_field",
                    "WORD_FIELD",
                    field_text,
                    extra={"instruction": " ".join(item for item in instructions if item).strip()},
                )
                field_count += 1
                has_word_fields = True
                in_field = False
                field_nodes = []
            continue

        if "begin" in fld_char_types or _run_has_field_markup(child):
            in_field = True
            field_nodes = [child]
            if "end" in fld_char_types:
                field_text = "".join(_visible_text(node) for node in field_nodes)
                instructions = [(_visible_text(node) or "").strip() for node in field_nodes if _run_has_field_markup(node)]
                _append_token(
                    "word_field",
                    "WORD_FIELD",
                    field_text,
                    extra={"instruction": " ".join(item for item in instructions if item).strip()},
                )
                field_count += 1
                has_word_fields = True
                in_field = False
                field_nodes = []
            continue

        if _run_has_object(child):
            embedded_object_count += 1
            has_embedded_objects = True
            object_info = {"prog_id": "", "relationship_id": "", "shape_id": ""}
            for node in _descendants(child):
                if _local_name(node) == "OLEObject":
                    object_info = {
                        "prog_id": getattr(node, "get", lambda *_: "")("ProgID") or "",
                        "relationship_id": getattr(node, "get", lambda *_: "")(qn("r:id")) or "",
                        "shape_id": getattr(node, "get", lambda *_: "")("ShapeID") or "",
                    }
                    break
            embedded_objects.append(object_info)
            continue

        if _run_is_editable_text(child):
            slots[-1].text_nodes.extend(_text_nodes(child))

    tokenized_parts: List[str] = []
    for segment in segments:
        if segment.kind == "slot":
            slot = slots[segment.slot_index]
            tokenized_parts.append("".join((getattr(node, "text", "") or "") for node in slot.text_nodes))
        elif segment.kind == "token":
            tokenized_parts.append(segment.token)

    return ParagraphRuntime(
        tokenized_text="".join(tokenized_parts).strip(),
        visible_text=visible_text,
        protected_tokens=protected_tokens,
        bookmarks=bookmarks,
        embedded_objects=embedded_objects,
        has_word_fields=has_word_fields,
        has_embedded_objects=has_embedded_objects,
        field_count=field_count,
        embedded_object_count=embedded_object_count,
        slots=slots,
        segments=segments,
    )


def apply_revised_text(paragraph: Paragraph, revised_text: str) -> None:
    runtime = analyze_paragraph_runtime(paragraph)
    normalized_text = revised_text
    for item in runtime.protected_tokens:
        token = item["token"]
        visible_text = item["visible_text"]
        if token in normalized_text:
            continue
        if visible_text:
            before, separator, after = normalized_text.partition(visible_text)
            if separator:
                normalized_text = before + token + after
                continue
        raise ValueError(f"Missing protected token in revised text: {token}")

    token_order = [segment.token for segment in runtime.segments if segment.kind == "token"]
    slot_segments = [segment for segment in runtime.segments if segment.kind == "slot"]

    pieces: List[str] = []
    remaining = normalized_text
    for token in token_order:
        before, separator, after = remaining.partition(token)
        if not separator:
            raise ValueError(f"Missing protected token in revised text: {token}")
        pieces.append(before)
        remaining = after
    pieces.append(remaining)

    if len(pieces) != len(slot_segments):
        raise ValueError("Protected token layout does not match paragraph slot layout.")

    for slot_text, segment in zip(pieces, slot_segments):
        slot = runtime.slots[segment.slot_index]
        if slot.text_nodes:
            first = slot.text_nodes[0]
            first.text = slot_text
            for node in slot.text_nodes[1:]:
                node.text = ""
        elif slot_text:
            raise ValueError("Protected paragraph layout changed in a way that cannot be safely reinserted.")
