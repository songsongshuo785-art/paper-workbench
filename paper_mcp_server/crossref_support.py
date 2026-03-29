# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import os
import re
import shutil
import tempfile
from pathlib import Path
from typing import Dict, List, Mapping, Optional, Sequence
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from lxml import etree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
REF_FIELD_RE = re.compile(r"\bREF\s+([^\s\\]+)", flags=re.IGNORECASE)
REFERENCE_HEADINGS = {"参考文献", "references"}
REFERENCE_INDEX_RE = re.compile(r"^\s*(?:\[(?P<bracket>\d+)\]|(?P<plain>\d+)\s*[.\u3001])\s*")
REFERENCE_BOOKMARK_RE = re.compile(r"^ref_bib_(\d+)$", flags=re.IGNORECASE)


def _w_tag(local_name: str) -> str:
    return f"{{{W_NS}}}{local_name}"


def _paragraph_text(paragraph: etree._Element) -> str:
    parts: List[str] = []
    for node in paragraph.xpath(".//w:t | .//w:tab", namespaces=NS):
        if etree.QName(node.tag).localname == "tab":
            parts.append("\t")
        else:
            parts.append(str(node.text or ""))
    return "".join(parts).strip()


def _normalize_lookup_key(text: str) -> str:
    return re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "", (text or "").strip().lower())


def _normalize_heading_text(text: str) -> str:
    return re.sub(r"\s+", "", (text or "").strip().lower())


def _is_reference_heading(text: str) -> bool:
    return _normalize_heading_text(text) in REFERENCE_HEADINGS


def _strip_reference_prefix(text: str) -> str:
    cleaned = re.sub(r"\s+", " ", (text or "").replace("\t", " ")).strip()
    match = REFERENCE_INDEX_RE.match(cleaned)
    if not match:
        return cleaned
    return cleaned[match.end() :].strip()


def _reference_text_with_tab(text: str) -> str:
    cleaned = re.sub(r"\s+", " ", (text or "").replace("\t", " ")).strip()
    match = REFERENCE_INDEX_RE.match(cleaned)
    if not match:
        return cleaned
    index = (match.group("bracket") or match.group("plain") or "").strip()
    if not index:
        return cleaned
    remainder = cleaned[match.end() :].strip()
    if remainder:
        return f"[{index}]\t{remainder}"
    return f"[{index}]"


def _default_visible_text(bookmark_name: str, target_text: str) -> str:
    match = REFERENCE_BOOKMARK_RE.match((bookmark_name or "").strip())
    if match:
        return match.group(1)
    return (target_text or bookmark_name or "").strip()


def _bookmark_name_aliases(bookmark_name: str) -> set[str]:
    normalized = _normalize_lookup_key(bookmark_name)
    aliases = {normalized}
    replacements = [
        ("figure", "fig"),
        ("fig", "figure"),
        ("equation", "eq"),
        ("eq", "equation"),
        ("table", "tbl"),
        ("tbl", "table"),
    ]
    pending = [normalized]
    while pending:
        current = pending.pop()
        for old, new in replacements:
            if old not in current:
                continue
            candidate = current.replace(old, new)
            if candidate not in aliases:
                aliases.add(candidate)
                pending.append(candidate)
    aliases.discard("")
    return aliases


def _parse_ref_target(instruction: str) -> str:
    match = REF_FIELD_RE.search(instruction or "")
    if not match:
        return ""
    return match.group(1).strip()


def _rewrite_ref_instruction(instruction: str, bookmark_name: str) -> str:
    if not instruction.strip():
        return f" REF {bookmark_name} \\h "
    replaced = REF_FIELD_RE.sub(lambda _: f"REF {bookmark_name}", instruction, count=1)
    if replaced == instruction:
        return f" REF {bookmark_name} \\h "
    return replaced


def _make_text_run(text: str) -> etree._Element:
    run = etree.Element(_w_tag("r"))
    text_node = etree.SubElement(run, _w_tag("t"))
    if text[:1].isspace() or text[-1:].isspace():
        text_node.set(XML_SPACE, "preserve")
    text_node.text = text
    return run


def _make_field_runs(instruction: str, visible_text: str) -> List[etree._Element]:
    begin_run = etree.Element(_w_tag("r"))
    begin_char = etree.SubElement(begin_run, _w_tag("fldChar"))
    begin_char.set(_w_tag("fldCharType"), "begin")

    instr_run = etree.Element(_w_tag("r"))
    instr_text = etree.SubElement(instr_run, _w_tag("instrText"))
    instr_text.set(XML_SPACE, "preserve")
    instr_text.text = instruction

    separate_run = etree.Element(_w_tag("r"))
    separate_char = etree.SubElement(separate_run, _w_tag("fldChar"))
    separate_char.set(_w_tag("fldCharType"), "separate")

    text_run = _make_text_run(visible_text)

    end_run = etree.Element(_w_tag("r"))
    end_char = etree.SubElement(end_run, _w_tag("fldChar"))
    end_char.set(_w_tag("fldCharType"), "end")

    return [begin_run, instr_run, separate_run, text_run, end_run]


def _make_styled_text_run(text: str, template_run: etree._Element) -> etree._Element:
    run = _make_text_run(text)
    run_props = template_run.find(_w_tag("rPr"))
    if run_props is not None:
        run.insert(0, copy.deepcopy(run_props))
    return run


def _is_field_char(run: etree._Element, field_type: str) -> bool:
    if etree.QName(run.tag).localname != "r":
        return False
    node = run.find(f".//{{{W_NS}}}fldChar")
    if node is None:
        return False
    return node.get(_w_tag("fldCharType"), "") == field_type


def _load_document_root(docx_path: str) -> tuple[Path, etree._Element]:
    source = Path(docx_path).resolve()
    with ZipFile(source, "r") as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    return source, root


def _save_document_root(source: Path, root: etree._Element) -> None:
    new_document_xml = etree.tostring(root, encoding="utf-8", xml_declaration=True, standalone="yes")
    fd, temp_name = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    temp_path = Path(temp_name)
    try:
        with ZipFile(source, "r") as old_archive, ZipFile(temp_path, "w", compression=ZIP_DEFLATED) as new_archive:
            for member in old_archive.infolist():
                payload = new_document_xml if member.filename == "word/document.xml" else old_archive.read(member.filename)
                new_archive.writestr(member, payload)
        shutil.move(str(temp_path), str(source))
    finally:
        if temp_path.exists():
            temp_path.unlink()


def _get_body_paragraphs(root: etree._Element) -> List[etree._Element]:
    return list(root.xpath("./w:body/w:p", namespaces=NS))


def _get_body_element(root: etree._Element) -> etree._Element:
    body = root.find(f"./{_w_tag('body')}")
    if body is None:
        raise ValueError("文档缺少 w:body。")
    return body


def _collect_bookmarks(paragraphs: Sequence[etree._Element]) -> dict[str, Dict[str, object]]:
    items: dict[str, Dict[str, object]] = {}
    for paragraph_index, paragraph in enumerate(paragraphs):
        text = _paragraph_text(paragraph)
        for node in paragraph.xpath(".//w:bookmarkStart", namespaces=NS):
            name = (node.get(_w_tag("name"), "") or "").strip()
            if not name:
                continue
            items[name] = {
                "name": name,
                "id": node.get(_w_tag("id"), ""),
                "paragraphIndex": paragraph_index,
                "paragraphText": text,
            }
    return items


def _next_bookmark_id(root: etree._Element) -> int:
    max_id = 0
    for node in root.xpath(".//w:bookmarkStart | .//w:bookmarkEnd", namespaces=NS):
        raw = node.get(_w_tag("id"), "0")
        try:
            max_id = max(max_id, int(raw))
        except (TypeError, ValueError):
            continue
    return max_id + 1


def _sanitize_bookmark_name(text: str, *, fallback: str, used_names: set[str]) -> str:
    cleaned = re.sub(r"[^0-9A-Za-z_]+", "", (text or "").strip())
    if not cleaned:
        cleaned = fallback
    if cleaned[:1].isdigit():
        cleaned = f"B{cleaned}"
    if not cleaned:
        cleaned = "Bookmark"
    candidate = cleaned
    suffix = 1
    while candidate in used_names:
        suffix += 1
        candidate = f"{cleaned}_{suffix}"
    return candidate


def _insert_bookmark(paragraph: etree._Element, bookmark_name: str, bookmark_id: int) -> None:
    start = etree.Element(_w_tag("bookmarkStart"))
    start.set(_w_tag("id"), str(bookmark_id))
    start.set(_w_tag("name"), bookmark_name)

    end = etree.Element(_w_tag("bookmarkEnd"))
    end.set(_w_tag("id"), str(bookmark_id))

    insert_at = 0
    if len(paragraph) and etree.QName(paragraph[0].tag).localname == "pPr":
        insert_at = 1
    paragraph.insert(insert_at, start)
    paragraph.append(end)


def _collect_paragraph_bookmark_names(paragraph: etree._Element) -> List[str]:
    names: List[str] = []
    for node in paragraph.xpath(".//w:bookmarkStart", namespaces=NS):
        name = (node.get(_w_tag("name"), "") or "").strip()
        if name:
            names.append(name)
    return names


def _clear_paragraph_content_keep_ppr(paragraph: etree._Element) -> None:
    for child in list(paragraph):
        if etree.QName(child.tag).localname == "pPr":
            continue
        paragraph.remove(child)


def _make_paragraph(text: str) -> etree._Element:
    paragraph = etree.Element(_w_tag("p"))
    paragraph.append(_make_text_run(text))
    return paragraph


def _make_reference_runs(
    *,
    text: str,
    bookmark_name: str,
    bookmark_id: int,
    template_run: Optional[etree._Element] = None,
) -> List[etree._Element]:
    normalized = _reference_text_with_tab(text)
    match = REFERENCE_INDEX_RE.match(normalized)
    if not match:
        start = etree.Element(_w_tag("bookmarkStart"))
        start.set(_w_tag("id"), str(bookmark_id))
        start.set(_w_tag("name"), bookmark_name)
        end = etree.Element(_w_tag("bookmarkEnd"))
        end.set(_w_tag("id"), str(bookmark_id))
        text_run = _make_styled_text_run(normalized, template_run) if template_run is not None else _make_text_run(normalized)
        return [start, text_run, end]

    index_text = (match.group("bracket") or match.group("plain") or "").strip()
    remainder = normalized[match.end() :].lstrip()

    start = etree.Element(_w_tag("bookmarkStart"))
    start.set(_w_tag("id"), str(bookmark_id))
    start.set(_w_tag("name"), bookmark_name)
    end = etree.Element(_w_tag("bookmarkEnd"))
    end.set(_w_tag("id"), str(bookmark_id))

    def _styled(text_value: str) -> etree._Element:
        if template_run is not None:
            return _make_styled_text_run(text_value, template_run)
        return _make_text_run(text_value)

    nodes: List[etree._Element] = []
    nodes.append(_styled("["))
    nodes.append(start)
    nodes.append(_styled(index_text))
    nodes.append(end)
    suffix = "]"
    if remainder:
        suffix += f"\t{remainder}"
    nodes.append(_styled(suffix))
    return nodes


def _replace_reference_paragraph_content(paragraph: etree._Element, *, text: str, bookmark_name: str, bookmark_id: int) -> None:
    template_run = next((copy.deepcopy(child) for child in paragraph if etree.QName(child.tag).localname == "r"), None)
    _clear_paragraph_content_keep_ppr(paragraph)
    for node in _make_reference_runs(
        text=text,
        bookmark_name=bookmark_name,
        bookmark_id=bookmark_id,
        template_run=template_run,
    ):
        paragraph.append(node)


def _find_reference_section_info(docx_path: str) -> Dict[str, object]:
    doc = Document(docx_path)
    heading_index: Optional[int] = None
    for paragraph_index, paragraph in enumerate(doc.paragraphs):
        if _is_reference_heading(paragraph.text):
            heading_index = paragraph_index
            break
    if heading_index is None:
        raise ValueError("未找到“参考文献”标题段落。")

    end_index = len(doc.paragraphs)
    reference_indexes: List[int] = []
    for paragraph_index in range(heading_index + 1, len(doc.paragraphs)):
        paragraph = doc.paragraphs[paragraph_index]
        style_name = (paragraph.style.name or "").strip()
        if paragraph_index > heading_index + 1 and style_name.startswith("Heading") and paragraph.text.strip():
            end_index = paragraph_index
            break
        if paragraph.text.strip():
            reference_indexes.append(paragraph_index)
    return {
        "headingIndex": heading_index,
        "sectionStartIndex": heading_index + 1,
        "sectionEndIndex": end_index,
        "referenceParagraphIndexes": reference_indexes,
    }


def _guess_target_paragraph_index(
    paragraphs: Sequence[etree._Element],
    *,
    bookmark_name: str,
    visible_text: str,
) -> Optional[int]:
    visible_key = _normalize_lookup_key(visible_text)
    bookmark_aliases = _bookmark_name_aliases(bookmark_name)
    for paragraph_index, paragraph in enumerate(paragraphs):
        paragraph_text = _paragraph_text(paragraph)
        paragraph_key = _normalize_lookup_key(paragraph_text)
        if not paragraph_key:
            continue
        if visible_key and (visible_key in paragraph_key or paragraph_key in visible_key):
            return paragraph_index
        if any(alias and alias in paragraph_key for alias in bookmark_aliases):
            return paragraph_index
    return None


def _set_result_text(field: Dict[str, object], visible_text: str) -> None:
    text_nodes: List[etree._Element] = list(field["resultNodes"])
    if text_nodes:
        text_nodes[0].text = visible_text
        for node in text_nodes[1:]:
            node.text = ""
        return
    end_run = field["endRun"]
    parent = end_run.getparent()
    if parent is None:
        return
    insert_at = parent.index(end_run)
    parent.insert(insert_at, _make_text_run(visible_text))


def _parse_ref_fields(paragraphs: Sequence[etree._Element]) -> List[Dict[str, object]]:
    items: List[Dict[str, object]] = []
    for paragraph_index, paragraph in enumerate(paragraphs):
        children = list(paragraph)
        child_index = 0
        while child_index < len(children):
            child = children[child_index]
            if not _is_field_char(child, "begin"):
                child_index += 1
                continue

            instr_nodes: List[etree._Element] = []
            result_nodes: List[etree._Element] = []
            separate_seen = False
            end_run: Optional[etree._Element] = None
            scan_index = child_index + 1
            while scan_index < len(children):
                current = children[scan_index]
                if _is_field_char(current, "separate"):
                    separate_seen = True
                elif _is_field_char(current, "end"):
                    end_run = current
                    break
                else:
                    xpath = ".//w:t"
                    if separate_seen:
                        result_nodes.extend(current.xpath(xpath, namespaces=NS))
                    else:
                        instr_nodes.extend(current.xpath(".//w:instrText", namespaces=NS))
                scan_index += 1

            instruction = "".join(node.text or "" for node in instr_nodes).strip()
            bookmark_name = _parse_ref_target(instruction)
            if bookmark_name:
                items.append(
                    {
                        "paragraphIndex": paragraph_index,
                        "instruction": instruction,
                        "bookmarkName": bookmark_name,
                        "visibleText": "".join(node.text or "" for node in result_nodes).strip(),
                        "instructionNodes": instr_nodes,
                        "resultNodes": result_nodes,
                        "endRun": end_run,
                    }
                )
            child_index = scan_index + 1 if end_run is not None else child_index + 1
    return items


def inspect_cross_references(docx_path: str) -> Dict[str, object]:
    source, root = _load_document_root(docx_path)
    paragraphs = _get_body_paragraphs(root)
    bookmarks = _collect_bookmarks(paragraphs)
    fields = _parse_ref_fields(paragraphs)
    items: List[Dict[str, object]] = []
    broken_count = 0
    for field in fields:
        bookmark_name = str(field["bookmarkName"])
        is_broken = bookmark_name not in bookmarks
        if is_broken:
            broken_count += 1
        items.append(
            {
                "paragraphIndex": int(field["paragraphIndex"]),
                "bookmarkName": bookmark_name,
                "visibleText": str(field["visibleText"]),
                "instruction": str(field["instruction"]),
                "isBroken": is_broken,
                "targetParagraphIndex": bookmarks.get(bookmark_name, {}).get("paragraphIndex"),
                "targetParagraphText": bookmarks.get(bookmark_name, {}).get("paragraphText", ""),
            }
        )
    return {
        "docxPath": str(source),
        "bookmarkCount": len(bookmarks),
        "refFieldCount": len(items),
        "brokenRefFieldCount": broken_count,
        "bookmarks": list(bookmarks.values()),
        "items": items,
    }


def inspect_reference_entries(docx_path: str) -> Dict[str, object]:
    source, root = _load_document_root(docx_path)
    section_info = _find_reference_section_info(str(source))
    paragraphs = _get_body_paragraphs(root)
    items: List[Dict[str, object]] = []
    for reference_index, paragraph_index in enumerate(section_info["referenceParagraphIndexes"], start=1):
        if paragraph_index < 0 or paragraph_index >= len(paragraphs):
            continue
        paragraph = paragraphs[paragraph_index]
        text = _paragraph_text(paragraph)
        bookmark_names = _collect_paragraph_bookmark_names(paragraph)
        items.append(
            {
                "referenceIndex": reference_index,
                "paragraphIndex": int(paragraph_index),
                "text": text,
                "bodyText": _strip_reference_prefix(text),
                "bookmarkNames": bookmark_names,
                "bookmarkName": next((name for name in bookmark_names if REFERENCE_BOOKMARK_RE.match(name)), bookmark_names[0] if bookmark_names else ""),
            }
        )
    return {
        "docxPath": str(source),
        "referenceHeadingIndex": int(section_info["headingIndex"]),
        "referenceCount": len(items),
        "items": items,
    }


def add_cross_reference(
    docx_path: str,
    *,
    source_paragraph_index: int,
    target_paragraph_index: Optional[int] = None,
    target_bookmark_name: str = "",
    display_text: str = "",
    prefix_text: str = "",
    suffix_text: str = "",
    insert_position: str = "append",
    create_bookmark_if_missing: bool = True,
    hyperlink: bool = True,
) -> Dict[str, object]:
    source, root = _load_document_root(docx_path)
    paragraphs = _get_body_paragraphs(root)
    if source_paragraph_index < 0 or source_paragraph_index >= len(paragraphs):
        raise IndexError(f"交叉引用源段落索引越界: {source_paragraph_index}")
    if target_paragraph_index is not None and (target_paragraph_index < 0 or target_paragraph_index >= len(paragraphs)):
        raise IndexError(f"交叉引用目标段落索引越界: {target_paragraph_index}")

    insert_mode = (insert_position or "append").strip().lower()
    if insert_mode not in {"append", "prepend"}:
        raise ValueError(f"不支持的交叉引用插入位置: {insert_position}")

    bookmarks = _collect_bookmarks(paragraphs)
    used_names = set(bookmarks)
    bookmark_name = (target_bookmark_name or "").strip()
    created_bookmark = False

    if not bookmark_name:
        if target_paragraph_index is None:
            raise ValueError("未提供 target_bookmark_name 时，必须提供 target_paragraph_index。")
        bookmark_name = _sanitize_bookmark_name(
            _paragraph_text(paragraphs[target_paragraph_index]),
            fallback=f"CrossRefTargetP{target_paragraph_index + 1}",
            used_names=used_names,
        )

    if bookmark_name not in bookmarks:
        if not create_bookmark_if_missing or target_paragraph_index is None:
            raise ValueError(f"目标书签不存在，且未提供可创建书签的目标段落: {bookmark_name}")
        bookmark_id = _next_bookmark_id(root)
        _insert_bookmark(paragraphs[target_paragraph_index], bookmark_name, bookmark_id)
        created_bookmark = True
        bookmarks = _collect_bookmarks(paragraphs)

    target_info = bookmarks.get(bookmark_name)
    if not target_info:
        raise ValueError(f"无法建立交叉引用，书签不存在: {bookmark_name}")

    visible_text = (display_text or "").strip() or _default_visible_text(bookmark_name, str(target_info.get("paragraphText", "")))
    field_instruction = f" REF {bookmark_name}"
    if hyperlink:
        field_instruction += " \\h "
    else:
        field_instruction += " "

    paragraph = paragraphs[source_paragraph_index]
    nodes: List[etree._Element] = []
    if prefix_text:
        nodes.append(_make_text_run(prefix_text))
    nodes.extend(_make_field_runs(field_instruction, visible_text))
    if suffix_text:
        nodes.append(_make_text_run(suffix_text))

    if insert_mode == "append":
        for node in nodes:
            paragraph.append(node)
    else:
        insert_at = 0
        if len(paragraph) and etree.QName(paragraph[0].tag).localname == "pPr":
            insert_at = 1
        for node in reversed(nodes):
            paragraph.insert(insert_at, node)

    _save_document_root(source, root)
    return {
        "docxPath": str(source),
        "sourceParagraphIndex": int(source_paragraph_index),
        "targetParagraphIndex": int(target_info["paragraphIndex"]),
        "bookmarkName": bookmark_name,
        "createdBookmark": created_bookmark,
        "visibleText": visible_text,
        "fieldInstruction": field_instruction.strip(),
    }


def repair_cross_references(
    docx_path: str,
    *,
    bookmark_rename_map: Optional[Mapping[str, str]] = None,
    bookmark_target_map: Optional[Mapping[str, int]] = None,
    recreate_missing_bookmarks: bool = True,
    refresh_visible_text: bool = True,
    bookmark_name_filter: Optional[Sequence[str]] = None,
) -> Dict[str, object]:
    source, root = _load_document_root(docx_path)
    paragraphs = _get_body_paragraphs(root)
    bookmarks = _collect_bookmarks(paragraphs)
    rename_map = {str(key): str(value) for key, value in (bookmark_rename_map or {}).items()}
    target_map = {str(key): int(value) for key, value in (bookmark_target_map or {}).items()}
    allowed_names = {str(item) for item in (bookmark_name_filter or []) if str(item).strip()}
    fields = _parse_ref_fields(paragraphs)

    created_bookmarks: List[Dict[str, object]] = []
    renamed_fields = 0
    refreshed_fields = 0
    repaired_fields = 0
    unresolved_fields: List[Dict[str, object]] = []
    broken_before = len([item for item in fields if str(item["bookmarkName"]) not in bookmarks])

    for field in fields:
        original_name = str(field["bookmarkName"])
        if allowed_names and original_name not in allowed_names and original_name not in rename_map:
            continue
        target_name = rename_map.get(original_name, original_name)
        if allowed_names and target_name not in allowed_names and original_name not in allowed_names:
            continue
        if target_name != original_name:
            new_instruction = _rewrite_ref_instruction(str(field["instruction"]), target_name)
            instruction_nodes: List[etree._Element] = list(field["instructionNodes"])
            if instruction_nodes:
                instruction_nodes[0].text = new_instruction
                for node in instruction_nodes[1:]:
                    node.text = ""
            field["instruction"] = new_instruction
            field["bookmarkName"] = target_name
            renamed_fields += 1

        if target_name not in bookmarks:
            target_paragraph_index = target_map.get(target_name)
            if target_paragraph_index is None and recreate_missing_bookmarks:
                target_paragraph_index = _guess_target_paragraph_index(
                    paragraphs,
                    bookmark_name=target_name,
                    visible_text=str(field["visibleText"]),
                )
            if target_paragraph_index is not None:
                if target_paragraph_index < 0 or target_paragraph_index >= len(paragraphs):
                    raise IndexError(f"修复交叉引用时，目标段落索引越界: {target_paragraph_index}")
                bookmark_id = _next_bookmark_id(root)
                target_paragraph = paragraphs[target_paragraph_index]
                target_text = _paragraph_text(target_paragraph)
                if REFERENCE_BOOKMARK_RE.match(target_name) and REFERENCE_INDEX_RE.match(target_text):
                    _replace_reference_paragraph_content(
                        target_paragraph,
                        text=target_text,
                        bookmark_name=target_name,
                        bookmark_id=bookmark_id,
                    )
                else:
                    _insert_bookmark(target_paragraph, target_name, bookmark_id)
                bookmarks = _collect_bookmarks(paragraphs)
                created_bookmarks.append(
                    {
                        "bookmarkName": target_name,
                        "paragraphIndex": int(target_paragraph_index),
                    }
                )

        if target_name not in bookmarks:
            unresolved_fields.append(
                {
                    "paragraphIndex": int(field["paragraphIndex"]),
                    "bookmarkName": target_name,
                    "visibleText": str(field["visibleText"]),
                }
            )
            continue

        repaired_fields += 1
        if refresh_visible_text:
            visible_text = _default_visible_text(target_name, str(bookmarks[target_name]["paragraphText"] or ""))
            _set_result_text(field, visible_text)
            refreshed_fields += 1

    _save_document_root(source, root)
    return {
        "docxPath": str(source),
        "refFieldCount": len(fields),
        "brokenRefFieldCountBefore": broken_before,
        "brokenRefFieldCountAfter": len(unresolved_fields),
        "renamedFieldCount": renamed_fields,
        "createdBookmarkCount": len(created_bookmarks),
        "refreshedFieldCount": refreshed_fields,
        "repairedFieldCount": repaired_fields,
        "createdBookmarks": created_bookmarks,
        "unresolvedFields": unresolved_fields,
    }


def insert_reference_entry(
    docx_path: str,
    *,
    reference_text: str,
    reference_index: Optional[int] = None,
) -> Dict[str, object]:
    if not str(reference_text or "").strip():
        raise ValueError("reference_text 不能为空。")

    source, root = _load_document_root(docx_path)
    section_info = _find_reference_section_info(str(source))
    body = _get_body_element(root)
    paragraphs = _get_body_paragraphs(root)
    reference_paragraph_indexes: List[int] = list(section_info["referenceParagraphIndexes"])
    current_count = len(reference_paragraph_indexes)
    target_reference_index = current_count + 1 if reference_index is None else int(reference_index)
    if target_reference_index < 1 or target_reference_index > current_count + 1:
        raise IndexError(f"参考文献插入序号越界: {target_reference_index}")

    if current_count == 0:
        anchor_paragraph_index = int(section_info["headingIndex"])
        anchor_paragraph = paragraphs[anchor_paragraph_index]
        insert_at = body.index(anchor_paragraph) + 1
    elif target_reference_index == current_count + 1:
        anchor_paragraph_index = int(reference_paragraph_indexes[-1])
        anchor_paragraph = paragraphs[anchor_paragraph_index]
        insert_at = body.index(anchor_paragraph) + 1
    else:
        anchor_paragraph_index = int(reference_paragraph_indexes[target_reference_index - 1])
        anchor_paragraph = paragraphs[anchor_paragraph_index]
        insert_at = body.index(anchor_paragraph)

    body.insert(insert_at, _make_paragraph(str(reference_text).strip()))
    updated_paragraphs = _get_body_paragraphs(root)
    updated_section_end = int(section_info["sectionEndIndex"]) + 1
    next_bookmark_id = _next_bookmark_id(root)
    rename_map: Dict[str, str] = {}
    normalized_items: List[Dict[str, object]] = []

    sequential_reference_paragraphs: List[tuple[int, etree._Element]] = []
    for paragraph_index in range(int(section_info["sectionStartIndex"]), updated_section_end):
        if paragraph_index < 0 or paragraph_index >= len(updated_paragraphs):
            continue
        paragraph = updated_paragraphs[paragraph_index]
        if not _paragraph_text(paragraph).strip():
            continue
        sequential_reference_paragraphs.append((paragraph_index, paragraph))

    for assigned_index, (paragraph_index, paragraph) in enumerate(sequential_reference_paragraphs, start=1):
        old_bookmark_names = _collect_paragraph_bookmark_names(paragraph)
        new_bookmark_name = f"ref_bib_{assigned_index}"
        for old_name in old_bookmark_names:
            if old_name != new_bookmark_name:
                rename_map[old_name] = new_bookmark_name
        body_text = _strip_reference_prefix(_paragraph_text(paragraph))
        normalized_text = f"[{assigned_index}]\t{body_text}".rstrip()
        _replace_reference_paragraph_content(
            paragraph,
            text=normalized_text,
            bookmark_name=new_bookmark_name,
            bookmark_id=next_bookmark_id,
        )
        next_bookmark_id += 1
        normalized_items.append(
            {
                "referenceIndex": assigned_index,
                "paragraphIndex": int(paragraph_index),
                "bookmarkName": new_bookmark_name,
                "text": normalized_text,
            }
        )

    _save_document_root(source, root)
    if rename_map:
        repair_result = repair_cross_references(
            str(source),
            bookmark_rename_map=rename_map,
            bookmark_target_map={},
            recreate_missing_bookmarks=False,
            refresh_visible_text=True,
            bookmark_name_filter=list(set(rename_map) | set(rename_map.values())),
        )
    else:
        repair_result = {
            "docxPath": str(source),
            "refFieldCount": 0,
            "brokenRefFieldCountBefore": 0,
            "brokenRefFieldCountAfter": 0,
            "renamedFieldCount": 0,
            "createdBookmarkCount": 0,
            "refreshedFieldCount": 0,
            "repairedFieldCount": 0,
            "createdBookmarks": [],
            "unresolvedFields": [],
        }
    inserted_item = next(item for item in normalized_items if int(item["referenceIndex"]) == target_reference_index)
    return {
        "docxPath": str(source),
        "referenceCount": len(normalized_items),
        "insertedReferenceIndex": int(target_reference_index),
        "insertedParagraphIndex": int(inserted_item["paragraphIndex"]),
        "bookmarkName": str(inserted_item["bookmarkName"]),
        "text": str(inserted_item["text"]),
        "renamedReferenceBookmarks": rename_map,
        "crossReferenceRepair": repair_result,
        "items": normalized_items,
    }


def insert_reference_citation(
    docx_path: str,
    *,
    source_paragraph_index: int,
    reference_index: Optional[int] = None,
    reference_paragraph_index: Optional[int] = None,
    reference_bookmark_name: str = "",
    prefix_text: str = "[",
    suffix_text: str = "]",
    insert_position: str = "append",
    hyperlink: bool = True,
) -> Dict[str, object]:
    bookmark_name = (reference_bookmark_name or "").strip()
    display_text = ""
    target_paragraph_index = None if reference_paragraph_index is None else int(reference_paragraph_index)

    if reference_index is not None:
        bookmark_name = f"ref_bib_{int(reference_index)}"
        display_text = str(int(reference_index))

    if not bookmark_name and target_paragraph_index is None:
        raise ValueError("插入文献引用时，至少要提供 reference_index、reference_paragraph_index 或 reference_bookmark_name。")

    result = add_cross_reference(
        docx_path,
        source_paragraph_index=int(source_paragraph_index),
        target_paragraph_index=target_paragraph_index,
        target_bookmark_name=bookmark_name,
        display_text=display_text,
        prefix_text=prefix_text,
        suffix_text=suffix_text,
        insert_position=insert_position,
        create_bookmark_if_missing=target_paragraph_index is not None,
        hyperlink=bool(hyperlink),
    )
    return {
        "docxPath": result["docxPath"],
        "sourceParagraphIndex": int(result["sourceParagraphIndex"]),
        "targetParagraphIndex": int(result["targetParagraphIndex"]),
        "bookmarkName": str(result["bookmarkName"]),
        "citationText": f"{prefix_text}{result['visibleText']}{suffix_text}",
        "fieldInstruction": str(result["fieldInstruction"]),
    }


def replace_reference_token_with_citation(
    docx_path: str,
    *,
    source_paragraph_index: int,
    token_text: str,
    reference_index: Optional[int] = None,
    reference_paragraph_index: Optional[int] = None,
    reference_bookmark_name: str = "",
    prefix_text: str = "[",
    suffix_text: str = "]",
    hyperlink: bool = True,
) -> Dict[str, object]:
    token = str(token_text or "")
    if not token:
        raise ValueError("token_text 不能为空。")

    bookmark_name = (reference_bookmark_name or "").strip()
    display_text = ""
    target_paragraph_index = None if reference_paragraph_index is None else int(reference_paragraph_index)
    if reference_index is not None:
        bookmark_name = f"ref_bib_{int(reference_index)}"
        display_text = str(int(reference_index))
    if not bookmark_name and target_paragraph_index is None:
        raise ValueError("替换文献引用标记时，至少要提供 reference_index、reference_paragraph_index 或 reference_bookmark_name。")

    source, root = _load_document_root(docx_path)
    paragraphs = _get_body_paragraphs(root)
    if source_paragraph_index < 0 or source_paragraph_index >= len(paragraphs):
        raise IndexError(f"交叉引用源段落索引越界: {source_paragraph_index}")

    paragraph = paragraphs[source_paragraph_index]
    bookmarks = _collect_bookmarks(paragraphs)
    created_bookmark = False
    if bookmark_name not in bookmarks:
        if target_paragraph_index is None:
            raise ValueError(f"目标书签不存在: {bookmark_name}")
        bookmark_id = _next_bookmark_id(root)
        _insert_bookmark(paragraphs[target_paragraph_index], bookmark_name, bookmark_id)
        bookmarks = _collect_bookmarks(paragraphs)
        created_bookmark = True

    target_info = bookmarks.get(bookmark_name)
    if not target_info:
        raise ValueError(f"无法建立文献引用，书签不存在: {bookmark_name}")

    target_run: etree._Element | None = None
    target_text_node: etree._Element | None = None
    for text_node in paragraph.xpath(".//w:t", namespaces=NS):
        if token not in str(text_node.text or ""):
            continue
        run = text_node.getparent()
        while run is not None and etree.QName(run.tag).localname != "r":
            run = run.getparent()
        if run is None:
            continue
        target_run = run
        target_text_node = text_node
        break

    if target_run is None or target_text_node is None:
        raise ValueError(f"段落中未找到待替换的标记: {token}")

    visible_text = display_text or _default_visible_text(bookmark_name, str(target_info.get("paragraphText", "")))
    field_instruction = f" REF {bookmark_name}"
    if hyperlink:
        field_instruction += " \\h "
    else:
        field_instruction += " "

    before, _, after = str(target_text_node.text or "").partition(token)
    target_text_node.text = before

    nodes: List[etree._Element] = []
    if prefix_text:
        nodes.append(_make_text_run(prefix_text))
    nodes.extend(_make_field_runs(field_instruction, visible_text))
    if suffix_text:
        nodes.append(_make_text_run(suffix_text))
    if after:
        nodes.append(_make_styled_text_run(after, target_run))

    insert_at = paragraph.index(target_run) + 1
    for node in nodes:
        paragraph.insert(insert_at, node)
        insert_at += 1

    _save_document_root(source, root)
    return {
        "docxPath": str(source),
        "sourceParagraphIndex": int(source_paragraph_index),
        "targetParagraphIndex": int(target_info["paragraphIndex"]),
        "bookmarkName": bookmark_name,
        "citationText": f"{prefix_text}{visible_text}{suffix_text}",
        "fieldInstruction": field_instruction.strip(),
        "createdBookmark": created_bookmark,
        "replacedToken": token,
    }
