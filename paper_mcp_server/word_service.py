# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import re
import shutil
import tempfile
import time
from pathlib import Path
from typing import Dict, List, Optional, Sequence
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from lxml import etree

from paper_core.export.docx_exporter import (
    _apply_run_formatting,
    _clear_paragraph_tab_stops,
    _clear_paragraph_tabs,
    _set_left_tab_stop,
    export_canonical_to_docx,
)
from paper_core.export.docx_format_audit import audit_docx_format
from paper_core.export.docx_inspector import inspect_docx_package, inspect_docx_structure
from paper_core.export.word_postprocessor import postprocess_docx_with_word
from paper_core.ingest.docx_loader import load_docx_canonical
from paper_core.ingest.docx_markup import analyze_paragraph_markup
from paper_mcp_server.crossref_support import (
    add_cross_reference,
    inspect_cross_references,
    inspect_reference_entries,
    insert_reference_citation,
    insert_reference_entry,
    repair_cross_references,
    replace_reference_token_with_citation,
)
from paper_mcp_server.mathtype_support import (
    AMS_LATEX_FORMAT,
    LATEX_INPUT_FORMAT,
    LATEX_VISIBLE_FORMAT,
    MATHML_FORMAT,
    MathTypeOfficialBridge,
    PLAIN_TEX_FORMAT,
    PLAIN_TEX_VISIBLE_FORMAT,
    SERIALIZED_LATEX_FORMAT,
    MathTypeBridge,
    inspect_word_equations,
    omml_to_mathml,
    replace_mathtype_objects_with_omml,
)
from paper_mcp_server.word_live_support import WordLiveBridge


REFERENCE_INDEX_RE = re.compile(r"^\s*(?:\[(?P<bracket>\d+)\]|(?P<plain>\d+)\s*[.\u3001])\s*")
REFERENCE_LINE_RE = re.compile(r"^\[\d+\]")
FORMULA_LABEL_RE = re.compile(r"^\(\d+\)$")
REFERENCE_HEADINGS = {"参考文献", "references"}
DOCX_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W_NAMESPACE = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_TAG = f"{{{W_NAMESPACE}}}"


def _length_pt(value: object) -> float | None:
    if value is None:
        return None
    pt_value = getattr(value, "pt", None)
    if pt_value is not None:
        return round(float(pt_value), 1)
    try:
        return round(float(value), 1)
    except (TypeError, ValueError):
        return None


def _alignment_value(name: str) -> Optional[int]:
    lookup = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    return lookup.get(name.strip().lower())


def _line_spacing_rule_value(name: str) -> Optional[int]:
    lookup = {
        "single": WD_LINE_SPACING.SINGLE,
        "1.5": WD_LINE_SPACING.ONE_POINT_FIVE,
        "double": WD_LINE_SPACING.DOUBLE,
        "at_least": WD_LINE_SPACING.AT_LEAST,
        "exact": WD_LINE_SPACING.EXACTLY,
        "multiple": WD_LINE_SPACING.MULTIPLE,
    }
    return lookup.get(name.strip().lower())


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
    normalized = _normalize_reference_text(text)
    match = REFERENCE_LINE_RE.match(normalized)
    if not match:
        return normalized
    return f"{match.group(0)}\t{normalized[match.end():].lstrip()}".rstrip()


def _apply_reference_text_with_tab(paragraph, text: str) -> str:
    normalized = _reference_text_with_tab(text)
    bookmark_start = next(
        (
            child
            for child in list(paragraph._p)
            if child.tag == f"{W_TAG}bookmarkStart" and re.match(r"^ref_bib_\d+$", child.get(qn("w:name"), ""), flags=re.I)
        ),
        None,
    )
    bookmark_id = bookmark_start.get(qn("w:id"), "") if bookmark_start is not None else ""
    bookmark_end = next(
        (
            child
            for child in list(paragraph._p)
            if child.tag == f"{W_TAG}bookmarkEnd" and child.get(qn("w:id"), "") == bookmark_id
        ),
        None,
    )

    for child in list(paragraph._p):
        if child.tag == f"{W_TAG}r" or child is bookmark_start or child is bookmark_end:
            paragraph._p.remove(child)

    match = REFERENCE_INDEX_RE.match(normalized)
    if bookmark_start is not None and bookmark_end is not None and match:
        index_text = match.group("bracket") or match.group("plain") or ""
        remainder = normalized[match.end() :].lstrip()
        paragraph.add_run("[")
        paragraph._p.append(bookmark_start)
        if index_text:
            paragraph.add_run(index_text)
        paragraph._p.append(bookmark_end)
        paragraph.add_run("]")
        if remainder:
            paragraph.add_run().add_tab()
            paragraph.add_run(remainder)
        return normalized

    pieces = normalized.split("\t")
    for index, piece in enumerate(pieces):
        if index > 0:
            paragraph.add_run().add_tab()
        if piece:
            paragraph.add_run(piece)
    return normalized


def _first_visible_run_font_size(paragraph) -> float | None:
    for run in paragraph.runs:
        if run.text and run.text.strip() and run.font.size:
            return float(run.font.size.pt)
    return None


def _paragraph_preview(text: str, limit: int = 120) -> str:
    cleaned = re.sub(r"\s+", " ", text or "").strip()
    if len(cleaned) <= limit:
        return cleaned
    return cleaned[:limit] + "..."


def _is_reference_heading(text: str) -> bool:
    normalized = re.sub(r"\s+", "", text or "").strip().lower()
    return normalized in REFERENCE_HEADINGS


def _pt_to_twips(value_pt: float) -> int:
    return int(round(float(value_pt) * 20.0))


def _find_w_child(parent, local_name: str):
    return parent.find(f"w:{local_name}", namespaces=DOCX_NS)


def _ensure_w_child(parent, local_name: str):
    child = _find_w_child(parent, local_name)
    if child is None:
        child = etree.SubElement(parent, f"{W_TAG}{local_name}")
    return child


def _clear_indent_attributes(ind_node) -> None:
    for attr_name in (
        "left",
        "leftChars",
        "right",
        "rightChars",
        "firstLine",
        "firstLineChars",
        "hanging",
        "hangingChars",
    ):
        ind_node.attrib.pop(f"{W_TAG}{attr_name}", None)


def _write_document_xml_back(docx_path: str, xml_root) -> None:
    source = Path(docx_path).resolve()
    new_document_xml = etree.tostring(xml_root, encoding="utf-8", xml_declaration=True, standalone="yes")
    fd, temp_name = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    temp_path = Path(temp_name)
    try:
        with ZipFile(source, "r") as old_archive, ZipFile(temp_path, "w", compression=ZIP_DEFLATED) as new_archive:
            for member in old_archive.infolist():
                payload = new_document_xml if member.filename == "word/document.xml" else old_archive.read(member.filename)
                new_archive.writestr(member, payload)
        last_error: Exception | None = None
        for _ in range(10):
            try:
                os.replace(str(temp_path), str(source))
                last_error = None
                break
            except PermissionError as exc:
                last_error = exc
                time.sleep(0.2)
        if last_error is not None:
            raise last_error
    finally:
        if temp_path.exists():
            temp_path.unlink()


def _com_call_with_retry(action, attempts: int = 12, delay: float = 0.4):
    last_error: Exception | None = None
    for _ in range(attempts):
        try:
            return action()
        except Exception as exc:
            last_error = exc
            time.sleep(delay)
    if last_error is not None:
        raise last_error
    raise RuntimeError("COM action failed without an exception.")


def _postprocess_reference_layout_with_word(
    docx_path: str,
    *,
    left_indent_chars: float = 2.0,
    first_line_indent_chars: float = -2.0,
) -> Dict[str, object]:
    try:
        import pythoncom
        import win32com.client as win32
        from win32com.client import constants
    except ImportError:
        return {"applied": False, "reason": "word_com_unavailable"}

    pythoncom.CoInitialize()
    word = None
    document = None
    try:
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        document = _com_call_with_retry(
            lambda: word.Documents.Open(
                str(Path(docx_path).resolve()),
                ReadOnly=False,
                AddToRecentFiles=False,
                Visible=False,
            )
        )
        paragraph_total = int(_com_call_with_retry(lambda: document.Paragraphs.Count))
        heading_found = False
        modified = 0

        for paragraph_index in range(1, paragraph_total + 1):
            paragraph = _com_call_with_retry(lambda idx=paragraph_index: document.Paragraphs(idx))
            text = _com_call_with_retry(lambda p=paragraph: p.Range.Text).replace("\r", "").replace("\x07", "").strip()
            if _is_reference_heading(text):
                heading_found = True
                continue
            if not heading_found or not text or not REFERENCE_INDEX_RE.match(text):
                continue

            paragraph_format = paragraph.Range.ParagraphFormat
            _com_call_with_retry(lambda pf=paragraph_format: pf.TabStops.ClearAll())
            _com_call_with_retry(lambda pf=paragraph_format: setattr(pf, "Alignment", constants.wdAlignParagraphLeft))
            _com_call_with_retry(lambda pf=paragraph_format: setattr(pf, "CharacterUnitLeftIndent", 0))
            _com_call_with_retry(lambda pf=paragraph_format: setattr(pf, "CharacterUnitFirstLineIndent", 0))
            _com_call_with_retry(lambda pf=paragraph_format: setattr(pf, "CharacterUnitLeftIndent", float(left_indent_chars)))
            _com_call_with_retry(
                lambda pf=paragraph_format: setattr(pf, "CharacterUnitFirstLineIndent", float(first_line_indent_chars))
            )
            tab_position = float(_com_call_with_retry(lambda pf=paragraph_format: pf.LeftIndent))
            _com_call_with_retry(lambda pf=paragraph_format, pos=tab_position: pf.TabStops.Add(Position=pos))
            modified += 1

        _com_call_with_retry(lambda: document.Save())
        return {
            "applied": modified > 0,
            "headingFound": heading_found,
            "modifiedParagraphCount": modified,
            "leftIndentChars": float(left_indent_chars),
            "firstLineIndentChars": float(first_line_indent_chars),
        }
    except Exception as exc:
        return {
            "applied": False,
            "reason": "word_reference_postprocess_failed",
            "error": str(exc),
        }
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _apply_xml_layout_fixes(docx_path: str, canonical, format_profile: Dict[str, object]) -> Dict[str, int]:
    source = Path(docx_path).resolve()
    with ZipFile(source, "r") as archive:
        document_xml = archive.read("word/document.xml")
    root = etree.fromstring(document_xml)
    paragraphs = root.xpath("./w:body/w:p", namespaces=DOCX_NS)

    title_count = 0
    heading_count = 0
    reference_count = 0

    title_alignment = str(format_profile.get("title_alignment", "center") or "center").strip().lower()
    heading_alignment = str(format_profile.get("heading_alignment", "left") or "left").strip().lower()
    reference_left_twips = _pt_to_twips(float(format_profile.get("reference_left_indent_pt", 24.0) or 24.0))
    reference_hanging_twips = _pt_to_twips(
        float(format_profile.get("reference_hanging_indent_pt", format_profile.get("reference_left_indent_pt", 24.0)) or 24.0)
    )

    for block in canonical.blocks:
        metadata = block.metadata or {}
        paragraph_index = metadata.get("paragraph_index")
        if paragraph_index is None:
            continue
        paragraph_index = int(paragraph_index)
        if paragraph_index < 0 or paragraph_index >= len(paragraphs):
            continue
        paragraph = paragraphs[paragraph_index]
        ppr = _ensure_w_child(paragraph, "pPr")

        if block.block_type in {"title", "heading"}:
            ind = _ensure_w_child(ppr, "ind")
            _clear_indent_attributes(ind)
            ind.set(f"{W_TAG}left", "0")
            ind.set(f"{W_TAG}leftChars", "0")
            ind.set(f"{W_TAG}firstLine", "0")
            ind.set(f"{W_TAG}firstLineChars", "0")
            ind.set(f"{W_TAG}hangingChars", "0")
            tabs = _find_w_child(ppr, "tabs")
            if tabs is not None:
                ppr.remove(tabs)
            jc = _ensure_w_child(ppr, "jc")
            jc.set(f"{W_TAG}val", title_alignment if block.block_type == "title" else heading_alignment)
            if block.block_type == "title":
                title_count += 1
            else:
                heading_count += 1
            continue

        if block.block_type != "reference":
            continue

        ind = _ensure_w_child(ppr, "ind")
        _clear_indent_attributes(ind)
        ind.set(f"{W_TAG}left", str(reference_left_twips))
        ind.set(f"{W_TAG}leftChars", "0")
        ind.set(f"{W_TAG}firstLine", "0")
        ind.set(f"{W_TAG}firstLineChars", "0")
        ind.set(f"{W_TAG}hanging", str(reference_hanging_twips))
        ind.set(f"{W_TAG}hangingChars", "0")

        tabs = _ensure_w_child(ppr, "tabs")
        for child in list(tabs):
            tabs.remove(child)
        tab = etree.SubElement(tabs, f"{W_TAG}tab")
        tab.set(f"{W_TAG}val", "left")
        tab.set(f"{W_TAG}pos", str(reference_left_twips))

        jc = _ensure_w_child(ppr, "jc")
        jc.set(f"{W_TAG}val", "left")
        reference_count += 1

    _write_document_xml_back(str(source), root)
    return {
        "titleCount": title_count,
        "headingCount": heading_count,
        "referenceCount": reference_count,
    }


def _make_version_file_name(output_dir: Path, stem: str) -> str:
    version_re = re.compile(rf"^{re.escape(stem)}_V(\d+)\.docx$", re.IGNORECASE)
    max_version = 0
    if output_dir.exists():
        for path in output_dir.glob(f"{stem}_V*.docx"):
            match = version_re.match(path.name)
            if not match:
                continue
            max_version = max(max_version, int(match.group(1)))
    next_version = max_version + 1
    while True:
        candidate = f"{stem}_V{next_version}.docx"
        if not (output_dir / candidate).exists():
            return candidate
        next_version += 1


def _is_mathtype_prog_id(prog_id: str) -> bool:
    normalized = (prog_id or "").strip().lower()
    if not normalized:
        return False
    return "mathtype" in normalized or normalized.startswith("equation.dsmt")


def _collect_math_object_items(docx_path: str) -> Dict[str, object]:
    structure = inspect_docx_structure(docx_path)
    items: List[Dict[str, object]] = []
    seen: set[tuple[int, str, str, str]] = set()
    paragraph_object_counts: dict[int, int] = {}
    paragraph_math_object_counts: dict[int, int] = {}
    math_object_index = 0

    for obj in structure.get("embedded_objects", []):
        paragraph_index = int(obj.get("paragraph_index", -1))
        paragraph_text = str(obj.get("visible_text", "") or "").strip()
        prog_id = str(obj.get("prog_id", "") or "")
        relationship_id = str(obj.get("relationship_id", "") or "")
        shape_id = str(obj.get("shape_id", "") or "")
        dedupe_key = (paragraph_index, prog_id, relationship_id, shape_id)
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        is_mathtype = _is_mathtype_prog_id(prog_id)
        has_formula_label = bool(FORMULA_LABEL_RE.match(paragraph_text))
        equation_candidate = bool(is_mathtype or has_formula_label)
        object_index_in_paragraph = paragraph_object_counts.get(paragraph_index, 0)
        paragraph_object_counts[paragraph_index] = object_index_in_paragraph + 1
        math_object_index_in_paragraph = paragraph_math_object_counts.get(paragraph_index, 0) if is_mathtype else None
        current_math_object_index = math_object_index if is_mathtype else None
        if is_mathtype:
            paragraph_math_object_counts[paragraph_index] = int(math_object_index_in_paragraph or 0) + 1
            math_object_index += 1
        items.append(
            {
                "embeddedObjectIndex": len(items),
                "paragraphIndex": paragraph_index,
                "paragraphText": _paragraph_preview(paragraph_text),
                "equationLabel": paragraph_text if has_formula_label else "",
                "progId": prog_id,
                "relationshipId": relationship_id,
                "shapeId": shape_id,
                "objectIndexInParagraph": object_index_in_paragraph,
                "mathObjectIndex": current_math_object_index,
                "mathObjectIndexInParagraph": math_object_index_in_paragraph,
                "isMathType": is_mathtype,
                "isEquationCandidate": equation_candidate,
            }
        )

    mathtype_count = len([item for item in items if item["isMathType"]])
    candidate_count = len([item for item in items if item["isEquationCandidate"]])
    return {
        "embeddedObjectCount": structure.get("embedded_object_count", 0),
        "mathTypeObjectCount": mathtype_count,
        "equationCandidateCount": candidate_count,
        "items": items,
    }


def _math_item_identity(item: Dict[str, object]) -> tuple[object, object, object]:
    return (
        item.get("relationshipId"),
        item.get("shapeId"),
        item.get("paragraphIndex"),
    )


def _find_inserted_math_item(before_items: Sequence[Dict[str, object]], after_items: Sequence[Dict[str, object]]) -> Dict[str, object] | None:
    before_ids = {_math_item_identity(item) for item in before_items if item.get("isMathType")}
    candidates = [item for item in after_items if item.get("isMathType") and _math_item_identity(item) not in before_ids]
    if candidates:
        return max(candidates, key=lambda item: int(item.get("mathObjectIndex", -1) or -1))
    return None


class PaperWordMCPService:
    """面向 Word 文档修改场景的稳定服务层。"""

    def __init__(
        self,
        project_root: Optional[str] = None,
        default_format_profile_path: Optional[str] = None,
        mathtype_bridge: Optional[MathTypeBridge] = None,
        mathtype_official_bridge: Optional[MathTypeOfficialBridge] = None,
        live_bridge: Optional[WordLiveBridge] = None,
    ) -> None:
        root = Path(project_root).resolve() if project_root else Path(__file__).resolve().parents[1]
        self.project_root = root
        self.default_format_profile_path = (
            Path(default_format_profile_path).resolve()
            if default_format_profile_path
            else (root / "format_profiles" / "thesis_standard_cn_fixed20.json").resolve()
        )
        self._mathtype_bridge = mathtype_bridge
        self._mathtype_official_bridge = mathtype_official_bridge
        self._live_bridge = live_bridge

    def _get_mathtype_bridge(self) -> MathTypeBridge:
        if self._mathtype_bridge is None:
            self._mathtype_bridge = MathTypeBridge()
        return self._mathtype_bridge

    def _get_mathtype_official_bridge(self) -> MathTypeOfficialBridge:
        if self._mathtype_official_bridge is None:
            self._mathtype_official_bridge = MathTypeOfficialBridge()
        return self._mathtype_official_bridge

    def _get_live_bridge(self) -> WordLiveBridge:
        if self._live_bridge is None:
            self._live_bridge = WordLiveBridge()
        return self._live_bridge

    def _resolve_docx_path(self, docx_path: str) -> Path:
        path = Path(docx_path).expanduser().resolve()
        if not path.exists():
            raise FileNotFoundError(f"Word 文件不存在: {path}")
        if path.suffix.lower() != ".docx":
            raise ValueError(f"只支持 .docx 文件: {path}")
        return path

    def list_open_documents(self) -> Dict[str, object]:
        return self._get_live_bridge().list_open_documents()

    def get_active_document(self) -> Dict[str, object]:
        return self._get_live_bridge().get_active_document()

    def apply_operation_to_active_document(
        self,
        *,
        operation: str,
        operation_args: Optional[Dict[str, object]] = None,
        switch_to_result: bool = True,
    ) -> Dict[str, object]:
        alias_map = {
            "word_inspect_document": "inspect_document",
            "word_list_paragraphs": "list_paragraphs",
            "word_inspect_mathtype_objects": "inspect_mathtype_objects",
            "word_inspect_word_equations": "inspect_word_equations",
            "word_inspect_cross_references": "inspect_cross_references",
            "word_inspect_reference_entries": "inspect_reference_entries",
            "word_read_mathtype_content": "read_mathtype_content",
            "word_insert_mathtype_object": "insert_mathtype_object",
            "word_write_mathtype_equation": "write_mathtype_equation",
            "word_replace_mathtype_object_content": "replace_mathtype_object_content",
            "word_delete_mathtype_object": "delete_mathtype_object",
            "word_convert_mathtype_to_word_equation": "convert_mathtype_to_word_equation",
            "word_convert_word_equation_to_mathtype": "convert_word_equation_to_mathtype",
            "word_convert_word_equation_to_mathtype_official": "convert_word_equation_to_mathtype_official",
            "word_add_cross_reference": "add_cross_reference",
            "word_insert_reference_entry": "insert_reference_entry",
            "word_insert_reference_citation": "insert_reference_citation",
            "word_replace_reference_token_with_citation": "replace_reference_token_with_citation",
            "word_repair_cross_references": "repair_cross_references",
            "word_save_as_next_version": "save_as_next_version",
            "word_apply_thesis_format": "apply_thesis_format",
            "word_apply_format_profile": "apply_format_profile",
            "word_audit_format": "audit_document_format",
            "word_fix_references": "fix_reference_layout",
            "word_fix_formula_layout": "fix_formula_layout",
            "word_fix_mathtype_equation_layout": "fix_mathtype_equation_layout",
            "word_format_mathtype_paragraphs": "format_mathtype_paragraphs",
            "word_format_paragraph_range": "format_paragraph_range",
            "word_format_all_tables": "format_all_tables",
        }
        method_name = alias_map.get(operation, operation)
        if not hasattr(self, method_name):
            raise ValueError(f"不支持在活动文档上执行的操作: {operation}")

        live_bridge = self._get_live_bridge()
        active_info = live_bridge.save_active_document()
        active_path = str(active_info["docxPath"])
        args = dict(operation_args or {})
        args.pop("docx_path", None)
        args.pop("docxPath", None)

        method = getattr(self, method_name)
        output_path_value = str(args.get("output_path", "") or "")
        overwrite_requested = bool(args.get("overwrite", False))
        output_targets_active = False
        if output_path_value:
            try:
                output_targets_active = str(Path(output_path_value).expanduser().resolve()) == str(Path(active_path).resolve())
            except Exception:
                output_targets_active = False

        staged_output_path = ""
        should_replace_active = overwrite_requested or output_targets_active
        if should_replace_active:
            temp_dir = Path(tempfile.mkdtemp(prefix="paper_live_"))
            staged_output_path = str((temp_dir / Path(active_path).name).resolve())
            args["output_path"] = staged_output_path
            args["overwrite"] = False

        result = method(active_path, **args)
        if should_replace_active and "outputDocx" in result:
            live_result = live_bridge.replace_active_document(str(result["outputDocx"]), active_path)
            result["outputDocx"] = active_path
            result["liveAppliedToActiveDocument"] = True
            result["liveDocument"] = live_result
            if staged_output_path:
                staged_path = Path(staged_output_path)
                try:
                    if staged_path.exists():
                        staged_path.unlink()
                    if staged_path.parent.exists():
                        staged_path.parent.rmdir()
                except Exception:
                    pass
        elif switch_to_result and "outputDocx" in result:
            result["liveDocument"] = live_bridge.open_or_activate_document(str(result["outputDocx"]))
        result["activeDocument"] = active_info
        result["liveOperation"] = operation
        return result

    def _load_format_profile(self, format_profile_path: str = "") -> Dict[str, object]:
        profile_path = Path(format_profile_path).expanduser().resolve() if format_profile_path else self.default_format_profile_path
        if not profile_path.exists():
            raise FileNotFoundError(f"格式配置文件不存在: {profile_path}")
        try:
            profile = json.loads(profile_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            profile = json.loads(profile_path.read_text(encoding="utf-8-sig"))
        if not isinstance(profile, dict):
            raise ValueError(f"格式配置文件内容不是对象: {profile_path}")
        profile["__profile_path__"] = str(profile_path)
        return profile

    def _resolve_output_path(
        self,
        source_path: Path,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Path:
        if output_path:
            target = Path(output_path).expanduser().resolve()
            target.parent.mkdir(parents=True, exist_ok=True)
            return target
        if overwrite:
            return source_path
        target_dir = Path(output_dir).expanduser().resolve() if output_dir else source_path.parent
        target_dir.mkdir(parents=True, exist_ok=True)
        return target_dir / _make_version_file_name(target_dir, base_name)

    def _prepare_copy_target(
        self,
        source_path: Path,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Path:
        target = self._resolve_output_path(
            source_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        if target != source_path:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source_path, target)
        return target

    def inspect_document(self, docx_path: str) -> Dict[str, object]:
        path = self._resolve_docx_path(docx_path)
        canonical = load_docx_canonical(str(path))
        structure = inspect_docx_structure(str(path))
        package = inspect_docx_package(str(path))
        math_objects = _collect_math_object_items(str(path))
        doc = Document(str(path))

        headings = [block.text for block in canonical.blocks if block.block_type == "heading"]
        formulas = [block.text for block in canonical.blocks if block.block_type == "formula_placeholder"]

        return {
            "docxPath": str(path),
            "title": canonical.title,
            "paragraphCount": structure["paragraph_count"],
            "topLevelParagraphCount": len(doc.paragraphs),
            "tableCount": len(doc.tables),
            "sectionCount": max(0, len(canonical.sections) - 1),
            "headingCount": len(headings),
            "referenceCount": len(canonical.references),
            "formulaCount": len(formulas),
            "fieldCount": structure["field_count"],
            "bookmarkCount": structure["bookmark_count"],
            "embeddedObjectCount": structure["embedded_object_count"],
            "mathTypeObjectCount": math_objects["mathTypeObjectCount"],
            "equationCandidateCount": math_objects["equationCandidateCount"],
            "hasWordFields": bool(structure["field_count"]),
            "hasEmbeddedObjects": bool(structure["embedded_object_count"]),
            "pageMarginsCm": {
                "top": round(doc.sections[0].top_margin.cm, 2) if doc.sections else None,
                "bottom": round(doc.sections[0].bottom_margin.cm, 2) if doc.sections else None,
                "left": round(doc.sections[0].left_margin.cm, 2) if doc.sections else None,
                "right": round(doc.sections[0].right_margin.cm, 2) if doc.sections else None,
            },
            "firstHeadings": headings[:20],
            "formulaLabels": formulas[:20],
            "mathObjects": math_objects["items"][:20],
            "package": package,
        }

    def inspect_mathtype_objects(self, docx_path: str) -> Dict[str, object]:
        path = self._resolve_docx_path(docx_path)
        payload = _collect_math_object_items(str(path))
        payload["docxPath"] = str(path)
        return payload

    def inspect_word_equations(self, docx_path: str) -> Dict[str, object]:
        path = self._resolve_docx_path(docx_path)
        return inspect_word_equations(str(path))

    def inspect_cross_references(self, docx_path: str) -> Dict[str, object]:
        path = self._resolve_docx_path(docx_path)
        return inspect_cross_references(str(path))

    def inspect_reference_entries(self, docx_path: str) -> Dict[str, object]:
        path = self._resolve_docx_path(docx_path)
        return inspect_reference_entries(str(path))

    def read_mathtype_content(
        self,
        docx_path: str,
        *,
        math_object_index: Optional[int] = None,
        formats: Sequence[str] | None = None,
    ) -> Dict[str, object]:
        path = self._resolve_docx_path(docx_path)
        inspection = self.inspect_mathtype_objects(str(path))
        selected_indexes = None if math_object_index is None else [int(math_object_index)]
        requested_formats = list(
            formats
            or [
                MATHML_FORMAT,
                SERIALIZED_LATEX_FORMAT,
                PLAIN_TEX_FORMAT,
            ]
        )
        content_payload = self._get_mathtype_bridge().read_contents(
            str(path),
            math_object_indexes=selected_indexes,
            formats=requested_formats,
        )
        lookup = {int(item["mathObjectIndex"]): item for item in inspection["items"] if item.get("mathObjectIndex") is not None}
        merged_items: list[Dict[str, object]] = []
        for item in content_payload["items"]:
            math_idx = int(item["mathObjectIndex"])
            merged = dict(lookup.get(math_idx, {}))
            merged["mathObjectIndex"] = math_idx
            merged["content"] = dict(item["content"])
            merged_items.append(merged)
        return {
            "docxPath": str(path),
            "requestedFormats": requested_formats,
            "itemCount": len(merged_items),
            "supportedWriteFormats": content_payload.get(
                "supportedWriteFormats",
                [SERIALIZED_LATEX_FORMAT, MATHML_FORMAT, LATEX_INPUT_FORMAT],
            ),
            "items": merged_items,
        }

    def insert_mathtype_object(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        paragraph_index: Optional[int] = None,
        insert_position: str = "after",
        source_format: str = "blank",
        content: str = "",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        bridge_result = self._get_mathtype_bridge().insert_object(
            str(target),
            paragraph_index=paragraph_index,
            insert_position=insert_position,
            source_format=source_format,
            content=content,
        )
        inspection = self.inspect_mathtype_objects(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "paragraphIndex": paragraph_index,
            "insertPosition": insert_position,
            "sourceFormat": bridge_result.get("sourceFormat", source_format),
            "mathTypeObjectCount": inspection["mathTypeObjectCount"],
            "equationCandidateCount": inspection["equationCandidateCount"],
            "mathObjects": inspection["items"][-5:],
        }

    def write_mathtype_equation(
        self,
        docx_path: str,
        *,
        content: str,
        input_format: str = LATEX_INPUT_FORMAT,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        paragraph_index: Optional[int] = None,
        insert_position: str = "after",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        before_inspection = self.inspect_mathtype_objects(str(target))
        bridge_result = self._get_mathtype_bridge().insert_object(
            str(target),
            paragraph_index=paragraph_index,
            insert_position=insert_position,
            source_format=input_format,
            content=content,
        )
        after_inspection = self.inspect_mathtype_objects(str(target))
        inserted_item = _find_inserted_math_item(before_inspection["items"], after_inspection["items"])
        inserted_index = inserted_item.get("mathObjectIndex") if inserted_item else bridge_result.get("mathObjectIndex")
        content_item: Dict[str, object] = {}
        if inserted_index is not None:
            content_result = self.read_mathtype_content(
                str(target),
                math_object_index=int(inserted_index),
                formats=[MATHML_FORMAT, SERIALIZED_LATEX_FORMAT, PLAIN_TEX_FORMAT],
            )
            if content_result["items"]:
                content_item = content_result["items"][0]
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "paragraphIndex": paragraph_index,
            "insertPosition": insert_position,
            "inputFormat": bridge_result.get("sourceFormat", input_format),
            "insertedMathObjectIndex": int(inserted_index) if inserted_index is not None else None,
            "mathTypeObjectCountBefore": before_inspection["mathTypeObjectCount"],
            "mathTypeObjectCountAfter": after_inspection["mathTypeObjectCount"],
            "item": content_item or inserted_item or {},
        }

    def replace_mathtype_object_content(
        self,
        docx_path: str,
        *,
        math_object_index: int,
        content: str,
        input_format: str = SERIALIZED_LATEX_FORMAT,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        bridge_result = self._get_mathtype_bridge().replace_object_content(
            str(target),
            math_object_index=int(math_object_index),
            content=content,
            input_format=input_format,
        )
        content_result = self.read_mathtype_content(
            str(target),
            math_object_index=int(math_object_index),
            formats=[
                MATHML_FORMAT,
                SERIALIZED_LATEX_FORMAT,
                PLAIN_TEX_FORMAT,
            ],
        )
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "mathObjectIndex": int(math_object_index),
            "inputFormat": bridge_result.get("inputFormat", input_format),
            "supportedInputFormats": bridge_result.get(
                "supportedInputFormats",
                [SERIALIZED_LATEX_FORMAT, MATHML_FORMAT, LATEX_INPUT_FORMAT],
            ),
            "item": content_result["items"][0] if content_result["items"] else {},
        }

    def delete_mathtype_object(
        self,
        docx_path: str,
        *,
        math_object_index: int,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        before_inspection = self.inspect_mathtype_objects(str(target))
        deleted_item = next(
            (item for item in before_inspection["items"] if item.get("mathObjectIndex") == int(math_object_index)),
            {},
        )
        bridge_result = self._get_mathtype_bridge().delete_object(
            str(target),
            math_object_index=int(math_object_index),
        )
        after_inspection = self.inspect_mathtype_objects(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "mathObjectIndex": int(math_object_index),
            "deleted": bool(bridge_result.get("deleted", True)),
            "deletedItem": deleted_item,
            "mathTypeObjectCountBefore": before_inspection["mathTypeObjectCount"],
            "mathTypeObjectCountAfter": after_inspection["mathTypeObjectCount"],
            "remainingMathObjects": after_inspection["items"][-5:],
        }

    def convert_mathtype_to_word_equation(
        self,
        docx_path: str,
        *,
        math_object_index: Optional[int] = None,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        inspection = self.inspect_mathtype_objects(str(target))
        selected_items = [
            item
            for item in inspection["items"]
            if item.get("isMathType") and item.get("mathObjectIndex") is not None
        ]
        if math_object_index is not None:
            selected_items = [item for item in selected_items if int(item["mathObjectIndex"]) == int(math_object_index)]
        selected_indexes = [int(item["mathObjectIndex"]) for item in selected_items]
        content_result = self._get_mathtype_bridge().read_contents(
            str(target),
            math_object_indexes=selected_indexes,
            formats=[MATHML_FORMAT],
        )
        mathml_lookup = {
            int(item["mathObjectIndex"]): str(item["content"][MATHML_FORMAT])
            for item in content_result["items"]
        }
        replacements = []
        for item in selected_items:
            math_idx = int(item["mathObjectIndex"])
            mathml_text = mathml_lookup.get(math_idx)
            if not mathml_text:
                continue
            replacements.append(
                {
                    "paragraphIndex": int(item["paragraphIndex"]),
                    "mathObjectIndexInParagraph": int(item["mathObjectIndexInParagraph"]),
                    "mathml": mathml_text,
                }
            )
        patch_result = replace_mathtype_objects_with_omml(str(target), replacements)
        after_inspection = self.inspect_mathtype_objects(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "requestedMathObjectIndex": math_object_index,
            "convertedCount": patch_result["convertedCount"],
            "remainingMathTypeObjectCount": after_inspection["mathTypeObjectCount"],
            "remainingEquationCandidateCount": after_inspection["equationCandidateCount"],
        }

    def convert_word_equation_to_mathtype(
        self,
        docx_path: str,
        *,
        word_equation_index: Optional[int] = None,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        before_word_equations = self.inspect_word_equations(str(target))
        before_mathtype = self.inspect_mathtype_objects(str(target))
        selected_items = list(before_word_equations["items"])
        if word_equation_index is not None:
            selected_items = [
                item
                for item in selected_items
                if int(item["wordEquationIndex"]) == int(word_equation_index)
            ]
        bridge = self._get_mathtype_bridge()
        conversion_items = [
            {
                "wordEquationIndex": int(item["wordEquationIndex"]),
                "mathml": omml_to_mathml(str(item["omml"])),
            }
            for item in selected_items
        ]
        converted = 0
        if conversion_items:
            if hasattr(bridge, "convert_word_equation_objects"):
                bridge.convert_word_equation_objects(
                    str(target),
                    items=conversion_items,
                )
                converted = len(conversion_items)
            else:
                for item in sorted(conversion_items, key=lambda current: int(current["wordEquationIndex"]), reverse=True):
                    bridge.convert_word_equation_object(
                        str(target),
                        word_equation_index=int(item["wordEquationIndex"]),
                        mathml=str(item["mathml"]),
                    )
                    converted += 1
        after_word_equations = self.inspect_word_equations(str(target))
        after_mathtype = self.inspect_mathtype_objects(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "requestedWordEquationIndex": word_equation_index,
            "convertedCount": converted,
            "wordEquationCountBefore": before_word_equations["wordEquationCount"],
            "wordEquationCountAfter": after_word_equations["wordEquationCount"],
            "mathTypeObjectCountBefore": before_mathtype["mathTypeObjectCount"],
            "mathTypeObjectCountAfter": after_mathtype["mathTypeObjectCount"],
            "convertedItems": [
                {
                    "wordEquationIndex": int(item["wordEquationIndex"]),
                    "paragraphIndex": int(item["paragraphIndex"]),
                }
                for item in selected_items
            ],
        }

    def convert_word_equation_to_mathtype_official(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "璁烘枃鑽夌",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        before_word_equations = self.inspect_word_equations(str(target))
        before_mathtype = self.inspect_mathtype_objects(str(target))
        official_result = self._get_mathtype_official_bridge().convert_document(str(target))
        after_word_equations = self.inspect_word_equations(str(target))
        after_mathtype = self.inspect_mathtype_objects(str(target))
        converted_count = max(
            0,
            int(before_word_equations["wordEquationCount"]) - int(after_word_equations["wordEquationCount"]),
        )
        new_mathtype_count = max(
            0,
            int(after_mathtype["mathTypeObjectCount"]) - int(before_mathtype["mathTypeObjectCount"]),
        )
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "officialWorkflowUsed": True,
            "workflow": [
                "Write formulas as Word native equations (OMML).",
                "Select the whole document and run MathType Convert Equations.",
                "Convert OMML equations to MathType OLE objects.",
                "Run MathType Format Equations with New Equation preferences.",
                "Save and close the document.",
            ],
            "convertedCount": converted_count,
            "newMathTypeObjectCount": new_mathtype_count,
            "wordEquationCountBefore": before_word_equations["wordEquationCount"],
            "wordEquationCountAfter": after_word_equations["wordEquationCount"],
            "mathTypeObjectCountBefore": before_mathtype["mathTypeObjectCount"],
            "mathTypeObjectCountAfter": after_mathtype["mathTypeObjectCount"],
            "convertDialogText": official_result.get("convertDialogText", ""),
            "formatDialogText": official_result.get("formatDialogText", ""),
        }

    def add_cross_reference(
        self,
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
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        result = add_cross_reference(
            str(target),
            source_paragraph_index=int(source_paragraph_index),
            target_paragraph_index=None if target_paragraph_index is None else int(target_paragraph_index),
            target_bookmark_name=target_bookmark_name,
            display_text=display_text,
            prefix_text=prefix_text,
            suffix_text=suffix_text,
            insert_position=insert_position,
            create_bookmark_if_missing=bool(create_bookmark_if_missing),
            hyperlink=bool(hyperlink),
        )
        inspection = self.inspect_cross_references(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "sourceParagraphIndex": int(source_paragraph_index),
            "targetParagraphIndex": result["targetParagraphIndex"],
            "bookmarkName": result["bookmarkName"],
            "createdBookmark": bool(result["createdBookmark"]),
            "refFieldCount": inspection["refFieldCount"],
            "brokenRefFieldCount": inspection["brokenRefFieldCount"],
            "fieldInstruction": result["fieldInstruction"],
        }

    def repair_cross_references(
        self,
        docx_path: str,
        *,
        bookmark_rename_map: Optional[Dict[str, str]] = None,
        bookmark_target_map: Optional[Dict[str, int]] = None,
        recreate_missing_bookmarks: bool = True,
        refresh_visible_text: bool = True,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        result = repair_cross_references(
            str(target),
            bookmark_rename_map=bookmark_rename_map or {},
            bookmark_target_map=bookmark_target_map or {},
            recreate_missing_bookmarks=bool(recreate_missing_bookmarks),
            refresh_visible_text=bool(refresh_visible_text),
        )
        inspection = self.inspect_cross_references(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "refFieldCount": inspection["refFieldCount"],
            "brokenRefFieldCountAfter": inspection["brokenRefFieldCount"],
            "brokenRefFieldCountBefore": result["brokenRefFieldCountBefore"],
            "renamedFieldCount": result["renamedFieldCount"],
            "createdBookmarkCount": result["createdBookmarkCount"],
            "refreshedFieldCount": result["refreshedFieldCount"],
            "repairedFieldCount": result["repairedFieldCount"],
            "unresolvedFields": result["unresolvedFields"],
        }

    def insert_reference_entry(
        self,
        docx_path: str,
        *,
        reference_text: str,
        reference_index: Optional[int] = None,
        format_profile_path: str = "",
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        result = insert_reference_entry(
            str(target),
            reference_text=reference_text,
            reference_index=reference_index,
        )
        self.fix_reference_layout(
            str(target),
            output_path=str(target),
            overwrite=True,
            base_name=base_name,
            format_profile_path=format_profile_path,
        )
        reference_inspection = self.inspect_reference_entries(str(target))
        crossref_inspection = self.inspect_cross_references(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "insertedReferenceIndex": result["insertedReferenceIndex"],
            "insertedParagraphIndex": result["insertedParagraphIndex"],
            "bookmarkName": result["bookmarkName"],
            "referenceCount": reference_inspection["referenceCount"],
            "refFieldCount": crossref_inspection["refFieldCount"],
            "brokenRefFieldCount": crossref_inspection["brokenRefFieldCount"],
            "renamedReferenceBookmarks": result["renamedReferenceBookmarks"],
            "items": reference_inspection["items"],
        }

    def insert_reference_citation(
        self,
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
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        result = insert_reference_citation(
            str(target),
            source_paragraph_index=int(source_paragraph_index),
            reference_index=reference_index,
            reference_paragraph_index=reference_paragraph_index,
            reference_bookmark_name=reference_bookmark_name,
            prefix_text=prefix_text,
            suffix_text=suffix_text,
            insert_position=insert_position,
            hyperlink=bool(hyperlink),
        )
        crossref_inspection = self.inspect_cross_references(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "sourceParagraphIndex": result["sourceParagraphIndex"],
            "targetParagraphIndex": result["targetParagraphIndex"],
            "bookmarkName": result["bookmarkName"],
            "citationText": result["citationText"],
            "fieldInstruction": result["fieldInstruction"],
            "refFieldCount": crossref_inspection["refFieldCount"],
            "brokenRefFieldCount": crossref_inspection["brokenRefFieldCount"],
        }

    def replace_reference_token_with_citation(
        self,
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
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        result = replace_reference_token_with_citation(
            str(target),
            source_paragraph_index=int(source_paragraph_index),
            token_text=token_text,
            reference_index=reference_index,
            reference_paragraph_index=reference_paragraph_index,
            reference_bookmark_name=reference_bookmark_name,
            prefix_text=prefix_text,
            suffix_text=suffix_text,
            hyperlink=bool(hyperlink),
        )
        crossref_inspection = self.inspect_cross_references(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "sourceParagraphIndex": result["sourceParagraphIndex"],
            "targetParagraphIndex": result["targetParagraphIndex"],
            "bookmarkName": result["bookmarkName"],
            "citationText": result["citationText"],
            "fieldInstruction": result["fieldInstruction"],
            "replacedToken": result["replacedToken"],
            "refFieldCount": crossref_inspection["refFieldCount"],
            "brokenRefFieldCount": crossref_inspection["brokenRefFieldCount"],
        }

    def list_paragraphs(self, docx_path: str, start: int = 0, limit: int = 50, text_filter: str = "") -> Dict[str, object]:
        path = self._resolve_docx_path(docx_path)
        canonical = load_docx_canonical(str(path))
        doc = Document(str(path))
        items: List[Dict[str, object]] = []
        filter_text = text_filter.strip()

        for block in canonical.blocks:
            paragraph_index = int(block.metadata.get("paragraph_index", block.order_index))
            paragraph = doc.paragraphs[paragraph_index]
            preview = _paragraph_preview(paragraph.text)
            if filter_text and filter_text not in paragraph.text and filter_text not in preview:
                continue
            markup = analyze_paragraph_markup(paragraph)
            items.append(
                {
                    "index": paragraph_index,
                    "styleName": block.metadata.get("style_name", ""),
                    "blockType": block.block_type,
                    "sectionPath": block.metadata.get("section_path", ""),
                    "text": preview,
                    "alignment": paragraph.alignment,
                    "leftIndentPt": _length_pt(paragraph.paragraph_format.left_indent),
                    "firstLineIndentPt": _length_pt(paragraph.paragraph_format.first_line_indent),
                    "fontSizePt": _first_visible_run_font_size(paragraph),
                    "hasWordFields": markup.has_word_fields,
                    "hasEmbeddedObjects": markup.has_embedded_objects,
                }
            )

        bounded_start = max(0, int(start))
        bounded_limit = max(1, int(limit))
        sliced = items[bounded_start : bounded_start + bounded_limit]
        return {
            "docxPath": str(path),
            "paragraphCount": len(doc.paragraphs),
            "matchedCount": len(items),
            "start": bounded_start,
            "limit": bounded_limit,
            "items": sliced,
        }

    def save_as_next_version(self, docx_path: str, output_dir: str = "", base_name: str = "论文草稿") -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target_dir = Path(output_dir).expanduser().resolve() if output_dir else source.parent
        target_dir.mkdir(parents=True, exist_ok=True)
        target = target_dir / _make_version_file_name(target_dir, base_name)
        shutil.copy2(source, target)
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "created": True,
        }

    def apply_format_profile(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        format_profile_path: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        profile = self._load_format_profile(format_profile_path)
        profile_path = str(profile.pop("__profile_path__", ""))
        canonical = load_docx_canonical(str(source))
        target = self._resolve_output_path(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

        export_profile = dict(profile)
        export_profile["word_postprocess_if_available"] = False
        output_docx = export_canonical_to_docx(canonical, str(target), format_profile=export_profile)
        xml_result = _apply_xml_layout_fixes(output_docx, canonical, profile)
        word_result = postprocess_docx_with_word(output_docx, canonical, profile)
        audit = audit_docx_format(output_docx, canonical, export_profile)
        structure = inspect_docx_structure(output_docx)
        package = inspect_docx_package(output_docx)

        return {
            "sourceDocx": str(source),
            "outputDocx": output_docx,
            "formatProfilePath": profile_path,
            "wordPostprocess": word_result,
            "xmlPostprocess": xml_result,
            "auditPassed": audit["passed"],
            "auditIssueCount": audit["issue_count"],
            "auditIssues": audit["issues"][:50],
            "fieldCount": structure["field_count"],
            "bookmarkCount": structure["bookmark_count"],
            "embeddedObjectCount": structure["embedded_object_count"],
            "package": package,
        }

    def apply_thesis_format(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Dict[str, object]:
        return self.apply_format_profile(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            format_profile_path=str(self.default_format_profile_path),
            overwrite=overwrite,
            base_name=base_name,
        )

    def audit_document_format(self, docx_path: str, format_profile_path: str = "") -> Dict[str, object]:
        path = self._resolve_docx_path(docx_path)
        profile = self._load_format_profile(format_profile_path)
        profile_path = str(profile.pop("__profile_path__", ""))
        canonical = load_docx_canonical(str(path))
        audit = audit_docx_format(str(path), canonical, profile)
        audit["formatProfilePath"] = profile_path
        return audit

    def fix_reference_layout(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        format_profile_path: str = "",
        left_indent_pt: float = 24.0,
        hanging_indent_pt: float = 24.0,
        line_spacing_pt: float = 20.0,
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        profile = self._load_format_profile(format_profile_path)
        profile.pop("__profile_path__", None)

        doc = Document(str(target))
        heading_found = False
        modified = 0
        visited_candidates = 0

        config: Dict[str, object] = {
            "alignment": WD_ALIGN_PARAGRAPH.LEFT,
            "left_indent_pt": float(left_indent_pt),
            "hanging_indent_pt": float(hanging_indent_pt),
            "line_spacing_rule": WD_LINE_SPACING.EXACTLY,
            "line_spacing_pt": float(line_spacing_pt),
        }
        for key in ("reference_font_name", "reference_east_asia_font_name", "reference_symbol_font_name", "reference_font_size_pt"):
            if key not in profile:
                continue
            mapped = {
                "reference_font_name": "font_name",
                "reference_east_asia_font_name": "east_asia_font_name",
                "reference_symbol_font_name": "symbol_font_name",
                "reference_font_size_pt": "font_size_pt",
            }[key]
            config[mapped] = profile[key]

        for paragraph in doc.paragraphs:
            text = paragraph.text.strip()
            style_name = (paragraph.style.name or "").strip()
            if _is_reference_heading(text):
                heading_found = True
                continue
            if heading_found and style_name.startswith("Heading"):
                break
            if not heading_found:
                continue
            if not text:
                continue
            if not REFERENCE_INDEX_RE.match(text):
                continue

            visited_candidates += 1
            normalized = _apply_reference_text_with_tab(paragraph, text)
            _clear_paragraph_tab_stops(paragraph)
            _apply_run_formatting(paragraph, config, apply_paragraph=True)
            _set_left_tab_stop(paragraph, float(left_indent_pt))
            modified += 1

        doc.save(str(target))
        canonical = load_docx_canonical(str(target))
        xml_result = _apply_xml_layout_fixes(str(target), canonical, profile)
        word_result = {"applied": False, "reason": "disabled"}
        if bool(profile.get("word_postprocess_if_available", True)):
            word_result = _postprocess_reference_layout_with_word(
                str(target),
                left_indent_chars=float(profile.get("reference_left_indent_chars", 2.0) or 2.0),
                first_line_indent_chars=float(profile.get("reference_first_line_indent_chars", -2.0) or -2.0),
            )
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "modifiedParagraphCount": modified,
            "visitedCandidateCount": visited_candidates,
            "headingFound": heading_found,
            "xmlPostprocess": xml_result,
            "wordPostprocess": word_result,
        }

    def fix_formula_layout(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        format_profile_path: str = "",
        side_cell_width_pt: float = 72.0,
        line_spacing_pt: float = 20.0,
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        profile = self._load_format_profile(format_profile_path)
        profile.pop("__profile_path__", None)
        profile["word_postprocess_if_available"] = True
        profile["formula_word_layout"] = "borderless_table"
        profile["formula_side_cell_width_pt"] = float(side_cell_width_pt)
        profile["formula_placeholder_line_spacing_pt"] = float(line_spacing_pt)

        canonical = load_docx_canonical(str(target))
        result = postprocess_docx_with_word(str(target), canonical, profile)
        result["sourceDocx"] = str(source)
        result["outputDocx"] = str(target)
        return result

    def fix_mathtype_equation_layout(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        format_profile_path: str = "",
        side_cell_width_pt: float = 72.0,
        line_spacing_pt: float = 20.0,
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        inspection = self.inspect_mathtype_objects(str(source))
        result = self.fix_formula_layout(
            str(source),
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            format_profile_path=format_profile_path,
            side_cell_width_pt=side_cell_width_pt,
            line_spacing_pt=line_spacing_pt,
        )
        result["mathTypeObjectCount"] = inspection["mathTypeObjectCount"]
        result["equationCandidateCount"] = inspection["equationCandidateCount"]
        result["mathObjects"] = inspection["items"][:20]
        return result

    def format_mathtype_paragraphs(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        alignment: str = "left",
        line_spacing_rule: str = "at_least",
        line_spacing_pt: float = 20.0,
        first_line_indent_pt: float = 0.0,
        left_indent_pt: float = 0.0,
        space_before_pt: float = 0.0,
        space_after_pt: float = 0.0,
        clear_tabs: bool = True,
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        inspection = self.inspect_mathtype_objects(str(target))
        paragraph_indexes = sorted(
            {
                int(item["paragraphIndex"])
                for item in inspection["items"]
                if int(item["paragraphIndex"]) >= 0 and bool(item["isEquationCandidate"])
            }
        )

        alignment_value = _alignment_value(alignment)
        if alignment_value is None:
            raise ValueError(f"不支持的对齐方式: {alignment}")
        rule_value = _line_spacing_rule_value(line_spacing_rule)
        if rule_value is None:
            raise ValueError(f"不支持的行距规则: {line_spacing_rule}")

        doc = Document(str(target))
        config: Dict[str, object] = {
            "alignment": alignment_value,
            "line_spacing_rule": rule_value,
            "line_spacing_pt": float(line_spacing_pt),
            "first_line_indent_pt": float(first_line_indent_pt),
            "left_indent_pt": float(left_indent_pt),
            "space_before_pt": float(space_before_pt),
            "space_after_pt": float(space_after_pt),
        }

        modified = 0
        for paragraph_index in paragraph_indexes:
            if paragraph_index >= len(doc.paragraphs):
                continue
            paragraph = doc.paragraphs[paragraph_index]
            if clear_tabs:
                _clear_paragraph_tabs(paragraph)
            _apply_run_formatting(paragraph, config, apply_paragraph=True)
            modified += 1

        doc.save(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "mathTypeObjectCount": inspection["mathTypeObjectCount"],
            "equationCandidateCount": inspection["equationCandidateCount"],
            "modifiedParagraphCount": modified,
            "paragraphIndexes": paragraph_indexes,
        }

    def format_paragraph_range(
        self,
        docx_path: str,
        *,
        start_paragraph: int,
        end_paragraph: Optional[int] = None,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        font_name: str = "",
        east_asia_font_name: str = "",
        symbol_font_name: str = "",
        font_size_pt: Optional[float] = None,
        bold: Optional[bool] = None,
        italic: Optional[bool] = None,
        alignment: str = "",
        first_line_indent_pt: Optional[float] = None,
        first_line_indent_chars: Optional[float] = None,
        hanging_indent_pt: Optional[float] = None,
        left_indent_pt: Optional[float] = None,
        right_indent_pt: Optional[float] = None,
        line_spacing_rule: str = "",
        line_spacing_pt: Optional[float] = None,
        space_before_pt: Optional[float] = None,
        space_after_pt: Optional[float] = None,
        clear_tabs: bool = False,
        tab_stop_pt: Optional[float] = None,
        include_empty: bool = False,
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        doc = Document(str(target))
        paragraph_total = len(doc.paragraphs)
        start_index = max(0, int(start_paragraph))
        end_index = start_index if end_paragraph is None else min(int(end_paragraph), paragraph_total - 1)
        if start_index >= paragraph_total:
            raise IndexError(f"起始段落超出范围: {start_index}, 总段落数: {paragraph_total}")
        if end_index < start_index:
            raise ValueError(f"结束段落不能小于起始段落: {start_index} > {end_index}")

        base_config: Dict[str, object] = {}
        if font_name.strip():
            base_config["font_name"] = font_name.strip()
        if east_asia_font_name.strip():
            base_config["east_asia_font_name"] = east_asia_font_name.strip()
        if symbol_font_name.strip():
            base_config["symbol_font_name"] = symbol_font_name.strip()
        if font_size_pt is not None:
            base_config["font_size_pt"] = float(font_size_pt)
        if bold is not None:
            base_config["bold"] = bool(bold)
        if italic is not None:
            base_config["italic"] = bool(italic)
        if alignment.strip():
            alignment_value = _alignment_value(alignment)
            if alignment_value is None:
                raise ValueError(f"不支持的对齐方式: {alignment}")
            base_config["alignment"] = alignment_value
        if first_line_indent_pt is not None:
            base_config["first_line_indent_pt"] = float(first_line_indent_pt)
        if hanging_indent_pt is not None:
            base_config["hanging_indent_pt"] = float(hanging_indent_pt)
        if left_indent_pt is not None:
            base_config["left_indent_pt"] = float(left_indent_pt)
        if right_indent_pt is not None:
            base_config["right_indent_pt"] = float(right_indent_pt)
        if line_spacing_rule.strip():
            rule_value = _line_spacing_rule_value(line_spacing_rule)
            if rule_value is None:
                raise ValueError(f"不支持的行距规则: {line_spacing_rule}")
            base_config["line_spacing_rule"] = rule_value
        if line_spacing_pt is not None:
            base_config["line_spacing_pt"] = float(line_spacing_pt)
        if space_before_pt is not None:
            base_config["space_before_pt"] = float(space_before_pt)
        if space_after_pt is not None:
            base_config["space_after_pt"] = float(space_after_pt)

        modified = 0
        for paragraph_index in range(start_index, end_index + 1):
            paragraph = doc.paragraphs[paragraph_index]
            if not include_empty and not paragraph.text.strip():
                continue
            config = dict(base_config)
            if first_line_indent_chars is not None and first_line_indent_pt is None and hanging_indent_pt is None:
                base_size = float(font_size_pt) if font_size_pt is not None else (_first_visible_run_font_size(paragraph) or 12.0)
                config["first_line_indent_pt"] = float(first_line_indent_chars) * base_size
            if clear_tabs:
                _clear_paragraph_tabs(paragraph)
            _apply_run_formatting(paragraph, config, apply_paragraph=True)
            if tab_stop_pt is not None:
                _set_left_tab_stop(paragraph, float(tab_stop_pt))
            modified += 1

        doc.save(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "startParagraph": start_index,
            "endParagraph": end_index,
            "modifiedParagraphCount": modified,
        }

    def format_all_tables(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        font_name: str = "",
        east_asia_font_name: str = "",
        symbol_font_name: str = "",
        font_size_pt: float = 9.0,
        alignment: str = "center",
        line_spacing_rule: str = "single",
        line_spacing_pt: Optional[float] = None,
        clear_tabs: bool = True,
    ) -> Dict[str, object]:
        source = self._resolve_docx_path(docx_path)
        target = self._prepare_copy_target(
            source,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )
        doc = Document(str(target))

        alignment_value = _alignment_value(alignment)
        if alignment_value is None:
            raise ValueError(f"不支持的表格段落对齐方式: {alignment}")
        line_rule_value = _line_spacing_rule_value(line_spacing_rule)
        if line_rule_value is None:
            raise ValueError(f"不支持的表格行距规则: {line_spacing_rule}")

        config: Dict[str, object] = {
            "alignment": alignment_value,
            "font_size_pt": float(font_size_pt),
            "first_line_indent_pt": 0.0,
            "left_indent_pt": 0.0,
            "space_before_pt": 0.0,
            "space_after_pt": 0.0,
            "line_spacing_rule": line_rule_value,
        }
        if line_spacing_pt is not None:
            config["line_spacing_pt"] = float(line_spacing_pt)
        if font_name.strip():
            config["font_name"] = font_name.strip()
        if east_asia_font_name.strip():
            config["east_asia_font_name"] = east_asia_font_name.strip()
        if symbol_font_name.strip():
            config["symbol_font_name"] = symbol_font_name.strip()

        paragraph_count = 0
        for table in doc.tables:
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for row in table.rows:
                for cell in row.cells:
                    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    for paragraph in cell.paragraphs:
                        if clear_tabs:
                            _clear_paragraph_tabs(paragraph)
                        _apply_run_formatting(paragraph, config, apply_paragraph=True)
                        paragraph_count += 1

        doc.save(str(target))
        return {
            "sourceDocx": str(source),
            "outputDocx": str(target),
            "tableCount": len(doc.tables),
            "formattedParagraphCount": paragraph_count,
        }
