# -*- coding: utf-8 -*-
from __future__ import annotations

import asyncio
import json
import os
import shutil
import sys
import tempfile
import unittest
from unittest import mock
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from lxml import etree


PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from paper_mcp_server.server import build_word_mcp_server
from paper_mcp_server.mathtype_support import MathTypeBridge, inspect_word_equations, normalize_mathtype_write_input
from paper_mcp_server.word_service import PaperWordMCPService


class FakeLiveBridge:
    def __init__(self, active_docx_path: str) -> None:
        self.active_docx_path = str(Path(active_docx_path).resolve())
        self.open_calls: list[str] = []
        self.replace_calls: list[dict[str, str]] = []
        self.save_calls = 0

    def list_open_documents(self) -> dict[str, object]:
        return {
            "documentCount": 1,
            "items": [self.get_active_document()],
        }

    def get_active_document(self) -> dict[str, object]:
        return {
            "name": Path(self.active_docx_path).name,
            "docxPath": self.active_docx_path,
            "saved": True,
            "readOnly": False,
        }

    def save_active_document(self) -> dict[str, object]:
        self.save_calls += 1
        return self.get_active_document()

    def open_or_activate_document(self, docx_path: str) -> dict[str, object]:
        resolved = str(Path(docx_path).resolve())
        self.open_calls.append(resolved)
        return {
            "name": Path(resolved).name,
            "docxPath": resolved,
            "saved": True,
            "readOnly": False,
        }

    def replace_active_document(self, staged_docx_path: str, active_docx_path: str) -> dict[str, object]:
        staged = Path(staged_docx_path).resolve()
        active = Path(active_docx_path).resolve()
        shutil.copy2(staged, active)
        self.replace_calls.append(
            {
                "stagedDocxPath": str(staged),
                "activeDocxPath": str(active),
            }
        )
        return {
            "name": active.name,
            "docxPath": str(active),
            "saved": True,
            "readOnly": False,
        }


class MathTypeInputNormalizationTests(unittest.TestCase):
    def test_mathml_input_uses_headless_clipboard_translator(self) -> None:
        normalized_format, normalized_text, translator = normalize_mathtype_write_input("<mi>x</mi>", "mathml")
        self.assertEqual(normalized_format, "mathml")
        self.assertEqual(translator, "MathML2 (Clipboard).tdl")
        self.assertIn("<math", normalized_text)
        self.assertIn('display="block"', normalized_text)

    def test_latex_input_uses_headless_latex_translator(self) -> None:
        normalized_format, normalized_text, translator = normalize_mathtype_write_input(r"\frac{a}{b}", "latex")
        self.assertEqual(normalized_format, "latex")
        self.assertEqual(translator, "LaTeX.tdl")
        self.assertEqual(normalized_text, r"\frac{a}{b}")


class _DummyPythonCom:
    def __init__(self) -> None:
        self.uninitialize_calls = 0

    def CoUninitialize(self) -> None:
        self.uninitialize_calls += 1


class _DummyWord:
    def __init__(self) -> None:
        self.quit_calls = 0

    def Quit(self) -> None:
        self.quit_calls += 1


class _DummyDoc:
    def __init__(self) -> None:
        self.save_calls = 0
        self.close_calls: list[bool] = []
        self.range_calls: list[tuple[int, int]] = []

    def Save(self) -> None:
        self.save_calls += 1

    def Close(self, save_changes: bool) -> None:
        self.close_calls.append(bool(save_changes))

    def Range(self, start: int, end: int):
        self.range_calls.append((int(start), int(end)))
        return {"start": int(start), "end": int(end)}


class _DummyRange:
    def __init__(self, start: int) -> None:
        self.Start = int(start)
        self.delete_calls = 0

    def Delete(self) -> None:
        self.delete_calls += 1


class _DummyEquation:
    def __init__(self, range_obj: _DummyRange) -> None:
        self.Range = range_obj


class MathTypeBridgeRoutingTests(unittest.TestCase):
    def _build_bridge_context(self) -> tuple[MathTypeBridge, _DummyPythonCom, _DummyWord, _DummyDoc]:
        bridge = MathTypeBridge()
        pythoncom = _DummyPythonCom()
        word = _DummyWord()
        doc = _DummyDoc()
        bridge._open_word = mock.Mock(return_value=(pythoncom, word))
        bridge._open_document = mock.Mock(return_value=doc)
        bridge._run_mathtype_worker = mock.Mock(side_effect=AssertionError("worker path should not be used"))
        return bridge, pythoncom, word, doc

    def test_insert_object_uses_direct_mathml_path_for_latex_and_mathml(self) -> None:
        for source_format, content in (
            ("latex", r"\frac{1}{x}"),
            ("mathml", '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math>'),
        ):
            with self.subTest(source_format=source_format):
                bridge, pythoncom, word, doc = self._build_bridge_context()
                target_range = object()
                bridge._resolve_target_range = mock.Mock(return_value=target_range)
                bridge._insert_object_from_mathml = mock.Mock(return_value=object())

                result = bridge.insert_object(
                    "C:/temp/demo.docx",
                    paragraph_index=3,
                    insert_position="before",
                    source_format=source_format,
                    content=content,
                )

                bridge._insert_object_from_mathml.assert_called_once_with(
                    doc,
                    target_range,
                    content=content,
                    input_format=source_format,
                )
                self.assertEqual(result["sourceFormat"], source_format)
                self.assertTrue(result["uiAutomationUsed"])
                self.assertEqual(doc.save_calls, 1)
                self.assertEqual(doc.close_calls, [False])
                self.assertEqual(word.quit_calls, 1)
                self.assertEqual(pythoncom.uninitialize_calls, 1)

    def test_replace_object_content_uses_direct_mathml_path_for_latex_and_mathml(self) -> None:
        for input_format, content in (
            ("latex", r"\mathcal{M}=(\mathcal{O},\mathcal{A})"),
            ("mathml", '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>M</mi></math>'),
        ):
            with self.subTest(input_format=input_format):
                bridge, pythoncom, word, doc = self._build_bridge_context()
                target_range = mock.Mock()
                target_shape = mock.Mock()
                target_shape.Range = mock.Mock()
                target_shape.Range.Duplicate = target_range
                bridge._enumerate_math_objects = mock.Mock(return_value=[{"shape": target_shape}])
                bridge._build_mathml_from_input = mock.Mock(return_value="<math/>")
                fake_dll_bridge = mock.Mock()
                fake_dll_bridge.__enter__ = mock.Mock(return_value=fake_dll_bridge)
                fake_dll_bridge.__exit__ = mock.Mock(return_value=None)

                with mock.patch("paper_mcp_server.mathtype_support._MathTypeDllBridge", return_value=fake_dll_bridge):
                    result = bridge.replace_object_content(
                        "C:/temp/demo.docx",
                        math_object_index=0,
                        content=content,
                        input_format=input_format,
                    )

                bridge._build_mathml_from_input.assert_called_once_with(content, input_format)
                fake_dll_bridge.create_clipboard_object_from_text.assert_called_once_with("<math/>", "mathml")
                self.assertEqual(result["inputFormat"], input_format)
                self.assertTrue(result["uiAutomationUsed"])
                self.assertEqual(doc.save_calls, 1)
                self.assertEqual(doc.close_calls, [False])
                self.assertEqual(word.quit_calls, 1)
                self.assertEqual(pythoncom.uninitialize_calls, 1)

    def test_convert_word_equation_uses_direct_mathml_insert_path(self) -> None:
        bridge, pythoncom, word, doc = self._build_bridge_context()
        equation_range = _DummyRange(start=12)
        bridge._enumerate_word_equations = mock.Mock(return_value=[_DummyEquation(equation_range)])
        bridge._insert_object_from_mathml = mock.Mock(return_value=object())

        result = bridge.convert_word_equation_object(
            "C:/temp/demo.docx",
            word_equation_index=0,
            mathml='<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math>',
        )

        self.assertEqual(equation_range.delete_calls, 1)
        self.assertEqual(doc.range_calls, [(12, 12)])
        bridge._insert_object_from_mathml.assert_called_once_with(
            doc,
            {"start": 12, "end": 12},
            content='<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math>',
            input_format="mathml",
        )
        self.assertTrue(result["converted"])
        self.assertTrue(result["uiAutomationUsed"])
        self.assertEqual(doc.save_calls, 1)
        self.assertEqual(doc.close_calls, [False])
        self.assertEqual(word.quit_calls, 1)
        self.assertEqual(pythoncom.uninitialize_calls, 1)

    def test_convert_word_equation_batch_reuses_one_word_session(self) -> None:
        bridge, pythoncom, word, doc = self._build_bridge_context()
        late_range = _DummyRange(start=20)
        early_range = _DummyRange(start=12)
        bridge._enumerate_word_equations = mock.Mock(
            side_effect=[
                [_DummyEquation(early_range), _DummyEquation(late_range)],
                [_DummyEquation(early_range)],
            ]
        )
        bridge._insert_object_from_mathml = mock.Mock(return_value=object())

        result = bridge.convert_word_equation_objects(
            "C:/temp/demo.docx",
            items=[
                {
                    "wordEquationIndex": 0,
                    "mathml": '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math>',
                },
                {
                    "wordEquationIndex": 1,
                    "mathml": '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>y</mi></math>',
                },
            ],
        )

        self.assertEqual(late_range.delete_calls, 1)
        self.assertEqual(early_range.delete_calls, 1)
        self.assertEqual(doc.range_calls, [(20, 20), (12, 12)])
        self.assertEqual(bridge._insert_object_from_mathml.call_count, 2)
        first_call = bridge._insert_object_from_mathml.call_args_list[0]
        second_call = bridge._insert_object_from_mathml.call_args_list[1]
        self.assertEqual(first_call.args[1], {"start": 20, "end": 20})
        self.assertEqual(second_call.args[1], {"start": 12, "end": 12})
        self.assertEqual(result["convertedCount"], 2)
        self.assertTrue(result["uiAutomationUsed"])
        self.assertEqual(doc.save_calls, 1)
        self.assertEqual(doc.close_calls, [False])
        self.assertEqual(word.quit_calls, 1)
        self.assertEqual(pythoncom.uninitialize_calls, 1)


class FakeMathTypeBridge:
    def __init__(self) -> None:
        self.insert_calls: list[dict[str, object]] = []
        self.replace_calls: list[dict[str, object]] = []
        self.delete_calls: list[dict[str, object]] = []
        self.convert_word_equation_calls: list[dict[str, object]] = []

    def _replace_word_equation_with_dummy_mathtype(self, docx_path: str, word_equation_index: int) -> None:
        namespaces = {
            "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
            "o": "urn:schemas-microsoft-com:office:office",
            "v": "urn:schemas-microsoft-com:vml",
            "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        }
        source = Path(docx_path)
        with ZipFile(source, "r") as archive:
            document_xml = archive.read("word/document.xml")
            root = etree.fromstring(document_xml)

        equations = root.xpath(".//m:oMath[not(ancestor::m:oMath)]", namespaces=namespaces)
        if word_equation_index < 0 or word_equation_index >= len(equations):
            raise IndexError(f"Word 原生公式索引越界: {word_equation_index}")
        target = equations[word_equation_index]
        parent = target.getparent()
        if parent is None:
            raise RuntimeError("无法定位 Word 原生公式父节点。")
        replacement = parse_xml(
            '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:o="urn:schemas-microsoft-com:office:office" '
            'xmlns:v="urn:schemas-microsoft-com:vml" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<w:object>'
            '<v:shape id="shape_fake_eq" style="width:1pt;height:1pt"/>'
            '<o:OLEObject ProgID="Equation.DSMT4" ShapeID="shape_fake_eq" r:id="rIdMathTypeFake"/>'
            "</w:object>"
            "</w:r>"
        )
        insert_at = parent.index(target)
        parent.remove(target)
        parent.insert(insert_at, replacement)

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

    def read_contents(
        self,
        docx_path: str,
        *,
        math_object_indexes=None,
        formats=None,
    ) -> dict[str, object]:
        requested = list(formats or ["mathml"])
        payload = {
            "mathml": '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi><mo>+</mo><mn>1</mn></math>',
            "serialized_latex": "% MathType!MTEF!2!1!+-\n\\[x+1\\]",
            "plain_tex": "% MathType!MTEF!2!1!+-\n$$x+1$$",
            "latex_visible": "\\[x+1\\]",
            "plain_tex_visible": "$$x+1$$",
        }
        indexes = list(math_object_indexes or [0])
        return {
            "docxPath": str(docx_path),
            "requestedFormats": requested,
            "itemCount": len(indexes),
            "supportedWriteFormats": ["serialized_latex", "mathml", "latex"],
            "items": [
                {
                    "mathObjectIndex": int(index),
                    "progId": "Equation.DSMT4",
                    "content": {name: payload[name] for name in requested if name in payload} | {
                        key: value
                        for key, value in payload.items()
                        if key in {"latex_visible", "plain_tex_visible"}
                        and (key.startswith("latex") or key.startswith("plain_tex"))
                    },
                }
                for index in indexes
            ],
        }

    def insert_object(
        self,
        docx_path: str,
        *,
        paragraph_index=None,
        insert_position="after",
        source_format="blank",
        content="",
    ) -> dict[str, object]:
        self.insert_calls.append(
            {
                "docxPath": str(docx_path),
                "paragraphIndex": paragraph_index,
                "insertPosition": insert_position,
                "sourceFormat": source_format,
                "content": content,
            }
        )
        return {
            "docxPath": str(docx_path),
            "paragraphIndex": paragraph_index,
            "insertPosition": insert_position,
            "sourceFormat": source_format,
            "mathObjectIndex": 0,
        }

    def replace_object_content(
        self,
        docx_path: str,
        *,
        math_object_index: int,
        content: str,
        input_format: str = "serialized_latex",
    ) -> dict[str, object]:
        self.replace_calls.append(
            {
                "docxPath": str(docx_path),
                "mathObjectIndex": math_object_index,
                "content": content,
                "inputFormat": input_format,
            }
        )
        return {
            "docxPath": str(docx_path),
            "mathObjectIndex": math_object_index,
            "inputFormat": input_format,
            "supportedInputFormats": ["serialized_latex", "mathml", "latex"],
        }

    def delete_object(
        self,
        docx_path: str,
        *,
        math_object_index: int,
    ) -> dict[str, object]:
        self.delete_calls.append(
            {
                "docxPath": str(docx_path),
                "mathObjectIndex": math_object_index,
            }
        )
        return {
            "docxPath": str(docx_path),
            "mathObjectIndex": math_object_index,
            "deleted": True,
        }

    def convert_word_equation_object(
        self,
        docx_path: str,
        *,
        word_equation_index: int,
        mathml: str,
    ) -> dict[str, object]:
        self.convert_word_equation_calls.append(
            {
                "docxPath": str(docx_path),
                "wordEquationIndex": word_equation_index,
                "mathml": mathml,
            }
        )
        self._replace_word_equation_with_dummy_mathtype(str(docx_path), int(word_equation_index))
        return {
            "docxPath": str(docx_path),
            "wordEquationIndex": int(word_equation_index),
            "converted": True,
        }

    def convert_word_equation_objects(
        self,
        docx_path: str,
        *,
        items,
    ) -> dict[str, object]:
        normalized_items = [
            {
                "docxPath": str(docx_path),
                "wordEquationIndex": int(item["wordEquationIndex"]),
                "mathml": str(item["mathml"]),
            }
            for item in items
        ]
        self.convert_word_equation_calls.extend(normalized_items)
        for item in sorted(normalized_items, key=lambda current: int(current["wordEquationIndex"]), reverse=True):
            self._replace_word_equation_with_dummy_mathtype(str(docx_path), int(item["wordEquationIndex"]))
        return {
            "docxPath": str(docx_path),
            "convertedCount": len(normalized_items),
            "converted": True,
        }


class FakeMathTypeOfficialBridge(FakeMathTypeBridge):
    def __init__(self) -> None:
        super().__init__()
        self.official_calls: list[dict[str, object]] = []

    def convert_document(self, docx_path: str) -> dict[str, object]:
        path = str(Path(docx_path).resolve())
        self.official_calls.append({"docxPath": path})
        inspection = inspect_word_equations(path)
        for item in sorted(
            inspection["items"],
            key=lambda current: int(current["wordEquationIndex"]),
            reverse=True,
        ):
            self._replace_word_equation_with_dummy_mathtype(path, int(item["wordEquationIndex"]))
        return {
            "docxPath": path,
            "officialWorkflowUsed": True,
            "convertDialogText": "以下公式被更新: 1 Word 2007 及以上 (OMML) 公式",
            "formatDialogText": "以下公式被更新: 1 MathType 公式对象",
        }


class PaperWordMCPServiceTestCase(unittest.TestCase):
    def _append_field(self, paragraph, instruction: str, visible_text: str) -> None:
        run = OxmlElement("w:r")
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        run.append(fld_begin)
        paragraph._p.append(run)

        run = OxmlElement("w:r")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = instruction
        run.append(instr)
        paragraph._p.append(run)

        run = OxmlElement("w:r")
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        run.append(fld_sep)
        paragraph._p.append(run)

        run = OxmlElement("w:r")
        text = OxmlElement("w:t")
        text.text = visible_text
        run.append(text)
        paragraph._p.append(run)

        run = OxmlElement("w:r")
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        run.append(fld_end)
        paragraph._p.append(run)

    def _append_bookmark(self, paragraph, bookmark_id: str, bookmark_name: str) -> None:
        original_text = paragraph.text
        paragraph.clear()
        paragraph.add_run("[")

        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), bookmark_id)
        start.set(qn("w:name"), bookmark_name)
        paragraph._p.append(start)
        paragraph.add_run("1")
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), bookmark_id)
        paragraph._p.append(end)
        if original_text.startswith("[1]"):
            suffix = original_text[len("[1]") :]
        else:
            suffix = "\tExisting reference."
        paragraph.add_run(suffix)

    def _append_dummy_mathtype_object(self, paragraph) -> None:
        run = OxmlElement("w:r")
        obj = parse_xml(
            '<w:object xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:o="urn:schemas-microsoft-com:office:office" '
            'xmlns:v="urn:schemas-microsoft-com:vml" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<v:shape id="shape1" style="width:1pt;height:1pt"/>'
            '<o:OLEObject ProgID="Equation.DSMT4" ShapeID="shape1" r:id="rId1"/>'
            "</w:object>"
        )
        run.append(obj)
        paragraph._p.append(run)

    def _append_dummy_word_equation(self, paragraph) -> None:
        equation = parse_xml(
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            "<m:r><m:t>x</m:t></m:r>"
            "</m:oMath>"
        )
        paragraph._p.append(equation)

    def _write_profile(self, path: Path) -> None:
        profile = {
            "page_margin_cm": 2.5,
            "title_font_name": "Times New Roman",
            "title_east_asia_font_name": "SimHei",
            "title_font_size_pt": 18,
            "title_bold": True,
            "title_alignment": "center",
            "heading_font_name": "Times New Roman",
            "heading_east_asia_font_name": "SimHei",
            "heading_alignment": "left",
            "heading_font_size_pt": 12,
            "heading1_font_size_pt": 15,
            "heading1_bold": True,
            "body_font_name": "Times New Roman",
            "body_east_asia_font_name": "SimSun",
            "body_font_size_pt": 12,
            "body_alignment": "justify",
            "body_first_line_indent_chars": 2,
            "body_line_spacing_rule": "exact",
            "body_line_spacing_pt": 20,
            "reference_font_name": "Times New Roman",
            "reference_east_asia_font_name": "SimSun",
            "reference_font_size_pt": 10.5,
            "reference_alignment": "left",
            "reference_left_indent_pt": 24,
            "reference_hanging_indent_pt": 24,
            "reference_line_spacing_rule": "exact",
            "reference_line_spacing_pt": 20,
            "table_body_font_name": "Times New Roman",
            "table_body_east_asia_font_name": "SimSun",
            "table_body_font_size_pt": 9,
            "table_body_alignment": "center",
            "table_body_first_line_indent_pt": 0,
            "table_body_line_spacing_rule": "single",
            "caption_font_name": "Times New Roman",
            "caption_east_asia_font_name": "SimSun",
            "caption_font_size_pt": 9,
            "caption_alignment": "center",
            "caption_first_line_indent_pt": 0,
            "caption_line_spacing_rule": "single",
            "formula_placeholder_alignment": "left",
            "formula_placeholder_first_line_indent_pt": 0,
            "formula_placeholder_line_spacing_rule": "at_least",
            "formula_placeholder_line_spacing_pt": 20,
            "embedded_object_alignment": "left",
            "embedded_object_first_line_indent_pt": 0,
            "embedded_object_line_spacing_rule": "at_least",
            "embedded_object_line_spacing_pt": 20,
            "word_postprocess_if_available": False,
        }
        path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")

    def _create_docx(self, path: Path) -> None:
        doc = Document()
        doc.add_paragraph("论文标题")
        doc.add_paragraph("1 引言", style="Heading 1")
        doc.add_paragraph("这是正文第一段。")
        formula = doc.add_paragraph()
        self._append_dummy_mathtype_object(formula)
        formula.add_run("(1)")
        doc.add_paragraph("参考文献", style="Heading 1")
        doc.add_paragraph("1. Example reference one.")
        table = doc.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "表格内容"
        path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(path))

    def _create_table_formula_docx(self, path: Path) -> None:
        doc = Document()
        doc.add_paragraph("论文标题")
        doc.add_paragraph("1 引言", style="Heading 1")
        doc.add_paragraph("表格公式前文。")
        table = doc.add_table(rows=1, cols=2)
        formula_paragraph = table.cell(0, 0).paragraphs[0]
        self._append_dummy_mathtype_object(formula_paragraph)
        table.cell(0, 1).paragraphs[0].add_run("(1)")
        doc.add_paragraph("表格公式后文。")
        path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(path))

    def _create_table_word_equation_docx(self, path: Path) -> None:
        doc = Document()
        doc.add_paragraph("论文标题")
        table = doc.add_table(rows=1, cols=2)
        equation_paragraph = table.cell(0, 0).paragraphs[0]
        self._append_dummy_word_equation(equation_paragraph)
        table.cell(0, 1).paragraphs[0].add_run("(1)")
        doc.add_paragraph("表格原生公式后文。")
        path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(path))

    def test_apply_format_profile_and_audit(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "source.docx"
            profile = root / "profile.json"
            self._create_docx(source)
            self._write_profile(profile)

            service = PaperWordMCPService(default_format_profile_path=str(profile))
            result = service.apply_format_profile(str(source), format_profile_path=str(profile))

            output = Path(result["outputDocx"])
            self.assertTrue(output.exists())
            self.assertTrue(result["auditPassed"])
            self.assertEqual(result["auditIssueCount"], 0)

            exported = Document(str(output))
            self.assertEqual(exported.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertAlmostEqual(exported.paragraphs[2].paragraph_format.first_line_indent.pt, 24.0, places=1)
            self.assertAlmostEqual(exported.paragraphs[5].paragraph_format.left_indent.pt, 24.0, places=1)
            self.assertAlmostEqual(exported.paragraphs[5].paragraph_format.first_line_indent.pt, -24.0, places=1)
            self.assertEqual(exported.paragraphs[5].text, "[1]\tExample reference one.")
            self.assertEqual(exported.tables[0].cell(0, 0).paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.CENTER)

    def test_reference_and_paragraph_tools(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "source.docx"
            profile = root / "profile.json"
            self._create_docx(source)
            self._write_profile(profile)

            service = PaperWordMCPService(default_format_profile_path=str(profile))

            listing = service.list_paragraphs(str(source), start=0, limit=10)
            self.assertEqual(listing["paragraphCount"], 6)
            self.assertEqual(listing["items"][4]["text"], "参考文献")

            math_objects = service.inspect_mathtype_objects(str(source))
            self.assertEqual(math_objects["mathTypeObjectCount"], 1)
            self.assertEqual(math_objects["equationCandidateCount"], 1)
            self.assertEqual(math_objects["items"][0]["paragraphIndex"], 3)
            self.assertTrue(math_objects["items"][0]["isMathType"])
            self.assertEqual(math_objects["items"][0]["mathObjectIndex"], 0)
            self.assertEqual(math_objects["items"][0]["mathObjectIndexInParagraph"], 0)

            reference_result = service.fix_reference_layout(str(source), format_profile_path=str(profile))
            reference_doc = Document(reference_result["outputDocx"])
            self.assertEqual(reference_doc.paragraphs[5].text, "[1]\tExample reference one.")
            self.assertAlmostEqual(reference_doc.paragraphs[5].paragraph_format.left_indent.pt, 24.0, places=1)
            self.assertAlmostEqual(reference_doc.paragraphs[5].paragraph_format.first_line_indent.pt, -24.0, places=1)

            paragraph_result = service.format_paragraph_range(
                str(source),
                start_paragraph=1,
                end_paragraph=2,
                font_name="Times New Roman",
                east_asia_font_name="SimSun",
                font_size_pt=16,
                alignment="left",
                first_line_indent_chars=2,
                line_spacing_rule="exact",
                line_spacing_pt=24,
            )
            paragraph_doc = Document(paragraph_result["outputDocx"])
            self.assertAlmostEqual(paragraph_doc.paragraphs[2].runs[0].font.size.pt, 16.0, places=1)
            self.assertAlmostEqual(paragraph_doc.paragraphs[2].paragraph_format.first_line_indent.pt, 32.0, places=1)
            self.assertEqual(paragraph_doc.paragraphs[2].paragraph_format.line_spacing_rule, WD_LINE_SPACING.EXACTLY)

            math_para_result = service.format_mathtype_paragraphs(str(source), line_spacing_pt=24)
            math_para_doc = Document(math_para_result["outputDocx"])
            self.assertEqual(math_para_result["modifiedParagraphCount"], 1)
            self.assertEqual(math_para_result["paragraphIndexes"], [3])
            self.assertEqual(math_para_doc.paragraphs[3].paragraph_format.line_spacing_rule, WD_LINE_SPACING.AT_LEAST)
            self.assertAlmostEqual(math_para_doc.paragraphs[3].paragraph_format.line_spacing.pt, 24.0, places=1)

    def test_fix_reference_layout_does_not_touch_numbered_headings_before_references(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "reference_heading_guard.docx"
            profile = root / "profile.json"

            doc = Document()
            doc.add_paragraph("论文标题")
            doc.add_paragraph("1 引言", style="Heading 1")
            doc.add_paragraph("1.1 研究背景", style="Heading 2")
            doc.add_paragraph("这是正文。")
            doc.add_paragraph("参考文献", style="Heading 1")
            doc.add_paragraph("1. Example reference one.")
            doc.save(str(source))
            self._write_profile(profile)

            service = PaperWordMCPService(default_format_profile_path=str(profile))
            result = service.fix_reference_layout(str(source), format_profile_path=str(profile))
            fixed = Document(result["outputDocx"])

            self.assertEqual(fixed.paragraphs[2].text, "1.1 研究背景")
            self.assertEqual(fixed.paragraphs[5].text, "[1]\tExample reference one.")

    def test_inspect_mathtype_objects_detects_table_cell_equations(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "table_formula.docx"
            profile = root / "profile.json"
            self._create_table_formula_docx(source)
            self._write_profile(profile)

            service = PaperWordMCPService(default_format_profile_path=str(profile))
            inspection = service.inspect_mathtype_objects(str(source))
            document_info = service.inspect_document(str(source))

            self.assertEqual(inspection["mathTypeObjectCount"], 1)
            self.assertEqual(inspection["equationCandidateCount"], 1)
            self.assertEqual(inspection["embeddedObjectCount"], 1)
            self.assertTrue(inspection["items"][0]["isMathType"])
            self.assertEqual(document_info["embeddedObjectCount"], 1)
            self.assertEqual(document_info["mathTypeObjectCount"], 1)
            self.assertGreater(document_info["paragraphCount"], document_info["topLevelParagraphCount"])

    def test_inspect_word_equations_detects_table_cell_equations(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "table_word_equation.docx"
            self._create_table_word_equation_docx(source)

            service = PaperWordMCPService()
            inspection = service.inspect_word_equations(str(source))

            self.assertEqual(inspection["wordEquationCount"], 1)
            self.assertEqual(inspection["items"][0]["equationIndexInParagraph"], 0)

    def test_fix_reference_layout_writes_explicit_character_indent_overrides(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "reference_indent_override.docx"
            profile = root / "profile.json"

            doc = Document()
            doc.add_paragraph("论文标题")
            doc.add_paragraph("1 绪论", style="Heading 1")
            doc.add_paragraph("这是一段正文。")
            doc.add_paragraph("参考文献", style="Heading 1")
            doc.add_paragraph("1. Example reference one.")
            doc.save(str(source))
            self._write_profile(profile)

            service = PaperWordMCPService(default_format_profile_path=str(profile))
            result = service.fix_reference_layout(str(source), format_profile_path=str(profile))

            with ZipFile(result["outputDocx"], "r") as archive:
                root_xml = etree.fromstring(archive.read("word/document.xml"))

            namespaces = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
            paragraphs = root_xml.xpath("./w:body/w:p", namespaces=namespaces)

            title_ind = paragraphs[0].xpath("./w:pPr/w:ind", namespaces=namespaces)[0]
            heading_ind = paragraphs[1].xpath("./w:pPr/w:ind", namespaces=namespaces)[0]
            reference_ind = paragraphs[4].xpath("./w:pPr/w:ind", namespaces=namespaces)[0]

            self.assertEqual(title_ind.get(qn("w:leftChars")), "0")
            self.assertEqual(title_ind.get(qn("w:firstLineChars")), "0")
            self.assertEqual(heading_ind.get(qn("w:leftChars")), "0")
            self.assertEqual(heading_ind.get(qn("w:firstLineChars")), "0")
            self.assertEqual(reference_ind.get(qn("w:leftChars")), "0")
            self.assertEqual(reference_ind.get(qn("w:firstLineChars")), "0")
            self.assertEqual(reference_ind.get(qn("w:hangingChars")), "0")
            self.assertEqual(reference_ind.get(qn("w:left")), "480")
            self.assertEqual(reference_ind.get(qn("w:hanging")), "480")

    def test_read_and_convert_mathtype_content(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "source.docx"
            profile = root / "profile.json"
            self._create_docx(source)
            self._write_profile(profile)
            fake_bridge = FakeMathTypeBridge()
            service = PaperWordMCPService(default_format_profile_path=str(profile), mathtype_bridge=fake_bridge)

            read_result = service.read_mathtype_content(str(source), math_object_index=0)
            self.assertEqual(read_result["itemCount"], 1)
            self.assertEqual(read_result["items"][0]["mathObjectIndex"], 0)
            self.assertIn("mathml", read_result["items"][0]["content"])
            self.assertIn("serialized_latex", read_result["items"][0]["content"])
            self.assertIn("plain_tex", read_result["items"][0]["content"])
            self.assertEqual(read_result["supportedWriteFormats"], ["serialized_latex", "mathml", "latex"])

            convert_result = service.convert_mathtype_to_word_equation(str(source))
            self.assertEqual(convert_result["convertedCount"], 1)
            self.assertEqual(convert_result["remainingMathTypeObjectCount"], 0)
            converted_doc = Document(convert_result["outputDocx"])
            converted_xml = converted_doc.paragraphs[3]._p.xml
            self.assertIn("m:oMath", converted_xml)
            self.assertNotIn("Equation.DSMT4", converted_xml)

    def test_insert_and_replace_mathtype_accept_mathml_and_latex(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "source.docx"
            profile = root / "profile.json"
            self._create_docx(source)
            self._write_profile(profile)
            fake_bridge = FakeMathTypeBridge()
            service = PaperWordMCPService(default_format_profile_path=str(profile), mathtype_bridge=fake_bridge)

            insert_result = service.insert_mathtype_object(
                str(source),
                paragraph_index=2,
                insert_position="after",
                source_format="latex",
                content=r"\frac{1}{x}",
            )
            self.assertEqual(insert_result["sourceFormat"], "latex")
            self.assertEqual(fake_bridge.insert_calls[0]["sourceFormat"], "latex")
            self.assertEqual(fake_bridge.insert_calls[0]["content"], r"\frac{1}{x}")

            replace_result = service.replace_mathtype_object_content(
                str(source),
                math_object_index=0,
                content='<math xmlns="http://www.w3.org/1998/Math/MathML"><mfrac><mn>1</mn><mi>x</mi></mfrac></math>',
                input_format="mathml",
            )
            self.assertEqual(replace_result["inputFormat"], "mathml")
            self.assertEqual(replace_result["supportedInputFormats"], ["serialized_latex", "mathml", "latex"])
            self.assertEqual(fake_bridge.replace_calls[0]["inputFormat"], "mathml")
            self.assertIn("mathml", replace_result["item"]["content"])

            write_result = service.write_mathtype_equation(
                str(source),
                content=r"\lim_{x \to a} \frac{1}{x}",
                input_format="latex",
                paragraph_index=1,
                insert_position="before",
            )
            self.assertEqual(write_result["inputFormat"], "latex")
            self.assertEqual(write_result["insertedMathObjectIndex"], 0)
            self.assertEqual(fake_bridge.insert_calls[1]["insertPosition"], "before")
            self.assertIn("serialized_latex", write_result["item"]["content"])

            delete_result = service.delete_mathtype_object(str(source), math_object_index=0)
            self.assertTrue(delete_result["deleted"])
            self.assertEqual(fake_bridge.delete_calls[0]["mathObjectIndex"], 0)
            self.assertEqual(delete_result["deletedItem"]["mathObjectIndex"], 0)

    def test_convert_word_equation_to_mathtype(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "word_equation.docx"
            profile = root / "profile.json"
            doc = Document()
            doc.add_paragraph("论文标题")
            paragraph = doc.add_paragraph("公式：")
            self._append_dummy_word_equation(paragraph)
            doc.save(str(source))
            self._write_profile(profile)

            fake_bridge = FakeMathTypeBridge()
            service = PaperWordMCPService(default_format_profile_path=str(profile), mathtype_bridge=fake_bridge)

            inspection = service.inspect_word_equations(str(source))
            self.assertEqual(inspection["wordEquationCount"], 1)
            self.assertEqual(inspection["items"][0]["paragraphIndex"], 1)

            convert_result = service.convert_word_equation_to_mathtype(str(source))
            self.assertEqual(convert_result["convertedCount"], 1)
            self.assertEqual(convert_result["wordEquationCountBefore"], 1)
            self.assertEqual(convert_result["wordEquationCountAfter"], 0)
            self.assertEqual(convert_result["mathTypeObjectCountAfter"], 1)
            self.assertEqual(fake_bridge.convert_word_equation_calls[0]["wordEquationIndex"], 0)
            self.assertIn("<math", fake_bridge.convert_word_equation_calls[0]["mathml"])

    def test_convert_word_equation_to_mathtype_official(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "word_equation_official.docx"
            profile = root / "profile.json"
            doc = Document()
            doc.add_paragraph("璁烘枃鏍囬")
            paragraph = doc.add_paragraph("Equation:")
            self._append_dummy_word_equation(paragraph)
            doc.save(str(source))
            self._write_profile(profile)

            fake_bridge = FakeMathTypeOfficialBridge()
            service = PaperWordMCPService(
                default_format_profile_path=str(profile),
                mathtype_official_bridge=fake_bridge,
            )

            convert_result = service.convert_word_equation_to_mathtype_official(str(source))
            self.assertTrue(convert_result["officialWorkflowUsed"])
            self.assertEqual(convert_result["convertedCount"], 1)
            self.assertEqual(convert_result["newMathTypeObjectCount"], 1)
            self.assertEqual(convert_result["wordEquationCountBefore"], 1)
            self.assertEqual(convert_result["wordEquationCountAfter"], 0)
            self.assertEqual(convert_result["mathTypeObjectCountAfter"], 1)
            self.assertIn("OMML", convert_result["convertDialogText"])
            self.assertIn("MathType", convert_result["formatDialogText"])
            self.assertEqual(fake_bridge.official_calls[0]["docxPath"], str(Path(convert_result["outputDocx"]).resolve()))

    def test_add_and_repair_cross_references(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source_add = root / "crossref_add.docx"
            profile = root / "profile.json"
            doc = Document()
            doc.add_paragraph("论文标题")
            doc.add_paragraph("See figure ")
            doc.add_paragraph("Figure 1")
            doc.save(str(source_add))
            self._write_profile(profile)

            service = PaperWordMCPService(default_format_profile_path=str(profile))

            add_result = service.add_cross_reference(
                str(source_add),
                source_paragraph_index=1,
                target_paragraph_index=2,
                display_text="Figure 1",
                insert_position="append",
            )
            self.assertTrue(add_result["createdBookmark"])
            self.assertEqual(add_result["refFieldCount"], 1)
            inspection = service.inspect_cross_references(add_result["outputDocx"])
            self.assertEqual(inspection["brokenRefFieldCount"], 0)
            self.assertEqual(inspection["items"][0]["bookmarkName"], add_result["bookmarkName"])

            source_repair = root / "crossref_repair.docx"
            doc = Document()
            doc.add_paragraph("论文标题")
            broken = doc.add_paragraph("See ")
            self._append_field(broken, " REF MissingFigure \\h ", "MissingFigure")
            target = doc.add_paragraph("Figure 2")
            doc.save(str(source_repair))

            repair_result = service.repair_cross_references(
                str(source_repair),
                bookmark_target_map={"MissingFigure": 2},
            )
            self.assertEqual(repair_result["brokenRefFieldCountBefore"], 1)
            self.assertEqual(repair_result["brokenRefFieldCountAfter"], 0)
            self.assertEqual(repair_result["createdBookmarkCount"], 1)
            repaired_inspection = service.inspect_cross_references(repair_result["outputDocx"])
            self.assertEqual(repaired_inspection["brokenRefFieldCount"], 0)
            self.assertEqual(repaired_inspection["items"][0]["targetParagraphIndex"], 2)

    def test_insert_reference_entry_and_citation(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "reference_insert.docx"
            profile = root / "profile.json"
            doc = Document()
            doc.add_paragraph("论文标题")
            citation = doc.add_paragraph("Training becomes more stable [")
            self._append_field(citation, " REF ref_bib_1 \\h \\* MERGEFORMAT ", "1")
            citation.add_run("].")
            doc.add_paragraph("参考文献", style="Heading 1")
            reference = doc.add_paragraph("[1]\tExisting reference.")
            self._append_bookmark(reference, "1", "ref_bib_1")
            doc.save(str(source))
            self._write_profile(profile)

            service = PaperWordMCPService(default_format_profile_path=str(profile))

            insert_result = service.insert_reference_entry(
                str(source),
                reference_text="New reference entry.",
                reference_index=1,
                format_profile_path=str(profile),
            )
            self.assertEqual(insert_result["insertedReferenceIndex"], 1)
            self.assertEqual(insert_result["referenceCount"], 2)
            self.assertEqual(insert_result["items"][0]["bookmarkName"], "ref_bib_1")
            self.assertTrue(insert_result["items"][0]["text"].startswith("[1]\tNew reference entry."))
            self.assertEqual(insert_result["items"][1]["bookmarkName"], "ref_bib_2")
            self.assertIn("ref_bib_1", insert_result["renamedReferenceBookmarks"])

            crossrefs = service.inspect_cross_references(insert_result["outputDocx"])
            self.assertEqual(crossrefs["refFieldCount"], 1)
            self.assertEqual(crossrefs["brokenRefFieldCount"], 0)
            self.assertEqual(crossrefs["items"][0]["bookmarkName"], "ref_bib_2")
            self.assertEqual(crossrefs["items"][0]["visibleText"], "2")

            reference_xml = Document(insert_result["outputDocx"]).paragraphs[3]._p.xml
            self.assertIn('w:name="ref_bib_1"', reference_xml)
            self.assertRegex(reference_xml, r'(?s)w:name="ref_bib_1".*?<w:t>1</w:t>.*?w:bookmarkEnd')

            citation_result = service.insert_reference_citation(
                insert_result["outputDocx"],
                source_paragraph_index=1,
                reference_index=1,
            )
            self.assertEqual(citation_result["citationText"], "[1]")
            after_crossrefs = service.inspect_cross_references(citation_result["outputDocx"])
            self.assertEqual(after_crossrefs["refFieldCount"], 2)
            self.assertEqual(after_crossrefs["brokenRefFieldCount"], 0)
            self.assertEqual(sorted(item["bookmarkName"] for item in after_crossrefs["items"]), ["ref_bib_1", "ref_bib_2"])

    def test_replace_reference_token_with_citation(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "reference_marker.docx"
            profile = root / "profile.json"
            doc = Document()
            doc.add_paragraph("论文标题")
            doc.add_paragraph("Training is further supported by [[CITE:lit_demo]].")
            doc.add_paragraph("参考文献", style="Heading 1")
            reference = doc.add_paragraph("[1]\tExisting reference.")
            self._append_bookmark(reference, "1", "ref_bib_1")
            doc.save(str(source))
            self._write_profile(profile)

            service = PaperWordMCPService(default_format_profile_path=str(profile))
            result = service.replace_reference_token_with_citation(
                str(source),
                source_paragraph_index=1,
                token_text="[[CITE:lit_demo]]",
                reference_index=1,
            )
            self.assertEqual(result["citationText"], "[1]")
            self.assertEqual(result["replacedToken"], "[[CITE:lit_demo]]")

            exported = Document(result["outputDocx"])
            self.assertEqual(exported.paragraphs[1].text, "Training is further supported by [1].")
            crossrefs = service.inspect_cross_references(result["outputDocx"])
            self.assertEqual(crossrefs["refFieldCount"], 1)
            self.assertEqual(crossrefs["brokenRefFieldCount"], 0)
            self.assertEqual(crossrefs["items"][0]["bookmarkName"], "ref_bib_1")

    def test_apply_operation_to_active_document(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "active_source.docx"
            profile = root / "profile.json"
            output = root / "active_inserted.docx"
            doc = Document()
            doc.add_paragraph("论文标题")
            citation = doc.add_paragraph("Training becomes more stable [")
            self._append_field(citation, " REF ref_bib_1 \\h \\* MERGEFORMAT ", "1")
            citation.add_run("].")
            doc.add_paragraph("参考文献", style="Heading 1")
            reference = doc.add_paragraph("[1]\tExisting reference.")
            self._append_bookmark(reference, "1", "ref_bib_1")
            doc.save(str(source))
            self._write_profile(profile)

            live_bridge = FakeLiveBridge(str(source))
            service = PaperWordMCPService(default_format_profile_path=str(profile), live_bridge=live_bridge)

            list_result = service.list_open_documents()
            self.assertEqual(list_result["documentCount"], 1)
            active_result = service.get_active_document()
            self.assertEqual(active_result["docxPath"], str(source.resolve()))

            insert_result = service.apply_operation_to_active_document(
                operation="word_insert_reference_entry",
                operation_args={
                    "reference_text": "New reference entry.",
                    "reference_index": 1,
                    "format_profile_path": str(profile),
                    "output_path": str(output),
                },
            )
            self.assertEqual(insert_result["insertedReferenceIndex"], 1)
            self.assertEqual(live_bridge.open_calls[-1], str(output.resolve()))

            overwrite_result = service.apply_operation_to_active_document(
                operation="word_fix_references",
                operation_args={
                    "overwrite": True,
                    "format_profile_path": str(profile),
                },
            )
            self.assertTrue(overwrite_result["liveAppliedToActiveDocument"])
            self.assertEqual(overwrite_result["outputDocx"], str(source.resolve()))
            self.assertEqual(len(live_bridge.replace_calls), 1)

    def test_server_registers_expected_tools(self) -> None:
        server = build_word_mcp_server()
        tool_names = {tool.name for tool in asyncio.run(server.list_tools())}
        self.assertTrue(
            {
                "word_inspect_document",
                "word_list_open_documents",
                "word_get_active_document",
                "word_apply_operation_to_active_document",
                "word_inspect_mathtype_objects",
                "word_inspect_word_equations",
                "word_inspect_cross_references",
                "word_inspect_reference_entries",
                "word_read_mathtype_content",
                "word_insert_mathtype_object",
                "word_write_mathtype_equation",
                "word_replace_mathtype_object_content",
                "word_delete_mathtype_object",
                "word_convert_mathtype_to_word_equation",
                "word_convert_word_equation_to_mathtype",
                "word_convert_word_equation_to_mathtype_official",
                "word_add_cross_reference",
                "word_insert_reference_entry",
                "word_insert_reference_citation",
                "word_replace_reference_token_with_citation",
                "word_repair_cross_references",
                "word_list_paragraphs",
                "word_save_as_next_version",
                "word_apply_thesis_format",
                "word_apply_format_profile",
                "word_audit_format",
                "word_fix_references",
                "word_fix_formula_layout",
                "word_fix_mathtype_equation_layout",
                "word_format_mathtype_paragraphs",
                "word_format_paragraph_range",
                "word_format_all_tables",
            }.issubset(tool_names)
        )


if __name__ == "__main__":
    unittest.main()
