# -*- coding: utf-8 -*-
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn


PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from paper_core.export.docx_exporter import export_canonical_to_docx
from paper_core.export.docx_format_audit import audit_docx_format
from paper_core.export.docx_inspector import compare_docx_structure, inspect_docx_package, inspect_docx_structure
from paper_core.ingest.docx_loader import load_docx_canonical


def _append_field(paragraph, instruction: str, visible_text: str) -> None:
    run = OxmlElement("w:r")
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run.append(fld_begin)
    paragraph._p.append(run)

    run = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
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


def _append_dummy_object(paragraph) -> None:
    run = OxmlElement("w:r")
    obj = parse_xml(
        '<w:object xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="shape1" '
        'style="width:1pt;height:1pt"/></w:object>'
    )
    run.append(obj)
    paragraph._p.append(run)


def _append_bookmark(paragraph, bookmark_id: str, bookmark_name: str) -> None:
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bookmark_id)
    start.set(qn("w:name"), bookmark_name)
    paragraph._p.insert(0, start)

    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bookmark_id)
    paragraph._p.append(end)


def _append_numbering(paragraph, num_id: str = "2", level: str = "0") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    num_pr = OxmlElement("w:numPr")

    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), level)
    num_pr.append(ilvl)

    num_id_el = OxmlElement("w:numId")
    num_id_el.set(qn("w:val"), num_id)
    num_pr.append(num_id_el)

    p_pr.append(num_pr)


class DocxExporterTestCase(unittest.TestCase):
    def _create_source_docx(self, path: Path) -> None:
        doc = Document()
        doc.sections[0].start_type = WD_SECTION.NEW_PAGE
        doc.add_paragraph("Test Title")
        doc.add_paragraph("1 Introduction", style="Heading 1")
        doc.add_paragraph("1.1 Background", style="Heading 2")

        crossref = doc.add_paragraph()
        crossref.add_run("See ")
        _append_field(crossref, " REF Figure1 \\h ", "Figure 1")
        crossref.add_run(" for details.")

        citation = doc.add_paragraph()
        citation.add_run("Training becomes more stable [")
        _append_field(citation, " REF ref_bib_5 \\h \\* MERGEFORMAT ", "5")
        citation.add_run("-")
        _append_field(citation, " REF ref_bib_8 \\h \\* MERGEFORMAT ", "8")
        tail = citation.add_run("]. However, later sentence should stay baseline.")
        tail.font.superscript = True

        formula = doc.add_paragraph()
        _append_dummy_object(formula)
        formula.add_run("(1)")

        figure_caption = doc.add_paragraph("Fig. 1. Caption text")
        _append_bookmark(figure_caption, "1", "Figure1")
        doc.add_paragraph("Table 1 Caption text")
        doc.add_paragraph("This is body text.")
        doc.add_paragraph("1.1.1 Details", style="Heading 3")
        table = doc.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "Table cell text."

        path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(path))

    def test_export_preserves_field_codes_and_embedded_objects(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "source.docx"
            output = Path(temp_dir) / "output.docx"
            self._create_source_docx(source)

            canonical = load_docx_canonical(str(source))
            crossref_block = canonical.blocks[3]
            citation_block = canonical.blocks[4]
            formula_block = canonical.blocks[5]
            figure_caption_block = canonical.blocks[6]

            self.assertIn("[[WORD_FIELD_1]]", crossref_block.text)
            self.assertTrue(crossref_block.metadata["has_word_fields"])
            self.assertTrue(formula_block.metadata["has_embedded_objects"])
            self.assertTrue(figure_caption_block.metadata["bookmarks"])
            self.assertIn("[[WORD_FIELD_1]]", citation_block.text)
            self.assertIn("[[WORD_FIELD_2]]", citation_block.text)

            crossref_block.text = "See [[WORD_FIELD_1]] in the revised section."
            citation_block.text = "Training becomes more stable [[WORD_FIELD_1]]-[[WORD_FIELD_2]]. However, later sentence should stay baseline."
            figure_caption_block.text = "Fig. 1. Revised figure caption"

            export_canonical_to_docx(canonical, str(output))
            structure = inspect_docx_structure(str(output))
            package = inspect_docx_package(str(output))
            compare = compare_docx_structure(str(source), str(output))

            with ZipFile(output) as archive:
                xml = archive.read("word/document.xml").decode("utf-8", errors="ignore")

            self.assertIn("w:instrText", xml)
            self.assertIn("REF Figure1", xml)
            self.assertIn("w:object", xml)
            self.assertNotIn("[[WORD_FIELD_1]]", xml)
            self.assertGreaterEqual(structure["field_count"], 1)
            self.assertGreaterEqual(structure["embedded_object_count"], 1)
            self.assertTrue(package["has_ref_field"])
            self.assertTrue(compare["preserved"]["fields_not_reduced"])
            self.assertTrue(compare["preserved"]["bookmarks_not_reduced"])
            self.assertTrue(compare["preserved"]["embedded_objects_not_reduced"])

            exported = Document(str(output))
            self.assertIn("Figure 1", exported.paragraphs[3].text)
            self.assertEqual(exported.paragraphs[5].text.strip(), "(1)")

            citation_runs = [run for run in exported.paragraphs[4].runs if run.text and run.text.strip()]
            self.assertTrue(citation_runs)
            self.assertTrue(all(not bool(run.font.superscript) for run in citation_runs))

    def test_export_applies_hierarchical_format_profile(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "source.docx"
            output = Path(temp_dir) / "formatted.docx"
            self._create_source_docx(source)

            canonical = load_docx_canonical(str(source))
            profile = {
                "page_margin_cm": 2.5,
                "title_font_name": "Times New Roman",
                "title_east_asia_font_name": "SimHei",
                "title_font_size_pt": 18,
                "title_bold": True,
                "title_alignment": "center",
                "title_space_after_pt": 12,
                "heading_font_name": "Times New Roman",
                "heading_east_asia_font_name": "SimHei",
                "heading_alignment": "left",
                "heading_font_size_pt": 12,
                "heading1_font_size_pt": 15,
                "heading1_bold": True,
                "heading2_font_size_pt": 14,
                "heading2_bold": True,
                "body_font_name": "Times New Roman",
                "body_east_asia_font_name": "STZhongsong",
                "body_symbol_font_name": "Euclid",
                "body_font_size_pt": 12,
                "body_alignment": "justify",
                "body_first_line_indent_chars": 2,
                "body_line_spacing_rule": "exact",
                "body_line_spacing_pt": 20,
                "caption_font_size_pt": 9,
                "caption_alignment": "center",
                "caption_first_line_indent_pt": 0,
                "caption_line_spacing_rule": "single",
                "figure_caption_alignment": "center",
                "table_caption_alignment": "center",
                "table_body_font_name": "Times New Roman",
                "table_body_east_asia_font_name": "STZhongsong",
                "table_body_symbol_font_name": "Euclid",
                "table_body_font_size_pt": 9,
                "table_body_alignment": "center",
                "table_body_first_line_indent_pt": 0,
                "table_body_line_spacing_rule": "single",
                "formula_placeholder_alignment": "left",
                "formula_placeholder_first_line_indent_pt": 0,
                "formula_placeholder_line_spacing_rule": "at_least",
                "formula_placeholder_line_spacing_pt": 20,
                "embedded_object_alignment": "left",
                "embedded_object_first_line_indent_pt": 0,
                "embedded_object_line_spacing_rule": "at_least",
                "embedded_object_line_spacing_pt": 20,
                "reference_font_size_pt": 10.5,
                "reference_alignment": "left",
                "reference_left_indent_pt": 24,
                "reference_hanging_indent_pt": 24,
                "reference_line_spacing_rule": "exact",
                "reference_line_spacing_pt": 20,
            }

            export_canonical_to_docx(canonical, str(output), format_profile=profile)
            report = audit_docx_format(str(output), canonical, profile)
            exported = Document(str(output))
            body_fonts = exported.paragraphs[8].runs[0]._element.rPr.rFonts

            self.assertAlmostEqual(exported.sections[0].top_margin.cm, 2.5, places=2)
            self.assertAlmostEqual(exported.sections[0].left_margin.cm, 2.5, places=2)
            self.assertEqual(exported.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertAlmostEqual(exported.paragraphs[0].runs[0].font.size.pt, 18.0, places=1)
            self.assertEqual(exported.paragraphs[1].runs[0].font.bold, True)
            self.assertAlmostEqual(exported.paragraphs[1].runs[0].font.size.pt, 15.0, places=1)
            self.assertAlmostEqual(exported.paragraphs[2].runs[0].font.size.pt, 14.0, places=1)
            self.assertEqual(exported.paragraphs[5].alignment, WD_ALIGN_PARAGRAPH.LEFT)
            self.assertEqual(exported.paragraphs[5].paragraph_format.line_spacing_rule, WD_LINE_SPACING.AT_LEAST)
            self.assertIsNotNone(exported.paragraphs[5]._p.pPr.tabs)
            self.assertEqual(exported.paragraphs[6].alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertAlmostEqual(exported.paragraphs[6].runs[0].font.size.pt, 9.0, places=1)
            self.assertAlmostEqual(exported.paragraphs[6].paragraph_format.first_line_indent.pt, 0.0, places=1)
            self.assertEqual(exported.paragraphs[7].alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertAlmostEqual(exported.paragraphs[7].runs[0].font.size.pt, 9.0, places=1)
            self.assertAlmostEqual(exported.paragraphs[8].runs[0].font.size.pt, 12.0, places=1)
            self.assertAlmostEqual(exported.paragraphs[9].runs[0].font.size.pt, 12.0, places=1)
            self.assertAlmostEqual(exported.paragraphs[8].paragraph_format.first_line_indent.pt, 24.0, places=1)
            self.assertEqual(exported.paragraphs[8].paragraph_format.line_spacing_rule, WD_LINE_SPACING.EXACTLY)
            self.assertAlmostEqual(exported.paragraphs[8].paragraph_format.line_spacing.pt, 20.0, places=1)
            self.assertAlmostEqual(exported.tables[0].cell(0, 0).paragraphs[0].runs[0].font.size.pt, 9.0, places=1)
            self.assertEqual(exported.tables[0].cell(0, 0).paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertAlmostEqual(exported.tables[0].cell(0, 0).paragraphs[0].paragraph_format.first_line_indent.pt, 0.0, places=1)
            self.assertEqual(body_fonts.get(qn("w:eastAsia")), "STZhongsong")
            self.assertTrue(report["passed"])
            self.assertEqual(report["issue_count"], 0)

    def test_export_flattens_decimal_numbered_lists(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "source.docx"
            output = Path(temp_dir) / "formatted.docx"

            doc = Document()
            doc.add_paragraph("Test Title")
            doc.add_paragraph("Intro paragraph.")
            para = doc.add_paragraph("First item body.")
            _append_numbering(para, num_id="5", level="0")
            para = doc.add_paragraph("Second item body.")
            _append_numbering(para, num_id="5", level="0")
            para = doc.add_paragraph("Third item body.")
            _append_numbering(para, num_id="5", level="0")
            doc.save(str(source))

            canonical = load_docx_canonical(str(source))
            profile = {
                "body_font_name": "Times New Roman",
                "body_east_asia_font_name": "SimSun",
                "body_font_size_pt": 12,
                "body_first_line_indent_chars": 2,
                "body_line_spacing_rule": "exact",
                "body_line_spacing_pt": 20,
            }

            export_canonical_to_docx(canonical, str(output), format_profile=profile)
            exported = Document(str(output))

            self.assertEqual(exported.paragraphs[2].text, "[1] First item body.")
            self.assertEqual(exported.paragraphs[3].text, "[2] Second item body.")
            self.assertEqual(exported.paragraphs[4].text, "[3] Third item body.")
            self.assertIsNone(exported.paragraphs[2]._p.pPr.numPr)
            self.assertAlmostEqual(exported.paragraphs[2].paragraph_format.first_line_indent.pt, 0.0, places=1)

    def test_export_normalizes_reference_numbers(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "source.docx"
            output = Path(temp_dir) / "formatted.docx"

            doc = Document()
            doc.add_paragraph("Test Title")
            doc.add_paragraph("参考文献", style="Heading 1")
            doc.add_paragraph("1.\tExample reference one.")
            doc.add_paragraph("2.\tExample reference two.")
            doc.save(str(source))

            canonical = load_docx_canonical(str(source))
            profile = {
                "reference_font_name": "Times New Roman",
                "reference_east_asia_font_name": "SimSun",
                "reference_font_size_pt": 10.5,
                "reference_alignment": "left",
                "reference_left_indent_pt": 24,
                "reference_hanging_indent_pt": 24,
                "reference_line_spacing_rule": "exact",
                "reference_line_spacing_pt": 20,
            }

            export_canonical_to_docx(canonical, str(output), format_profile=profile)
            exported = Document(str(output))

            self.assertEqual(exported.paragraphs[2].text, "[1]\tExample reference one.")
            self.assertEqual(exported.paragraphs[3].text, "[2]\tExample reference two.")
            self.assertAlmostEqual(exported.paragraphs[2].runs[0].font.size.pt, 10.5, places=1)
            self.assertAlmostEqual(exported.paragraphs[2].paragraph_format.left_indent.pt, 24.0, places=1)
            self.assertAlmostEqual(exported.paragraphs[2].paragraph_format.first_line_indent.pt, -24.0, places=1)
            self.assertIsNotNone(exported.paragraphs[2]._p.pPr.tabs)


if __name__ == "__main__":
    unittest.main()
