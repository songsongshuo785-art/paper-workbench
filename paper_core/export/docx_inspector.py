# -*- coding: utf-8 -*-
from __future__ import annotations

from pathlib import Path
from typing import Dict, List
from zipfile import ZipFile

from lxml import etree


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "o": "urn:schemas-microsoft-com:office:office",
    "v": "urn:schemas-microsoft-com:vml",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def _document_paragraphs(root: etree._Element) -> List[etree._Element]:
    # `Document.paragraphs` does not include table-cell paragraphs, while equations are often placed there.
    return list(root.xpath(".//w:body//w:p", namespaces=NS))


def _paragraph_text(paragraph: etree._Element) -> str:
    return "".join(paragraph.xpath(".//w:t/text()", namespaces=NS)).strip()


def inspect_docx_structure(docx_path: str) -> Dict[str, object]:
    paragraphs: List[Dict[str, object]] = []
    field_items: List[Dict[str, object]] = []
    bookmark_items: List[Dict[str, object]] = []
    object_items: List[Dict[str, object]] = []

    with ZipFile(Path(docx_path)) as archive:
        document_xml = archive.read("word/document.xml")
    root = etree.fromstring(document_xml)
    paragraph_nodes = _document_paragraphs(root)

    for index, paragraph in enumerate(paragraph_nodes):
        fields = paragraph.xpath(".//w:instrText", namespaces=NS)
        bookmarks = paragraph.xpath(".//w:bookmarkStart", namespaces=NS)
        objects = paragraph.xpath(
            ".//w:object[not(ancestor::w:object)] | .//o:OLEObject[not(ancestor::w:object)]",
            namespaces=NS,
        )
        if not fields and not bookmarks and not objects:
            continue
        visible_text = _paragraph_text(paragraph)

        paragraph_entry = {
            "paragraph_index": index,
            "text": visible_text,
            "field_count": len(fields),
            "bookmark_count": len(bookmarks),
            "object_count": len(objects),
        }
        paragraphs.append(paragraph_entry)

        for node in fields:
            field_items.append(
                {
                    "paragraph_index": index,
                    "instruction": (node.text or "").strip(),
                    "visible_text": visible_text,
                }
            )
        for node in bookmarks:
            bookmark_items.append(
                {
                    "paragraph_index": index,
                    "name": node.get(f"{{{NS['w']}}}name", ""),
                    "id": node.get(f"{{{NS['w']}}}id", ""),
                    "visible_text": visible_text,
                }
            )
        for node in objects:
            if node.tag.endswith("OLEObject"):
                prog_id = node.get("ProgID", "")
                rel_id = node.get(f"{{{NS['r']}}}id", "")
                shape_id = node.get("ShapeID", "")
            else:
                ole = node.xpath(".//o:OLEObject", namespaces=NS)
                prog_id = ole[0].get("ProgID", "") if ole else ""
                rel_id = ole[0].get(f"{{{NS['r']}}}id", "") if ole else ""
                shape_id = ole[0].get("ShapeID", "") if ole else ""
            object_items.append(
                {
                    "paragraph_index": index,
                    "visible_text": visible_text,
                    "prog_id": prog_id,
                    "relationship_id": rel_id,
                    "shape_id": shape_id,
                }
            )

    return {
        "docx_path": str(Path(docx_path).resolve()),
        "paragraph_count": len(paragraph_nodes),
        "paragraphs_with_markup": paragraphs,
        "field_count": len(field_items),
        "bookmark_count": len(bookmark_items),
        "embedded_object_count": len(object_items),
        "fields": field_items,
        "bookmarks": bookmark_items,
        "embedded_objects": object_items,
    }


def compare_docx_structure(source_docx: str, output_docx: str) -> Dict[str, object]:
    source = inspect_docx_structure(source_docx)
    output = inspect_docx_structure(output_docx)

    def _delta(key: str) -> int:
        return int(output.get(key, 0)) - int(source.get(key, 0))

    return {
        "source_docx": source["docx_path"],
        "output_docx": output["docx_path"],
        "source": source,
        "output": output,
        "deltas": {
            "field_count": _delta("field_count"),
            "bookmark_count": _delta("bookmark_count"),
            "embedded_object_count": _delta("embedded_object_count"),
        },
        "preserved": {
            "fields_not_reduced": int(output.get("field_count", 0)) >= int(source.get("field_count", 0)),
            "bookmarks_not_reduced": int(output.get("bookmark_count", 0)) >= int(source.get("bookmark_count", 0)),
            "embedded_objects_not_reduced": int(output.get("embedded_object_count", 0)) >= int(source.get("embedded_object_count", 0)),
        },
    }


def inspect_docx_package(docx_path: str) -> Dict[str, object]:
    path = Path(docx_path)
    with ZipFile(path) as archive:
        rels = archive.read("word/_rels/document.xml.rels").decode("utf-8", errors="ignore")
        return {
            "docx_path": str(path.resolve()),
            "has_ref_field": "REF " in archive.read("word/document.xml").decode("utf-8", errors="ignore"),
            "ole_relationship_count": rels.count('relationships/oleObject'),
            "image_relationship_count": rels.count('relationships/image'),
        }
