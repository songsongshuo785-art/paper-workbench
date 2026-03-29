# -*- coding: utf-8 -*-
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Dict, List, Optional


@dataclass
class CanonicalBlock:
    block_id: str
    block_type: str
    text: str
    anchor: Dict[str, object]
    parent_section_id: str
    order_index: int
    metadata: Dict[str, object] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)

    @classmethod
    def from_dict(cls, payload: Dict[str, object]) -> "CanonicalBlock":
        return cls(
            block_id=str(payload.get("block_id", "")),
            block_type=str(payload.get("block_type", "")),
            text=str(payload.get("text", "")),
            anchor=dict(payload.get("anchor", {})),
            parent_section_id=str(payload.get("parent_section_id", "")),
            order_index=int(payload.get("order_index", 0)),
            metadata=dict(payload.get("metadata", {})),
        )


@dataclass
class SectionNode:
    section_id: str
    parent_section_id: str
    section_title: str
    section_path: str
    order_index: int
    level: int = 0
    block_ids: List[str] = field(default_factory=list)
    child_section_ids: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)

    @classmethod
    def from_dict(cls, payload: Dict[str, object]) -> "SectionNode":
        return cls(
            section_id=str(payload.get("section_id", "")),
            parent_section_id=str(payload.get("parent_section_id", "")),
            section_title=str(payload.get("section_title", "")),
            section_path=str(payload.get("section_path", "")),
            order_index=int(payload.get("order_index", 0)),
            level=int(payload.get("level", 0)),
            block_ids=[str(item) for item in payload.get("block_ids", [])],
            child_section_ids=[str(item) for item in payload.get("child_section_ids", [])],
        )


@dataclass
class CanonicalDocument:
    doc_id: str
    artifact_id: str
    title: str
    outline: List[str]
    blocks: List[CanonicalBlock]
    sections: List[SectionNode]
    source_docx: str
    references: List[str] = field(default_factory=list)
    figures: List[str] = field(default_factory=list)
    tables: List[str] = field(default_factory=list)
    crossrefs: List[str] = field(default_factory=list)
    metadata: Dict[str, object] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        payload["blocks"] = [block.to_dict() for block in self.blocks]
        payload["sections"] = [section.to_dict() for section in self.sections]
        return payload

    @classmethod
    def from_dict(cls, payload: Dict[str, object]) -> "CanonicalDocument":
        return cls(
            doc_id=str(payload.get("doc_id", "")),
            artifact_id=str(payload.get("artifact_id", "")),
            title=str(payload.get("title", "")),
            outline=[str(item) for item in payload.get("outline", [])],
            blocks=[CanonicalBlock.from_dict(item) for item in payload.get("blocks", [])],
            sections=[SectionNode.from_dict(item) for item in payload.get("sections", [])],
            source_docx=str(payload.get("source_docx", "")),
            references=[str(item) for item in payload.get("references", [])],
            figures=[str(item) for item in payload.get("figures", [])],
            tables=[str(item) for item in payload.get("tables", [])],
            crossrefs=[str(item) for item in payload.get("crossrefs", [])],
            metadata=dict(payload.get("metadata", {})),
        )

    def get_section(self, section_id: str) -> Optional[SectionNode]:
        for section in self.sections:
            if section.section_id == section_id:
                return section
        return None

    def get_block(self, block_id: str) -> Optional[CanonicalBlock]:
        for block in self.blocks:
            if block.block_id == block_id:
                return block
        return None

    def section_blocks(self, section_id: str) -> List[CanonicalBlock]:
        section = self.get_section(section_id)
        if section is None:
            return []
        block_order = {block_id: idx for idx, block_id in enumerate(section.block_ids)}
        blocks = [self.get_block(block_id) for block_id in section.block_ids]
        return [block for block in blocks if block is not None]

    def clone(self) -> "CanonicalDocument":
        return CanonicalDocument.from_dict(self.to_dict())
