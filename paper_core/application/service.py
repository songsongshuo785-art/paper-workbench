# -*- coding: utf-8 -*-
from __future__ import annotations

import hashlib
import json
import re
import shutil
import time
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from paper_core.analysis import (
    LiteratureEntry,
    build_fact_pack_text,
    collect_literature_entries,
    collect_project_facts,
    extract_citation_markers,
    find_literature_by_id,
    format_reference_entry,
    render_literature_context,
)
from paper_core.canonical.models import CanonicalBlock, CanonicalDocument
from paper_core.domain.models import (
    ApprovalRecord,
    BuildStatus,
    ExportRecord,
    ProjectManifest,
    ReviewIssue,
    ReviewSnapshot,
    RevisionRecord,
    RunLedgerEntry,
    SectionState,
    SnapshotManifest,
    SourceArtifact,
)
from paper_core.export import audit_docx_format, compare_docx_structure, export_canonical_to_docx, inspect_docx_package, inspect_docx_structure
from paper_core.ingest.docx_loader import DOCX_CANONICAL_PARSER_VERSION, load_docx_canonical
from paper_core.llm.responses_client import LLMClient, ResponsesClient
from paper_core.review import aggregate_project_build, infer_policy_profile, review_section_revision
from paper_core.storage import SQLiteStore, WorkspaceStore, sha1_file, stable_project_id


TABLE_CAPTION_RE = re.compile(r"^[表图]\s*\d")
HEADING_PREFIX_RE = re.compile(r"^(\s*(?:第\s*\d+\s*章|\d+(?:\.\d+)*))\s*(.*)$")
CAPTION_PREFIX_RE = re.compile(r"^(\s*[表图]\s*\d+(?:\s*[-—]\s*\d+)*)\s*(.*)$")


def _sha1_text(text: str) -> str:
    return hashlib.sha1(text.encode("utf-8")).hexdigest()


def _split_heading_prefix(text: str) -> Tuple[str, str]:
    match = HEADING_PREFIX_RE.match(text.strip())
    if not match:
        return "", text.strip()
    prefix = match.group(1).strip() + " "
    rest = match.group(2).strip()
    return prefix, rest


def _split_caption_prefix(text: str) -> Tuple[str, str]:
    match = CAPTION_PREFIX_RE.match(text.strip())
    if not match:
        return "", text.strip()
    prefix = match.group(1).strip() + " "
    rest = match.group(2).strip()
    return prefix, rest


def _sanitize_output(text: str) -> str:
    cleaned = text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```[a-zA-Z0-9_-]*\n?", "", cleaned)
        cleaned = re.sub(r"\n?```$", "", cleaned)
        cleaned = cleaned.strip()
    return cleaned


def _protected_tokens(block: CanonicalBlock) -> List[str]:
    return [str(item.get("token", "")) for item in block.metadata.get("protected_tokens", []) if str(item.get("token", "")).strip()]


def _normalize_protected_tokens(block: CanonicalBlock, revised_text: str) -> str:
    normalized = revised_text
    for item in block.metadata.get("protected_tokens", []):
        token = str(item.get("token", "")).strip()
        visible_text = str(item.get("visible_text", "")).strip()
        if not token:
            continue
        if token in normalized:
            continue
        if visible_text:
            before, separator, after = normalized.partition(visible_text)
            if separator:
                normalized = before + token + after
                continue
        raise ValueError(f"protected_token_missing:{token}")

    cursor = normalized
    for token in _protected_tokens(block):
        before, separator, after = cursor.partition(token)
        if not separator:
            raise ValueError(f"protected_token_missing:{token}")
        cursor = after
    return normalized


def _make_revision_file_name(output_dir: str, stem: str = "论文草稿") -> str:
    output_path = Path(output_dir)
    version_re = re.compile(rf"^{re.escape(stem)}_V(\d+)\.docx$", re.IGNORECASE)
    max_version = 0
    if output_path.exists():
        for path in output_path.glob(f"{stem}_V*.docx"):
            match = version_re.match(path.name)
            if not match:
                continue
            max_version = max(max_version, int(match.group(1)))
    return f"{stem}_V{max_version + 1}.docx"


def _scan_project_paths(project_root: str) -> Dict[str, List[str]]:
    root = Path(project_root)

    def _sorted_if_exists(*parts: str, patterns: Tuple[str, ...]) -> List[str]:
        base = root.joinpath(*parts)
        if not base.exists():
            return []
        results: List[str] = []
        for pattern in patterns:
            results.extend(str(path.resolve()) for path in base.rglob(pattern))
        return sorted(set(results))

    return {
        "draft_paths": _sorted_if_exists("docs", patterns=("*.docx", "*.md", "*.txt")),
        "experiment_paths": sorted(
            set(
                _sorted_if_exists("log", patterns=("*.py", "*.json", "*.csv", "*.txt"))
                + _sorted_if_exists("logs", patterns=("*.py", "*.json", "*.csv", "*.txt"))
                + _sorted_if_exists("results", patterns=("*.py", "*.json", "*.csv", "*.txt"))
            )
        ),
        "figure_paths": sorted(
            set(
                _sorted_if_exists("figures", patterns=("*.png", "*.jpg", "*.jpeg", "*.pdf", "*.svg"))
                + _sorted_if_exists("figure", patterns=("*.png", "*.jpg", "*.jpeg", "*.pdf", "*.svg"))
            )
        ),
        "literature_pack_paths": sorted(
            set(
                _sorted_if_exists("references", patterns=("*.bib", "*.ris", "*.txt", "*.md", "*.pdf"))
                + _sorted_if_exists("literature", patterns=("*.bib", "*.ris", "*.txt", "*.md", "*.pdf"))
            )
        ),
    }


def _normalize_reference_match_text(text: str) -> str:
    return re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "", (text or "").strip().lower())


def _reference_item_matches_entry(item: Dict[str, object], entry: LiteratureEntry) -> bool:
    item_text = str(item.get("bodyText", "") or item.get("text", "") or "")
    normalized_item = _normalize_reference_match_text(item_text)
    entry_doi = str(entry.doi or "").strip().lower()
    if entry_doi and entry_doi in item_text.lower():
        return True
    normalized_title = _normalize_reference_match_text(entry.title)
    if normalized_title and normalized_title in normalized_item:
        return True
    if normalized_title and normalized_item and (
        normalized_title[:40] and normalized_title[:40] in normalized_item
    ):
        return True
    return False


def _kind_from_block(block: CanonicalBlock) -> str:
    if block.block_type == "title":
        return "title"
    if block.block_type == "heading":
        return "heading"
    if block.block_type == "caption":
        return "caption"
    if block.block_type == "reference":
        return "references"
    if block.block_type == "formula_placeholder":
        return "formula_placeholder"
    if len(block.text.strip()) < 12:
        return "short"
    return "body"


def _skip_block(block: CanonicalBlock, rewrite_mode: str) -> Tuple[bool, str, str]:
    text = block.text.strip()
    if not text:
        return True, "empty", "empty"

    kind = _kind_from_block(block)
    if kind == "formula_placeholder":
        return True, "formula_placeholder", kind
    if rewrite_mode not in {"body", "deep", "all"}:
        raise ValueError(f"未知 rewrite_mode: {rewrite_mode}")
    if kind == "title" and rewrite_mode == "body":
        return True, "title", kind
    if kind == "heading" and rewrite_mode == "body":
        return True, "heading", kind
    if kind == "caption" and rewrite_mode == "body":
        return True, "table_or_figure_caption", kind
    if kind == "short" and rewrite_mode == "body":
        return True, "too_short", kind
    if kind == "references" and rewrite_mode in {"body", "deep"}:
        return True, "references", kind
    return False, "", kind


class PaperWorkbenchService:
    def __init__(self, workspace_root: str, llm_client: Optional[LLMClient] = None) -> None:
        self.store = WorkspaceStore(workspace_root)
        self.sqlite = SQLiteStore(self.store.db_path)
        self.llm_client = llm_client

    def _require_llm_client(self, env_file: Optional[str], model: str) -> LLMClient:
        if self.llm_client is not None:
            return self.llm_client
        if not env_file:
            raise RuntimeError("缺少 env_file，无法创建 Responses API 客户端。")
        return ResponsesClient.from_env_file(env_path=env_file, model=model)

    def _source_revision_id(self, source_docx: str) -> str:
        return f"source_{sha1_file(source_docx)[:12]}"

    def _canonical_json_path(self, dirs: Dict[str, Path], revision_id: str) -> Path:
        if revision_id.startswith("source_"):
            return dirs["artifacts"] / f"{revision_id}.canonical.json"
        return dirs["revisions"] / revision_id / "canonical.json"

    def _write_manifest(self, manifest: ProjectManifest) -> None:
        dirs = self.store.ensure_project_dirs(manifest.project_id)
        self.store.write_json(dirs["project"] / "manifest.json", manifest.to_dict())
        self.sqlite.save_project(manifest.to_dict(), manifest.updated_at or self.store.now())

    def _latest_revision_id(self, project_id: str) -> str:
        manifest = self.sqlite.get_project(project_id)
        if manifest:
            return str(manifest.get("latest_revision_id", ""))
        path = self.store.ensure_project_dirs(project_id)["project"] / "manifest.json"
        return str(self.store.read_json(path, {}).get("latest_revision_id", ""))

    def _store_artifact(
        self,
        project_id: str,
        dirs: Dict[str, Path],
        path: str,
        role: str,
        type_: str,
        metadata: Optional[Dict[str, object]] = None,
    ) -> SourceArtifact:
        created_at = self.store.now()
        artifact = SourceArtifact(
            artifact_id=f"artifact_{role}_{_sha1_text(path + created_at)[:10]}",
            path=str(Path(path).resolve()),
            type=type_,
            role=role,
            content_hash=sha1_file(path) if Path(path).exists() and Path(path).is_file() else "",
            metadata=metadata or {},
            created_at=created_at,
        )
        self.store.write_json(dirs["artifacts"] / f"{artifact.artifact_id}.json", artifact.to_dict())
        self.sqlite.save_artifact(project_id, artifact.to_dict(), created_at)
        return artifact

    def _write_canonical(self, project_id: str, dirs: Dict[str, Path], revision_id: str, canonical_doc: CanonicalDocument) -> Path:
        created_at = self.store.now()
        path = self._canonical_json_path(dirs, revision_id)
        self.store.write_json(path, canonical_doc.to_dict())
        self.sqlite.save_canonical(project_id, revision_id, canonical_doc.to_dict(), canonical_doc.source_docx, created_at)
        return path

    def _load_canonical(self, project_id: str, revision_id: str) -> CanonicalDocument:
        payload = self.sqlite.get_canonical(project_id, revision_id)
        if payload:
            return CanonicalDocument.from_dict(payload)
        path = self._canonical_json_path(self.store.ensure_project_dirs(project_id), revision_id)
        if not path.exists():
            raise FileNotFoundError(f"找不到 canonical 文档: {path}")
        return CanonicalDocument.from_dict(self.store.read_json(path))

    def _load_canonical_from_path(self, path: str) -> CanonicalDocument:
        return CanonicalDocument.from_dict(json.loads(Path(path).read_text(encoding="utf-8")))

    def _load_revision(self, project_id: str, revision_id: str) -> Dict[str, object]:
        revision = self.sqlite.get_revision(revision_id)
        if revision:
            return revision
        path = self.store.ensure_project_dirs(project_id)["revisions"] / revision_id / "revision.json"
        return self.store.read_json(path, {})

    def _write_revision_record(self, revision: RevisionRecord) -> None:
        dirs = self.store.ensure_project_dirs(revision.project_id)
        revision_path = dirs["revisions"] / revision.revision_id / "revision.json"
        self.store.write_json(revision_path, revision.to_dict())
        self.sqlite.save_revision(revision.to_dict(), revision.created_at or self.store.now())

    def _write_build(self, project_id: str, build_status: BuildStatus) -> None:
        dirs = self.store.ensure_project_dirs(project_id)
        self.store.write_json(dirs["reports"] / f"{build_status.build_id}.json", build_status.to_dict())
        self.sqlite.save_build(project_id, build_status.to_dict(), build_status.generated_at)

    def _write_approval(self, project_id: str, approval: ApprovalRecord) -> None:
        dirs = self.store.ensure_project_dirs(project_id)
        self.store.write_json(dirs["reports"] / f"{approval.approval_id}.json", approval.to_dict())
        self.sqlite.save_approval(project_id, approval.to_dict(), approval.created_at or self.store.now())

    def _write_ledger(self, ledger_entry: RunLedgerEntry) -> None:
        dirs = self.store.ensure_project_dirs(ledger_entry.project_id)
        self.store.write_json(dirs["ledgers"] / f"{ledger_entry.ledger_entry_id}.json", ledger_entry.to_dict())
        self.sqlite.save_ledger(ledger_entry.to_dict(), ledger_entry.created_at or self.store.now())

    def _write_issues(self, project_id: str, revision_id: str, issues: List[ReviewIssue], suffix: str = "") -> None:
        dirs = self.store.ensure_project_dirs(project_id)
        file_name = f"{revision_id}{suffix}.issues.json"
        self.store.write_json(dirs["issues"] / file_name, [issue.to_dict() for issue in issues])
        created_at = self.store.now()
        for issue in issues:
            self.sqlite.save_issue(project_id, revision_id, issue.to_dict(), issue.created_at or created_at)

    def _write_review_snapshot(self, project_id: str, review_snapshot: ReviewSnapshot) -> None:
        dirs = self.store.ensure_project_dirs(project_id)
        self.store.write_json(dirs["reports"] / f"{review_snapshot.review_snapshot_id}.json", review_snapshot.to_dict())

    def _manual_rewrite(self, text: str) -> Optional[str]:
        if "统一超参数设置为：4 个并行采样环境" in text:
            return (
                "在当前实现与公开复现实验设置中，统一采用 2 个并行采样环境、1 个评估环境、"
                "每轮采样 32 条轨迹、每轮采样后执行 4 次参数更新、批量大小 64、学习率 3e-4、"
                "经验回放池容量 2×10^4。风险编码模块采用 96 维嵌入空间、3 个注意力头和 96 维风险表征；"
                "轨迹记忆采用最近 2 段技能、每段 3 个摘要 token、token 维度 8，并使用 64 维、2 头时间注意力进行编码。"
            )
        return None

    def _rewrite_block(
        self,
        llm_client: LLMClient,
        project_fact_pack: str,
        block: CanonicalBlock,
        instruction: str,
        kind: str,
        literature_context: str = "",
    ) -> str:
        protected_tokens = _protected_tokens(block)
        placeholder_rules = ""
        if protected_tokens:
            placeholder_rules = (
                "- Preserve all placeholders exactly and keep them in the same order.\n"
                f"- Protected placeholders: {' '.join(protected_tokens)}\n"
            )
        base_rules = (
            "General constraints:\n"
            "- Do not fabricate facts, tables, citations, equations, results, or hyperparameters.\n"
            "- Preserve all citations like [5-8], equation/table references, and abbreviations.\n"
            "- Do not change any numeric values unless project facts clearly justify a correction.\n"
            f"{placeholder_rules}"
        )
        literature_rules = ""
        if literature_context:
            literature_rules = (
                "Literature usage rules:\n"
                "- You may strengthen an argument only with evidence from the provided literature context.\n"
                "- If you cite a provided literature item, append markers like [[CITE:lit_xxx]].\n"
                "- Never invent a citation marker and never cite a source ID not present in the literature context.\n"
                "- Keep at most two literature markers in one paragraph unless the original paragraph already has more citations.\n"
            )
        context_prefix = f"{project_fact_pack}\n\n"
        if literature_context:
            context_prefix += f"{literature_context}\n\n"
        section_path = str(block.metadata.get("section_path", "")) or "unknown"
        style_name = str(block.metadata.get("style_name", ""))

        if kind == "heading":
            prefix, rest = _split_heading_prefix(block.text)
            system_prompt = (
                "You are a careful academic editor. You will rewrite ONLY the heading text part (not the numbering prefix). "
                "Return only the rewritten heading text in Chinese (no prefix, no quotes)."
            )
            user_prompt = (
                f"{context_prefix}"
                f"Heading location: {section_path}\n"
                f"Heading style: {style_name}\n\n"
                "Numbering prefix (MUST keep exactly, do NOT output it):\n"
                f"{prefix}\n\n"
                f"{base_rules}\n"
                f"{literature_rules}\n"
                f"Additional instruction: {instruction}\n\n"
                "Heading text to rewrite:\n"
                f"{rest}\n\n"
                "Return only the rewritten heading text (without the prefix)."
            )
            rewritten = _sanitize_output(llm_client.generate(system_prompt=system_prompt, user_prompt=user_prompt, temperature=0.1))
            rewritten = _normalize_protected_tokens(block, rewritten or block.text)
            return (prefix + rewritten).strip() if rewritten else block.text

        if kind == "caption":
            prefix, rest = _split_caption_prefix(block.text)
            system_prompt = (
                "You are a careful academic editor. Rewrite ONLY the caption description part, keeping the caption label/number prefix unchanged. "
                "Return only the rewritten description in Chinese (no prefix, no quotes)."
            )
            user_prompt = (
                f"{context_prefix}"
                f"Caption location: {section_path}\n"
                f"Caption style: {style_name}\n\n"
                "Caption prefix (MUST keep exactly, do NOT output it):\n"
                f"{prefix}\n\n"
                f"{base_rules}\n"
                f"{literature_rules}\n"
                f"Additional instruction: {instruction}\n\n"
                "Caption description to rewrite:\n"
                f"{rest}\n\n"
                "Return only the rewritten caption description (without the prefix)."
            )
            rewritten = _sanitize_output(llm_client.generate(system_prompt=system_prompt, user_prompt=user_prompt, temperature=0.1))
            rewritten = _normalize_protected_tokens(block, rewritten or block.text)
            return (prefix + rewritten).strip() if rewritten else block.text

        if kind == "title":
            system_prompt = (
                "You are a careful academic editor. Rewrite ONLY the thesis title in Chinese. "
                "Keep the meaning and technical terms. Avoid exaggeration. Return only the revised title."
            )
            user_prompt = (
                f"{context_prefix}"
                f"{base_rules}\n"
                f"{literature_rules}\n"
                f"Additional instruction: {instruction}\n\n"
                "Original title:\n"
                f"{block.text}\n\n"
                "Return only the revised title."
            )
            rewritten = _sanitize_output(llm_client.generate(system_prompt=system_prompt, user_prompt=user_prompt, temperature=0.1))
            rewritten = _normalize_protected_tokens(block, rewritten or block.text)
            return rewritten or block.text

        if kind == "references":
            return block.text

        system_prompt = (
            "You are a careful academic editor for a Chinese thesis in autonomous driving reinforcement learning. "
            "Rewrite only the provided paragraph. Preserve the original meaning and structural placeholders. "
            "Return only the revised paragraph in Chinese."
        )
        user_prompt = (
            f"{context_prefix}"
            f"Paragraph location: {section_path}\n"
            f"Paragraph style: {style_name}\n\n"
            f"{base_rules}\n"
            f"{literature_rules}\n"
            "Rewrite requirements:\n"
            "1. Improve clarity, precision, fluency, academic tone, and logical flow.\n"
            "2. Reduce redundancy while keeping content complete.\n"
            "3. If the provided literature directly supports the paragraph, you may add brief evidence-backed support and cite it with [[CITE:lit_xxx]].\n"
            f"4. Follow this additional user instruction conservatively: {instruction}\n\n"
            "Original paragraph:\n"
            f"{block.text}\n\n"
            "Return only the revised paragraph."
        )
        rewritten = _sanitize_output(llm_client.generate(system_prompt=system_prompt, user_prompt=user_prompt, temperature=0.2))
        rewritten = _normalize_protected_tokens(block, rewritten or block.text)
        return rewritten

    def _ensure_source_canonical(self, manifest: ProjectManifest, source_docx: str) -> Tuple[str, CanonicalDocument]:
        project_id = manifest.project_id
        dirs = self.store.ensure_project_dirs(project_id)
        source_revision_id = self._source_revision_id(source_docx)
        source_path = self._canonical_json_path(dirs, source_revision_id)
        if source_path.exists():
            current = self._load_canonical(project_id, source_revision_id)
            parser_version = str(current.metadata.get("parser_version", ""))
            if parser_version == DOCX_CANONICAL_PARSER_VERSION:
                return source_revision_id, current

        artifact = self._store_artifact(
            project_id=project_id,
            dirs=dirs,
            path=source_docx,
            role="draft_source",
            type_="docx",
            metadata={"source_revision_id": source_revision_id},
        )
        canonical_doc = load_docx_canonical(source_docx, artifact_id=artifact.artifact_id)
        self._write_canonical(project_id, dirs, source_revision_id, canonical_doc)
        return source_revision_id, canonical_doc

    def _write_section_states_report(self, project_id: str, revision_id: str) -> None:
        dirs = self.store.ensure_project_dirs(project_id)
        states = self.get_section_state(project_id)
        self.store.write_json(dirs["reports"] / f"{revision_id}.sections.json", states)

    def register_project(self, project_root: str, name: Optional[str] = None) -> ProjectManifest:
        project_id = stable_project_id(project_root)
        dirs = self.store.ensure_project_dirs(project_id)
        existing = self.sqlite.get_project(project_id) or self.store.read_json(dirs["project"] / "manifest.json", {})
        project_paths = _scan_project_paths(project_root)
        if existing:
            manifest = ProjectManifest(**existing)
            manifest.name = name or manifest.name
            manifest.draft_paths = project_paths["draft_paths"]
            manifest.experiment_paths = project_paths["experiment_paths"]
            manifest.figure_paths = project_paths["figure_paths"]
            manifest.literature_pack_paths = project_paths["literature_pack_paths"]
            manifest.updated_at = self.store.now()
        else:
            manifest = ProjectManifest(
                project_id=project_id,
                name=name or Path(project_root).name,
                project_root=str(Path(project_root).resolve()),
                workspace_dir=str(dirs["project"]),
                draft_paths=project_paths["draft_paths"],
                experiment_paths=project_paths["experiment_paths"],
                figure_paths=project_paths["figure_paths"],
                literature_pack_paths=project_paths["literature_pack_paths"],
                style_profile={"language": "zh-CN", "genre": "academic_thesis"},
                created_at=self.store.now(),
                updated_at=self.store.now(),
            )
        self._write_manifest(manifest)
        return manifest

    def build_project_index(self, project_id: str, project_root: str, section_revision_id: str = "") -> SnapshotManifest:
        dirs = self.store.ensure_project_dirs(project_id)
        facts_payload = collect_project_facts(project_root)
        snapshot_hash = _sha1_text(json.dumps(facts_payload, ensure_ascii=False, sort_keys=True))
        for fact_version in facts_payload["fact_versions"]:
            fact_version["snapshot_hash"] = snapshot_hash
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        facts_path = dirs["snapshots"] / f"facts_{timestamp}.json"
        self.store.write_json(facts_path, facts_payload)
        snapshot = SnapshotManifest(
            snapshot_hash=snapshot_hash,
            project_id=project_id,
            scope_type="project",
            scope_id=project_id,
            fact_version_ids=[item["fact_version_id"] for item in facts_payload["fact_versions"]],
            reference_version_ids=[],
            evidence_version_ids=[item["evidence_version_id"] for item in facts_payload["evidence_versions"]],
            section_revision_id=section_revision_id,
            created_at=self.store.now(),
        )
        self.store.write_json(dirs["snapshots"] / f"snapshot_{snapshot.snapshot_hash}.json", snapshot.to_dict())
        self.sqlite.save_snapshot(snapshot.to_dict(), snapshot.created_at)
        manifest_payload = self.sqlite.get_project(project_id) or self.store.read_json(dirs["project"] / "manifest.json", {})
        manifest = ProjectManifest(**manifest_payload)
        manifest.latest_snapshot_hash = snapshot.snapshot_hash
        manifest.updated_at = self.store.now()
        self._write_manifest(manifest)
        return snapshot

    def inspect_literature(self, project_root: str) -> Dict[str, object]:
        manifest = self.register_project(project_root=project_root)
        entries = collect_literature_entries(project_root)
        return {
            "project_id": manifest.project_id,
            "project_root": manifest.project_root,
            "literature_count": len(entries),
            "items": [
                {
                    "literature_id": entry.literature_id,
                    "source_path": entry.source_path,
                    "source_type": entry.source_type,
                    "title": entry.title,
                    "authors": entry.authors,
                    "year": entry.year,
                    "venue": entry.venue,
                    "doi": entry.doi,
                    "citation_key": entry.citation_key,
                    "excerpt": entry.excerpt,
                }
                for entry in entries
            ],
        }

    def review_formula_usage(self, docx_path: str) -> Dict[str, object]:
        canonical = load_docx_canonical(docx_path)
        formula_blocks = [block for block in canonical.blocks if block.block_type == "formula_placeholder"]
        items: List[Dict[str, object]] = []
        issues: List[Dict[str, object]] = []
        searchable_blocks = [block for block in canonical.blocks if block.block_type not in {"formula_placeholder", "reference"}]

        for block in formula_blocks:
            label = block.text.strip()
            paragraph_index = int(block.metadata.get("paragraph_index", block.order_index))
            reference_hits = 0
            for candidate in searchable_blocks:
                if candidate.block_id == block.block_id:
                    continue
                reference_hits += candidate.text.count(label)
            item = {
                "label": label,
                "paragraph_index": paragraph_index,
                "reference_hit_count": reference_hits,
                "section_path": block.metadata.get("section_path", ""),
                "has_embedded_objects": bool(block.metadata.get("has_embedded_objects")),
            }
            items.append(item)
            if reference_hits <= 0:
                issues.append(
                    {
                        "type": "formula_unreferenced",
                        "severity": "warning",
                        "message": f"公式编号 {label} 在正文中未发现显式引用。",
                        "paragraph_index": paragraph_index,
                    }
                )

        word_equations: Dict[str, object] = {}
        mathtype_objects: Dict[str, object] = {}
        try:
            from paper_mcp_server.word_service import PaperWordMCPService

            word_service = PaperWordMCPService()
            word_equations = word_service.inspect_word_equations(docx_path)
            mathtype_objects = word_service.inspect_mathtype_objects(docx_path)
        except Exception as exc:
            word_equations = {"error": str(exc)}
            mathtype_objects = {"error": str(exc)}

        return {
            "docx_path": str(Path(docx_path).resolve()),
            "formula_count": len(formula_blocks),
            "items": items,
            "issues": issues,
            "word_equations": word_equations,
            "mathtype_objects": mathtype_objects,
        }

    def list_sections(self, project_root: str, source_docx: str) -> List[Dict[str, object]]:
        manifest = self.register_project(project_root=project_root)
        _, canonical_doc = self._ensure_source_canonical(manifest, source_docx)
        return [
            {
                "section_id": section.section_id,
                "parent_section_id": section.parent_section_id,
                "section_title": section.section_title,
                "section_path": section.section_path,
                "order_index": section.order_index,
                "level": section.level,
                "block_count": len(section.block_ids),
            }
            for section in canonical_doc.sections
            if section.section_id != "section_root"
        ]

    def rewrite_section(
        self,
        project_root: str,
        source_docx: str,
        section_id: str,
        env_file: Optional[str],
        model: str = "gpt-5.4",
        instruction: str = "请在不改变科学内容的前提下提升学术表达、清晰度和严谨性。",
        rewrite_mode: str = "body",
        base_revision_id: str = "",
        max_blocks: int = 0,
    ) -> Dict[str, object]:
        manifest = self.register_project(project_root=project_root)
        llm_client = self._require_llm_client(env_file=env_file, model=model)
        snapshot = self.build_project_index(project_id=manifest.project_id, project_root=project_root, section_revision_id=base_revision_id)
        project_fact_pack = build_fact_pack_text(project_root)
        literature_entries = collect_literature_entries(project_root)
        return self._rewrite_section_with_context(
            manifest=manifest,
            source_docx=source_docx,
            section_id=section_id,
            llm_client=llm_client,
            project_fact_pack=project_fact_pack,
            literature_entries=literature_entries,
            snapshot=snapshot,
            model=model,
            instruction=instruction,
            rewrite_mode=rewrite_mode,
            base_revision_id=base_revision_id,
            max_blocks=max_blocks,
        )

    def _rewrite_section_with_context(
        self,
        manifest: ProjectManifest,
        source_docx: str,
        section_id: str,
        llm_client: LLMClient,
        project_fact_pack: str,
        literature_entries: List[LiteratureEntry],
        snapshot: SnapshotManifest,
        model: str,
        instruction: str,
        rewrite_mode: str,
        base_revision_id: str = "",
        max_blocks: int = 0,
    ) -> Dict[str, object]:
        source_revision_id, _ = self._ensure_source_canonical(manifest, source_docx)
        base_id = base_revision_id or source_revision_id
        base_canonical = self._load_canonical(manifest.project_id, base_id)
        base_path = str(self._canonical_json_path(self.store.ensure_project_dirs(manifest.project_id), base_id).resolve())

        section = base_canonical.get_section(section_id)
        if section is None:
            raise KeyError(f"找不到 section_id: {section_id}")

        revised_canonical = base_canonical.clone()
        processed_count = 0
        changed_count = 0
        trace_records: List[Dict[str, object]] = []
        remaining = max_blocks

        for block in revised_canonical.section_blocks(section_id):
            original_text = block.text
            skip, reason, kind = _skip_block(block, rewrite_mode=rewrite_mode)
            if skip:
                trace_records.append(
                    {
                        "block_id": block.block_id,
                        "index": block.order_index,
                        "style": block.metadata.get("style_name", ""),
                        "section_id": section_id,
                        "section_path": block.metadata.get("section_path", section.section_path),
                        "kind": kind,
                        "status": "skipped",
                        "original": original_text,
                        "revised": original_text,
                        "reason": reason,
                    }
                )
                continue
            if max_blocks and remaining <= 0:
                trace_records.append(
                    {
                        "block_id": block.block_id,
                        "index": block.order_index,
                        "style": block.metadata.get("style_name", ""),
                        "section_id": section_id,
                        "section_path": block.metadata.get("section_path", section.section_path),
                        "kind": kind,
                        "status": "deferred",
                        "original": original_text,
                        "revised": original_text,
                        "reason": "max_blocks_limit",
                    }
                )
                continue

            manual = self._manual_rewrite(original_text)
            revised_text = original_text
            status = "llm"
            reason = "academic_polish"
            if manual is not None:
                revised_text = manual
                status = "manual"
                reason = "repo_fact_correction"
            else:
                try:
                    literature_context = render_literature_context(literature_entries, block.text, max_items=4)
                    revised_text = self._rewrite_block(
                        llm_client,
                        project_fact_pack,
                        block,
                        instruction,
                        kind=kind,
                        literature_context=literature_context,
                    ) or block.text
                except Exception as exc:
                    revised_text = original_text
                    status = "fallback"
                    reason = f"request_failed:{type(exc).__name__}"

            if revised_text != original_text:
                block.text = revised_text
                changed_count += 1
            processed_count += 1
            if max_blocks:
                remaining -= 1
            trace_records.append(
                {
                    "block_id": block.block_id,
                    "index": block.order_index,
                    "style": block.metadata.get("style_name", ""),
                    "section_id": section_id,
                    "section_path": block.metadata.get("section_path", section.section_path),
                    "kind": kind,
                    "status": status,
                    "original": original_text,
                    "revised": revised_text,
                    "reason": reason,
                }
            )

        timestamp = time.strftime("%Y%m%d_%H%M%S")
        revision_id = f"revision_{timestamp}_{section_id[-6:]}"
        dirs = self.store.ensure_project_dirs(manifest.project_id)
        revision_dir = dirs["revisions"] / revision_id
        revision_dir.mkdir(parents=True, exist_ok=True)
        trace_path = revision_dir / "trace.json"
        self.store.write_json(trace_path, trace_records)
        canonical_path = self._write_canonical(manifest.project_id, dirs, revision_id, revised_canonical)

        ledger_entry = RunLedgerEntry(
            ledger_entry_id=f"ledger_{timestamp}_{section_id[-6:]}",
            project_id=manifest.project_id,
            action_type="rewrite_section",
            input_snapshot_hash=snapshot.snapshot_hash,
            model_provider="responses_api",
            model_name=model,
            model_params={"rewrite_mode": rewrite_mode},
            build_status_id="",
            produced_revision_id=revision_id,
            operator="system",
            decision="rewritten",
            parser_version=DOCX_CANONICAL_PARSER_VERSION,
            parser_fallback_chain_version="none",
            citation_normalizer_version="paper_core-citation-0.2",
            review_rule_set_version="paper_core-review-0.2",
            dependency_rule_version="paper_core-dependency-0.2",
            export_renderer_version="paper_core-docx-0.3",
            created_at=self.store.now(),
        )
        self._write_ledger(ledger_entry)

        revision = RevisionRecord(
            revision_id=revision_id,
            target_type="section",
            target_id=section_id,
            before_path=base_path,
            after_path=str(canonical_path.resolve()),
            diff_path="",
            parent_revision_id=base_revision_id or source_revision_id,
            source_run_id=ledger_entry.ledger_entry_id,
            source_kind="system_generated",
            project_id=manifest.project_id,
            source_docx=str(Path(source_docx).resolve()),
            trace_path=str(trace_path.resolve()),
            created_at=self.store.now(),
        )
        self._write_revision_record(revision)

        manifest.latest_revision_id = revision_id
        manifest.latest_snapshot_hash = snapshot.snapshot_hash
        manifest.updated_at = self.store.now()
        self._write_manifest(manifest)

        return {
            "project_id": manifest.project_id,
            "snapshot_hash": snapshot.snapshot_hash,
            "revision_id": revision_id,
            "parent_revision_id": revision.parent_revision_id,
            "section_id": section_id,
            "section_title": section.section_title,
            "section_path": section.section_path,
            "processed_count": processed_count,
            "changed_count": changed_count,
            "trace_path": str(trace_path.resolve()),
        }

    def review_section(self, project_id: str, revision_id: str, section_id: str = "") -> Dict[str, object]:
        revision_payload = self._load_revision(project_id, revision_id)
        if not revision_payload:
            raise KeyError(f"找不到 revision_id: {revision_id}")
        revision = RevisionRecord(**revision_payload)
        section_id = section_id or revision.target_id
        revised_canonical = self._load_canonical(project_id, revision_id)
        original_canonical = self._load_canonical_from_path(revision.before_path)
        revised_section = revised_canonical.get_section(section_id)
        if revised_section is None:
            raise KeyError(f"找不到 section_id: {section_id}")

        original_blocks = original_canonical.section_blocks(section_id)
        revised_blocks = revised_canonical.section_blocks(section_id)
        trace_records = self.store.read_json(Path(revision.trace_path), [])
        policy_profile = infer_policy_profile(revised_section.section_title)
        review_snapshot_id = f"review_{revision_id}"
        issues, build_status = review_section_revision(
            original_blocks=original_blocks,
            revised_blocks=revised_blocks,
            trace_records=trace_records,
            target_id=section_id,
            section_id=section_id,
            section_path=revised_section.section_path,
            review_snapshot_id=review_snapshot_id,
            policy_profile_version=policy_profile,
        )

        self._write_issues(project_id, revision_id, issues)
        review_snapshot = ReviewSnapshot(
            review_snapshot_id=review_snapshot_id,
            project_id=project_id,
            revision_id=revision_id,
            issue_ids=[issue.issue_id for issue in issues],
            issue_count=len(issues),
            blocking_issue_count=len([issue for issue in issues if issue.is_blocking and issue.issue_status == "open"]),
            warning_issue_count=len([issue for issue in issues if (not issue.is_blocking) and issue.issue_status == "open"]),
            created_at=self.store.now(),
        )
        self._write_review_snapshot(project_id, review_snapshot)
        self._write_build(project_id, build_status)

        approval = ApprovalRecord(
            approval_id=f"approval_{revision_id}",
            target_type="section",
            target_id=section_id,
            revision_id=revision_id,
            approver="",
            decision="pending",
            comment="待人工审批。",
            created_at=self.store.now(),
        )
        self._write_approval(project_id, approval)

        revision.build_id = build_status.build_id
        revision.approval_id = approval.approval_id
        self._write_revision_record(revision)

        section_state = SectionState(
            section_id=section_id,
            section_name=revised_section.section_title,
            section_path=revised_section.section_path,
            workflow_status="ready_for_gate" if build_status.status in {"pass", "warning"} else "reviewing",
            evidence_status="blocked" if build_status.status == "fail" else "grounded",
            approval_status="pending",
            goal="章节级学术化优化与项目事实校核",
            draft_path=revision.after_path,
            approved_revision_id="",
            stale_reason="",
            last_review_snapshot_id=review_snapshot.review_snapshot_id,
            last_build_id=build_status.build_id,
            last_reviewed_at=self.store.now(),
        )
        self.sqlite.save_section_state(project_id, section_state.to_dict(), section_state.last_reviewed_at)
        self._write_section_states_report(project_id, revision_id)
        return {
            "project_id": project_id,
            "revision_id": revision_id,
            "section_id": section_id,
            "section_state": section_state.to_dict(),
            "build_status": build_status.to_dict(),
            "issues": [issue.to_dict() for issue in issues],
        }

    def record_approval(self, project_id: str, revision_id: str, approver: str, decision: str, comment: str = "") -> Dict[str, object]:
        revision_payload = self._load_revision(project_id, revision_id)
        if not revision_payload:
            raise KeyError(f"找不到 revision_id: {revision_id}")
        revision = RevisionRecord(**revision_payload)
        approval = ApprovalRecord(
            approval_id=f"approval_{revision_id}_{int(time.time())}",
            target_type=revision.target_type,
            target_id=revision.target_id,
            revision_id=revision_id,
            approver=approver,
            decision=decision,
            comment=comment,
            created_at=self.store.now(),
        )
        self._write_approval(project_id, approval)
        revision.approval_id = approval.approval_id
        self._write_revision_record(revision)

        section_states = {item["section_id"]: item for item in self.sqlite.list_section_states(project_id)}
        state_payload = section_states.get(revision.target_id)
        if state_payload:
            state = SectionState(**state_payload)
            state.approval_status = "approved" if decision == "approved" else "rejected"
            state.approved_revision_id = revision_id if decision == "approved" else ""
            state.last_reviewed_at = self.store.now()
            self.sqlite.save_section_state(project_id, state.to_dict(), state.last_reviewed_at)
            self._write_section_states_report(project_id, revision_id)
            return {"approval": approval.to_dict(), "section_state": state.to_dict()}
        return {"approval": approval.to_dict(), "section_state": {}}

    def export_paper(
        self,
        project_id: str,
        revision_id: str,
        output_dir: str,
        export_scope: str = "current_draft",
        export_format: str = "docx",
        format_profile: Optional[Dict[str, object]] = None,
    ) -> Dict[str, object]:
        if export_format != "docx":
            raise ValueError("当前仅支持导出 docx。")
        revision_payload = self._load_revision(project_id, revision_id)
        if not revision_payload:
            raise KeyError(f"找不到 revision_id: {revision_id}")
        canonical_doc = self._load_canonical(project_id, revision_id)
        section_state_payloads = self.sqlite.list_section_states(project_id)
        section_states = [SectionState(**payload) for payload in section_state_payloads]
        project_gate_summary = self._project_gate_summary([state.to_dict() for state in section_states])
        section_builds: List[BuildStatus] = []
        for state in section_states:
            if state.last_build_id:
                build_payload = self.sqlite.get_build(state.last_build_id)
                if build_payload:
                    section_builds.append(BuildStatus(**build_payload))

        project_review_snapshot_id = f"project_review_{revision_id}"
        project_issues, project_build = aggregate_project_build(
            project_id=project_id,
            section_states=section_states,
            section_builds=section_builds,
            export_scope=export_scope,
            review_snapshot_id=project_review_snapshot_id,
        )
        self._write_issues(project_id, revision_id, project_issues, suffix=".project")
        self._write_build(project_id, project_build)
        review_snapshot = ReviewSnapshot(
            review_snapshot_id=project_review_snapshot_id,
            project_id=project_id,
            revision_id=revision_id,
            issue_ids=[issue.issue_id for issue in project_issues],
            issue_count=len(project_issues),
            blocking_issue_count=len([issue for issue in project_issues if issue.is_blocking]),
            warning_issue_count=len([issue for issue in project_issues if not issue.is_blocking]),
            created_at=self.store.now(),
        )
        self._write_review_snapshot(project_id, review_snapshot)

        if export_scope == "approved_only" and project_build.status == "fail":
            raise RuntimeError("当前项目未满足正式导出条件，请先解决 blocking issue 或完成审批。")

        timestamp = time.strftime("%Y%m%d_%H%M%S")
        output_path = Path(output_dir) / _make_revision_file_name(output_dir)
        output_docx = export_canonical_to_docx(canonical_doc, str(output_path), format_profile=format_profile)
        structure_report = compare_docx_structure(canonical_doc.source_docx, output_docx)
        format_report = audit_docx_format(output_docx, canonical_doc, format_profile) if format_profile else {}
        dirs = self.store.ensure_project_dirs(project_id)
        self._store_artifact(project_id, dirs, output_docx, role="project_export", type_="docx", metadata={"revision_id": revision_id, "export_scope": export_scope})

        export_record = ExportRecord(
            export_id=f"export_{timestamp}",
            project_id=project_id,
            revision_id=revision_id,
            target_type="project",
            target_id=project_id,
            export_scope=export_scope,
            export_format=export_format,
            output_path=output_docx,
            created_at=self.store.now(),
            warning_issue_ids=project_build.warning_issue_ids,
            source_docx=canonical_doc.source_docx,
        )
        self.store.write_json(dirs["exports"] / f"{export_record.export_id}.json", export_record.to_dict())
        self.sqlite.save_export(export_record.to_dict(), export_record.created_at)

        ledger_entry = RunLedgerEntry(
            ledger_entry_id=f"ledger_export_{timestamp}",
            project_id=project_id,
            action_type="export_paper",
            input_snapshot_hash=self.sqlite.get_project(project_id).get("latest_snapshot_hash", ""),
            model_provider="none",
            model_name="none",
            build_status_id=project_build.build_id,
            produced_revision_id=revision_id,
            operator="system",
            decision="exported",
            parser_version=DOCX_CANONICAL_PARSER_VERSION,
            parser_fallback_chain_version="none",
            citation_normalizer_version="paper_core-citation-0.2",
            review_rule_set_version="paper_core-review-0.2",
            dependency_rule_version="paper_core-dependency-0.2",
            export_renderer_version="paper_core-docx-0.3",
            created_at=self.store.now(),
        )
        self._write_ledger(ledger_entry)

        return {
            "project_id": project_id,
            "revision_id": revision_id,
            "output_docx": output_docx,
            "build_status": project_build.to_dict(),
            "issues": [issue.to_dict() for issue in project_issues],
            "export_scope": export_scope,
            "project_gate": project_gate_summary,
            "structure_report": structure_report,
            "format_report": format_report,
        }

    def process_docx(
        self,
        project_root: str,
        source_docx: str,
        output_dir: str,
        env_file: Optional[str],
        model: str = "gpt-5.4",
        instruction: str = "请在不改变科学内容的前提下提升学术表达、清晰度和严谨性。",
        max_paragraphs: int = 0,
        rewrite_mode: str = "body",
        format_profile: Optional[Dict[str, object]] = None,
    ) -> Dict[str, object]:
        """Convenience wrapper that batches the section-level workflow over one docx."""
        manifest = self.register_project(project_root=project_root)
        snapshot = self.build_project_index(project_id=manifest.project_id, project_root=project_root)
        llm_client = self._require_llm_client(env_file=env_file, model=model)
        project_fact_pack = build_fact_pack_text(project_root)
        literature_entries = collect_literature_entries(project_root)
        _, source_canonical = self._ensure_source_canonical(manifest, source_docx)
        section_ids = [
            section.section_id
            for section in source_canonical.sections
            if section.section_id != "section_root" and section.section_title != "参考文献"
        ]

        current_revision_id = ""
        processed_count = 0
        changed_count = 0
        for section_id in section_ids:
            remaining = max(max_paragraphs - processed_count, 0) if max_paragraphs else 0
            if max_paragraphs and remaining <= 0:
                break
            rewrite_result = self._rewrite_section_with_context(
                manifest=manifest,
                source_docx=source_docx,
                section_id=section_id,
                llm_client=llm_client,
                project_fact_pack=project_fact_pack,
                literature_entries=literature_entries,
                snapshot=snapshot,
                model=model,
                instruction=instruction,
                rewrite_mode=rewrite_mode,
                base_revision_id=current_revision_id,
                max_blocks=remaining,
            )
            current_revision_id = rewrite_result["revision_id"]
            processed_count += int(rewrite_result["processed_count"])
            changed_count += int(rewrite_result["changed_count"])
            self.review_section(project_id=manifest.project_id, revision_id=current_revision_id, section_id=section_id)

        if not current_revision_id:
            raise RuntimeError("未生成任何章节 revision，无法导出。")

        export_result = self.export_paper(
            project_id=manifest.project_id,
            revision_id=current_revision_id,
            output_dir=output_dir,
            export_scope="current_draft",
            export_format="docx",
            format_profile=format_profile,
        )
        manifest.latest_revision_id = current_revision_id
        manifest.latest_snapshot_hash = snapshot.snapshot_hash
        manifest.updated_at = self.store.now()
        self._write_manifest(manifest)
        return {
            "project_id": manifest.project_id,
            "snapshot_hash": snapshot.snapshot_hash,
            "revision_id": current_revision_id,
            "output_docx": export_result["output_docx"],
            "processed_count": processed_count,
            "changed_count": changed_count,
            "build_status": export_result["build_status"],
            "issues": export_result["issues"],
            "export_scope": export_result["export_scope"],
            "section_count": len(section_ids),
            "project_gate": export_result["project_gate"],
            "structure_report": export_result.get("structure_report", {}),
            "format_report": export_result.get("format_report", {}),
        }

    def _derive_ready_to_export(self, section_state: Dict[str, object], build_status: Dict[str, object]) -> bool:
        return (
            section_state.get("workflow_status") == "ready_for_gate"
            and build_status.get("status") in {"pass", "warning"}
            and section_state.get("approval_status") == "approved"
            and section_state.get("evidence_status") not in {"stale", "blocked"}
        )

    def _project_gate_summary(self, section_states: List[Dict[str, object]]) -> Dict[str, object]:
        if not section_states:
            return {
                "status": "",
                "ready_to_export": False,
                "reason_codes": [],
                "status_explanation": "尚无章节状态，项目级门禁尚未建立。",
                "section_gate_pass_count": 0,
                "section_gate_warning_count": 0,
                "section_gate_fail_count": 0,
                "approval_pending_section_count": 0,
                "quality_warning_section_count": 0,
                "quality_blocking_section_count": 0,
                "missing_build_section_count": 0,
            }
        has_fail = False
        has_warning = False
        ready = True
        gate_pass_count = 0
        gate_warning_count = 0
        gate_fail_count = 0
        approval_pending_count = 0
        missing_build_count = 0
        for state in section_states:
            if state.get("approval_status") != "approved":
                approval_pending_count += 1
            build = self.sqlite.get_build(state.get("last_build_id", "")) if state.get("last_build_id") else {}
            if not build:
                ready = False
                has_warning = True
                missing_build_count += 1
                continue
            if build.get("status") == "fail":
                has_fail = True
                gate_fail_count += 1
            elif build.get("status") == "warning":
                has_warning = True
                gate_warning_count += 1
            elif build.get("status") == "pass":
                gate_pass_count += 1
            if not self._derive_ready_to_export(state, build):
                ready = False
        reason_codes: List[str] = []
        quality_blocking_count = gate_fail_count
        quality_warning_count = gate_warning_count + missing_build_count
        if quality_blocking_count:
            reason_codes.append("quality_blocking")
        if quality_warning_count:
            reason_codes.append("quality_warning")
        if approval_pending_count:
            reason_codes.append("approval_pending_warning")

        if has_fail:
            status = "fail"
            status_explanation = "项目级状态为 fail，原因是仍存在章节级质量阻塞问题。"
        elif has_warning or not ready:
            status = "warning"
            if reason_codes == ["approval_pending_warning"]:
                status_explanation = "项目级 warning 仅来自 approval_pending；章节级质量门禁已通过。"
            elif "approval_pending_warning" in reason_codes and any(
                code in {"quality_warning", "quality_blocking"} for code in reason_codes
            ):
                status_explanation = "项目级 warning 同时包含待审批章节与质量类告警，请分别查看项目级原因码。"
            else:
                status_explanation = "项目级 warning 来自章节级质量告警或缺少构建状态。"
        else:
            status = "pass"
            status_explanation = "所有章节质量门禁与审批条件均已满足，可进入正式导出。"

        return {
            "status": status,
            "ready_to_export": ready,
            "reason_codes": reason_codes,
            "status_explanation": status_explanation,
            "section_gate_pass_count": gate_pass_count,
            "section_gate_warning_count": gate_warning_count,
            "section_gate_fail_count": gate_fail_count,
            "approval_pending_section_count": approval_pending_count,
            "quality_warning_section_count": quality_warning_count,
            "quality_blocking_section_count": quality_blocking_count,
            "missing_build_section_count": missing_build_count,
        }

    def get_project_status(self, project_id: str) -> Dict[str, object]:
        manifest = self.sqlite.get_project(project_id) or self.store.read_json(self.store.ensure_project_dirs(project_id)["project"] / "manifest.json", {})
        revision_payloads = self.sqlite.list_revisions(project_id)
        section_states = self.get_section_state(project_id)
        project_gate = self._project_gate_summary(section_states)
        return {
            "project": manifest,
            "revision_count": len(revision_payloads),
            "latest_revision_id": manifest.get("latest_revision_id", ""),
            "latest_snapshot_hash": manifest.get("latest_snapshot_hash", ""),
            "latest_build_status": project_gate["status"],
            "ready_to_export": project_gate["ready_to_export"],
            "project_gate": project_gate,
        }

    def get_revision_detail(self, project_id: str, revision_id: str) -> Dict[str, object]:
        revision = self._load_revision(project_id, revision_id)
        build = self.sqlite.get_build(revision.get("build_id", "")) if revision.get("build_id") else {}
        approval = self.sqlite.get_approval(revision.get("approval_id", "")) if revision.get("approval_id") else {}
        ledger = self.sqlite.get_ledger(revision.get("source_run_id", "")) if revision.get("source_run_id") else {}
        trace = self.store.read_json(Path(revision.get("trace_path", "")), []) if revision.get("trace_path") else []
        return {"revision": revision, "build": build, "approval": approval, "ledger": ledger, "trace": trace}

    def list_review_issues(self, project_id: str, revision_id: str) -> List[Dict[str, object]]:
        issues = self.sqlite.list_issues(project_id, revision_id)
        if issues:
            return issues
        dirs = self.store.ensure_project_dirs(project_id)
        return self.store.read_json(dirs["issues"] / f"{revision_id}.issues.json", [])

    def get_section_state(self, project_id: str) -> List[Dict[str, object]]:
        section_states = self.sqlite.list_section_states(project_id)
        for section in section_states:
            build = self.sqlite.get_build(section.get("last_build_id", "")) if section.get("last_build_id") else {}
            section["ready_to_export"] = self._derive_ready_to_export(section, build)
        return sorted(section_states, key=lambda item: item.get("section_path", ""))

    def inspect_evidence(self, project_id: str) -> Dict[str, object]:
        manifest = self.sqlite.get_project(project_id) or self.store.read_json(self.store.ensure_project_dirs(project_id)["project"] / "manifest.json", {})
        snapshot_hash = manifest.get("latest_snapshot_hash", "")
        dirs = self.store.ensure_project_dirs(project_id)
        if not snapshot_hash:
            return {}
        fact_files = sorted(dirs["snapshots"].glob("facts_*.json"))
        latest_facts = self.store.read_json(fact_files[-1], {}) if fact_files else {}
        snapshot = self.sqlite.get_snapshot(snapshot_hash) or self.store.read_json(dirs["snapshots"] / f"snapshot_{snapshot_hash}.json", {})
        return {"snapshot": snapshot, "facts": latest_facts}

    def plan_docx_support_actions(self, project_root: str, docx_path: str) -> Dict[str, object]:
        manifest = self.register_project(project_root=project_root)
        literature_entries = collect_literature_entries(project_root)
        canonical = load_docx_canonical(docx_path)
        formula_review = self.review_formula_usage(docx_path)

        reference_inspection: Dict[str, object] = {"referenceCount": 0, "items": []}
        try:
            from paper_mcp_server.word_service import PaperWordMCPService

            reference_inspection = PaperWordMCPService().inspect_reference_entries(docx_path)
        except Exception as exc:
            reference_inspection = {"referenceCount": 0, "items": [], "error": str(exc)}

        existing_items = list(reference_inspection.get("items", []))
        next_reference_index = int(reference_inspection.get("referenceCount", 0))
        literature_resolutions: Dict[str, Dict[str, object]] = {}
        insert_actions: List[Dict[str, object]] = []
        citation_actions: List[Dict[str, object]] = []
        unresolved_markers: List[Dict[str, object]] = []

        for block in canonical.blocks:
            if block.block_type == "reference":
                continue
            paragraph_index = int(block.metadata.get("paragraph_index", block.order_index))
            for literature_id in extract_citation_markers(block.text):
                entry = find_literature_by_id(literature_entries, literature_id)
                if entry is None:
                    unresolved_markers.append(
                        {
                            "literature_id": literature_id,
                            "paragraph_index": paragraph_index,
                            "reason": "literature_not_found",
                        }
                    )
                    continue

                resolution = literature_resolutions.get(literature_id)
                if resolution is None:
                    matched_item = next((item for item in existing_items if _reference_item_matches_entry(item, entry)), None)
                    if matched_item is not None:
                        resolution = {
                            "status": "existing",
                            "referenceIndex": int(matched_item["referenceIndex"]),
                            "bookmarkName": str(matched_item["bookmarkName"]),
                            "referenceText": str(matched_item.get("text", "")),
                        }
                    else:
                        next_reference_index += 1
                        resolution = {
                            "status": "planned_insert",
                            "referenceIndex": int(next_reference_index),
                            "bookmarkName": f"ref_bib_{next_reference_index}",
                            "referenceText": format_reference_entry(entry),
                        }
                        insert_actions.append(
                            {
                                "operation": "word_insert_reference_entry",
                                "literature_id": literature_id,
                                "reference_text": resolution["referenceText"],
                            }
                        )
                    literature_resolutions[literature_id] = resolution

                citation_actions.append(
                    {
                        "operation": "word_replace_reference_token_with_citation",
                        "literature_id": literature_id,
                        "source_paragraph_index": paragraph_index,
                        "token_text": f"[[CITE:{literature_id}]]",
                    }
                )

        actions = insert_actions + citation_actions
        if actions:
            actions.append({"operation": "word_repair_cross_references"})

        return {
            "project_id": manifest.project_id,
            "docx_path": str(Path(docx_path).resolve()),
            "literature_count": len(literature_entries),
            "reference_count_before": int(reference_inspection.get("referenceCount", 0)),
            "literature_resolutions": literature_resolutions,
            "actions": actions,
            "unresolved_markers": unresolved_markers,
            "formula_review": formula_review,
        }

    def _prepare_support_action_target(
        self,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> Path:
        source = Path(docx_path).resolve()
        if overwrite:
            return source
        if output_path:
            target = Path(output_path).expanduser().resolve()
        else:
            target_dir = Path(output_dir).expanduser().resolve() if output_dir else source.parent
            target_dir.mkdir(parents=True, exist_ok=True)
            target = target_dir / _make_revision_file_name(str(target_dir), stem=base_name)
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, target)
        return target

    def apply_docx_support_actions(
        self,
        project_root: str,
        docx_path: str,
        *,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        format_profile_path: str = "",
    ) -> Dict[str, object]:
        plan = self.plan_docx_support_actions(project_root=project_root, docx_path=docx_path)
        target = self._prepare_support_action_target(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

        from paper_mcp_server.word_service import PaperWordMCPService

        word_service = PaperWordMCPService()
        current_docx = str(target)
        execution_log: List[Dict[str, object]] = []
        applied_resolutions = {key: dict(value) for key, value in plan["literature_resolutions"].items()}

        for action in plan["actions"]:
            operation = str(action["operation"])
            if operation == "word_insert_reference_entry":
                literature_id = str(action["literature_id"])
                result = word_service.insert_reference_entry(
                    current_docx,
                    reference_text=str(action["reference_text"]),
                    format_profile_path=format_profile_path,
                    overwrite=True,
                )
                applied_resolutions[literature_id] = {
                    "status": "inserted",
                    "referenceIndex": int(result["insertedReferenceIndex"]),
                    "bookmarkName": str(result["bookmarkName"]),
                    "referenceText": str(action["reference_text"]),
                }
                execution_log.append({"operation": operation, "literature_id": literature_id, "result": result})
                continue

            if operation == "word_replace_reference_token_with_citation":
                literature_id = str(action["literature_id"])
                resolution = applied_resolutions.get(literature_id)
                if not resolution:
                    execution_log.append(
                        {
                            "operation": operation,
                            "literature_id": literature_id,
                            "status": "skipped",
                            "reason": "missing_reference_resolution",
                        }
                    )
                    continue
                result = word_service.replace_reference_token_with_citation(
                    current_docx,
                    source_paragraph_index=int(action["source_paragraph_index"]),
                    token_text=str(action["token_text"]),
                    reference_index=int(resolution["referenceIndex"]),
                    overwrite=True,
                )
                execution_log.append({"operation": operation, "literature_id": literature_id, "result": result})
                continue

            if operation == "word_repair_cross_references":
                result = word_service.repair_cross_references(current_docx, overwrite=True)
                execution_log.append({"operation": operation, "result": result})
                continue

        final_reference_inspection = word_service.inspect_reference_entries(current_docx)
        final_crossref_inspection = word_service.inspect_cross_references(current_docx)
        final_formula_review = self.review_formula_usage(current_docx)
        return {
            "project_id": plan["project_id"],
            "source_docx": str(Path(docx_path).resolve()),
            "output_docx": current_docx,
            "executed_action_count": len(execution_log),
            "execution_log": execution_log,
            "unresolved_markers": plan["unresolved_markers"],
            "literature_resolutions": applied_resolutions,
            "reference_count_after": final_reference_inspection.get("referenceCount", 0),
            "ref_field_count_after": final_crossref_inspection.get("refFieldCount", 0),
            "broken_ref_field_count_after": final_crossref_inspection.get("brokenRefFieldCount", 0),
            "formula_review": final_formula_review,
        }

    def inspect_docx_artifacts(self, docx_path: str) -> Dict[str, object]:
        structure = inspect_docx_structure(docx_path)
        package = inspect_docx_package(docx_path)
        return {"structure": structure, "package": package}

    def audit_export_format(
        self,
        project_id: str,
        revision_id: str,
        docx_path: str,
        format_profile: Dict[str, object],
    ) -> Dict[str, object]:
        canonical_doc = self._load_canonical(project_id, revision_id)
        return audit_docx_format(docx_path, canonical_doc, format_profile)

    def rollback_revision(
        self,
        project_id: str,
        revision_id: str,
        output_dir: str,
        format_profile: Optional[Dict[str, object]] = None,
    ) -> Dict[str, str]:
        canonical_doc = self._load_canonical(project_id, revision_id)
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        rollback_path = Path(output_dir) / f"论文草稿_rollback_{timestamp}.docx"
        rollback_docx = export_canonical_to_docx(canonical_doc, str(rollback_path), format_profile=format_profile)
        return {"revision_id": revision_id, "rollback_docx": rollback_docx}
