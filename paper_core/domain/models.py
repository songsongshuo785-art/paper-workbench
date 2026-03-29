# -*- coding: utf-8 -*-
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Dict, List, Optional


@dataclass
class Anchor:
    anchor_id: str = ""
    artifact_id: str = ""
    anchor_type: str = ""
    page: Optional[int] = None
    paragraph_id: str = ""
    table_id: str = ""
    row_index: Optional[int] = None
    col_index: Optional[int] = None
    line_start: Optional[int] = None
    line_end: Optional[int] = None
    figure_id: str = ""
    extra: Dict[str, object] = field(default_factory=dict)
    source_kind: str = ""
    source_path: str = ""
    note: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class SourceArtifact:
    artifact_id: str
    path: str
    type: str
    role: str
    parse_status: str = "parsed"
    parse_confidence: float = 1.0
    content_hash: str = ""
    metadata: Dict[str, object] = field(default_factory=dict)
    created_at: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class EvidenceItem:
    evidence_id: str
    artifact_id: str = ""
    evidence_type: str = ""
    stable_metadata: Dict[str, object] = field(default_factory=dict)
    tags: List[str] = field(default_factory=list)
    title: str = ""
    source_kind: str = ""
    anchor: Anchor = field(default_factory=Anchor)
    summary: str = ""

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        payload["anchor"] = self.anchor.to_dict()
        return payload


@dataclass
class EvidenceVersion:
    evidence_version_id: str
    evidence_id: str
    text: str = ""
    anchor: Dict[str, object] = field(default_factory=dict)
    content_hash: str = ""
    parser_version: str = ""
    parser_fallback_chain_version: str = ""
    snapshot_hash: str = ""
    created_at: str = ""
    extracted_text: str = ""

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        if not payload["text"] and payload["extracted_text"]:
            payload["text"] = payload["extracted_text"]
        return payload


@dataclass
class FactItem:
    fact_id: str
    subject: str
    predicate: str
    object_value: str
    object_type: str
    unit: str
    evidence_ids: List[str]
    fact_kind: str = "observed"
    source_kind: str = "repo"
    confidence: float = 1.0
    tags: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class FactVersion:
    fact_version_id: str
    fact_id: str
    snapshot_hash: str
    normalized_fact_hash: str
    created_at: str = ""
    derived_from_fact_version_ids: List[str] = field(default_factory=list)
    detail: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class ClaimSpan:
    claim_span_id: str
    claim_id: str = ""
    revision_id: str = ""
    section_id: str = ""
    block_id: str = ""
    char_start: int = 0
    char_end: int = 0
    section_path: str = ""
    paragraph_index: int = 0
    text: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class ClaimItem:
    claim_id: str
    section_id: str = ""
    section_path: str = ""
    claim_type: str = "statement"
    text: str = ""
    claim_span_id: str = ""
    evidence_status: str = "grounded"
    citation_status: str = "unchecked"
    linked_fact_ids: List[str] = field(default_factory=list)
    linked_citation_ids: List[str] = field(default_factory=list)
    risk_level: str = "medium"
    resolution_policy: str = "allow_with_warning"

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class ExperimentRun:
    experiment_run_id: str
    project_id: str = ""
    config_artifact_id: str = ""
    log_artifact_ids: List[str] = field(default_factory=list)
    result_artifact_ids: List[str] = field(default_factory=list)
    status: str = ""
    created_at: str = ""
    run_id: str = ""
    name: str = ""
    source_path: str = ""

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        if not payload["run_id"]:
            payload["run_id"] = self.experiment_run_id
        return payload


@dataclass
class MetricItem:
    metric_id: str
    experiment_run_id: str = ""
    scene: str = ""
    method: str = ""
    metric_name: str = ""
    metric_value: str = ""
    unit: str = ""
    name: str = ""
    value: str = ""
    evidence_ids: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        if not payload["metric_name"] and self.name:
            payload["metric_name"] = self.name
        if not payload["metric_value"] and self.value:
            payload["metric_value"] = self.value
        return payload


@dataclass
class TableItem:
    table_id: str
    artifact_id: str = ""
    title: str = ""
    cells: List[List[str]] = field(default_factory=list)
    anchor: Dict[str, object] = field(default_factory=dict)
    linked_metric_ids: List[str] = field(default_factory=list)
    source_path: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class FigureItem:
    figure_id: str
    artifact_id: str = ""
    title: str = ""
    caption: str = ""
    anchor: Dict[str, object] = field(default_factory=dict)
    linked_fact_ids: List[str] = field(default_factory=list)
    linked_metric_ids: List[str] = field(default_factory=list)
    source_path: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class LiteratureSource:
    literature_id: str = ""
    source_type: str = ""
    path_or_url: str = ""
    title: str = ""
    authors: List[str] = field(default_factory=list)
    year: str = ""
    venue: str = ""
    doi: str = ""
    arxiv_id: str = ""
    metadata_status: str = ""
    literature_source_id: str = ""
    source_path: str = ""
    source_kind: str = ""
    note: str = ""

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        if not payload["literature_source_id"] and self.literature_id:
            payload["literature_source_id"] = self.literature_id
        return payload


@dataclass
class ReferenceItem:
    reference_id: str
    canonical_citation: str = ""
    title: str = ""
    authors: List[str] = field(default_factory=list)
    year: str = ""
    venue: str = ""
    doi: str = ""
    openalex_id: str = ""
    crossref_id: str = ""
    semantic_scholar_id: str = ""
    existence_status: str = "unknown"
    metadata_confidence: float = 0.0
    identifier: str = ""
    source_ids: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class ReferenceVersion:
    reference_version_id: str
    reference_id: str
    snapshot_hash: str = ""
    citation_normalizer_version: str = ""
    created_at: str = ""
    metadata_hash: str = ""
    metadata: Dict[str, str] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class CitationMention:
    citation_mention_id: str
    citation_link_id: str = ""
    revision_id: str = ""
    section_id: str = ""
    block_id: str = ""
    char_start: int = 0
    char_end: int = 0
    section_path: str = ""
    paragraph_index: int = 0
    mention_text: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class CitationLink:
    citation_link_id: str
    claim_id: str
    reference_id: str
    support_status: str = "uncertain"
    support_excerpt_ids: List[str] = field(default_factory=list)
    review_notes: str = ""
    citation_mention_id: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class DependencyEdge:
    edge_id: str = ""
    from_type: str = ""
    from_id: str = ""
    to_type: str = ""
    to_id: str = ""
    edge_type: str = ""
    dependency_edge_id: str = ""
    relation: str = ""

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        if not payload["dependency_edge_id"] and self.edge_id:
            payload["dependency_edge_id"] = self.edge_id
        if not payload["relation"] and self.edge_type:
            payload["relation"] = self.edge_type
        return payload


@dataclass
class SnapshotManifest:
    snapshot_hash: str
    project_id: str
    scope_type: str
    scope_id: str
    fact_version_ids: List[str]
    reference_version_ids: List[str]
    evidence_version_ids: List[str]
    section_revision_id: str
    created_at: str

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class SectionState:
    section_id: str
    section_name: str
    section_path: str
    workflow_status: str
    evidence_status: str
    approval_status: str
    goal: str = ""
    fact_ids: List[str] = field(default_factory=list)
    citation_ids: List[str] = field(default_factory=list)
    draft_path: str = ""
    approved_revision_id: str = ""
    stale_reason: str = ""
    last_review_snapshot_id: str = ""
    last_build_id: str = ""
    last_reviewed_at: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class ReviewIssue:
    issue_id: str
    issue_type: str
    severity: str
    message: str
    section_id: str = ""
    related_section_path: str = ""
    related_claim_id: str = ""
    related_fact_ids: List[str] = field(default_factory=list)
    related_reference_ids: List[str] = field(default_factory=list)
    is_blocking: bool = False
    issue_status: str = "open"
    created_at: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class ReviewSnapshot:
    review_snapshot_id: str
    project_id: str
    revision_id: str
    issue_ids: List[str]
    issue_count: int
    blocking_issue_count: int
    warning_issue_count: int
    created_at: str

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class BuildStatus:
    build_id: str
    target_type: str
    target_id: str
    status: str
    blocking_issue_ids: List[str]
    warning_issue_ids: List[str]
    review_snapshot_id: str
    gate_rule_set_version: str
    policy_profile_version: str
    generated_at: str
    policy_bundle_version: str = ""

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        if not payload["policy_bundle_version"]:
            payload["policy_bundle_version"] = self.policy_profile_version
        return payload


@dataclass
class ApprovalRecord:
    approval_id: str
    target_type: str
    target_id: str
    revision_id: str = ""
    approver: str = ""
    decision: str = "pending"
    comment: str = ""
    created_at: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class RevisionRecord:
    revision_id: str
    target_type: str
    target_id: str
    before_path: str
    after_path: str
    diff_path: str = ""
    parent_revision_id: str = ""
    source_run_id: str = ""
    source_kind: str = ""
    project_id: str = ""
    source_docx: str = ""
    output_docx: str = ""
    build_id: str = ""
    approval_id: str = ""
    trace_path: str = ""
    created_at: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class RunLedgerEntry:
    ledger_entry_id: str
    project_id: str
    action_type: str
    input_snapshot_hash: str
    model_provider: str
    model_name: str
    model_params: Dict[str, object] = field(default_factory=dict)
    prompt_template_id: str = ""
    assembled_prompt_hash: str = ""
    retrieved_fact_ids: List[str] = field(default_factory=list)
    retrieved_reference_ids: List[str] = field(default_factory=list)
    build_status_id: str = ""
    produced_revision_id: str = ""
    operator: str = "system"
    decision: str = "generated"
    parser_version: str = ""
    parser_fallback_chain_version: str = ""
    citation_normalizer_version: str = ""
    review_rule_set_version: str = ""
    dependency_rule_version: str = ""
    export_renderer_version: str = ""
    created_at: str = ""

    def to_dict(self) -> Dict[str, object]:
        payload = asdict(self)
        payload["action"] = self.action_type
        payload["provider"] = self.model_provider
        payload["snapshot_hash"] = self.input_snapshot_hash
        return payload


@dataclass
class ExportRecord:
    export_id: str
    project_id: str
    revision_id: str
    target_type: str
    target_id: str
    export_scope: str
    export_format: str
    output_path: str
    created_at: str
    warning_issue_ids: List[str] = field(default_factory=list)
    source_docx: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


@dataclass
class ProjectManifest:
    project_id: str
    name: str
    project_root: str
    workspace_dir: str
    draft_paths: List[str] = field(default_factory=list)
    experiment_paths: List[str] = field(default_factory=list)
    figure_paths: List[str] = field(default_factory=list)
    literature_pack_paths: List[str] = field(default_factory=list)
    style_profile: Dict[str, object] = field(default_factory=dict)
    latest_snapshot_hash: str = ""
    latest_revision_id: str = ""
    created_at: str = ""
    updated_at: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)
