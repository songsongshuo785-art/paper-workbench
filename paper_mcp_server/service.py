# -*- coding: utf-8 -*-
from __future__ import annotations

from typing import Dict, List, Optional

from paper_core.application.service import PaperWorkbenchService


class PaperWorkbenchMCPService:
    """向 MCP 或其他外部调用方暴露稳定业务 DTO。"""

    def __init__(self, workspace_root: str) -> None:
        self.service = PaperWorkbenchService(workspace_root=workspace_root)

    def register_project(self, project_root: str, name: Optional[str] = None) -> Dict[str, object]:
        manifest = self.service.register_project(project_root=project_root, name=name)
        return {
            "projectId": manifest.project_id,
            "name": manifest.name,
            "projectRoot": manifest.project_root,
            "workspaceDir": manifest.workspace_dir,
            "latestSnapshotHash": manifest.latest_snapshot_hash,
            "latestRevisionId": manifest.latest_revision_id,
        }

    def build_project_index(self, project_root: str) -> Dict[str, object]:
        manifest = self.service.register_project(project_root=project_root)
        snapshot = self.service.build_project_index(project_id=manifest.project_id, project_root=project_root)
        return {
            "projectId": manifest.project_id,
            "snapshotHash": snapshot.snapshot_hash,
            "factVersionCount": len(snapshot.fact_version_ids),
            "evidenceVersionCount": len(snapshot.evidence_version_ids),
            "createdAt": snapshot.created_at,
        }

    def list_sections(self, project_root: str, source_docx: str) -> List[Dict[str, object]]:
        sections = self.service.list_sections(project_root=project_root, source_docx=source_docx)
        return [
            {
                "sectionId": section["section_id"],
                "parentSectionId": section["parent_section_id"],
                "sectionTitle": section["section_title"],
                "sectionPath": section["section_path"],
                "orderIndex": section["order_index"],
                "level": section["level"],
                "blockCount": section["block_count"],
            }
            for section in sections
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
        result = self.service.rewrite_section(
            project_root=project_root,
            source_docx=source_docx,
            section_id=section_id,
            env_file=env_file,
            model=model,
            instruction=instruction,
            rewrite_mode=rewrite_mode,
            base_revision_id=base_revision_id,
            max_blocks=max_blocks,
        )
        return {
            "projectId": result["project_id"],
            "snapshotHash": result["snapshot_hash"],
            "revisionId": result["revision_id"],
            "parentRevisionId": result["parent_revision_id"],
            "sectionId": result["section_id"],
            "sectionTitle": result["section_title"],
            "sectionPath": result["section_path"],
            "processedBlockCount": result["processed_count"],
            "changedBlockCount": result["changed_count"],
            "tracePath": result["trace_path"],
        }

    def review_section(self, project_id: str, revision_id: str, section_id: str = "") -> Dict[str, object]:
        result = self.service.review_section(project_id=project_id, revision_id=revision_id, section_id=section_id)
        build_status = result["build_status"]
        return {
            "projectId": result["project_id"],
            "revisionId": result["revision_id"],
            "sectionId": result["section_id"],
            "gateStatus": build_status["status"],
            "blockingIssueCount": len(build_status["blocking_issue_ids"]),
            "warningIssueCount": len(build_status["warning_issue_ids"]),
            "sectionState": result["section_state"],
            "issues": result["issues"],
        }

    def export_paper(
        self,
        project_id: str,
        revision_id: str,
        output_dir: str,
        export_scope: str = "current_draft",
    ) -> Dict[str, object]:
        result = self.service.export_paper(
            project_id=project_id,
            revision_id=revision_id,
            output_dir=output_dir,
            export_scope=export_scope,
        )
        build_status = result["build_status"]
        project_gate = result.get("project_gate", {})
        return {
            "projectId": result["project_id"],
            "revisionId": result["revision_id"],
            "outputDocx": result["output_docx"],
            "exportScope": result["export_scope"],
            "gateStatus": build_status["status"],
            "blockingIssueCount": len(build_status["blocking_issue_ids"]),
            "warningIssueCount": len(build_status["warning_issue_ids"]),
            "gateReasonCodes": project_gate.get("reason_codes", []),
            "gateExplanation": project_gate.get("status_explanation", ""),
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
    ) -> Dict[str, object]:
        result = self.service.process_docx(
            project_root=project_root,
            source_docx=source_docx,
            output_dir=output_dir,
            env_file=env_file,
            model=model,
            instruction=instruction,
            max_paragraphs=max_paragraphs,
            rewrite_mode=rewrite_mode,
        )
        build_status = result["build_status"]
        project_gate = result.get("project_gate", {})
        return {
            "projectId": result["project_id"],
            "snapshotHash": result["snapshot_hash"],
            "revisionId": result["revision_id"],
            "outputDocx": result["output_docx"],
            "processedBlockCount": result["processed_count"],
            "changedBlockCount": result["changed_count"],
            "gateStatus": build_status["status"],
            "blockingIssueCount": len(build_status["blocking_issue_ids"]),
            "warningIssueCount": len(build_status["warning_issue_ids"]),
            "sectionCount": result["section_count"],
            "exportScope": result["export_scope"],
            "gateReasonCodes": project_gate.get("reason_codes", []),
            "gateExplanation": project_gate.get("status_explanation", ""),
        }

    def get_project_status(self, project_id: str) -> Dict[str, object]:
        status = self.service.get_project_status(project_id=project_id)
        project = status.get("project", {})
        project_gate = status.get("project_gate", {})
        return {
            "projectId": project.get("project_id", ""),
            "name": project.get("name", ""),
            "projectRoot": project.get("project_root", ""),
            "latestSnapshotHash": status.get("latest_snapshot_hash", ""),
            "latestRevisionId": status.get("latest_revision_id", ""),
            "latestGateStatus": status.get("latest_build_status", ""),
            "revisionCount": status.get("revision_count", 0),
            "readyToExport": status.get("ready_to_export", False),
            "gateReasonCodes": project_gate.get("reason_codes", []),
            "gateExplanation": project_gate.get("status_explanation", ""),
            "sectionGatePassCount": project_gate.get("section_gate_pass_count", 0),
            "sectionGateWarningCount": project_gate.get("section_gate_warning_count", 0),
            "sectionGateFailCount": project_gate.get("section_gate_fail_count", 0),
            "approvalPendingSectionCount": project_gate.get("approval_pending_section_count", 0),
            "qualityWarningSectionCount": project_gate.get("quality_warning_section_count", 0),
            "qualityBlockingSectionCount": project_gate.get("quality_blocking_section_count", 0),
        }

    def get_section_state(self, project_id: str) -> List[Dict[str, object]]:
        sections = self.service.get_section_state(project_id=project_id)
        return [
            {
                "sectionId": section.get("section_id", ""),
                "sectionName": section.get("section_name", ""),
                "sectionPath": section.get("section_path", ""),
                "workflowStatus": section.get("workflow_status", ""),
                "evidenceStatus": section.get("evidence_status", ""),
                "approvalStatus": section.get("approval_status", ""),
                "lastReviewSnapshotId": section.get("last_review_snapshot_id", ""),
                "lastBuildId": section.get("last_build_id", ""),
                "lastReviewedAt": section.get("last_reviewed_at", ""),
                "readyToExport": section.get("ready_to_export", False),
            }
            for section in sections
        ]

    def list_review_issues(self, project_id: str, revision_id: str) -> List[Dict[str, object]]:
        issues = self.service.list_review_issues(project_id=project_id, revision_id=revision_id)
        return [
            {
                "issueId": issue.get("issue_id", ""),
                "type": issue.get("issue_type", ""),
                "severity": issue.get("severity", ""),
                "message": issue.get("message", ""),
                "sectionId": issue.get("section_id", ""),
                "sectionPath": issue.get("related_section_path", ""),
                "blocking": issue.get("is_blocking", False),
                "status": issue.get("issue_status", ""),
            }
            for issue in issues
        ]

    def inspect_evidence(self, project_id: str) -> Dict[str, object]:
        payload = self.service.inspect_evidence(project_id=project_id)
        snapshot = payload.get("snapshot", {})
        facts = payload.get("facts", {})
        evidence_items = {
            item["evidence_id"]: item
            for item in facts.get("evidence_items", [])
            if item.get("evidence_id")
        }
        fact_views = []
        for fact in facts.get("fact_items", []):
            anchors = []
            for evidence_id in fact.get("evidence_ids", []):
                evidence = evidence_items.get(evidence_id, {})
                anchor = evidence.get("anchor", {})
                if anchor:
                    anchors.append(
                        {
                            "sourcePath": anchor.get("source_path", ""),
                            "sourceKind": anchor.get("source_kind", ""),
                            "lineStart": anchor.get("line_start", 0),
                            "lineEnd": anchor.get("line_end", 0),
                            "note": anchor.get("note", ""),
                        }
                    )
            fact_views.append(
                {
                    "factId": fact.get("fact_id", ""),
                    "subject": fact.get("subject", ""),
                    "predicate": fact.get("predicate", ""),
                    "value": fact.get("object_value", ""),
                    "valueType": fact.get("object_type", ""),
                    "unit": fact.get("unit", ""),
                    "anchors": anchors,
                }
            )
        return {
            "snapshotHash": snapshot.get("snapshot_hash", ""),
            "projectId": snapshot.get("project_id", ""),
            "factCount": len(facts.get("fact_items", [])),
            "evidenceCount": len(facts.get("evidence_items", [])),
            "facts": fact_views,
        }

    def get_revision_detail(self, project_id: str, revision_id: str) -> Dict[str, object]:
        detail = self.service.get_revision_detail(project_id=project_id, revision_id=revision_id)
        revision = detail.get("revision", {})
        build = detail.get("build", {})
        approval = detail.get("approval", {})
        ledger = detail.get("ledger", {})
        trace = detail.get("trace", [])
        return {
            "revisionId": revision.get("revision_id", ""),
            "targetType": revision.get("target_type", ""),
            "targetId": revision.get("target_id", ""),
            "sourceKind": revision.get("source_kind", ""),
            "sourceDocx": revision.get("source_docx", ""),
            "buildStatus": build.get("status", ""),
            "approvalDecision": approval.get("decision", ""),
            "ledgerEntryId": ledger.get("ledger_entry_id", ""),
            "ledgerActionType": ledger.get("action_type", ""),
            "inputSnapshotHash": ledger.get("input_snapshot_hash", ""),
            "traceRecordCount": len(trace),
            "changedBlockCount": len([record for record in trace if record.get("original") != record.get("revised")]),
        }

    def rollback_revision(self, project_id: str, revision_id: str, output_dir: str) -> Dict[str, object]:
        result = self.service.rollback_revision(project_id=project_id, revision_id=revision_id, output_dir=output_dir)
        return {
            "revisionId": result["revision_id"],
            "rollbackDocx": result["rollback_docx"],
        }
