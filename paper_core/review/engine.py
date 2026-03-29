# -*- coding: utf-8 -*-
from __future__ import annotations

from datetime import datetime
from typing import Dict, Iterable, List, Tuple

from paper_core.canonical.models import CanonicalBlock
from paper_core.domain.models import BuildStatus, ReviewIssue, SectionState


MOJIBAKE_HINTS = ("Ã", "æ", "ç", "ï", "ð", "�")


def _issue_id(prefix: str, index: int) -> str:
    return f"{prefix}_{index:03d}"


def _count_kind(blocks: Iterable[CanonicalBlock], block_type: str) -> int:
    return sum(1 for block in blocks if block.block_type == block_type)


def _detect_mojibake(text: str) -> bool:
    return any(hint in text for hint in MOJIBAKE_HINTS)


def review_section_revision(
    original_blocks: List[CanonicalBlock],
    revised_blocks: List[CanonicalBlock],
    trace_records: List[Dict[str, object]],
    target_id: str,
    section_id: str,
    section_path: str,
    review_snapshot_id: str,
    policy_profile_version: str,
    gate_rule_set_version: str = "paper_core-gate-0.2",
) -> Tuple[List[ReviewIssue], BuildStatus]:
    issues: List[ReviewIssue] = []

    if len(original_blocks) != len(revised_blocks):
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("issue", len(issues) + 1),
                issue_type="structure",
                severity="high",
                message="章节 block 数量发生变化，结构可能被破坏。",
                section_id=section_id,
                related_section_path=section_path,
                is_blocking=True,
            )
        )

    if _count_kind(original_blocks, "heading") != _count_kind(revised_blocks, "heading"):
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("issue", len(issues) + 1),
                issue_type="heading_integrity",
                severity="high",
                message="章节标题数量发生变化，层级结构可能受损。",
                section_id=section_id,
                related_section_path=section_path,
                is_blocking=True,
            )
        )

    if _count_kind(original_blocks, "formula_placeholder") != _count_kind(revised_blocks, "formula_placeholder"):
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("issue", len(issues) + 1),
                issue_type="formula_integrity",
                severity="high",
                message="公式占位数量发生变化，可能影响公式与交叉引用。",
                section_id=section_id,
                related_section_path=section_path,
                is_blocking=True,
            )
        )

    fallback_records = [record for record in trace_records if record.get("status") == "fallback"]
    if fallback_records:
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("issue", len(issues) + 1),
                issue_type="llm_fallback",
                severity="medium",
                message=f"共有 {len(fallback_records)} 个 block 请求失败后回退为原文。",
                section_id=section_id,
                related_section_path=section_path,
                is_blocking=False,
            )
        )

    mojibake_records = [record for record in trace_records if _detect_mojibake(str(record.get("revised", "")))]
    if mojibake_records:
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("issue", len(issues) + 1),
                issue_type="encoding_corruption",
                severity="high",
                message=f"检测到 {len(mojibake_records)} 个 block 出现编码异常或乱码。",
                section_id=section_id,
                related_section_path=section_path,
                is_blocking=True,
            )
        )

    old_wrong_text = "统一超参数设置为：4 个并行采样环境"
    old_wrong_records = [record for record in trace_records if old_wrong_text in str(record.get("revised", ""))]
    if old_wrong_records:
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("issue", len(issues) + 1),
                issue_type="fact_mismatch",
                severity="high",
                message="章节中仍保留与仓库验证配置不一致的训练超参数描述。",
                section_id=section_id,
                related_section_path=section_path,
                is_blocking=True,
            )
        )

    blocking = [issue.issue_id for issue in issues if issue.is_blocking and issue.issue_status == "open"]
    warnings = [issue.issue_id for issue in issues if (not issue.is_blocking) and issue.issue_status == "open"]
    build_status = BuildStatus(
        build_id=f"build_{datetime.now().strftime('%Y%m%d_%H%M%S')}",
        target_type="section",
        target_id=target_id,
        status="fail" if blocking else ("warning" if warnings else "pass"),
        blocking_issue_ids=blocking,
        warning_issue_ids=warnings,
        review_snapshot_id=review_snapshot_id,
        gate_rule_set_version=gate_rule_set_version,
        policy_profile_version=policy_profile_version,
        policy_bundle_version=f"{policy_profile_version}-bundle",
        generated_at=datetime.now().isoformat(timespec="seconds"),
    )
    return issues, build_status


def aggregate_project_build(
    project_id: str,
    section_states: List[SectionState],
    section_builds: List[BuildStatus],
    export_scope: str,
    review_snapshot_id: str,
    gate_rule_set_version: str = "paper_core-gate-0.2",
    policy_profile_version: str = "ProjectPolicy",
) -> Tuple[List[ReviewIssue], BuildStatus]:
    issues: List[ReviewIssue] = []

    blocked_sections = [state for state in section_states if state.evidence_status == "blocked"]
    if blocked_sections:
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("project_issue", len(issues) + 1),
                issue_type="blocked_section",
                severity="high",
                message=f"共有 {len(blocked_sections)} 个章节处于 blocked 状态，不能视为正式可导出项目稿。",
                is_blocking=True,
            )
        )

    stale_sections = [state for state in section_states if state.evidence_status == "stale"]
    if stale_sections:
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("project_issue", len(issues) + 1),
                issue_type="stale_section",
                severity="high",
                message=f"共有 {len(stale_sections)} 个章节处于 stale 状态。",
                is_blocking=True,
            )
        )

    pending_sections = [state for state in section_states if state.approval_status != "approved"]
    if export_scope == "approved_only" and pending_sections:
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("project_issue", len(issues) + 1),
                issue_type="approval_pending",
                severity="high",
                message=f"正式导出要求全部章节完成审批，当前仍有 {len(pending_sections)} 个章节未批准。",
                is_blocking=True,
            )
        )
    elif export_scope != "approved_only" and pending_sections:
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("project_issue", len(issues) + 1),
                issue_type="approval_pending",
                severity="medium",
                message=f"当前导出为草稿导出，仍有 {len(pending_sections)} 个章节未完成人工批准。",
                is_blocking=False,
            )
        )

    warning_builds = [build for build in section_builds if build.status == "warning"]
    if warning_builds:
        issues.append(
            ReviewIssue(
                issue_id=_issue_id("project_issue", len(issues) + 1),
                issue_type="section_warning",
                severity="medium",
                message=f"共有 {len(warning_builds)} 个章节存在 warning 级别问题。",
                is_blocking=False,
            )
        )

    blocking = [issue.issue_id for issue in issues if issue.is_blocking]
    warnings = [issue.issue_id for issue in issues if not issue.is_blocking]
    build_status = BuildStatus(
        build_id=f"project_build_{datetime.now().strftime('%Y%m%d_%H%M%S')}",
        target_type="project",
        target_id=project_id,
        status="fail" if blocking else ("warning" if warnings else "pass"),
        blocking_issue_ids=blocking,
        warning_issue_ids=warnings,
        review_snapshot_id=review_snapshot_id,
        gate_rule_set_version=gate_rule_set_version,
        policy_profile_version=policy_profile_version,
        policy_bundle_version=f"{policy_profile_version}-bundle",
        generated_at=datetime.now().isoformat(timespec="seconds"),
    )
    return issues, build_status
