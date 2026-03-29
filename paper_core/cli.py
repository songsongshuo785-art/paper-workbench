# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Dict, Optional

from paper_core.application.service import PaperWorkbenchService


def _load_format_profile(path: str) -> Optional[Dict[str, object]]:
    if not path:
        return None
    profile_path = Path(path)
    try:
        return json.loads(profile_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return json.loads(profile_path.read_text(encoding="utf-8-sig"))


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="paper_core CLI")
    sub = parser.add_subparsers(dest="command", required=True)

    register = sub.add_parser("register-project", help="注册项目")
    register.add_argument("--workspace-root", required=True)
    register.add_argument("--project-root", required=True)
    register.add_argument("--name", default="")

    index = sub.add_parser("build-project-index", help="构建项目事实索引")
    index.add_argument("--workspace-root", required=True)
    index.add_argument("--project-root", required=True)

    list_sections = sub.add_parser("list-sections", help="列出 docx 的章节与 section_id")
    list_sections.add_argument("--workspace-root", required=True)
    list_sections.add_argument("--project-root", required=True)
    list_sections.add_argument("--source-docx", required=True)

    rewrite_section = sub.add_parser("rewrite-section", help="改写单章节")
    rewrite_section.add_argument("--workspace-root", required=True)
    rewrite_section.add_argument("--project-root", required=True)
    rewrite_section.add_argument("--source-docx", required=True)
    rewrite_section.add_argument("--section-id", required=True)
    rewrite_section.add_argument("--env-file", required=True)
    rewrite_section.add_argument("--model", default="gpt-5.4")
    rewrite_section.add_argument("--instruction", default="请在不改变科学内容的前提下提升学术表达、清晰度和严谨性。")
    rewrite_section.add_argument("--rewrite-mode", default="body", choices=["body", "deep", "all"])
    rewrite_section.add_argument("--base-revision-id", default="")
    rewrite_section.add_argument("--max-blocks", type=int, default=0)

    review_section = sub.add_parser("review-section", help="审校单章节 revision")
    review_section.add_argument("--workspace-root", required=True)
    review_section.add_argument("--project-id", required=True)
    review_section.add_argument("--revision-id", required=True)
    review_section.add_argument("--section-id", default="")

    record_approval = sub.add_parser("record-approval", help="记录人工审批结果")
    record_approval.add_argument("--workspace-root", required=True)
    record_approval.add_argument("--project-id", required=True)
    record_approval.add_argument("--revision-id", required=True)
    record_approval.add_argument("--approver", required=True)
    record_approval.add_argument("--decision", required=True, choices=["approved", "rejected"])
    record_approval.add_argument("--comment", default="")

    export_paper = sub.add_parser("export-paper", help="导出项目稿")
    export_paper.add_argument("--workspace-root", required=True)
    export_paper.add_argument("--project-id", required=True)
    export_paper.add_argument("--revision-id", required=True)
    export_paper.add_argument("--output-dir", required=True)
    export_paper.add_argument("--export-scope", default="current_draft", choices=["current_draft", "approved_only", "merged_snapshot"])
    export_paper.add_argument("--format-profile", default="", help="可选，JSON 格式配置文件路径")

    process_docx = sub.add_parser("process-docx", help="按章节闭环批量驱动完整优化 docx（便捷入口）")
    process_docx.add_argument("--workspace-root", required=True)
    process_docx.add_argument("--project-root", required=True)
    process_docx.add_argument("--source-docx", required=True)
    process_docx.add_argument("--env-file", required=True)
    process_docx.add_argument("--output-dir", required=True)
    process_docx.add_argument("--model", default="gpt-5.4")
    process_docx.add_argument("--instruction", default="请在不改变科学内容的前提下提升学术表达、清晰度和严谨性。")
    process_docx.add_argument("--max-paragraphs", type=int, default=0)
    process_docx.add_argument("--rewrite-mode", default="body", choices=["body", "deep", "all"])
    process_docx.add_argument("--format-profile", default="", help="可选，JSON 格式配置文件路径")

    status = sub.add_parser("project-status", help="查看项目状态")
    status.add_argument("--workspace-root", required=True)
    status.add_argument("--project-root", required=True)

    inspect_docx = sub.add_parser("inspect-docx", help="查看 docx 里的交叉引用、书签、嵌入对象等结构")
    inspect_docx.add_argument("--workspace-root", required=True)
    inspect_docx.add_argument("--docx-path", required=True)

    audit_format = sub.add_parser("audit-format", help="按格式配置检查导出 docx 是否达标")
    audit_format.add_argument("--workspace-root", required=True)
    audit_format.add_argument("--project-id", required=True)
    audit_format.add_argument("--revision-id", required=True)
    audit_format.add_argument("--docx-path", required=True)
    audit_format.add_argument("--format-profile", required=True, help="JSON 格式配置文件路径")

    inspect_literature = sub.add_parser("inspect-literature", help="读取项目 references/literature 目录中的文献元数据与摘要")
    inspect_literature.add_argument("--workspace-root", required=True)
    inspect_literature.add_argument("--project-root", required=True)

    plan_support = sub.add_parser("plan-support-edits", help="扫描 docx 中的 [[CITE:...]] 标记，规划参考文献与引用落地动作")
    plan_support.add_argument("--workspace-root", required=True)
    plan_support.add_argument("--project-root", required=True)
    plan_support.add_argument("--docx-path", required=True)

    apply_support = sub.add_parser("apply-support-edits", help="用现有 Word MCP 能力把 [[CITE:...]] 标记落地为真实文献条目与引用字段")
    apply_support.add_argument("--workspace-root", required=True)
    apply_support.add_argument("--project-root", required=True)
    apply_support.add_argument("--docx-path", required=True)
    apply_support.add_argument("--output-path", default="")
    apply_support.add_argument("--output-dir", default="")
    apply_support.add_argument("--overwrite", action="store_true")
    apply_support.add_argument("--base-name", default="论文草稿")
    apply_support.add_argument("--format-profile", default="", help="可选。给新插入参考文献条目套用的格式配置")

    review_formulas = sub.add_parser("review-formulas", help="检查公式编号、引用命中、Word 公式与 MathType 对象情况")
    review_formulas.add_argument("--workspace-root", required=True)
    review_formulas.add_argument("--docx-path", required=True)

    issues = sub.add_parser("list-issues", help="查看 review issues")
    issues.add_argument("--workspace-root", required=True)
    issues.add_argument("--project-id", required=True)
    issues.add_argument("--revision-id", required=True)

    section_state = sub.add_parser("section-state", help="查看章节状态")
    section_state.add_argument("--workspace-root", required=True)
    section_state.add_argument("--project-id", required=True)

    evidence = sub.add_parser("inspect-evidence", help="查看证据与事实摘要")
    evidence.add_argument("--workspace-root", required=True)
    evidence.add_argument("--project-id", required=True)

    revision_detail = sub.add_parser("revision-detail", help="查看版本详情")
    revision_detail.add_argument("--workspace-root", required=True)
    revision_detail.add_argument("--project-id", required=True)
    revision_detail.add_argument("--revision-id", required=True)

    rollback = sub.add_parser("rollback-revision", help="回退并导出指定 revision")
    rollback.add_argument("--workspace-root", required=True)
    rollback.add_argument("--project-id", required=True)
    rollback.add_argument("--revision-id", required=True)
    rollback.add_argument("--output-dir", required=True)
    rollback.add_argument("--format-profile", default="", help="可选，JSON 格式配置文件路径")
    return parser


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")

    args = build_parser().parse_args()
    service = PaperWorkbenchService(workspace_root=args.workspace_root)
    format_profile = _load_format_profile(getattr(args, "format_profile", ""))

    if args.command == "register-project":
        result = service.register_project(project_root=args.project_root, name=args.name or None).to_dict()
    elif args.command == "build-project-index":
        manifest = service.register_project(project_root=args.project_root)
        result = service.build_project_index(project_id=manifest.project_id, project_root=args.project_root).to_dict()
    elif args.command == "list-sections":
        result = service.list_sections(project_root=args.project_root, source_docx=args.source_docx)
    elif args.command == "rewrite-section":
        result = service.rewrite_section(
            project_root=args.project_root,
            source_docx=args.source_docx,
            section_id=args.section_id,
            env_file=args.env_file,
            model=args.model,
            instruction=args.instruction,
            rewrite_mode=args.rewrite_mode,
            base_revision_id=args.base_revision_id,
            max_blocks=args.max_blocks,
        )
    elif args.command == "review-section":
        result = service.review_section(project_id=args.project_id, revision_id=args.revision_id, section_id=args.section_id)
    elif args.command == "record-approval":
        result = service.record_approval(
            project_id=args.project_id,
            revision_id=args.revision_id,
            approver=args.approver,
            decision=args.decision,
            comment=args.comment,
        )
    elif args.command == "export-paper":
        result = service.export_paper(
            project_id=args.project_id,
            revision_id=args.revision_id,
            output_dir=args.output_dir,
            export_scope=args.export_scope,
            format_profile=format_profile,
        )
    elif args.command == "process-docx":
        result = service.process_docx(
            project_root=args.project_root,
            source_docx=args.source_docx,
            output_dir=args.output_dir,
            env_file=args.env_file,
            model=args.model,
            instruction=args.instruction,
            max_paragraphs=args.max_paragraphs,
            rewrite_mode=args.rewrite_mode,
            format_profile=format_profile,
        )
    elif args.command == "project-status":
        manifest = service.register_project(project_root=args.project_root)
        result = service.get_project_status(manifest.project_id)
    elif args.command == "inspect-docx":
        result = service.inspect_docx_artifacts(docx_path=args.docx_path)
    elif args.command == "audit-format":
        result = service.audit_export_format(
            project_id=args.project_id,
            revision_id=args.revision_id,
            docx_path=args.docx_path,
            format_profile=_load_format_profile(args.format_profile) or {},
        )
    elif args.command == "inspect-literature":
        result = service.inspect_literature(project_root=args.project_root)
    elif args.command == "plan-support-edits":
        result = service.plan_docx_support_actions(project_root=args.project_root, docx_path=args.docx_path)
    elif args.command == "apply-support-edits":
        result = service.apply_docx_support_actions(
            project_root=args.project_root,
            docx_path=args.docx_path,
            output_path=args.output_path,
            output_dir=args.output_dir,
            overwrite=args.overwrite,
            base_name=args.base_name,
            format_profile_path=args.format_profile,
        )
    elif args.command == "review-formulas":
        result = service.review_formula_usage(docx_path=args.docx_path)
    elif args.command == "section-state":
        result = service.get_section_state(project_id=args.project_id)
    elif args.command == "inspect-evidence":
        result = service.inspect_evidence(project_id=args.project_id)
    elif args.command == "revision-detail":
        result = service.get_revision_detail(project_id=args.project_id, revision_id=args.revision_id)
    elif args.command == "rollback-revision":
        result = service.rollback_revision(
            project_id=args.project_id,
            revision_id=args.revision_id,
            output_dir=args.output_dir,
            format_profile=format_profile,
        )
    else:
        result = service.list_review_issues(project_id=args.project_id, revision_id=args.revision_id)

    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
