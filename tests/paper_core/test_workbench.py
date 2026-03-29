# -*- coding: utf-8 -*-
from __future__ import annotations

import re
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document


PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from paper_core.application.service import PaperWorkbenchService
from paper_mcp_server.service import PaperWorkbenchMCPService


class FakeLLMClient:
    def generate(self, system_prompt: str, user_prompt: str, temperature: float = 0.2) -> str:
        match = re.search(
            r"Original paragraph:\n(?P<text>.*)\n\nReturn only the revised paragraph\.",
            user_prompt,
            flags=re.DOTALL,
        )
        original = match.group("text").strip() if match else user_prompt.strip()
        return f"{original}（已优化）"


class PaperWorkbenchTestCase(unittest.TestCase):
    def _write_file(self, path: Path, content: str) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content, encoding="utf-8")

    def _create_project_root(self, root: Path) -> None:
        self._write_file(root / "asaprl" / "env_config.py", "def calc_state_vector_obs_dim():\n    return 105\n")
        self._write_file(
            root / "asaprl" / "envs" / "state_vector_obs.py",
            "traj_memory_k * self.traj_memory_tokens_per_skill * self.traj_memory_token_dim\n",
        )
        self._write_file(root / "src" / "training" / "highway" / "skill_statevector.py", "action_shape = 3\n")
        self._write_file(
            root / "asaprl" / "policy" / "traj_attn_qac.py",
            "# Trajectory-Conditioned Cross-Attn 版 QAC\ntime_gamma: float = 0.3\ngeo_sigma: float = 8.0\n",
        )
        self._write_file(root / "asaprl" / "envs" / "skill_env.py", "features = np.array([1, 2, 3])\n")
        config_text = """main_config = {
    "env": {
        "collector_env_num": 2,
        "evaluator_env_num": 1,
        "metadrive": {
            "traj_memory": {
                "k": 2,
                "tokens_per_skill": 3,
                "token_dim": 8,
                "normalize": True,
            }
        }
    },
    "policy": {
        "learn": {
            "update_per_collect": 4
        },
        "collect": {
            "n_sample": 32
        },
        "other": {
            "replay_buffer": {
                "replay_buffer_size": 20000
            }
        },
        "model": {
            "traj_attn": {
                "attn_embed_dim": 96,
                "attn_num_heads": 3,
                "risk_dim": 96
            }
        }
    }
}
"""
        self._write_file(root / "log" / "AASAP-sac-dense217-attnE96H3-M1K2-norm-final" / "formatted_total_config.py", config_text)
        self._write_file(root / "log" / "AASAP-sac-dense217" / "formatted_total_config.py", config_text)

    def _create_source_docx(self, path: Path) -> None:
        doc = Document()
        doc.add_paragraph("轨迹条件注意力机制论文草稿")
        doc.add_paragraph("摘要", style="Heading 1")
        doc.add_paragraph("这是需要润色的第一段，内容描述模型设计与实验目标。")
        doc.add_paragraph("(1)")
        doc.add_paragraph(
            "统一超参数设置为：4 个并行采样环境，批量大小与风险编码维度在实验中保持固定。"
        )
        doc.add_paragraph("参考文献", style="Heading 1")
        doc.add_paragraph("[1] 示例参考文献。")
        path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(path))

    def test_process_docx_and_mcp_views(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            project_root = root / "asaprl-in"
            workspace_root = root / "workspace"
            output_dir = root / "docs"
            source_docx = project_root / "docs" / "sample.docx"

            self._create_project_root(project_root)
            self._create_source_docx(source_docx)

            service = PaperWorkbenchService(workspace_root=str(workspace_root), llm_client=FakeLLMClient())
            result = service.process_docx(
                project_root=str(project_root),
                source_docx=str(source_docx),
                output_dir=str(output_dir),
                env_file=None,
            )

            output_docx = Path(result["output_docx"])
            self.assertTrue(output_docx.exists())
            self.assertEqual(result["build_status"]["status"], "warning")
            self.assertGreaterEqual(result["changed_count"], 2)
            self.assertEqual(len(result["issues"]), 1)
            self.assertEqual(result["issues"][0]["issue_type"], "approval_pending")
            self.assertIn("approval_pending_warning", result["project_gate"]["reason_codes"])

            output_doc = Document(str(output_docx))
            self.assertEqual(len(output_doc.paragraphs), 7)
            self.assertEqual(output_doc.paragraphs[3].text, "(1)")
            self.assertTrue(output_doc.paragraphs[2].text.endswith("（已优化）"))
            self.assertIn("2 个并行采样环境", output_doc.paragraphs[4].text)

            project_id = result["project_id"]
            status = service.get_project_status(project_id)
            self.assertEqual(status["latest_build_status"], "warning")
            self.assertFalse(status["ready_to_export"])
            self.assertIn("approval_pending_warning", status["project_gate"]["reason_codes"])
            self.assertEqual(status["project_gate"]["approval_pending_section_count"], 1)
            self.assertEqual(status["project_gate"]["quality_warning_section_count"], 0)
            self.assertEqual(status["project_gate"]["quality_blocking_section_count"], 0)

            section_states = service.get_section_state(project_id)
            self.assertTrue(section_states)
            self.assertTrue(all(not section["ready_to_export"] for section in section_states))
            self.assertTrue(all(section["approval_status"] == "pending" for section in section_states))

            evidence = service.inspect_evidence(project_id)
            self.assertTrue(evidence["snapshot"]["snapshot_hash"])
            self.assertGreater(len(evidence["facts"]["fact_items"]), 0)

            revision_detail = service.get_revision_detail(project_id, result["revision_id"])
            self.assertEqual(revision_detail["build"]["status"], "pass")
            self.assertEqual(revision_detail["approval"]["decision"], "pending")
            self.assertEqual(len(revision_detail["trace"]), 4)
            self.assertEqual(revision_detail["ledger"]["action_type"], "rewrite_section")

            self.assertEqual(service.sqlite.get_snapshot(result["snapshot_hash"])["snapshot_hash"], result["snapshot_hash"])
            self.assertEqual(service.sqlite.get_build(revision_detail["build"]["build_id"])["build_id"], revision_detail["build"]["build_id"])
            self.assertEqual(service.sqlite.get_approval(revision_detail["approval"]["approval_id"])["approval_id"], revision_detail["approval"]["approval_id"])
            self.assertEqual(service.sqlite.get_ledger(revision_detail["ledger"]["ledger_entry_id"])["ledger_entry_id"], revision_detail["ledger"]["ledger_entry_id"])

            rollback = service.rollback_revision(project_id, result["revision_id"], str(root / "rollback"))
            self.assertTrue(Path(rollback["rollback_docx"]).exists())

            mcp_service = PaperWorkbenchMCPService(workspace_root=str(workspace_root))
            mcp_status = mcp_service.get_project_status(project_id)
            self.assertFalse(mcp_status["readyToExport"])
            self.assertEqual(mcp_status["latestGateStatus"], "warning")
            self.assertIn("approval_pending_warning", mcp_status["gateReasonCodes"])
            self.assertEqual(mcp_status["approvalPendingSectionCount"], 1)
            self.assertEqual(mcp_status["qualityWarningSectionCount"], 0)

            mcp_sections = mcp_service.get_section_state(project_id)
            self.assertTrue(all(not section["readyToExport"] for section in mcp_sections))

            mcp_evidence = mcp_service.inspect_evidence(project_id)
            self.assertGreater(mcp_evidence["factCount"], 0)
            self.assertGreater(mcp_evidence["evidenceCount"], 0)

            mcp_detail = mcp_service.get_revision_detail(project_id, result["revision_id"])
            self.assertGreaterEqual(mcp_detail["changedBlockCount"], 2)
            self.assertEqual(mcp_detail["buildStatus"], "pass")
            self.assertEqual(mcp_detail["ledgerActionType"], "rewrite_section")

            approval = service.record_approval(project_id, result["revision_id"], approver="tester", decision="approved")
            self.assertEqual(approval["approval"]["decision"], "approved")

            formal_export = service.export_paper(
                project_id=project_id,
                revision_id=result["revision_id"],
                output_dir=str(root / "formal_docs"),
                export_scope="approved_only",
            )
            self.assertEqual(formal_export["build_status"]["status"], "pass")

            mcp_export = mcp_service.export_paper(
                project_id=project_id,
                revision_id=result["revision_id"],
                output_dir=str(root / "formal_docs_mcp"),
                export_scope="approved_only",
            )
            self.assertEqual(mcp_export["gateStatus"], "pass")
            self.assertEqual(mcp_export["gateReasonCodes"], [])

            approved_status = service.get_project_status(project_id)
            self.assertEqual(approved_status["latest_build_status"], "pass")
            self.assertTrue(approved_status["ready_to_export"])
            self.assertEqual(approved_status["project_gate"]["reason_codes"], [])

            approved_sections = service.get_section_state(project_id)
            self.assertTrue(all(section["ready_to_export"] for section in approved_sections))

            reloaded_service = PaperWorkbenchService(workspace_root=str(workspace_root))
            reloaded_status = reloaded_service.get_project_status(project_id)
            self.assertEqual(reloaded_status["latest_build_status"], "pass")
            self.assertTrue(reloaded_status["ready_to_export"])


if __name__ == "__main__":
    unittest.main()
