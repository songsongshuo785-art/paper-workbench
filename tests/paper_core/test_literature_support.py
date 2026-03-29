# -*- coding: utf-8 -*-
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document


PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from paper_core.analysis.literature_support import collect_literature_entries, extract_citation_markers, select_relevant_literature
from paper_core.application.service import PaperWorkbenchService


class LiteratureSupportTestCase(unittest.TestCase):
    def _write_file(self, path: Path, content: str) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content, encoding="utf-8")

    def test_collect_literature_entries_and_relevance(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            self._write_file(
                root / "references" / "library.bib",
                """@article{traj_attn_2024,
  title={Trajectory Conditioned Cross Attention for Risk-Aware Driving},
  author={Alice Smith and Bob Lee},
  journal={Journal of Safe RL},
  year={2024},
  doi={10.1234/traj-attn.2024},
  abstract={This paper studies trajectory-conditioned cross attention for autonomous driving risk estimation.}
}
""",
            )
            self._write_file(
                root / "literature" / "baseline.ris",
                """TY  - JOUR
TI  - Baseline direct control for dense traffic
AU  - Carol Tan
PY  - 2023
JO  - Robotics Letters
DO  - 10.9999/direct-control.2023
AB  - A direct control baseline for dense traffic driving.
ER  -
""",
            )

            entries = collect_literature_entries(str(root))
            self.assertEqual(len(entries), 2)
            self.assertTrue(any(entry.doi == "10.1234/traj-attn.2024" for entry in entries))
            self.assertTrue(any(entry.source_type == "ris" for entry in entries))

            selected = select_relevant_literature(entries, "trajectory conditioned cross attention risk embedding")
            self.assertTrue(selected)
            self.assertIn("Trajectory Conditioned Cross Attention", selected[0].title)
            self.assertEqual(extract_citation_markers("Supported by [[CITE:lit_x]] and [[CITE:lit_y]]."), ["lit_x", "lit_y"])

    def test_plan_and_apply_support_edits(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            project_root = root / "project"
            workspace_root = root / "workspace"
            self._write_file(
                project_root / "references" / "library.bib",
                """@article{traj_attn_2024,
  title={Trajectory Conditioned Cross Attention for Risk-Aware Driving},
  author={Alice Smith and Bob Lee},
  journal={Journal of Safe RL},
  year={2024},
  doi={10.1234/traj-attn.2024},
  abstract={This paper studies trajectory-conditioned cross attention for autonomous driving risk estimation.}
}
""",
            )
            entry = collect_literature_entries(str(project_root))[0]

            source_docx = root / "draft.docx"
            doc = Document()
            doc.add_paragraph("论文标题")
            doc.add_paragraph(f"该方法在风险估计上得到进一步支持 [[CITE:{entry.literature_id}]]。")
            doc.add_paragraph("参考文献", style="Heading 1")
            doc.save(str(source_docx))

            service = PaperWorkbenchService(workspace_root=str(workspace_root))
            plan = service.plan_docx_support_actions(project_root=str(project_root), docx_path=str(source_docx))
            operations = [item["operation"] for item in plan["actions"]]
            self.assertIn("word_insert_reference_entry", operations)
            self.assertIn("word_replace_reference_token_with_citation", operations)
            self.assertEqual(plan["unresolved_markers"], [])

            applied = service.apply_docx_support_actions(
                project_root=str(project_root),
                docx_path=str(source_docx),
                output_dir=str(root / "out"),
            )
            self.assertTrue(Path(applied["output_docx"]).exists())
            self.assertEqual(applied["broken_ref_field_count_after"], 0)
            self.assertEqual(applied["reference_count_after"], 1)

            exported = Document(str(applied["output_docx"]))
            self.assertIn("[1]", exported.paragraphs[1].text)
            self.assertNotIn("[[CITE:", exported.paragraphs[1].text)
            self.assertTrue(exported.paragraphs[3].text.startswith("[1]\tAlice Smith"))


if __name__ == "__main__":
    unittest.main()
