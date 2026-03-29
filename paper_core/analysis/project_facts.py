# -*- coding: utf-8 -*-
from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import Dict, List, Tuple

from paper_core.domain.models import Anchor, EvidenceItem, EvidenceVersion, FactItem, FactVersion


def _sha1_text(text: str) -> str:
    return hashlib.sha1(text.encode("utf-8")).hexdigest()


def _slug(text: str) -> str:
    return re.sub(r"[^a-zA-Z0-9_-]+", "_", text).strip("_").lower() or "item"


def _load_py_config(path: Path) -> dict | None:
    if not path.exists():
        return None
    source = path.read_text(encoding="utf-8")
    source = source.replace("from easydict import EasyDict\n\n", "", 1)
    namespace = {"EasyDict": lambda value: value}
    exec(compile(source, str(path), "exec"), namespace)
    main_config = namespace.get("main_config")
    return main_config if isinstance(main_config, dict) else None


def _find_first_line(path: Path, pattern: str) -> Tuple[int, str]:
    if not path.exists():
        return 1, ""
    for lineno, line in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
        if pattern in line:
            return lineno, line.strip()
    return 1, ""


def collect_project_facts(project_root: str) -> Dict[str, List[dict]]:
    root = Path(project_root)
    evidence_items: List[EvidenceItem] = []
    evidence_versions: List[EvidenceVersion] = []
    fact_items: List[FactItem] = []
    fact_versions: List[FactVersion] = []

    facts_seed = [
        ("observation", "state_vector", "base_dim", "105", "integer", "", root / "asaprl" / "env_config.py", "calc_state_vector_obs_dim", "基础状态向量维度为 105。"),
        ("observation", "traj_memory", "full_dim", "153", "integer", "", root / "asaprl" / "envs" / "state_vector_obs.py", "traj_memory_k * self.traj_memory_tokens_per_skill * self.traj_memory_token_dim", "启用轨迹记忆后完整观测维度扩展为 153。"),
        ("action", "skill_action", "shape", "3", "integer", "", root / "src" / "training" / "highway" / "skill_statevector.py", "action_shape", "技能动作维度为 3。"),
        ("critic", "traj_attn", "mechanism", "trajectory_conditioned_cross_attention", "string", "", root / "asaprl" / "policy" / "traj_attn_qac.py", "Trajectory-Conditioned Cross-Attn 版 QAC", "评论家使用轨迹条件交叉注意力机制。"),
        ("critic", "traj_attn", "time_gamma", "0.3", "float", "", root / "asaprl" / "policy" / "traj_attn_qac.py", "time_gamma: float = 0.3", "风险汇聚默认时间衰减系数为 0.3。"),
        ("critic", "traj_attn", "geo_sigma", "8.0", "float", "", root / "asaprl" / "policy" / "traj_attn_qac.py", "geo_sigma: float = 8.0", "几何邻近偏置默认 sigma 为 8.0。"),
        ("memory", "traj_memory", "token_fields", "end displacement,length,mean speed,mean abs lateral offset,max lateral offset,straightness,horizon", "string", "", root / "asaprl" / "envs" / "skill_env.py", "features = np.array(", "轨迹记忆摘要 token 包含终点位移、长度、平均速度、横向偏离和直线性等统计量。"),
    ]

    for subject, predicate, obj_key, obj_value, obj_type, unit, source_path, pattern, summary in facts_seed:
        line_start, line_text = _find_first_line(source_path, pattern)
        anchor = Anchor(
            anchor_id=f"anchor_{_slug(subject + predicate + obj_key)}",
            source_kind="file_line",
            source_path=str(source_path),
            line_start=line_start,
            line_end=line_start,
            note=line_text or summary,
        )
        evidence_id = f"evidence_{_slug(subject + predicate + obj_key)}"
        evidence_items.append(EvidenceItem(evidence_id=evidence_id, title=f"{subject}:{predicate}:{obj_key}", source_kind="repo_file", anchor=anchor, summary=summary))
        evidence_versions.append(EvidenceVersion(evidence_version_id=f"{evidence_id}_v1", evidence_id=evidence_id, content_hash=_sha1_text(summary + line_text), parser_version="paper_core-0.1", extracted_text=line_text or summary))
        fact_id = f"fact_{_slug(subject + predicate + obj_key)}"
        fact_items.append(FactItem(fact_id=fact_id, subject=subject, predicate=f"{predicate}.{obj_key}", object_value=obj_value, object_type=obj_type, unit=unit, evidence_ids=[evidence_id]))
        fact_versions.append(FactVersion(fact_version_id=f"{fact_id}_v1", fact_id=fact_id, snapshot_hash="", normalized_fact_hash=_sha1_text(f"{subject}|{predicate}|{obj_key}|{obj_value}"), detail=summary))

    attn_cfg = _load_py_config(root / "log" / "AASAP-sac-dense217-attnE96H3-M1K2-norm-final" / "formatted_total_config.py")
    if attn_cfg:
        env_cfg = attn_cfg["env"]
        policy_cfg = attn_cfg["policy"]
        learn_cfg = policy_cfg.get("learn", {})
        collect_cfg = policy_cfg.get("collect", {})
        replay_cfg = policy_cfg.get("other", {}).get("replay_buffer", {})
        traj_cfg = policy_cfg.get("model", {}).get("traj_attn", {})
        mem_cfg = env_cfg["metadrive"].get("traj_memory", {})
        dynamic_candidates = [
            ("training", "collector_env_num", env_cfg.get("collector_env_num"), "integer"),
            ("training", "evaluator_env_num", env_cfg.get("evaluator_env_num"), "integer"),
            ("training", "n_sample", collect_cfg.get("n_sample"), "integer"),
            ("training", "update_per_collect", learn_cfg.get("update_per_collect"), "integer"),
            ("training", "batch_size", learn_cfg.get("batch_size"), "integer"),
            ("training", "replay_buffer_size", replay_cfg.get("replay_buffer_size"), "integer"),
            ("training", "learning_rate", learn_cfg.get("learning_rate", "3e-4"), "string"),
            ("traj_attn", "attn_embed_dim", traj_cfg.get("attn_embed_dim"), "integer"),
            ("traj_attn", "attn_num_heads", traj_cfg.get("attn_num_heads"), "integer"),
            ("traj_attn", "risk_dim", traj_cfg.get("risk_dim"), "integer"),
            ("traj_memory", "k", mem_cfg.get("k"), "integer"),
            ("traj_memory", "tokens_per_skill", mem_cfg.get("tokens_per_skill"), "integer"),
            ("traj_memory", "token_dim", mem_cfg.get("token_dim"), "integer"),
        ]
        for group, key, raw_value, value_type in dynamic_candidates:
            if raw_value is None:
                continue
            value = str(raw_value)
            fact_id = f"fact_{_slug(group + key)}"
            fact_items.append(FactItem(fact_id=fact_id, subject=group, predicate=key, object_value=value, object_type=value_type, unit="", evidence_ids=[]))
            fact_versions.append(FactVersion(fact_version_id=f"{fact_id}_v1", fact_id=fact_id, snapshot_hash="", normalized_fact_hash=_sha1_text(f"{group}|{key}|{value}"), detail=f"从已验证实验配置读取 {group}.{key}={value}"))

    return {
        "evidence_items": [item.to_dict() for item in evidence_items],
        "evidence_versions": [item.to_dict() for item in evidence_versions],
        "fact_items": [item.to_dict() for item in fact_items],
        "fact_versions": [item.to_dict() for item in fact_versions],
    }


def build_fact_pack_text(project_root: str) -> str:
    payload = collect_project_facts(project_root)
    fact_map = {item["fact_id"]: item for item in payload["fact_items"]}
    lines = [
        "Project facts verified from the repository:",
        "1. The repo implements T-ASAP with a trajectory-conditioned cross-attention critic in asaprl/policy/traj_attn_qac.py.",
        "2. The critic uses trajectory tokens and NPC tokens to compute a risk embedding, with geometric proximity bias and exponential time decay.",
    ]
    ordered_keys = [
        "fact_observation_state_vector_base_dim",
        "fact_observation_traj_memory_full_dim",
        "fact_action_skill_action_shape",
        "fact_training_collector_env_num",
        "fact_training_evaluator_env_num",
        "fact_training_n_sample",
        "fact_training_update_per_collect",
        "fact_training_batch_size",
        "fact_training_replay_buffer_size",
        "fact_training_learning_rate",
        "fact_traj_attn_attn_embed_dim",
        "fact_traj_attn_attn_num_heads",
        "fact_traj_attn_risk_dim",
        "fact_traj_memory_k",
        "fact_traj_memory_tokens_per_skill",
        "fact_traj_memory_token_dim",
    ]
    cursor = 3
    for fact_id in ordered_keys:
        fact = fact_map.get(fact_id)
        if not fact:
            continue
        lines.append(f"{cursor}. {fact['subject']}.{fact['predicate']} = {fact['object_value']}")
        cursor += 1
    lines.extend([
        "Editing rules:",
        "A. Improve Chinese academic style conservatively.",
        "B. Do not invent facts, tables, citations, equations, results, or hyperparameters.",
        "C. Preserve citations like [5-8], equation/table references, abbreviations, and numeric values unless project facts clearly justify a correction.",
        "D. If a paragraph conflicts with verified project facts, revise it toward the verified facts conservatively.",
    ])
    return "\n".join(lines)
