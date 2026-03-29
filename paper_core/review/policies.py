# -*- coding: utf-8 -*-
from __future__ import annotations


def infer_policy_profile(section_title: str) -> str:
    title = (section_title or "").strip()
    if not title:
        return "MethodPolicy"
    if "摘要" in title or "引言" in title:
        return "AbstractPolicy"
    if "相关工作" in title or "文献综述" in title:
        return "RelatedWorkPolicy"
    if "实验" in title or "结果" in title:
        return "ResultsPolicy"
    if "结论" in title or "展望" in title:
        return "ConclusionPolicy"
    return "MethodPolicy"
