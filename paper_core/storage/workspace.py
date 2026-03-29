# -*- coding: utf-8 -*-
from __future__ import annotations

import hashlib
import json
from datetime import datetime
from pathlib import Path
from typing import Any, Dict


def sha1_file(path: str) -> str:
    digest = hashlib.sha1()
    with open(path, "rb") as file:
        while True:
            chunk = file.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def stable_project_id(project_root: str) -> str:
    root = Path(project_root).resolve()
    digest = hashlib.sha1(str(root).encode("utf-8")).hexdigest()[:12]
    slug = "".join(ch if ch.isalnum() else "_" for ch in root.name).strip("_").lower() or "project"
    return f"{slug}_{digest}"


class WorkspaceStore:
    def __init__(self, workspace_root: str) -> None:
        self.workspace_root = Path(workspace_root)
        self.workspace_root.mkdir(parents=True, exist_ok=True)
        self.db_path = self.workspace_root / "paper_core.db"

    def ensure_project_dirs(self, project_id: str) -> Dict[str, Path]:
        project_dir = self.workspace_root / "projects" / project_id
        dirs = {
            "project": project_dir,
            "artifacts": project_dir / "artifacts",
            "snapshots": project_dir / "snapshots",
            "revisions": project_dir / "revisions",
            "reports": project_dir / "reports",
            "issues": project_dir / "issues",
            "ledgers": project_dir / "ledgers",
            "exports": project_dir / "exports",
        }
        for path in dirs.values():
            path.mkdir(parents=True, exist_ok=True)
        return dirs

    def write_json(self, path: Path, payload: Any) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    def read_json(self, path: Path, default: Any = None) -> Any:
        if not path.exists():
            return default
        return json.loads(path.read_text(encoding="utf-8"))

    def write_text(self, path: Path, text: str) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text, encoding="utf-8")

    def now(self) -> str:
        return datetime.now().isoformat(timespec="seconds")
