# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import sqlite3
from contextlib import closing
from pathlib import Path
from typing import Any, Dict, List


class SQLiteStore:
    def __init__(self, db_path: Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._ensure_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        return conn

    def _ensure_schema(self) -> None:
        with closing(self._connect()) as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS projects (
                    project_id TEXT PRIMARY KEY,
                    payload_json TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS sections (
                    project_id TEXT NOT NULL,
                    section_id TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (project_id, section_id)
                );
                CREATE TABLE IF NOT EXISTS snapshots (
                    snapshot_hash TEXT PRIMARY KEY,
                    project_id TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS revisions (
                    revision_id TEXT PRIMARY KEY,
                    project_id TEXT NOT NULL,
                    target_type TEXT NOT NULL,
                    target_id TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS builds (
                    build_id TEXT PRIMARY KEY,
                    project_id TEXT NOT NULL,
                    target_type TEXT NOT NULL,
                    target_id TEXT NOT NULL,
                    status TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    generated_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS approvals (
                    approval_id TEXT PRIMARY KEY,
                    project_id TEXT NOT NULL,
                    target_type TEXT NOT NULL,
                    target_id TEXT NOT NULL,
                    decision TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS ledgers (
                    ledger_entry_id TEXT PRIMARY KEY,
                    project_id TEXT NOT NULL,
                    action_type TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS issues (
                    project_id TEXT NOT NULL,
                    revision_id TEXT NOT NULL,
                    issue_id TEXT NOT NULL,
                    section_id TEXT NOT NULL,
                    severity TEXT NOT NULL,
                    is_blocking INTEGER NOT NULL,
                    payload_json TEXT NOT NULL,
                    created_at TEXT NOT NULL,
                    PRIMARY KEY (project_id, revision_id, issue_id)
                );
                CREATE TABLE IF NOT EXISTS artifacts (
                    artifact_id TEXT PRIMARY KEY,
                    project_id TEXT NOT NULL,
                    role TEXT NOT NULL,
                    path TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS canonicals (
                    project_id TEXT NOT NULL,
                    revision_id TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    source_docx TEXT NOT NULL,
                    created_at TEXT NOT NULL,
                    PRIMARY KEY (project_id, revision_id)
                );
                CREATE TABLE IF NOT EXISTS exports (
                    export_id TEXT PRIMARY KEY,
                    project_id TEXT NOT NULL,
                    revision_id TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                """
            )

    def _put_row(self, table: str, key_columns: Dict[str, Any], payload: Dict[str, Any], time_column: str, time_value: str) -> None:
        columns = list(key_columns.keys()) + ["payload_json", time_column]
        placeholders = ", ".join(["?"] * len(columns))
        update_clause = ", ".join([f"{column}=excluded.{column}" for column in columns if column not in key_columns])
        values = [key_columns[column] for column in key_columns] + [json.dumps(payload, ensure_ascii=False), time_value]
        with closing(self._connect()) as conn:
            conn.execute(
                f"INSERT INTO {table} ({', '.join(columns)}) VALUES ({placeholders}) "
                f"ON CONFLICT ({', '.join(key_columns.keys())}) DO UPDATE SET {update_clause}",
                values,
            )
            conn.commit()

    def _get_row(self, table: str, where: Dict[str, Any]) -> Dict[str, Any]:
        with closing(self._connect()) as conn:
            query = f"SELECT payload_json FROM {table} WHERE " + " AND ".join([f"{key}=?" for key in where])
            row = conn.execute(query, list(where.values())).fetchone()
            if row is None:
                return {}
            return json.loads(row["payload_json"])

    def _list_rows(self, table: str, where: Dict[str, Any], order_by: str = "") -> List[Dict[str, Any]]:
        with closing(self._connect()) as conn:
            query = f"SELECT payload_json FROM {table}"
            values: List[Any] = []
            if where:
                query += " WHERE " + " AND ".join([f"{key}=?" for key in where])
                values = list(where.values())
            if order_by:
                query += f" ORDER BY {order_by}"
            rows = conn.execute(query, values).fetchall()
            return [json.loads(row["payload_json"]) for row in rows]

    def save_project(self, payload: Dict[str, Any], updated_at: str) -> None:
        self._put_row("projects", {"project_id": payload["project_id"]}, payload, "updated_at", updated_at)

    def get_project(self, project_id: str) -> Dict[str, Any]:
        return self._get_row("projects", {"project_id": project_id})

    def save_section_state(self, project_id: str, payload: Dict[str, Any], updated_at: str) -> None:
        self._put_row(
            "sections",
            {"project_id": project_id, "section_id": payload["section_id"]},
            payload,
            "updated_at",
            updated_at,
        )

    def list_section_states(self, project_id: str) -> List[Dict[str, Any]]:
        return self._list_rows("sections", {"project_id": project_id}, order_by="section_id")

    def save_snapshot(self, payload: Dict[str, Any], created_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO snapshots (snapshot_hash, project_id, payload_json, created_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT (snapshot_hash) DO UPDATE SET
                    project_id=excluded.project_id,
                    payload_json=excluded.payload_json,
                    created_at=excluded.created_at
                """,
                (
                    payload["snapshot_hash"],
                    payload.get("project_id", ""),
                    json.dumps(payload, ensure_ascii=False),
                    created_at,
                ),
            )
            conn.commit()

    def get_snapshot(self, snapshot_hash: str) -> Dict[str, Any]:
        return self._get_row("snapshots", {"snapshot_hash": snapshot_hash})

    def save_revision(self, payload: Dict[str, Any], created_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO revisions (revision_id, project_id, target_type, target_id, payload_json, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT (revision_id) DO UPDATE SET
                    project_id=excluded.project_id,
                    target_type=excluded.target_type,
                    target_id=excluded.target_id,
                    payload_json=excluded.payload_json,
                    created_at=excluded.created_at
                """,
                (
                    payload["revision_id"],
                    payload.get("project_id", ""),
                    payload.get("target_type", ""),
                    payload.get("target_id", ""),
                    json.dumps(payload, ensure_ascii=False),
                    created_at,
                ),
            )
            conn.commit()

    def get_revision(self, revision_id: str) -> Dict[str, Any]:
        return self._get_row("revisions", {"revision_id": revision_id})

    def list_revisions(self, project_id: str) -> List[Dict[str, Any]]:
        return self._list_rows("revisions", {"project_id": project_id}, order_by="created_at")

    def save_build(self, project_id: str, payload: Dict[str, Any], generated_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO builds (build_id, project_id, target_type, target_id, status, payload_json, generated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT (build_id) DO UPDATE SET
                    project_id=excluded.project_id,
                    target_type=excluded.target_type,
                    target_id=excluded.target_id,
                    status=excluded.status,
                    payload_json=excluded.payload_json,
                    generated_at=excluded.generated_at
                """,
                (
                    payload["build_id"],
                    project_id,
                    payload.get("target_type", ""),
                    payload.get("target_id", ""),
                    payload.get("status", ""),
                    json.dumps(payload, ensure_ascii=False),
                    generated_at,
                ),
            )
            conn.commit()

    def get_build(self, build_id: str) -> Dict[str, Any]:
        return self._get_row("builds", {"build_id": build_id})

    def save_approval(self, project_id: str, payload: Dict[str, Any], created_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO approvals (approval_id, project_id, target_type, target_id, decision, payload_json, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT (approval_id) DO UPDATE SET
                    project_id=excluded.project_id,
                    target_type=excluded.target_type,
                    target_id=excluded.target_id,
                    decision=excluded.decision,
                    payload_json=excluded.payload_json,
                    created_at=excluded.created_at
                """,
                (
                    payload["approval_id"],
                    project_id,
                    payload.get("target_type", ""),
                    payload.get("target_id", ""),
                    payload.get("decision", ""),
                    json.dumps(payload, ensure_ascii=False),
                    created_at,
                ),
            )
            conn.commit()

    def get_approval(self, approval_id: str) -> Dict[str, Any]:
        return self._get_row("approvals", {"approval_id": approval_id})

    def save_ledger(self, payload: Dict[str, Any], created_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO ledgers (ledger_entry_id, project_id, action_type, payload_json, created_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT (ledger_entry_id) DO UPDATE SET
                    project_id=excluded.project_id,
                    action_type=excluded.action_type,
                    payload_json=excluded.payload_json,
                    created_at=excluded.created_at
                """,
                (
                    payload["ledger_entry_id"],
                    payload.get("project_id", ""),
                    payload.get("action_type", ""),
                    json.dumps(payload, ensure_ascii=False),
                    created_at,
                ),
            )
            conn.commit()

    def get_ledger(self, ledger_entry_id: str) -> Dict[str, Any]:
        return self._get_row("ledgers", {"ledger_entry_id": ledger_entry_id})

    def list_ledgers(self, project_id: str) -> List[Dict[str, Any]]:
        return self._list_rows("ledgers", {"project_id": project_id}, order_by="created_at")

    def save_issue(self, project_id: str, revision_id: str, payload: Dict[str, Any], created_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO issues (project_id, revision_id, issue_id, section_id, severity, is_blocking, payload_json, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT (project_id, revision_id, issue_id) DO UPDATE SET
                    section_id=excluded.section_id,
                    severity=excluded.severity,
                    is_blocking=excluded.is_blocking,
                    payload_json=excluded.payload_json,
                    created_at=excluded.created_at
                """,
                (
                    project_id,
                    revision_id,
                    payload["issue_id"],
                    payload.get("section_id", ""),
                    payload.get("severity", ""),
                    1 if payload.get("is_blocking", False) else 0,
                    json.dumps(payload, ensure_ascii=False),
                    created_at,
                ),
            )
            conn.commit()

    def list_issues(self, project_id: str, revision_id: str) -> List[Dict[str, Any]]:
        return self._list_rows("issues", {"project_id": project_id, "revision_id": revision_id}, order_by="issue_id")

    def save_artifact(self, project_id: str, payload: Dict[str, Any], created_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO artifacts (artifact_id, project_id, role, path, payload_json, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT (artifact_id) DO UPDATE SET
                    project_id=excluded.project_id,
                    role=excluded.role,
                    path=excluded.path,
                    payload_json=excluded.payload_json,
                    created_at=excluded.created_at
                """,
                (
                    payload["artifact_id"],
                    project_id,
                    payload.get("role", ""),
                    payload.get("path", ""),
                    json.dumps(payload, ensure_ascii=False),
                    created_at,
                ),
            )
            conn.commit()

    def save_canonical(self, project_id: str, revision_id: str, payload: Dict[str, Any], source_docx: str, created_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO canonicals (project_id, revision_id, payload_json, source_docx, created_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT (project_id, revision_id) DO UPDATE SET
                    payload_json=excluded.payload_json,
                    source_docx=excluded.source_docx,
                    created_at=excluded.created_at
                """,
                (
                    project_id,
                    revision_id,
                    json.dumps(payload, ensure_ascii=False),
                    source_docx,
                    created_at,
                ),
            )
            conn.commit()

    def get_canonical(self, project_id: str, revision_id: str) -> Dict[str, Any]:
        return self._get_row("canonicals", {"project_id": project_id, "revision_id": revision_id})

    def save_export(self, payload: Dict[str, Any], created_at: str) -> None:
        with closing(self._connect()) as conn:
            conn.execute(
                """
                INSERT INTO exports (export_id, project_id, revision_id, payload_json, created_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT (export_id) DO UPDATE SET
                    project_id=excluded.project_id,
                    revision_id=excluded.revision_id,
                    payload_json=excluded.payload_json,
                    created_at=excluded.created_at
                """,
                (
                    payload["export_id"],
                    payload.get("project_id", ""),
                    payload.get("revision_id", ""),
                    json.dumps(payload, ensure_ascii=False),
                    created_at,
                ),
            )
            conn.commit()
