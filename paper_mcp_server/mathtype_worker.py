# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import json
import subprocess
from pathlib import Path

from paper_mcp_server.mathtype_support import MATHML_FORMAT, MathTypeBridge


def _run(payload: dict[str, object]) -> dict[str, object]:
    docx_path = str(Path(str(payload["docxPath"])).resolve())
    mode = str(payload["mode"])
    content = str(payload.get("content", "") or "")
    input_format = str(payload.get("inputFormat", MATHML_FORMAT) or MATHML_FORMAT)
    bridge = MathTypeBridge()

    try:
        if mode == "insert":
            return bridge.insert_object(
                docx_path,
                paragraph_index=payload.get("paragraphIndex"),
                insert_position=str(payload.get("insertPosition", "after") or "after"),
                source_format=input_format,
                content=content,
            )

        if mode == "replace":
            return bridge.replace_object_content(
                docx_path,
                math_object_index=int(payload["mathObjectIndex"]),
                content=content,
                input_format=input_format,
            )

        if mode == "replace_word_equation":
            return bridge.convert_word_equation_object(
                docx_path,
                word_equation_index=int(payload["wordEquationIndex"]),
                mathml=content,
            )

        raise ValueError(f"不支持的 MathType worker 模式: {mode}")
    finally:
        subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-Command",
                "Get-Process MathType -ErrorAction SilentlyContinue | Where-Object { -not $_.MainWindowTitle } | Stop-Process -Force",
            ],
            capture_output=True,
            text=True,
        )


def main() -> int:
    parser = argparse.ArgumentParser(description="MathType Word worker")
    parser.add_argument("payload_path", help="JSON payload path")
    args = parser.parse_args()

    payload = json.loads(Path(args.payload_path).read_text(encoding="utf-8"))
    result = _run(payload)
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
