# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import sys
import unittest
from pathlib import Path

from requests import Response


PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from paper_core.llm.responses_client import ResponsesClient


class ResponsesClientEncodingTestCase(unittest.TestCase):
    def test_generate_forces_utf8_json_decode_for_gateway_charset_mismatch(self) -> None:
        response = Response()
        response.status_code = 200
        response.encoding = "iso-8859-1"
        response.headers["Content-Type"] = "application/json; charset=iso-8859-1"
        response._content = json.dumps(
            {
                "output": [
                    {
                        "type": "message",
                        "content": [
                            {
                                "type": "output_text",
                                "text": "中文润色结果",
                            }
                        ],
                    }
                ]
            },
            ensure_ascii=False,
        ).encode("utf-8")

        client = ResponsesClient(base_url="https://example.com", api_key="test", model="gpt-5.4")
        client._post = lambda payload: response  # type: ignore[method-assign]
        client._sleep_backoff = lambda attempt, retry_after=None: None  # type: ignore[method-assign]

        result = client.generate(system_prompt="system", user_prompt="user")

        self.assertEqual(result, "中文润色结果")


if __name__ == "__main__":
    unittest.main()
