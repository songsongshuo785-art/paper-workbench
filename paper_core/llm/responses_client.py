# -*- coding: utf-8 -*-
from __future__ import annotations

import random
import json
import os
import re
import time
from pathlib import Path
from typing import Protocol

import requests
from requests import Response


SET_RE = re.compile(r'^set "([^"]+)=(.*)"$')

RETRYABLE_STATUS = {429, 500, 502, 503, 504}


class LLMClient(Protocol):
    def generate(self, system_prompt: str, user_prompt: str, temperature: float = 0.2) -> str:
        ...


def load_env_from_cmd(env_path: Path) -> None:
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("@echo") or line.lower().startswith("setlocal"):
            continue
        match = SET_RE.match(line)
        if match:
            os.environ[match.group(1)] = match.group(2)


class ResponsesClient:
    def __init__(self, base_url: str, api_key: str, model: str, timeout: int = 300) -> None:
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        self.model = model
        self.timeout = timeout
        self.session = requests.Session()

    def _post(self, payload: dict) -> Response:
        return self.session.post(
            self.base_url + "/v1/responses",
            headers={
                "Authorization": f"Bearer {self.api_key}",
                "Content-Type": "application/json",
            },
            json=payload,
            timeout=self.timeout,
        )

    def _decode_response_text(self, response: Response) -> str:
        try:
            return response.content.decode("utf-8-sig")
        except UnicodeDecodeError:
            return response.text

    def _load_response_json(self, response: Response) -> dict:
        # Some gateways attach an incorrect charset to JSON responses, which
        # turns Chinese output into mojibake when requests decodes via response.text.
        return json.loads(self._decode_response_text(response))

    def _should_retry(self, status_code: int) -> bool:
        return status_code in RETRYABLE_STATUS

    def _sleep_backoff(self, attempt: int, retry_after: float | None = None) -> None:
        if retry_after is not None and retry_after > 0:
            time.sleep(retry_after)
            return
        # 指数退避 + 抖动，避免被网关判定为重放洪泛
        base = min(60.0, 2.0 ** min(attempt, 6))
        jitter = random.uniform(0.0, 0.8)
        time.sleep(base + jitter)

    @classmethod
    def from_env_file(cls, env_path: str, model: str | None = None) -> "ResponsesClient":
        load_env_from_cmd(Path(env_path))
        api_key = os.environ.get("GPT_ACADEMIC_API_KEY", "").strip()
        base_url = os.environ.get("GPT_ACADEMIC_OPENAI_BASE_URL", "").strip()
        llm_model = model or os.environ.get("GPT_ACADEMIC_LLM_MODEL", "gpt-5.4").strip() or "gpt-5.4"
        if not api_key:
            raise RuntimeError("缺少 GPT_ACADEMIC_API_KEY。")
        if not base_url:
            raise RuntimeError("缺少 GPT_ACADEMIC_OPENAI_BASE_URL。")
        return cls(base_url=base_url, api_key=api_key, model=llm_model)

    def generate(self, system_prompt: str, user_prompt: str, temperature: float = 0.2) -> str:
        payload = {
            "model": self.model,
            "instructions": system_prompt,
            "input": [{"role": "user", "content": user_prompt}],
            "store": False,
            "temperature": temperature,
        }
        last_error: Exception | None = None
        for attempt in range(1, 9):
            try:
                response = self._post(payload)
                if response.status_code >= 400:
                    if self._should_retry(response.status_code):
                        retry_after = None
                        try:
                            retry_after = float(response.headers.get("retry-after", "") or "")
                        except Exception:
                            retry_after = None
                        self._sleep_backoff(attempt, retry_after=retry_after)
                        continue
                    # 非可重试错误：尽量把错误信息带回去，便于定位
                    prefix = self._decode_response_text(response)[:500]
                    raise RuntimeError(f"Responses API HTTP {response.status_code}: {prefix}")
                data = self._load_response_json(response)
                break
            except (requests.Timeout, requests.ConnectionError) as exc:
                last_error = exc
                self._sleep_backoff(attempt)
                continue
            except Exception as exc:
                last_error = exc
                # 兜底：对偶发解析/网关异常，做一次退避重试
                self._sleep_backoff(attempt)
                continue
        else:
            raise RuntimeError(f"Responses API 请求失败（多次重试后仍失败）：{type(last_error).__name__ if last_error else 'unknown'}")

        if data.get("error"):
            raise RuntimeError(json.dumps(data["error"], ensure_ascii=False))
        texts = []
        for item in data.get("output", []):
            if item.get("type") != "message":
                continue
            for content in item.get("content", []):
                if content.get("type") == "output_text" and content.get("text"):
                    texts.append(content["text"])
        if texts:
            return "".join(texts).strip()
        output_text = data.get("output_text")
        if isinstance(output_text, str) and output_text.strip():
            return output_text.strip()
        raise RuntimeError("Responses API 返回成功，但没有文本输出。")
