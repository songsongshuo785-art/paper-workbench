# -*- coding: utf-8 -*-
from __future__ import annotations

import shutil
import time
from pathlib import Path
from typing import Dict, List


def _call_with_retry(action, attempts: int = 20, delay: float = 0.5):
    last_error = None
    for _ in range(attempts):
        try:
            return action()
        except Exception as exc:
            last_error = exc
            time.sleep(delay)
    if last_error is not None:
        raise last_error
    raise RuntimeError("COM action failed without an exception.")


class WordLiveBridge:
    def _open_word(self):
        import pythoncom
        import win32com.client as win32

        pythoncom.CoInitialize()
        word = win32.gencache.EnsureDispatch("Word.Application")
        word.Visible = True
        return pythoncom, word

    def _doc_info(self, doc) -> Dict[str, object]:
        full_name = str(_call_with_retry(lambda: doc.FullName) or "")
        path = Path(full_name).expanduser().resolve() if full_name else None
        return {
            "name": str(_call_with_retry(lambda: doc.Name) or ""),
            "docxPath": str(path) if path else "",
            "saved": bool(_call_with_retry(lambda: doc.Saved)),
            "readOnly": bool(_call_with_retry(lambda: doc.ReadOnly)),
        }

    def list_open_documents(self) -> Dict[str, object]:
        pythoncom = None
        word = None
        try:
            pythoncom, word = self._open_word()
            count = int(_call_with_retry(lambda: word.Documents.Count))
            items: List[Dict[str, object]] = []
            for index in range(1, count + 1):
                doc = _call_with_retry(lambda idx=index: word.Documents(idx))
                items.append(self._doc_info(doc))
            return {
                "documentCount": len(items),
                "items": items,
            }
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def get_active_document(self) -> Dict[str, object]:
        pythoncom = None
        word = None
        try:
            pythoncom, word = self._open_word()
            if int(_call_with_retry(lambda: word.Documents.Count)) <= 0:
                raise ValueError("当前没有打开的 Word 文档。")
            doc = _call_with_retry(lambda: word.ActiveDocument)
            info = self._doc_info(doc)
            if not info["docxPath"]:
                raise ValueError("当前活动文档还没有保存到磁盘，不能用于实时处理。")
            if Path(str(info["docxPath"])).suffix.lower() != ".docx":
                raise ValueError(f"当前活动文档不是 .docx: {info['docxPath']}")
            return info
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def save_active_document(self) -> Dict[str, object]:
        pythoncom = None
        word = None
        try:
            pythoncom, word = self._open_word()
            if int(_call_with_retry(lambda: word.Documents.Count)) <= 0:
                raise ValueError("当前没有打开的 Word 文档。")
            doc = _call_with_retry(lambda: word.ActiveDocument)
            _call_with_retry(lambda: doc.Save())
            return self._doc_info(doc)
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def open_or_activate_document(self, docx_path: str) -> Dict[str, object]:
        target = str(Path(docx_path).expanduser().resolve())
        pythoncom = None
        word = None
        try:
            pythoncom, word = self._open_word()
            count = int(_call_with_retry(lambda: word.Documents.Count))
            for index in range(1, count + 1):
                doc = _call_with_retry(lambda idx=index: word.Documents(idx))
                full_name = str(_call_with_retry(lambda current=doc: current.FullName) or "")
                if full_name and str(Path(full_name).expanduser().resolve()) == target:
                    _call_with_retry(lambda current=doc: current.Activate())
                    return self._doc_info(doc)
            doc = _call_with_retry(lambda: word.Documents.Open(target, ReadOnly=False, AddToRecentFiles=False))
            _call_with_retry(lambda: doc.Activate())
            return self._doc_info(doc)
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def replace_active_document(self, staged_docx_path: str, active_docx_path: str) -> Dict[str, object]:
        staged = Path(staged_docx_path).expanduser().resolve()
        active = Path(active_docx_path).expanduser().resolve()
        if not staged.exists():
            raise FileNotFoundError(f"未找到待应用的结果文档: {staged}")

        pythoncom = None
        word = None
        try:
            pythoncom, word = self._open_word()
            count = int(_call_with_retry(lambda: word.Documents.Count))
            active_doc = None
            for index in range(1, count + 1):
                doc = _call_with_retry(lambda idx=index: word.Documents(idx))
                full_name = str(_call_with_retry(lambda current=doc: current.FullName) or "")
                if full_name and str(Path(full_name).expanduser().resolve()) == str(active):
                    active_doc = doc
                    break
            if active_doc is not None:
                _call_with_retry(lambda current=active_doc: current.Close(False))
            shutil.copy2(staged, active)
            reopened = _call_with_retry(lambda: word.Documents.Open(str(active), ReadOnly=False, AddToRecentFiles=False))
            _call_with_retry(lambda: reopened.Activate())
            return self._doc_info(reopened)
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()
