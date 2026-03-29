# -*- coding: utf-8 -*-
from __future__ import annotations

import ctypes
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import winreg
from functools import lru_cache
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree


MATH_NS = {"m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
DOCX_NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "o": "urn:schemas-microsoft-com:office:office",
}

CLIPBOARD_SOURCE = -2
LOCAL_BUFFER_SOURCE = -3
FORMAT_NATIVE = 0
FORMAT_TEXT = 7
FORMAT_MATHTYPE_OLE = 6
TRANSLATOR_SLOT = 4

SERIALIZED_LATEX_FORMAT = "serialized_latex"
AMS_LATEX_FORMAT = "ams_latex"
MATHML_FORMAT = "mathml"
PLAIN_TEX_FORMAT = "plain_tex"
LATEX_VISIBLE_FORMAT = "latex_visible"
PLAIN_TEX_VISIBLE_FORMAT = "plain_tex_visible"
LATEX_INPUT_FORMAT = "latex"

MATHML_CLIPBOARD_FORMAT_NAMES = (
    "MathML",
    "MathML Presentation",
    "application/mathml+xml",
)
MATHTYPE_WINDOW_CLASS = "EQNWINCLASS"
MATHTYPE_PASTE_COMMAND_ID = 0x1F9

READABLE_EXPORT_FORMATS = {
    SERIALIZED_LATEX_FORMAT: "LaTeX.tdl",
    AMS_LATEX_FORMAT: "AMS LaTeX.tdl",
    MATHML_FORMAT: "MathML2 (Clipboard).tdl",
    PLAIN_TEX_FORMAT: "Plain TeX.tdl",
}

WRITE_INPUT_TRANSLATORS = {
    SERIALIZED_LATEX_FORMAT: "LaTeX.tdl",
    MATHML_FORMAT: "MathML2 (Clipboard).tdl",
    LATEX_INPUT_FORMAT: "LaTeX.tdl",
}


def _is_mathtype_prog_id(prog_id: str) -> bool:
    normalized = (prog_id or "").strip().lower()
    return bool(normalized and ("mathtype" in normalized or normalized.startswith("equation.dsmt")))


def _strip_executable_path(command: str) -> str:
    value = (command or "").strip()
    if not value:
        return ""
    if value.startswith('"'):
        end = value.find('"', 1)
        return value[1:end] if end > 1 else value.strip('"')
    match = re.search(r"\.exe", value, flags=re.IGNORECASE)
    if match:
        return value[: match.end()]
    return value.split(" ")[0]


def _read_registry_value(root, sub_key: str, value_name: str = "") -> str:
    try:
        with winreg.OpenKey(root, sub_key) as handle:
            value, _ = winreg.QueryValueEx(handle, value_name)
            return str(value)
    except OSError:
        return ""


def resolve_mathtype_dll_path() -> Path:
    candidates: list[Path] = []
    local_server = _read_registry_value(
        winreg.HKEY_CLASSES_ROOT,
        r"CLSID\{0002CE03-0000-0000-C000-000000000046}\LocalServer32",
    )
    exe_path = _strip_executable_path(local_server)
    if exe_path:
        root = Path(exe_path).expanduser().resolve().parent
        candidates.extend(
            [
                root / "System" / "64" / "MT6.dll",
                root / "System" / "MT6.dll",
                root / "System" / "32" / "MT6.dll",
            ]
        )
    candidates.extend(
        [
            Path(r"D:\TOOL\mathtype\System\64\MT6.dll"),
            Path(r"C:\Program Files\MathType\System\64\MT6.dll"),
            Path(r"C:\Program Files (x86)\MathType\System\32\MT6.dll"),
        ]
    )
    for candidate in candidates:
        if candidate.exists():
            return candidate
    raise FileNotFoundError("未找到 MathType 的 MT6.dll，请确认 MathType 已安装。")


def _call_with_retry(action, attempts: int = 5, delay: float = 0.2):
    last_error = None
    for _ in range(attempts):
        try:
            return action()
        except Exception as exc:  # pragma: no cover - COM timing issues only happen on Windows runtime
            last_error = exc
            time.sleep(delay)
    if last_error is not None:
        raise last_error
    raise RuntimeError("操作失败。")


def _normalize_ui_text(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().lower()


def _ui_text_matches(value: object, patterns: Sequence[str]) -> bool:
    normalized = _normalize_ui_text(value)
    return any(pattern in normalized for pattern in patterns)


class _WordMacroRunner(threading.Thread):
    def __init__(self, docx_path: str, macro_name: str) -> None:
        super().__init__(daemon=True)
        self.docx_path = str(Path(docx_path).resolve())
        self.macro_name = str(macro_name)
        self.error: Exception | None = None

    def run(self) -> None:
        import pythoncom
        import win32com.client as win32

        pythoncom.CoInitialize()
        try:
            document = _call_with_retry(lambda: win32.GetObject(self.docx_path), attempts=60, delay=0.5)
            _call_with_retry(lambda: document.Application.Run(self.macro_name), attempts=3, delay=0.5)
        except Exception as exc:  # pragma: no cover - desktop automation is validated on Windows runtime
            self.error = exc
        finally:
            pythoncom.CoUninitialize()

    def wait(self, timeout_seconds: float = 120.0) -> None:
        self.join(timeout_seconds)
        if self.is_alive():
            raise TimeoutError(f"Timed out waiting for Word macro to finish: {self.macro_name}")
        if self.error is not None:
            raise RuntimeError(f"Word macro failed: {self.macro_name}") from self.error


class _DialogWorker(threading.Thread):
    def __init__(self, handler) -> None:
        super().__init__(daemon=True)
        self._handler = handler
        self.result: str = ""
        self.error: Exception | None = None

    def run(self) -> None:
        try:
            self.result = str(self._handler() or "")
        except Exception as exc:  # pragma: no cover - desktop automation is validated on Windows runtime
            self.error = exc

    def wait(self, timeout_seconds: float = 120.0) -> str:
        self.join(timeout_seconds)
        if self.is_alive():
            raise TimeoutError("Timed out waiting for desktop dialog automation to finish.")
        if self.error is not None:
            raise self.error
        return self.result


class MathTypeOfficialBridge:
    _CONVERT_MACRO = "MathTypeCommands.UILib.MTCommand_ConvertEqns"
    _FORMAT_MACRO = "MathTypeCommands.UILib.MTCommand_FormatEqns"

    def _open_word(self):
        import pythoncom
        import win32com.client as win32

        pythoncom.CoInitialize()
        word = win32.DispatchEx("Word.Application")
        word.Visible = True
        word.DisplayAlerts = 0
        return pythoncom, word

    def _open_document(self, word, docx_path: str):
        path = str(Path(docx_path).resolve())
        document = _call_with_retry(
            lambda: word.Documents.Open(
                path,
                ReadOnly=False,
                AddToRecentFiles=False,
                Visible=True,
            ),
            attempts=30,
            delay=0.5,
        )
        _call_with_retry(lambda: document.Activate(), attempts=10, delay=0.2)
        return document

    def _bind_document(self, docx_path: str):
        import win32com.client as win32

        path = str(Path(docx_path).resolve())
        return _call_with_retry(lambda: win32.GetObject(path), attempts=60, delay=0.5)

    def _wait_for_mathtype_addin(self, document, timeout_seconds: float = 30.0) -> None:
        deadline = time.time() + timeout_seconds
        while time.time() < deadline:
            try:
                addin_count = int(_call_with_retry(lambda: document.Application.AddIns.Count))
                for addin_index in range(1, addin_count + 1):
                    addin = _call_with_retry(lambda idx=addin_index: document.Application.AddIns(idx))
                    name = str(_call_with_retry(lambda target=addin: target.Name) or "")
                    installed = bool(_call_with_retry(lambda target=addin: target.Installed))
                    if installed and "mathtype" in name.strip().lower():
                        return
            except Exception:
                pass
            time.sleep(0.5)
        raise RuntimeError("MathType Word add-in is not loaded in the automation Word instance.")

    def _focus_document_window(self, document) -> None:
        try:
            import win32con
            import win32gui
        except Exception:
            return

        try:
            hwnd = int(_call_with_retry(lambda: document.ActiveWindow.Hwnd))
        except Exception:
            return

        try:
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        except Exception:
            pass
        try:
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pass

    def _iter_top_windows(self):
        from pywinauto import Desktop

        try:
            return Desktop(backend="uia").windows()
        except Exception:
            return []

    def _find_top_window(self, title_patterns: Sequence[str], extra_patterns: Sequence[str] | None = None):
        candidates = []
        for root in self._iter_top_windows():
            for window in [root, *root.descendants()]:
                try:
                    title = window.window_text()
                except Exception:
                    continue
                if not _ui_text_matches(title, title_patterns):
                    continue
                if extra_patterns:
                    try:
                        text_blob = self._window_text_blob(window)
                    except Exception:
                        text_blob = title
                    if not _ui_text_matches(text_blob, extra_patterns):
                        continue
                candidates.append(window)
        if not candidates:
            return None
        return max(candidates, key=lambda current: len(current.descendants()))

    def _wait_for_top_window(
        self,
        title_patterns: Sequence[str],
        *,
        extra_patterns: Sequence[str] | None = None,
        timeout_seconds: float = 30.0,
    ):
        deadline = time.time() + timeout_seconds
        while time.time() < deadline:
            window = self._find_top_window(title_patterns, extra_patterns=extra_patterns)
            if window is not None:
                return window
            time.sleep(0.2)
        raise TimeoutError(f"Timed out waiting for dialog: {title_patterns}")

    def _window_text_blob(self, window) -> str:
        parts: list[str] = []
        for candidate in [window, *window.descendants()]:
            try:
                text = candidate.window_text()
            except Exception:
                continue
            if text:
                parts.append(str(text))
        return "\n".join(parts)

    def _find_control(self, window, control_types: Sequence[str], title_patterns: Sequence[str]):
        for candidate in [window, *window.descendants()]:
            try:
                control_type = str(candidate.element_info.control_type or "")
            except Exception:
                control_type = ""
            if control_types and control_type not in control_types:
                continue
            try:
                title = candidate.window_text()
            except Exception:
                title = ""
            if _ui_text_matches(title, title_patterns):
                return candidate
        raise LookupError(f"Unable to find UI control matching {title_patterns}")

    def _click_control(self, control) -> None:
        for action_name in ("invoke", "click_input", "click"):
            action = getattr(control, action_name, None)
            if action is None:
                continue
            try:
                action()
                return
            except Exception:
                continue
        raise RuntimeError("Unable to click requested UI control.")

    def _select_radio(self, window, title_patterns: Sequence[str]) -> None:
        control = self._find_control(window, ["RadioButton"], title_patterns)
        try:
            if int(control.get_toggle_state()) == 1:
                return
        except Exception:
            pass
        select = getattr(control, "select", None)
        if select is not None:
            try:
                select()
                return
            except Exception:
                pass
        self._click_control(control)

    def _set_checkbox(self, window, title_patterns: Sequence[str], checked: bool) -> None:
        control = self._find_control(window, ["CheckBox"], title_patterns)
        current_state = None
        try:
            current_state = int(control.get_toggle_state()) == 1
        except Exception:
            current_state = None
        if current_state is not None and current_state == checked:
            return
        toggle = getattr(control, "toggle", None)
        if toggle is not None:
            try:
                toggle()
                return
            except Exception:
                pass
        self._click_control(control)

    def _click_button(self, window, title_patterns: Sequence[str]) -> None:
        control = self._find_control(window, ["Button"], title_patterns)
        self._click_control(control)

    def _dismiss_stats_dialog(
        self,
        title_patterns: Sequence[str],
        *,
        extra_patterns: Sequence[str],
        ok_patterns: Sequence[str],
        timeout_seconds: float = 60.0,
    ) -> str:
        window = self._wait_for_top_window(
            title_patterns,
            extra_patterns=extra_patterns,
            timeout_seconds=timeout_seconds,
        )
        summary = self._window_text_blob(window)
        self._click_button(window, ok_patterns)
        return summary

    def _run_convert_dialog(self) -> str:
        dialog = self._wait_for_top_window(["转换公式"], timeout_seconds=30.0)
        self._select_radio(dialog, ["当前所选内容", "selection"])
        self._select_radio(dialog, ["mathtype 公式", "ole 对象", "mathtype equation"])
        self._set_checkbox(dialog, ["mathtype 或 equation editor", "mathtype or equation editor"], checked=False)
        self._set_checkbox(dialog, ["word 2007", "omml"], checked=True)
        self._set_checkbox(dialog, ["word eq", "eq 域"], checked=False)
        self._set_checkbox(dialog, ["文本公式", "text equations"], checked=False)
        self._set_checkbox(dialog, ["给出提示", "prompt before"], checked=False)
        self._click_button(dialog, ["转换", "convert"])
        return self._dismiss_stats_dialog(
            ["转换公式"],
            extra_patterns=["以下公式被更新", "updated"],
            ok_patterns=["确定", "ok"],
            timeout_seconds=120.0,
        )

    def _run_format_dialog(self) -> str:
        dialog = self._wait_for_top_window(["format equations", "格式化公式"], timeout_seconds=30.0)
        self._select_radio(dialog, ["whole document", "整篇文档"])
        self._select_radio(dialog, ["new equation", "新的公式预置"])
        self._click_button(dialog, ["确定", "!0002ok", "ok"])
        return self._dismiss_stats_dialog(
            ["格式化公式", "format equations"],
            extra_patterns=["以下公式被更新", "updated"],
            ok_patterns=["确定", "ok"],
            timeout_seconds=120.0,
        )

    def _run_macro_with_dialog(self, document, macro_name: str, dialog_handler) -> str:
        worker = _DialogWorker(dialog_handler)
        worker.start()
        time.sleep(0.5)
        macro_error: Exception | None = None
        try:
            _call_with_retry(lambda: document.Application.Run(macro_name), attempts=3, delay=0.5)
        except Exception as exc:
            macro_error = exc
        if macro_error is not None:
            try:
                worker.wait(timeout_seconds=5.0)
            except Exception:
                pass
            raise RuntimeError(f"Word macro failed: {macro_name}") from macro_error
        return worker.wait()

    def convert_document(self, docx_path: str) -> Dict[str, object]:
        pythoncom = None
        word = None
        document = None
        bound_document = None
        path = str(Path(docx_path).resolve())
        try:
            pythoncom, word = self._open_word()
            document = self._open_document(word, path)
            bound_document = self._bind_document(path)
            self._wait_for_mathtype_addin(bound_document)
            self._focus_document_window(bound_document)
            _call_with_retry(lambda: bound_document.Content.Select(), attempts=10, delay=0.2)

            convert_summary = self._run_macro_with_dialog(bound_document, self._CONVERT_MACRO, self._run_convert_dialog)
            self._focus_document_window(bound_document)
            format_summary = self._run_macro_with_dialog(bound_document, self._FORMAT_MACRO, self._run_format_dialog)

            _call_with_retry(lambda: bound_document.Save(), attempts=10, delay=0.5)
            return {
                "docxPath": path,
                "officialWorkflowUsed": True,
                "selectionScope": "document",
                "convertDialogText": convert_summary,
                "formatDialogText": format_summary,
            }
        finally:
            try:
                if bound_document is not None:
                    _call_with_retry(lambda: bound_document.Close(False), attempts=5, delay=0.2)
                elif document is not None:
                    _call_with_retry(lambda: document.Close(False), attempts=5, delay=0.2)
            finally:
                try:
                    if word is not None:
                        _call_with_retry(lambda: word.Quit(), attempts=5, delay=0.2)
                finally:
                    if pythoncom is not None:
                        pythoncom.CoUninitialize()


def _extract_visible_math_text(text: str) -> str:
    lines = []
    for raw_line in text.replace("\r", "\n").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("%"):
            continue
        lines.append(line)
    return "\n".join(lines).strip()


def _strip_latex_delimiters(text: str) -> str:
    value = (text or "").strip()
    wrapped_pairs = [
        (r"\[", r"\]"),
        ("$$", "$$"),
        ("$", "$"),
    ]
    for prefix, suffix in wrapped_pairs:
        if value.startswith(prefix) and value.endswith(suffix) and len(value) > len(prefix) + len(suffix):
            return value[len(prefix) : -len(suffix)].strip()
    return value


def _normalize_mathml_document(mathml_text: str) -> str:
    raw_text = (mathml_text or "").strip()
    if not raw_text:
        raise ValueError("MathML 内容不能为空。")
    try:
        root = etree.fromstring(raw_text.encode("utf-8"))
    except etree.XMLSyntaxError:
        wrapped = f'<math xmlns="http://www.w3.org/1998/Math/MathML">{raw_text}</math>'
        root = etree.fromstring(wrapped.encode("utf-8"))

    qname = etree.QName(root.tag)
    if qname.localname != "math" or qname.namespace != "http://www.w3.org/1998/Math/MathML":
        wrapper = etree.Element(
            "{http://www.w3.org/1998/Math/MathML}math",
            nsmap={None: "http://www.w3.org/1998/Math/MathML"},
        )
        wrapper.set("display", root.get("display", "block"))
        if qname.localname == "math":
            for child in list(root):
                wrapper.append(child)
        else:
            wrapper.append(root)
        root = wrapper
    else:
        root.set("display", root.get("display", "block"))
    return etree.tostring(root, encoding="unicode")


def normalize_mathtype_write_input(content: str, input_format: str) -> tuple[str, str, str]:
    normalized_format = (input_format or SERIALIZED_LATEX_FORMAT).strip().lower()
    raw_content = (content or "").strip()
    if not raw_content:
        raise ValueError("MathType 内容不能为空。")
    if normalized_format == SERIALIZED_LATEX_FORMAT:
        return normalized_format, raw_content, WRITE_INPUT_TRANSLATORS[normalized_format]
    if normalized_format == MATHML_FORMAT:
        return normalized_format, _normalize_mathml_document(raw_content), WRITE_INPUT_TRANSLATORS[normalized_format]
    if normalized_format == LATEX_INPUT_FORMAT:
        return normalized_format, raw_content, WRITE_INPUT_TRANSLATORS[normalized_format]
    raise ValueError(f"不支持的 MathType 输入格式: {input_format}")


@lru_cache(maxsize=1)
def _load_mml_to_omml_transform():
    xsl_path = Path(r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL")
    if not xsl_path.exists():
        raise FileNotFoundError(f"未找到 MML2OMML.XSL: {xsl_path}")
    return etree.XSLT(etree.parse(str(xsl_path)))


@lru_cache(maxsize=1)
def _load_omml_to_mml_transform():
    xsl_path = Path(r"C:\Program Files\Microsoft Office\root\Office16\OMML2MML.XSL")
    if not xsl_path.exists():
        raise FileNotFoundError(f"未找到 OMML2MML.XSL: {xsl_path}")
    return etree.XSLT(etree.parse(str(xsl_path)))


def mathml_to_omml_element(mathml_text: str) -> etree._Element:
    transform = _load_mml_to_omml_transform()
    mathml_root = etree.fromstring(mathml_text.encode("utf-8"))
    result = transform(mathml_root)
    omml_root = etree.fromstring(etree.tostring(result.getroot(), encoding="utf-8"))
    local_name = etree.QName(omml_root.tag).localname
    if local_name == "oMathPara":
        child = omml_root.find("m:oMath", namespaces=MATH_NS)
        if child is None:
            raise ValueError("MathML 转 OMML 失败：结果中没有 m:oMath 节点。")
        return child
    if local_name != "oMath":
        raise ValueError(f"MathML 转 OMML 返回了不支持的节点: {local_name}")
    return omml_root


def omml_to_mathml(omml_xml: str) -> str:
    transform = _load_omml_to_mml_transform()
    omml_root = etree.fromstring(omml_xml.encode("utf-8"))
    result = transform(omml_root)
    return etree.tostring(result.getroot(), encoding="unicode")


def inspect_word_equations(docx_path: str) -> Dict[str, object]:
    source = Path(docx_path).resolve()
    with ZipFile(source, "r") as archive:
        document_xml = archive.read("word/document.xml")
    root = etree.fromstring(document_xml)
    paragraphs = root.xpath(".//w:body//w:p", namespaces=DOCX_NS)

    items: list[Dict[str, object]] = []
    for paragraph_index, paragraph in enumerate(paragraphs):
        equation_index_in_paragraph = 0
        paragraph_text = "".join(paragraph.xpath(".//w:t/text()", namespaces=DOCX_NS)).strip()
        for node in paragraph.xpath(".//m:oMath[not(ancestor::m:oMath)]", namespaces=DOCX_NS):
            items.append(
                {
                    "wordEquationIndex": len(items),
                    "paragraphIndex": paragraph_index,
                    "equationIndexInParagraph": equation_index_in_paragraph,
                    "paragraphText": paragraph_text,
                    "omml": etree.tostring(node, encoding="unicode"),
                }
            )
            equation_index_in_paragraph += 1
    return {
        "docxPath": str(source),
        "wordEquationCount": len(items),
        "items": items,
    }


def replace_mathtype_objects_with_omml(
    docx_path: str,
    replacements: Sequence[Dict[str, object]],
) -> Dict[str, int]:
    source = Path(docx_path).resolve()
    if not replacements:
        return {"convertedCount": 0}

    ordered = sorted(
        replacements,
        key=lambda item: (
            int(item.get("paragraphIndex", -1)),
            int(item.get("mathObjectIndexInParagraph", -1)),
        ),
        reverse=True,
    )

    with ZipFile(source, "r") as archive:
        document_xml = archive.read("word/document.xml")
        root = etree.fromstring(document_xml)
        paragraphs = root.xpath(".//w:body//w:p", namespaces=DOCX_NS)

        converted = 0
        for item in ordered:
            paragraph_index = int(item["paragraphIndex"])
            object_index_in_paragraph = int(item["mathObjectIndexInParagraph"])
            mathml_text = str(item["mathml"])
            if paragraph_index < 0 or paragraph_index >= len(paragraphs):
                continue
            paragraph = paragraphs[paragraph_index]
            target_runs: list[etree._Element] = []
            for run in paragraph.xpath(".//w:r[.//o:OLEObject]", namespaces=DOCX_NS):
                ole = run.xpath(".//o:OLEObject", namespaces=DOCX_NS)
                prog_id = ole[0].get("ProgID", "") if ole else ""
                if _is_mathtype_prog_id(prog_id):
                    target_runs.append(run)
            if object_index_in_paragraph < 0 or object_index_in_paragraph >= len(target_runs):
                continue
            target_run = target_runs[object_index_in_paragraph]
            omml_node = mathml_to_omml_element(mathml_text)
            parent = target_run.getparent()
            if parent is None:
                continue
            insert_at = parent.index(target_run)
            parent.remove(target_run)
            parent.insert(insert_at, omml_node)
            converted += 1

        new_document_xml = etree.tostring(root, encoding="utf-8", xml_declaration=True, standalone="yes")

        fd, temp_name = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        temp_path = Path(temp_name)
        try:
            with ZipFile(source, "r") as old_archive, ZipFile(temp_path, "w", compression=ZIP_DEFLATED) as new_archive:
                for member in old_archive.infolist():
                    payload = new_document_xml if member.filename == "word/document.xml" else old_archive.read(member.filename)
                    new_archive.writestr(member, payload)
            shutil.move(str(temp_path), str(source))
        finally:
            if temp_path.exists():
                temp_path.unlink()

    return {"convertedCount": converted}


class _MathTypeDllBridge:
    def __init__(self, dll_path: Optional[str] = None) -> None:
        self.dll_path = Path(dll_path).resolve() if dll_path else resolve_mathtype_dll_path()
        self._dll = ctypes.WinDLL(str(self.dll_path))

        self._connect = self._dll.MTAPIConnect
        self._connect.argtypes = [ctypes.c_int, ctypes.c_int]
        self._connect.restype = ctypes.c_int

        self._disconnect = self._dll.MTAPIDisconnect
        self._disconnect.argtypes = []
        self._disconnect.restype = ctypes.c_int

        self._set_translator = self._dll.MTXFormSetTranslator
        self._set_translator.argtypes = [ctypes.c_int, ctypes.c_char_p]
        self._set_translator.restype = ctypes.c_int

        self._transform = self._dll.MTXFormEqn
        self._transform.argtypes = [
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_void_p,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_void_p,
            ctypes.c_int,
            ctypes.c_char_p,
            ctypes.c_void_p,
        ]
        self._transform.restype = ctypes.c_int

    def __enter__(self) -> "_MathTypeDllBridge":
        rc = int(self._connect(0, 30))
        if rc != 0:
            raise RuntimeError(f"连接 MathType API 失败，返回码: {rc}")
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        try:
            self._disconnect()
        except Exception:
            pass

    def export_clipboard_text(self, translator_name: str, buffer_size: int = 1024 * 512) -> str:
        rc = int(self._set_translator(TRANSLATOR_SLOT, translator_name.encode("mbcs")))
        if rc != 0:
            raise RuntimeError(f"设置 MathType 转换器失败: {translator_name}, 返回码: {rc}")
        buffer = ctypes.create_string_buffer(buffer_size)
        rc = int(
            self._transform(
                CLIPBOARD_SOURCE,
                FORMAT_NATIVE,
                None,
                0,
                LOCAL_BUFFER_SOURCE,
                FORMAT_TEXT,
                buffer,
                buffer_size,
                b"",
                None,
            )
        )
        if rc != 0:
            raise RuntimeError(f"MathType 导出失败: {translator_name}, 返回码: {rc}")
        return buffer.value.decode("utf-8", errors="replace")

    def create_clipboard_object_from_text(self, text: str, input_format: str) -> None:
        _, normalized_text, translator_name = normalize_mathtype_write_input(text, input_format)
        self._create_clipboard_object(normalized_text, translator_name)

    def create_clipboard_object_from_serialized_latex(self, text: str) -> None:
        self._create_clipboard_object(text, READABLE_EXPORT_FORMATS[SERIALIZED_LATEX_FORMAT])

    def _create_clipboard_object(self, text: str, translator_name: str) -> None:
        rc = int(self._set_translator(TRANSLATOR_SLOT, translator_name.encode("mbcs")))
        if rc != 0:
            raise RuntimeError(f"设置 MathType 转换器失败: {translator_name}, 返回码: {rc}")
        payload = text.encode("utf-8") + b"\x00"
        rc = int(
            self._transform(
                LOCAL_BUFFER_SOURCE,
                FORMAT_TEXT,
                ctypes.c_char_p(payload),
                len(payload),
                CLIPBOARD_SOURCE,
                FORMAT_MATHTYPE_OLE,
                None,
                0,
                b"",
                None,
            )
        )
        if rc != 0:
            raise RuntimeError(f"根据 {translator_name} 创建 MathType 对象失败，返回码: {rc}")


class MathTypeBridge:
    def __init__(self, dll_path: str = "") -> None:
        self.dll_path = str(Path(dll_path).resolve()) if dll_path else ""

    def _open_word(self):
        import pythoncom
        import win32com.client as win32

        pythoncom.CoInitialize()
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        return pythoncom, word

    def _open_document(self, word, docx_path: str, *, read_only: bool) -> object:
        path = str(Path(docx_path).resolve())
        return _call_with_retry(lambda: word.Documents.Open(path, ReadOnly=read_only, AddToRecentFiles=False))

    def _enumerate_math_objects(self, doc) -> List[Dict[str, object]]:
        items: list[Dict[str, object]] = []
        seen: set[tuple[str, int, int]] = set()

        def _append_shape(shape, *, inline_index: int | None = None, shape_index: int | None = None) -> None:
            try:
                prog_id = str(_call_with_retry(lambda target=shape: target.OLEFormat.ProgID) or "")
            except Exception:
                return
            if not _is_mathtype_prog_id(prog_id):
                return
            try:
                shape_range = _call_with_retry(lambda target=shape: target.Range)
                range_start = int(_call_with_retry(lambda rng=shape_range: rng.Start))
                range_end = int(_call_with_retry(lambda rng=shape_range: rng.End))
            except Exception:
                range_start = -1
                range_end = -1
            dedupe_key = (prog_id, range_start, range_end)
            if dedupe_key in seen:
                return
            seen.add(dedupe_key)
            items.append(
                {
                    "mathObjectIndex": len(items),
                    "inlineShapeIndex": inline_index,
                    "shapeIndex": shape_index,
                    "progId": prog_id,
                    "rangeStart": range_start,
                    "rangeEnd": range_end,
                    "shape": shape,
                }
            )

        inline_count = int(_call_with_retry(lambda: doc.InlineShapes.Count))
        for inline_index in range(1, inline_count + 1):
            inline_shape = _call_with_retry(lambda idx=inline_index: doc.InlineShapes(idx))
            _append_shape(inline_shape, inline_index=inline_index)

        try:
            shape_count = int(_call_with_retry(lambda: doc.Shapes.Count))
        except Exception:
            shape_count = 0
        for shape_index in range(1, shape_count + 1):
            floating_shape = _call_with_retry(lambda idx=shape_index: doc.Shapes(idx))
            _append_shape(floating_shape, shape_index=shape_index)
        return items

    def _enumerate_word_equations(self, doc) -> List[object]:
        items: list[object] = []
        count = int(_call_with_retry(lambda: doc.OMaths.Count))
        for equation_index in range(1, count + 1):
            items.append(_call_with_retry(lambda idx=equation_index: doc.OMaths(idx)))
        return items

    def _resolve_target_range(self, doc, paragraph_index: Optional[int], insert_position: str):
        position = (insert_position or "after").strip().lower()
        if paragraph_index is None:
            content = _call_with_retry(lambda: doc.Content)
            return _call_with_retry(lambda: doc.Range(content.End - 1, content.End - 1))
        paragraph = _call_with_retry(lambda idx=int(paragraph_index) + 1: doc.Paragraphs(idx))
        target_range = _call_with_retry(lambda p=paragraph: p.Range.Duplicate)
        if position == "before":
            _call_with_retry(lambda r=target_range: r.Collapse(1))
            return target_range
        if position == "after":
            _call_with_retry(lambda r=target_range: r.Collapse(0))
            return target_range
        raise ValueError(f"不支持的 MathType 插入位置: {insert_position}")

    def _insert_blank_ole_object(self, doc, target_range):
        return _call_with_retry(
            lambda rng=target_range: doc.InlineShapes.AddOLEObject(
                ClassType="Equation.DSMT4",
                FileName="",
                LinkToFile=False,
                DisplayAsIcon=False,
                Range=rng,
            )
        )

    def _run_mathtype_worker(self, payload: Dict[str, object]) -> Dict[str, object]:
        fd, temp_name = tempfile.mkstemp(suffix=".json")
        os.close(fd)
        payload_path = Path(temp_name)
        try:
            payload_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
            completed = subprocess.run(
                [sys.executable, "-m", "paper_mcp_server.mathtype_worker", str(payload_path)],
                capture_output=True,
                text=True,
                timeout=300,
            )
            if completed.returncode != 0:
                detail = (completed.stderr or completed.stdout or "").strip()
                raise RuntimeError(f"MathType worker 执行失败: {detail}")
            stdout = (completed.stdout or "").strip()
            if not stdout:
                return {}
            result = json.loads(stdout)
            if not isinstance(result, dict):
                raise ValueError("MathType worker 返回的不是对象。")
            return result
        finally:
            if payload_path.exists():
                payload_path.unlink()

    def _list_eqn_windows(self) -> List[int]:
        import win32gui

        handles: list[int] = []

        def _callback(hwnd, _):
            try:
                class_name = win32gui.GetClassName(hwnd)
            except Exception:
                return True
            if class_name == MATHTYPE_WINDOW_CLASS:
                handles.append(int(hwnd))
            return True

        win32gui.EnumWindows(_callback, None)
        return handles

    def _find_new_eqn_window(self, existing_handles: Iterable[int], timeout_seconds: float = 10.0) -> int:
        before = {int(hwnd) for hwnd in existing_handles}
        deadline = time.time() + timeout_seconds
        last_seen: list[int] = []
        while time.time() < deadline:
            current = self._list_eqn_windows()
            last_seen = current
            new_handles = [hwnd for hwnd in current if hwnd not in before]
            if new_handles:
                return int(new_handles[-1])
            if not before and current:
                return int(current[-1])
            time.sleep(0.1)
        if len(last_seen) == 1:
            return int(last_seen[0])
        raise TimeoutError(f"鍦?{timeout_seconds:.1f} 绉掑唴鏈壘鍒?MathType 缂栬緫绐楀彛锛屽綋鍓嶇獥鍙? {last_seen}")

    def _set_clipboard_mathml(self, mathml_text: str) -> None:
        import win32clipboard
        import win32con

        payload = mathml_text.encode("utf-8")
        format_ids = [win32clipboard.RegisterClipboardFormat(name) for name in MATHML_CLIPBOARD_FORMAT_NAMES]
        last_error = None
        for _ in range(10):
            try:
                win32clipboard.OpenClipboard()
                try:
                    win32clipboard.EmptyClipboard()
                    win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, mathml_text)
                    for format_id in format_ids:
                        win32clipboard.SetClipboardData(format_id, payload)
                finally:
                    win32clipboard.CloseClipboard()
                return
            except Exception as exc:  # pragma: no cover - clipboard contention is environmental
                last_error = exc
                time.sleep(0.1)
        raise RuntimeError("鍐欏叆 MathML 鍒板壀璐存澘澶辫触銆?") from last_error

    def _paste_mathml_into_mathtype_window(self, hwnd: int) -> None:
        import win32api
        import win32con
        import win32gui

        try:
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        except Exception:
            pass

        def _tap_combo(*keys: int) -> None:
            for key in keys:
                win32api.keybd_event(key, 0, 0, 0)
                time.sleep(0.05)
            for key in reversed(keys):
                win32api.keybd_event(key, 0, win32con.KEYEVENTF_KEYUP, 0)
                time.sleep(0.05)

        try:
            win32gui.SetForegroundWindow(int(hwnd))
        except Exception:
            pass
        time.sleep(0.8)
        _tap_combo(win32con.VK_CONTROL, ord("A"))
        time.sleep(0.3)
        win32gui.SendMessage(int(hwnd), win32con.WM_COMMAND, MATHTYPE_PASTE_COMMAND_ID, 0)
        time.sleep(2.0)

    def _close_mathtype_window(self, hwnd: int, timeout_seconds: float = 10.0) -> None:
        import win32con
        import win32gui

        if not hwnd:
            return
        try:
            if not win32gui.IsWindow(hwnd):
                return
        except Exception:
            return
        win32gui.PostMessage(int(hwnd), win32con.WM_CLOSE, 0, 0)
        time.sleep(min(timeout_seconds, 1.0))

    def _normalize_mathml_document(self, mathml_text: str) -> str:
        return _normalize_mathml_document(mathml_text)

    def _build_mathml_from_input(self, content: str, input_format: str) -> str:
        normalized_format = (input_format or MATHML_FORMAT).strip().lower()
        raw_content = (content or "").strip()
        if not raw_content:
            raise ValueError("MathType 鍐呭涓嶈兘涓虹┖銆?")
        if normalized_format == MATHML_FORMAT:
            return self._normalize_mathml_document(raw_content)
        if normalized_format == LATEX_INPUT_FORMAT:
            from latex2mathml.converter import convert as latex_to_mathml

            latex_text = _strip_latex_delimiters(raw_content)
            if not latex_text:
                raise ValueError("latex 鍐呭鍦ㄥ幓鎺夊灞傚寘瑁呭悗涓虹┖銆?")
            return self._normalize_mathml_document(latex_to_mathml(latex_text, display="block"))
        raise ValueError(f"涓嶆敮鎸佺殑 MathType 杈撳叆鏍煎紡: {input_format}")

    def _populate_shape_from_mathml(self, shape, mathml_text: str, existing_windows: Optional[Iterable[int]] = None) -> None:
        editor_hwnd = 0
        before = {int(hwnd) for hwnd in (existing_windows or [])}
        try:
            time.sleep(2.0)
            current_windows = [int(hwnd) for hwnd in self._list_eqn_windows()]
            candidates = [hwnd for hwnd in current_windows if hwnd not in before] or current_windows
            if not candidates:
                _call_with_retry(lambda target=shape: target.OLEFormat.DoVerb(0))
                time.sleep(2.0)
                current_windows = [int(hwnd) for hwnd in self._list_eqn_windows()]
                candidates = [hwnd for hwnd in current_windows if hwnd not in before] or current_windows
            if not candidates:
                raise TimeoutError("未找到可用的 MathType 编辑窗口。")
            editor_hwnd = int(candidates[-1])
            self._set_clipboard_mathml(mathml_text)
            self._paste_mathml_into_mathtype_window(editor_hwnd)
        finally:
            if editor_hwnd:
                self._close_mathtype_window(editor_hwnd)
                time.sleep(1.0)

    def _insert_object_from_mathml(
        self,
        doc,
        target_range,
        *,
        content: str,
        input_format: str,
        dll_bridge: Optional[_MathTypeDllBridge] = None,
    ):
        mathml_text = self._build_mathml_from_input(content, input_format)
        if dll_bridge is None:
            with _MathTypeDllBridge(self.dll_path or None) as bridge:
                bridge.create_clipboard_object_from_text(mathml_text, MATHML_FORMAT)
        else:
            dll_bridge.create_clipboard_object_from_text(mathml_text, MATHML_FORMAT)
        _call_with_retry(lambda rng=target_range: rng.Paste())

    def read_contents(
        self,
        docx_path: str,
        *,
        math_object_indexes: Optional[Sequence[int]] = None,
        formats: Optional[Sequence[str]] = None,
    ) -> Dict[str, object]:
        requested_formats = list(formats or [MATHML_FORMAT, SERIALIZED_LATEX_FORMAT, PLAIN_TEX_FORMAT])
        unsupported = [name for name in requested_formats if name not in READABLE_EXPORT_FORMATS]
        if unsupported:
            raise ValueError(f"不支持的 MathType 读取格式: {', '.join(sorted(unsupported))}")

        pythoncom = None
        word = None
        doc = None
        try:
            pythoncom, word = self._open_word()
            doc = self._open_document(word, docx_path, read_only=True)
            word_items = self._enumerate_math_objects(doc)
            wanted = set(int(index) for index in math_object_indexes) if math_object_indexes is not None else None

            payload_items: list[Dict[str, object]] = []
            with _MathTypeDllBridge(self.dll_path or None) as bridge:
                for item in word_items:
                    if wanted is not None and int(item["mathObjectIndex"]) not in wanted:
                        continue
                    _call_with_retry(lambda shape=item["shape"]: shape.Range.Copy())
                    content: Dict[str, str] = {}
                    for name in requested_formats:
                        exported = bridge.export_clipboard_text(READABLE_EXPORT_FORMATS[name])
                        content[name] = exported
                        if name == SERIALIZED_LATEX_FORMAT:
                            content[LATEX_VISIBLE_FORMAT] = _extract_visible_math_text(exported)
                        if name == PLAIN_TEX_FORMAT:
                            content[PLAIN_TEX_VISIBLE_FORMAT] = _extract_visible_math_text(exported)
                    payload_items.append(
                        {
                            "mathObjectIndex": int(item["mathObjectIndex"]),
                            "progId": str(item["progId"]),
                            "content": content,
                        }
                    )
            return {
                "docxPath": str(Path(docx_path).resolve()),
                "requestedFormats": requested_formats,
                "itemCount": len(payload_items),
                "items": payload_items,
                "supportedWriteFormats": [SERIALIZED_LATEX_FORMAT, MATHML_FORMAT, LATEX_INPUT_FORMAT],
            }
        finally:
            try:
                if doc is not None:
                    _call_with_retry(lambda: doc.Close(False))
            finally:
                try:
                    if word is not None:
                        _call_with_retry(lambda: word.Quit())
                finally:
                    if pythoncom is not None:
                        pythoncom.CoUninitialize()

    def insert_object(
        self,
        docx_path: str,
        *,
        paragraph_index: Optional[int] = None,
        insert_position: str = "after",
        source_format: str = "blank",
        content: str = "",
    ) -> Dict[str, object]:
        normalized_format = (source_format or "blank").strip().lower()
        if normalized_format not in {"blank", SERIALIZED_LATEX_FORMAT, MATHML_FORMAT, LATEX_INPUT_FORMAT}:
            raise ValueError("当前只支持插入空 MathType 对象，或根据 serialized_latex / mathml / latex 插入。")
        pythoncom = None
        word = None
        doc = None
        try:
            pythoncom, word = self._open_word()
            doc = self._open_document(word, docx_path, read_only=False)
            target_range = self._resolve_target_range(doc, paragraph_index, insert_position)
            if normalized_format == "blank":
                self._insert_blank_ole_object(doc, target_range)
            elif normalized_format == SERIALIZED_LATEX_FORMAT:
                if not content.strip():
                    raise ValueError("source_format=serialized_latex 时，content 不能为空。")
                with _MathTypeDllBridge(self.dll_path or None) as bridge:
                    bridge.create_clipboard_object_from_serialized_latex(content)
                    _call_with_retry(lambda rng=target_range: rng.Paste())
            else:
                if not content.strip():
                    raise ValueError(f"source_format={normalized_format} 时，content 不能为空。")
                self._insert_object_from_mathml(
                    doc,
                    target_range,
                    content=content,
                    input_format=normalized_format,
                )
            _call_with_retry(lambda: doc.Save())
            return {
                "docxPath": str(Path(docx_path).resolve()),
                "paragraphIndex": paragraph_index,
                "insertPosition": insert_position,
                "sourceFormat": normalized_format,
                "inserted": True,
                "uiAutomationUsed": normalized_format in {MATHML_FORMAT, LATEX_INPUT_FORMAT},
            }
        finally:
            try:
                if doc is not None:
                    _call_with_retry(lambda: doc.Close(False))
            finally:
                try:
                    if word is not None:
                        _call_with_retry(lambda: word.Quit())
                finally:
                    if pythoncom is not None:
                        pythoncom.CoUninitialize()

    def replace_object_content(
        self,
        docx_path: str,
        *,
        math_object_index: int,
        content: str,
        input_format: str = SERIALIZED_LATEX_FORMAT,
    ) -> Dict[str, object]:
        normalized_format = (input_format or SERIALIZED_LATEX_FORMAT).strip().lower()
        if normalized_format not in {SERIALIZED_LATEX_FORMAT, MATHML_FORMAT, LATEX_INPUT_FORMAT}:
            raise ValueError("当前只支持用 serialized_latex / mathml / latex 替换 MathType 对象。")
        if not content.strip():
            raise ValueError("替换 MathType 内容时，content 不能为空。")
        pythoncom = None
        word = None
        doc = None
        try:
            pythoncom, word = self._open_word()
            doc = self._open_document(word, docx_path, read_only=False)
            math_objects = self._enumerate_math_objects(doc)
            if math_object_index < 0 or math_object_index >= len(math_objects):
                raise IndexError(f"MathType 对象索引越界: {math_object_index}")
            target = math_objects[int(math_object_index)]
            if normalized_format == SERIALIZED_LATEX_FORMAT:
                target_range = _call_with_retry(lambda shape=target["shape"]: shape.Range.Duplicate)
                with _MathTypeDllBridge(self.dll_path or None) as bridge:
                    bridge.create_clipboard_object_from_serialized_latex(content)
                    _call_with_retry(lambda rng=target_range: rng.Delete())
                    _call_with_retry(lambda rng=target_range: rng.Paste())
            else:
                mathml_text = self._build_mathml_from_input(content, normalized_format)
                target_range = _call_with_retry(lambda shape=target["shape"]: shape.Range.Duplicate)
                with _MathTypeDllBridge(self.dll_path or None) as bridge:
                    bridge.create_clipboard_object_from_text(mathml_text, MATHML_FORMAT)
                    _call_with_retry(lambda rng=target_range: rng.Delete())
                    _call_with_retry(lambda rng=target_range: rng.Paste())
            _call_with_retry(lambda: doc.Save())
            return {
                "docxPath": str(Path(docx_path).resolve()),
                "mathObjectIndex": int(math_object_index),
                "inputFormat": normalized_format,
                "replaced": True,
                "supportedInputFormats": [SERIALIZED_LATEX_FORMAT, MATHML_FORMAT, LATEX_INPUT_FORMAT],
                "uiAutomationUsed": normalized_format in {MATHML_FORMAT, LATEX_INPUT_FORMAT},
            }
        finally:
            try:
                if doc is not None:
                    _call_with_retry(lambda: doc.Close(False))
            finally:
                try:
                    if word is not None:
                        _call_with_retry(lambda: word.Quit())
                finally:
                    if pythoncom is not None:
                        pythoncom.CoUninitialize()

    def delete_object(
        self,
        docx_path: str,
        *,
        math_object_index: int,
    ) -> Dict[str, object]:
        pythoncom = None
        word = None
        doc = None
        try:
            pythoncom, word = self._open_word()
            doc = self._open_document(word, docx_path, read_only=False)
            math_objects = self._enumerate_math_objects(doc)
            if math_object_index < 0 or math_object_index >= len(math_objects):
                raise IndexError(f"MathType 对象索引越界: {math_object_index}")
            target = math_objects[int(math_object_index)]
            _call_with_retry(lambda shape=target["shape"]: shape.Range.Delete())
            _call_with_retry(lambda: doc.Save())
            return {
                "docxPath": str(Path(docx_path).resolve()),
                "mathObjectIndex": int(math_object_index),
                "deleted": True,
            }
        finally:
            try:
                if doc is not None:
                    _call_with_retry(lambda: doc.Close(False))
            finally:
                try:
                    if word is not None:
                        _call_with_retry(lambda: word.Quit())
                finally:
                    if pythoncom is not None:
                        pythoncom.CoUninitialize()

    def convert_word_equation_object(
        self,
        docx_path: str,
        *,
        word_equation_index: int,
        mathml: str,
    ) -> Dict[str, object]:
        if not str(mathml or "").strip():
            raise ValueError("转换 Word 原生公式时，mathml 不能为空。")
        pythoncom = None
        word = None
        doc = None
        try:
            pythoncom, word = self._open_word()
            doc = self._open_document(word, docx_path, read_only=False)
            equations = self._enumerate_word_equations(doc)
            if word_equation_index < 0 or word_equation_index >= len(equations):
                raise IndexError(f"Word 原生公式索引越界: {word_equation_index}")
            target_equation = equations[int(word_equation_index)]
            equation_range = _call_with_retry(lambda target=target_equation: target.Range)
            insert_start = int(_call_with_retry(lambda rng=equation_range: rng.Start))
            _call_with_retry(lambda rng=equation_range: rng.Delete())
            replacement_range = _call_with_retry(lambda: doc.Range(insert_start, insert_start))
            self._insert_object_from_mathml(
                doc,
                replacement_range,
                content=mathml,
                input_format=MATHML_FORMAT,
            )
            _call_with_retry(lambda: doc.Save())
            return {
                "docxPath": str(Path(docx_path).resolve()),
                "wordEquationIndex": int(word_equation_index),
                "inputFormat": MATHML_FORMAT,
                "converted": True,
                "uiAutomationUsed": True,
            }
        finally:
            try:
                if doc is not None:
                    _call_with_retry(lambda: doc.Close(False))
            finally:
                try:
                    if word is not None:
                        _call_with_retry(lambda: word.Quit())
                finally:
                    if pythoncom is not None:
                        pythoncom.CoUninitialize()

    def convert_word_equation_objects(
        self,
        docx_path: str,
        *,
        items: Sequence[Dict[str, object]],
    ) -> Dict[str, object]:
        normalized_items: list[Dict[str, object]] = []
        for item in items:
            word_equation_index = int(item["wordEquationIndex"])
            mathml = str(item["mathml"] or "")
            if not mathml.strip():
                raise ValueError("转换 Word 原生公式时，mathml 不能为空。")
            normalized_items.append(
                {
                    "wordEquationIndex": word_equation_index,
                    "mathml": mathml,
                }
            )

        pythoncom = None
        word = None
        doc = None
        try:
            pythoncom, word = self._open_word()
            doc = self._open_document(word, docx_path, read_only=False)
            with _MathTypeDllBridge(self.dll_path or None) as dll_bridge:
                for item in sorted(normalized_items, key=lambda current: int(current["wordEquationIndex"]), reverse=True):
                    equations = self._enumerate_word_equations(doc)
                    word_equation_index = int(item["wordEquationIndex"])
                    if word_equation_index < 0 or word_equation_index >= len(equations):
                        raise IndexError(f"Word 原生公式索引越界: {word_equation_index}")
                    target_equation = equations[word_equation_index]
                    equation_range = _call_with_retry(lambda target=target_equation: target.Range)
                    insert_start = int(_call_with_retry(lambda rng=equation_range: rng.Start))
                    _call_with_retry(lambda rng=equation_range: rng.Delete())
                    replacement_range = _call_with_retry(lambda: doc.Range(insert_start, insert_start))
                    self._insert_object_from_mathml(
                        doc,
                        replacement_range,
                        content=str(item["mathml"]),
                        input_format=MATHML_FORMAT,
                        dll_bridge=dll_bridge,
                    )
            _call_with_retry(lambda: doc.Save())
            return {
                "docxPath": str(Path(docx_path).resolve()),
                "convertedCount": len(normalized_items),
                "inputFormat": MATHML_FORMAT,
                "convertedItems": [
                    {
                        "wordEquationIndex": int(item["wordEquationIndex"]),
                    }
                    for item in normalized_items
                ],
                "uiAutomationUsed": True,
            }
        finally:
            try:
                if doc is not None:
                    _call_with_retry(lambda: doc.Close(False))
            finally:
                try:
                    if word is not None:
                        _call_with_retry(lambda: word.Quit())
                finally:
                    if pythoncom is not None:
                        pythoncom.CoUninitialize()
