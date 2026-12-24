from __future__ import annotations

import logging
import os
import threading
import time
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
log = logging.getLogger(__name__)
_WORD_LOCK = threading.Lock()


_WORD_DETECTION: dict[str, object] = {}


def _detect_word_installed() -> bool:
    """Check both the COM bridge and an installed desktop Word executable."""
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except Exception:
        return False
    try:
        import winreg

        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            for subkey in (r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE", r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE"):
                try:
                    with winreg.OpenKey(hive, subkey) as key:
                        value, _kind = winreg.QueryValueEx(key, None)
                        candidate = str(value).strip().strip('"')
                        if os.path.isfile(candidate) or candidate.lower() == "winword.exe":
                            return True
                except OSError:
                    continue
    except Exception:
        pass
    import shutil

    return bool(shutil.which("WINWORD.EXE") or shutil.which("winword.exe"))


def word_available() -> bool:
    if os.environ.get("THESIS_DISABLE_WORD") == "1" or os.environ.get("YELV_FORCE_NO_WORD") == "1":
        return False
    if os.name != "nt":
        return False
    try:
        return bool(_detect_word_installed())
    except Exception:
        return False


def refresh_with_word(path: Path, timeout: float = 55.0) -> dict:
    """Open the generated document in a private Word instance, update PAGEREF/PAGE fields, and save."""
    if not word_available():
        return {"refreshed": False, "engine": None, "reason": "Microsoft Word 自动化不可用，目录域保留为可更新状态。"}
    if not _WORD_LOCK.acquire(timeout=timeout):
        return {"refreshed": False, "engine": None, "reason": "Word 目录刷新队列繁忙，请稍后重试。"}
    word = None
    doc = None
    pythoncom = None
    started = time.time()
    try:
        import pythoncom as _pythoncom
        import win32com.client

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3
        try:
            word.Options.UpdateFieldsAtOpen = True
        except Exception:
            pass
        doc = word.Documents.Open(
            str(path),
            ConfirmConversions=False,
            ReadOnly=False,
            AddToRecentFiles=False,
            Revert=False,
            NoEncodingDialog=True,
            OpenAndRepair=False,
            Visible=False,
        )
        doc.Repaginate()
        doc.Fields.Update()
        doc.Repaginate()
        doc.Fields.Update()
        doc.Save()
        elapsed = round(time.time() - started, 2)
        log.info("Word 目录域刷新成功（%.2fs）", elapsed)
        return {"refreshed": True, "engine": "Microsoft Word", "seconds": elapsed}
    except Exception as exc:
        log.warning("Word 目录域刷新失败：%s: %s", type(exc).__name__, exc)
        return {"refreshed": False, "engine": "Microsoft Word", "reason": f"目录域刷新失败：{type(exc).__name__}: {exc}"[:240]}
    finally:
        try:
            if doc is not None:
                doc.Close(SaveChanges=0)
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit(SaveChanges=0)
        except Exception:
            pass
        try:
            del doc
            del word
            if pythoncom is not None:
                pythoncom.CoUninitialize()
        except Exception:
            pass
        _WORD_LOCK.release()


def read_pageref_results(path: Path) -> dict[str, str]:
    result: dict[str, str] = {}
    with ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    for p in root.iter(W + "p"):
        stack: list[dict] = []
        for run in p.iter(W + "r"):
            for child in run:
                tag = etree.QName(child).localname
                if tag == "fldChar":
                    kind = child.get(W + "fldCharType")
                    if kind == "begin":
                        stack.append({"instr": "", "phase": "instr", "result": ""})
                    elif kind == "separate" and stack:
                        stack[-1]["phase"] = "result"
                    elif kind == "end" and stack:
                        field = stack.pop()
                        instr = field["instr"].strip()
                        if instr.startswith("PAGEREF"):
                            parts = instr.split()
                            if len(parts) >= 2:
                                result[parts[1]] = field["result"].strip()
                elif tag == "instrText" and stack:
                    stack[-1]["instr"] += child.text or ""
                elif tag == "t" and stack and stack[-1]["phase"] == "result":
                    stack[-1]["result"] += child.text or ""
    return result


def export_pdf_with_word(docx_path: Path, pdf_path: Path, timeout: float = 55.0) -> dict:
    """Export an already generated .docx to PDF using an isolated Word instance."""
    if not word_available():
        return {"ok": False, "engine": None, "reason": "未检测到可用的 Microsoft Word，无法将成稿转换为 PDF。"}
    if not _WORD_LOCK.acquire(timeout=timeout):
        return {"ok": False, "engine": None, "reason": "Word 排版队列繁忙，请稍后重试。"}
    word = None
    doc = None
    pythoncom = None
    started = time.time()
    try:
        import pythoncom as _pythoncom
        import win32com.client

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3
        doc = word.Documents.Open(str(docx_path), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False, NoEncodingDialog=True, Visible=False)
        doc.ExportAsFixedFormat(str(pdf_path), 17)
        elapsed = round(time.time() - started, 2)
        log.info("Word PDF 导出成功：%s（%.2fs）", pdf_path.name, elapsed)
        return {"ok": True, "engine": "Microsoft Word", "seconds": elapsed}
    except Exception as exc:
        log.exception("Word PDF 导出失败")
        return {"ok": False, "engine": "Microsoft Word", "reason": f"PDF 导出失败：{type(exc).__name__}: {exc}"[:240]}
    finally:
        try:
            if doc is not None:
                doc.Close(SaveChanges=0)
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit(SaveChanges=0)
        except Exception:
            pass
        try:
            del doc
            del word
            if pythoncom is not None:
                pythoncom.CoUninitialize()
        except Exception:
            pass
        _WORD_LOCK.release()


def convert_legacy_doc_with_word(doc_path: Path, docx_path: Path, timeout: float = 55.0) -> dict:
    """Convert a user-supplied legacy .doc into .docx through Word, leaving the original untouched."""
    if not word_available():
        return {"ok": False, "engine": None, "reason": "旧版 .doc 需要本机安装 Microsoft Word 才能转换；请先用 Word 另存为 .docx，或直接上传 .docx。"}
    if not _WORD_LOCK.acquire(timeout=timeout):
        return {"ok": False, "engine": None, "reason": "Word 转换队列繁忙，请稍后重试。"}
    word = None
    doc = None
    pythoncom = None
    started = time.time()
    try:
        import pythoncom as _pythoncom
        import win32com.client

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3
        doc = word.Documents.Open(str(doc_path), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False, NoEncodingDialog=True, OpenAndRepair=False, Visible=False)
        doc.SaveAs2(str(docx_path), FileFormat=16)
        elapsed = round(time.time() - started, 2)
        log.info("旧版 .doc 转换成功：%s（%.2fs）", doc_path.name, elapsed)
        return {"ok": True, "engine": "Microsoft Word", "seconds": elapsed}
    except Exception as exc:
        log.exception("旧版 .doc 转换失败")
        return {"ok": False, "engine": "Microsoft Word", "reason": f".doc 转换失败：{type(exc).__name__}: {exc}"[:240]}
    finally:
        try:
            if doc is not None:
                doc.Close(SaveChanges=0)
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit(SaveChanges=0)
        except Exception:
            pass
        try:
            del doc
            del word
            if pythoncom is not None:
                pythoncom.CoUninitialize()
        except Exception:
            pass
        _WORD_LOCK.release()


def apply_toc_pages(toc_items: list[dict], mapping: dict[str, str]) -> dict:
    missing = []
    for item in toc_items:
        value = mapping.get(item["bookmark"])
        if value and value.isdigit():
            item["page"] = value
            item["resolved"] = True
        else:
            item["resolved"] = False
            missing.append(item["title"])
    return {"resolved": sum(1 for item in toc_items if item.get("resolved")), "total": len(toc_items), "missing": missing}
