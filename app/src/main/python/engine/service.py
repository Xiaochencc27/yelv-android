from __future__ import annotations

import hashlib
import json
import logging
import os
import re
import time
import uuid
from pathlib import Path
from zipfile import BadZipFile, ZipFile, is_zipfile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError

from .analyzer import analyze_document
from .errors import FormattingError
from .formatter import DocumentFormatter
from .reporting import build_report
from .rules import load_ruleset
from .reformat import prepare_reformatted_document
from .citations import renumber_citations_and_references
from .pagination import paginate_docx, update_toc_field_pages
from .toc_refresh import apply_toc_pages, convert_legacy_doc_with_word, read_pageref_results, refresh_with_word, word_available

ENGINE_NAME = "页律论文排版引擎"
ENGINE_VERSION = "1.0.0"
MAX_UPLOAD_BYTES = 25 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 220 * 1024 * 1024
MAX_ZIP_MEMBERS = 12000
OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
log = logging.getLogger(__name__)


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _validate_size(path: Path) -> None:
    if not path.exists() or path.stat().st_size == 0:
        raise FormattingError("上传的文件为空，请选择包含论文内容的 Word 文档。", code="EMPTY_FILE")
    if path.stat().st_size > MAX_UPLOAD_BYTES:
        raise FormattingError("文件超过 25 MB 上限，请压缩图片或拆分后上传。", code="FILE_TOO_LARGE", status=413)


def validate_docx(path: Path) -> None:
    _validate_size(path)
    with path.open("rb") as handle:
        if handle.read(4) != b"PK\x03\x04":
            raise FormattingError("这不是有效的 .docx 文档。若文件是旧版 .doc，请使用 .doc 扩展名上传，或先在 Word 中另存为 .docx。", code="INVALID_SIGNATURE")
    if not is_zipfile(path):
        raise FormattingError("文件封装已损坏，无法作为 .docx 打开。", code="INVALID_ZIP")
    try:
        with ZipFile(path) as z:
            infos = z.infolist()
            if len(infos) > MAX_ZIP_MEMBERS:
                raise FormattingError("文档内部文件数量异常，无法安全处理。", code="UNSAFE_PACKAGE")
            total = sum(info.file_size for info in infos)
            if total > MAX_UNCOMPRESSED_BYTES:
                raise FormattingError("文档解压后体积过大，超过安全处理上限。", code="UNSAFE_PACKAGE")
            names = set(z.namelist())
            if "word/document.xml" not in names or "[Content_Types].xml" not in names:
                raise FormattingError("文件缺少 Word 正文结构，不是有效的论文 .docx。", code="INVALID_DOCX")
            if "word/vbaProject.bin" in names:
                raise FormattingError("检测到宏项目。为安全起见，本工具只接受不含宏的 .docx，请另存为普通 .docx 后上传。", code="MACROS_NOT_ALLOWED")
    except BadZipFile as exc:
        raise FormattingError("文件封装已损坏，无法作为 .docx 打开。", code="INVALID_ZIP") from exc


def validate_legacy_doc(path: Path) -> None:
    _validate_size(path)
    with path.open("rb") as handle:
        signature = handle.read(8)
    if signature != OLE_SIGNATURE:
        raise FormattingError("这不是有效的旧版 Word .doc 文档。若文件实际是 .docx，请使用正确扩展名上传。", code="INVALID_LEGACY_DOC")


def validate_input_document(path: Path, filename: str) -> str:
    ext = Path(filename).suffix.lower()
    if ext not in (".docx", ".doc"):
        raise FormattingError("仅支持 .docx 与旧版 .doc 两种 Word 文档，其他格式不会被读取或修改。", code="UNSUPPORTED_FILE_TYPE", status=415)
    if ext == ".doc":
        validate_legacy_doc(path)
    else:
        validate_docx(path)
    return ext


def safe_output_stem(filename: str) -> str:
    stem = Path(filename).stem or "论文"
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", stem).strip(" .")
    return stem[:80] or "论文"


def format_document(input_path: str | Path, output_path: str | Path, original_filename: str | None = None, *, refresh_toc: bool = True, write_report: str | Path | None = None, ruleset: dict | None = None, cover_template: str | Path | None = None, cover_name: str | None = None) -> dict:
    input_path = Path(input_path).resolve()
    output_path = Path(output_path).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    original_filename = original_filename or input_path.name
    ext = validate_input_document(input_path, original_filename)
    started = time.time()
    ruleset = ruleset or load_ruleset()
    working_path = input_path
    converted_path: Path | None = None
    if ext == ".doc":
        if not word_available():
            raise FormattingError("旧版 .doc 需要本机安装 Microsoft Word 才能只读转换。仅安装 WPS 时，请先用 WPS 打开并另存为 .docx 后上传；没有 Word 的电脑仍可正常排版 .docx。", code="LEGACY_DOC_REQUIRES_WORD")
        converted_path = output_path.parent / f".converted-{uuid.uuid4().hex}.docx"
        log.info("开始将旧版 .doc 转换为 .docx：%s", original_filename)
        conversion = convert_legacy_doc_with_word(input_path, converted_path)
        if not conversion.get("ok") or not converted_path.exists():
            try:
                converted_path.unlink(missing_ok=True)
            except OSError:
                pass
            reason = conversion.get("reason") or "Word 没有生成转换后的文档。"
            code = "LEGACY_DOC_REQUIRES_WORD" if not word_available() else "DOC_CONVERSION_FAILED"
            raise FormattingError(f"无法将旧版 .doc 转换为可排版的 .docx：{reason} 请用 Word 另存为 .docx 后重试。", code=code)
        try:
            validate_docx(converted_path)
        except FormattingError as exc:
            converted_path.unlink(missing_ok=True)
            raise FormattingError(f"旧版 .doc 转换结果无法读取：{exc.message}", code="DOC_CONVERSION_FAILED") from exc
        working_path = converted_path
    try:
        doc = Document(str(working_path))
    except (PackageNotFoundError, BadZipFile, KeyError, ValueError, OSError) as exc:
        if converted_path:
            converted_path.unlink(missing_ok=True)
        raise FormattingError("无法读取该 Word 文档，文件可能已损坏、被加密或不符合 Word 文档结构。", code="UNREADABLE_DOCX") from exc
    if converted_path:
        converted_path.unlink(missing_ok=True)
    cover_meta = prepare_reformatted_document(doc)
    try:
        model = analyze_document(doc)
    except Exception as exc:
        log.exception("解析文档结构失败")
        raise FormattingError("解析论文结构时失败，请检查文档是否包含异常对象后重试。", code="ANALYZE_FAILED", detail=str(exc)[:200]) from exc
    if cover_meta:
        for key, value in cover_meta.items():
            if not value:
                continue
            if key == "title":
                if not (model.metadata.get("title") or "").strip():
                    model.metadata["title"] = value
            else:
                model.metadata[key] = value
    if not model.body and not model.metadata.get("title") and model.cn_abstract is None and model.en_abstract is None:
        raise FormattingError("没有识别到可排版的论文内容。请上传包含题名、摘要或正文段落的 Word 文档。", code="EMPTY_DOCUMENT")
    citation_pattern = next(r for r in ruleset["rules"] if r["id"] == "body.citations")["spec"]["pattern"]
    renumber_citations_and_references(model, citation_pattern)

    result = DocumentFormatter(doc, model, ruleset, cover_template=cover_template, cover_name=cover_name).build()
    temp_output = output_path.with_name(output_path.name + ".part")
    try:
        result.document.save(str(temp_output))
    except Exception as exc:
        log.exception("保存排版文档失败")
        raise FormattingError("生成排版文档时失败，请稍后重试或换一篇文档。", code="SAVE_FAILED", detail=str(exc)[:200]) from exc
    toc_refresh: dict
    pages_info = {"resolved": 0, "total": len(result.toc_items), "missing": [i["title"] for i in result.toc_items]}
    if refresh_toc and word_available():
        os.replace(temp_output, output_path)
        toc_refresh = refresh_with_word(output_path)
        if toc_refresh.get("refreshed"):
            try:
                mapping = read_pageref_results(output_path)
                pages_info = apply_toc_pages(result.toc_items, mapping)
                if pages_info["resolved"] != pages_info["total"]:
                    toc_refresh["reason"] = f"仅解析到 {pages_info['resolved']}/{pages_info['total']} 条目录页码。"
            except Exception as exc:
                log.exception("读取目录域结果失败")
                toc_refresh["reason"] = f"读取目录域结果失败：{type(exc).__name__}"
    elif refresh_toc:
        # No Microsoft Word (e.g. Android/WPS): estimate page breaks with the
        # built-in layout engine and bake the results into the PAGEREF fields.
        try:
            page_map = paginate_docx(temp_output)
            mapping = page_map.get("bookmarks", {})
            updated = update_toc_field_pages(result.document, mapping)
            updated_output = temp_output.with_name(temp_output.name + ".toc")
            try:
                result.document.save(str(updated_output))
                os.replace(updated_output, temp_output)
            finally:
                updated_output.unlink(missing_ok=True)
            pages_info = apply_toc_pages(result.toc_items, mapping)
            resolved_all = pages_info["resolved"] == pages_info["total"] and updated == len(result.toc_items)
            toc_refresh = {
                "refreshed": bool(resolved_all),
                "engine": "内置分页引擎",
                "reason": "目录页码由内置分页引擎按模板版式计算。" if resolved_all else "内置分页未能解析全部目录条目，目录页码保留为待更新引用域。",
            }
            log.info("内置分页完成：解析 %s/%s 条目录页码，共 %s 页", pages_info["resolved"], pages_info["total"], page_map.get("total_pages"))
        except Exception as exc:
            log.exception("内置分页计算失败")
            toc_refresh = {"refreshed": False, "engine": None, "reason": f"内置分页未能计算目录页码（{type(exc).__name__}），目录页码保留为待更新引用域。"}
        os.replace(temp_output, output_path)
    else:
        os.replace(temp_output, output_path)
        toc_refresh = {"refreshed": False, "engine": None, "reason": "已按配置跳过自动域刷新，目录页码可能显示为占位值。"}
    for lockfile in output_path.parent.glob("~$" + output_path.name):
        try:
            lockfile.unlink()
        except OSError:
            pass
    if not output_path.exists():
        raise FormattingError("排版后的文档未能保存，请重试。", code="OUTPUT_MISSING", status=500)

    source_info = {"filename": original_filename, "format": "doc" if ext == ".doc" else "docx", "size_bytes": input_path.stat().st_size, "sha256": sha256_file(input_path)}
    output_info = {"filename": output_path.name, "size_bytes": output_path.stat().st_size, "sha256": sha256_file(output_path)}
    report = build_report(model, result, source_info, output_info, toc_refresh, ruleset)
    report["engine"]["duration_ms"] = int(round((time.time() - started) * 1000))
    report["toc"]["pages_resolved"] = pages_info["resolved"]
    report["toc"]["pages_total"] = pages_info["total"]
    report["toc"]["reason"] = toc_refresh.get("reason")
    stem = safe_output_stem(original_filename)
    if stem.endswith("_未排版原稿"):
        download_name = stem[: -len("_未排版原稿")] + "_一键排版成稿.docx"
    else:
        download_name = stem + "_已排版.docx"
    report["output"]["download_name"] = download_name
    if write_report:
        Path(write_report).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    log.info("排版完成：%s → %s，应用 %s 条，人工 %s 条，用时 %sms", original_filename, output_path.name, len(report["applied"]), len(report["manual"]), report["engine"]["duration_ms"])
    return report
