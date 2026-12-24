from __future__ import annotations

import argparse
import html as html_lib
import json
import logging
import os
import re
import shutil
import sys
import gc
import io
import tempfile
import threading
import time
import uuid
from pathlib import Path

from flask import Flask, Response, jsonify, request, send_file, send_from_directory
from werkzeug.exceptions import RequestEntityTooLarge

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine.desktop_config import DesktopSettings, ExportDirectoryError, clear_directory_contents, configure_logging, prepare_writable_directory  # noqa: E402
from engine.paths import is_frozen, resource_root, user_data_dir  # noqa: E402
from engine.rules import public_rules_for_ui, public_rules_summary_for_ui  # noqa: E402
from engine.custom_templates import CustomTemplateStore, TemplateValidationError  # noqa: E402
from engine.layout_templates import LayoutTemplateError, LayoutTemplateStore, apply_layout_template, repair_docx  # noqa: E402

ENGINE_NAME = "页律论文排版引擎"
ENGINE_VERSION = "1.0.0"


def _word_available() -> bool:
    """Cheap Word probe: never import the heavy engine on non-Windows platforms."""
    if os.name != "nt" or os.environ.get("THESIS_DISABLE_WORD") == "1" or os.environ.get("YELV_FORCE_NO_WORD") == "1":
        return False
    try:
        from engine.toc_refresh import word_available
        return bool(word_available())
    except Exception:
        return False

RESOURCE_ROOT = resource_root()
WEB = RESOURCE_ROOT / "web"
SAMPLES = RESOURCE_ROOT / "samples"
if os.environ.get("THESIS_RUNTIME"):
    RUNTIME = Path(os.environ["THESIS_RUNTIME"]).expanduser().resolve()
elif is_frozen():
    RUNTIME = user_data_dir()
else:
    RUNTIME = ROOT / "runtime"
JOBS = RUNTIME / "jobs"
JOBS.mkdir(parents=True, exist_ok=True)
JOB_ID_RE = re.compile(r"^[0-9a-f]{32}$")
JOB_TTL_SECONDS = int(os.environ.get("THESIS_JOB_TTL_SECONDS", str(6 * 3600)))
SAMPLE_FILES = {
    "original": (SAMPLES / "示例论文_未排版原稿.docx", "示例论文_未排版原稿.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", True),
    "legacy": (SAMPLES / "示例论文_旧版原稿.doc", "示例论文_旧版原稿.doc", "application/msword", True),
    "final": (SAMPLES / "示例论文_一键排版成稿.docx", "示例论文_成稿_页律排版示例.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", True),
    "preview": (SAMPLES / "示例论文_成稿预览.pdf", "示例论文_成稿预览.pdf", "application/pdf", False),
    "report": (SAMPLES / "示例论文_排版报告.json", "示例论文_排版报告.json", "application/json; charset=utf-8", True),
}

app = Flask(__name__, static_folder=str(WEB / "static"), static_url_path="/static")
app.config["MAX_CONTENT_LENGTH"] = 26 * 1024 * 1024
app.config["JSON_AS_ASCII"] = False

# The desktop launcher injects its per-user settings and its native-UI bridge here.
DESKTOP_SETTINGS: DesktopSettings | None = None
DESKTOP_BRIDGE = None
_TASK_CONDITION = threading.Condition()
_ACTIVE_TASKS: dict[str, int] = {}
_TASK_SEQUENCE = 0
log = logging.getLogger(__name__)


def set_desktop_runtime(settings: DesktopSettings | None, bridge=None) -> None:
    global DESKTOP_SETTINGS, DESKTOP_BRIDGE
    DESKTOP_SETTINGS = settings
    DESKTOP_BRIDGE = bridge


def jobs_dir() -> Path:
    if DESKTOP_SETTINGS is not None:
        return DESKTOP_SETTINGS.jobs_dir
    return JOBS


_CUSTOM_STORE: CustomTemplateStore | None = None
_LAYOUT_STORE: LayoutTemplateStore | None = None


def custom_store() -> CustomTemplateStore:
    global _CUSTOM_STORE
    if _CUSTOM_STORE is None:
        _CUSTOM_STORE = CustomTemplateStore(RUNTIME)
    return _CUSTOM_STORE


def layout_store() -> LayoutTemplateStore:
    global _LAYOUT_STORE
    if _LAYOUT_STORE is None:
        _LAYOUT_STORE = LayoutTemplateStore(RUNTIME)
    return _LAYOUT_STORE


def _layout_error(exc: Exception):
    if isinstance(exc, LayoutTemplateError):
        return api_error(str(exc), "LAYOUT_INVALID", 400)
    log.exception("版式模板操作失败")
    return api_error("版式模板操作失败，请稍后重试。", "LAYOUT_FAILED", 500)


def _template_error(exc: Exception):
    if isinstance(exc, TemplateValidationError):
        return api_error(str(exc), "TEMPLATE_INVALID", 400)
    log.exception("自定义模板操作失败")
    return api_error("自定义模板操作失败，请稍后重试。", "TEMPLATE_FAILED", 500)


def _task_begin(label: str) -> int:
    global _TASK_SEQUENCE
    with _TASK_CONDITION:
        _TASK_SEQUENCE += 1
        token = _TASK_SEQUENCE
        _ACTIVE_TASKS[str(token)] = {"label": label, "started": time.time()}
        return token


def _task_end(token: int) -> None:
    with _TASK_CONDITION:
        _ACTIVE_TASKS.pop(str(token), None)
        _TASK_CONDITION.notify_all()


def active_task_count() -> int:
    with _TASK_CONDITION:
        return len(_ACTIVE_TASKS)


def active_task_labels() -> list[str]:
    with _TASK_CONDITION:
        return [item["label"] for item in _ACTIVE_TASKS.values()]


def wait_for_active_tasks(timeout: float = 20.0) -> bool:
    deadline = time.monotonic() + timeout
    with _TASK_CONDITION:
        while _ACTIVE_TASKS:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                return False
            _TASK_CONDITION.wait(timeout=min(remaining, 0.25))
    return True


def api_error(message: str, code: str, status: int, **extra):
    payload = {"ok": False, "error": {"code": code, "message": message, **extra}}
    return jsonify(payload), status


def json_object_body() -> dict | None:
    """Parse an optional JSON object request body; reject malformed or non-object bodies."""
    data = request.get_json(silent=True)
    if data is None:
        return {} if not request.get_data(cache=True) else None
    return data if isinstance(data, dict) else None


def cleanup_jobs(now: float | None = None) -> None:
    now = now or time.time()
    folder = jobs_dir()
    try:
        for entry in folder.iterdir():
            with _TASK_CONDITION:
                if entry.name in _ACTIVE_TASKS or any(item.get("job_id") == entry.name for item in _ACTIVE_TASKS.values()):
                    continue
            if entry.is_dir() and now - entry.stat().st_mtime > JOB_TTL_SECONDS:
                shutil.rmtree(entry, ignore_errors=True)
                log.info("清理过期任务目录：%s", entry.name)
    except OSError as exc:
        log.warning("清理过期任务失败：%s", exc)


@app.after_request
def security_headers(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("Referrer-Policy", "same-origin")
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    response.headers.setdefault("Permissions-Policy", "camera=(), microphone=(), geolocation=()")
    if request.path.startswith("/api/"):
        response.headers["Cache-Control"] = "no-store"
    return response


@app.get("/")
def index():
    response = send_from_directory(str(WEB), "index.html")
    response.headers["Cache-Control"] = "no-cache"
    return response


@app.get("/assets/<path:filename>")
def assets(filename: str):
    return send_from_directory(str(WEB / "assets"), filename, max_age=86400)


@app.get("/favicon.ico")
def favicon():
    return send_from_directory(str(WEB / "assets"), "jishou-emblem.png", mimetype="image/png")


@app.get("/license")
def license_page():
    try:
        license_text = (RESOURCE_ROOT / "LICENSE").read_text(encoding="utf-8")
    except OSError:
        license_text = "MIT License\n\nLICENSE 文件未找到。"
    page = (WEB / "license.html").read_text(encoding="utf-8")
    page = page.replace("{{LICENSE_TEXT}}", html_lib.escape(license_text))
    response = Response(page, mimetype="text/html")
    response.headers["Cache-Control"] = "no-cache"
    return response


@app.get("/api/health")
def health():
    return jsonify({"ok": True, "engine": ENGINE_NAME, "version": ENGINE_VERSION, "word_automation": _word_available(), "desktop": DESKTOP_SETTINGS is not None, "active_tasks": active_task_count(), "status": "ready"})


@app.get("/api/rules")
def rules():
    return jsonify({"ok": True, "ruleset": public_rules_for_ui()})


@app.get("/api/rules/summary")
def rules_summary():
    return jsonify({"ok": True, "ruleset": public_rules_summary_for_ui()})


@app.get("/rules")
def rules_page():
    return send_from_directory(str(WEB), "rules.html", max_age=0)


@app.get("/api/custom/meta")
def custom_meta():
    try:
        meta = custom_store().meta()
        return jsonify({"ok": True, **meta})
    except Exception as exc:
        return _template_error(exc)


@app.get("/api/custom/summary")
def custom_summary():
    try:
        summary = custom_store().summary()
        return jsonify({"ok": True, **summary})
    except Exception as exc:
        return _template_error(exc)


@app.get("/api/layout/summary")
def layout_summary():
    try:
        summary = layout_store().summary()
        return jsonify({"ok": True, **summary})
    except Exception as exc:
        return _layout_error(exc)


@app.post("/api/layout/import")
def layout_import():
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return api_error("请选择一份表格/表单类 Word 模板（.docx 或 .doc）。", "MISSING_FILE", 400)
    original_name = Path(upload.filename.replace("\\", "/")).name
    if Path(original_name).suffix.lower() not in (".docx", ".doc"):
        return api_error("版式模板只支持 .docx 或旧版 .doc 模板文档。", "UNSUPPORTED_FILE_TYPE", 415)
    name = request.form.get("name")
    token = _task_begin("导入版式模板：" + original_name)
    try:
        with tempfile.TemporaryDirectory(prefix="yelv-layout-") as tmp:
            input_path = Path(tmp) / "layout.docx"
            upload.save(str(input_path))
            template, warnings = layout_store().import_file(input_path, original_name, name)
        active = layout_store().set_active(template["id"])
        try:
            custom_store().set_active(None)
        except Exception as exc:
            log.warning("清除规则模板激活状态失败：%s", exc)
        return jsonify({"ok": True, "template": template, "warnings": warnings, "active": active})
    except Exception as exc:
        if isinstance(exc, LayoutTemplateError):
            return api_error(str(exc), "LAYOUT_INVALID", 400)
        log.exception("版式模板导入失败：%s", original_name)
        detail = f"{type(exc).__name__}: {str(exc)}".strip()
        if len(detail) > 180:
            detail = detail[:177] + "…"
        return api_error(f"没能导入这份版式模板。（诊断：{detail}）", "LAYOUT_IMPORT_FAILED", 500)
    finally:
        _task_end(token)


@app.post("/api/layout/active")
def layout_active():
    data = json_object_body()
    if data is None:
        return api_error("请求体必须是 JSON 对象", "LAYOUT_INVALID", 400)
    template_id = data.get("id")
    if template_id in (None, ""):
        template_id = None
    elif not isinstance(template_id, str):
        return api_error("版式模板 ID 格式不正确", "LAYOUT_INVALID", 400)
    try:
        active = layout_store().set_active(template_id)
        try:
            custom_store().set_active(None)
        except Exception as exc:
            log.warning("清除规则模板激活状态失败：%s", exc)
        return jsonify({"ok": True, "active": active})
    except Exception as exc:
        return _layout_error(exc)


@app.delete("/api/layout/templates/<template_id>")
def layout_delete(template_id: str):
    try:
        layout_store().delete(template_id)
        return jsonify({"ok": True, "active": layout_store().summary().get("active")})
    except Exception as exc:
        return _layout_error(exc)


@app.post("/api/custom/templates")
def custom_create():
    data = json_object_body()
    if data is None:
        return api_error("请求体必须是 JSON 对象", "TEMPLATE_INVALID", 400)
    try:
        template = custom_store().create(data.get("name"))
        return jsonify({"ok": True, "template": template})
    except Exception as exc:
        return _template_error(exc)


@app.put("/api/custom/templates/<template_id>")
def custom_save(template_id: str):
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return api_error("模板数据格式不正确", "TEMPLATE_INVALID", 400)
    try:
        template = custom_store().save(template_id, data)
        return jsonify({"ok": True, "template": template})
    except Exception as exc:
        return _template_error(exc)


@app.post("/api/custom/templates/<template_id>/duplicate")
def custom_duplicate(template_id: str):
    data = json_object_body()
    if data is None:
        return api_error("请求体必须是 JSON 对象", "TEMPLATE_INVALID", 400)
    try:
        template = custom_store().duplicate(template_id, data.get("name"))
        return jsonify({"ok": True, "template": template})
    except Exception as exc:
        return _template_error(exc)


@app.delete("/api/custom/templates/<template_id>")
def custom_delete(template_id: str):
    try:
        custom_store().delete(template_id)
        return jsonify({"ok": True, "active": custom_store().meta().get("active")})
    except Exception as exc:
        return _template_error(exc)


@app.post("/api/custom/templates/<template_id>/reset")
def custom_reset(template_id: str):
    try:
        template = custom_store().reset(template_id)
        return jsonify({"ok": True, "template": template})
    except Exception as exc:
        return _template_error(exc)


@app.post("/api/custom/active")
def custom_active():
    data = json_object_body()
    if data is None:
        return api_error("请求体必须是 JSON 对象", "TEMPLATE_INVALID", 400)
    template_id = data.get("id")
    if template_id in (None, ""):
        template_id = None
    elif not isinstance(template_id, str):
        return api_error("模板 ID 格式不正确", "TEMPLATE_INVALID", 400)
    try:
        active = custom_store().set_active(template_id)
        layout_store().set_active(None)
        return jsonify({"ok": True, "active": active})
    except Exception as exc:
        return _template_error(exc)


@app.post("/api/custom/import")
def custom_import():
    upload = request.files.get("file")
    try:
        if upload is not None:
            data = upload.read(400 * 1024 + 1)
            if len(data) > 400 * 1024:
                return api_error("规则包文件过大（最多 400 KB）", "TEMPLATE_INVALID", 400)
            try:
                payload = json.loads(data.decode("utf-8-sig"))
            except (UnicodeDecodeError, json.JSONDecodeError) as exc:
                return api_error(f"规则包不是有效的 UTF-8 JSON 文件：{exc}", "TEMPLATE_INVALID", 400)
        else:
            payload = request.get_json(silent=True)
            if payload is None:
                return api_error("请选择要导入的 .json 规则包", "TEMPLATE_INVALID", 400)
        template = custom_store().import_payload(payload)
        warning = None
        if template.get("base_ruleset_version") and template["base_ruleset_version"] != custom_store().builtin.get("version"):
            warning = f"规则包基于规则版本 {template['base_ruleset_version']}，当前为 {custom_store().builtin.get('version')}；可导入的参数已按当前版本校验，未覆盖项沿用当前内置默认值。"
        return jsonify({"ok": True, "template": template, "warning": warning})
    except Exception as exc:
        if isinstance(exc, TemplateValidationError):
            return api_error(str(exc), "TEMPLATE_INVALID", 400)
        return _template_error(exc)


@app.post("/api/custom/infer")
def custom_infer():
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return api_error("请选择一份范文或模板文档（.docx 或 .doc）。", "MISSING_FILE", 400)
    original_name = Path(upload.filename.replace("\\", "/")).name
    ext = Path(original_name).suffix.lower()
    if ext not in (".docx", ".doc"):
        return api_error("仅支持 .docx 或旧版 .doc 范文/模板文档。", "UNSUPPORTED_FILE_TYPE", 415)
    token = _task_begin("识别范文：" + original_name)
    try:
        from engine.template_infer import TemplateInferenceError, infer_template
        with tempfile.TemporaryDirectory(prefix="yelv-infer-") as tmp:
            input_path = Path(tmp) / ("input" + ext)
            upload.save(str(input_path))
            try:
                result = infer_template(input_path, original_name, custom_store().builtin)
            except TemplateInferenceError as exc:
                return api_error(str(exc), "TEMPLATE_INFER_FAILED", 400)
        return jsonify({"ok": True, **result})
    except Exception as exc:
        log.exception("范文模板识别失败：%s", original_name)
        detail = f"{type(exc).__name__}: {str(exc)}".strip()
        if len(detail) > 180:
            detail = detail[:177] + "…"
        return api_error(f"没能识别这份范文的版式，请确认文档可以正常打开后重试。（诊断：{detail}）", "TEMPLATE_INFER_FAILED", 500)
    finally:
        _task_end(token)


@app.get("/api/custom/export/<template_id>")
def custom_export(template_id: str):
    try:
        payload, filename = custom_store().export_payload(template_id)
    except Exception as exc:
        return _template_error(exc)
    data = json.dumps(payload, ensure_ascii=False, indent=2) + "\n"
    return send_file(io.BytesIO(data.encode("utf-8")), mimetype="application/json", as_attachment=True, download_name=filename, max_age=0)


@app.post("/api/format")
def format_route():
    from engine import format_document
    from engine.errors import FormattingError

    cleanup_jobs()
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return api_error("请选择一个 Word 论文文件（.docx 或 .doc）后再开始排版。", "MISSING_FILE", 400)
    original_name = Path(upload.filename.replace("\\", "/")).name
    ext = Path(original_name).suffix.lower()
    if ext not in (".docx", ".doc"):
        return api_error("仅支持 .docx 与旧版 .doc 两种 Word 文档。为保护原文件，其他格式不会被读取或修改。", "UNSUPPORTED_FILE_TYPE", 415)
    active_layout = layout_store().active_template()
    job_id = uuid.uuid4().hex
    job_dir = jobs_dir() / job_id
    job_dir.mkdir(parents=True, exist_ok=False)
    input_path = job_dir / ("input" + ext)
    output_path = job_dir / "formatted.docx"
    token = _task_begin(("套版：" if active_layout else "排版：") + original_name)
    try:
        with _TASK_CONDITION:
            _ACTIVE_TASKS[str(token)]["job_id"] = job_id
        upload.save(str(input_path))
        log.info("收到%s任务 %s：%s（%s 字节）", "套版" if active_layout else "排版", job_id[:8], original_name, input_path.stat().st_size)
        if active_layout:
            report = apply_layout_template(active_layout, layout_store().template_path(active_layout["id"]), input_path, output_path, original_name)
            (job_dir / "report.json").write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")
        else:
            ruleset = custom_store().merged_ruleset()
            report = format_document(input_path, output_path, original_name, refresh_toc=True, write_report=job_dir / "report.json", ruleset=ruleset)
            try:
                (job_dir / "ruleset.json").write_text(json.dumps(ruleset, ensure_ascii=False), encoding="utf-8")
            except OSError as exc:
                log.warning("保存本次规则快照失败 %s：%s", job_id[:8], exc)
        try:
            input_path.unlink()
        except OSError:
            pass
        return jsonify({
            "ok": True,
            "job_id": job_id,
            "report": report,
            "download_url": f"/api/download/{job_id}",
            "pdf_url": (None if active_layout else (f"/api/pdf/{job_id}" if os.environ.get("YELV_PDF_DOWNLOAD") == "1" else None)),
            "desktop_export_available": DESKTOP_SETTINGS is not None,
        })
    except FormattingError as exc:
        log.warning("排版任务被拒绝/失败 %s：%s - %s", job_id[:8], exc.code, exc.message)
        shutil.rmtree(job_dir, ignore_errors=True)
        extra = {"detail": exc.detail} if exc.detail else {}
        return api_error(exc.message, exc.code, exc.status, **extra)
    except Exception as exc:
        log.exception("排版任务出现未处理异常 %s", job_id[:8])
        shutil.rmtree(job_dir, ignore_errors=True)
        detail = f"{type(exc).__name__}: {str(exc)}".strip()
        if len(detail) > 180:
            detail = detail[:177] + "…"
        return api_error(
            f"排版时遇到意外错误，文档没有被修改。请稍后重试。（诊断：{detail}）",
            "INTERNAL_ERROR", 500, detail=detail,
        )
    finally:
        _task_end(token)
        gc.collect()


def _job_file(job_id: str) -> Path | None:
    if not JOB_ID_RE.fullmatch(job_id):
        return None
    base = jobs_dir().resolve()
    path = base / job_id / "formatted.docx"
    try:
        path.resolve().relative_to(base)
    except (ValueError, OSError):
        return None
    return path if path.is_file() else None


def _job_result_payload(job_id: str) -> dict | None:
    path = _job_file(job_id)
    if path is None:
        return None
    try:
        report = json.loads((path.parent / "report.json").read_text(encoding="utf-8"))
    except Exception:
        return None
    if not isinstance(report, dict):
        return None
    return {
        "job_id": job_id,
        "report": report,
        "download_url": f"/api/download/{job_id}",
        "pdf_url": (f"/api/pdf/{job_id}" if os.environ.get("YELV_PDF_DOWNLOAD") == "1" else None),
    }


@app.get("/api/result/<job_id>")
def job_result(job_id: str):
    payload = _job_result_payload(job_id)
    if payload is None:
        return api_error("排版结果已失效或已过期清理。请重新上传排版。", "JOB_NOT_FOUND", 404)
    return jsonify({"ok": True, **payload})


@app.get("/api/pdf/<job_id>")
def download_pdf(job_id: str):
    path = _job_file(job_id)
    if path is None:
        return api_error("PDF 文件已失效或已过期清理。请重新上传排版。", "JOB_NOT_FOUND", 404)
    report_path = path.parent / "report.json"
    try:
        report = json.loads(report_path.read_text(encoding="utf-8"))
    except Exception:
        report = {}
    if report.get("layout"):
        return api_error("版式模板第一版只支持输出 DOCX，PDF 暂不可用。", "PDF_NOT_SUPPORTED", 400)
    pdf_path = path.parent / "formatted.pdf"
    ruleset = None
    try:
        snapshot = path.parent / "ruleset.json"
        if snapshot.is_file():
            loaded = json.loads(snapshot.read_text(encoding="utf-8"))
            if isinstance(loaded, dict) and loaded.get("rules"):
                ruleset = loaded
    except Exception as exc:
        log.warning("读取本次规则快照失败 %s：%s", job_id[:8], exc)
    try:
        if not pdf_path.is_file() or pdf_path.stat().st_mtime < path.stat().st_mtime:
            from engine.pdf_render import render_pdf
            info = render_pdf(path, report.get("toc", {}).get("entries", []), pdf_path, ruleset=ruleset)
            log.info("PDF 生成完成 %s：%s 页（成稿 %s 页）", job_id[:8], info.get("pdf_pages"), info.get("document_pages"))
        name = report.get("output", {}).get("download_name") or "论文_已排版.docx"
        name = Path(name).with_suffix(".pdf").name
        return send_file(str(pdf_path), as_attachment=True, download_name=name, mimetype="application/pdf", max_age=0)
    except Exception as exc:
        log.exception("生成 PDF 失败 %s", job_id[:8])
        detail = f"{type(exc).__name__}: {str(exc)[:140]}"
        return api_error("生成 PDF 失败，请确认手机系统字体完整后重试，或先下载 DOCX。", "PDF_FAILED", 500, detail=detail)


@app.get("/api/download/<job_id>")
def download(job_id: str):
    path = _job_file(job_id)
    if path is None:
        return api_error("下载链接已失效，文件可能已过期清理。请重新上传排版。", "JOB_NOT_FOUND", 404)
    try:
        report = json.loads((path.parent / "report.json").read_text(encoding="utf-8"))
        name = report.get("output", {}).get("download_name") or "论文_已排版.docx"
    except Exception:
        name = "论文_已排版.docx"
    return send_file(str(path), as_attachment=True, download_name=name, mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document", max_age=0)


def _unique_destination(folder: Path, filename: str) -> Path:
    candidate = folder / filename
    if not candidate.exists():
        return candidate
    stem, suffix = Path(filename).stem, Path(filename).suffix
    for index in range(2, 10000):
        candidate = folder / f"{stem} ({index}){suffix}"
        if not candidate.exists():
            return candidate
    return folder / f"{stem}-{uuid.uuid4().hex[:8]}{suffix}"


def _save_job_docx(job_docx: Path, target: Path) -> None:
    temp = target.with_name("." + target.name + f".{uuid.uuid4().hex[:8]}.part")
    try:
        shutil.copyfile(job_docx, temp)
        if temp.stat().st_size != job_docx.stat().st_size:
            raise OSError("写入的字节数与成稿不一致")
        os.replace(temp, target)
    finally:
        temp.unlink(missing_ok=True)


@app.post("/api/export/<job_id>")
def export_to_desktop_folder(job_id: str):
    settings = DESKTOP_SETTINGS
    if settings is None:
        return api_error("直接导出到文件夹仅在桌面版中可用；网页版请使用下载按钮。", "DESKTOP_ONLY", 400)
    job_docx = _job_file(job_id)
    if job_docx is None:
        return api_error("成稿已过期或不存在，请重新排版后再导出。", "JOB_NOT_FOUND", 404)
    data = json_object_body()
    if data is None:
        return api_error("请求体必须是 JSON 对象", "INVALID_REQUEST", 400)
    requested = str(data.get("format") or settings.export_format).lower()
    if requested not in ("docx", "pdf"):
        return api_error("导出格式仅支持 docx 或 pdf。", "INVALID_EXPORT_FORMAT", 400)
    try:
        report = json.loads((job_docx.parent / "report.json").read_text(encoding="utf-8"))
        docx_name = report.get("output", {}).get("download_name") or "论文_已排版.docx"
    except Exception:
        docx_name = "论文_已排版.docx"
    stem = Path(docx_name).stem
    token = _task_begin("导出：" + stem)
    temp_pdf: Path | None = None
    try:
        export_dir = prepare_writable_directory(settings.export_dir)
        actual_format = requested
        warning = None
        if requested == "pdf":
            target = _unique_destination(export_dir, stem + ".pdf")
            pdf_ok = False
            if _word_available():
                from engine.toc_refresh import export_pdf_with_word
                temp_pdf = target.with_name(f".{stem}.{uuid.uuid4().hex[:8]}.exporting.pdf")
                outcome = export_pdf_with_word(job_docx, temp_pdf)
                if outcome.get("ok") and temp_pdf.is_file() and temp_pdf.stat().st_size > 1000:
                    try:
                        os.replace(temp_pdf, target)
                        pdf_ok = True
                    except OSError as exc:
                        log.exception("保存导出的 PDF 失败")
                        outcome = {"reason": f"保存 PDF 失败：{exc}"}
                if not pdf_ok:
                    warning = outcome.get("reason") or "PDF 导出未生成有效文件。"
            else:
                warning = "当前设备未检测到可用的 Microsoft Word，PDF 导出不可用。"
            if not pdf_ok:
                fallback_reason = warning
                actual_format = "docx"
                target = _unique_destination(export_dir, stem + ".docx")
                _save_job_docx(job_docx, target)
                warning = f"{fallback_reason} 已改为导出可编辑的 DOCX 成稿；你可以打开成稿后按 Ctrl+A、F9 更新目录，再另存为 PDF。"
                log.warning("PDF 导出回退为 DOCX：%s", fallback_reason)
        else:
            target = _unique_destination(export_dir, stem + ".docx")
            _save_job_docx(job_docx, target)
        log.info("成稿导出成功 job=%s format=%s → %s", job_id[:8], actual_format, target)
        payload = {
            "ok": True, "saved_path": str(target), "filename": target.name, "directory": str(export_dir), "requested_format": requested,
            "actual_format": actual_format, "fallback": bool(warning), "size_bytes": target.stat().st_size, "warning": warning,
        }
        return jsonify(payload)
    except ExportDirectoryError as exc:
        log.warning("导出目录不可用：%s", exc)
        return api_error(str(exc), "EXPORT_DIR_NOT_WRITABLE", 422)
    except OSError as exc:
        log.exception("导出到目录失败 job=%s", job_id[:8])
        return api_error(f"无法写入导出目录，请确认磁盘空间、权限或重新选择可写文件夹：{exc}", "EXPORT_WRITE_FAILED", 500)
    except Exception:
        log.exception("导出时发生未处理异常 job=%s", job_id[:8])
        return api_error("导出时发生意外错误，请检查导出目录后重试。", "EXPORT_FAILED", 500)
    finally:
        if temp_pdf is not None:
            try:
                temp_pdf.unlink(missing_ok=True)
                temp_pdf.with_name("~$" + temp_pdf.name).unlink(missing_ok=True)
            except OSError:
                pass
        _task_end(token)


def _desktop_payload(extra: dict | None = None):
    settings = DESKTOP_SETTINGS
    if settings is None:
        return {"ok": True, "desktop": False, "version": ENGINE_VERSION, "word_automation": _word_available()}
    info = {"ok": True, "desktop": True, "app_name": "页律 · 论文一键排版", "version": ENGINE_VERSION, "word_automation": _word_available(), **settings.info()}
    if extra:
        info.update(extra)
    return info


@app.get("/api/desktop/info")
def desktop_info():
    return jsonify(_desktop_payload())


@app.post("/api/desktop/config")
def desktop_config():
    settings = DESKTOP_SETTINGS
    if settings is None:
        return api_error("当前是浏览器开发模式，没有桌面配置。", "DESKTOP_ONLY", 400)
    data = json_object_body()
    if data is None:
        return api_error("请求体必须是 JSON 对象", "INVALID_REQUEST", 400)
    try:
        if "export_format" in data:
            fmt = str(data.get("export_format") or "").lower()
            if fmt not in ("docx", "pdf"):
                return api_error("导出格式仅支持 docx 或 pdf。", "INVALID_EXPORT_FORMAT", 400)
            if fmt == "pdf" and not _word_available():
                return api_error("当前设备未检测到可用的 Microsoft Word，暂时不能选择 PDF 导出；仍可导出 DOCX 成稿。", "PDF_EXPORT_UNAVAILABLE", 409)
            settings.set_export_format(fmt)
        if "export_dir" in data:
            try:
                settings.set_export_dir(str(data.get("export_dir") or ""))
            except ExportDirectoryError as exc:
                return api_error(str(exc), "EXPORT_DIR_NOT_WRITABLE", 422)
    except ValueError as exc:
        return api_error(str(exc), "INVALID_CONFIG", 400)
    return jsonify(_desktop_payload())


@app.post("/api/desktop/choose-folder")
def desktop_choose_folder():
    settings = DESKTOP_SETTINGS
    bridge = DESKTOP_BRIDGE
    if settings is None or bridge is None:
        return api_error("文件夹选择对话框只在桌面程序中可用。", "DESKTOP_ONLY", 400)
    try:
        chosen = bridge.choose_folder()
    except ExportDirectoryError as exc:
        return api_error(str(exc), "EXPORT_DIR_NOT_WRITABLE", 422)
    except Exception as exc:
        log.exception("打开文件夹选择对话框失败")
        return api_error(f"无法打开文件夹选择对话框：{exc}", "FOLDER_DIALOG_FAILED", 500)
    if not chosen:
        return jsonify(_desktop_payload({"cancelled": True}))
    try:
        settings.set_export_dir(chosen)
    except ExportDirectoryError as exc:
        return api_error(str(exc), "EXPORT_DIR_NOT_WRITABLE", 422)
    return jsonify(_desktop_payload({"cancelled": False}))


@app.post("/api/desktop/open-folder")
def desktop_open_folder():
    settings = DESKTOP_SETTINGS
    if settings is None:
        return api_error("打开导出文件夹仅在桌面程序中可用。", "DESKTOP_ONLY", 400)
    if os.name != "nt":
        return api_error("当前系统不支持资源管理器打开文件夹。", "UNSUPPORTED_OS", 400)
    try:
        target = prepare_writable_directory(settings.export_dir)
        os.startfile(str(target))  # type: ignore[attr-defined]
        return jsonify({"ok": True, "directory": str(target)})
    except (OSError, ExportDirectoryError) as exc:
        log.warning("打开导出文件夹失败：%s", exc)
        return api_error(f"无法打开导出文件夹：{exc}", "OPEN_FOLDER_FAILED", 500)


@app.post("/api/desktop/shutdown")
def desktop_shutdown():
    bridge = DESKTOP_BRIDGE
    if DESKTOP_SETTINGS is None or bridge is None:
        return api_error("退出桌面程序仅在桌面版中可用。", "DESKTOP_ONLY", 400)

    def delayed_shutdown():
        time.sleep(0.35)
        try:
            bridge.request_shutdown("web")
        except Exception:
            log.exception("网页请求退出失败")

    threading.Thread(target=delayed_shutdown, name="yelv-requested-shutdown", daemon=True).start()
    return jsonify({"ok": True, "message": "程序正在安全退出。"})


@app.get("/api/samples/<kind>")
def sample(kind: str):
    if kind not in SAMPLE_FILES:
        return api_error("示例资源不存在。", "SAMPLE_NOT_FOUND", 404)
    path, name, mimetype, attachment = SAMPLE_FILES[kind]
    if not path.is_file():
        return api_error("示例文件尚未生成。", "SAMPLE_NOT_FOUND", 404)
    return send_file(str(path), as_attachment=attachment, download_name=name, mimetype=mimetype, max_age=0)


@app.errorhandler(RequestEntityTooLarge)
def payload_too_large(_error):
    if request.path.startswith("/api/"):
        return api_error("文件超过 25 MB 上限，请压缩文档中的图片或拆分后再上传。", "FILE_TOO_LARGE", 413)
    return "Payload too large", 413


@app.errorhandler(404)
def not_found(_error):
    if request.path.startswith("/api/download/"):
        return api_error("下载链接已失效，文件可能已过期清理。请重新上传排版。", "JOB_NOT_FOUND", 404)
    if request.path.startswith("/api/"):
        return api_error("请求的接口或资源不存在。", "NOT_FOUND", 404)
    return send_from_directory(str(WEB), "index.html"), 404


@app.errorhandler(500)
def internal_error(_error):
    log.exception("请求出现未处理的服务端错误：%s", request.path)
    if request.path.startswith("/api/"):
        exc = getattr(_error, "original_exception", None)
        detail = f"{type(exc).__name__}: {str(exc)}".strip() if exc is not None else ""
        if len(detail) > 180:
            detail = detail[:177] + "…"
        message = "本机排版服务遇到意外错误，请稍后重试。" + (f"（诊断：{detail}）" if detail else "")
        return api_error(message, "INTERNAL_ERROR", 500)
    return "Internal server error", 500


def _configure_dev_logging():
    if not logging.getLogger().handlers:
        logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(name)s: %(message)s", datefmt="%Y-%m-%d %H:%M:%S")


def main():
    parser = argparse.ArgumentParser(description="页律 · 论文一键排版（浏览器开发模式）")
    parser.add_argument("--host", default=os.environ.get("THESIS_HOST", "127.0.0.1"))
    parser.add_argument("--port", type=int, default=int(os.environ.get("THESIS_PORT", "5080")))
    args = parser.parse_args()
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass
    _configure_dev_logging()
    print("=" * 62)
    print(f"  页律 · 论文一键排版  v{ENGINE_VERSION}（浏览器开发模式）")
    print(f"  访问地址: http://{args.host}:{args.port}")
    print(f"  规则引擎: 已加载内置商学院论文规范 | Word 支持: {'可用' if _word_available() else '不可用（将回退提示）'}")
    print("  需要安装版/自定义导出目录请使用打包后的桌面程序；按 Ctrl+C 停止服务")
    print("=" * 62)
    app.run(host=args.host, port=args.port, debug=False, threaded=True, use_reloader=False)


if __name__ == "__main__":
    main()
