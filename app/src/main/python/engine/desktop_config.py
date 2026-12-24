from __future__ import annotations

import json
import logging
import os
import tempfile
import threading
import time
from logging.handlers import RotatingFileHandler
from pathlib import Path

from .paths import user_data_dir

APP_DISPLAY_NAME = "页律 · 论文一键排版"
APP_INTERNAL_NAME = "YeLvThesisFormatter"
ALLOWED_EXPORT_FORMATS = ("docx", "pdf")
log = logging.getLogger(__name__)


class ExportDirectoryError(ValueError):
    pass


def prepare_writable_directory(raw_path: str | os.PathLike) -> Path:
    """Create a directory if needed and prove that a temp file can be written and removed there."""
    if raw_path is None or not str(raw_path).strip():
        raise ExportDirectoryError("导出路径不能为空。")
    candidate = Path(os.path.expandvars(str(raw_path).strip())).expanduser()
    if not candidate.is_absolute():
        raise ExportDirectoryError("请选择完整的绝对路径作为导出目录。")
    try:
        candidate = candidate.resolve(strict=False)
    except OSError as exc:
        raise ExportDirectoryError(f"无法解析导出路径：{exc}") from exc
    if candidate.exists() and not candidate.is_dir():
        raise ExportDirectoryError("所选导出路径是一个文件，不是文件夹。")
    try:
        candidate.mkdir(parents=True, exist_ok=True)
        if not candidate.is_dir():
            raise ExportDirectoryError("所选导出路径无法作为文件夹使用。")
        fd, probe = tempfile.mkstemp(prefix=".yelv-write-check-", suffix=".tmp", dir=str(candidate))
        try:
            with os.fdopen(fd, "wb") as handle:
                handle.write(b"yelv-write-check")
                handle.flush()
                os.fsync(handle.fileno())
        finally:
            try:
                os.unlink(probe)
            except OSError:
                pass
    except ExportDirectoryError:
        raise
    except (OSError, PermissionError) as exc:
        raise ExportDirectoryError(f"该目录不可写或无法创建：{exc}") from exc
    return candidate


class DesktopSettings:
    """Per-user configuration, logs and transient jobs. Never stored inside the install directory."""

    def __init__(self, data_dir: str | Path | None = None):
        self._lock = threading.RLock()
        self.data_dir = Path(data_dir).expanduser().resolve() if data_dir else user_data_dir()
        self.config_dir = self.data_dir / "config"
        self.log_dir = self.data_dir / "logs"
        self.jobs_dir = self.data_dir / "jobs"
        self.temp_dir = self.data_dir / "temp"
        for folder in (self.data_dir, self.config_dir, self.log_dir, self.jobs_dir, self.temp_dir):
            folder.mkdir(parents=True, exist_ok=True)
        self.config_path = self.config_dir / "settings.json"
        self.log_path = self.log_dir / "app.log"
        self._export_dir = ""
        self._export_format = "docx"
        self.export_dir_fallback_reason: str | None = None
        self._load_or_initialize()

    def _default_export_dir(self) -> Path:
        home = Path.home()
        candidates = []
        override = os.environ.get("YELV_DEFAULT_EXPORT_DIR")
        if override:
            candidates.append(Path(override))
        candidates.extend([
            home / "Documents" / "页律排版导出",
            home / "Downloads" / "页律排版导出",
            self.data_dir / "exports",
        ])
        errors = []
        for candidate in candidates:
            try:
                return prepare_writable_directory(candidate)
            except ExportDirectoryError as exc:
                errors.append(str(exc))
        raise ExportDirectoryError("无法创建默认导出目录：" + "；".join(errors))

    def _load_or_initialize(self) -> None:
        raw = {}
        try:
            if self.config_path.is_file():
                raw = json.loads(self.config_path.read_text(encoding="utf-8"))
                if not isinstance(raw, dict):
                    raw = {}
        except Exception as exc:
            log.warning("读取配置失败，将使用默认设置：%s", exc)
            raw = {}
        fmt = raw.get("export_format", "docx")
        self._export_format = fmt if fmt in ALLOWED_EXPORT_FORMATS else "docx"
        stored_dir = raw.get("export_dir")
        chosen: Path | None = None
        if stored_dir:
            try:
                chosen = prepare_writable_directory(stored_dir)
            except ExportDirectoryError as exc:
                self.export_dir_fallback_reason = f"原导出目录不可用，已恢复默认目录：{exc}"
                log.warning(self.export_dir_fallback_reason)
        if chosen is None:
            chosen = self._default_export_dir()
        self._export_dir = str(chosen)
        self._write()
        if self.export_dir_fallback_reason:
            log.warning(self.export_dir_fallback_reason)

    def _write(self) -> None:
        payload = {"schema_version": 1, "export_dir": self._export_dir, "export_format": self._export_format}
        temp_path = self.config_path.with_suffix(".json.tmp")
        data = json.dumps(payload, ensure_ascii=False, indent=2)
        with self._lock:
            temp_path.write_text(data, encoding="utf-8")
            os.replace(temp_path, self.config_path)

    @property
    def export_dir(self) -> str:
        with self._lock:
            return self._export_dir

    @property
    def export_format(self) -> str:
        with self._lock:
            return self._export_format

    def snapshot(self) -> dict:
        with self._lock:
            return {"export_dir": self._export_dir, "export_format": self._export_format}

    def set_export_dir(self, raw_path: str | os.PathLike) -> str:
        resolved = prepare_writable_directory(raw_path)
        with self._lock:
            self._export_dir = str(resolved)
            self.export_dir_fallback_reason = None
            self._write()
        log.info("导出目录已更新：%s", resolved)
        return str(resolved)

    def set_export_format(self, fmt: str) -> str:
        if fmt not in ALLOWED_EXPORT_FORMATS:
            raise ValueError("导出格式仅支持 docx 或 pdf。")
        with self._lock:
            self._export_format = fmt
            self._write()
        log.info("默认导出格式已更新：%s", fmt)
        return fmt

    def info(self) -> dict:
        snap = self.snapshot()
        return {
            **snap,
            "data_dir": str(self.data_dir),
            "config_path": str(self.config_path),
            "log_path": str(self.log_path),
            "jobs_dir": str(self.jobs_dir),
            "temp_dir": str(self.temp_dir),
        }


def configure_logging(settings: DesktopSettings, *, console: bool = False) -> None:
    root = logging.getLogger()
    root.setLevel(logging.INFO)
    for handler in list(root.handlers):
        root.removeHandler(handler)
        try:
            handler.close()
        except Exception:
            pass
    formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s", datefmt="%Y-%m-%d %H:%M:%S")
    file_handler = RotatingFileHandler(settings.log_path, maxBytes=2 * 1024 * 1024, backupCount=4, encoding="utf-8")
    file_handler.setFormatter(formatter)
    file_handler.setLevel(logging.INFO)
    root.addHandler(file_handler)
    if console and sys_stderr_available():
        stream = logging.StreamHandler()
        stream.setFormatter(formatter)
        stream.setLevel(logging.INFO)
        root.addHandler(stream)
    logging.captureWarnings(True)
    logging.getLogger("werkzeug").setLevel(logging.INFO)


def sys_stderr_available() -> bool:
    import sys

    return sys.stderr is not None


def clear_directory_contents(folder: Path, *, keep: set[str] | None = None) -> int:
    """Remove stale transient job files; used for TTL cleanup and normal desktop shutdown."""
    keep = keep or set()
    removed = 0
    if not folder.is_dir():
        return removed
    for entry in list(folder.iterdir()):
        if entry.name in keep:
            continue
        try:
            if entry.is_dir() and not entry.is_symlink():
                import shutil

                shutil.rmtree(entry, ignore_errors=False)
            else:
                entry.unlink()
            removed += 1
        except OSError as exc:
            log.warning("清理临时文件失败 %s：%s", entry, exc)
    return removed


def clean_stale_temp(settings: DesktopSettings, max_age_seconds: float = 6 * 3600) -> int:
    removed = 0
    now = time.time()
    for folder in (settings.temp_dir, settings.jobs_dir):
        if not folder.is_dir():
            continue
        for entry in list(folder.iterdir()):
            try:
                if now - entry.stat().st_mtime <= max_age_seconds:
                    continue
                if entry.is_dir():
                    import shutil

                    shutil.rmtree(entry, ignore_errors=True)
                else:
                    entry.unlink()
                removed += 1
            except OSError:
                pass
    return removed
