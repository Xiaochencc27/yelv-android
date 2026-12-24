from __future__ import annotations

import os
import sys
from pathlib import Path


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def resource_root() -> Path:
    """Read-only application resources, both in a source checkout and in a PyInstaller bundle."""
    override = os.environ.get("YELV_RESOURCE_ROOT") or os.environ.get("THESIS_RESOURCE_ROOT")
    if override:
        return Path(override).expanduser().resolve()
    if is_frozen():
        bundle = getattr(sys, "_MEIPASS", None)
        if bundle:
            return Path(bundle)
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def user_data_dir() -> Path:
    """Per-user writable application data directory (never the installation directory)."""
    override = os.environ.get("YELV_DATA_DIR") or os.environ.get("THESIS_DATA_DIR")
    if override:
        return Path(override).expanduser().resolve()
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA")
        if not base:
            base = str(Path.home() / "AppData" / "Local")
        return Path(base) / "YeLvThesisFormatter"
    base = os.environ.get("XDG_DATA_HOME")
    if base:
        return Path(base) / "yelv-thesis-formatter"
    return Path.home() / ".local" / "share" / "yelv-thesis-formatter"
