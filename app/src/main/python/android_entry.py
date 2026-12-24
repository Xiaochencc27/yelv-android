from __future__ import annotations

import os
import threading
from pathlib import Path

_server = None


def start(resource_root: str, runtime_dir: str) -> int:
    global _server
    os.environ["YELV_RESOURCE_ROOT"] = str(Path(resource_root).resolve())
    os.environ["THESIS_RUNTIME"] = str(Path(runtime_dir).resolve())
    os.environ["THESIS_DISABLE_WORD"] = "1"
    os.environ["YELV_PDF_DOWNLOAD"] = "1"

    from werkzeug.serving import make_server

    from app import app

    _server = make_server("127.0.0.1", 0, app, threaded=True)
    thread = threading.Thread(target=_server.serve_forever, name="yelv-http", daemon=True)
    thread.start()
    return int(_server.server_port)


def stop() -> None:
    global _server
    if _server is not None:
        _server.shutdown()
        _server = None
