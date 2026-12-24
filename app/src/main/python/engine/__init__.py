from __future__ import annotations

__all__ = ["ENGINE_NAME", "ENGINE_VERSION", "format_document"]


def __getattr__(name: str):
    if name in __all__:
        from . import service
        return getattr(service, name)
    raise AttributeError(name)
