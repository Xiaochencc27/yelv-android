from __future__ import annotations

import json
from collections import Counter
from copy import deepcopy
from functools import lru_cache
from pathlib import Path

from .paths import resource_root

ROOT = resource_root()
RULES_PATH = ROOT / "rules" / "thesis_rules.json"


@lru_cache(maxsize=1)
def load_ruleset() -> dict:
    data = json.loads(RULES_PATH.read_text(encoding="utf-8"))
    ids = [r["id"] for r in data["rules"]]
    if len(ids) != len(set(ids)):
        raise ValueError("duplicate rule id in built-in ruleset")
    return data


def rule_map() -> dict:
    return {r["id"]: r for r in load_ruleset()["rules"]}


def rule(rule_id: str) -> dict:
    return rule_map()[rule_id]


def public_ruleset() -> dict:
    return deepcopy(load_ruleset())


def public_rules_summary_for_ui(ruleset: dict | None = None) -> dict:
    ruleset = ruleset or load_ruleset()
    cats = ruleset["categories"]
    counts = Counter(r["category"] for r in ruleset["rules"])
    auto = Counter(r["category"] for r in ruleset["rules"] if r["automation"] in ("automatic", "validate"))
    return {
        "title": ruleset["title"], "short_title": ruleset["short_title"], "version": ruleset["version"],
        "source": {"file_name": ruleset["source"]["file_name"], "format": ruleset["source"]["format"], "sha256": ruleset["source"]["sha256"]},
        "total": len(ruleset["rules"]),
        "categories": [{"id": c["id"], "name": c["name"], "index": c["index"], "count": counts[c["id"]], "automatic": auto[c["id"]]} for c in cats],
    }


def public_rules_for_ui(ruleset: dict | None = None) -> dict:
    ruleset = ruleset or load_ruleset()
    data = public_rules_summary_for_ui(ruleset)
    data["rules"] = [{k: r.get(k) for k in ("id", "category", "title", "statement", "automation", "when")} for r in ruleset["rules"]]
    return data
