"""Renumber in-text citations and the reference list by first citation order."""
from __future__ import annotations

import re
import unicodedata

_REF_LABEL_RE = re.compile(
    r"^\s*(?:[\[［]\s*([0-9０-９]+)\s*[\]］]|[（(]\s*([0-9０-９]+)\s*[)）]|([0-9０-９]+)\s*[.．、])\s*"
)
_RANGE_RE = re.compile(r"^\s*([0-9０-９]+)\s*([\-–—])\s*([0-9０-９]+)\s*$")


def _number(text: str) -> int:
    return int(unicodedata.normalize("NFKC", text.strip()))


def _split_citation(match_text: str):
    inner = match_text[1:-1] if match_text.startswith("[") and match_text.endswith("]") else match_text.strip("[]")
    components = [part.strip() for part in re.split(r"[,，]\s*", inner) if part.strip()]
    numbers: list[int] = []
    component_ranges: list[bool] = []
    for component in components:
        rm = _RANGE_RE.match(component)
        if rm:
            a, b = _number(rm.group(1)), _number(rm.group(3))
            component_ranges.append(True)
            if a <= b and b - a <= 100:
                numbers.extend(range(a, b + 1))
            else:
                numbers.extend([a, b] if a != b else [a])
        else:
            normal = unicodedata.normalize("NFKC", component)
            if normal.isdigit():
                numbers.append(int(normal))
                component_ranges.append(False)
    return numbers, component_ranges


def _format_citation(old_numbers: list[int], component_ranges: list[bool], mapping: dict[int, int]) -> str:
    mapped = sorted({mapping[n] for n in old_numbers})
    if not mapped:
        return ""
    if len(mapped) == 1:
        return f"[{mapped[0]}]"
    if len(component_ranges) == 1 and component_ranges[0] and mapped == list(range(mapped[0], mapped[-1] + 1)):
        return f"[{mapped[0]}-{mapped[-1]}]"
    return "[" + ",".join(map(str, mapped)) + "]"


def _map_text(text: str, pattern: re.Pattern, mapping: dict[int, int], next_number: list[int]) -> str:
    def repl(match):
        numbers, ranges = _split_citation(match.group(0))
        for old in numbers:
            if old not in mapping:
                mapping[old] = next_number[0]
                next_number[0] += 1
        return _format_citation(numbers, ranges, mapping)

    return pattern.sub(repl, text)


def _parse_ref_label(text: str) -> tuple[int | None, str]:
    match = _REF_LABEL_RE.match(text)
    if not match:
        return None, text.strip()
    raw = match.group(1) or match.group(2) or match.group(3)
    try:
        label = _number(raw)
    except (TypeError, ValueError):
        return None, text.strip()
    return label, text[match.end():].strip()


def renumber_citations_and_references(model, citation_pattern: str) -> dict:
    pattern = re.compile(citation_pattern)
    mapping: dict[int, int] = {}
    next_number = [1]
    for block in model.body:
        if block.get("type") == "body":
            text = block.get("text", "")
            if text:
                block["text"] = _map_text(text, pattern, mapping, next_number)
        elif block.get("type") == "h3" and block.get("inline_body"):
            block["inline_body"] = _map_text(block["inline_body"], pattern, mapping, next_number)

    ref_blocks = [block for block in model.body if block.get("type") == "ref"]
    entries = []
    for block in ref_blocks:
        old_label, content = _parse_ref_label(block.get("text", ""))
        entries.append({"block": block, "old": old_label, "content": content, "used": False})

    if entries and all(entry["old"] is None for entry in entries):
        # Lists without labels follow their printed order.  Detect the rare
        # 0-based list by looking at the citations.
        keys = set(mapping)
        base = 0 if keys and 0 in keys and max(keys) < len(entries) else 1
        for offset, entry in enumerate(entries):
            entry["old"] = base + offset

    ordered: list[tuple[int, dict]] = []
    by_old: dict[int, list[dict]] = {}
    for entry in entries:
        if entry["old"] is not None:
            by_old.setdefault(entry["old"], []).append(entry)

    inverse = {new: old for old, new in mapping.items()}
    for new_number in sorted(mapping.values()):
        old = inverse[new_number]
        for entry in by_old.get(old, []):
            if entry["used"]:
                continue
            entry["used"] = True
            ordered.append((new_number, entry))

    next_label = max(mapping.values(), default=0) + 1
    for entry in entries:
        if entry["used"]:
            continue
        entry["used"] = True
        ordered.append((next_label, entry))
        next_label += 1

    for new_label, entry in ordered:
        content = entry["content"].strip()
        entry["block"]["text"] = content
        entry["block"]["ref_number"] = new_label

    ref_positions = [i for i, block in enumerate(model.body) if block.get("type") == "ref"]
    ordered_blocks = [entry["block"] for _label, entry in ordered]
    if len(ref_positions) == len(ordered_blocks):
        for position, block in zip(ref_positions, ordered_blocks):
            model.body[position] = block

    info = {
        "mapping": {str(old): new for old, new in sorted(mapping.items())},
        "cited_unique": len(mapping),
        "renumbered": any(old != new for old, new in mapping.items()) or bool(entries and any(mapping.values())),
        "reference_order": [new for new, _entry in ordered],
    }
    model.source_flags["citation_renumbering"] = info
    return info
