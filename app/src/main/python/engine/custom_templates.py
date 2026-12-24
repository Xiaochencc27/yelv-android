"""Local custom formatting templates layered over the read-only built-in rules."""
from __future__ import annotations

import copy
import json
import logging
import math
import os
import re
import threading
import time
import uuid
from datetime import datetime
from pathlib import Path

from .rules import load_ruleset

log = logging.getLogger(__name__)

TEMPLATE_FILE = "custom_rules.json"
TEMPLATE_FORMAT = "yelv-custom-rules"
TEMPLATE_FORMAT_VERSION = 1
_UNSET = object()
RESERVED_NAMES = {"内置默认"}
MAX_TEMPLATES = 20
MAX_CUSTOM_CHECKS = 30
MAX_NAME_LENGTH = 30

CJK_FONT_OPTIONS = [
    {"value": "宋体", "label": "宋体"},
    {"value": "黑体", "label": "黑体"},
    {"value": "楷体", "label": "楷体"},
    {"value": "仿宋", "label": "仿宋"},
    {"value": "微软雅黑", "label": "微软雅黑"},
    {"value": "等线", "label": "等线"},
    {"value": "楷体_GB2312", "label": "楷体_GB2312"},
    {"value": "仿宋_GB2312", "label": "仿宋_GB2312"},
    {"value": "方正小标宋简体", "label": "方正小标宋简体"},
    {"value": "方正楷体", "label": "方正楷体"},
    {"value": "方正仿宋", "label": "方正仿宋"},
    {"value": "思源宋体", "label": "思源宋体"},
    {"value": "思源黑体", "label": "思源黑体"},
    {"value": "隶书", "label": "隶书"},
    {"value": "幼圆", "label": "幼圆"},
    {"value": "华文行楷", "label": "华文行楷"},
    {"value": "华文楷体", "label": "华文楷体（正楷）"},
    {"value": "华文仿宋", "label": "华文仿宋"},
    {"value": "华文中宋", "label": "华文中宋"},
]
LATIN_FONT_OPTIONS = [
    {"value": "Times New Roman", "label": "Times New Roman"},
    {"value": "Arial", "label": "Arial"},
    {"value": "Calibri", "label": "Calibri"},
    {"value": "Cambria", "label": "Cambria"},
    {"value": "Georgia", "label": "Georgia"},
    {"value": "Verdana", "label": "Verdana"},
    {"value": "Tahoma", "label": "Tahoma"},
    {"value": "Garamond", "label": "Garamond"},
]
BODY_ALIGN_OPTIONS = [
    {"value": "both", "label": "两端对齐"},
    {"value": "left", "label": "左对齐"},
    {"value": "center", "label": "居中"},
    {"value": "right", "label": "右对齐"},
]
HEADING_ALIGN_OPTIONS = [
    {"value": "left", "label": "左对齐"},
    {"value": "center", "label": "居中"},
    {"value": "right", "label": "右对齐"},
]


def _f(rule: str, key: str, label: str, kind: str, **extra) -> dict:
    field = {"rule": rule, "key": key, "label": label, "type": kind}
    field.update(extra)
    return field


def _fields_body_level(level: int) -> list[dict]:
    prefix = f"body.h{level}"
    return [
        _f(prefix, "font", f"{level} 级标题字体", "select", options=CJK_FONT_OPTIONS),
        _f(prefix, "size_pt", "标题字号", "number", min=8.0, max=48.0, step=0.5, unit="pt"),
        _f(prefix, "bold", "标题加粗", "boolean"),
        _f(prefix, "alignment", "对齐方式", "select", options=HEADING_ALIGN_OPTIONS, fallback="left"),
        _f(prefix, "line_pt", "固定行距", "number", min=8.0, max=60.0, step=0.5, unit="pt", fallback=20.0),
        _f(prefix, "first_line_indent_chars", "首行缩进", "number", min=0.0, max=8.0, step=0.5, unit="字符"),
    ]


EDITABLE_GROUPS = [
    {
        "id": "page",
        "title": "页面",
        "fields": [
            _f("page.paper", "width_cm", "页面宽度", "number", min=10.0, max=60.0, step=0.1, unit="cm"),
            _f("page.paper", "height_cm", "页面高度", "number", min=10.0, max=60.0, step=0.1, unit="cm"),
            _f("page.margins", "top_cm", "上边距", "number", min=1.0, max=5.0, step=0.05, unit="cm"),
            _f("page.margins", "bottom_cm", "下边距", "number", min=1.0, max=5.0, step=0.05, unit="cm"),
            _f("page.margins", "left_cm", "左边距", "number", min=1.0, max=5.0, step=0.05, unit="cm"),
            _f("page.margins", "right_cm", "右边距", "number", min=1.0, max=5.0, step=0.05, unit="cm"),
            _f("page.header_footer_distance", "header_cm", "页眉距边界", "number", min=0.3, max=3.0, step=0.05, unit="cm"),
            _f("page.header_footer_distance", "footer_cm", "页脚距边界", "number", min=0.3, max=3.0, step=0.05, unit="cm"),
        ],
    },
    {
        "id": "body",
        "title": "正文与标题",
        "fields": [
            _f("body.text_font", "cjk_font", "正文字体", "select", options=CJK_FONT_OPTIONS),
            _f("body.text_font", "latin_font", "西文字体", "select", options=LATIN_FONT_OPTIONS),
            _f("body.text_font", "size_pt", "正文字号", "number", min=6.0, max=72.0, step=0.5, unit="pt"),
            _f("body.first_line_indent", "first_line_chars", "首行缩进", "number", min=0.0, max=8.0, step=0.5, unit="字符"),
            _f("body.alignment", "alignment", "对齐方式", "select", options=BODY_ALIGN_OPTIONS),
            _f("body.alignment", "line_pt", "固定行距", "number", min=8.0, max=60.0, step=0.5, unit="pt"),
            _f("body.alignment", "before_pt", "段前", "number", min=0.0, max=40.0, step=0.5, unit="pt"),
            _f("body.alignment", "after_pt", "段后", "number", min=0.0, max=40.0, step=0.5, unit="pt"),
            *_fields_body_level(1),
            *_fields_body_level(2),
            *_fields_body_level(3),
        ],
    },
    {
        "id": "toc",
        "title": "目录",
        "fields": [
            _f("toc.title", "text", "目录标题", "text", max_length=20),
            _f("toc.title", "font", "标题字体", "select", options=CJK_FONT_OPTIONS),
            _f("toc.title", "size_pt", "标题字号", "number", min=8.0, max=36.0, step=0.5, unit="pt"),
            _f("toc.title", "line_pt", "标题行距", "number", min=10.0, max=80.0, step=0.5, unit="pt"),
            _f("toc.entries_font", "font", "条目字体", "select", options=CJK_FONT_OPTIONS),
            _f("toc.entries_font", "latin", "条目西文字体", "select", options=LATIN_FONT_OPTIONS),
            _f("toc.entries_font", "size_pt", "条目字号", "number", min=8.0, max=24.0, step=0.5, unit="pt"),
            _f("toc.entries_font", "line_pt", "条目行距", "number", min=10.0, max=80.0, step=0.5, unit="pt"),
            _f("toc.entries_font", "level2_left_chars", "二级条目缩进", "number", min=0.0, max=8.0, step=0.5, unit="字符"),
        ],
    },
    {
        "id": "cover",
        "title": "封面",
        "fields": [
            _f("cover.brand", "heading", "封面主标题", "text", max_length=20),
            _f("cover.brand", "heading_font", "主标题字体", "select", options=CJK_FONT_OPTIONS),
            _f("cover.brand", "heading_size_pt", "主标题字号", "number", min=20.0, max=66.0, step=0.5, unit="pt", fixed_line_pt=66.0, fixed_line_label="封面主标题字号"),
            _f("cover.brand", "heading_bold", "主标题加粗", "boolean"),
            _f("cover.brand", "issuer", "页底落款", "text", max_length=30),
            _f("cover.brand", "issuer_font", "落款字体", "select", options=CJK_FONT_OPTIONS),
            _f("cover.brand", "issuer_size_pt", "落款字号", "number", min=10.0, max=32.0, step=0.5, unit="pt", fixed_line_pt=32.0, fixed_line_label="封面落款字号"),
            _f("cover.brand", "issuer_bold", "落款加粗", "boolean"),
            _f("cover.fields_style", "font", "信息栏字体", "select", options=CJK_FONT_OPTIONS),
            _f("cover.fields_style", "size_pt", "信息栏字号", "number", min=8.0, max=28.0, step=0.5, unit="pt", fixed_line_pt=28.0, fixed_line_label="封面信息栏字号"),
            _f("cover.fields_style", "labels_bold", "栏目名加粗", "boolean"),
            _f("cover.fields_style", "values_bold", "填写值加粗", "boolean"),
        ],
    },
    {
        "id": "refs",
        "title": "参考文献与引用",
        "note": "正文引用编号与文末文献表顺序固定按首次引用顺序自动生成并校验，此模板只调整文献标题和条目版式。",
        "fields": [
            _f("back.refs_heading", "label", "参考文献标题文字", "text", max_length=20),
            _f("back.refs_heading", "font", "标题字体", "select", options=CJK_FONT_OPTIONS),
            _f("back.refs_heading", "size_pt", "标题字号", "number", min=8.0, max=20.0, step=0.5, unit="pt", fixed_line_pt=20.0, fixed_line_label="参考文献标题字号"),
            _f("back.refs_heading", "alignment", "标题对齐", "select", options=HEADING_ALIGN_OPTIONS),
            _f("back.refs_entries", "font", "条目字体", "select", options=CJK_FONT_OPTIONS),
            _f("back.refs_entries", "latin", "条目西文字体", "select", options=LATIN_FONT_OPTIONS),
            _f("back.refs_entries", "size_pt", "条目字号", "number", min=8.0, max=20.0, step=0.5, unit="pt"),
            _f("back.refs_entries", "line_pt", "条目行距", "number", min=8.0, max=60.0, step=0.5, unit="pt"),
            _f("back.refs_entries", "before_pt", "条目前间距", "number", min=0.0, max=20.0, step=0.5, unit="pt"),
            _f("back.refs_entries", "after_pt", "条目后间距", "number", min=0.0, max=20.0, step=0.5, unit="pt"),
        ],
    },
    {
        "id": "checks",
        "title": "检查阈值",
        "note": "阈值只影响排版报告中的检查和建议，不会改动论文正文。",
        "fields": [
            _f("checks.min_words", "min_cjk_chars", "全文最少汉字数", "integer", min=0, max=200000, step=100, unit="字"),
            _f("checks.title_length", "max_chars", "中文题目最多字数", "integer", min=1, max=100, step=1, unit="字"),
            _f("checks.cn_keywords_count", "min", "中文关键词最少", "integer", min=1, max=20, step=1, unit="个"),
            _f("checks.cn_keywords_count", "max", "中文关键词最多", "integer", min=1, max=20, step=1, unit="个"),
            _f("checks.refs_count", "min_entries", "参考文献最少篇数", "integer", min=0, max=500, step=1, unit="篇"),
            _f("checks.ack_length", "max_cjk_chars", "致谢最多汉字数", "integer", min=0, max=1000, step=1, unit="字"),
            _f("checks.cn_abstract_content", "acceptable_min", "中文摘要最少字数", "integer", min=0, max=2000, step=10, unit="字"),
            _f("checks.cn_abstract_content", "acceptable_max", "中文摘要最多字数", "integer", min=0, max=2000, step=10, unit="字"),
        ],
    },
]

CUSTOM_CHECKS_GROUP = "custom_checks"
DISABLEABLE_GROUP_IDS = [group["id"] for group in EDITABLE_GROUPS] + [CUSTOM_CHECKS_GROUP]
RULE_GROUP_MAP = {field["rule"]: group["id"] for group in EDITABLE_GROUPS for field in group["fields"]}


class TemplateValidationError(ValueError):
    pass


def _iso_now() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _builtin_index(builtin: dict) -> dict[str, dict]:
    return {rule["id"]: rule for rule in builtin["rules"]}


def build_schema(builtin: dict | None = None) -> dict:
    builtin = builtin or load_ruleset()
    by_id = _builtin_index(builtin)
    groups = []
    for group in EDITABLE_GROUPS:
        fields = []
        for raw in group["fields"]:
            field = copy.deepcopy(raw)
            rule = by_id.get(field["rule"])
            if rule is None:
                continue
            spec = rule.get("spec", {})
            field["default"] = spec.get(field["key"], field.get("fallback"))
            fields.append(field)
        groups.append({
            "id": group["id"], "title": group["title"], "note": group.get("note"),
            "fields": fields,
        })
    return {"groups": groups, "custom_checks": {"max_items": MAX_CUSTOM_CHECKS, "max_title": 60, "max_detail": 300}}


def _field_map(schema: dict) -> dict[tuple[str, str], dict]:
    return {(field["rule"], field["key"]): field for group in schema["groups"] for field in group["fields"]}


def _same_value(a, b) -> bool:
    if isinstance(a, bool) or isinstance(b, bool):
        return a is b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-9
    return a == b


def _validate_value(field: dict, value, path: str):
    kind = field["type"]
    label = field.get("label", field["key"])
    if kind == "boolean":
        if not isinstance(value, bool):
            raise TemplateValidationError(f"{path}（{label}）必须是 true 或 false")
        return value
    if kind in ("number", "integer"):
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise TemplateValidationError(f"{path}（{label}）必须是数字")
        if not math.isfinite(float(value)):
            raise TemplateValidationError(f"{path}（{label}）必须是有限数字")
        number = float(value)
        fixed_line = field.get("fixed_line_pt")
        if fixed_line is not None and number > float(fixed_line) + 1e-9:
            size_label = field.get("fixed_line_label", label)
            raise TemplateValidationError(f"{size_label} {number:g}pt 大于固定行高 {float(fixed_line):g}pt")
        minimum = field.get("min")
        maximum = field.get("max")
        if minimum is not None and number < float(minimum):
            raise TemplateValidationError(f"{path}（{label}）不能小于 {minimum}{field.get('unit', '')}")
        if maximum is not None and number > float(maximum):
            raise TemplateValidationError(f"{path}（{label}）不能大于 {maximum}{field.get('unit', '')}")
        if kind == "integer":
            if abs(number - round(number)) > 1e-9:
                raise TemplateValidationError(f"{path}（{label}）必须是整数")
            return int(round(number))
        return round(number, 4)
    if kind == "select":
        allowed = {option["value"] for option in field.get("options", [])}
        if not isinstance(value, str) or value not in allowed:
            raise TemplateValidationError(f"{path}（{label}）不是允许的选项")
        return value
    if kind == "text":
        if not isinstance(value, str):
            raise TemplateValidationError(f"{path}（{label}）必须是文字")
        text = value.strip()
        if not text:
            raise TemplateValidationError(f"{path}（{label}）不能为空")
        if re.search(r"[\x00-\x1f\x7f]", text):
            raise TemplateValidationError(f"{path}（{label}）不能包含换行或控制字符")
        max_length = field.get("max_length", 100)
        if len(text) > max_length:
            raise TemplateValidationError(f"{path}（{label}）不能超过 {max_length} 个字符")
        return text
    raise TemplateValidationError(f"{path} 使用了不支持的字段类型")


def _validate_custom_checks(value, *, allow_empty: bool = True) -> list[dict]:
    if value is None:
        value = []
    if not isinstance(value, list):
        raise TemplateValidationError("自定义检查清单必须是数组")
    if len(value) > MAX_CUSTOM_CHECKS:
        raise TemplateValidationError(f"自定义检查清单最多 {MAX_CUSTOM_CHECKS} 条")
    cleaned = []
    for index, item in enumerate(value, 1):
        if not isinstance(item, dict):
            raise TemplateValidationError(f"第 {index} 条自定义检查项格式不正确")
        unknown = set(item) - {"title", "detail"}
        if unknown:
            raise TemplateValidationError(f"第 {index} 条自定义检查项包含无法识别的字段：{', '.join(sorted(unknown))}")
        title = item.get("title")
        detail = item.get("detail", "")
        if not isinstance(title, str) or not title.strip():
            raise TemplateValidationError(f"第 {index} 条自定义检查项缺少标题")
        if not isinstance(detail, str):
            raise TemplateValidationError(f"第 {index} 条自定义检查项说明必须是文字")
        title = title.strip()
        detail = detail.strip()
        if re.search(r"[\x00-\x1f\x7f]", title) or re.search(r"[\x00-\x1f\x7f]", detail):
            raise TemplateValidationError(f"第 {index} 条自定义检查项不能包含换行或控制字符")
        if len(title) > 60:
            raise TemplateValidationError(f"第 {index} 条自定义检查项标题不能超过 60 个字符")
        if len(detail) > 300:
            raise TemplateValidationError(f"第 {index} 条自定义检查项说明不能超过 300 个字符")
        cleaned.append({"title": title, "detail": detail})
    if not cleaned and not allow_empty:
        raise TemplateValidationError("自定义检查清单不能为空")
    return cleaned


def _validate_name(name, *, allow_empty: bool = False) -> str:
    if name is None:
        name = ""
    if not isinstance(name, str):
        raise TemplateValidationError("模板名称必须是文字")
    name = name.strip()
    if not name:
        if allow_empty:
            return ""
        raise TemplateValidationError("模板名称不能为空")
    if len(name) > MAX_NAME_LENGTH:
        raise TemplateValidationError(f"模板名称不能超过 {MAX_NAME_LENGTH} 个字符")
    if name in RESERVED_NAMES:
        raise TemplateValidationError("“内置默认”是系统保留名称，请换一个模板名称")
    if re.search(r"[\x00-\x1f\x7f]", name):
        raise TemplateValidationError("模板名称不能包含换行或控制字符")
    return name


def _validate_disabled_groups(value) -> list[str]:
    if value is None:
        return []
    if not isinstance(value, list):
        raise TemplateValidationError("停用规则组必须是数组")
    seen: set[str] = set()
    for item in value:
        if not isinstance(item, str) or item not in DISABLEABLE_GROUP_IDS:
            raise TemplateValidationError(f"不支持的规则组：{item}")
        seen.add(item)
    return [group_id for group_id in DISABLEABLE_GROUP_IDS if group_id in seen]


def _template_disabled(template: dict) -> set[str]:
    return set(template.get("disabled_groups") or [])


def _active_overrides(template: dict) -> dict[str, dict]:
    disabled = _template_disabled(template)
    return {
        rule_id: values
        for rule_id, values in (template.get("overrides") or {}).items()
        if RULE_GROUP_MAP.get(rule_id) not in disabled
    }


def _active_custom_checks(template: dict) -> list[dict]:
    if CUSTOM_CHECKS_GROUP in _template_disabled(template):
        return []
    return copy.deepcopy(template.get("custom_checks") or [])


def _effective(specs: dict[str, dict], builtin: dict, rule_id: str, key: str):
    return specs.get(rule_id, {}).get(key, _builtin_default(builtin, rule_id, key))


def _builtin_default(builtin: dict, rule_id: str, key: str):
    for rule in builtin["rules"]:
        if rule["id"] == rule_id:
            return rule.get("spec", {}).get(key)
    return None


def _check_cross_fields(clean: dict[str, dict], builtin: dict) -> None:
    fields = _field_map(build_schema(builtin))
    def eff(rule_id: str, key: str):
        if rule_id in clean and key in clean[rule_id]:
            return clean[rule_id][key]
        return fields[(rule_id, key)]["default"]
    page_width = float(eff("page.paper", "width_cm"))
    page_height = float(eff("page.paper", "height_cm"))
    top = float(eff("page.margins", "top_cm"))
    bottom = float(eff("page.margins", "bottom_cm"))
    left = float(eff("page.margins", "left_cm"))
    right = float(eff("page.margins", "right_cm"))
    if left + right >= page_width:
        raise TemplateValidationError("左右页边距之和必须小于页面宽度")
    if top + bottom >= page_height:
        raise TemplateValidationError("上下页边距之和必须小于页面高度")
    if top + bottom > 12.0:
        raise TemplateValidationError("上边距与下边距之和不能超过 12 cm")
    if left + right > 12.0:
        raise TemplateValidationError("左边距与右边距之和不能超过 12 cm")
    if float(eff("page.header_footer_distance", "header_cm")) >= top:
        raise TemplateValidationError("页眉距边界必须小于上边距")
    if float(eff("page.header_footer_distance", "footer_cm")) >= bottom:
        raise TemplateValidationError("页脚距边界必须小于下边距")
    if int(eff("checks.cn_keywords_count", "min")) > int(eff("checks.cn_keywords_count", "max")):
        raise TemplateValidationError("中文关键词最少数量不能大于最多数量")
    if int(eff("checks.cn_abstract_content", "acceptable_min")) > int(eff("checks.cn_abstract_content", "acceptable_max")):
        raise TemplateValidationError("中文摘要最少字数不能大于最多字数")

    def check_size_line(size_label: str, size_rule: str, size_key: str, line_rule: str, line_key: str, line_label: str):
        size = float(eff(size_rule, size_key))
        line = float(eff(line_rule, line_key))
        if size > line + 1e-9:
            raise TemplateValidationError(f"{size_label} {size:g}pt 大于{line_label} {line:g}pt")

    def check_fixed_line(size_label: str, rule_id: str, key: str, fixed_line: float):
        size = float(eff(rule_id, key))
        if size > fixed_line + 1e-9:
            raise TemplateValidationError(f"{size_label} {size:g}pt 大于固定行高 {fixed_line:g}pt")

    check_size_line("正文字号", "body.text_font", "size_pt", "body.alignment", "line_pt", "固定行距")
    check_size_line("一级标题字号", "body.h1", "size_pt", "body.h1", "line_pt", "固定行距")
    check_size_line("二级标题字号", "body.h2", "size_pt", "body.h2", "line_pt", "固定行距")
    check_size_line("三级标题字号", "body.h3", "size_pt", "body.h3", "line_pt", "固定行距")
    check_size_line("目录标题字号", "toc.title", "size_pt", "toc.title", "line_pt", "目录标题行距")
    check_size_line("目录条目字号", "toc.entries_font", "size_pt", "toc.entries_font", "line_pt", "目录条目行距")
    check_size_line("参考文献条目字号", "back.refs_entries", "size_pt", "back.refs_entries", "line_pt", "固定行距")
    check_fixed_line("封面主标题字号", "cover.brand", "heading_size_pt", 66.0)
    check_fixed_line("封面落款字号", "cover.brand", "issuer_size_pt", 32.0)
    check_fixed_line("封面信息栏字号", "cover.fields_style", "size_pt", 28.0)
    check_fixed_line("参考文献标题字号", "back.refs_heading", "size_pt", 20.0)


def validate_overrides(overrides, builtin: dict | None = None) -> dict[str, dict]:
    builtin = builtin or load_ruleset()
    schema = build_schema(builtin)
    fields = _field_map(schema)
    if overrides is None:
        overrides = {}
    if not isinstance(overrides, dict):
        raise TemplateValidationError("规则覆盖内容必须是对象")
    clean: dict[str, dict] = {}
    for rule_id, values in overrides.items():
        if not isinstance(rule_id, str):
            raise TemplateValidationError("规则 ID 必须是文字")
        if rule_id not in _builtin_index(builtin):
            raise TemplateValidationError(f"不支持的规则：{rule_id}")
        if not isinstance(values, dict):
            raise TemplateValidationError(f"规则 {rule_id} 的覆盖内容必须是对象")
        for key, value in values.items():
            field = fields.get((rule_id, key))
            if field is None:
                raise TemplateValidationError(f"不支持的参数：{rule_id}.{key}")
            coerced = _validate_value(field, value, f"{rule_id}.{key}")
            if not _same_value(coerced, field["default"]):
                clean.setdefault(rule_id, {})[key] = coerced
    _check_cross_fields(clean, builtin)
    return clean


def _apply_overrides(ruleset: dict, overrides: dict[str, dict], builtin: dict) -> None:
    by_id = {rule["id"]: rule for rule in ruleset["rules"]}
    builtin_by_id = _builtin_index(builtin)
    for rule_id, values in overrides.items():
        rule = by_id.get(rule_id)
        if rule is None:
            continue
        spec = rule.setdefault("spec", {})
        spec.update(values)
    # Keep legacy derived page values in sync for the engine.
    paper = by_id.get("page.paper", {}).get("spec", {})
    builtin_paper = builtin_by_id.get("page.paper", {}).get("spec", {})
    if any(key in (overrides.get("page.paper") or {}) for key in ("width_cm", "height_cm")):
        for key in ("width_cm", "height_cm"):
            cm = float(paper.get(key, builtin_paper.get(key, 0)))
            paper[f"{key[:-3]}_twips"] = int(round(cm * 1440.0 / 2.54))
        paper["orientation"] = "landscape" if float(paper.get("width_cm", 21.0)) > float(paper.get("height_cm", 29.7)) else "portrait"
    mar = by_id.get("page.margins", {}).get("spec", {})
    builtin_mar = builtin_by_id.get("page.margins", {}).get("spec", {})
    if any(key in (overrides.get("page.margins") or {}) for key in ("top_cm", "bottom_cm", "left_cm", "right_cm")):
        for key in ("top_cm", "bottom_cm", "left_cm", "right_cm"):
            cm = float(mar.get(key, builtin_mar.get(key, 0)))
            mar[f"{key[:-3]}_twips"] = int(round(cm * 1440.0 / 2.54))
    dist = by_id.get("page.header_footer_distance", {}).get("spec", {})
    builtin_dist = builtin_by_id.get("page.header_footer_distance", {}).get("spec", {})
    if any(key in (overrides.get("page.header_footer_distance") or {}) for key in ("header_cm", "footer_cm")):
        for key in ("header_cm", "footer_cm"):
            cm = float(dist.get(key, builtin_dist.get(key, 0)))
            dist[f"{key[:-3]}_twips"] = int(round(cm * 1440.0 / 2.54))


def _unique_name(base: str, used: set[str]) -> str:
    base = base.strip() or "我的模板"
    if base not in used and base not in RESERVED_NAMES:
        return base
    for index in range(2, 1000):
        suffix = f" {index}"
        candidate = base[: MAX_NAME_LENGTH - len(suffix)].rstrip() + suffix
        if candidate not in used and candidate not in RESERVED_NAMES:
            return candidate
    return f"我的模板 {uuid.uuid4().hex[:6]}"


class CustomTemplateStore:
    def __init__(self, data_dir: Path, builtin: dict | None = None):
        self.data_dir = Path(data_dir)
        self.path = self.data_dir / TEMPLATE_FILE
        self.builtin = builtin or load_ruleset()
        self._lock = threading.RLock()

    # ---------- persistence ----------
    def _empty_state(self) -> dict:
        return {"schema_version": 1, "active": None, "templates": []}

    def _load(self) -> dict:
        if not self.path.is_file():
            return self._empty_state()
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except Exception as exc:
            log.warning("自定义模板文件损坏，已忽略：%s", exc)
            return self._empty_state()
        if not isinstance(data, dict):
            return self._empty_state()
        state = self._empty_state()
        templates = []
        seen_ids = set()
        seen_names = set()
        active = data.get("active") if isinstance(data.get("active"), str) else None
        for raw in data.get("templates") or []:
            if not isinstance(raw, dict):
                continue
            try:
                template_id = raw.get("id")
                if not isinstance(template_id, str) or not re.fullmatch(r"[0-9a-f]{32}", template_id) or template_id in seen_ids:
                    continue
                name = _validate_name(raw.get("name"))
                if name in seen_names:
                    continue
                overrides = validate_overrides(raw.get("overrides"), self.builtin)
                checks = _validate_custom_checks(raw.get("custom_checks"))
                disabled_groups = _validate_disabled_groups(raw.get("disabled_groups"))
            except Exception as exc:
                log.warning("忽略无效的自定义模板：%s", exc)
                continue
            template = {
                "id": template_id, "name": name,
                "base_ruleset_version": raw.get("base_ruleset_version") or self.builtin.get("version", ""),
                "overrides": overrides, "custom_checks": checks, "disabled_groups": disabled_groups,
                "created_at": raw.get("created_at") or _iso_now(),
                "updated_at": raw.get("updated_at") or _iso_now(),
            }
            templates.append(template)
            seen_ids.add(template_id)
            seen_names.add(name)
        state["templates"] = templates
        if active in seen_ids:
            state["active"] = active
        return state

    def _save(self, state: dict) -> None:
        self.data_dir.mkdir(parents=True, exist_ok=True)
        temp = self.path.with_name(self.path.name + ".tmp")
        payload = json.dumps(state, ensure_ascii=False, indent=2)
        temp.write_text(payload, encoding="utf-8")
        os.replace(temp, self.path)

    # ---------- queries ----------
    def _public_template(self, template: dict) -> dict:
        data = copy.deepcopy(template)
        active_overrides = _active_overrides(template)
        data["disabled_groups"] = list(template.get("disabled_groups") or [])
        data["overrides_count"] = sum(len(values) for values in active_overrides.values())
        data["custom_checks_count"] = len(_active_custom_checks(template))
        return data

    def summary(self) -> dict:
        with self._lock:
            state = self._load()
            templates = []
            for template in state["templates"]:
                public = self._public_template(template)
                templates.append({key: public.get(key) for key in ("id", "name", "overrides_count", "custom_checks_count")})
            return {
                "builtin": {"id": "builtin", "name": "内置默认", "title": self.builtin.get("title", ""), "version": self.builtin.get("version", "")},
                "active": state.get("active"),
                "templates": templates,
            }

    def meta(self) -> dict:
        with self._lock:
            state = self._load()
            return {
                "builtin": {"id": "builtin", "name": "内置默认", "title": self.builtin.get("title", ""), "version": self.builtin.get("version", "")},
                "active": state.get("active"),
                "schema": build_schema(self.builtin),
                "templates": [self._public_template(t) for t in state["templates"]],
            }

    def _find(self, state: dict, template_id: str) -> dict | None:
        for template in state["templates"]:
            if template["id"] == template_id:
                return template
        return None

    def get(self, template_id: str) -> dict | None:
        with self._lock:
            state = self._load()
            template = self._find(state, template_id)
            return self._public_template(template) if template else None

    # ---------- mutations ----------
    def create(self, name: str | None = None) -> dict:
        with self._lock:
            state = self._load()
            if len(state["templates"]) >= MAX_TEMPLATES:
                raise TemplateValidationError(f"最多保存 {MAX_TEMPLATES} 个模板，请先删除不用的模板")
            used = {t["name"] for t in state["templates"]}
            base_name = _validate_name(name, allow_empty=True) or "我的模板"
            template = {
                "id": uuid.uuid4().hex, "name": _unique_name(base_name, used),
                "base_ruleset_version": self.builtin.get("version", ""),
                "overrides": {}, "custom_checks": [], "disabled_groups": [],
                "created_at": _iso_now(), "updated_at": _iso_now(),
            }
            state["templates"].append(template)
            self._save(state)
            return self._public_template(template)

    def save(self, template_id: str, data: dict) -> dict:
        if not isinstance(data, dict):
            raise TemplateValidationError("模板数据格式不正确")
        unknown = set(data) - {"name", "overrides", "custom_checks", "base_ruleset_version", "disabled_groups"}
        if unknown:
            raise TemplateValidationError("模板数据包含无法识别的字段：" + "、".join(sorted(unknown)))
        with self._lock:
            state = self._load()
            template = self._find(state, template_id)
            if template is None:
                raise TemplateValidationError("模板不存在或已被删除")
            if "name" in data:
                name = _validate_name(data.get("name"))
                if any(t["id"] != template_id and t["name"] == name for t in state["templates"]):
                    raise TemplateValidationError("已有同名模板，请换一个模板名称")
                template["name"] = name
            if "overrides" in data:
                template["overrides"] = validate_overrides(data.get("overrides"), self.builtin)
            if "custom_checks" in data:
                template["custom_checks"] = _validate_custom_checks(data.get("custom_checks"))
            if "disabled_groups" in data:
                template["disabled_groups"] = _validate_disabled_groups(data.get("disabled_groups"))
            template["updated_at"] = _iso_now()
            self._save(state)
            return self._public_template(template)

    def duplicate(self, template_id: str, name: str | None = None) -> dict:
        with self._lock:
            state = self._load()
            source = self._find(state, template_id)
            if source is None:
                raise TemplateValidationError("模板不存在或已被删除")
            if len(state["templates"]) >= MAX_TEMPLATES:
                raise TemplateValidationError(f"最多保存 {MAX_TEMPLATES} 个模板，请先删除不用的模板")
            used = {t["name"] for t in state["templates"]}
            base_name = _validate_name(name, allow_empty=True) or f"{source['name']} 副本"
            template = {
                "id": uuid.uuid4().hex, "name": _unique_name(base_name, used),
                "base_ruleset_version": self.builtin.get("version", ""),
                "overrides": copy.deepcopy(source.get("overrides", {})),
                "custom_checks": copy.deepcopy(source.get("custom_checks", [])),
                "disabled_groups": list(source.get("disabled_groups") or []),
                "created_at": _iso_now(), "updated_at": _iso_now(),
            }
            state["templates"].append(template)
            self._save(state)
            return self._public_template(template)

    def delete(self, template_id: str) -> None:
        with self._lock:
            state = self._load()
            before = len(state["templates"])
            state["templates"] = [t for t in state["templates"] if t["id"] != template_id]
            if len(state["templates"]) == before:
                raise TemplateValidationError("模板不存在或已被删除")
            if state.get("active") == template_id:
                state["active"] = None
            self._save(state)

    def reset(self, template_id: str) -> dict:
        with self._lock:
            state = self._load()
            template = self._find(state, template_id)
            if template is None:
                raise TemplateValidationError("模板不存在或已被删除")
            template["overrides"] = {}
            template["custom_checks"] = []
            template["disabled_groups"] = []
            template["updated_at"] = _iso_now()
            self._save(state)
            return self._public_template(template)

    def set_active(self, template_id: str | None) -> str | None:
        with self._lock:
            state = self._load()
            if template_id in (None, ""):
                state["active"] = None
            else:
                if self._find(state, template_id) is None:
                    raise TemplateValidationError("模板不存在或已被删除")
                state["active"] = template_id
            self._save(state)
            return state["active"]

    # ---------- import / export ----------
    def export_payload(self, template_id: str) -> tuple[dict, str]:
        with self._lock:
            state = self._load()
            template = self._find(state, template_id)
            if template is None:
                raise TemplateValidationError("模板不存在或已被删除")
            payload = {
                "format": TEMPLATE_FORMAT,
                "format_version": TEMPLATE_FORMAT_VERSION,
                "name": template["name"],
                "base_ruleset_version": template.get("base_ruleset_version") or self.builtin.get("version", ""),
                "overrides": copy.deepcopy(template.get("overrides", {})),
                "custom_checks": copy.deepcopy(template.get("custom_checks", [])),
                "disabled_groups": list(template.get("disabled_groups") or []),
            }
            safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", template["name"]).strip(" .") or "我的模板"
            return payload, f"{safe_name}_页律规则包.json"

    def import_payload(self, payload, name_override: str | None = None) -> dict:
        if not isinstance(payload, dict):
            raise TemplateValidationError("规则包内容必须是 JSON 对象")
        allowed = {"format", "format_version", "name", "base_ruleset_version", "overrides", "custom_checks", "disabled_groups"}
        unknown = set(payload) - allowed
        if unknown:
            raise TemplateValidationError("规则包包含无法识别的字段：" + "、".join(sorted(unknown)))
        if payload.get("format") != TEMPLATE_FORMAT:
            raise TemplateValidationError(f"不是页律规则包：format 应为 {TEMPLATE_FORMAT}")
        if "format_version" not in payload:
            raise TemplateValidationError("规则包缺少 format_version")
        version = payload.get("format_version")
        if isinstance(version, bool) or not isinstance(version, int) or version != TEMPLATE_FORMAT_VERSION:
            raise TemplateValidationError(f"不支持的规则包版本：{version}（当前只支持整数版本 {TEMPLATE_FORMAT_VERSION}）")
        base_version = payload.get("base_ruleset_version")
        if not isinstance(base_version, str) or not base_version.strip():
            raise TemplateValidationError("规则包缺少 base_ruleset_version")
        name = _validate_name(name_override if name_override is not None else payload.get("name"))
        overrides = validate_overrides(payload.get("overrides"), self.builtin)
        checks = _validate_custom_checks(payload.get("custom_checks"))
        disabled_groups = _validate_disabled_groups(payload.get("disabled_groups"))
        with self._lock:
            state = self._load()
            if len(state["templates"]) >= MAX_TEMPLATES:
                raise TemplateValidationError(f"最多保存 {MAX_TEMPLATES} 个模板，请先删除不用的模板")
            used = {t["name"] for t in state["templates"]}
            template = {
                "id": uuid.uuid4().hex, "name": _unique_name(name, used),
                "base_ruleset_version": base_version.strip(),
                "overrides": overrides, "custom_checks": checks, "disabled_groups": disabled_groups,
                "created_at": _iso_now(), "updated_at": _iso_now(),
            }
            state["templates"].append(template)
            self._save(state)
            return self._public_template(template)

    # ---------- effective rules ----------
    def merged_ruleset(self, template_id=_UNSET) -> dict:
        with self._lock:
            state = self._load()
            if template_id is _UNSET:
                template_id = state.get("active")
            template = self._find(state, template_id) if template_id else None
            ruleset = copy.deepcopy(self.builtin)
            active_overrides = _active_overrides(template) if template is not None else {}
            active_checks = _active_custom_checks(template) if template is not None else []
            if template is not None:
                _apply_overrides(ruleset, active_overrides, self.builtin)
            ruleset["profile"] = {
                "id": template["id"] if template else None,
                "name": template["name"] if template else "内置默认",
                "builtin": template is None,
                "overrides_count": sum(len(v) for v in active_overrides.values()),
                "custom_checks": active_checks,
                "disabled_groups": list(template.get("disabled_groups") or []) if template else [],
                "updated_at": template.get("updated_at") if template else None,
            }
            return ruleset
