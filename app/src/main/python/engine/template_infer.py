"""Infer editable custom-template parameters from a sample DOCX/DOC document."""
from __future__ import annotations

import math
import re
import shutil
import subprocess
import tempfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from .analyzer import (
    CN_ABS_RE,
    CN_KW_RE,
    DOT_LEADER_RE,
    EN_ABS_RE,
    EN_KW_RE,
    TOC_TITLE_RE,
    _heading_level_plain,
)
from .doc_native import DocNativeError, build_docx_from_model, extract_doc_model
from .custom_templates import (
    CJK_FONT_OPTIONS,
    CUSTOM_CHECKS_GROUP,
    LATIN_FONT_OPTIONS,
    RULE_GROUP_MAP,
    TemplateValidationError,
    build_schema,
    validate_overrides,
)
from .rules import load_ruleset

OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
CJK_FONTS = [item["value"] for item in CJK_FONT_OPTIONS]
LATIN_FONTS = [item["value"] for item in LATIN_FONT_OPTIONS]
CJK_ALIASES = {
    "DengXian": "等线",
    "等线 Light": "等线",
    "DengXian Light": "等线",
    "Arial": "微软雅黑",
    "Calibri": "微软雅黑",
    "Times New Roman": "宋体",
    "Georgia": "宋体",
    "SimSun": "宋体",
    "NSimSun": "宋体",
    "STSong": "宋体",
    "SimHei": "黑体",
    "KaiTi": "楷体",
    "KaiTi_GB2312": "楷体_GB2312",
    "STKaiti": "华文楷体",
    "正楷": "华文楷体",
    "华文正楷": "华文楷体",
    "FangSong": "仿宋",
    "FangSong_GB2312": "仿宋_GB2312",
    "STFangsong": "华文仿宋",
    "Microsoft YaHei": "微软雅黑",
    "Microsoft YaHei UI": "微软雅黑",
    "LiSu": "隶书",
    "YouYuan": "幼圆",
    "STXingkai": "华文行楷",
    "STZhongsong": "华文中宋",
    "Source Han Serif SC": "思源宋体",
    "Source Han Serif CN": "思源宋体",
    "Noto Serif CJK SC": "思源宋体",
    "Source Han Sans SC": "思源黑体",
    "Source Han Sans CN": "思源黑体",
    "Noto Sans CJK SC": "思源黑体",
    "FZXiaoBiaoSong-B05S": "方正小标宋简体",
    "FZXiaoBiaoSong-B05": "方正小标宋简体",
    "FZKai-Z03S": "方正楷体",
    "FZFangSong-Z02S": "方正仿宋",
}
LATIN_ALIASES = {
    "宋体": "Times New Roman",
    "黑体": "Arial",
    "楷体": "Times New Roman",
    "仿宋": "Times New Roman",
    "隶书": "Times New Roman",
    "幼圆": "Arial",
    "微软雅黑": "Arial",
    "等线": "Arial",
    "DengXian": "Arial",
    "楷体_GB2312": "Times New Roman",
    "仿宋_GB2312": "Times New Roman",
    "方正小标宋简体": "Times New Roman",
    "方正楷体": "Times New Roman",
    "方正仿宋": "Times New Roman",
    "思源宋体": "Times New Roman",
    "思源黑体": "Arial",
    "ArialMT": "Arial",
    "TimesNewRomanPSMT": "Times New Roman",
    "Times New Roman PSMT": "Times New Roman",
    "Cambria Math": "Cambria",
    "Calibri Light": "Calibri",
}
COVER_FIELD_RE = re.compile(
    r"^(题目|作者|学号|所属学院|专业年级|指导教师|完成时间|姓名|职称)[:：]?$"
)
REF_HEADING_RE = re.compile(r"^参考文献[:：]?$")
REF_ENTRY_RE = re.compile(r"^\s*[\[［]\s*\d+\s*[\]］]")
ACK_RE = re.compile(r"^(致谢|谢辞)[:：]?")
LINE_PAIRS = [
    ("正文字号", "body.text_font", "size_pt", "body.alignment", "line_pt", "固定行距"),
    ("一级标题字号", "body.h1", "size_pt", "body.h1", "line_pt", "固定行距"),
    ("二级标题字号", "body.h2", "size_pt", "body.h2", "line_pt", "固定行距"),
    ("三级标题字号", "body.h3", "size_pt", "body.h3", "line_pt", "固定行距"),
    ("目录标题字号", "toc.title", "size_pt", "toc.title", "line_pt", "目录标题行距"),
    ("目录条目字号", "toc.entries_font", "size_pt", "toc.entries_font", "line_pt", "目录条目行距"),
    ("参考文献条目字号", "back.refs_entries", "size_pt", "back.refs_entries", "line_pt", "固定行距"),
]


class TemplateInferenceError(Exception):
    pass


def _same_value(a, b) -> bool:
    if isinstance(a, bool) or isinstance(b, bool):
        return a is b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-9
    return a == b


def _first_attr(value):
    if hasattr(value, "pt"):
        return float(value.pt)
    return float(value)


def _style_chain(style) -> Iterable[Any]:
    seen = set()
    current = style
    while current is not None and id(current) not in seen:
        seen.add(id(current))
        yield current
        current = getattr(current, "base_style", None)


def _style_name(paragraph) -> str:
    try:
        return (paragraph.style.name or "").strip()
    except Exception:
        return ""


def _style_font(style, attr: str):
    try:
        return getattr(style.font, attr)
    except Exception:
        return None


def _rpr_fonts(rpr):
    if rpr is None:
        return None, None
    try:
        rfonts = rpr.rFonts
    except Exception:
        rfonts = None
    if rfonts is None:
        return None, None
    return rfonts.get(qn("w:eastAsia")), rfonts.get(qn("w:ascii"))


def _run_fonts(run, paragraph) -> tuple[str | None, str | None]:
    sources = [run._element.rPr]
    sources.extend(getattr(style.element, "rPr", None) for style in _style_chain(getattr(run, "style", None)))
    sources.extend(getattr(style.element, "rPr", None) for style in _style_chain(paragraph.style))
    for rpr in sources:
        east_asia, ascii_name = _rpr_fonts(rpr)
        if east_asia or ascii_name:
            return east_asia or ascii_name, ascii_name or east_asia
    for style in [getattr(run, "style", None), paragraph.style, *_style_chain(paragraph.style)]:
        if style is None:
            continue
        name = _style_font(style, "name")
        if name:
            return name, name
    name = run.font.name
    if name:
        return name, name
    return None, None


def _run_attr(run, paragraph, attr: str):
    value = getattr(run.font, attr)
    if value is not None:
        return value
    for style in _style_chain(getattr(run, "style", None)):
        value = _style_font(style, attr)
        if value is not None:
            return value
    for style in _style_chain(paragraph.style):
        value = _style_font(style, attr)
        if value is not None:
            return value
    return None


def _run_size(run, paragraph) -> float | None:
    value = _run_attr(run, paragraph, "size")
    return _first_attr(value) if value is not None else None


def _run_bold(run, paragraph) -> bool:
    value = _run_attr(run, paragraph, "bold")
    return bool(value) if value is not None else False


def _run_samples(paragraph):
    for run in paragraph.runs:
        text = run.text or ""
        if not text.strip():
            continue
        cjk, latin = _run_fonts(run, paragraph)
        size = _run_size(run, paragraph)
        yield text, cjk, latin, size, _run_bold(run, paragraph)


def _char_weights(text: str) -> tuple[int, int, int]:
    cjk = sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")
    latin = sum(1 for ch in text if ("A" <= ch <= "Z") or ("a" <= ch <= "z"))
    return cjk, latin, len(text.strip())


def _add(counter: Counter, value, weight: int = 1):
    if value is not None and weight > 0:
        counter[value] += weight


def _mode(counter: Counter, default=None):
    if not counter:
        return default
    return max(counter.items(), key=lambda item: item[1])[0]


def _pf_value(paragraph, attr: str):
    value = getattr(paragraph.paragraph_format, attr)
    if value is not None:
        return value
    for style in _style_chain(paragraph.style):
        try:
            value = getattr(style.paragraph_format, attr)
        except Exception:
            value = None
        if value is not None:
            return value
    return None


def _outline_level(paragraph) -> int | None:
    try:
        ppr = paragraph._p.pPr
    except Exception:
        ppr = None
    if ppr is not None:
        node = ppr.find(qn("w:outlineLvl"))
        if node is not None:
            val = node.get(qn("w:val"))
            if val is not None and val.isdigit() and int(val) <= 2:
                return int(val) + 1
    return None


def _heading_level(paragraph, text: str) -> int | None:
    style = _style_name(paragraph).lower()
    match = re.match(r"(?:heading|标题)\s*([1-6])", style)
    if match:
        level = int(match.group(1))
        return level if level <= 3 else None
    outline = _outline_level(paragraph)
    if outline is not None:
        return outline
    if "。" in text:
        return None
    return _heading_level_plain(text)


def _alignment_code(value) -> str | None:
    if value is None:
        return None
    if value in (WD_ALIGN_PARAGRAPH.LEFT,):
        return "left"
    if value in (WD_ALIGN_PARAGRAPH.CENTER,):
        return "center"
    if value in (WD_ALIGN_PARAGRAPH.RIGHT,):
        return "right"
    if value in (WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.DISTRIBUTE):
        return "both"
    return None


def _length_pt(value) -> float | None:
    if value is None:
        return None
    if hasattr(value, "pt"):
        return float(value.pt)
    return float(value)


def _line_pt(paragraph) -> tuple[float | None, bool]:
    value = _pf_value(paragraph, "line_spacing")
    if value is None:
        return None, False
    if hasattr(value, "pt"):
        return float(value.pt), False
    # Multiple line spacing: convert to an estimated fixed value using paragraph size.
    size_counter = Counter()
    for text, _cjk, _latin, size, _bold in _run_samples(paragraph):
        if size:
            _add(size_counter, size, len(text))
    size = _mode(size_counter)
    if size is None:
        return None, True
    return float(value) * float(size), True


def _xml_ind_chars(paragraph, attribute: str) -> float | None:
    try:
        ppr = paragraph._p.pPr
        ind = ppr.find(qn("w:ind")) if ppr is not None else None
    except Exception:
        ind = None
    if ind is None:
        return None
    value = ind.get(qn(f"w:{attribute}"))
    if value is None:
        return None
    try:
        return float(value) / 100.0
    except (TypeError, ValueError):
        return None


def _first_line_chars(paragraph, size_pt: float | None) -> float | None:
    char_value = _xml_ind_chars(paragraph, "firstLineChars")
    if char_value is not None:
        return max(0.0, min(8.0, round(char_value * 2) / 2))
    value = _pf_value(paragraph, "first_line_indent")
    if value is None:
        return 0.0
    indent = _length_pt(value) or 0.0
    if indent < 0 or not size_pt:
        return 0.0
    return max(0.0, min(8.0, round(indent / float(size_pt) * 2) / 2))


def _looks_like_toc_entry(paragraph, text: str) -> bool:
    style = _style_name(paragraph).upper()
    if style.startswith("TOC"):
        return True
    if DOT_LEADER_RE.search(text):
        return True
    if re.search(r"\t\s*\d+\s*$", text):
        return True
    if re.search(r"(?:\.{3,}|…{2,}|·{3,}|\s{2,})\d+\s*$", text) and len(text) <= 140:
        return True
    return False


def _map_font(name: str | None, allowed: list[str], aliases: dict[str, str], label: str, builder) -> str | None:
    if not name:
        return None
    raw = re.sub(r"^[+*]", "", str(name).strip()).split(";")[0].strip()
    if raw in allowed:
        return raw
    mapped = aliases.get(raw)
    if mapped in allowed:
        builder.warn(f"{label}“{raw}”已映射为“{mapped}”。")
        return mapped
    builder.warn(f"{label}“{raw}”不在当前支持字体中，已保留内置默认。")
    return None


class _DraftBuilder:
    def __init__(self, builtin: dict):
        self.builtin = builtin
        self.schema = build_schema(builtin)
        self.fields = {
            (field["rule"], field["key"]): field
            for group in self.schema["groups"]
            for field in group["fields"]
        }
        self.overrides: dict[str, dict] = {}
        self.recognized: dict[str, set[tuple[str, str]]] = defaultdict(set)
        self.warnings: list[str] = []
        self._warning_set: set[str] = set()

    def warn(self, message: str) -> None:
        if message and message not in self._warning_set:
            self._warning_set.add(message)
            self.warnings.append(message)

    def _coerce(self, field: dict, value):
        if value is None:
            return None
        kind = field["type"]
        label = field.get("label", field["key"])
        if kind == "boolean":
            return value if isinstance(value, bool) else None
        if kind in ("number", "integer"):
            if isinstance(value, bool):
                return None
            try:
                number = float(value)
            except (TypeError, ValueError):
                return None
            if not math.isfinite(number):
                return None
            minimum = field.get("min")
            maximum = field.get("max")
            clamped = number
            if minimum is not None:
                clamped = max(float(minimum), clamped)
            if maximum is not None:
                clamped = min(float(maximum), clamped)
            if kind == "integer":
                clamped = float(round(clamped))
                result = int(round(clamped))
            else:
                result = round(clamped, 2)
            if abs(float(clamped) - number) > 1e-6:
                self.warn(f"{label}识别值 {number:g} 超出范围，已调整为 {result:g}。")
            return result
        if kind == "select":
            allowed = {option["value"] for option in field.get("options", [])}
            return value if isinstance(value, str) and value in allowed else None
        if kind == "text":
            if not isinstance(value, str):
                return None
            text = value.strip()
            if not text or re.search(r"[\x00-\x1f\x7f]", text):
                return None
            max_length = int(field.get("max_length", 100))
            if len(text) > max_length:
                self.warn(f"{label}识别文本超过 {max_length} 字，已保留内置默认。")
                return None
            return text
        return None

    def put(self, rule: str, key: str, value) -> bool:
        field = self.fields.get((rule, key))
        if field is None:
            return False
        coerced = self._coerce(field, value)
        if coerced is None:
            return False
        group = RULE_GROUP_MAP.get(rule)
        if group:
            self.recognized[group].add((rule, key))
        if _same_value(coerced, field.get("default")):
            if rule in self.overrides:
                self.overrides[rule].pop(key, None)
                if not self.overrides[rule]:
                    self.overrides.pop(rule, None)
        else:
            self.overrides.setdefault(rule, {})[key] = coerced
        return True

    def effective(self, rule: str, key: str):
        return self.overrides.get(rule, {}).get(key, self.fields[(rule, key)].get("default"))

    def fix_consistency(self) -> None:
        for size_label, size_rule, size_key, line_rule, line_key, line_label in LINE_PAIRS:
            size_field = self.fields[(size_rule, size_key)]
            line_field = self.fields[(line_rule, line_key)]
            size = float(self.effective(size_rule, size_key))
            line = float(self.effective(line_rule, line_key))
            if size <= line + 1e-9:
                continue
            line_max = float(line_field.get("max", line))
            if size <= line_max + 1e-9:
                target_line = size
                self.put(line_rule, line_key, target_line)
                self.warn(f"{size_label} {size:g}pt 大于{line_label} {line:g}pt，已将{line_label}调整为 {target_line:g}pt。")
            else:
                target = min(size, line_max, float(size_field.get("max", size)))
                self.put(size_rule, size_key, target)
                self.put(line_rule, line_key, target)
                self.warn(f"{size_label}与{line_label}组合超出允许范围，已调整为字号 {target:g}pt、行距 {target:g}pt。")
        top = float(self.effective("page.margins", "top_cm"))
        bottom = float(self.effective("page.margins", "bottom_cm"))
        header = float(self.effective("page.header_footer_distance", "header_cm"))
        footer = float(self.effective("page.header_footer_distance", "footer_cm"))
        if header >= top:
            adjusted = max(0.3, round(top - 0.1, 2))
            self.put("page.header_footer_distance", "header_cm", adjusted)
            self.warn(f"页眉距边界 {header:g}cm 不小于上边距 {top:g}cm，已调整为 {adjusted:g}cm。")
        if footer >= bottom:
            adjusted = max(0.3, round(bottom - 0.1, 2))
            self.put("page.header_footer_distance", "footer_cm", adjusted)
            self.warn(f"页脚距边界 {footer:g}cm 不小于下边距 {bottom:g}cm，已调整为 {adjusted:g}cm。")

    def clean_overrides(self) -> dict:
        self.fix_consistency()
        try:
            return validate_overrides(dict(self.overrides), self.builtin)
        except TemplateValidationError as first_error:
            clean: dict[str, dict] = {}
            for group in self.schema["groups"]:
                group_id = group["id"]
                group_overrides = {
                    rule_id: values
                    for rule_id, values in self.overrides.items()
                    if RULE_GROUP_MAP.get(rule_id) == group_id
                }
                if not group_overrides:
                    continue
                try:
                    clean.update(validate_overrides(group_overrides, self.builtin))
                except TemplateValidationError as group_error:
                    self.warn(f"{group['title']}识别结果未通过校验，已保留内置默认：{group_error}")
            self.warn(f"识别结果已剔除无法通过校验的字段：{first_error}")
            return clean

    def group_statuses(self) -> list[dict]:
        groups = []
        for group in self.schema["groups"]:
            total = len(group["fields"])
            recognized = len(self.recognized.get(group["id"], set()))
            if group["id"] == "checks":
                status = "default"
            elif total and recognized >= total:
                status = "recognized"
            elif recognized:
                status = "partial"
            else:
                status = "missing"
            groups.append({
                "id": group["id"], "title": group["title"], "recognized": recognized,
                "total": total, "status": status,
            })
        groups.append({
            "id": CUSTOM_CHECKS_GROUP, "title": "自定义检查清单", "recognized": 0,
            "total": 0, "status": "default",
        })
        return groups


def _detect_source(path: Path, original_filename: str) -> tuple[str, list[str]]:
    extension = Path(original_filename).suffix.lower()
    if extension not in (".docx", ".doc"):
        raise TemplateInferenceError("仅支持 .docx 与旧版 .doc 文档。")
    try:
        with path.open("rb") as handle:
            head = handle.read(8)
    except OSError as exc:
        raise TemplateInferenceError(f"无法读取上传文件：{exc}") from exc
    warnings: list[str] = []
    if head[:4] == b"PK\x03\x04":
        if extension == ".doc":
            warnings.append("文件扩展名为 .doc，但内容是 .docx 格式，已按 .docx 识别。")
        return "docx", warnings
    if head == OLE_SIGNATURE:
        if extension == ".docx":
            warnings.append("文件扩展名为 .docx，但内容是旧版 .doc 格式，已按 .doc 识别。")
        return "doc", warnings
    raise TemplateInferenceError("文件不是有效的 Word 文档（无法识别 .docx 或 .doc 签名）。")


def _convert_legacy_doc(source: Path, destination: Path, warnings: list[str]) -> Path:
    destination.mkdir(parents=True, exist_ok=True)
    try:
        from .toc_refresh import convert_legacy_doc_with_word, word_available
    except Exception:
        convert_legacy_doc_with_word = None
        word_available = lambda: False  # noqa: E731

    if convert_legacy_doc_with_word is not None and word_available():
        word_output = destination / (source.stem + ".docx")
        outcome = convert_legacy_doc_with_word(source, word_output)
        if outcome.get("ok") and word_output.is_file():
            return word_output
        warnings.append(outcome.get("reason") or "Microsoft Word 转换未生成文件，尝试其他转换器。")

    office = shutil.which("soffice") or shutil.which("libreoffice")
    if office:
        profile = (destination / "lo-profile").resolve()
        command = [
            office, "--headless", "--nologo", "--nodefault", "--nolockcheck",
            f"-env:UserInstallation={profile.as_uri()}",
            "--convert-to", "docx", "--outdir", str(destination), str(source),
        ]
        try:
            completed = subprocess.run(command, capture_output=True, text=True, timeout=75, check=False)
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise TemplateInferenceError(f"旧版 .doc 转换失败：{exc}") from exc
        candidates = sorted(destination.glob("*.docx"))
        if completed.returncode == 0 and candidates:
            return candidates[0]
        detail = (completed.stderr or completed.stdout or "").strip()
        raise TemplateInferenceError("旧版 .doc 转换失败" + (f"：{detail[:160]}" if detail else "，请先在 Word/WPS 中另存为 .docx 后重试。"))

    raise TemplateInferenceError(
        "旧版 .doc 需要本机可用的 Microsoft Word 或 LibreOffice 才能识别版式；"
        "请先在电脑或 WPS 中另存为 .docx 后上传，或直接在手机上选择 .docx 范文。"
    )


def _find_toc(paragraphs: list) -> tuple[int | None, list[int]]:
    title_index = None
    for index, paragraph in enumerate(paragraphs):
        text = (paragraph.text or "").strip()
        if text and TOC_TITLE_RE.match(text):
            title_index = index
            break
    entries: list[int] = []
    if title_index is not None:
        for index in range(title_index + 1, min(len(paragraphs), title_index + 160)):
            paragraph = paragraphs[index]
            text = (paragraph.text or "").strip()
            if not text:
                continue
            if _looks_like_toc_entry(paragraph, text):
                entries.append(index)
                continue
            if entries:
                break
    else:
        for index, paragraph in enumerate(paragraphs):
            text = (paragraph.text or "").strip()
            if text and _looks_like_toc_entry(paragraph, text) and DOT_LEADER_RE.search(text):
                entries.append(index)
    return title_index, entries


def _infer_page(builder: _DraftBuilder, document) -> None:
    if not document.sections:
        builder.warn("文档没有节属性，页面未识别，沿用内置默认。")
        return
    section = document.sections[0]
    width = _first_attr(section.page_width.cm) if section.page_width is not None else None
    height = _first_attr(section.page_height.cm) if section.page_height is not None else None
    if width:
        builder.put("page.paper", "width_cm", round(width, 2))
    if height:
        builder.put("page.paper", "height_cm", round(height, 2))
    for key, value in (
        ("top_cm", section.top_margin), ("bottom_cm", section.bottom_margin),
        ("left_cm", section.left_margin), ("right_cm", section.right_margin),
    ):
        if value is not None:
            builder.put("page.margins", key, _first_attr(value.cm))
    for key, value in (("header_cm", section.header_distance), ("footer_cm", section.footer_distance)):
        if value is None:
            continue
        distance = _first_attr(value.cm)
        if distance <= 0.05:
            label = "页眉距边界" if key == "header_cm" else "页脚距边界"
            builder.warn(f"{label}识别为 {distance:g}cm，未写入，沿用内置默认。")
            continue
        builder.put("page.header_footer_distance", key, distance)


def _infer_toc(builder: _DraftBuilder, paragraphs: list, title_index: int | None, entry_indices: list[int]) -> None:
    if title_index is not None:
        paragraph = paragraphs[title_index]
        text = (paragraph.text or "").strip()
        if text and TOC_TITLE_RE.match(text):
            builder.put("toc.title", "text", text)
        font_counter: Counter = Counter()
        size_counter: Counter = Counter()
        line_counter: Counter = Counter()
        for run_text, cjk, _latin, size, _bold in _run_samples(paragraph):
            _add(font_counter, _map_font(cjk, CJK_FONTS, CJK_ALIASES, "目录标题字体", builder), len(run_text))
            _add(size_counter, size, len(run_text))
        line, _multiple = _line_pt(paragraph)
        _add(line_counter, line, 1)
        font = _mode(font_counter)
        size = _mode(size_counter)
        line = _mode(line_counter)
        if font:
            builder.put("toc.title", "font", font)
        if size:
            builder.put("toc.title", "size_pt", size)
        if line:
            builder.put("toc.title", "line_pt", line)
    else:
        builder.warn("未识别到“目录”标题，目录标题和条目保持内置默认。")

    if not entry_indices:
        if title_index is not None:
            builder.warn("识别到目录标题，但未找到目录条目。")
        return
    font_counter: Counter = Counter()
    latin_counter: Counter = Counter()
    size_counter: Counter = Counter()
    line_counter: Counter = Counter()
    level2_indent_counter: Counter = Counter()
    for index in entry_indices:
        paragraph = paragraphs[index]
        text = (paragraph.text or "").strip()
        entry_title = re.split(r"\t|\.{3,}|…{2,}|·{3,}", text, maxsplit=1)[0].strip()
        is_level2 = bool(re.match(r"^[（(]\s*[一二三四五六七八九十]+\s*[）)]", entry_title) or re.match(r"^[（(]\s*[0-9０-９]+\s*[）)]", entry_title))
        style = _style_name(paragraph).lower()
        if "toc 2" in style or "toc2" in style:
            is_level2 = True
        entry_size = None
        for run_text, cjk, latin, size, _bold in _run_samples(paragraph):
            _add(font_counter, _map_font(cjk, CJK_FONTS, CJK_ALIASES, "目录条目字体", builder), len(run_text))
            _add(latin_counter, _map_font(latin, LATIN_FONTS, LATIN_ALIASES, "目录条目西文字体", builder), len(run_text))
            _add(size_counter, size, len(run_text))
            if entry_size is None:
                entry_size = size
        line, _multiple = _line_pt(paragraph)
        _add(line_counter, line, 1)
        if is_level2 and entry_size:
            indent_chars = _xml_ind_chars(paragraph, "leftChars")
            if indent_chars is not None:
                _add(level2_indent_counter, max(0.0, min(8.0, round(indent_chars * 2) / 2)), 1)
            else:
                indent = _length_pt(_pf_value(paragraph, "left_indent"))
                if indent is not None:
                    _add(level2_indent_counter, max(0.0, min(8.0, round(indent / float(entry_size) * 2) / 2)), 1)
    font = _mode(font_counter)
    latin = _mode(latin_counter)
    size = _mode(size_counter)
    line = _mode(line_counter)
    level2 = _mode(level2_indent_counter)
    for key, value in (("font", font), ("latin", latin), ("size_pt", size), ("line_pt", line), ("level2_left_chars", level2)):
        if value is not None:
            builder.put("toc.entries_font", key, value)


def _run_style_mode(paragraph):
    font_counter: Counter = Counter()
    size_counter: Counter = Counter()
    bold_counter: Counter = Counter()
    for run_text, cjk, _latin, size, bold in _run_samples(paragraph):
        _add(font_counter, cjk, len(run_text))
        _add(size_counter, size, len(run_text))
        _add(bold_counter, bool(bold), len(run_text))
    return _mode(font_counter), _mode(size_counter), _mode(bold_counter, False)


def _first_run_style(paragraph):
    for _run_text, cjk, _latin, size, bold in _run_samples(paragraph):
        return cjk, size, bool(bold)
    return None, None, False


def _infer_cover(builder: _DraftBuilder, document, paragraphs: list, cover_limit: int) -> None:
    defaults = {key: field.get("default") for key, field in builder.fields.items()}
    default_heading = defaults.get(("cover.brand", "heading"), "本科生毕业论文")
    default_issuer = defaults.get(("cover.brand", "issuer"), "吉首大学教务处制")
    candidates = []
    for index in range(min(cover_limit, len(paragraphs))):
        paragraph = paragraphs[index]
        text = (paragraph.text or "").strip()
        if not text:
            continue
        if text == default_heading or "本科生毕业论文" in text or text in ("本科毕业论文", "毕业论文"):
            _font, size, _bold = _run_style_mode(paragraph)
            candidates.append((size or 0, index, paragraph, text))
    found_heading = False
    if candidates:
        _size, index, paragraph, text = max(candidates, key=lambda item: (item[0], -item[1]))
        font, size, bold = _run_style_mode(paragraph)
        mapped = _map_font(font, CJK_FONTS, CJK_ALIASES, "封面主标题字体", builder)
        builder.put("cover.brand", "heading", text)
        if mapped:
            builder.put("cover.brand", "heading_font", mapped)
        if size:
            builder.put("cover.brand", "heading_size_pt", size)
        if bold is not None:
            builder.put("cover.brand", "heading_bold", bool(bold))
        found_heading = True
    issuer_found = False
    for index in range(min(cover_limit, len(paragraphs))):
        paragraph = paragraphs[index]
        text = (paragraph.text or "").strip()
        if not text or not (text == default_issuer or "教务处制" in text or "大学" in text and text.endswith("制")):
            continue
        font, size, bold = _run_style_mode(paragraph)
        mapped = _map_font(font, CJK_FONTS, CJK_ALIASES, "封面落款字体", builder)
        builder.put("cover.brand", "issuer", text)
        if mapped:
            builder.put("cover.brand", "issuer_font", mapped)
        if size:
            builder.put("cover.brand", "issuer_size_pt", size)
        if bold is not None:
            builder.put("cover.brand", "issuer_bold", bool(bold))
        issuer_found = True
        break
    # Cover information table: labels and values.
    label_fonts: Counter = Counter()
    label_sizes: Counter = Counter()
    label_bolds: Counter = Counter()
    value_fonts: Counter = Counter()
    value_sizes: Counter = Counter()
    value_bolds: Counter = Counter()
    for table in document.tables[:3]:
        table_labels = 0
        for row in table.rows:
            cells = []
            seen_tc = set()
            for cell in row.cells:
                if id(cell._tc) in seen_tc:
                    continue
                seen_tc.add(id(cell._tc))
                cells.append(cell)
            for cell_index, cell in enumerate(cells):
                text = re.sub(r"\s+", "", cell.text or "")
                if not COVER_FIELD_RE.match(text):
                    continue
                label_paragraphs = [p for p in cell.paragraphs if (p.text or "").strip()]
                if len(label_paragraphs) > 1:
                    # Merged cover cells repeat the same text; only use the first paragraph.
                    label_paragraphs = label_paragraphs[:1]
                for paragraph in label_paragraphs:
                    for run_text, cjk, _latin, size, bold in _run_samples(paragraph):
                        _add(label_fonts, _map_font(cjk, CJK_FONTS, CJK_ALIASES, "封面信息栏字体", builder), len(run_text))
                        _add(label_sizes, size, len(run_text))
                        _add(label_bolds, bool(bold), len(run_text))
                table_labels += 1
                for value_cell in cells[cell_index + 1:]:
                    value_text = (value_cell.text or "").strip()
                    if not value_text or COVER_FIELD_RE.match(re.sub(r"\s+", "", value_text)):
                        continue
                    value_paragraphs = [p for p in value_cell.paragraphs if (p.text or "").strip()]
                    if not value_paragraphs:
                        continue
                    for paragraph in value_paragraphs[:1]:
                        for run_text, cjk, _latin, size, bold in _run_samples(paragraph):
                            _add(value_fonts, _map_font(cjk, CJK_FONTS, CJK_ALIASES, "封面信息栏字体", builder), len(run_text))
                            _add(value_sizes, size, len(run_text))
                            _add(value_bolds, bool(bold), len(run_text))
                    break
        if table_labels >= 2:
            break
    label_font = _mode(label_fonts)
    value_font = _mode(value_fonts)
    if label_font or value_font:
        field_font = label_font or value_font
        builder.put("cover.fields_style", "font", field_font)
        field_size = _mode(label_sizes) or _mode(value_sizes)
        if field_size:
            builder.put("cover.fields_style", "size_pt", field_size)
        if label_bolds:
            builder.put("cover.fields_style", "labels_bold", bool(_mode(label_bolds)))
        if value_bolds:
            builder.put("cover.fields_style", "values_bold", bool(_mode(value_bolds)))
    if not found_heading:
        builder.warn("未识别到封面主标题（如“本科生毕业论文”），封面主标题保持内置默认。")
    if not issuer_found:
        builder.warn("未识别到封面落款（如“吉首大学教务处制”），落款保持内置默认。")
    if not (label_fonts or value_fonts):
        builder.warn("未识别到封面信息填写栏，封面信息栏样式保持内置默认。")


def _infer_body_and_headings(builder: _DraftBuilder, paragraphs: list, heading_levels: dict[int, int], body_start: int | None, body_end: int) -> None:
    # Body paragraphs: after the first level-1 heading and before references/acknowledgements.
    if body_start is None:
        builder.warn("未识别到一级标题，正文段落样式保持内置默认。")
    else:
        cjk_counter: Counter = Counter()
        latin_counter: Counter = Counter()
        size_counter: Counter = Counter()
        bold_counter: Counter = Counter()
        align_counter: Counter = Counter()
        line_counter: Counter = Counter()
        before_counter: Counter = Counter()
        after_counter: Counter = Counter()
        indent_counter: Counter = Counter()
        for index in range(body_start + 1, body_end):
            if index in heading_levels:
                continue
            paragraph = paragraphs[index]
            text = (paragraph.text or "").strip()
            if not text or len(text) < 8:
                continue
            weights = _char_weights(text)
            for run_text, cjk, latin, size, bold in _run_samples(paragraph):
                wc, wl, wt = _char_weights(run_text)
                _add(cjk_counter, _map_font(cjk, CJK_FONTS, CJK_ALIASES, "正文字体", builder), wc)
                _add(latin_counter, _map_font(latin, LATIN_FONTS, LATIN_ALIASES, "正文西文字体", builder), wl)
                _add(size_counter, size, wt)
                _add(bold_counter, bool(bold), wt)
            paragraph_size = _mode(size_counter) if False else None
            # Use paragraph's own size mode for indent conversion.
            run_sizes = Counter()
            for run_text, _cjk, _latin, size, _bold in _run_samples(paragraph):
                _add(run_sizes, size, len(run_text))
            paragraph_size = _mode(run_sizes)
            _add(align_counter, _alignment_code(_pf_value(paragraph, "alignment")), len(text))
            line, _multiple = _line_pt(paragraph)
            _add(line_counter, line, len(text))
            _add(before_counter, _length_pt(_pf_value(paragraph, "space_before")) or 0.0, len(text))
            _add(after_counter, _length_pt(_pf_value(paragraph, "space_after")) or 0.0, len(text))
            _add(indent_counter, _first_line_chars(paragraph, paragraph_size), len(text))
        cjk_font = _mode(cjk_counter)
        latin_font = _mode(latin_counter)
        size = _mode(size_counter)
        for key, value in (
            ("cjk_font", cjk_font), ("latin_font", latin_font), ("size_pt", size),
        ):
            if value is not None:
                builder.put("body.text_font", key, value)
        for key, value in (
            ("alignment", _mode(align_counter)), ("line_pt", _mode(line_counter)),
            ("before_pt", _mode(before_counter)), ("after_pt", _mode(after_counter)),
        ):
            if value is not None:
                builder.put("body.alignment", key, value)
        first_chars = _mode(indent_counter)
        if first_chars is not None:
            builder.put("body.first_line_indent", "first_line_chars", first_chars)

    for level in (1, 2, 3):
        indices = [index for index, value in heading_levels.items() if value == level]
        if not indices:
            continue
        font_counter: Counter = Counter()
        size_counter: Counter = Counter()
        bold_counter: Counter = Counter()
        align_counter: Counter = Counter()
        line_counter: Counter = Counter()
        indent_counter: Counter = Counter()
        for index in indices:
            paragraph = paragraphs[index]
            text = (paragraph.text or "").strip()
            first_cjk, first_size, first_bold = _first_run_style(paragraph)
            _add(font_counter, _map_font(first_cjk, CJK_FONTS, CJK_ALIASES, f"{level} 级标题字体", builder), 1)
            _add(size_counter, first_size, 1)
            _add(bold_counter, first_bold, 1)
            align = _alignment_code(_pf_value(paragraph, "alignment"))
            if align == "both":
                align = "left"
            _add(align_counter, align, len(text))
            line, _multiple = _line_pt(paragraph)
            _add(line_counter, line, len(text))
            _add(indent_counter, _first_line_chars(paragraph, first_size), len(text))
        prefix = f"body.h{level}"
        values = {
            "font": _mode(font_counter),
            "size_pt": _mode(size_counter),
            "bold": _mode(bold_counter, False),
            "alignment": _mode(align_counter),
            "line_pt": _mode(line_counter),
            "first_line_indent_chars": _mode(indent_counter),
        }
        for key, value in values.items():
            if value is not None:
                builder.put(prefix, key, value)


def _infer_references(builder: _DraftBuilder, paragraphs: list, heading_levels: dict[int, int], toc_indices: set[int], body_start: int | None) -> int | None:
    ref_heading_index = None
    for index, paragraph in enumerate(paragraphs):
        if index in toc_indices:
            continue
        text = re.sub(r"\s+", "", (paragraph.text or "").strip())
        if REF_HEADING_RE.match(text) and (body_start is None or index > body_start):
            ref_heading_index = index
            break
    if ref_heading_index is None:
        builder.warn("未识别到“参考文献”标题，参考文献版式保持内置默认。")
        return None
    paragraph = paragraphs[ref_heading_index]
    label = (paragraph.text or "").strip()
    builder.put("back.refs_heading", "label", label)
    font, size, bold = _run_style_mode(paragraph)
    mapped = _map_font(font, CJK_FONTS, CJK_ALIASES, "参考文献标题字体", builder)
    if mapped:
        builder.put("back.refs_heading", "font", mapped)
    if size:
        builder.put("back.refs_heading", "size_pt", size)
    align = _alignment_code(_pf_value(paragraph, "alignment"))
    if align:
        builder.put("back.refs_heading", "alignment", "left" if align == "both" else align)
    font_counter: Counter = Counter()
    latin_counter: Counter = Counter()
    size_counter: Counter = Counter()
    line_counter: Counter = Counter()
    before_counter: Counter = Counter()
    after_counter: Counter = Counter()
    entries = 0
    for index in range(ref_heading_index + 1, len(paragraphs)):
        paragraph = paragraphs[index]
        text = (paragraph.text or "").strip()
        ppr = paragraph._p.pPr
        numbered = ppr is not None and ppr.numPr is not None
        if not REF_ENTRY_RE.match(text) and not numbered:
            continue
        entries += 1
        for run_text, cjk, latin, size, _bold in _run_samples(paragraph):
            _add(font_counter, _map_font(cjk, CJK_FONTS, CJK_ALIASES, "参考文献条目字体", builder), len(run_text))
            _add(latin_counter, _map_font(latin, LATIN_FONTS, LATIN_ALIASES, "参考文献条目西文字体", builder), len(run_text))
            _add(size_counter, size, len(run_text))
        line, _multiple = _line_pt(paragraph)
        _add(line_counter, line, len(text))
        _add(before_counter, _length_pt(_pf_value(paragraph, "space_before")) or 0.0, len(text))
        _add(after_counter, _length_pt(_pf_value(paragraph, "space_after")) or 0.0, len(text))
    if not entries:
        builder.warn("识别到“参考文献”标题，但未找到编号条目。")
        return ref_heading_index
    for key, value in (
        ("font", _mode(font_counter)), ("latin", _mode(latin_counter)),
        ("size_pt", _mode(size_counter)), ("line_pt", _mode(line_counter)),
        ("before_pt", _mode(before_counter)), ("after_pt", _mode(after_counter)),
    ):
        if value is not None:
            builder.put("back.refs_entries", key, value)
    return ref_heading_index


def _suggest_name(filename: str) -> str:
    stem = Path(filename).stem.strip()
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", stem).strip(" .")
    if not stem:
        stem = "范文"
    name = stem if stem.endswith("模板") else stem + "模板"
    name = name[:30].rstrip(" .")
    if not name or name == "内置默认":
        name = "范文模板"
    return name


def infer_template(input_path: str | Path, original_filename: str, builtin: dict | None = None) -> dict:
    builtin = builtin or load_ruleset()
    source_path = Path(input_path)
    source_name = Path(original_filename).name
    source_format, source_warnings = _detect_source(source_path, source_name)
    builder = _DraftBuilder(builtin)
    for warning in source_warnings:
        builder.warn(warning)
    extraction_method = "docx" if source_format == "docx" else None
    with tempfile.TemporaryDirectory(prefix="yelv-infer-") as tmp:
        working_path = source_path
        if source_format == "doc":
            try:
                model = extract_doc_model(source_path)
            except DocNativeError as exc:
                raise TemplateInferenceError(str(exc)) from exc
            if model is not None:
                try:
                    working_path = Path(tmp) / "native.docx"
                    build_docx_from_model(model, working_path)
                except Exception as exc:
                    raise TemplateInferenceError(f"旧版 .doc 版式适配失败：{exc}") from exc
                extraction_method = "poi"
                for warning in model.get("warnings") or []:
                    builder.warn(str(warning))
            else:
                # Desktop/test fallback: Microsoft Word or LibreOffice is available.
                working_path = _convert_legacy_doc(source_path, Path(tmp), builder.warnings)
                extraction_method = "converter"
        try:
            document = Document(str(working_path))
        except Exception as exc:
            raise TemplateInferenceError(f"无法读取 Word 文档：{exc}") from exc

        paragraphs = document.paragraphs
        title_index, toc_entries = _find_toc(paragraphs)
        toc_indices = set(toc_entries)
        if title_index is not None:
            toc_indices.add(title_index)
        heading_levels: dict[int, int] = {}
        for index, paragraph in enumerate(paragraphs):
            if index in toc_indices:
                continue
            text = (paragraph.text or "").strip()
            if not text:
                continue
            level = _heading_level(paragraph, text)
            if level:
                heading_levels[index] = level
        body_start = next((index for index, level in sorted(heading_levels.items()) if level == 1), None)
        if body_start is None and heading_levels:
            body_start = min(heading_levels)
        ref_heading_index = None
        for index, paragraph in enumerate(paragraphs):
            if index in toc_indices:
                continue
            text = re.sub(r"\s+", "", (paragraph.text or "").strip())
            if REF_HEADING_RE.match(text) and (body_start is None or index > body_start):
                ref_heading_index = index
                break
        ack_index = None
        for index in range((body_start or 0) + 1, len(paragraphs)):
            if index in toc_indices:
                continue
            text = (paragraphs[index].text or "").strip()
            if text and ACK_RE.match(text):
                ack_index = index
                break
        body_end = min([index for index in (ref_heading_index, ack_index) if index is not None] or [len(paragraphs)])
        cover_limit = min([index for index in (title_index, body_start) if index is not None] or [min(len(paragraphs), 80)])
        _infer_page(builder, document)
        _infer_cover(builder, document, paragraphs, cover_limit)
        _infer_toc(builder, paragraphs, title_index, toc_entries)
        _infer_body_and_headings(builder, paragraphs, heading_levels, body_start, body_end)
        _infer_references(builder, paragraphs, heading_levels, toc_indices, body_start)

    clean = builder.clean_overrides()
    return {
        "name": _suggest_name(source_name),
        "overrides": clean,
        "custom_checks": [],
        "disabled_groups": [],
        "groups": builder.group_statuses(),
        "warnings": builder.warnings,
        "source": {
            "filename": source_name,
            "format": source_format,
            "converted_from_doc": source_format == "doc",
            "extraction_method": extraction_method,
        },
    }
