"""Recognize and store user-supplied thesis cover templates."""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

LABEL_ALIASES = {
    "题目": "title", "论文题目": "title", "论文名称": "title", "题名": "title", "论文题名": "title",
    "毕业设计题目": "title", "设计题目": "title", "课题名称": "title",
    "副标题": "title_sub", "论文副标题": "title_sub", "副题目": "title_sub", "副题名": "title_sub", "论文副题名": "title_sub",
    "作者": "author", "作者姓名": "author", "学生姓名": "author", "姓名": "author", "学生": "author",
    "学号": "student_id", "学籍号": "student_id",
    "所属学院": "college", "学院": "college", "院系": "college", "院（系）": "college", "院(系)": "college",
    "系（部）": "college", "系(部)": "college", "系部": "college", "所在学院": "college", "学院名称": "college", "院系名称": "college",
    "专业年级": "major_grade", "专业及年级": "major_grade", "专业": "major", "年级": "grade",
    "专业班级": "major_grade", "专业年级班级": "major_grade", "专业名称": "major", "专业班级名称": "major_grade", "班级": "class",
    "指导教师": "advisor", "指导老师": "advisor", "导师": "advisor", "指导教师姓名": "advisor", "教师姓名": "advisor", "指导教师职称": "advisor_title",
    "职称": "advisor_title", "教师职称": "advisor_title",
    "完成时间": "date", "日期": "date", "完成日期": "date", "提交时间": "date", "提交日期": "date",
    "姓名、学号": "author_student_id", "学生姓名、学号": "author_student_id", "姓名学号": "author_student_id", "学生姓名学号": "author_student_id",
    "指导教师姓名、职称": "advisor_title_combined", "指导教师、职称": "advisor_title_combined", "指导教师姓名职称": "advisor_title_combined",
}

KEY_LABELS = {
    "title": "题目", "title_sub": "副标题", "author": "作者", "student_id": "学号",
    "college": "所属学院", "major_grade": "专业年级", "major": "专业", "grade": "年级", "class": "班级",
    "advisor": "指导教师", "advisor_title": "职称", "date": "完成时间",
    "author_student_id": "姓名与学号", "advisor_title_combined": "指导教师与职称",
}

BUILTIN_FIELDS = {
    "title": {"kind": "cell", "table": 0, "row": 0, "cell": 1},
    "title_sub": {"kind": "cell", "table": 0, "row": 1, "cell": 1},
    "author": {"kind": "cell", "table": 0, "row": 2, "cell": 1},
    "student_id": {"kind": "cell", "table": 0, "row": 3, "cell": 1},
    "college": {"kind": "cell", "table": 0, "row": 4, "cell": 1},
    "major_grade": {"kind": "cell", "table": 0, "row": 5, "cell": 1},
    "advisor": {"kind": "cell", "table": 0, "row": 6, "cell": 1},
    "advisor_title": {"kind": "cell", "table": 0, "row": 6, "cell": 3},
    "date": {"kind": "cell", "table": 0, "row": 7, "cell": 1},
}


class CoverTemplateError(Exception):
    def __init__(self, message: str):
        super().__init__(message)
        self.message = message


def _clean(text: str | None) -> str:
    return re.sub(r"[\t \u3000]+", " ", (text or "").replace("\u00a0", " ")).strip()


def _cell_text(tc) -> str:
    return _clean("".join(node.text or "" for node in tc.iter(W + "t")))


def _normalize_label(text: str | None) -> str:
    return re.sub(r"[\s\u3000:：]+", "", text or "")


def _label_key(text: str | None) -> str | None:
    return LABEL_ALIASES.get(_normalize_label(text))


def _inline_label(text: str | None) -> tuple[str, str] | None:
    raw = (text or "").strip()
    match = re.search(r"[:：]", raw)
    if not match:
        return None
    key = _label_key(raw[: match.start()])
    if not key:
        return None
    return key, raw[: match.end()]


def _label_prefix(text: str) -> str:
    match = re.search(r"[:：]", text or "")
    if match:
        return text[: match.end()]
    return (text or "").rstrip() + "："


_INSTRUCTION_HINTS = (
    "说明", "注：", "注:", "题名和副题名", "填写", "删除", "正式封面", "以下横线",
    "黑体", "宋体", "字号", "小四", "小二", "小三", "三号", "二号", "模板", "样式",
)


def _is_instruction(text: str) -> bool:
    clean = re.sub(r"\s+", "", text or "")
    if not clean:
        return False
    if clean.startswith(("表", "图")) and ("样式" in clean or "示例" in clean) and len(clean) <= 40:
        return True
    if clean[0] in "（(" and clean[-1] in "）)" and any(hint in clean for hint in _INSTRUCTION_HINTS):
        return True
    if clean.startswith(("注：", "注:", "说明：", "说明:")) and any(
        hint in clean for hint in ("去掉", "删除", "填写", "不得", "选其一", "示例", "格式说明")
    ):
        return True
    return False


def _label_text_prefix(raw: str, label: str) -> str:
    target = re.sub(r"[\s\u3000]+", "", label or "")
    if not target:
        return raw.rstrip()
    count = 0
    for index, ch in enumerate(raw):
        if ch.isspace() or ch == "\u3000":
            continue
        count += 1
        if count >= len(target):
            return raw[: index + 1].rstrip()
    return raw.rstrip()


def _paragraph_label(text: str) -> tuple[str, str, bool] | None:
    raw = (text or "").strip()
    if not raw or _is_instruction(raw):
        return None
    inline = _inline_label(raw)
    if inline:
        key, prefix = inline
        return key, prefix, False
    clean = _normalize_label(raw)
    if not clean:
        return None
    if "姓名" in clean and "学号" in clean and len(clean) <= 16:
        return "author_student_id", raw.rstrip() + "：", False
    if ("指导教师" in clean or "指导老师" in clean) and "职称" in clean and len(clean) <= 18:
        return "advisor_title_combined", raw.rstrip() + "：", False
    if clean.startswith(("完成日期", "完成时间")) and len(clean) <= 8:
        label = "完成日期" if clean.startswith("完成日期") else "完成时间"
        return "date", _label_text_prefix(raw, label) + "：", False
    if "年月日" in clean and len(clean) <= 8:
        return "date", "", True
    key = LABEL_ALIASES.get(clean)
    if key:
        return key, _label_text_prefix(raw, clean) + "：", False
    has_style_note = bool(re.search(r"[（(][^）)]*(?:黑体|宋体|字体|字号|小[一二三四]|三号|二号)[^）)]*[）)]", raw))
    if ("副题名" in clean or "副标题" in clean) and (has_style_note or clean.startswith(("毕业论文", "毕业设计", "论文", "题目"))):
        return "title_sub", "", True
    if ("题名" in clean or "题目" in clean) and (has_style_note or clean in ("论文题目", "题目", "毕业论文题目", "毕业论文设计题目", "毕业设计题目")):
        return "title", "", True
    return None


def _paragraph_location(text: str, paragraph_index: int) -> dict | None:
    """Build a fill template for one cover paragraph, preserving non-field text."""
    raw = (text or "").strip()
    if not raw or _is_instruction(raw):
        return None
    colon_positions = [match.start() for match in re.finditer(r"[:：]", raw)]
    label_starts: list[int] = []
    previous_end = 0
    for colon in colon_positions:
        chunk = raw[previous_end:colon]
        stripped = chunk.lstrip()
        label_starts.append(previous_end + (len(chunk) - len(stripped)))
        previous_end = colon + 1
    spans: list[tuple[int, int, int, str]] = []
    for ci, colon in enumerate(colon_positions):
        clean = _normalize_label(raw[label_starts[ci]:colon])
        key = LABEL_ALIASES.get(clean)
        if key:
            spans.append((ci, label_starts[ci], colon + 1, key))
    if spans:
        pieces: list[str] = []
        cursor = 0
        for si, (ci, start, colon_end, key) in enumerate(spans):
            value_end = label_starts[ci + 1] if ci + 1 < len(label_starts) else len(raw)
            next_start = spans[si + 1][1] if si + 1 < len(spans) else len(raw)
            middle = raw[value_end:next_start]
            pieces.append(raw[cursor:start])
            pieces.append(raw[start:colon_end])
            pieces.append("${" + key + "}")
            if colon_end < value_end and (middle.strip() or si + 1 < len(spans) or raw[value_end:].strip()):
                pieces.append(" ")
            pieces.append(middle)
            cursor = next_start
        pieces.append(raw[cursor:])
        return {
            "kind": "para",
            "para": paragraph_index,
            "template": "".join(pieces),
            "keys": [span[3] for span in spans],
        }
    found = _paragraph_label(raw)
    if not found:
        return None
    key, prefix, replace = found
    template = "${" + key + "}" if replace else prefix + "${" + key + "}"
    return {"kind": "para", "para": paragraph_index, "template": template, "keys": [key]}


def _paragraph_text(p) -> str:
    return _clean("".join(node.text or "" for node in p.iter(W + "t")))


def cover_blocks(doc) -> list:
    """Return the body elements that make up the cover page of a document."""
    body = doc.element.body
    children = [child for child in body.iterchildren() if child.tag != W + "sectPr"]
    cut = len(children)
    for index, child in enumerate(children):
        if child.tag != W + "p":
            continue
        ppr = child.find(W + "pPr")
        if ppr is not None and ppr.find(W + "sectPr") is not None:
            cut = index
            break
    children = children[:cut]
    for index, child in enumerate(children):
        if child.tag != W + "p":
            continue
        text = re.sub(r"\s+", "", _paragraph_text(child))
        if not text:
            continue
        if re.fullmatch(r"(?:摘\s*要|abstract|目\s*录|关键词|key\s*words?)(?:[:：].*)?", text, re.I):
            cut = index
            break
        if re.match(r"^[一二三四五六七八九十]+、", text):
            cut = index
            break
    return [
        child
        for child in children[:cut]
        if not (child.tag == W + "p" and _is_instruction(_paragraph_text(child)))
    ]


def _run_size(run) -> float:
    rpr = run.find(W + "rPr")
    if rpr is None:
        return 0.0
    size = rpr.find(W + "sz")
    if size is None or not size.get(W + "val"):
        return 0.0
    try:
        return int(size.get(W + "val")) / 2.0
    except (TypeError, ValueError):
        return 0.0


def recognize_cover(doc) -> dict:
    """Extract the fill-in field map, heading text and page setup of a cover."""
    blocks = cover_blocks(doc)
    tables = [child for child in blocks if child.tag == W + "tbl"]
    paragraphs = [child for child in blocks if child.tag == W + "p"]
    fields: dict[str, dict] = {}

    for table_index, table in enumerate(tables):
        rows = table.findall(W + "tr")
        row_texts = [[_cell_text(tc) for tc in row.findall(W + "tc")] for row in rows]
        for row_index, texts in enumerate(row_texts):
            for cell_index, text in enumerate(texts):
                if not text:
                    continue
                key = _label_key(text)
                if key:
                    next_text = texts[cell_index + 1] if cell_index + 1 < len(texts) else ""
                    has_value_cell = cell_index + 1 < len(texts) and not _label_key(next_text) and not _inline_label(next_text)
                    if has_value_cell:
                        fields.setdefault(key, {"kind": "cell", "table": table_index, "row": row_index, "cell": cell_index + 1})
                    else:
                        fields.setdefault(key, {"kind": "cell", "table": table_index, "row": row_index, "cell": cell_index, "prefix": _label_prefix(text)})
                else:
                    inline = _inline_label(text)
                    if inline:
                        key, prefix = inline
                        fields.setdefault(key, {"kind": "cell", "table": table_index, "row": row_index, "cell": cell_index, "prefix": prefix})
        title = fields.get("title")
        if title and title.get("table") == table_index and title.get("kind") == "cell":
            row_index = title["row"]
            if row_index + 1 < len(row_texts):
                next_texts = row_texts[row_index + 1]
                labeled = any(_label_key(text) or _inline_label(text) for text in next_texts)
                if not labeled and next_texts:
                    cell_index = min(int(title.get("cell", 1)), len(next_texts) - 1)
                    fields.setdefault("title_sub", {"kind": "cell", "table": table_index, "row": row_index + 1, "cell": cell_index})

    for paragraph_index, paragraph in enumerate(paragraphs):
        text = _paragraph_text(paragraph)
        if not text:
            continue
        if paragraph.find(".//" + W + "drawing") is not None or paragraph.find(".//" + W + "pict") is not None:
            continue
        location = _paragraph_location(text, paragraph_index)
        if not location:
            continue
        for key in location.get("keys") or []:
            fields.setdefault(key, location)

    candidates = [(_paragraph_text(p), max((_run_size(r) for r in p.iter(W + "r")), default=0.0)) for p in paragraphs]
    candidates = [(text, size) for text, size in candidates if text]
    heading = ""
    heading_candidates = [item for item in candidates if re.search(r"(论文|设计|报告|课程|作业)", item[0])]
    if heading_candidates:
        heading = max(heading_candidates, key=lambda item: item[1])[0]
    issuer = ""
    for text, _size in reversed(candidates):
        if text != heading and re.search(r"(制|教务处|大学|学院|学校)", text) and len(text) <= 30:
            issuer = text
            break

    page: dict[str, int] = {}
    try:
        section = doc.sections[0]
        for key, attribute in (
            ("width_twips", "page_width"),
            ("height_twips", "page_height"),
            ("top_twips", "top_margin"),
            ("bottom_twips", "bottom_margin"),
            ("left_twips", "left_margin"),
            ("right_twips", "right_margin"),
            ("header_twips", "header_distance"),
            ("footer_twips", "footer_distance"),
            ("gutter_twips", "gutter"),
        ):
            value = getattr(section, attribute)
            if value is not None:
                page[key] = int(round(value.twips))
    except Exception:
        page = {}

    return {"fields": fields, "heading": heading, "issuer": issuer, "page": page}


def _convert_doc(source: Path, destination: Path) -> Path:
    destination.parent.mkdir(parents=True, exist_ok=True)
    try:
        from .doc_native import build_docx_from_model, extract_doc_model
        from .doc_native import DocNativeError

        try:
            model = extract_doc_model(source, all_tables=True)
        except DocNativeError as exc:
            raise CoverTemplateError(exc.message) from exc
        if model is not None:
            build_docx_from_model(model, destination)
            if destination.is_file():
                return destination
    except CoverTemplateError:
        raise
    except Exception:
        pass
    try:
        from .toc_refresh import convert_legacy_doc_with_word, word_available

        if word_available():
            outcome = convert_legacy_doc_with_word(source, destination)
            if outcome.get("ok") and destination.is_file():
                return destination
    except Exception:
        pass
    for name in ("soffice", "libreoffice"):
        exe = shutil.which(name)
        if not exe:
            continue
        try:
            subprocess.run(
                [exe, "--headless", "--convert-to", "docx", "--outdir", str(destination.parent), str(source)],
                capture_output=True,
                text=True,
                timeout=75,
                check=False,
            )
        except Exception:
            continue
        candidate = destination.parent / (source.stem + ".docx")
        if candidate.is_file():
            return candidate
    raise CoverTemplateError("旧版 .doc 封面需要先转换为 .docx；当前设备无法转换时，请用 Word/WPS 另存为 .docx 后再上传。")


def cover_to_docx(source: Path, original_filename: str, workdir: Path) -> Path:
    suffix = Path(original_filename or source.name).suffix.lower()
    if suffix == ".docx":
        return source
    if suffix == ".doc":
        return _convert_doc(source, workdir / "cover.docx")
    raise CoverTemplateError("封面模板仅支持 .docx 或 .doc 文件。")


def _validate_fields(info: dict) -> None:
    fields = info.get("fields") or {}
    if len(fields) < 2:
        found = "、".join(KEY_LABELS.get(key, key) for key in fields) or "无"
        raise CoverTemplateError(
            f"没有识别到足够的封面信息栏（已识别：{found}）。请上传包含“题目、作者、学号、所属学院、专业年级、指导教师、职称、完成时间”等栏目且只含封面页的 Word 模板。"
        )


class CoverTemplateStore:
    def __init__(self, runtime: Path):
        self.root = Path(runtime) / "cover_template"
        self.docx_path = self.root / "cover.docx"
        self.info_path = self.root / "info.json"

    def active_path(self) -> Path | None:
        if self.docx_path.is_file() and self.info_path.is_file():
            return self.docx_path
        return None

    def active_info(self) -> dict | None:
        if self.active_path() is None:
            return None
        try:
            data = json.loads(self.info_path.read_text(encoding="utf-8"))
        except Exception:
            return None
        return data if isinstance(data, dict) else None

    def active_name(self) -> str:
        info = self.active_info()
        return (info or {}).get("source_name") or ""

    def summary(self) -> dict:
        info = self.active_info()
        if info is None:
            return {
                "active": False,
                "builtin": True,
                "filename": "内置封面（本科生毕业论文）",
                "heading": "本科生毕业论文",
                "issuer": "吉首大学教务处制",
                "fields": [KEY_LABELS[key] for key in BUILTIN_FIELDS],
                "fields_count": len(BUILTIN_FIELDS),
            }
        fields = info.get("fields") or {}
        return {
            "active": True,
            "builtin": False,
            "filename": info.get("source_name") or "自定义封面.docx",
            "heading": info.get("heading") or "",
            "issuer": info.get("issuer") or "",
            "fields": [KEY_LABELS.get(key, key) for key in fields],
            "fields_count": len(fields),
        }

    def save(self, source: Path, original_filename: str) -> dict:
        self.root.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix="yelv-cover-") as tmp:
            docx_path = cover_to_docx(Path(source), original_filename, Path(tmp))
            try:
                document = Document(str(docx_path))
            except Exception as exc:
                raise CoverTemplateError("无法读取封面模板，请确认上传的是有效的 Word 文档。") from exc
            info = recognize_cover(document)
            _validate_fields(info)
            info["version"] = 1
            info["source_name"] = Path(original_filename).name
            temporary = self.docx_path.with_name("cover.tmp.docx")
            shutil.copyfile(docx_path, temporary)
            temporary.replace(self.docx_path)
            info_tmp = self.info_path.with_name("info.tmp.json")
            info_tmp.write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
            info_tmp.replace(self.info_path)
        return self.summary()

    def reset(self) -> dict:
        for path in (self.docx_path, self.info_path):
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass
        try:
            shutil.rmtree(self.root, ignore_errors=True)
        except Exception:
            pass
        return self.summary()
