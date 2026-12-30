from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml import etree

from .ooxml import A_NS, M_NS, PIC_NS, R_NS, W_NS

W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"
A = f"{{{A_NS}}}"
PIC = f"{{{PIC_NS}}}"


@dataclass
class RawBlock:
    kind: str
    element: Any
    text: str = ""
    has_image: bool = False
    has_math: bool = False
    style_name: str = ""
    outline: int | None = None


@dataclass
class ThesisModel:
    metadata: dict[str, str] = field(default_factory=dict)
    subtitle_raw: bool = False
    cn_abstract: str | None = None
    cn_keywords: list[str] = field(default_factory=list)
    en_title: str | None = None
    en_author: str | None = None
    en_affiliation: str | None = None
    en_abstract: str | None = None
    en_keywords: list[str] = field(default_factory=list)
    author: str | None = None
    affiliation: str | None = None
    body: list[dict] = field(default_factory=list)
    warnings: list[dict] = field(default_factory=list)
    source_flags: dict[str, Any] = field(default_factory=dict)
    input_chars: dict[str, Any] = field(default_factory=dict)


LABEL_ALIASES = {
    "论文题目": "title", "题目": "title", "题目": "title", "作者姓名": "author", "作者": "author", "姓名": "author",
    "学号": "student_id", "所属学院": "college", "学院": "college", "专业年级": "major_grade", "专业": "major",
    "年级": "grade", "指导教师": "advisor", "指导老师": "advisor", "导师": "advisor", "职称": "advisor_title",
    "完成时间": "date", "日期": "date", "学生姓名": "author", "任课教师": "advisor",
}
FIELD_RE = re.compile(
    r"(论文题目|题\s*目|题目|作者姓名|作\s*者|作者|姓\s*名|学生姓名|学\s*号|所属学院|学\s*院|专业年级|专\s*业|年\s*级|指导教师|指导老师|导\s*师|任课教师|职\s*称|完成时间|日\s*期)\s*[:：]"
)
DECORATIVE_RE = re.compile(
    r"^(?:吉首大学|吉首大学教务处制|本科生毕业论文|本科毕业论文|课程论文|JISHOU\s+UNIVERSITY|JISHOU\s+UNIVERSITY\s+ENTERPRISE|宋体小二号字)$",
    re.I,
)
CN_ABS_RE = re.compile(r"^摘\s*要\s*(?:[:：]\s*|\s+|$)(.*)$")
CN_KW_RE = re.compile(r"^关\s*键\s*词\s*(?:[:：]\s*|\s+|$)(.*)$")
EN_ABS_RE = re.compile(r"^Abstract(?:\s*[:：]\s*|\s+|$)(.*)$", re.I)
EN_KW_RE = re.compile(r"^Key\s*words?(?:\s*[:：]\s*|\s+|$)(.*)$", re.I)
H1_RE = re.compile(r"^([一二三四五六七八九十百零〇]+、)\s*(.+)$")
H2_RE = re.compile(r"^[（(]\s*([一二三四五六七八九十]+)\s*[）)]\s*(.+)$")
H3_RE = re.compile(r"^([0-9０-９]+)\s*[.．、]\s*(.+)$")
_ROMAN_UNICODE = "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ"
UNICODE_ROMAN_H1_RE = re.compile(rf"^([{_ROMAN_UNICODE}]+)(?:\s*[、.．]\s*|\s+)(.+)$")
ASCII_ROMAN_H1_RE = re.compile(r"^([IVXLCDM]+)\s*[.．、]\s*(.+)$")
ROMAN_H2_RE = re.compile(rf"^[（(]\s*([{_ROMAN_UNICODE}]+|[IVXLCDM]+)\s*[）)]\s*(.+)$")
PAREN_ARABIC_H2_RE = re.compile(r"^[（(]\s*([0-9０-９]+)\s*[）)]\s*(.+)$")
NUM_HEADING_PREFIX_RE = re.compile(r"^\s*([0-9０-９]+(?:\s*[.．]\s*[0-9０-９]+)*)\s*(?:[、.．]\s*|\s+)(.+)$")
LOWER_ROMAN_DOT_RE = re.compile(r"^([ivxlcdm]+)\s*[.．]\s*(.+)$")
ACK_RE = re.compile(r"^致\s*谢\s*(?:[:：]\s*|\s+|$)(.*)$")
REFS_RE = re.compile(r"^参考文献\s*[:：]?\s*$")
APPENDIX_RE = re.compile(r"^附\s*录\s*(?:[A-Za-z0-9一二三四五六七八九十]+)?\s*(?:[:：、.．]|\s|$)")
SUBTITLE_PREFIX_RE = re.compile(r"^\s*(?:——|—|–)\s*\S")
COURSE_LABEL_RE = re.compile(r"^.{0,24}(?:课程论文|课程作业|小组论文|学年论文|期末论文|课程报告|结课论文)$")
NON_NAME_RE = re.compile(r"(分工|成员|小组|组别|学号|目录|摘要|关键词|附录|致谢|参考文献|正文|引言|结论|课题|项目|论文|课程|报告|学院|大学|学校|专业|年级|指导|教师|老师|职称|时间|日期|名单|作业)")
TABLE_CAPTION_RE = re.compile(r"^表\s*(\d+)(?:([.\-—–])\s*(\d+))?(?:\s+|\s*[：:、]\s*)(.*)$")
FIGURE_CAPTION_RE = re.compile(r"^图\s*(\d+)(?:([.\-—–])\s*(\d+))?(?:\s+|\s*[：:、]\s*)(.*)$")
UNIT_RE = re.compile(r"单位\s*[:：]\s*(.+)$")
SOURCE_NOTE_RE = re.compile(r"^(资料来源|数据来源|注)\s*[:：]\s*(.*)$")
TOC_TITLE_RE = re.compile(r"^目\s*录$")
DOT_LEADER_RE = re.compile(r"(?:\.{3,}|…{2,}|·{3,})\s*\d+\s*$")
TITLE_PLACEHOLDER_RE = re.compile(r"^(?:宋体|黑体|待定|\*+|[×xX]+|[_＿\s]+|\.{3,}|…+)$")
DATE_LINE_RE = re.compile(r"^(?:19|20)\d{2}\s*年(?:\s*\d{1,2}\s*月)?(?:\s*\d{1,2}\s*日)?$")


def normalize_space(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n")
    text = text.replace("\u00a0", " ").replace("\u200b", "").replace("\ufeff", "")
    text = re.sub(r"[\t \u3000]+", " ", text)
    text = re.sub(r" *\n[\s]*", " ", text)
    return text.strip(" \t\r\n\u3000\u00a0")


def clean_body_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n")
    text = text.replace("\u00a0", " ").replace("\u200b", "").replace("\ufeff", "")
    text = re.sub(r"[\t\f\v ]+", " ", text)
    text = re.sub(r" *\n+ *", "", text)
    return text.strip(" \t\r\n\u3000\u00a0")


def strip_manual_indent(text: str) -> str:
    return normalize_space(text)


def cjk_count(text: str) -> int:
    return len(re.findall(r"[\u3400-\u4dbf\u4e00-\u9fff]", text or ""))


def _has_image(p_el) -> bool:
    if next(p_el.iter(f"{{{W_NS}}}drawing"), None) is not None:
        return True
    for pict in p_el.iter(f"{{{W_NS}}}pict"):
        if next(pict.iter("{urn:schemas-microsoft-com:vml}imagedata"), None) is not None or next(pict.iter("{urn:schemas-microsoft-com:vml}shape"), None) is not None:
            return True
    return False


def _outline_level(p: Paragraph) -> int | None:
    ppr = p._p.pPr
    if ppr is not None:
        node = ppr.find(qn("w:outlineLvl"))
        if node is not None:
            return int(node.get(qn("w:val")))
    style = p.style
    seen = 0
    while style is not None and seen < 10:
        sppr = style.element.find(qn("w:pPr"))
        if sppr is not None:
            node = sppr.find(qn("w:outlineLvl"))
            if node is not None:
                return int(node.get(qn("w:val")))
        style = style.base_style
        seen += 1
    return None


def _is_annotation(text: str) -> bool:
    if not text:
        return False
    if "←" in text or "↑" in text:
        return True
    if re.search(r"(宋体|黑体|楷体|仿宋|隶书|Times New Roman).{0,12}(小?[一二三四五]号|加粗|居中|缩进|磅)", text) and text.startswith(("（", "(")):
        return True
    return False


def _read_raw_blocks(doc: Document) -> list[RawBlock]:
    blocks: list[RawBlock] = []
    for child in doc.element.body.iterchildren():
        if child.tag == W + "p":
            p = Paragraph(child, doc)
            raw_text = p.text or ""
            text = normalize_space(raw_text)
            has_image = _has_image(child)
            has_math = next(child.iter(M + "oMath"), None) is not None
            if not text and not has_image and not has_math:
                continue
            if _is_annotation(text):
                continue
            blocks.append(RawBlock("p", child, text, has_image, has_math, p.style.name if p.style is not None else "", _outline_level(p)))
        elif child.tag == W + "tbl":
            tbl = Table(child, doc)
            texts = []
            for row in tbl.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        texts.append(normalize_space(cell.text))
            blocks.append(RawBlock("tbl", child, " ".join(texts), False, False, "", None))
    return blocks


def _is_placeholder_value(value: str) -> bool:
    text = normalize_space(value)
    return not text or bool(TITLE_PLACEHOLDER_RE.match(text))


def is_subtitle_line(text: str) -> bool:
    return bool(SUBTITLE_PREFIX_RE.match(text or ""))


def is_course_label(text: str) -> bool:
    clean = re.sub(r"\s+", "", text or "")
    return bool(COURSE_LABEL_RE.match(clean))


def join_subtitle(title: str, subtitle: str) -> str:
    title = normalize_space(title)
    sub = normalize_space(subtitle).lstrip("—–-").strip()
    if not sub:
        return title
    if re.search(r"[—–]", title):
        return title
    return f"{title}——{sub}"


def _title_with_following_subtitle(blocks: list[RawBlock], index: int, title: str, consumed: int) -> tuple[str, int]:
    if index + 1 < len(blocks):
        nxt = blocks[index + 1]
        if nxt.kind == "p" and is_subtitle_line(nxt.text):
            return join_subtitle(title, nxt.text), max(consumed, index + 2)
    return title, consumed


def _form_table_key(text: str) -> str | None:
    clean = re.sub(r"[\s:：]+", "", text or "")
    key = LABEL_ALIASES.get(clean)
    if key == "major":
        return "major_grade"
    if key in ("title", "author", "student_id", "college", "major_grade", "advisor", "advisor_title", "date"):
        return key
    return None


def _looks_like_cover_form_table(block: RawBlock) -> bool:
    if block.kind != "tbl":
        return False
    text = re.sub(r"\s+", "", block.text or "")
    return any(label in text for label in ("学生姓名", "课程名称", "任课教师", "学号", "所属学院", "指导教师"))


def _form_table_fields(block: RawBlock) -> dict[str, str]:
    fields: dict[str, str] = {}
    if block.kind != "tbl":
        return fields
    for tr in block.element.findall(W + "tr"):
        cells = []
        for tc in tr.findall(W + "tc"):
            text = normalize_space("".join(node.text or "" for node in tc.iter(W + "t")))
            cells.append(text)
        i = 0
        while i + 1 < len(cells):
            key = _form_table_key(cells[i])
            if key:
                value = cells[i + 1].strip()
                if not _is_placeholder_value(value):
                    fields.setdefault(key, value)
                i += 2
            else:
                i += 1
    return fields


def _is_front_matter_heading(text: str) -> bool:
    clean = re.sub(r"[\s:：]+", "", text or "")
    return bool(re.fullmatch(r"(?:摘要|abstract|目录|关键词|keywords)", clean, re.I))


def _looks_like_toc_entry(text: str) -> bool:
    clean = normalize_space(text)
    return len(clean) <= 120 and bool(re.search(r"(?:\s|\.{3,}|…+|·{3,})\d+\s*$", clean)) and not clean.endswith("。")
def _parse_fields(text: str) -> dict[str, str]:
    matches = list(FIELD_RE.finditer(text))
    if not matches:
        return {}
    prefix = text[: matches[0].start()].strip(" \u3000")
    if prefix:
        return {}
    found: dict[str, str] = {}
    for i, match in enumerate(matches):
        raw_label = re.sub(r"\s+", "", match.group(1))
        key = LABEL_ALIASES.get(raw_label)
        if not key:
            continue
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        value = normalize_space(text[match.end():end]).strip(" ：:，,;；")
        if key == "major":
            key = "major_grade"
        elif key == "grade":
            key = "major_grade" if "major_grade" not in found else None
        if not key or not value or TITLE_PLACEHOLDER_RE.match(value):
            continue
        if key == "title" and re.search(r"^(宋体|黑体|楷体).{0,8}字$", value):
            continue
        found[key] = value
    return found


def _consume_metadata(blocks: list[RawBlock]) -> tuple[dict[str, str], int, list[dict]]:
    meta: dict[str, str] = {}
    warnings: list[dict] = []
    consumed = 0
    inferred_title = False
    for i, b in enumerate(blocks):
        if b.kind != "p":
            if _looks_like_cover_form_table(b):
                for key, value in _form_table_fields(b).items():
                    if key == "title":
                        if not meta.get("title"):
                            meta["title"] = value
                    elif key not in meta:
                        meta[key] = value
                consumed = i + 1
                continue
            break
        text = b.text
        if not text:
            if b.has_image:
                consumed = i + 1
                continue
            break
        if CN_ABS_RE.match(text) or EN_ABS_RE.match(text) or CN_KW_RE.match(text) or EN_KW_RE.match(text) or TOC_TITLE_RE.match(text):
            break
        if H1_RE.match(text) and len(text) <= 100:
            break
        if DECORATIVE_RE.match(text) or TITLE_PLACEHOLDER_RE.match(text) or _is_annotation(text) or is_course_label(text):
            consumed = i + 1
            continue
        if is_subtitle_line(text):
            if meta.get("title"):
                meta["title"] = join_subtitle(meta["title"], text)
            consumed = i + 1
            continue
        fields = _parse_fields(text)
        if fields:
            for key, value in fields.items():
                if key == "title":
                    meta["title"] = value
                elif key not in meta:
                    meta[key] = value
            consumed = i + 1
            if fields.get("title"):
                meta["title"], consumed = _title_with_following_subtitle(blocks, i, meta["title"], consumed)
            continue
        if "title" not in meta and not b.has_image and text and not TITLE_PLACEHOLDER_RE.match(text) and len(text) <= 120:
            meta["title"], consumed = _title_with_following_subtitle(blocks, i, text, i + 1)
            inferred_title = True
            continue
        break
    if inferred_title:
        warnings.append({"code": "TITLE_INFERRED", "message": "题目未带显式标签，已取正文前首个非空段落，请核对。"})
    return meta, consumed, warnings


def _split_subtitle(text: str, *, english: bool = False) -> tuple[str, str | None]:
    text = normalize_space(text)
    if not english:
        match = re.search(r"\s*(——|—{1,2}|–)\s*", text)
        if match and match.start() > 0 and text[match.start():].strip(" —–"):
            main = text[: match.start()].strip(" ：:—-–")
            sub = text[match.end():].strip()
            return main, "——" + sub if sub else None
        return text, None
    match = re.search(r"\s*(——|—+|–|--)\s*", text)
    if match and match.start() > 0:
        main = text[: match.start()].strip()
        sub = text[match.end():].strip()
        if sub:
            return main, "—" + sub
    return text, None


def split_cn_title(title: str) -> tuple[str, str | None]:
    return _split_subtitle(title, english=False)


def split_en_title(title: str) -> tuple[str, str | None]:
    return _split_subtitle(title, english=True)


def split_keywords(raw: str, *, chinese: bool) -> list[str]:
    text = normalize_space(raw).strip(" ：:；;")
    if not text:
        return []
    if "；" in text or ";" in text:
        parts = re.split(r"\s*[；;]\s*", text)
    else:
        parts = re.split(r"\s*[，,、]\s*", text)
    return [p.strip(" ；;，,") for p in parts if p.strip(" ；;，,")]


def _looks_english(text: str) -> bool:
    letters = len(re.findall(r"[A-Za-z]", text))
    cjk = cjk_count(text)
    return letters >= 4 and letters > cjk * 2


def _looks_affiliation(text: str, english: bool = False) -> bool:
    if english:
        return bool(re.search(r"(University|College|School|Faculty|Department|Institute|Academy)", text, re.I)) or bool(re.search(r"\(.*,.*\)", text))
    return bool(re.search(r"(大学|学院|学校|研究院|研究所|系\b|中国|省|市)", text)) and len(text) <= 100


def _parse_front(raw: list[RawBlock], meta: dict[str, str], warnings: list[dict]) -> tuple[ThesisModel, int]:
    model = ThesisModel(metadata=dict(meta), warnings=warnings)
    model.author = meta.get("author")
    model.affiliation = None
    n = len(raw)

    # Locate the first top-level chapter; everything before it is front matter.
    # Headings such as 摘要/Abstract use Heading 1 in many source files and must
    # stay in the front matter, and an imported TOC must not be mistaken for body.
    first_body = n
    for i, b in enumerate(raw):
        if b.kind == "tbl":
            if _looks_like_cover_form_table(b):
                continue
            first_body = i
            break
        if b.kind == "p" and not b.has_image:
            text = b.text
            if DECORATIVE_RE.match(text) or TITLE_PLACEHOLDER_RE.match(text):
                continue
            if (b.style_name or "").upper().startswith("TOC") or DOT_LEADER_RE.search(text):
                continue
            if b.outline is None and _looks_like_toc_entry(text):
                continue
            if _is_front_matter_heading(text):
                continue
            # Chapter headings may be numbered as "一、", "1 xxx" or "I. xxx", and may
            # also be identified by a Word Heading 1 style (outline level 0).
            if _heading_level_plain(text) == 1 or b.outline == 0:
                first_body = i
                break
    model.subtitle_raw = bool(re.search(r"—|–", meta.get("title", "")))

    state = "pre_cn"
    i = 0
    skipped_toc = False
    while i < first_body:
        b = raw[i]
        text = b.text
        if b.kind != "p" or not text:
            if _looks_like_cover_form_table(b):
                for key, value in _form_table_fields(b).items():
                    if key == "title":
                        if not model.metadata.get("title"):
                            model.metadata["title"] = value
                    else:
                        model.metadata[key] = value
            else:
                warnings.append({"code": "FRONT_NONPARAGRAPH_SKIPPED", "message": "题名/摘要区存在非文字对象，未纳入前置部分。"})
            i += 1
            continue
        style_upper = (b.style_name or "").upper()
        if TOC_TITLE_RE.match(text):
            skipped_toc = True
            i += 1
            continue
        if style_upper.startswith("TOC"):
            skipped_toc = True
            i += 1
            continue
        if skipped_toc and (DOT_LEADER_RE.search(text) or _looks_like_toc_entry(text)):
            i += 1
            continue
        if skipped_toc:
            skipped_toc = False
        if DATE_LINE_RE.match(text) and state in ("pre_cn", "en_title", "en_pre", "en_author"):
            if not model.metadata.get("date"):
                model.metadata["date"] = normalize_space(text)
            i += 1
            continue
        m = CN_ABS_RE.match(text)
        if m:
            chunk = m.group(1).strip()
            if model.cn_abstract:
                model.cn_abstract += chunk
            else:
                model.cn_abstract = chunk
            state = "cn_abs"
            i += 1
            continue
        m = CN_KW_RE.match(text)
        if m:
            model.cn_keywords = split_keywords(m.group(1), chinese=True)
            state = "cn_kw"
            i += 1
            continue
        m = EN_ABS_RE.match(text)
        if m and (state in ("cn_kw", "en_pre", "en_title", "pre_en") or re.match(r"^Abstract\s*[:：]", text, re.I)):
            model.en_abstract = m.group(1).strip()
            state = "en_abs"
            i += 1
            continue
        m = EN_KW_RE.match(text)
        if m:
            model.en_keywords = split_keywords(m.group(1), chinese=False)
            state = "en_kw"
            i += 1
            continue
        if (
            state == "pre_cn"
            and model.cn_abstract is None
            and len(text) >= 80
            and not _looks_english(text)
            and not b.style_name.upper().startswith("TOC")
            and not DOT_LEADER_RE.search(text)
            and normalize_space(text) != normalize_space(model.metadata.get("title", ""))
            and _keyword_line_ahead(raw, i, first_body)
        ):
            # Unlabelled abstract paragraph followed by a "关键词：" line.
            model.cn_abstract = text
            state = "cn_abs"
            i += 1
            continue
        if state == "cn_abs":
            joiner = "" if cjk_count(text) else " "
            model.cn_abstract = (model.cn_abstract or "") + joiner + text
            i += 1
            continue
        if state == "cn_kw":
            if text.startswith(("关键词", "关键字")):
                i += 1
                continue
            if _looks_english(text):
                state = "en_pre"
            elif _is_keyword_continuation(b):
                model.cn_keywords = split_keywords("；".join(model.cn_keywords + [text]), chinese=True)
                i += 1
                continue
            else:
                state = "pre_cn"
        if state == "en_abs":
            model.en_abstract = (model.en_abstract or "") + " " + text
            i += 1
            continue
        if state == "en_kw":
            model.en_keywords = split_keywords("; ".join(model.en_keywords + [text]), chinese=False)
            i += 1
            continue
        if state == "en_title":
            if not model.en_author and len(text.split()) <= 8 and len(text) <= 60 and not _looks_affiliation(text, True):
                model.en_author = text
                state = "en_author"
                i += 1
                continue
            state = "en_pre"
        if state == "en_author":
            if _looks_affiliation(text, True):
                model.en_affiliation = text
                state = "en_pre"
                i += 1
                continue
            state = "en_pre"
        if state == "en_pre":
            if not model.en_title and _looks_english(text):
                model.en_title = text
                state = "en_title"
                i += 1
                continue
            if model.en_title and not model.en_author and len(text.split()) <= 8 and len(text) <= 60 and not _looks_affiliation(text, True):
                model.en_author = text
                state = "en_author"
                i += 1
                continue
            if model.en_title and not model.en_affiliation and _looks_affiliation(text, True):
                model.en_affiliation = text
                state = "en_pre"
                i += 1
                continue
            if _looks_english(text) and not CN_ABS_RE.match(text):
                # A further English line before the abstract is most likely a wrapped title.
                if not model.en_abstract and model.en_title and len(text) < 160 and not _looks_affiliation(text, True):
                    if not model.en_author or len(text.split()) > 4:
                        model.en_title = (model.en_title or "") + " " + text
                        i += 1
                        continue
            i += 1
            continue
        # state == pre_cn: title/author/affiliation lines not consumed as labelled metadata.
        if state == "pre_cn" and is_subtitle_line(text) and model.metadata.get("title"):
            model.metadata["title"] = join_subtitle(model.metadata["title"], text)
            model.subtitle_raw = True
            i += 1
            continue
        if DECORATIVE_RE.match(text) or _is_annotation(text) or is_course_label(text):
            i += 1
            continue
        if model.metadata.get("title") and normalize_space(text) == normalize_space(model.metadata["title"]):
            i += 1
            continue
        if _looks_english(text) and not model.cn_abstract:
            if not model.en_title:
                model.en_title = text
                state = "en_title"
                i += 1
                continue
        if not model.cn_abstract and CN_ABS_RE.match(text):
            continue
        if model.author is None and len(text) <= 24 and not re.search(r"[，。；：,.;:!?！？]", text) and not _looks_affiliation(text) and not NON_NAME_RE.search(text):
            model.author = text
            i += 1
            continue
        if model.affiliation is None and _looks_affiliation(text):
            model.affiliation = text
            i += 1
            continue
        # A Chinese title repeated or a subtitle line is redundant with cover metadata.
        i += 1

    model.source_flags["had_existing_toc"] = skipped_toc
    return model, first_body


def _keyword_line_ahead(raw: list[RawBlock], start: int, end: int) -> bool:
    for j in range(start + 1, end):
        b = raw[j]
        if b.kind != "p":
            continue
        if CN_KW_RE.match(b.text):
            return True
        if b.outline == 0 or _heading_level_plain(b.text) == 1:
            return False
    return False


def _is_keyword_continuation(b: RawBlock) -> bool:
    text = b.text
    if not text or len(text) > 80 or text.endswith("。"):
        return False
    if b.outline is not None and 0 <= b.outline <= 2:
        return False
    if _heading_level_plain(text) is not None:
        return False
    if re.match(r"^\d+(?:\.\d+)*\s*[\u4e00-\u9fffA-Za-z]", text):
        return False
    return True


def _leading_number_parts(text: str) -> list[str] | None:
    m = re.match(r"^\s*([0-9０-９]+(?:\s*[.．]\s*[0-9０-９]+)*)", text)
    if not m:
        return None
    return [unicodedata.normalize("NFKC", part) for part in re.split(r"\s*[.．]\s*", m.group(1))]


def _h3_rest_ok(rest: str) -> bool:
    rest = rest.strip()
    if not rest:
        return False
    if "。" in rest:
        head, tail = rest.split("。", 1)
        return len(head) <= 40 if tail.strip() else len(head) <= 60
    return len(rest.rstrip("．.")) <= 40


def _heading_level_plain(text: str) -> int | None:
    if H1_RE.match(text) and len(text) <= 120:
        return 1
    if H2_RE.match(text) and len(text) <= 100:
        return 2
    if ROMAN_H2_RE.match(text) and len(text) <= 100 and "。" not in text:
        return 2
    parts = _leading_number_parts(text)
    if parts and len(parts) >= 2:
        after = re.sub(r"^\s*[0-9０-９]+(?:\s*[.．]\s*[0-9０-９]+)+", "", text, count=1)
        after = after.lstrip(" .．、\t")
        if len(parts) >= 3:
            return 3 if _h3_rest_ok(after) else None
        if after and "。" not in after and len(text) <= 100 and len(after) <= 80:
            return 2
        return None
    if (UNICODE_ROMAN_H1_RE.match(text) or ASCII_ROMAN_H1_RE.match(text)) and len(text) <= 100 and "。" not in text:
        return 1
    m = H3_RE.match(text)
    if m:
        if _h3_rest_ok(m.group(2).strip()):
            return 3
    return None


_CN_DIGITS = "零一二三四五六七八九"
_CN_NUM_MAP = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_CN_UNIT_MAP = {"十": 10, "百": 100, "千": 1000}


def _int_to_cn(number: int) -> str:
    if number <= 0:
        return str(number)
    if number < 10:
        return _CN_DIGITS[number]
    if number < 20:
        return "十" + (_CN_DIGITS[number % 10] if number % 10 else "")
    if number < 100:
        tens, ones = divmod(number, 10)
        return _CN_DIGITS[tens] + "十" + (_CN_DIGITS[ones] if ones else "")
    if number < 1000:
        hundreds, rem = divmod(number, 100)
        text = _CN_DIGITS[hundreds] + "百"
        if rem == 0:
            return text
        if rem < 10:
            return text + "零" + _CN_DIGITS[rem]
        tens, ones = divmod(rem, 10)
        return text + ("一" if tens == 1 else _CN_DIGITS[tens]) + "十" + (_CN_DIGITS[ones] if ones else "")
    return str(number)


def _cn_to_int(text: str) -> int | None:
    total = 0
    current = 0
    seen = False
    for ch in text:
        if ch in _CN_NUM_MAP:
            current = _CN_NUM_MAP[ch]
            seen = True
        elif ch in _CN_UNIT_MAP:
            if current == 0:
                current = 1
            total += current * _CN_UNIT_MAP[ch]
            current = 0
            seen = True
        else:
            return None
    value = total + current
    return value if seen and value > 0 else None


def _is_roman_prefixed(text: str) -> bool:
    return bool(
        ROMAN_H2_RE.match(text)
        or UNICODE_ROMAN_H1_RE.match(text)
        or ASCII_ROMAN_H1_RE.match(text)
        or LOWER_ROMAN_DOT_RE.match(text)
    )


def _convert_heading_text(text: str, level: int, number: int) -> tuple[str, bool]:
    """Convert numeric/Roman heading prefixes into the template's Chinese numbering."""
    if level == 1 and H1_RE.match(text):
        return _normal_h1(text), False
    if level == 2 and H2_RE.match(text):
        return _normal_h2(text), False
    title = None
    m = ROMAN_H2_RE.match(text) or PAREN_ARABIC_H2_RE.match(text)
    if m:
        title = m.group(2).strip()
    if title is None:
        for rx in (UNICODE_ROMAN_H1_RE, ASCII_ROMAN_H1_RE, LOWER_ROMAN_DOT_RE):
            m = rx.match(text)
            if m:
                title = m.group(2).strip()
                break
    if title is None:
        m = NUM_HEADING_PREFIX_RE.match(text)
        if m:
            if level == 3 and len(_leading_number_parts(text) or []) < 3:
                # Existing template-style "1.标题" is already in the required format.
                return normalize_space(text), False
            title = m.group(2).strip()
    if title is None:
        return normalize_space(text), False
    if level == 1:
        return f"{_int_to_cn(number)}、{title}", True
    if level == 2:
        return f"（{_int_to_cn(number)}）{title}", True
    return f"{number}.{title}", True


def _normal_h1(text: str) -> str:
    m = H1_RE.match(text)
    if m:
        return m.group(1) + m.group(2).strip()
    return normalize_space(text)


def _normal_h2(text: str) -> str:
    m = H2_RE.match(text)
    if m:
        return f"（{m.group(1)}）{m.group(2).strip()}"
    return normalize_space(text)


def _parse_h3(text: str, level_signal: bool, warnings: list[dict]) -> tuple[str | None, str | None]:
    m = H3_RE.match(text)
    if not m:
        if level_signal:
            warnings.append({"code": "H3_NUMBER_MISSING", "message": f"样式标为三级标题但缺少阿拉伯数字序号：“{text[:30]}”。已按三级标题字体处理。"})
            return normalize_space(text), None
        return None, None
    number = unicodedata.normalize("NFKC", m.group(1))
    rest = m.group(2).strip()
    if not rest:
        return None, None
    if "。" in rest:
        head, tail = rest.split("。", 1)
        tail = tail.strip()
        if tail:
            if len(head) <= 40:
                return f"{number}.{head}。", tail
            return None, None
        clean = rest.rstrip("。").strip()
        if len(clean) > 60 and not level_signal:
            return None, None
        return f"{number}.{clean}", None
    clean = rest.rstrip("．.").strip()
    if level_signal or len(clean) <= 40:
        return f"{number}.{clean}", None
    return None, None


def _parse_table_caption(text: str) -> dict | None:
    m = TABLE_CAPTION_RE.match(text)
    if not m:
        return None
    title = normalize_space(m.group(4))
    unit = None
    um = UNIT_RE.search(title)
    if um:
        unit = um.group(1).strip(" ：:；;）)")
        title = normalize_space(title[: um.start()]).rstrip(" （(")
    title = title.strip(" ：:、")
    label = f"表{m.group(1)}" + (f"-{m.group(3)}" if m.group(3) else "")
    return {"label": label, "number": m.group(1), "title": title, "unit": unit}


def _parse_figure_caption(text: str) -> dict | None:
    m = FIGURE_CAPTION_RE.match(text)
    if not m or len(text) > 100:
        return None
    title = normalize_space(m.group(4)).strip(" ：:、")
    if not title:
        return None
    label = f"图{m.group(1)}" + (f"-{m.group(3)}" if m.group(3) else "")
    return {"label": label, "number": m.group(1), "title": title}


def _parse_body(raw: list[RawBlock], warnings: list[dict], stats: dict | None = None) -> list[dict]:
    entries: list[dict] = []
    for i, b in enumerate(raw):
        if b.kind == "tbl":
            entries.append({"type": "table", "element": b.element, "caption": None, "notes": []})
        elif b.has_image and not b.has_math:
            entries.append({"type": "figure", "element": b.element, "caption": None})
        else:
            entries.append({"type": "plain", "raw": b})

    consumed: set[int] = set()
    for i, entry in enumerate(entries):
        if entry["type"] == "figure":
            # A caption immediately below wins; otherwise move a caption immediately above.
            for j, target in ((i + 1, "below"), (i - 1, "above")):
                if 0 <= j < len(entries) and j not in consumed and entries[j]["type"] == "plain":
                    cap = _parse_figure_caption(entries[j]["raw"].text)
                    if cap and not entries[j]["raw"].has_math:
                        entry["caption"] = cap
                        consumed.add(j)
                        break
            continue
        if entry["type"] != "table":
            continue
        for j, target in ((i - 1, "above"), (i + 1, "below")):
            if 0 <= j < len(entries) and j not in consumed and entries[j]["type"] == "plain":
                cap = _parse_table_caption(entries[j]["raw"].text)
                if cap and not entries[j]["raw"].has_math:
                    entry["caption"] = cap
                    consumed.add(j)
                    break
        j = i + 1
        while j < len(entries):
            if j in consumed:
                j += 1
                continue
            if entries[j]["type"] != "plain":
                break
            raw_block = entries[j]["raw"]
            nm = SOURCE_NOTE_RE.match(raw_block.text)
            if nm:
                entry["notes"].append(f"{nm.group(1)}：{nm.group(2).strip()}")
                consumed.add(j)
                j += 1
                continue
            break

    out: list[dict] = []
    in_refs = False
    in_appendix = False
    h1_no = 0
    h2_no = 0
    h3_no = 0
    renumbered = 0
    i = 0
    while i < len(entries):
        entry = entries[i]
        if i in consumed:
            i += 1
            continue
        if entry["type"] in ("table", "figure"):
            if entry["type"] == "table" and not entry["caption"]:
                warnings.append({"code": "TABLE_CAPTION_MISSING", "message": "发现一个没有相邻表题的表格，已套用三线表样式，请人工补充表题。"})
            if entry["type"] == "figure" and not entry["caption"]:
                warnings.append({"code": "FIGURE_CAPTION_MISSING", "message": "发现一幅没有相邻图名的插图，已居中保留，请人工补充图名。"})
            out.append(entry)
            i += 1
            continue
        b = entry["raw"]
        text = b.text.strip()
        if not text:
            i += 1
            continue
        am = ACK_RE.match(text)
        if am and not in_refs:
            rest = am.group(1).strip()
            if not rest:
                parts: list[str] = []
                j = i + 1
                while j < len(entries) and j not in consumed and entries[j]["type"] == "plain":
                    nxt = entries[j]["raw"].text
                    if REFS_RE.match(nxt) or ACK_RE.match(nxt):
                        break
                    parts.append(clean_body_text(nxt))
                    j += 1
                rest = "".join(parts)
                i = j - 1
            content = rest.lstrip(" ：:　 ")
            out.append({"type": "ack", "text": "致谢：" + content, "content": content})
            i += 1
            continue
        if REFS_RE.match(text):
            out.append({"type": "ref_heading"})
            in_refs = True
            i += 1
            continue
        if APPENDIX_RE.match(text) and len(text) <= 120:
            out.append({"type": "appendix_heading", "text": normalize_space(text)})
            in_refs = False
            in_appendix = True
            i += 1
            continue
        if in_refs:
            out.append({"type": "ref", "text": normalize_space(text)})
            i += 1
            continue
        if in_appendix:
            out.append({"type": "body", "text": clean_body_text(text), "had_math": b.has_math})
            i += 1
            continue
        level = _heading_level_plain(text)
        style_level = b.outline + 1 if b.outline is not None and 0 <= b.outline <= 2 else None
        if level is None:
            level = style_level
        elif style_level is not None and _is_roman_prefixed(text):
            # A Roman numeral's level is not encoded in its value; trust the paragraph style.
            level = style_level
        elif style_level is not None and style_level < 3 and level == 3:
            # "2. 标题" can be an H1/H2 in numeric-numbering documents; trust the style.
            if H3_RE.match(text) and len(_leading_number_parts(text) or []) == 1:
                level = style_level
        if level == 1:
            h1_no += 1
            h2_no = 0
            h3_no = 0
            m_h1 = H1_RE.match(text)
            if m_h1:
                parsed = _cn_to_int(m_h1.group(1).rstrip("、"))
                if parsed:
                    h1_no = parsed
            heading_text, changed = _convert_heading_text(text, 1, h1_no)
            renumbered += int(changed)
            out.append({"type": "h1", "text": heading_text})
            if len(text) > 80:
                warnings.append({"code": "H1_LONG", "message": f"一级标题较长，请确认未与正文连写：“{text[:32]}…”"})
        elif level == 2:
            h2_no += 1
            h3_no = 0
            m_h2 = H2_RE.match(text)
            if m_h2:
                parsed = _cn_to_int(m_h2.group(1))
                if parsed:
                    h2_no = parsed
            heading_text, changed = _convert_heading_text(text, 2, h2_no)
            renumbered += int(changed)
            out.append({"type": "h2", "text": heading_text})
        elif level == 3:
            h3_no += 1
            heading_text, changed = _convert_heading_text(text, 3, h3_no)
            renumbered += int(changed)
            htext, inline = _parse_h3(heading_text, b.outline == 2, warnings)
            if htext is not None:
                out.append({"type": "h3", "text": htext, "inline_body": inline})
            else:
                out.append({"type": "body", "text": clean_body_text(text), "had_math": b.has_math})
                if H3_RE.match(text) or _leading_number_parts(text):
                    warnings.append({"code": "H3_AMBIGUOUS", "message": f"数字编号段落未能确定是三级标题还是列表正文，保留为正文：“{text[:28]}…”"})
        else:
            if b.has_math:
                out.append({"type": "formula", "element": b.element, "text": clean_body_text(text)})
            else:
                out.append({"type": "body", "text": clean_body_text(text)})
        i += 1
    if stats is not None:
        stats["renumbered_headings"] = renumbered
    return out


def _source_flags(doc: Document) -> dict[str, Any]:
    root = doc.element
    xml = etree.tostring(root, encoding="unicode")
    flags: dict[str, Any] = {}
    flags["tracked_changes"] = any(f"<w:{tag}" in xml for tag in ("ins ", "del ", "moveFrom ", "moveTo "))
    flags["comments"] = "commentReference" in xml or "commentRangeStart" in xml
    flags["textboxes"] = "txbxContent" in xml
    flags["equations"] = ("<m:oMath" in xml) or bool(root.findall(".//" + M + "oMath"))
    flags["fields"] = bool(root.findall(".//" + W + "fldChar")) or "<w:fldSimple" in xml
    flags["has_sect_headers"] = any(sect.header_distance is not None for sect in doc.sections)
    return flags


def analyze_document(doc: Document) -> ThesisModel:
    raw = _read_raw_blocks(doc)
    flags = _source_flags(doc)
    meta, consumed, warnings = _consume_metadata(raw)
    if "college" not in meta or not meta.get("college"):
        meta["college"] = "商学院"
        flags["college_defaulted"] = True
    remaining = raw[consumed:]
    model, first_body = _parse_front(remaining, meta, warnings)
    body_stats: dict[str, Any] = {}
    model.body = _parse_body(remaining[first_body:], warnings, body_stats)
    model.source_flags = flags
    model.source_flags["renumbered_headings"] = body_stats.get("renumbered_headings", 0)
    for key, value in model.metadata.items():
        if value:
            meta[key] = value
    if meta.get("college") and meta["college"] != "商学院":
        flags["college_defaulted"] = False
    model.metadata = meta
    if not model.en_title and model.en_abstract:
        model.en_title = None
    if not model.affiliation and model.en_affiliation:
        model.affiliation = None
    return model
