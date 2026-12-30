from __future__ import annotations

import io
import re
import unicodedata
import uuid
from collections import defaultdict
from copy import deepcopy
from dataclasses import dataclass, field
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.parts.image import ImagePart

from .cover_templates import BUILTIN_FIELDS as BUILTIN_COVER_FIELDS
from .cover_templates import cover_blocks, recognize_cover
from .citations import _split_citation as split_citation_marker
from .analyzer import (
    ThesisModel,
    cjk_count,
    clean_body_text,
    normalize_space,
    split_cn_title,
    split_en_title,
)
from .ooxml import (
    LATIN,
    SONG,
    W_NS,
    XML_NS,
    add,
    make_field,
    make_paragraph,
    make_pPr,
    make_rpr,
    make_run,
    make_tab_run,
    sub,
    w,
)
from .rules import load_ruleset

from .paths import resource_root

ROOT = resource_root()
W_NS_LOCAL = W_NS
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
R_LINK = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link"

_CROSSREF_RE = re.compile(
    r"(?P<kind>(?:(?<!代)(?<!发)(?<!列)(?<!报)(?<!课)(?<!年)(?<!词)(?<!附)表"
    r"|(?<!试)(?<!意)(?<!地)(?<!版)(?<!插)(?<!绘)(?<!构)(?<!草)(?<!蓝)图))"
    r"\s*(?P<num>[0-9０-９]+(?:\s*[-—–.．]\s*[0-9０-９]+)?)"
)


def _normalize_ref_label(text: str) -> str:
    value = unicodedata.normalize("NFKC", text or "")
    value = re.sub(r"[\s\u3000]+", "", value)
    return value.replace("．", ".").replace("—", "-").replace("–", "-")


def _wrap_run_bookmark(paragraph, run, name: str, bookmark_id: int) -> None:
    start = sub("bookmarkStart", id=str(bookmark_id), name=name)
    end = sub("bookmarkEnd", id=str(bookmark_id))
    run.addprevious(start)
    run.addnext(end)


@dataclass
class BuildResult:
    document: Any
    metrics: dict[str, Any] = field(default_factory=dict)
    toc_items: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[dict[str, Any]] = field(default_factory=list)
    unsupported: list[dict[str, Any]] = field(default_factory=list)


class DocumentFormatter:
    def __init__(self, doc, model: ThesisModel, ruleset: dict | None = None, *, cover_template=None, cover_name: str | None = None):
        self.doc = doc
        self.model = model
        self.ruleset = ruleset or load_ruleset()
        self.rd = {r["id"]: r for r in self.ruleset["rules"]}
        self.fonts = self.ruleset["units"]["east_asian_fonts"]
        self.latin = self.ruleset["units"]["latin_font"]
        self.sizes = self.ruleset["font_sizes_pt"]
        self.citation_re = re.compile(self.rd["body.citations"]["spec"]["pattern"])
        self.metrics: dict[str, Any] = defaultdict(int)
        self.toc_items: list[dict[str, Any]] = []
        self.bookmark_ids: dict[str, int] = {}
        self.unsupported: list[dict] = []
        self._pending_blank = False
        self._emitted_main = False
        self._h1_seen = 0
        self._toc_seq = 0
        self._cover_template = cover_template
        self._cover_name = cover_name
        self._cover_page: dict[str, int] | None = None
        self._ref_seq = 0
        self._crossrefs: dict[str, tuple[str, int, str]] = {}
        self._crossref_targets: set[str] = set()
        self._cite_seq = 0
        self._citation_targets: dict[int, tuple[str, int]] = {}
        self._citation_field_targets: set[int] = set()
        self._ref_num_id: int | None = None

    def s(self, rule_id: str) -> dict:
        return self.rd[rule_id]["spec"]

    def _page_margins_twips(self) -> tuple[float, float, float, float]:
        mar = self.s("page.margins")
        if all(k in mar for k in ("top_twips", "bottom_twips", "left_twips", "right_twips")):
            return float(mar["top_twips"]), float(mar["bottom_twips"]), float(mar["left_twips"]), float(mar["right_twips"])
        top = bottom = float(mar.get("top_bottom_twips", 1440))
        left = right = float(mar.get("left_right_twips", 1797))
        return top, bottom, left, right

    def _page_size_twips(self) -> tuple[int, int]:
        paper = self.s("page.paper")
        width_cm = paper.get("width_cm")
        height_cm = paper.get("height_cm")
        if width_cm is not None and height_cm is not None:
            return int(round(float(width_cm) * 1440.0 / 2.54)), int(round(float(height_cm) * 1440.0 / 2.54))
        return int(paper.get("width_twips", 11906)), int(paper.get("height_twips", 16838))

    def _content_width_twips(self) -> float:
        width_twips, _height_twips = self._page_size_twips()
        _top, _bottom, left, right = self._page_margins_twips()
        return float(width_twips) - left - right

    def _new_bookmark(self, key: str) -> str:
        self._toc_seq += 1
        name = f"_YlToc{self._toc_seq:03d}"
        self.bookmark_ids[key] = 1000 + self._toc_seq
        return name

    def _collect_toc(self) -> None:
        if self.model.cn_abstract is not None:
            name = self._new_bookmark("cn_abstract")
            self.toc_items.append({"title": "摘要", "level": 1, "bookmark": name, "page": "00", "key": "cn_abstract"})
        if self.model.en_abstract is not None:
            name = self._new_bookmark("en_abstract")
            self.toc_items.append({"title": "Abstract", "level": 1, "bookmark": name, "page": "00", "key": "en_abstract"})
        for i, block in enumerate(self.model.body):
            typ = block["type"]
            if typ in ("h1", "h2"):
                name = self._new_bookmark(f"block:{i}")
                block["bookmark"] = name
                self.toc_items.append({"title": block["text"], "level": 1 if typ == "h1" else 2, "bookmark": name, "page": "00", "key": f"block:{i}"})
            elif typ == "ack":
                name = self._new_bookmark(f"block:{i}")
                block["bookmark"] = name
                self.toc_items.append({"title": "致谢", "level": 1, "bookmark": name, "page": "00", "key": f"block:{i}"})
            elif typ == "ref_heading":
                name = self._new_bookmark(f"block:{i}")
                block["bookmark"] = name
                self.toc_items.append({"title": "参考文献", "level": 1, "bookmark": name, "page": "00", "key": f"block:{i}"})
            elif typ == "appendix_heading":
                name = self._new_bookmark(f"block:{i}")
                block["bookmark"] = name
                self.toc_items.append({"title": block["text"], "level": 1, "bookmark": name, "page": "00", "key": f"block:{i}"})
        return None

    def _collect_crossrefs(self) -> None:
        for block in self.model.body:
            if block.get("type") not in ("table", "figure"):
                continue
            caption = block.get("caption")
            if not caption:
                continue
            label = caption.get("label") or ""
            key = _normalize_ref_label(label)
            if not key:
                continue
            self._ref_seq += 1
            name = f"_YlRef{self._ref_seq:03d}"
            bookmark_id = 5000 + self._ref_seq
            caption["bookmark"] = name
            caption["bookmark_id"] = bookmark_id
            self._crossrefs.setdefault(key, (name, bookmark_id, label))

    def _collect_citation_targets(self) -> None:
        next_number = 1
        for block in self.model.body:
            if block.get("type") != "ref":
                continue
            number = block.get("ref_number")
            try:
                number = int(number) if number is not None else next_number
            except (TypeError, ValueError):
                number = next_number
            next_number = max(next_number, number + 1)
            self._cite_seq += 1
            name = f"_YlCite{self._cite_seq:03d}"
            bookmark_id = 6000 + self._cite_seq
            block["citation_bookmark"] = name
            block["citation_bookmark_id"] = bookmark_id
            self._citation_targets[number] = (name, bookmark_id)

    def _ensure_reference_numbering(self) -> None:
        if not any(block.get("type") == "ref" for block in self.model.body):
            return
        try:
            numbering = self.doc.part.numbering_part.element
        except (KeyError, NotImplementedError):
            from docx.opc.constants import CONTENT_TYPE as CT
            from docx.oxml import parse_xml
            from docx.oxml.ns import nsdecls
            from docx.parts.numbering import NumberingPart

            element = parse_xml(f"<w:numbering {nsdecls('w')}/>")
            part = NumberingPart(PackURI("/word/numbering.xml"), CT.WML_NUMBERING, element, self.doc.part.package)
            self.doc.part.relate_to(part, RT.NUMBERING)
            numbering = element
        abstract_ids: list[int] = []
        for node in numbering.findall(w("abstractNum")):
            try:
                abstract_ids.append(int(node.get(w("abstractNumId"))))
            except (TypeError, ValueError):
                continue
        num_ids: list[int] = []
        for node in numbering.findall(w("num")):
            try:
                num_ids.append(int(node.get(w("numId"))))
            except (TypeError, ValueError):
                continue
        abstract_id = max(abstract_ids, default=-1) + 1
        num_id = max(num_ids, default=0) + 1
        abstract = sub("abstractNum", abstractNumId=str(abstract_id))
        add(abstract, "nsid", val=uuid.uuid4().hex[:8].upper())
        add(abstract, "multiLevelType", val="singleLevel")
        add(abstract, "tmpl", val=uuid.uuid4().hex[:8].upper())
        level = add(abstract, "lvl", ilvl="0")
        add(level, "start", val="1")
        add(level, "numFmt", val="decimal")
        add(level, "lvlText", val="[%1]")
        add(level, "lvlJc", val="left")
        level_ppr = add(level, "pPr")
        tabs = add(level_ppr, "tabs")
        add(tabs, "tab", val="num", pos="420")
        add(level_ppr, "ind", left="420", hanging="420")
        level_rpr = add(level, "rPr")
        add(level_rpr, "rFonts", ascii=self.latin, hAnsi=self.latin, eastAsia=SONG, cs=self.latin)
        add(level_rpr, "sz", val="21")
        add(level_rpr, "szCs", val="21")
        first_num = numbering.find(w("num"))
        if first_num is not None:
            first_num.addprevious(abstract)
        else:
            numbering.append(abstract)
        num = sub("num", numId=str(num_id))
        add(num, "abstractNumId", val=str(abstract_id))
        numbering.append(num)
        self._ref_num_id = num_id

    # ---------- low-level body helpers ----------
    def _append(self, element) -> None:
        self.doc.element.body.sectPr.addprevious(element)

    @staticmethod
    def _blank_paragraph():
        ppr = make_pPr(line_pt=20.0, before_pt=0.0, after_pt=0.0, mark_rpr=make_rpr(cjk=SONG, size=12.0))
        return make_paragraph([], ppr=ppr)

    def _emit(self, elements, *, blank_after: bool = False) -> None:
        if not isinstance(elements, list):
            elements = [elements]
        if self._pending_blank and self._emitted_main:
            self._append(self._blank_paragraph())
        self._pending_blank = False
        for element in elements:
            self._append(element)
            self._emitted_main = True
        self._pending_blank = blank_after

    # ---------- cover ----------
    _PPR_ORDER = (
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
        "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
        "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
        "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
        "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
        "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
        "sectPr", "pPrChange",
    )
    _RPR_ORDER = (
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
        "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
        "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
        "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
        "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
    )

    def _remap_cover_images(self, root, rid_map: dict[str, str]) -> None:
        for node in root.iter():
            for attr in (R_ID, R_EMBED, R_LINK):
                old = node.get(attr)
                if old in rid_map:
                    node.set(attr, rid_map[old])

    def _import_cover_image(self, rel) -> str:
        blob = rel.target_part.blob
        try:
            new_rid, _image = self.doc.part.get_or_add_image(io.BytesIO(blob))
            return new_rid
        except Exception:
            # Formats python-docx cannot parse (SVG, EMF, WMF, ...) are copied
            # verbatim as package parts so Word still renders them.
            content_type = getattr(rel.target_part, "content_type", None) or "application/octet-stream"
            ext = rel.target_part.partname.ext or "bin"
            package = self.doc.part.package
            existing = {str(part.partname) for part in package.iter_parts()}
            index = 1
            while True:
                partname = PackURI(f"/word/media/yelvCover{index}.{ext}")
                if str(partname) not in existing:
                    break
                index += 1
            part = ImagePart(partname, content_type, blob, image=None)
            return self.doc.part.relate_to(part, RT.IMAGE)

    @staticmethod
    def _sort_props(parent, order: tuple[str, ...]) -> None:
        ranking = {tag: index for index, tag in enumerate(order)}
        children = list(parent)
        children.sort(key=lambda child: ranking.get(child.tag.split("}")[-1], 999))
        for child in children:
            parent.remove(child)
        for child in children:
            parent.append(child)

    def _ensure_cover_run_props(self, rpr) -> None:
        rfonts = rpr.find(w("rFonts"))
        if rfonts is None:
            rfonts = sub("rFonts")
            rpr.insert(0, rfonts)
        for key, value in (("ascii", LATIN), ("hAnsi", LATIN), ("eastAsia", SONG), ("cs", LATIN)):
            if not rfonts.get(w(key)):
                rfonts.set(w(key), value)
        if rpr.find(w("sz")) is None:
            rpr.append(sub("sz", val="21"))
        if rpr.find(w("szCs")) is None:
            rpr.append(sub("szCs", val="21"))
        self._sort_props(rpr, self._RPR_ORDER)

    def _isolate_cover_formatting(self, root) -> None:
        # Cover paragraphs were authored against the cover template's Normal
        # style (no indent, single spacing). The target document often carries
        # a body Normal with first-line indents and 1.5 spacing, which would
        # otherwise deform the cover, so pin every property explicitly.
        for p in root.iter(w("p")):
            ppr = p.find(w("pPr"))
            if ppr is None:
                ppr = sub("pPr")
                p.insert(0, ppr)
            tags = {child.tag.split("}")[-1] for child in ppr}
            if "widowControl" not in tags:
                ppr.append(sub("widowControl", val="0"))
            spacing = ppr.find(w("spacing"))
            if spacing is None:
                spacing = sub("spacing")
                ppr.append(spacing)
            for key, value in (("before", "0"), ("after", "0"), ("line", "240"), ("lineRule", "auto")):
                if not spacing.get(w(key)):
                    spacing.set(w(key), value)
            indent = ppr.find(w("ind"))
            if indent is None:
                indent = sub("ind")
                ppr.append(indent)
            for key, value in (("firstLineChars", "0"), ("firstLine", "0"), ("left", "0"), ("right", "0")):
                if indent.get(w(key)) is None:
                    indent.set(w(key), value)
            if "jc" not in tags:
                ppr.append(sub("jc", val="both"))
            mark = ppr.find(w("rPr"))
            if mark is None:
                mark = sub("rPr")
                ppr.append(mark)
            self._ensure_cover_run_props(mark)
            self._sort_props(ppr, self._PPR_ORDER)
            for r in p.iter(w("r")):
                rpr = r.find(w("rPr"))
                if rpr is None:
                    rpr = sub("rPr")
                    r.insert(0, rpr)
                self._ensure_cover_run_props(rpr)

    def _normalize_cover_jishou(self, p) -> None:
        # The template offsets this line with leading full-width spaces carrying
        # letter-spacing; fold the same offset into a left indent (121.2 pt = 2424 twips).
        leading = True
        for run in p.iter(w("r")):
            for node in run.findall(w("t")):
                text = node.text or ""
                if leading:
                    stripped = text.lstrip(" \u3000")
                    if stripped:
                        leading = False
                    node.text = stripped
                    if node.text[:1].isspace() or node.text[-1:].isspace() or "\u3000" in node.text:
                        node.set(f"{{{XML_NS}}}space", "preserve")
        ppr = p.find(w("pPr"))
        if ppr is not None:
            indent = ppr.find(w("ind"))
            if indent is not None:
                indent.set(w("left"), "2424")
                indent.set(w("leftChars"), "0")

    def _set_cover_paragraph(self, p, text: str, *, font: str, size_pt: float, bold: bool, apply_style: bool) -> None:
        template_rpr = None
        for run in p.findall(w("r")):
            rpr = run.find(w("rPr"))
            if rpr is not None:
                template_rpr = deepcopy(rpr)
                break
        if template_rpr is None:
            ppr = p.find(w("pPr"))
            if ppr is not None and ppr.find(w("rPr")) is not None:
                template_rpr = deepcopy(ppr.find(w("rPr")))
        if template_rpr is not None:
            color = template_rpr.find(w("color"))
            if color is not None:
                template_rpr.remove(color)
        for child in list(p):
            if child.tag != w("pPr"):
                p.remove(child)
        if not text:
            return
        for index, line_text in enumerate(text.split("\n")):
            if index:
                br_run = sub("r")
                br_run.append(sub("br"))
                p.append(br_run)
            if not line_text:
                continue
            if apply_style or template_rpr is None:
                p.append(make_run(line_text, cjk=font, latin=font, size=size_pt, bold=bold))
                continue
            run = sub("r")
            run.append(deepcopy(template_rpr))
            node = sub("t")
            if line_text[:1].isspace() or line_text[-1:].isspace() or "  " in line_text or "\u3000" in line_text:
                node.set(f"{{{XML_NS}}}space", "preserve")
            node.text = line_text
            run.append(node)
            p.append(run)

    def _build_cover(self) -> None:
        brand = self.s("cover.brand")
        field_style = self.s("cover.fields_style")
        custom = self._cover_template is not None
        template_path = self._cover_template if custom else ROOT / brand.get("cover_template", "cover/cover_template.docx")
        try:
            cover_doc = Document(str(template_path))
        except Exception as exc:
            raise RuntimeError(f"cover template unreadable: {template_path}") from exc
        rid_map: dict[str, str] = {}
        for rel in cover_doc.part.rels.values():
            if rel.reltype.endswith("/image"):
                rid_map[rel.rId] = self._import_cover_image(rel)
        cover_compat = cover_doc.settings.element.find(w("compat"))
        if cover_compat is not None:
            settings = self.doc.settings.element
            existing = settings.find(w("compat"))
            replacement = deepcopy(cover_compat)
            if existing is not None:
                existing.addprevious(replacement)
                settings.remove(existing)
            else:
                settings.append(replacement)
        if custom:
            recognized = recognize_cover(cover_doc)
            fields_map = recognized.get("fields") or {}
            self._cover_page = recognized.get("page") or None
            self.metrics["cover_custom"] = 1
            self.metrics["cover_custom_name"] = self._cover_name or template_path.name
        else:
            fields_map = BUILTIN_COVER_FIELDS

        cover_table = None
        copied_tables: list = []
        copied_paragraphs: list = []
        heading_p = issuer_p = None
        for child in cover_blocks(cover_doc):
            copied = deepcopy(child)
            self._remap_cover_images(copied, rid_map)
            self._isolate_cover_formatting(copied)
            self._append(copied)
            if copied.tag == w("tbl"):
                copied_tables.append(copied)
                if cover_table is None:
                    cover_table = copied
            elif copied.tag == w("p"):
                copied_paragraphs.append(copied)
                text = "".join(node.text or "" for node in copied.iter(w("t"))).strip()
                if not custom:
                    if heading_p is None and text == "本科生毕业论文":
                        heading_p = copied
                    elif issuer_p is None and text == "吉首大学教务处制":
                        issuer_p = copied
                if "JISHOU" in text and "UNIVERSITY" in text:
                    self._normalize_cover_jishou(copied)

        meta = self.model.metadata
        title_raw = meta.get("title", "")
        main_cn, sub_cn = split_cn_title(title_raw) if title_raw else ("", None)
        font = field_style.get("font", "宋体")
        size_pt = float(field_style.get("size_pt", 18.0))
        label_bold = bool(field_style.get("labels_bold", True))
        value_bold = bool(field_style.get("values_bold", False))
        label_style_changed = font != "宋体" or size_pt != 18.0 or not label_bold
        value_style_changed = font != "宋体" or size_pt != 18.0 or value_bold

        if not custom:
            heading_font = brand.get("heading_font", "黑体")
            heading_size = float(brand.get("heading_size_pt", 51.0))
            heading_bold = bool(brand.get("heading_bold", True))
            issuer_font = brand.get("issuer_font", "隶书")
            issuer_size = float(brand.get("issuer_size_pt", 21.0))
            issuer_bold = bool(brand.get("issuer_bold", True))
            if heading_p is not None:
                heading_text = normalize_space(brand.get("heading", "本科生毕业论文"))
                heading_style_changed = heading_font != "黑体" or heading_size != 51.0 or not heading_bold
                if heading_text != "本科生毕业论文" or heading_style_changed:
                    self._set_cover_paragraph(
                        heading_p,
                        heading_text,
                        font=heading_font,
                        size_pt=heading_size,
                        bold=heading_bold,
                        apply_style=heading_style_changed,
                    )
            if issuer_p is not None:
                issuer_text = normalize_space(brand.get("issuer", "吉首大学教务处制"))
                issuer_style_changed = issuer_font != "隶书" or issuer_size != 21.0 or not issuer_bold
                if issuer_text != "吉首大学教务处制" or issuer_style_changed:
                    self._set_cover_paragraph(
                        issuer_p,
                        issuer_text,
                        font=issuer_font,
                        size_pt=issuer_size,
                        bold=issuer_bold,
                        apply_style=issuer_style_changed,
                    )

        def cell_at(table_index: int, row_index: int, cell_index: int):
            if table_index < 0 or table_index >= len(copied_tables):
                return None
            rows = copied_tables[table_index].findall(w("tr"))
            if row_index < 0 or row_index >= len(rows):
                return None
            cells = rows[row_index].findall(w("tc"))
            return cells[cell_index] if 0 <= cell_index < len(cells) else None

        def para_at(paragraph_index: int):
            return copied_paragraphs[paragraph_index] if 0 <= paragraph_index < len(copied_paragraphs) else None

        author = meta.get("author", "")
        student_id = meta.get("student_id", "")
        advisor = meta.get("advisor", "")
        advisor_title = meta.get("advisor_title", "")
        major_full = meta.get("major_grade", "")
        major_value = major_full
        grade_value = ""
        if "grade" in fields_map:
            grade_match = re.search(r"((?:19|20)\d{2}\s*级?)\s*$", major_full)
            if grade_match:
                major_value = major_full[: grade_match.start()].strip()
                grade_value = grade_match.group(1).strip()
        values = {
            "title": main_cn,
            "title_sub": sub_cn or "",
            "author": author,
            "student_id": student_id,
            "college": meta.get("college", ""),
            "major_grade": major_full,
            "major": major_value,
            "grade": grade_value,
            "class": "",
            "advisor": advisor,
            "advisor_title": advisor_title,
            "date": meta.get("date", ""),
            "author_student_id": "  ".join(part for part in (author, student_id) if part),
            "advisor_title_combined": "  ".join(part for part in (advisor, advisor_title) if part),
        }
        if "title_sub" not in fields_map and sub_cn:
            values["title"] = f"{main_cn}\n{sub_cn}"
        if not custom:
            # 内置封面题目栏按要求留空，避免长题目换行撑开固定行高；题目仍显示在正文首页。
            values["title"] = ""
            values["title_sub"] = ""
            self.metrics["cover_title_blank"] = 1

        for key, location in fields_map.items():
            if key not in values or not isinstance(location, dict):
                continue
            text = values[key] or ""
            kind = location.get("kind")
            target = None
            if kind == "cell":
                cell = cell_at(int(location.get("table", 0)), int(location.get("row", -1)), int(location.get("cell", -1)))
                target = cell.find(w("p")) if cell is not None else None
            elif kind == "para":
                target = para_at(int(location.get("para", -1)))
            if target is None:
                continue
            template = location.get("template")
            if template is not None:
                filled = re.sub(r"\$\{(\w+)\}", lambda match: str(values.get(match.group(1)) or ""), template)
            else:
                filled = (location.get("prefix") or "") + text
            self._set_cover_paragraph(
                target,
                filled,
                font=font,
                size_pt=size_pt,
                bold=value_bold,
                apply_style=False if custom else value_style_changed,
            )

        if not custom:
            rows = cover_table.findall(w("tr")) if cover_table is not None else []
            label_cells = [(row_index, 0) for row_index in range(len(rows))] + [(6, 2)]
            if label_style_changed:
                for row_index, cell_index in label_cells:
                    cell = cell_at(0, row_index, cell_index)
                    if cell is None:
                        continue
                    p = cell.find(w("p"))
                    text = "".join(node.text or "" for node in p.iter(w("t"))) if p is not None else ""
                    if p is not None:
                        self._set_cover_paragraph(p, text, font=font, size_pt=size_pt, bold=label_bold, apply_style=True)
            advisor_cell = cell_at(0, 6, 2)
            if advisor_cell is not None:
                label_p = advisor_cell.find(w("p"))
                if label_p is not None:
                    label_text = "".join(node.text or "" for node in label_p.iter(w("t")))
                    if re.sub(r"[\s\u3000:：]+", "", label_text) == "职称":
                        self._set_cover_paragraph(label_p, "职称：", font=font, size_pt=size_pt, bold=label_bold, apply_style=label_style_changed)
                tcPr = advisor_cell.find(w("tcPr"))
                if tcPr is not None and tcPr.find(w("noWrap")) is None:
                    node = sub("noWrap")
                    v_align = tcPr.find(w("vAlign"))
                    if v_align is not None:
                        tcPr.insert(list(tcPr).index(v_align), node)
                    else:
                        tcPr.append(node)

        self.metrics["cover_built"] = 1
        self.metrics["cover_title_line1"] = main_cn
        self.metrics["cover_title_line2"] = sub_cn or ""

    # ---------- table of contents ----------
    def _build_toc(self) -> None:
        title_spec = self.s("toc.title")
        rpr_title = make_rpr(cjk=title_spec["font"], size=title_spec["size_pt"])
        title_p = make_paragraph(
            [make_run(title_spec["text"], cjk=title_spec["font"], size=title_spec["size_pt"])],
            ppr=make_pPr(align="center", line_pt=title_spec["line_pt"], before_pt=0.0, after_pt=18.0, mark_rpr=rpr_title),
        )
        self._append(title_p)
        entry = self.s("toc.entries_font")
        content_width = self._content_width_twips()
        for item in self.toc_items:
            rpr = make_rpr(cjk=entry["font"], latin=entry["latin"], size=entry["size_pt"])
            runs = [make_run(item["title"], cjk=entry["font"], latin=entry["latin"], size=entry["size_pt"]), make_tab_run(rpr)]
            runs += make_field(f" PAGEREF {item['bookmark']} \\h ", item["page"], rpr, dirty=True)
            ppr = make_pPr(
                align="left",
                line_pt=entry["line_pt"],
                before_pt=0.0,
                after_pt=0.0,
                left_chars=entry["level2_left_chars"] if item["level"] == 2 else None,
                left_twips=420 if item["level"] == 2 else None,
                tabs=[{"val": "right", "pos": str(int(round(content_width))), "leader": "dot"}],
                mark_rpr=rpr,
            )
            self._append(make_paragraph(runs, ppr=ppr))
        self.metrics["toc_entries"] = len(self.toc_items)

    # ---------- front matter ----------
    def _rich_body_runs(self, text: str, *, cjk: str, size: float, latin: str = LATIN, bold: bool = False, citations: bool = True):
        runs = []
        count = 0

        def plain_segment(segment: str) -> None:
            if not segment:
                return
            if not self._crossrefs:
                runs.append(make_run(segment, cjk=cjk, latin=latin, size=size, bold=bold))
                return
            start = 0
            for match in _CROSSREF_RE.finditer(segment):
                key = _normalize_ref_label((match.group("kind") or "") + (match.group("num") or ""))
                target = self._crossrefs.get(key)
                if target is None:
                    continue
                if match.start() > start:
                    runs.append(make_run(segment[start:match.start()], cjk=cjk, latin=latin, size=size, bold=bold))
                name, _bookmark_id, label = target
                rpr = make_rpr(cjk=cjk, latin=latin, size=size, bold=bold)
                runs.extend(make_field(f" REF {name} \\h ", label, rpr, dirty=True))
                self.metrics["cross_references"] += 1
                self._crossref_targets.add(key)
                start = match.end()
            if start < len(segment):
                runs.append(make_run(segment[start:], cjk=cjk, latin=latin, size=size, bold=bold))

        pos = 0
        if citations:
            for m in self.citation_re.finditer(text):
                if m.start() > pos:
                    plain_segment(text[pos:m.start()])
                marker = m.group(0)
                numbers, _ranges = split_citation_marker(marker)
                targets = [(number, self._citation_targets.get(number)) for number in numbers]
                if numbers and any(target is not None for _number, target in targets):
                    for number, target in targets:
                        if target is None:
                            runs.append(make_run(f"[{number}]", cjk=cjk, latin=latin, size=size, superscript=True))
                            continue
                        name, _bookmark_id = target
                        rpr = make_rpr(cjk=cjk, latin=latin, size=size, bold=bold, superscript=True)
                        runs.extend(make_field(f" REF {name} \\n \\h ", f"[{number}]", rpr, dirty=True))
                        self.metrics["citation_fields"] += 1
                        self._citation_field_targets.add(number)
                else:
                    runs.append(make_run(marker, cjk=cjk, latin=latin, size=size, superscript=True))
                count += 1
                pos = m.end()
        if pos < len(text):
            plain_segment(text[pos:])
        return runs, count

    def _build_front(self) -> None:
        m = self.model
        meta = m.metadata
        title_full = meta.get("title", "")
        self.metrics["title_full"] = title_full
        if title_full:
            main_cn, sub_cn = split_cn_title(title_full)
            self.metrics["title_main"] = main_cn
            s = self.s("front.cn_title")
            ppr = make_pPr(align="center", line_pt=28.0, before_pt=0.0, after_pt=4.0 if sub_cn or m.author else 6.0, keep_next=True, mark_rpr=make_rpr(cjk=s["font"], size=s["size_pt"]))
            self._append(make_paragraph([make_run(main_cn, cjk=s["font"], size=s["size_pt"], bold=s["bold"])], ppr=ppr))
            self.metrics["cn_title"] = 1
            if sub_cn:
                st = self.s("front.cn_subtitle")
                p = make_paragraph([make_run(sub_cn, cjk=st["font"], size=st["size_pt"])], ppr=make_pPr(align="center", line_pt=24.0, before_pt=0.0, after_pt=4.0))
                self._append(p)
                self.metrics["cn_subtitle"] = 1

        author = meta.get("author") or m.author
        if author:
            s = self.s("front.cn_author")
            self._append(make_paragraph([make_run(author, cjk=s["font"], size=s["size_pt"])], ppr=make_pPr(align="center", line_pt=24.0, before_pt=0.0, after_pt=0.0)))
            self.metrics["cn_author"] = 1
        affiliation = m.affiliation
        if affiliation:
            affiliation = re.sub(r"^作者单位\s*[:：]\s*", "", affiliation)
            s = self.s("front.cn_affiliation")
            self._append(make_paragraph([make_run(affiliation, cjk=s["font"], size=s["size_pt"])], ppr=make_pPr(align="center", line_pt=20.0, before_pt=0.0, after_pt=4.0)))
            self.metrics["cn_affiliation"] = 1
            self.affiliation_clean = affiliation

        if m.cn_abstract is not None:
            ls = self.s("front.cn_abstract_label")
            bs = self.s("front.cn_abstract_body")
            body_text = normalize_space(m.cn_abstract)
            self.metrics["cn_abstract_chars"] = cjk_count(body_text)
            self.metrics["cn_abstract_text"] = body_text
            runs = [make_run(ls["label"], cjk=ls["font"], size=ls["size_pt"], bold=ls.get("bold", False))]
            if body_text:
                runs.append(make_run(body_text, cjk=bs["font"], size=bs["size_pt"]))
            name = next((i["bookmark"] for i in self.toc_items if i["key"] == "cn_abstract"), None)
            ppr = make_pPr(align="both", line_pt=bs["line_pt"], before_pt=8.0, after_pt=0.0, first_line_chars=ls["first_line_indent_chars"], first_line_twips=480, keep_next=False)
            self._append(make_paragraph(runs, ppr=ppr, bookmark_start=name, bookmark_end=bool(name), bookmark_id=self.bookmark_ids.get("cn_abstract")))
            self.metrics["cn_abstract"] = 1
        if m.cn_keywords:
            s = self.s("front.cn_keywords")
            text = s["separator"].join(m.cn_keywords)
            runs = [make_run(s["label"], cjk=s["label_font"], size=s["label_size_pt"]), make_run(text, cjk=s["terms_font"], size=s["terms_size_pt"])]
            ppr = make_pPr(align="both", line_pt=20.0, before_pt=0.0, after_pt=0.0, first_line_chars=s["first_line_indent_chars"], first_line_twips=480)
            self._append(make_paragraph(runs, ppr=ppr))
            self.metrics["cn_keywords"] = len(m.cn_keywords)
            self.metrics["cn_keywords_list"] = list(m.cn_keywords)

        if m.en_title:
            s = self.s("front.en_title")
            main_en, sub_en = split_en_title(m.en_title)
            self.metrics["en_title_main"] = main_en
            ppr = make_pPr(align="center", line_pt=26.0, before_pt=14.0 if m.cn_abstract is not None or m.cn_keywords else 0.0, after_pt=2.0, keep_next=True)
            self._append(make_paragraph([make_run(main_en, cjk="宋体", latin=s["font"], size=s["size_pt"], bold=s["bold"])], ppr=ppr))
            self.metrics["en_title"] = 1
            if sub_en:
                st = self.s("front.en_subtitle")
                p = make_paragraph([make_run(sub_en, cjk="宋体", latin=st["font"], size=st["size_pt"], bold=False)], ppr=make_pPr(align="center", line_pt=24.0, before_pt=0.0, after_pt=0.0))
                self._append(p)
                self.metrics["en_subtitle"] = 1
                for _ in range(st["blank_lines_after"]):
                    self._append(self._blank_paragraph())
                    self.metrics["en_subtitle_blank_lines"] = self.metrics.get("en_subtitle_blank_lines", 0) + 1
        if m.en_author:
            s = self.s("front.en_author")
            self._append(make_paragraph([make_run(m.en_author, cjk="宋体", latin=s["font"], size=s["size_pt"])], ppr=make_pPr(align="center", line_pt=24.0, before_pt=0.0, after_pt=0.0)))
            self.metrics["en_author"] = 1
        if m.en_affiliation:
            s = self.s("front.en_affiliation")
            self._append(make_paragraph([make_run(m.en_affiliation, cjk="宋体", latin=s["font"], size=s["size_pt"])], ppr=make_pPr(align="center", line_pt=20.0, before_pt=0.0, after_pt=0.0)))
            self.metrics["en_affiliation"] = 1
        if m.en_abstract is not None:
            ls = self.s("front.en_abstract_label")
            bs = self.s("front.en_abstract_body")
            body_text = normalize_space(m.en_abstract)
            self.metrics["en_abstract_words"] = len(re.findall(r"[A-Za-z][A-Za-z'-]*", body_text))
            runs = [make_run(ls["label"], cjk="宋体", latin=ls["font"], size=ls["size_pt"], bold=True)]
            if body_text:
                runs.append(make_run(" " + body_text, cjk="宋体", latin=bs["font"], size=bs["size_pt"], bold=False))
            name = next((i["bookmark"] for i in self.toc_items if i["key"] == "en_abstract"), None)
            ppr = make_pPr(align="both", line_pt=bs["line_pt"], before_pt=6.0, after_pt=0.0, first_line_chars=ls["first_line_indent_chars"], first_line_twips=480)
            self._append(make_paragraph(runs, ppr=ppr, bookmark_start=name, bookmark_end=bool(name), bookmark_id=self.bookmark_ids.get("en_abstract")))
            self.metrics["en_abstract"] = 1
        if m.en_keywords:
            s = self.s("front.en_keywords")
            text = s["separator"].join(m.en_keywords)
            runs = [make_run(s["label"], cjk="宋体", latin=s["font"], size=s["label_size_pt"], bold=True)]
            runs.append(make_run(" " + text, cjk="宋体", latin=s["font"], size=s["terms_size_pt"], bold=False))
            ppr = make_pPr(align="both", line_pt=20.0, before_pt=0.0, after_pt=0.0, first_line_chars=s["first_line_indent_chars"], first_line_twips=480)
            self._append(make_paragraph(runs, ppr=ppr))
            self.metrics["en_keywords"] = len(m.en_keywords)
            self.metrics["en_keywords_list"] = list(m.en_keywords)

        # The template keeps one empty line between the abstract block and the body.
        self._append(self._blank_paragraph())
        self.metrics["front_body_blank"] = 1

    # ---------- body ----------
    def _build_heading(self, text: str, level: int, *, inline_body: str | None = None, bookmark: str | None = None, bookmark_id: int | None = None):
        s = self.s(f"body.h{level}")
        size = s["size_pt"]
        rpr = make_rpr(cjk=s["font"], size=size, bold=s.get("bold", False))
        runs = [make_run(text, cjk=s["font"], size=size, bold=s.get("bold", False))]
        inline_count = 0
        if inline_body:
            body_runs, inline_count = self._rich_body_runs(inline_body, cjk=SONG, size=self.s("body.text_font")["size_pt"])
            runs.extend(body_runs)
            self.metrics["h3_inline"] += 1
            self.metrics["citations"] += inline_count
        ppr = make_pPr(
            align="both" if inline_body else s.get("alignment", "left"),
            line_pt=s.get("line_pt", 20.0),
            before_pt=0.0,
            after_pt=0.0,
            first_line_chars=s["first_line_indent_chars"],
            first_line_twips=int(round(float(s.get("first_line_indent_chars", 2)) * float(size) * 20)),
            keep_next=not bool(inline_body),
            keep_lines=True,
            outline_level=level - 1,
            mark_rpr=rpr,
        )
        self._emit(make_paragraph(runs, ppr=ppr, bookmark_start=bookmark, bookmark_end=bool(bookmark), bookmark_id=bookmark_id))
        self.metrics[f"h{level}"] += 1

    def _build_normal_body(self, text: str) -> None:
        s = self.s("body.text_font")
        d = self.s("body.first_line_indent")
        a = self.s("body.alignment")
        runs, count = self._rich_body_runs(text, cjk=s["cjk_font"], latin=s["latin_font"], size=s["size_pt"])
        self.metrics["citations"] += count
        self.metrics["body_paragraphs"] += 1
        first_chars = float(d.get("first_line_chars", 2))
        ppr = make_pPr(
            align=a["alignment"],
            line_pt=a["line_pt"],
            before_pt=a["before_pt"],
            after_pt=a["after_pt"],
            first_line_chars=d["first_line_chars"],
            first_line_twips=int(round(first_chars * float(s["size_pt"]) * 20)),
            left_twips=d["left_twips"],
            right_twips=d["right_twips"],
        )
        self._emit(make_paragraph(runs, ppr=ppr))

    def _make_table_caption(self, cap: dict):
        s = self.s("tables.caption")
        rpr = make_rpr(cjk=s["font"], latin=LATIN, size=s["size_pt"])
        runs = [make_run(cap["label"], cjk=s["font"], latin=LATIN, size=s["size_pt"], bold=False), make_tab_run(rpr)]
        if cap["title"]:
            runs.append(make_run(cap["title"], cjk=s["font"], latin=LATIN, size=s["size_pt"]))
        if cap.get("unit"):
            runs.append(make_tab_run(rpr))
            runs.append(make_run("单位：" + cap["unit"], cjk=s["font"], latin=LATIN, size=s["size_pt"]))
        content_width = self._content_width_twips()
        ppr = make_pPr(
            align="left",
            line_pt=20.0,
            before_pt=0.0,
            after_pt=0.0,
            keep_next=True,
            tabs=[{"val": "center", "pos": str(int(round(content_width // 2)))}, {"val": "right", "pos": str(int(round(content_width)))}],
            mark_rpr=rpr,
        )
        p = make_paragraph(runs, ppr=ppr)
        if cap.get("bookmark") and runs:
            _wrap_run_bookmark(p, runs[0], cap["bookmark"], int(cap.get("bookmark_id") or 5001))
        return p

    def _normalize_table(self, tbl) -> None:
        content_width = int(round(self._content_width_twips()))
        tblPr = tbl.find(w("tblPr"))
        if tblPr is None:
            tblPr = sub("tblPr")
            tbl.insert(0, tblPr)
        for tag in ("tblStyle", "tblBorders", "shd", "tblCellMar", "tblW", "jc", "tblInd", "tblLayout", "tblOverlap"):
            for node in tblPr.findall(w(tag)):
                tblPr.remove(node)
        # Schema order for the properties used here.
        ordered = []
        ordered.append(sub("tblW", w=str(int(round(content_width))), type="dxa"))
        ordered.append(sub("jc", val="center"))
        ordered.append(sub("tblInd", w="0", type="dxa"))
        borders = sub("tblBorders")
        for side, val, sz in (("top", "single", "12"), ("left", "none", None), ("bottom", "single", "12"), ("right", "none", None), ("insideH", "none", None), ("insideV", "none", None)):
            attrs = {"val": val}
            if sz:
                attrs.update({"sz": sz, "space": "0", "color": "000000"})
            add(borders, side, **attrs)
        ordered.append(borders)
        ordered.append(sub("tblLayout", type="fixed"))
        mar = sub("tblCellMar")
        add(mar, "top", w="24", type="dxa")
        add(mar, "left", w="84", type="dxa")
        add(mar, "bottom", w="24", type="dxa")
        add(mar, "right", w="84", type="dxa")
        ordered.append(mar)
        # Keep any other children that are not superseded (tblCaption/tblDescription).
        for child in list(tblPr):
            if child.tag in (w("tblW"), w("jc"), w("tblInd"), w("tblBorders"), w("tblLayout"), w("tblCellMar")):
                tblPr.remove(child)
        for child in reversed(ordered):
            tblPr.insert(0, child)

        grid = tbl.find(w("tblGrid"))
        old_widths = []
        if grid is not None:
            old_widths = [int(g.get(w("w"), "0")) for g in grid.findall(w("gridCol")) if g.get(w("w"))]
        if old_widths and sum(old_widths) > 0:
            scale = content_width / sum(old_widths)
            new_widths = [int(round(x * scale)) for x in old_widths]
            new_widths[-1] += content_width - sum(new_widths)
            for gc, width in zip(grid.findall(w("gridCol")), new_widths):
                gc.set(w("w"), str(width))
        else:
            new_widths = []

        rows = tbl.findall(w("tr"))
        self.metrics["table_rows"] += len(rows)
        for ri, tr in enumerate(rows):
            trPr = tr.find(w("trPr"))
            if trPr is None:
                trPr = sub("trPr")
                tr.insert(0, trPr)
            for tag in ("tblHeader", "cantSplit"):
                for old in trPr.findall(w(tag)):
                    trPr.remove(old)
            trPr.insert(0, sub("cantSplit"))
            if ri == 0:
                trPr.append(sub("tblHeader"))
            col = 0
            for tc in tr.findall(w("tc")):
                tcPr = tc.find(w("tcPr"))
                if tcPr is None:
                    tcPr = sub("tcPr")
                    tc.insert(0, tcPr)
                span = 1
                gs = tcPr.find(w("gridSpan"))
                if gs is not None:
                    span = int(gs.get(w("val"), "1"))
                vmerge = tcPr.find(w("vMerge"))
                if (gs is not None) or (vmerge is not None):
                    self.metrics["table_merged_cells"] += 1
                for tag in ("tcBorders", "shd", "vAlign", "tcMar", "noWrap"):
                    for old in tcPr.findall(w(tag)):
                        tcPr.remove(old)
                border_el = sub("tcBorders")
                if len(rows) == 1:
                    add(border_el, "top", val="single", sz="12", space="0", color="000000")
                    add(border_el, "bottom", val="single", sz="12", space="0", color="000000")
                else:
                    if ri == 0:
                        add(border_el, "top", val="single", sz="12", space="0", color="000000")
                        add(border_el, "bottom", val="single", sz="6", space="0", color="000000")
                    if ri == len(rows) - 1:
                        add(border_el, "bottom", val="single", sz="12", space="0", color="000000")
                tcPr.append(border_el)
                tcMar = sub("tcMar")
                add(tcMar, "top", w="28", type="dxa")
                add(tcMar, "left", w="84", type="dxa")
                add(tcMar, "bottom", w="28", type="dxa")
                add(tcMar, "right", w="84", type="dxa")
                tcPr.append(tcMar)
                add(tcPr, "vAlign", val="center")
                if new_widths:
                    width_val = sum(new_widths[col:col + span]) if col < len(new_widths) else None
                    if width_val is not None:
                        old_tcw = tcPr.find(w("tcW"))
                        if old_tcw is not None:
                            tcPr.remove(old_tcw)
                        tcPr.insert(0, sub("tcW", w=str(width_val), type="dxa"))
                col += span
                self.metrics["table_cells"] += 1
                for p in tc.iter(w("p")):
                    old_ppr = p.find(w("pPr"))
                    if old_ppr is not None:
                        p.remove(old_ppr)
                    ppr = make_pPr(align="center", line_pt=self.s("tables.font")["line_pt"], before_pt=0.0, after_pt=0.0, mark_rpr=make_rpr(cjk=SONG, size=self.s("tables.font")["size_pt"]))
                    p.insert(0, ppr)
                    for r in p.iter(w("r")):
                        old_rpr = r.find(w("rPr"))
                        if old_rpr is not None:
                            r.remove(old_rpr)
                        r.insert(0, make_rpr(cjk=self.s("tables.font")["font"], latin=LATIN, size=self.s("tables.font")["size_pt"], bold=False, italic=False, underline=False, color="000000"))

    def _build_table_block(self, block: dict) -> None:
        elements = []
        if block.get("caption"):
            elements.append(self._make_table_caption(block["caption"]))
        self._normalize_table(block["element"])
        elements.append(block["element"])
        self.metrics["tables"] += 1
        if block.get("caption"):
            self.metrics["table_captions"] += 1
            if block["caption"].get("unit"):
                self.metrics["table_units"] += 1
        for note in block.get("notes", []):
            ns = self.s("tables.source_note")
            elements.append(make_paragraph([make_run(note, cjk=ns["font"], latin=LATIN, size=ns["size_pt"])], ppr=make_pPr(align="left", line_pt=20.0, before_pt=0.0, after_pt=0.0)))
            self.metrics["table_notes"] += 1
        # A nested table is preserved but cannot be given independent three-line borders safely.
        if any(tc.find(".//" + w("tbl")) is not None for tc in block["element"].findall(w("tr") + "/" + w("tc"))):
            self.metrics["nested_tables"] += 1
        self._pending_blank = True
        self._emit(elements, blank_after=True)

    def _build_figure_block(self, block: dict) -> None:
        p = block["element"]
        old = p.find(w("pPr"))
        if old is not None:
            p.remove(old)
        ppr = make_pPr(align="center", line_rule="auto", line_twips=240, before_pt=0.0, after_pt=0.0, keep_next=bool(block.get("caption")))
        p.insert(0, ppr)
        elements = [p]
        if block.get("caption"):
            cap = block["caption"]
            cs = self.s("figures.caption")
            runs = [make_run(cap["label"], cjk=cs["font"], latin=cs["latin"], size=cs["size_pt"])]
            if cap.get("title"):
                runs.append(make_run("　　" + cap["title"], cjk=cs["font"], latin=cs["latin"], size=cs["size_pt"]))
            cp = make_paragraph(runs, ppr=make_pPr(align="center", line_pt=20.0, before_pt=0.0, after_pt=0.0))
            if cap.get("bookmark"):
                _wrap_run_bookmark(cp, runs[0], cap["bookmark"], int(cap.get("bookmark_id") or 5001))
            elements.append(cp)
            self.metrics["figure_captions"] += 1
        self.metrics["figures"] += 1
        self._pending_blank = True
        self._emit(elements, blank_after=True)

    def _build_back(self, block: dict) -> None:
        typ = block["type"]
        if typ == "ack":
            s = self.s("back.ack_style")
            text = block["text"]
            rpr = make_rpr(cjk=s["font"], size=s["size_pt"])
            ppr = make_pPr(align="both", line_pt=s["line_pt"], before_pt=0.0, after_pt=0.0, first_line_chars=s["first_line_indent_chars"], first_line_twips=560, mark_rpr=rpr)
            name = block.get("bookmark")
            p = make_paragraph([make_run(text, cjk=s["font"], size=s["size_pt"])], ppr=ppr, bookmark_start=name, bookmark_end=bool(name), bookmark_id=self.bookmark_ids.get(name))
            self._pending_blank = True
            self._emit(p, blank_after=True)
            self.metrics["ack"] = 1
            content = block.get("content", text[len("致谢："):])
            self.metrics["ack_chars"] = cjk_count(content)
            self.metrics["ack_text"] = text
        elif typ == "ref_heading":
            s = self.s("back.refs_heading")
            rpr = make_rpr(cjk=s["font"], size=s["size_pt"])
            ppr = make_pPr(align=s["alignment"], line_pt=20.0, before_pt=0.0, after_pt=0.0, first_line_chars=s["first_line_indent_chars"], keep_next=True, mark_rpr=rpr)
            name = block.get("bookmark")
            p = make_paragraph([make_run(s["label"], cjk=s["font"], size=s["size_pt"])], ppr=ppr, bookmark_start=name, bookmark_end=bool(name), bookmark_id=self.bookmark_ids.get(name))
            self._pending_blank = True
            self._emit(p)
            self.metrics["refs_heading"] = 1
        elif typ == "ref":
            s = self.s("back.refs_entries")
            rpr = make_rpr(cjk=s["font"], latin=s["latin"], size=s["size_pt"])
            text = re.sub(r"^\s*[\[［]\s*[0-9０-９]+\s*[\]］]\s*", "", block.get("text", ""))
            ppr = make_pPr(
                align="left",
                line_pt=s["line_pt"],
                before_pt=s["before_pt"],
                after_pt=s["after_pt"],
                first_line_chars=None,
                left_twips=420,
                hanging_twips=420,
                num_id=self._ref_num_id,
                mark_rpr=rpr,
            )
            name = block.get("citation_bookmark")
            self._emit(
                make_paragraph(
                    [make_run(text, cjk=s["font"], latin=s["latin"], size=s["size_pt"])],
                    ppr=ppr,
                    bookmark_start=name,
                    bookmark_end=bool(name),
                    bookmark_id=block.get("citation_bookmark_id"),
                )
            )
            self.metrics["references"] += 1
        elif typ == "appendix_heading":
            s = self.s("body.h1")
            size = s["size_pt"]
            rpr = make_rpr(cjk=s["font"], size=size, bold=s.get("bold", False))
            first_chars = float(s.get("first_line_indent_chars", 2))
            ppr = make_pPr(
                align=s.get("alignment", "left"),
                line_pt=s.get("line_pt", 20.0),
                before_pt=0.0,
                after_pt=0.0,
                first_line_chars=s["first_line_indent_chars"],
                first_line_twips=int(round(first_chars * float(size) * 20)),
                keep_next=True,
                outline_level=0,
                mark_rpr=rpr,
            )
            name = block.get("bookmark")
            p = make_paragraph(
                [make_run(block["text"], cjk=s["font"], size=size, bold=s.get("bold", False))],
                ppr=ppr,
                bookmark_start=name,
                bookmark_end=bool(name),
                bookmark_id=self.bookmark_ids.get(name),
            )
            self._pending_blank = True
            self._emit(p)
            self.metrics["appendix_heading"] = 1

    def _build_body(self) -> None:
        for block in self.model.body:
            typ = block["type"]
            if typ == "h1":
                if self._h1_seen >= 1:
                    self._pending_blank = True
                self._build_heading(block["text"], 1, bookmark=block.get("bookmark"), bookmark_id=self.bookmark_ids.get(block.get("bookmark")))
                self._h1_seen += 1
            elif typ == "h2":
                self._build_heading(block["text"], 2, bookmark=block.get("bookmark"), bookmark_id=self.bookmark_ids.get(block.get("bookmark")))
            elif typ == "h3":
                self._build_heading(block["text"], 3, inline_body=block.get("inline_body"))
            elif typ == "body":
                self._build_normal_body(block["text"])
            elif typ == "table":
                self._build_table_block(block)
            elif typ == "figure":
                self._build_figure_block(block)
            elif typ in ("ack", "ref_heading", "ref", "appendix_heading"):
                self._build_back(block)
            elif typ == "formula":
                original = block["element"]
                self._emit(original)
                self.metrics["formulas_preserved"] += 1
                self.unsupported.append({"type": "formula", "preview": block.get("text", "")[:40] or "公式"})
            else:
                self.unsupported.append({"type": typ})

    # ---------- sections & page fields ----------
    def _rebuild_sections(self) -> None:
        sections = self.doc.sections
        if len(sections) != 3:
            raise RuntimeError(f"expected 3 sections, got {len(sections)}")
        mar = self.s("page.margins")
        dist = self.s("page.header_footer_distance")
        tw = {"w": W_NS}
        for idx, section in enumerate(sections):
            sectPr = section._sectPr
            refs = [c for c in sectPr if c.tag in (w("footerReference"), w("headerReference"))]
            for child in list(sectPr):
                sectPr.remove(child)
            # References are intentionally removed from every section copied from the source.
            _ = refs
            sectPr.append(sub("type", val="nextPage"))
            paper_width, paper_height = self._page_size_twips()
            top_twips, bottom_twips, left_twips, right_twips = self._page_margins_twips()
            header_twips = int(dist["header_twips"])
            footer_twips = int(dist["footer_twips"])
            gutter_twips = int(mar["gutter_twips"])
            if idx == 0 and self._cover_page:
                page = self._cover_page
                paper_width = int(page.get("width_twips", paper_width))
                paper_height = int(page.get("height_twips", paper_height))
                top_twips = float(page.get("top_twips", top_twips))
                bottom_twips = float(page.get("bottom_twips", bottom_twips))
                left_twips = float(page.get("left_twips", left_twips))
                right_twips = float(page.get("right_twips", right_twips))
                header_twips = int(page.get("header_twips", header_twips))
                footer_twips = int(page.get("footer_twips", footer_twips))
                gutter_twips = int(page.get("gutter_twips", gutter_twips))
            sectPr.append(sub("pgSz", w=paper_width, h=paper_height, orient="landscape" if paper_width > paper_height else "portrait"))
            sectPr.append(
                sub(
                    "pgMar",
                    top=int(round(top_twips)),
                    right=int(round(right_twips)),
                    bottom=int(round(bottom_twips)),
                    left=int(round(left_twips)),
                    header=header_twips,
                    footer=footer_twips,
                    gutter=gutter_twips,
                )
            )
            if idx == 1:
                sectPr.append(sub("pgNumType", fmt="decimal", start=self.s("page.numbering")["start"]))
            sectPr.append(sub("cols", space="720"))
            sectPr.append(sub("docGrid", type="lines", linePitch="312"))

    def _build_footer(self) -> None:
        toc_section = self.doc.sections[1]
        footer = toc_section.footer
        footer.is_linked_to_previous = False
        root = footer._element
        for child in list(root):
            root.remove(child)
        rpr = make_rpr(cjk="宋体", latin=LATIN, size=9.0)
        runs = make_field(" PAGE ", "1", rpr)
        p = make_paragraph(runs, ppr=make_pPr(align="center", line_rule="auto", line_twips=240, before_pt=0.0, after_pt=0.0, mark_rpr=rpr))
        root.append(p)

    def _tidy_settings_and_props(self) -> None:
        settings = self.doc.settings.element
        for tag in ("evenAndOddHeaders", "documentProtection", "trackRevisions", "writeProtection"):
            for node in settings.findall(w(tag)):
                settings.remove(node)
        for node in settings.findall(w("updateFields")):
            settings.remove(node)
        settings.append(sub("updateFields", val="true"))
        props = self.doc.core_properties

        def clip(value: str) -> str:
            # python-docx rejects core property values longer than 255 characters.
            text = str(value or "").strip()
            return text if len(text) <= 255 else text[:255].rstrip()

        props.title = clip(self.metrics.get("title_full") or self.model.metadata.get("title") or "毕业论文")
        props.author = ""
        props.last_modified_by = ""
        props.comments = ""
        props.subject = ""
        props.keywords = ""
        props.category = ""

    def _collect_metrics(self, build_warnings: list[dict]) -> None:
        m = self.metrics
        m["metadata"] = dict(self.model.metadata)
        m["author"] = self.model.metadata.get("author") or self.model.author or ""
        m["title"] = self.metrics.get("title_main") or self.model.metadata.get("title") or ""
        m["affiliation"] = getattr(self, "affiliation_clean", None) or self.model.affiliation or ""
        m["missing_fields"] = [k for k in ("title", "author", "student_id", "college", "major_grade", "advisor", "advisor_title", "date") if not (self.model.metadata.get(k) or "").strip()]
        m["source_flags"] = dict(self.model.source_flags)
        m["warnings"] = list(build_warnings) + list(self.model.warnings)
        m["cross_reference_targets"] = len(self._crossref_targets)
        m["citation_targets"] = len(self._citation_field_targets)

    def build(self) -> BuildResult:
        self._collect_toc()
        self._collect_crossrefs()
        self._collect_citation_targets()
        self._ensure_reference_numbering()
        original_sentinel = self.doc.element.body.sectPr
        for child in list(self.doc.element.body):
            if child is not original_sentinel:
                self.doc.element.body.remove(child)
        self._build_cover()
        self.doc.add_section(WD_SECTION.NEW_PAGE)
        self._build_toc()
        self.doc.add_section(WD_SECTION.NEW_PAGE)
        self._build_front()
        self._build_body()
        self._rebuild_sections()
        self._build_footer()
        self._tidy_settings_and_props()
        self._collect_metrics([])
        return BuildResult(self.doc, dict(self.metrics), self.toc_items, list(self.model.warnings), list(self.unsupported))
