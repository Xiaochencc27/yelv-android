from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm

from .analyzer import (
    ThesisModel,
    cjk_count,
    clean_body_text,
    normalize_space,
    split_cn_title,
    split_en_title,
)
from .ooxml import (
    HEI,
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
    pt_to_half,
    sub,
    twips,
    w,
)
from .rules import load_ruleset

from .paths import resource_root

ROOT = resource_root()
W_NS_LOCAL = W_NS


@dataclass
class BuildResult:
    document: Any
    metrics: dict[str, Any] = field(default_factory=dict)
    toc_items: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[dict[str, Any]] = field(default_factory=list)
    unsupported: list[dict[str, Any]] = field(default_factory=list)


class DocumentFormatter:
    def __init__(self, doc, model: ThesisModel, ruleset: dict | None = None):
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
        self._asset = ROOT / self.rd["cover.brand"]["spec"]["wordmark_asset"]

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
        return None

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
    def _build_cover(self) -> None:
        brand = self.s("cover.brand")
        content_width_cm = self._content_width_twips() / 1440.0 * 2.54
        cover_width_cm = max(3.0, min(13.55, content_width_cm))
        logo_p = self.doc.add_paragraph()
        logo_p.alignment = WD_ALIGN_PARAGRAPH.LEFT if brand.get("logo_align", "center") == "left" else WD_ALIGN_PARAGRAPH.CENTER
        logo_run = logo_p.add_run()
        logo_run.add_picture(str(self._asset), width=Cm(cover_width_cm))
        logo_p.paragraph_format.space_before = 0
        # Replace the generated paragraph properties with fixed, predictable spacing.
        old = logo_p._p.pPr
        if old is not None:
            logo_p._p.remove(old)
        logo_p._p.insert(
            0,
            make_pPr(align="left" if brand.get("logo_align", "center") == "left" else "center", line_rule="auto", line_twips=240, before_pt=23.0, after_pt=0.0, left_twips=int(brand.get("logo_left_indent_twips", 0))),
        )

        heading_text = brand["heading"]
        heading = make_paragraph(
            [make_run(heading_text, cjk=brand["heading_font"], latin=brand["heading_font"], size=brand["heading_size_pt"], bold=brand["heading_bold"])],
            ppr=make_pPr(align="center", line_pt=66.0, before_pt=float(brand.get("heading_before_pt", 62.0)), after_pt=float(brand.get("heading_after_pt", 36.0)), keep_next=True, mark_rpr=make_rpr(cjk=brand["heading_font"], latin=brand["heading_font"], size=brand["heading_size_pt"], bold=True)),
        )
        self._append(heading)

        meta = self.model.metadata
        title_raw = meta.get("title", "")
        main_cn, sub_cn = split_cn_title(title_raw) if title_raw else ("", None)
        if main_cn:
            line1 = main_cn
            line2 = sub_cn or ""
        else:
            line1, line2 = "", sub_cn or ""
        rows = [
            ("题    目：", [line1, line2]),
            ("作    者：", [meta.get("author", "")]),
            ("学    号：", [meta.get("student_id", "")]),
            ("所属学院：", [meta.get("college", "")]),
            ("专业年级：", [meta.get("major_grade", "")]),
            ("指导教师：", [meta.get("advisor", "")]),
            ("完成时间：", [meta.get("date", "")]),
        ]
        self._append(self._make_cover_table(rows, meta))
        issuer = brand["issuer"]
        issuer_p = make_paragraph(
            [make_run(issuer, cjk=brand["issuer_font"], latin=brand["issuer_font"], size=brand["issuer_size_pt"], bold=brand["issuer_bold"])],
            ppr=make_pPr(align="center", line_pt=32.0, before_pt=float(brand.get("issuer_before_pt", 22.0)), after_pt=0.0, mark_rpr=make_rpr(cjk=brand["issuer_font"], latin=brand["issuer_font"], size=brand["issuer_size_pt"], bold=True)),
        )
        self._append(issuer_p)
        self.metrics["cover_built"] = 1
        self.metrics["cover_title_line1"] = line1
        self.metrics["cover_title_line2"] = line2

    def _cover_tc(self, text: str, width: int, *, bold: bool, border: str | None = None, span: int | None = None, align: str | None = None, indent_twips: int | None = None):
        tc = sub("tc")
        tcPr = sub("tcPr")
        add(tcPr, "tcW", w=width, type="dxa")
        if span:
            add(tcPr, "gridSpan", val=span)
        if border:
            borders = add(tcPr, "tcBorders")
            add(borders, border, val="single", sz="4", space="0", color="000000")
        add(tcPr, "vAlign", val="bottom")
        tc.append(tcPr)
        style = self.s("cover.fields_style")
        font = style.get("font", "宋体")
        size_pt = float(style.get("size_pt", 18.0))
        effective_bold = bool(style.get("labels_bold", True) if bold else style.get("values_bold", False))
        if align is None:
            align = style.get("label_align", "center") if bold else style.get("value_align", "center")
        rpr = make_rpr(cjk=font, latin=font, size=size_pt, bold=effective_bold)
        ppr = make_pPr(align=align, line_pt=28.0, before_pt=0.0, after_pt=0.0, mark_rpr=rpr, left_twips=indent_twips, right_twips=indent_twips if indent_twips is not None else 0)
        p = make_paragraph([make_run(text, cjk=font, latin=font, size=size_pt, bold=effective_bold)] if text else [], ppr=ppr)
        tc.append(p)
        return tc

    def _make_cover_table(self, rows: list[tuple[str, list[str]]], meta: dict):
        style = self.s("cover.fields_style")
        widths = [int(value) for value in style.get("table_widths", [2103, 2606, 1800, 2013])]
        tbl = sub("tbl")
        tblPr = sub("tblPr")
        add(tblPr, "tblW", w=sum(widths), type="dxa")
        add(tblPr, "jc", val=style.get("table_align", "center"))
        add(tblPr, "tblInd", w="0", type="dxa")
        borders = add(tblPr, "tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            add(borders, side, val="none")
        add(tblPr, "tblLayout", type="fixed")
        margin = str(style.get("cell_margin_twips", 108))
        mar = add(tblPr, "tblCellMar")
        add(mar, "top", w="0", type="dxa")
        add(mar, "left", w=margin, type="dxa")
        add(mar, "bottom", w="0", type="dxa")
        add(mar, "right", w=margin, type="dxa")
        tbl.append(tblPr)
        grid = add(tbl, "tblGrid")
        for width in widths:
            add(grid, "gridCol", w=width)

        def add_row(label: str, values: list[str], special: bool = False, second: tuple[str, str] | None = None):
            tr = add(tbl, "tr")
            trPr = add(tr, "trPr")
            add(trPr, "cantSplit")
            add(trPr, "trHeight", val="737", hRule="atLeast")
            if special and second is not None:
                tr.append(self._cover_tc(label, widths[0], bold=True))
                tr.append(self._cover_tc(values[0], widths[1], bold=False, border="bottom"))
                tr.append(self._cover_tc(second[0], widths[2], bold=True, align="center", indent_twips=-105))
                tr.append(self._cover_tc(second[1], widths[3], bold=False, border="bottom"))
            else:
                tr.append(self._cover_tc(label, widths[0], bold=True))
                tr.append(self._cover_tc(values[0] if values else "", sum(widths[1:]), bold=False, border="bottom", span=3))

        add_row(rows[0][0], [rows[0][1][0]] if rows[0][1] else [""])
        # The second underlined title line shares the long-value column.
        tr = add(tbl, "tr")
        trPr = add(tr, "trPr")
        add(trPr, "cantSplit")
        add(trPr, "trHeight", val="737", hRule="atLeast")
        tr.append(self._cover_tc("", widths[0], bold=True))
        tr.append(self._cover_tc(rows[0][1][1] if len(rows[0][1]) > 1 else "", sum(widths[1:]), bold=False, border="bottom", span=3))
        for label, values in rows[1:5]:
            add_row(label, values)
        add_row(rows[5][0], rows[5][1], special=True, second=("职  称：", meta.get("advisor_title", "")))
        add_row(rows[6][0], rows[6][1])
        return tbl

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
        pos = 0
        if citations:
            for m in self.citation_re.finditer(text):
                if m.start() > pos:
                    runs.append(make_run(text[pos:m.start()], cjk=cjk, latin=latin, size=size, bold=bold))
                runs.append(make_run(m.group(0), cjk=cjk, latin=latin, size=size, superscript=True))
                count += 1
                pos = m.end()
        if pos < len(text):
            runs.append(make_run(text[pos:], cjk=cjk, latin=latin, size=size, bold=bold))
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
        return make_paragraph(runs, ppr=ppr)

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
            text = f"{cap['label']}　　{cap['title']}" if cap.get("title") else cap["label"]
            cp = make_paragraph([make_run(text, cjk=cs["font"], latin=cs["latin"], size=cs["size_pt"])], ppr=make_pPr(align="center", line_pt=20.0, before_pt=0.0, after_pt=0.0))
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
            ppr = make_pPr(align="left", line_pt=s["line_pt"], before_pt=s["before_pt"], after_pt=s["after_pt"], first_line_chars=None, mark_rpr=rpr)
            self._emit(make_paragraph([make_run(block["text"], cjk=s["font"], latin=s["latin"], size=s["size_pt"])], ppr=ppr))
            self.metrics["references"] += 1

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
            elif typ in ("ack", "ref_heading", "ref"):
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
            sectPr.append(sub("pgSz", w=paper_width, h=paper_height, orient="landscape" if paper_width > paper_height else "portrait"))
            top_twips, bottom_twips, left_twips, right_twips = self._page_margins_twips()
            sectPr.append(
                sub(
                    "pgMar",
                    top=int(round(top_twips)),
                    right=int(round(right_twips)),
                    bottom=int(round(bottom_twips)),
                    left=int(round(left_twips)),
                    header=dist["header_twips"],
                    footer=dist["footer_twips"],
                    gutter=mar["gutter_twips"],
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

    def build(self) -> BuildResult:
        self._collect_toc()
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
