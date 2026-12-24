"""Render a formatted DOCX to PDF without Word/LibreOffice.

The layout follows the same paragraph, table and page-break rules as
pagination.py so the PDF keeps the page numbers already written into the DOCX.
"""
from __future__ import annotations

import math
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree
from fpdf import FPDF

from . import pagination as P
from .rules import load_ruleset

W = P.W
WP = P.WP
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"
EMU_PER_PT = 12700.0
TWIPS_PER_PT = 20.0
BASELINE_FACTOR = 0.78

FONT_CANDIDATES = {
    "serif": [
        ("/system/fonts/NotoSerifCJK-Regular.ttc", 2),
        ("/system/fonts/NotoSansCJK-Regular.ttc", 2),
        ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", 2),
        ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
        ("/system/fonts/DroidSansFallback.ttf", None),
        ("C:/Windows/Fonts/simsun.ttc", 0),
        ("C:/Windows/Fonts/simhei.ttf", None),
    ],
    "sans": [
        ("/system/fonts/NotoSansCJK-Regular.ttc", 2),
        ("/system/fonts/NotoSerifCJK-Regular.ttc", 2),
        ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
        ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", 2),
        ("/system/fonts/DroidSansFallback.ttf", None),
        ("C:/Windows/Fonts/simhei.ttf", None),
        ("C:/Windows/Fonts/simsun.ttc", 0),
    ],
}


def _find_font(kind: str):
    for path, index in FONT_CANDIDATES[kind]:
        if Path(path).is_file():
            return path, index
    raise RuntimeError("未找到可用的中文 PDF 字体（需要系统 Noto CJK / 宋体 / 黑体字体）")


def _rgb(value: str | None) -> tuple[int, int, int]:
    if not value or value.lower() in ("auto", "none"):
        return (0, 0, 0)
    value = value.strip().lstrip("#")
    if len(value) != 6:
        return (0, 0, 0)
    try:
        return int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
    except ValueError:
        return (0, 0, 0)


def _font_kind_for_cjk(name: str | None) -> str:
    name = name or ""
    if any(tag in name for tag in ("黑", "Hei", "雅黑", "等线", "Sans", "sans", "微软")):
        return "sans"
    return "serif"


def _is_space(ch: str) -> bool:
    return ch in " \u00a0\u3000\t"


@dataclass
class RChar:
    ch: str
    width: float
    size: int
    bold: bool
    italic: bool
    sup: bool
    color: tuple[int, int, int]
    font: str


@dataclass
class RichParagraph:
    block: P.ParagraphBlock
    align: str
    left: float
    right: float
    first: float
    lines: list[list[RChar]]
    image_path: str | None = None
    image_w: float = 0.0
    image_h: float = 0.0


@dataclass
class RichCell:
    x: float
    width: float
    margins: tuple[float, float, float, float]
    valign: str
    paragraphs: list[RichParagraph]
    borders: list[tuple[str, float, tuple[int, int, int]]] = field(default_factory=list)


@dataclass
class RichRow:
    height: float
    header: bool
    cells: list[RichCell]


@dataclass
class RichTable:
    rows: list[RichRow]
    block: P.TableBlock
    x_offset: float


def _ppr_layout(p) -> tuple[str, float, float, float, int]:
    ppr = p.find(W + "pPr")
    spacing = ppr.find(W + "spacing") if ppr is not None else None
    ind = ppr.find(W + "ind") if ppr is not None else None
    align = "left"
    left = right = first = 0.0
    default_size = 24
    if ppr is not None:
        jc = ppr.find(W + "jc")
        if jc is not None:
            val = jc.get(W + "val") or "left"
            align = {"both": "both", "distribute": "both", "center": "center", "right": "right", "end": "right"}.get(val, "left")
        mark = ppr.find(W + "rPr")
        if mark is not None:
            sz = mark.find(W + "sz")
            if sz is not None and sz.get(W + "val"):
                default_size = int(sz.get(W + "val"))
    if ind is not None:
        left = float(P._get_int(ind, "left", 0))
        right = float(P._get_int(ind, "right", 0))
        first = float(P._get_int(ind, "firstLine", 0))
        left_chars = P._get_int(ind, "leftChars", 0)
        first_chars = P._get_int(ind, "firstLineChars", 0)
        if left_chars and not left:
            left = left_chars * default_size * 10.0 / 100.0
        if first_chars and not first:
            first = first_chars * default_size * 10.0 / 100.0
    return align, left, right, first, default_size


def _rich_chars(p, default_size: int) -> list[RChar]:
    chars: list[RChar] = []
    for run in p.iter(W + "r"):
        rpr = run.find(W + "rPr")
        size = default_size
        bold = italic = sup = False
        cjk_font = "宋体"
        color = (0, 0, 0)
        if rpr is not None:
            sz = rpr.find(W + "sz")
            if sz is not None and sz.get(W + "val"):
                size = int(sz.get(W + "val"))
            b = rpr.find(W + "b")
            bold = b is not None and b.get(W + "val") not in ("0", "false")
            i = rpr.find(W + "i")
            italic = i is not None and i.get(W + "val") not in ("0", "false")
            va = rpr.find(W + "vertAlign")
            sup = va is not None and va.get(W + "val") in ("superscript", "subscript")
            col = rpr.find(W + "color")
            if col is not None:
                color = _rgb(col.get(W + "val"))
            fonts = rpr.find(W + "rFonts")
            if fonts is not None:
                cjk_font = fonts.get(W + "eastAsia") or fonts.get(W + "ascii") or cjk_font
            vanish = rpr.find(W + "vanish")
            if vanish is not None and vanish.get(W + "val") not in ("0", "false"):
                continue
        for child in run:
            if child.tag == W + "t":
                for ch in child.text or "":
                    if ch in "\r\n":
                        continue
                    cp = ord(ch)
                    if 32 <= cp <= 126:
                        font = "times"
                        width = P._char_width_twips(ch, size, bold, sup)
                    elif ch == "\t":
                        font = "times"
                        width = 4 * P._char_width_twips(" ", size, bold, sup)
                    else:
                        font = _font_kind_for_cjk(cjk_font)
                        width = P._char_width_twips(ch, size, bold, sup)
                    chars.append(RChar(ch, width, size, bold, italic, sup, color, font))
            elif child.tag == W + "tab":
                width = 4 * P._char_width_twips(" ", size, bold, sup)
                chars.append(RChar("\t", width, size, bold, italic, sup, color, "times"))
            elif child.tag in (W + "br", W + "cr"):
                chars.append(RChar("\n", 0.0, size, bold, italic, sup, color, "times"))
    return chars


def _rich_tokens(chars: list[RChar]):
    tokens = []
    word: list[RChar] = []

    def flush_word():
        if not word:
            return
        part: list[RChar] = []
        for rc in word:
            part.append(rc)
            if rc.ch in "-/":
                tokens.append(("word", sum(x.width for x in part), part))
                part = []
        if part:
            tokens.append(("word", sum(x.width for x in part), part))
        word.clear()

    for rc in chars:
        ch = rc.ch
        if ch == "\n":
            flush_word()
            tokens.append(("break", 0.0, [rc]))
        elif _is_space(ch):
            flush_word()
            tokens.append(("space", rc.width, [rc]))
        elif P._is_cjk_or_fullwidth(ord(ch)):
            flush_word()
            tokens.append(("cjk", rc.width, [rc]))
        else:
            word.append(rc)
    flush_word()
    return tokens


def _rich_lines(chars: list[RChar], first_width: float, rest_width: float) -> list[list[RChar]]:
    tokens = _rich_tokens(chars)
    while tokens and tokens[-1][0] == "space":
        tokens.pop()
    if not tokens:
        return []
    lines: list[list[RChar]] = []
    cur: list[RChar] = []
    cur_width = 0.0
    width = max(first_width, 1.0)

    def newline():
        nonlocal cur, cur_width, width
        lines.append(cur)
        cur = []
        cur_width = 0.0
        width = max(rest_width, 1.0)

    i = 0
    while i < len(tokens):
        kind, w, parts = tokens[i]
        if kind == "break":
            newline()
            i += 1
            continue
        if kind == "space":
            if cur_width <= 0:
                i += 1
                continue
            if cur_width + w > width:
                newline()
                i += 1
                continue
            cur.extend(parts)
            cur_width += w
            i += 1
            continue
        if cur_width + w <= width:
            cur.extend(parts)
            cur_width += w
            i += 1
            continue
        if cur_width > 0:
            if kind == "cjk" and parts[0].ch in P.CLOSING_PUNCT and P.HANG_CLOSING_PUNCTUATION:
                cur.extend(parts)
                cur_width += w
                i += 1
                continue
            newline()
            continue
        if kind == "word" and len(parts) > 1:
            for rc in parts:
                if cur_width > 0 and cur_width + rc.width > width:
                    newline()
                cur.append(rc)
                cur_width += rc.width
            i += 1
            continue
        cur.extend(parts)
        cur_width += w
        i += 1
    lines.append(cur)
    return lines


class MediaExtractor:
    def __init__(self, docx_path: Path, outdir: Path):
        self.zip = zipfile.ZipFile(docx_path)
        self.outdir = outdir
        self.outdir.mkdir(parents=True, exist_ok=True)
        self.rels: dict[str, str] = {}
        try:
            rels_xml = etree.fromstring(self.zip.read("word/_rels/document.xml.rels"))
            for rel in rels_xml:
                rid = rel.get("Id")
                target = rel.get("Target")
                if rid and target:
                    self.rels[rid] = target
        except KeyError:
            pass
        self.cache: dict[str, str] = {}

    def close(self):
        self.zip.close()

    def image_for_rid(self, rid: str | None) -> str | None:
        if not rid or rid not in self.rels:
            return None
        if rid in self.cache:
            return self.cache[rid]
        target = self.rels[rid]
        if target.startswith("/"):
            name = target.lstrip("/")
        else:
            name = posixpath.normpath(posixpath.join("word", target))
        try:
            data = self.zip.read(name)
        except KeyError:
            return None
        out = self.outdir / Path(name).name
        if not out.exists():
            out.write_bytes(data)
        self.cache[rid] = str(out)
        return str(out)

    def paragraph_image(self, p) -> tuple[str | None, float, float]:
        drawing = p.find(".//" + W + "drawing")
        if drawing is None:
            return None, 0.0, 0.0
        blip = drawing.find(".//" + f"{{{A_NS}}}blip")
        if blip is None:
            return None, 0.0, 0.0
        rid = blip.get(f"{{{R_NS}}}embed")
        path = self.image_for_rid(rid)
        extent = drawing.find(".//" + WP + "extent")
        if path is None or extent is None:
            return None, 0.0, 0.0
        try:
            w = int(extent.get("cx")) / EMU_PER_PT
            h = int(extent.get("cy")) / EMU_PER_PT
        except (TypeError, ValueError):
            return None, 0.0, 0.0
        return path, w, h


def _parse_paragraph(p, width_twips: float, media: MediaExtractor) -> RichParagraph:
    block = P._paragraph_block(p, width_twips)
    align, left, right, first, default_size = _ppr_layout(p)
    chars = _rich_chars(p, default_size)
    image_path, image_w, image_h = media.paragraph_image(p) if not chars else (None, 0.0, 0.0)
    lines: list[list[RChar]] = []
    if chars:
        first_width = width_twips - left - right - first
        rest_width = width_twips - left - right
        lines = _rich_lines(chars, first_width, rest_width)
        if block.lines > 0 and len(lines) != block.lines:
            # Keep page geometry identical to pagination.py even if an exotic
            # run (field, symbol) changed the rich line count.
            if len(lines) > block.lines:
                lines = lines[: block.lines]
            else:
                lines = lines + [[] for _ in range(block.lines - len(lines))]
    return RichParagraph(block, align, left, right, first, lines, image_path, image_w, image_h)


def _table_margins(tbl) -> tuple[float, float, float, float]:
    tbl_pr = tbl.find(W + "tblPr")
    vals = [0.0, 108.0, 0.0, 108.0]
    if tbl_pr is not None:
        mar = tbl_pr.find(W + "tblCellMar")
        if mar is not None:
            for idx, name in enumerate(("top", "left", "bottom", "right")):
                child = mar.find(W + name)
                if child is None and name in ("left", "right"):
                    child = mar.find(W + ("start" if name == "left" else "end"))
                if child is not None and child.get(W + "w"):
                    vals[idx] = float(int(child.get(W + "w")))
    return tuple(vals)


def _cell_borders(tc_pr) -> list[tuple[str, float, tuple[int, int, int]]]:
    borders = []
    if tc_pr is None:
        return borders
    node = tc_pr.find(W + "tcBorders")
    if node is None:
        return borders
    for side in ("top", "left", "bottom", "right"):
        child = node.find(W + side)
        if child is None:
            continue
        val = child.get(W + "val")
        if not val or val in ("nil", "none"):
            continue
        try:
            width = int(child.get(W + "sz") or 6) / 8.0
        except ValueError:
            width = 0.75
        color = _rgb(child.get(W + "color"))
        borders.append((side, width, color))
    return borders


def _parse_table(tbl, content_width: float, media: MediaExtractor) -> RichTable:
    pblock = P._table_block(tbl, content_width)
    tbl_pr = tbl.find(W + "tblPr")
    grid = [float(P._get_int(g, "w", 0)) for g in tbl.findall(W + "tblGrid/" + W + "gridCol")]
    table_width = sum(grid) if grid else content_width
    x_offset = 0.0
    if tbl_pr is not None:
        jc = tbl_pr.find(W + "jc")
        ind = tbl_pr.find(W + "tblInd")
        if jc is not None and (jc.get(W + "val") or "").lower() == "center":
            x_offset = (content_width - table_width) / 2.0
        elif ind is not None and ind.get(W + "w"):
            x_offset = float(int(ind.get(W + "w")))
    table_margins = _table_margins(tbl)
    rows: list[RichRow] = []
    for ri, tr in enumerate(tbl.findall(W + "tr")):
        p_row = pblock.rows[ri] if ri < len(pblock.rows) else P.TableRow(height=400.0)
        cells: list[RichCell] = []
        col = 0
        for tc in tr.findall(W + "tc"):
            tc_pr = tc.find(W + "tcPr")
            span = 1
            tc_w = 0.0
            if tc_pr is not None:
                gs = tc_pr.find(W + "gridSpan")
                if gs is not None:
                    span = P._get_int(gs, "val", 1) or 1
                tw = tc_pr.find(W + "tcW")
                if tw is not None and tw.get(W + "type") in (None, "dxa") and tw.get(W + "w"):
                    tc_w = float(int(tw.get(W + "w")))
            if not tc_w:
                tc_w = sum(grid[col:col + span]) if grid else content_width / max(len(tr.findall(W + "tc")), 1)
            cell_x = sum(grid[:col]) if grid else 0.0
            col += span
            top, left, bottom, right = P._cell_margins(tc_pr, table_margins)
            content_w = max(tc_w - left - right, 72.0)
            paragraphs = [_parse_paragraph(p, content_w, media) for p in tc.findall(W + "p")]
            valign_el = tc_pr.find(W + "vAlign") if tc_pr is not None else None
            valign = (valign_el.get(W + "val") if valign_el is not None else "top") or "top"
            cells.append(RichCell(cell_x, tc_w, (top, left, bottom, right), valign, paragraphs, _cell_borders(tc_pr)))
        rows.append(RichRow(p_row.height, p_row.header, cells))
    return RichTable(rows, pblock, x_offset)


def _draw_footer(pdf: FPDF, label: str, page_height: float, page_width: float):
    if not label:
        return
    pdf.set_font("times", "", 9)
    pdf.set_text_color(0, 0, 0)
    pdf.text(page_width / 2.0, page_height - 43.0, str(label))


class Flow:
    def __init__(self, pdf: FPDF, case, labels: list[str] | None, footer: bool):
        self.pdf = pdf
        self.case = case
        self.width = case.width
        self.height = case.height
        self.left = case.margin_left
        self.top = case.margin_top
        self.content_width = case.content_width
        self.capacity = case.capacity + P.PAGE_TOLERANCE_TWIPS
        self.labels = labels or []
        self.footer = footer
        self.used = 0.0
        self.page_idx = 0
        self.total_pages = 0
        self.bookmark_pages: dict[str, str] = {}
        self._begin_page()

    def _begin_page(self):
        self.pdf.add_page()
        self.used = 0.0
        self.total_pages += 1
        if self.footer:
            label = self.labels[self.page_idx] if self.page_idx < len(self.labels) else str(self.page_idx + 1)
            _draw_footer(self.pdf, label, self.height, self.width)

    def turn_page(self):
        self.page_idx += 1
        self._begin_page()

    def _page_label(self) -> str:
        if self.page_idx < len(self.labels):
            return self.labels[self.page_idx]
        return str(self.page_idx + 1)

    def _draw_text(self, x: float, baseline: float, text: str, font: str, size: float, bold: bool, italic: bool, color: tuple[int, int, int]):
        if not text:
            return
        self.pdf.set_text_color(*color)
        if font == "times":
            style = ("B" if bold else "") + ("I" if italic else "")
            self.pdf.set_font("times", style, size)
            self.pdf.text(x, baseline, text)
            return
        self.pdf.set_font(font, "", size)
        if bold:
            self.pdf.text(x, baseline, text)
            self.pdf.text(x + 0.25, baseline, text)
        else:
            self.pdf.text(x, baseline, text)

    def _draw_line_chars(self, chars: list[RChar], x_start_twips: float, y_top_twips: float, line_height_twips: float):
        if not chars:
            return
        x_pt = self.left + x_start_twips / TWIPS_PER_PT
        line_top_pt = self.top + y_top_twips / TWIPS_PER_PT
        base_y = line_top_pt + (line_height_twips / TWIPS_PER_PT) * BASELINE_FACTOR
        group: list[RChar] = []
        group_key = None
        group_x = x_pt
        cur_x = x_pt

        def flush():
            nonlocal group, group_key, group_x
            if not group:
                return
            text = "".join(c.ch for c in group)
            first = group[0]
            size = first.size / 2.0 * (0.65 if first.sup else 1.0)
            y = base_y - (first.size / 2.0 * 0.35 if first.sup else 0.0)
            self._draw_text(group_x, y, text, first.font, size, first.bold, first.italic, first.color)
            group = []
            group_key = None

        for rc in chars:
            if _is_space(rc.ch) or rc.ch == "\n":
                flush()
                cur_x += rc.width / TWIPS_PER_PT
                continue
            key = (rc.font, rc.size, rc.bold, rc.italic, rc.sup, rc.color)
            if key != group_key:
                flush()
                group_key = key
                group_x = cur_x
            group.append(rc)
            cur_x += rc.width / TWIPS_PER_PT
        flush()

    def _draw_paragraph(self, para: RichParagraph, y_top_twips: float, x_content_twips: float = 0.0, content_width_twips: float | None = None):
        block = para.block
        # For table cells x_content_twips is the cell content origin relative to paragraph origin.
        para_left = para.left
        para_right = para.right
        para_first = para.first
        width_twips = content_width_twips if content_width_twips is not None else self.content_width
        # Paragraph line vertical placement. Caller handles before/after.
        if para.image_path:
            w_pt, h_pt = para.image_w, para.image_h
            line_h_twips = block.line_height
            inner_w = width_twips - para_left - para_right
            if para.align == "center":
                x_tw = x_content_twips + para_left + max(0.0, (inner_w - w_pt * TWIPS_PER_PT) / 2.0)
            elif para.align == "right":
                x_tw = x_content_twips + para_left + max(0.0, inner_w - w_pt * TWIPS_PER_PT)
            else:
                x_tw = x_content_twips + para_left
            y_tw = y_top_twips + max(0.0, (line_h_twips - h_pt * TWIPS_PER_PT) / 2.0)
            try:
                self.pdf.image(para.image_path, x=self.left + x_tw / TWIPS_PER_PT, y=self.top + y_tw / TWIPS_PER_PT, w=w_pt, h=h_pt)
            except Exception:
                pass
            return
        for i, line in enumerate(para.lines):
            line_width = sum(c.width for c in line)
            indent = para_left + (para_first if i == 0 else 0.0)
            avail = width_twips - para_left - para_right - (para_first if i == 0 else 0.0)
            if para.align == "center":
                x_start = x_content_twips + indent + max(0.0, (avail - line_width) / 2.0)
            elif para.align == "right":
                x_start = x_content_twips + indent + max(0.0, avail - line_width)
            else:
                x_start = x_content_twips + indent
            self._draw_line_chars(line, x_start, y_top_twips + i * block.line_height, block.line_height)

    def place_paragraph(self, para: RichParagraph, pblocks, idx: int, *, collect_bookmarks: bool = False):
        b = para.block
        eps = 0.5
        if b.page_break_before and self.used > eps:
            self.turn_page()
        if b.keep_next:
            need = P._keep_next_requirement(pblocks, idx)
            if self.used > eps and self.used + need > self.capacity + eps:
                self.turn_page()
        if b.keep_lines and b.lines > 1 and self.used > eps and self.used + b.height > self.capacity + eps:
            self.turn_page()
        if self.used > eps and self.used + b.before + b.line_height > self.capacity + eps:
            self.turn_page()
        if collect_bookmarks:
            label = self._page_label()
            for name in b.bookmarks:
                self.bookmark_pages.setdefault(name, label)
        # before spacing: apply before line top (unless an image).
        self.used += b.before
        if para.image_path:
            if self.used > eps and self.used + b.line_height > self.capacity + eps:
                self.turn_page()
                if collect_bookmarks:
                    for name in b.bookmarks:
                        self.bookmark_pages.setdefault(name, self._page_label())
            self._draw_paragraph(para, self.used)
            self.used += b.line_height
        else:
            for i in range(b.lines):
                if self.used > eps and self.used + b.line_height > self.capacity + eps:
                    self.turn_page()
                if i < len(para.lines):
                    self._draw_line_chars(
                        para.lines[i],
                        para.left + (para.first if i == 0 else 0.0) + (
                            max(0.0, (self.content_width - para.left - para.right - (para.first if i == 0 else 0.0) - sum(c.width for c in para.lines[i])) / 2.0)
                            if para.align == "center" else
                            max(0.0, self.content_width - para.left - para.right - (para.first if i == 0 else 0.0) - sum(c.width for c in para.lines[i]))
                            if para.align == "right" else 0.0
                        ),
                        self.used,
                        b.line_height,
                    )
                self.used += b.line_height
        self.used += b.after

    def place_table(self, table: RichTable):
        tb = table.block
        eps = 0.5
        header_count = tb.header_count
        header_height = tb.header_height
        for ri, row in enumerate(table.rows):
            row_height = tb.rows[ri].height if ri < len(tb.rows) else row.height
            if self.used > eps and self.used + row_height > self.capacity + eps:
                self.turn_page()
                if ri >= header_count and header_count:
                    for hr in range(header_count):
                        hrow = table.rows[hr]
                        hh = tb.rows[hr].height
                        self._draw_table_row(table, hrow, self.used)
                        self.used += hh
            self._draw_table_row(table, row, self.used)
            self.used += row_height

    def _draw_table_row(self, table: RichTable, row: RichRow, y_twips: float):
        row_h = row.height
        for cell in row.cells:
            cell_x = table.x_offset + cell.x
            top, left, bottom, right = cell.margins
            content_x = cell_x + left
            content_w = max(cell.width - left - right, 72.0)
            content_h = sum(p.block.height for p in cell.paragraphs)
            inner_h = row_h - top - bottom
            extra = max(0.0, inner_h - content_h)
            if cell.valign == "center":
                y = y_twips + top + extra / 2.0
            elif cell.valign == "bottom":
                y = y_twips + top + extra
            else:
                y = y_twips + top
            for para in cell.paragraphs:
                b = para.block
                y += b.before
                self._draw_paragraph(para, y, x_content_twips=content_x, content_width_twips=content_w)
                y += b.lines * b.line_height + b.after
            # Cell borders.
            x0 = self.left + cell_x / TWIPS_PER_PT
            x1 = self.left + (cell_x + cell.width) / TWIPS_PER_PT
            y0 = self.top + y_twips / TWIPS_PER_PT
            y1 = self.top + (y_twips + row_h) / TWIPS_PER_PT
            for side, width, color in cell.borders:
                self.pdf.set_draw_color(*color)
                self.pdf.set_line_width(width)
                if side == "top":
                    self.pdf.line(x0, y0, x1, y0)
                elif side == "bottom":
                    self.pdf.line(x0, y1, x1, y1)
                elif side == "left":
                    self.pdf.line(x0, y0, x0, y1)
                elif side == "right":
                    self.pdf.line(x1, y0, x1, y1)
        # reset line style
        try:
            self.pdf.set_dash_pattern(dash=0, gap=0)
        except Exception:
            pass


@dataclass
class SectionGeometry:
    width: float
    height: float
    margin_left: float
    margin_top: float
    content_width: float
    capacity: float


def _geometry(sect_pr) -> SectionGeometry:
    width_tw, height_tw = P._page_geometry(sect_pr)
    pg_sz = sect_pr.find(W + "pgSz") if sect_pr is not None else None
    mar = sect_pr.find(W + "pgMar") if sect_pr is not None else None
    width = P._get_int(pg_sz, "w", 11906) / TWIPS_PER_PT
    height = P._get_int(pg_sz, "h", 16838) / TWIPS_PER_PT
    left = P._get_int(mar, "left", 1797) / TWIPS_PER_PT
    top = P._get_int(mar, "top", 1440) / TWIPS_PER_PT
    return SectionGeometry(width, height, left, top, width_tw, height_tw)


class PdfRenderer:
    def __init__(self, docx_path: Path, media_dir: Path, ruleset: dict | None = None):
        self.docx_path = Path(docx_path)
        self.media = MediaExtractor(self.docx_path, media_dir)
        with zipfile.ZipFile(self.docx_path) as zf:
            root = etree.fromstring(zf.read("word/document.xml"))
        self.sections = P._parse_sections(root)
        self.paginator = P.paginate_docx(self.docx_path)
        first_geom = _geometry(self.sections[0][1])
        self.pdf = FPDF(unit="pt", format=(first_geom.width, first_geom.height))
        self.pdf.set_auto_page_break(False)
        self.pdf.set_margins(0, 0, 0)
        serif_path, serif_idx = _find_font("serif")
        sans_path, sans_idx = _find_font("sans")
        serif_kwargs = {"collection_font_number": serif_idx} if serif_path.endswith(".ttc") and serif_idx is not None else {}
        sans_kwargs = {"collection_font_number": sans_idx} if sans_path.endswith(".ttc") and sans_idx is not None else {}
        self.pdf.add_font("serif", "", serif_path, **serif_kwargs)
        self.pdf.add_font("sans", "", sans_path, **sans_kwargs)
        self.ruleset = ruleset or load_ruleset()
        self.rule_map = {r["id"]: r for r in self.ruleset["rules"]}
        self.flow_bookmarks: dict[str, str] = {}

    def close(self):
        self.media.close()

    def _build_section_items(self, element_list, content_width):
        items = []
        for el in element_list:
            if el.tag == W + "p":
                items.append(_parse_paragraph(el, content_width, self.media))
            elif el.tag == W + "tbl":
                items.append(_parse_table(el, content_width, self.media))
        return items

    def _layout_section(self, section_idx: int, labels: list[str] | None, footer: bool, collect_bookmarks: bool = False) -> Flow:
        elements, sect_pr = self.sections[section_idx]
        geom = _geometry(sect_pr)
        flow = Flow(self.pdf, geom, labels, footer)
        items = self._build_section_items(elements, geom.content_width)
        pblocks = []
        for el in elements:
            if el.tag == W + "p":
                pblocks.append(P._paragraph_block(el, geom.content_width))
            elif el.tag == W + "tbl":
                pblocks.append(P._table_block(el, geom.content_width))
        item_idx = 0
        for p_idx, block in enumerate(pblocks):
            item = items[p_idx]
            if isinstance(item, RichParagraph):
                flow.place_paragraph(item, pblocks, p_idx, collect_bookmarks=collect_bookmarks)
            else:
                flow.place_table(item)
            item_idx += 1
        if collect_bookmarks:
            self.flow_bookmarks.update(flow.bookmark_pages)
        return flow

    def _draw_toc(self, entries: list[dict]):
        elements, sect_pr = self.sections[1]
        geom = _geometry(sect_pr)
        labels = self.paginator["sections"][1]["labels"] if len(self.paginator["sections"]) > 1 else []
        toc_pages = self.paginator["sections"][1]["pages"] if len(self.paginator["sections"]) > 1 else 1
        title = self.rule_map.get("toc.title", {}).get("spec", {})
        entry = self.rule_map.get("toc.entries_font", {}).get("spec", {})
        title_text = title.get("text", "目　　录")
        title_size = float(title.get("size_pt", 16.0))
        title_line = float(title.get("line_pt", 35.0))
        entry_size = float(entry.get("size_pt", 12.0))
        entry_line = float(entry.get("line_pt", 30.0))
        level2_indent = float(entry.get("level2_left_chars", 2)) * entry_size
        # Draw as many pages as the paginator's TOC section contributes.
        pdf = self.pdf
        page_labels = labels or [str(i + 1) for i in range(toc_pages)]
        page_idx = 0
        pdf.add_page()
        _draw_footer(pdf, page_labels[0] if page_labels else "", geom.height, geom.width)
        capacity_pt = geom.capacity / TWIPS_PER_PT
        used = 0.0
        title_baseline = (geom.margin_top + title_line * BASELINE_FACTOR)
        title_family = "sans" if _font_kind_for_cjk(title.get("font", "黑体")) == "sans" else "serif"
        entry_family = "sans" if _font_kind_for_cjk(entry.get("font", "宋体")) == "sans" else "serif"
        pdf.set_font(title_family, "", title_size)
        pdf.set_text_color(0, 0, 0)
        pdf.text((geom.margin_left + (geom.content_width / TWIPS_PER_PT) / 2.0) - pdf.get_string_width(title_text) / 2.0, title_baseline, title_text)
        used += title_line + 18.0
        for item in entries:
            if used + entry_line > capacity_pt + P.PAGE_TOLERANCE_TWIPS / TWIPS_PER_PT + 0.5:
                page_idx += 1
                if page_idx >= toc_pages:
                    # Layout differs from the DOCX estimate; still keep the PDF self-consistent.
                    toc_pages = page_idx + 1
                pdf.add_page()
                _draw_footer(pdf, page_labels[page_idx] if page_idx < len(page_labels) else str(page_idx + 1), geom.height, geom.width)
                used = 0.0
            y_top = geom.margin_top + used
            baseline = y_top + entry_line * BASELINE_FACTOR
            level = int(item.get("level", 1))
            x = geom.margin_left + (level2_indent if level == 2 else 0.0)
            title_text_i = str(item.get("title", ""))
            page_text = str(item.get("page", ""))
            pdf.set_font(entry_family, "", entry_size)
            pdf.set_text_color(0, 0, 0)
            pdf.text(x, baseline, title_text_i)
            title_w = pdf.get_string_width(title_text_i)
            pdf.set_font("times", "", entry_size)
            page_w = pdf.get_string_width(page_text)
            right = geom.margin_left + geom.content_width / TWIPS_PER_PT
            pdf.text(right - page_w, baseline, page_text)
            start = x + title_w + 4.0
            end = right - page_w - 4.0
            if end - start > 6.0:
                try:
                    pdf.set_dash_pattern(dash=0.5, gap=2.5)
                except Exception:
                    pass
                pdf.set_line_width(0.5)
                pdf.line(start, baseline - 1.2, end, baseline - 1.2)
                try:
                    pdf.set_dash_pattern(dash=0, gap=0)
                except Exception:
                    pass
            used += entry_line
        return toc_pages

    def render(self, toc_entries: list[dict], output_path: Path):
        # Cover section (no page number).
        cover = self._layout_section(0, None, footer=False)
        # TOC section labels 1..N.
        self._draw_toc(toc_entries)
        # Body section continues numbering.
        body_labels = self.paginator["sections"][2]["labels"] if len(self.paginator["sections"]) > 2 else None
        body = self._layout_section(2, body_labels, footer=True, collect_bookmarks=True)
        self.pdf.output(str(output_path))
        return {
            "pdf_pages": self.pdf.page_no(),
            "document_pages": self.paginator.get("total_pages"),
            "pdf_bookmarks": self.flow_bookmarks,
            "expected_bookmarks": self.paginator.get("bookmarks", {}),
        }


def render_pdf(docx_path: str | Path, toc_entries: list[dict], output_path: str | Path, ruleset: dict | None = None) -> dict:
    import tempfile
    docx_path = Path(docx_path)
    output_path = Path(output_path)
    with tempfile.TemporaryDirectory(prefix="yelv-pdf-") as tmp:
        renderer = PdfRenderer(docx_path, Path(tmp), ruleset=ruleset)
        try:
            return renderer.render(toc_entries, output_path)
        finally:
            renderer.close()
