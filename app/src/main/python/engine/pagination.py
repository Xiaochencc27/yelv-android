"""A small layout estimator for the documents produced by this engine.

It reads the generated OOXML and estimates where each page break happens so the
table of contents can contain real page numbers even without Microsoft Word.
"""
from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
W = f"{{{W_NS}}}"
WP = f"{{{WP_NS}}}"
EMU_PER_TWIP = 635.0
TWIPS_PER_PT = 20.0

# Times New Roman compatible ASCII advance widths (1/1000 em).
ASCII_WIDTHS = (
    250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278,
    500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444,
    921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722,
    556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500,
    333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500,
    500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541,
)
BOLD_ASCII_WIDTHS = (
    250, 333, 555, 500, 500, 1000, 833, 278, 333, 333, 500, 570, 250, 333, 250, 278,
    500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500,
    930, 722, 667, 722, 722, 667, 611, 778, 778, 389, 500, 778, 667, 944, 722, 778,
    611, 778, 722, 556, 667, 722, 722, 1000, 722, 722, 667, 333, 278, 333, 581, 500,
    333, 500, 556, 444, 556, 444, 333, 500, 556, 278, 333, 556, 278, 833, 556, 500,
    556, 556, 444, 389, 333, 556, 500, 722, 500, 500, 444, 394, 220, 394, 520,
)
ZERO_WIDTH = {"\u200b", "\u200c", "\u200d", "\u2060", "\ufeff"}
CLOSING_PUNCT = set("，。、；：！？）》】」』”’…—·,.;:!?)]}%")
OPENING_PUNCT = set("（《【「『“‘([{")
SPACES = set(" \u00a0\u3000\t")
HANG_CLOSING_PUNCTUATION = False
PAGE_TOLERANCE_TWIPS = 20.0
KEEP_NEXT_MIN_LINES = 1.0


def _is_cjk_or_fullwidth(cp: int) -> bool:
    return (
        0x2E80 <= cp <= 0x9FFF
        or 0xF900 <= cp <= 0xFAFF
        or 0xFE30 <= cp <= 0xFE4F
        or 0xFF00 <= cp <= 0xFFEF
        or 0x2000 <= cp <= 0x206F
        or 0x3000 <= cp <= 0x303F
        or 0xAC00 <= cp <= 0xD7AF
        or 0x20000 <= cp <= 0x3FFFF
    )


def _char_width_twips(ch: str, size_half_points: int, bold: bool = False, superscript: bool = False) -> float:
    if not ch:
        return 0.0
    if ch in ZERO_WIDTH:
        return 0.0
    cp = ord(ch)
    if 32 <= cp <= 126:
        table = BOLD_ASCII_WIDTHS if bold else ASCII_WIDTHS
        width = table[cp - 32] / 1000.0
    elif ch == "\u3000":
        width = 1.0
    elif _is_cjk_or_fullwidth(cp):
        width = 1.0
    elif cp < 0x0250:
        width = 0.5
    else:
        width = 1.0
    size_twips = size_half_points * 10.0
    if superscript:
        size_twips *= 0.65
    return width * size_twips


def _chars_from_paragraph(p) -> list[tuple[str, int, bool, bool]]:
    chars: list[tuple[str, int, bool, bool]] = []
    for run in p.iter(W + "r"):
        rpr = run.find(W + "rPr")
        size = 24
        bold = False
        superscript = False
        if rpr is not None:
            sz = rpr.find(W + "sz")
            if sz is not None and sz.get(W + "val"):
                size = int(sz.get(W + "val"))
            b = rpr.find(W + "b")
            bold = b is not None and b.get(W + "val") not in ("0", "false")
            va = rpr.find(W + "vertAlign")
            superscript = va is not None and va.get(W + "val") in ("superscript", "subscript")
            vanish = rpr.find(W + "vanish")
            if vanish is not None and vanish.get(W + "val") not in ("0", "false"):
                continue
        for child in run:
            tag = child.tag
            if tag == W + "t":
                for ch in child.text or "":
                    chars.append((ch, size, bold, superscript))
            elif tag == W + "tab":
                chars.append(("\t", size, bold, superscript))
            elif tag in (W + "br", W + "cr"):
                typ = child.get(W + "type")
                if typ == "page":
                    chars.append(("\f", size, bold, superscript))
                else:
                    chars.append(("\n", size, bold, superscript))
    return chars


def _make_tokens(chars):
    tokens = []
    word = []

    def flush_word():
        if not word:
            return
        part = []
        part_w = 0.0
        for ch, w, sz, bold, sup in word:
            part.append((ch, w, sz, bold, sup))
            part_w += w
            if ch in "-/":
                tokens.append(("word", part_w, "".join(c for c, *_ in part), part))
                part = []
                part_w = 0.0
        if part:
            tokens.append(("word", part_w, "".join(c for c, *_ in part), part))
        word.clear()

    for ch, sz, bold, sup in chars:
        if ch in "\n\f":
            flush_word()
            tokens.append(("break", 0.0, ch, []))
        elif ch in SPACES:
            flush_word()
            if ch == "\t":
                w = 4 * _char_width_twips(" ", sz, bold, sup)
            else:
                w = _char_width_twips(ch, sz, bold, sup)
            tokens.append(("space", w, ch, []))
        elif _is_cjk_or_fullwidth(ord(ch)):
            flush_word()
            tokens.append(("cjk", _char_width_twips(ch, sz, bold, sup), ch, []))
        else:
            word.append((ch, _char_width_twips(ch, sz, bold, sup), sz, bold, sup))
    flush_word()
    return tokens


def _count_lines(chars, first_width: float, rest_width: float) -> int:
    tokens = _make_tokens(chars)
    while tokens and tokens[-1][0] == "space":
        tokens.pop()
    if not tokens:
        return 1
    lines = 1
    cur = 0.0
    width = max(first_width, 1.0)
    i = 0
    while i < len(tokens):
        kind, w, text, parts = tokens[i]
        if kind == "break":
            lines += 1
            cur = 0.0
            width = max(rest_width, 1.0)
            i += 1
            continue
        if kind == "space":
            if cur <= 0:
                i += 1
                continue
            if cur + w > width:
                lines += 1
                cur = 0.0
                width = max(rest_width, 1.0)
                i += 1
                continue
            cur += w
            i += 1
            continue
        if cur + w <= width:
            cur += w
            i += 1
            continue
        if cur > 0:
            if kind == "cjk" and text in CLOSING_PUNCT and HANG_CLOSING_PUNCTUATION:
                # Word hangs or compresses closing punctuation rather than wrapping it alone.
                cur += w
                i += 1
                continue
            lines += 1
            cur = 0.0
            width = max(rest_width, 1.0)
            continue
        # The token itself is wider than an empty line.
        if kind == "word" and parts:
            for ch, cw, sz, bold, sup in parts:
                if cur > 0 and cur + cw > width:
                    lines += 1
                    cur = 0.0
                    width = max(rest_width, 1.0)
                cur += cw
            i += 1
            continue
        cur = w
        i += 1
    return lines


@dataclass
class ParagraphBlock:
    lines: int = 1
    line_height: float = 400.0
    before: float = 0.0
    after: float = 0.0
    keep_next: bool = False
    keep_lines: bool = False
    page_break_before: bool = False
    bookmarks: list[str] = field(default_factory=list)
    kind: str = "p"

    @property
    def height(self) -> float:
        return self.before + self.lines * self.line_height + self.after


@dataclass
class TableRow:
    height: float
    header: bool = False
    cant_split: bool = True


@dataclass
class TableBlock:
    rows: list[TableRow] = field(default_factory=list)
    kind: str = "table"

    @property
    def header_count(self) -> int:
        count = 0
        for row in self.rows:
            if row.header:
                count += 1
            else:
                break
        return count

    @property
    def header_height(self) -> float:
        return sum(r.height for r in self.rows[: self.header_count])


def _get_int(el, attr: str, default: int = 0) -> int:
    if el is None:
        return default
    value = el.get(W + attr)
    if value is None:
        return default
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _first_child_attr(el, tag: str, attr: str, default=None):
    if el is None:
        return default
    child = el.find(W + tag)
    if child is None:
        return default
    return child.get(W + attr, default)


def _image_height_twips(p) -> float:
    best = 0.0
    for ext in p.iter(WP + "extent"):
        cy = ext.get("cy")
        if cy:
            try:
                best = max(best, int(cy) / EMU_PER_TWIP)
            except ValueError:
                pass
    return best


def _paragraph_block(p, width_twips: float, toc_section: bool = False) -> ParagraphBlock:
    ppr = p.find(W + "pPr")
    spacing = ppr.find(W + "spacing") if ppr is not None else None
    ind = ppr.find(W + "ind") if ppr is not None else None
    line_val = _get_int(spacing, "line", 0)
    line_rule = spacing.get(W + "lineRule") if spacing is not None else None
    before = float(_get_int(spacing, "before", 0))
    after = float(_get_int(spacing, "after", 0))
    before_lines = _get_int(spacing, "beforeLines", 0)
    after_lines = _get_int(spacing, "afterLines", 0)
    first_line = float(_get_int(ind, "firstLine", 0))
    first_chars = _get_int(ind, "firstLineChars", 0)
    left = float(_get_int(ind, "left", 0))
    right = float(_get_int(ind, "right", 0))
    left_chars = _get_int(ind, "leftChars", 0)
    keep_next = ppr is not None and ppr.find(W + "keepNext") is not None
    keep_lines = ppr is not None and ppr.find(W + "keepLines") is not None
    page_break_before = ppr is not None and ppr.find(W + "pageBreakBefore") is not None
    bookmarks = [b.get(W + "name") for b in p.iter(W + "bookmarkStart") if b.get(W + "name")]

    chars = _chars_from_paragraph(p)
    has_page_field = any(
        "PAGEREF" in (node.text or "") for node in p.iter(W + "instrText")
    )
    image_height = _image_height_twips(p)
    # Default paragraph mark font size.
    default_size = 24
    if ppr is not None:
        mark = ppr.find(W + "rPr")
        if mark is not None:
            sz = mark.find(W + "sz")
            if sz is not None and sz.get(W + "val"):
                default_size = int(sz.get(W + "val"))
    max_size = default_size
    for _ch, sz, _b, _s in chars:
        max_size = max(max_size, sz)

    if first_chars and not first_line:
        first_line = first_chars * default_size * 10.0 / 100.0
    if left_chars and not left:
        left = left_chars * default_size * 10.0 / 100.0

    if toc_section and has_page_field:
        lines = 1
    elif image_height > 0 and not chars:
        lines = 1
    else:
        first_width = width_twips - left - right - first_line
        rest_width = width_twips - left - right
        lines = _count_lines(chars, first_width, rest_width)

    if line_rule == "exact" and line_val > 0:
        line_height = float(line_val)
    elif line_rule == "atLeast" and line_val > 0:
        line_height = max(float(line_val), max_size * 10.0 * 1.15)
    else:
        multiplier = (line_val / 240.0) if line_val > 0 else 1.0
        line_height = max(image_height, max_size * 10.0 * 1.15 * multiplier)
    if image_height > line_height:
        line_height = image_height

    if before_lines and not before:
        before = before_lines / 100.0 * line_height
    if after_lines and not after:
        after = after_lines / 100.0 * line_height
    return ParagraphBlock(
        lines=lines,
        line_height=line_height,
        before=before,
        after=after,
        keep_next=keep_next,
        keep_lines=keep_lines,
        page_break_before=page_break_before,
        bookmarks=bookmarks,
    )


def _cell_margins(tc_pr, table_margins) -> tuple[float, float, float, float]:
    top, left, bottom, right = table_margins
    if tc_pr is None:
        return table_margins
    mar = tc_pr.find(W + "tcMar")
    if mar is None:
        return table_margins
    vals = {"top": top, "left": left, "bottom": bottom, "right": right}
    for side, key in (("top", "top"), ("left", "start"), ("bottom", "bottom"), ("right", "end")):
        child = mar.find(W + side)
        if child is not None and child.get(W + "w"):
            vals[key] = float(int(child.get(W + "w")))
    # "start"/"end" synonyms
    for key, alt in (("left", "start"), ("right", "end")):
        child = mar.find(W + alt)
        if child is not None and child.get(W + "w"):
            vals[key] = float(int(child.get(W + "w")))
    return vals["top"], vals["left"], vals["bottom"], vals["right"]


def _table_block(tbl, width_twips: float) -> TableBlock:
    tbl_pr = tbl.find(W + "tblPr")
    grid = [float(_get_int(g, "w", 0)) for g in tbl.findall(W + "tblGrid/" + W + "gridCol")]
    table_margins = (0.0, 108.0, 0.0, 108.0)
    if tbl_pr is not None:
        tbl_mar = tbl_pr.find(W + "tblCellMar")
        if tbl_mar is not None:
            vals = list(table_margins)
            for idx, name in enumerate(("top", "left", "bottom", "right")):
                child = tbl_mar.find(W + name)
                if child is None and name in ("left", "right"):
                    child = tbl_mar.find(W + ("start" if name == "left" else "end"))
                if child is not None and child.get(W + "w"):
                    vals[idx] = float(int(child.get(W + "w")))
            table_margins = tuple(vals)

    rows: list[TableRow] = []
    for tr in tbl.findall(W + "tr"):
        tr_pr = tr.find(W + "trPr")
        header = tr_pr is not None and tr_pr.find(W + "tblHeader") is not None
        cant_split = not (tr_pr is not None and tr_pr.find(W + "cantSplit") is not None and tr_pr.find(W + "cantSplit").get(W + "val") in ("0", "false"))
        tr_h_el = tr_pr.find(W + "trHeight") if tr_pr is not None else None
        tr_h = float(_get_int(tr_h_el, "val", 0))
        tr_rule = tr_h_el.get(W + "hRule") if tr_h_el is not None else None
        max_cell_height = 0.0
        col = 0
        for tc in tr.findall(W + "tc"):
            tc_pr = tc.find(W + "tcPr")
            span = 1
            tc_w = 0.0
            if tc_pr is not None:
                gs = tc_pr.find(W + "gridSpan")
                if gs is not None:
                    span = _get_int(gs, "val", 1) or 1
                tw = tc_pr.find(W + "tcW")
                if tw is not None and tw.get(W + "type") in (None, "dxa") and tw.get(W + "w"):
                    tc_w = float(int(tw.get(W + "w")))
            if not tc_w:
                tc_w = sum(grid[col:col + span]) if grid else width_twips / max(len(tr.findall(W + "tc")), 1)
            col += span
            top, left, bottom, right = _cell_margins(tc_pr, table_margins)
            content_width = max(tc_w - left - right, 72.0)
            cell_height = top + bottom
            for child in tc:
                if child.tag == W + "p":
                    cell_height += _paragraph_block(child, content_width).height
                elif child.tag == W + "tbl":
                    nested = _table_block(child, content_width)
                    cell_height += sum(r.height for r in nested.rows)
            max_cell_height = max(max_cell_height, cell_height)
        if tr_rule == "exact" and tr_h > 0:
            row_height = tr_h
        else:
            row_height = max(max_cell_height, tr_h)
        rows.append(TableRow(height=row_height, header=header, cant_split=cant_split))
    return TableBlock(rows=rows)


def _parse_sections(root) -> list[tuple[list, object]]:
    body = root.find(W + "body")
    sections: list[tuple[list, object]] = []
    elements: list = []
    for child in body:
        if child.tag == W + "sectPr":
            sections.append((elements, child))
            elements = []
            continue
        elements.append(child)
        if child.tag == W + "p":
            ppr = child.find(W + "pPr")
            sect = ppr.find(W + "sectPr") if ppr is not None else None
            if sect is not None:
                sections.append((elements, sect))
                elements = []
    if elements:
        sections.append((elements, None))
    return sections


def _page_geometry(sect_pr) -> tuple[float, float]:
    if sect_pr is None:
        return 8312.0, 13958.0
    pg_sz = sect_pr.find(W + "pgSz")
    mar = sect_pr.find(W + "pgMar")
    width = float(_get_int(pg_sz, "w", 11906) - _get_int(mar, "left", 1797) - _get_int(mar, "right", 1797) - _get_int(mar, "gutter", 0))
    height = float(_get_int(pg_sz, "h", 16838) - _get_int(mar, "top", 1440) - _get_int(mar, "bottom", 1440))
    return width, height


def _block_start_requirement(block) -> float:
    if isinstance(block, ParagraphBlock):
        if block.keep_lines or block.lines == 1:
            return block.height
        return block.before + block.line_height
    if isinstance(block, TableBlock) and block.rows:
        return block.rows[0].height
    return 0.0


def _keep_next_requirement(blocks, idx: int) -> float:
    block = blocks[idx]
    if isinstance(block, ParagraphBlock):
        need = block.height if (block.keep_lines or block.lines <= 1) else block.before + block.lines * block.line_height + block.after
    elif isinstance(block, TableBlock):
        need = block.rows[0].height if block.rows else 0.0
    else:
        need = 0.0
    j = idx + 1
    while j < len(blocks):
        nxt = blocks[j]
        if isinstance(nxt, ParagraphBlock):
            if nxt.page_break_before:
                break
            if nxt.keep_next:
                need += nxt.height if (nxt.keep_lines or nxt.lines <= 1) else nxt.before + nxt.line_height
                j += 1
                continue
            if nxt.keep_lines:
                need += nxt.height
            else:
                need += nxt.before + min(nxt.lines, KEEP_NEXT_MIN_LINES) * nxt.line_height
            break
        if isinstance(nxt, TableBlock):
            need += nxt.rows[0].height if nxt.rows else 0.0
            break
        break
    return need


def _layout_section(blocks, capacity: float) -> dict:
    capacity = capacity + PAGE_TOLERANCE_TWIPS
    pages = 1
    used = 0.0
    bookmark_pages: dict[str, int] = {}
    eps = 0.5

    def turn_page():
        nonlocal pages, used
        pages += 1
        used = 0.0

    for idx, block in enumerate(blocks):
        if isinstance(block, ParagraphBlock):
            if block.page_break_before and used > eps:
                turn_page()
            if block.keep_next:
                need = _keep_next_requirement(blocks, idx)
                if used > eps and used + need > capacity + eps:
                    turn_page()
            if block.keep_lines and block.lines > 1 and used > eps and used + block.height > capacity + eps:
                turn_page()
            # Decide the first line's page before recording bookmarks.
            if used > eps and used + block.before + block.line_height > capacity + eps:
                turn_page()
            for name in block.bookmarks:
                bookmark_pages.setdefault(name, pages - 1)
            used += block.before
            if block.keep_lines and block.lines > 1:
                for _ in range(block.lines):
                    if used > eps and used + block.line_height > capacity + eps:
                        turn_page()
                    used += block.line_height
            else:
                for _ in range(block.lines):
                    if used > eps and used + block.line_height > capacity + eps:
                        turn_page()
                    used += block.line_height
            used += block.after
        elif isinstance(block, TableBlock):
            header_count = block.header_count
            header_height = block.header_height
            for row_idx, row in enumerate(block.rows):
                repeat_header = 0.0
                if used > eps and used + row.height > capacity + eps:
                    turn_page()
                    if row_idx >= header_count and header_count:
                        repeat_header = header_height
                        used += repeat_header
                elif used <= eps and row_idx >= header_count and header_count and pages > 1 and used == 0.0 and False:
                    pass
                used += row.height
    return {"pages": pages, "bookmarks": bookmark_pages}


def paginate_docx(path) -> dict:
    """Return {"bookmarks": {bookmark: "page"}, "sections": [...], "total_pages": int}."""
    with zipfile.ZipFile(path) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    sections = _parse_sections(root)
    section_results = []
    next_label = 1
    all_bookmarks: dict[str, str] = {}
    for idx, (elements, sect_pr) in enumerate(sections):
        width, height = _page_geometry(sect_pr)
        blocks = []
        toc_section = idx == 1
        for el in elements:
            if el.tag == W + "p":
                blocks.append(_paragraph_block(el, width, toc_section=toc_section))
            elif el.tag == W + "tbl":
                blocks.append(_table_block(el, width))
        result = _layout_section(blocks, height)
        start = None
        if sect_pr is not None:
            pg_num = sect_pr.find(W + "pgNumType")
            if pg_num is not None and pg_num.get(W + "start") is not None:
                start = int(pg_num.get(W + "start"))
        base = start if start is not None else (1 if idx == 0 else next_label)
        pages = result["pages"]
        labels = [str(base + i) for i in range(pages)]
        next_label = base + pages
        for name, page_idx in result["bookmarks"].items():
            if 0 <= page_idx < len(labels):
                all_bookmarks[name] = labels[page_idx]
        section_results.append({"pages": pages, "labels": labels, "blocks": blocks})
    total_pages = sum(s["pages"] for s in section_results)
    return {
        "bookmarks": all_bookmarks,
        "sections": section_results,
        "total_pages": total_pages,
    }


def update_toc_field_pages(document, mapping: dict[str, str]) -> int:
    """Replace cached PAGEREF results with our computed page numbers."""
    updated = 0
    for paragraph in document.element.body.iter(W + "p"):
        runs = list(paragraph.iter(W + "r"))
        bookmark = None
        for run in runs:
            instr = run.find(W + "instrText")
            if instr is not None and "PAGEREF" in (instr.text or ""):
                match = re.search(r"PAGEREF\s+(\S+)", instr.text or "")
                if match:
                    bookmark = match.group(1)
                break
        if not bookmark or bookmark not in mapping:
            continue
        in_result = False
        set_done = False
        for run in runs:
            fld = run.find(W + "fldChar")
            if fld is not None:
                kind = fld.get(W + "fldCharType")
                if kind == "separate":
                    in_result = True
                    continue
                if kind == "end":
                    break
            if not in_result:
                continue
            text = run.find(W + "t")
            if text is None:
                continue
            if not set_done:
                text.text = mapping[bookmark]
                text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                set_done = True
            else:
                text.text = ""
        if set_done:
            updated += 1
    return updated
