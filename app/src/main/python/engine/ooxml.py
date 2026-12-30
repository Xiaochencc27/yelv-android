from __future__ import annotations

from copy import deepcopy
from typing import Iterable

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NSMAP = {"w": W_NS, "r": R_NS, "m": M_NS, "a": A_NS, "wp": WP_NS, "pic": PIC_NS}

LATIN = "Times New Roman"
SONG = "宋体"
HEI = "黑体"


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def sub(tag: str, **attrs):
    node = OxmlElement(tag if ":" in tag else f"w:{tag}")
    for key, value in attrs.items():
        if value is None:
            continue
        node.set(qn(f"w:{key}"), str(value))
    return node


def add(parent, tag: str, **attrs):
    node = sub(tag, **attrs)
    parent.append(node)
    return node


def twips(pt: float) -> int:
    return int(round(pt * 20))


def pt_to_half(pt: float) -> int:
    return int(round(pt * 2))


def make_rpr(
    *,
    cjk: str = SONG,
    latin: str = LATIN,
    size: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    color: str = "000000",
    superscript: bool = False,
    hidden: bool = False,
    hint: str = "eastAsia",
):
    rpr = sub("rPr")
    add(rpr, "rFonts", ascii=latin, hAnsi=latin, eastAsia=cjk, cs=latin, hint=hint)
    add(rpr, "b", val="1" if bold else "0")
    add(rpr, "bCs", val="1" if bold else "0")
    add(rpr, "i", val="1" if italic else "0")
    add(rpr, "iCs", val="1" if italic else "0")
    add(rpr, "color", val=color)
    add(rpr, "kern", val="0")
    add(rpr, "sz", val=pt_to_half(size))
    add(rpr, "szCs", val=pt_to_half(size))
    if underline:
        add(rpr, "u", val="single")
    if superscript:
        add(rpr, "vertAlign", val="superscript")
    if hidden:
        add(rpr, "vanish")
    add(rpr, "lang", val="en-US", eastAsia="zh-CN")
    return rpr


def make_run(
    text: str = "",
    *,
    cjk: str = SONG,
    latin: str = LATIN,
    size: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    color: str = "000000",
    superscript: bool = False,
    hidden: bool = False,
    hint: str = "eastAsia",
):
    run = sub("r")
    run.append(
        make_rpr(
            cjk=cjk,
            latin=latin,
            size=size,
            bold=bold,
            italic=italic,
            underline=underline,
            color=color,
            superscript=superscript,
            hidden=hidden,
            hint=hint,
        )
    )
    if text != "":
        node = sub("t")
        if text[:1].isspace() or text[-1:].isspace() or "\u3000" in text:
            node.set(f"{{{XML_NS}}}space", "preserve")
        node.text = text
        run.append(node)
    return run


def make_pPr(
    *,
    align: str | None = None,
    line_pt: float | None = 20.0,
    line_twips: int | None = None,
    line_rule: str = "exact",
    before_pt: float = 0.0,
    after_pt: float = 0.0,
    first_line_chars: float | None = None,
    first_line_twips: int | None = None,
    left_chars: float | None = None,
    left_twips: int | None = None,
    right_twips: int = 0,
    keep_next: bool = False,
    keep_lines: bool = False,
    page_break_before: bool = False,
    outline_level: int | None = None,
    tabs: Iterable[dict] | None = None,
    widow_control: bool = False,
    num_id: int | None = None,
    num_level: int = 0,
    hanging_twips: int | None = None,
    mark_rpr=None,
    snap_to_grid: bool = False,
):
    ppr = sub("pPr")
    if keep_next:
        add(ppr, "keepNext")
    if keep_lines:
        add(ppr, "keepLines")
    if page_break_before:
        add(ppr, "pageBreakBefore")
    add(ppr, "widowControl", val="1" if widow_control else "0")
    if num_id is not None:
        numpr = add(ppr, "numPr")
        add(numpr, "ilvl", val=str(num_level))
        add(numpr, "numId", val=str(num_id))
    if tabs:
        tabs_el = add(ppr, "tabs")
        for tab in tabs:
            add(tabs_el, "tab", **tab)
    if not snap_to_grid:
        add(ppr, "snapToGrid", val="0")
    spacing = {"before": twips(before_pt), "after": twips(after_pt), "beforeLines": 0, "afterLines": 0, "beforeAutospacing": 0, "afterAutospacing": 0}
    if line_pt is not None:
        spacing["line"] = twips(line_pt) if line_twips is None else line_twips
        spacing["lineRule"] = line_rule
    add(ppr, "spacing", **spacing)

    ind = {}
    if hanging_twips is not None:
        ind["hanging"] = hanging_twips
    elif first_line_chars is not None:
        ind["firstLineChars"] = int(round(first_line_chars * 100))
        ind["firstLine"] = first_line_twips if first_line_twips is not None else int(round(first_line_chars * 240))
    elif first_line_twips is not None:
        ind["firstLine"] = first_line_twips
    else:
        ind["firstLineChars"] = 0
        ind["firstLine"] = 0
    if left_chars is not None:
        ind["leftChars"] = int(round(left_chars * 100))
        ind["left"] = left_twips if left_twips is not None else int(round(left_chars * 240))
    elif left_twips is not None:
        ind["left"] = left_twips
    else:
        ind["left"] = 0
    ind["right"] = right_twips
    add(ppr, "ind", **ind)
    if align:
        add(ppr, "jc", val=align)
    if outline_level is not None:
        add(ppr, "outlineLvl", val=outline_level)
    if mark_rpr is not None:
        ppr.append(mark_rpr)
    return ppr


def make_paragraph(
    runs: Iterable | None = None,
    *,
    ppr=None,
    bookmark_start: str | None = None,
    bookmark_end: bool = False,
    bookmark_id: int | None = None,
):
    p = sub("p")
    if ppr is not None:
        p.append(ppr)
    if bookmark_start:
        bid = str(bookmark_id if bookmark_id is not None else 1)
        add(p, "bookmarkStart", id=bid, name=bookmark_start)
    for run in runs or []:
        p.append(run)
    if bookmark_end:
        add(p, "bookmarkEnd", id=str(bookmark_id if bookmark_id is not None else 1))
    return p


def make_text_runs(text: str, **kw):
    return [make_run(text, **kw)] if text != "" else []


def make_field(instr: str, cached: str, rpr, *, dirty: bool = False):
    runs = []
    r1 = sub("r")
    r1.append(deepcopy(rpr))
    fc = add(r1, "fldChar", fldCharType="begin")
    if dirty:
        fc.set(qn("w:dirty"), "true")
    runs.append(r1)
    r2 = sub("r")
    r2.append(deepcopy(rpr))
    it = add(r2, "instrText")
    it.set(f"{{{XML_NS}}}space", "preserve")
    it.text = instr
    runs.append(r2)
    r3 = sub("r")
    r3.append(deepcopy(rpr))
    add(r3, "fldChar", fldCharType="separate")
    runs.append(r3)
    runs.append(make_run(cached, **rpr_to_kwargs(rpr)))
    r5 = sub("r")
    r5.append(deepcopy(rpr))
    add(r5, "fldChar", fldCharType="end")
    runs.append(r5)
    return runs


def rpr_to_kwargs(rpr) -> dict:
    rf = rpr.find(w("rFonts"))
    sz = rpr.find(w("sz"))
    b = rpr.find(w("b"))
    c = rpr.find(w("color"))
    va = rpr.find(w("vertAlign"))
    return {
        "cjk": rf.get(w("eastAsia")) if rf is not None else SONG,
        "latin": rf.get(w("ascii")) if rf is not None else LATIN,
        "size": int(sz.get(w("val"))) / 2 if sz is not None else 12.0,
        "bold": b is not None and b.get(w("val"), "1") not in ("0", "false", "off"),
        "color": c.get(w("val")) if c is not None else "000000",
        "superscript": va is not None and va.get(w("val")) == "superscript",
        "hint": rf.get(w("hint")) if rf is not None else "eastAsia",
    }


def make_tab_run(rpr) -> object:
    r = sub("r")
    r.append(deepcopy(rpr))
    r.append(sub("tab"))
    return r
