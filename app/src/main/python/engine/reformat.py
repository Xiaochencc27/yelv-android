"""Prepare documents that were already produced by this formatter for a rerun.

An already formatted document contains a generated cover and a TOC section.
Those must not be analysed as body content, otherwise the new output gets a
second cover/TOC and duplicated headings.  Only a document carrying our TOC
field signature (or the exact generated section layout) is touched.
"""
from __future__ import annotations

import re

from . import pagination as P

W = P.W

_LABELS = {
    "题目": "title",
    "作者": "author",
    "学号": "student_id",
    "所属学院": "college",
    "学院": "college",
    "专业年级": "major_grade",
    "指导教师": "advisor",
    "职称": "advisor_title",
    "完成时间": "date",
}


def _cell_text(tc) -> str:
    text = "".join(node.text or "" for node in tc.iter(W + "t"))
    return re.sub(r"\s+", " ", text).strip()


def _label_key(text: str) -> str | None:
    clean = re.sub(r"[\s:：]+", "", text or "")
    return _LABELS.get(clean)


def _cover_metadata(elements) -> dict[str, str]:
    table = next((el for el in elements if el.tag == W + "tbl"), None)
    if table is None:
        return {}
    meta: dict[str, str] = {}
    for ri, tr in enumerate(table.findall(W + "tr")):
        cells = [_cell_text(tc) for tc in tr.findall(W + "tc")]
        if ri == 0:
            if len(cells) >= 2 and cells[1].strip():
                meta["title"] = cells[1].strip()
            continue
        i = 0
        while i + 1 < len(cells):
            key = _label_key(cells[i])
            if key:
                value = cells[i + 1].strip()
                if value:
                    meta[key] = value
                i += 2
            else:
                i += 1
    return meta


def _has_our_toc(elements) -> bool:
    for el in elements:
        if el.tag != W + "p":
            continue
        for instr in el.iter(W + "instrText"):
            text = instr.text or ""
            if "PAGEREF" in text and "_YlToc" in text:
                return True
    return False


def _first_text(elements) -> str:
    for el in elements:
        if el.tag != W + "p":
            continue
        text = "".join(node.text or "" for node in el.iter(W + "t"))
        clean = re.sub(r"\s+", "", text)
        if clean:
            return clean
    return ""


def prepare_reformatted_document(doc) -> dict:
    """Remove generated front matter from an already formatted input document.

    Returns cover metadata found in the old cover (title/author/college/...)
    so it can be restored after analysis.
    """
    sections = P._parse_sections(doc.element)
    if len(sections) < 2:
        return {}
    toc_idx: int | None = None
    for idx, (elements, _sect) in enumerate(sections):
        if _has_our_toc(elements):
            toc_idx = idx
            break
    if toc_idx is None:
        # WPS may have replaced the field with static TOC text.  Recognise the
        # exact generated cover + TOC layout as a fallback.
        if len(sections) >= 3:
            cover_text = "".join(
                "".join(n.text or "" for n in el.iter(W + "t"))
                for el in sections[0][0]
            )
            toc_first = _first_text(sections[1][0])
            if "吉首大学教务处制" in cover_text and "本科生毕业论文" in cover_text and toc_first in ("目录", "目\u3000\u3000录"):
                toc_idx = 1
    if toc_idx is None or toc_idx + 1 >= len(sections):
        return {}
    cover_meta = _cover_metadata(sections[0][0])
    body = doc.element.find(W + "body")
    removed = set()
    for idx in range(toc_idx + 1):
        for el in sections[idx][0]:
            removed.add(el)
    for child in list(body):
        if child in removed:
            body.remove(child)
    duplicate_meta = _strip_duplicate_leading_cover(doc)
    for key, value in duplicate_meta.items():
        if value and not cover_meta.get(key):
            cover_meta[key] = value
    return cover_meta

def _normalize_text(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def _element_text(el) -> str:
    return "".join(node.text or "" for node in el.iter(W + "t"))


def _looks_like_cover_table(table) -> bool:
    text = _normalize_text(_element_text(table))
    return "题目" in text and ("所属学院" in text or "完成时间" in text)


def _strip_duplicate_leading_cover(doc) -> dict:
    """Repair an older buggy rerun whose body still contains a cover + TOC.

    Such files have a generated cover table and TOC entries inside the body
    section, followed by the real thesis title.  Only touch them when a cover
    table is at the very beginning and the exact cover title appears later.
    """
    body = doc.element.find(W + "body")
    children = [child for child in body if child.tag != W + "sectPr"]
    if not children:
        return {}
    lead_table = None
    for child in children[:4]:
        if child.tag == W + "tbl":
            lead_table = child
            break
        if child.tag == W + "p" and _normalize_text(_element_text(child)) and "本科生毕业论文" not in _normalize_text(_element_text(child)):
            return {}
    if lead_table is None or not _looks_like_cover_table(lead_table):
        return {}
    meta = _cover_metadata([lead_table])
    title = _normalize_text(meta.get("title", ""))
    if not title:
        return {}
    for idx, child in enumerate(children):
        if idx == 0 or child.tag != W + "p":
            continue
        if _normalize_text(_element_text(child)) == title:
            for removable in children[:idx]:
                body.remove(removable)
            return meta
    return {}

