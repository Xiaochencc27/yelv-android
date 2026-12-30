from __future__ import annotations

import re
from collections import Counter, defaultdict
from datetime import datetime
from typing import Any

from .analyzer import ThesisModel, cjk_count
from .rules import load_ruleset

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
FIELD_LABELS = {
    "title": "题目", "author": "作者", "student_id": "学号", "college": "所属学院", "major_grade": "专业年级",
    "advisor": "指导教师", "advisor_title": "职称", "date": "完成时间",
}
DISABLED_GROUP_LABELS = {
    "page": "页面", "body": "正文与标题", "toc": "目录", "cover": "封面",
    "refs": "参考文献与引用", "checks": "检查阈值", "custom_checks": "自定义检查清单",
}


def text_statistics(model: ThesisModel, metrics: dict) -> dict:
    parts: list[str] = []

    def add(text: str | None):
        if text:
            parts.append(text)

    add(model.metadata.get("title"))
    add(model.cn_abstract)
    add("；".join(model.cn_keywords))
    add(model.en_title)
    add(model.en_abstract)
    add(model.en_author)
    add(model.en_affiliation)
    add(model.author)
    add(model.affiliation)
    for block in model.body:
        typ = block["type"]
        if typ in ("h1", "h2", "h3", "ack", "ref", "body", "appendix_heading"):
            add(block.get("text"))
            add(block.get("inline_body"))
        elif typ == "formula":
            add(block.get("text"))
        elif typ == "table":
            cap = block.get("caption")
            if cap:
                add(cap.get("label"))
                add(cap.get("title"))
                add(cap.get("unit"))
            for note in block.get("notes", []):
                add(note)
            el = block["element"]
            for t in el.iter(f"{{{W_NS}}}t"):
                add(t.text)
        elif typ == "figure":
            cap = block.get("caption")
            if cap:
                add(cap.get("label"))
                add(cap.get("title"))
    joined = "\n".join(parts)
    cjk = cjk_count(joined)
    latin_words = len(re.findall(r"[A-Za-z][A-Za-z'\-]*", joined))
    return {"cjk_chars": cjk, "latin_words": latin_words, "counted_text_units": len(parts), "method": "按语义内容统计汉字字符（不含标点、空白、目录重复项及英文单词字母）"}


def citation_audit(model: ThesisModel, citation_pattern: str, metrics: dict) -> dict:
    pattern = re.compile(citation_pattern)
    seq: list[int] = []
    markers = 0
    for block in model.body:
        if block["type"] == "body" or (block["type"] == "h3" and block.get("inline_body")):
            text = block.get("text", "") if block["type"] == "body" else block.get("inline_body", "")
            for m in pattern.finditer(text):
                markers += 1
                inner = m.group(1) if m.lastindex else m.group(0).strip("[]")
                for token in re.split(r"[,，]\s*", inner):
                    token = token.strip()
                    range_match = re.fullmatch(r"(\d+)\s*[\-–—]\s*(\d+)", token)
                    if range_match:
                        a, b = int(range_match.group(1)), int(range_match.group(2))
                        if a <= b and b - a <= 100:
                            seq.extend(range(a, b + 1))
                        else:
                            seq.append(a)
                    elif token.isdigit():
                        seq.append(int(token))
    ref_numbers = []
    malformed_refs = []
    for block in model.body:
        if block["type"] != "ref":
            continue
        number = block.get("ref_number")
        if number is None:
            m = re.match(r"^\s*\[(\d+)\]", block.get("text", ""))
            number = int(m.group(1)) if m else None
        if number is not None:
            ref_numbers.append(int(number))
        else:
            malformed_refs.append(block.get("text", "")[:30])
    first_use = list(dict.fromkeys(seq))
    cited_set = set(seq)
    ref_set = set(ref_numbers)
    missing_in_refs = [n for n in first_use if n not in ref_set]
    uncited_refs = [n for n in ref_numbers if n not in cited_set]
    ascending = first_use == sorted(first_use)
    starts_one = bool(first_use) and first_use[0] == 1
    sequential = bool(first_use) and first_use == list(range(1, len(first_use) + 1))
    duplicate_reference_numbers = len(ref_numbers) != len(set(ref_numbers))
    duplicate_citation_consistent = not missing_in_refs and not duplicate_reference_numbers
    reference_order_matches = bool(ref_numbers) and ref_numbers[: len(first_use)] == first_use
    passed = (
        bool(seq) and bool(ref_numbers) and not missing_in_refs and not uncited_refs
        and ascending and starts_one and sequential and not malformed_refs
        and not duplicate_reference_numbers and reference_order_matches
    )
    return {
        "markers": markers,
        "citation_sequence": seq,
        "first_use_order": first_use,
        "reference_numbers": ref_numbers,
        "missing_in_references": missing_in_refs,
        "uncited_references": uncited_refs,
        "ascending_first_use": ascending,
        "starts_at_one": starts_one,
        "sequential_from_one": sequential,
        "duplicate_reference_numbers": duplicate_reference_numbers,
        "duplicate_citation_consistent": duplicate_citation_consistent,
        "reference_order_matches": reference_order_matches,
        "unnumbered_reference_entries": len(malformed_refs),
        "passed": passed,
    }


def _manual_item(item_id: str, title: str, detail: str, action: str, *, level: str = "review", category: str = "content") -> dict:
    return {"id": item_id, "title": title, "detail": detail, "action": action, "level": level, "category": category}


def _suggestion(item_id: str, title: str, detail: str, action: str = "", *, category: str = "checks") -> dict:
    return {"id": item_id, "title": title, "detail": detail, "action": action, "category": category}


def build_report(model: ThesisModel, result, source_info: dict, output_info: dict, toc_refresh: dict, ruleset: dict | None = None) -> dict:
    ruleset = ruleset or load_ruleset()
    rules = ruleset["rules"]
    rd = {r["id"]: r for r in rules}
    m = result.metrics
    profile = ruleset.get("profile") or {"id": None, "name": "内置默认", "builtin": True, "overrides_count": 0, "custom_checks": []}
    custom_checks = profile.get("custom_checks") or []
    validation: dict[str, Any] = {}
    stats = text_statistics(model, m)
    m["cjk_chars"] = stats["cjk_chars"]
    validation["text"] = stats

    title_chars = cjk_count(m.get("title_main", ""))
    validation["title_chars"] = {"count": title_chars, "max": rd["checks.title_length"]["spec"]["max_chars"], "passed": bool(m.get("cn_title")) and title_chars <= rd["checks.title_length"]["spec"]["max_chars"]}
    cn_len = m.get("cn_abstract_chars", 0)
    aspec = rd["checks.cn_abstract_content"]["spec"]
    validation["cn_abstract"] = {"chars": cn_len, "target": aspec["target_chars"], "acceptable_range": [aspec["acceptable_min"], aspec["acceptable_max"]], "length_in_range": aspec["acceptable_min"] <= cn_len <= aspec["acceptable_max"]}
    kspec = rd["checks.cn_keywords_count"]["spec"]
    validation["cn_keywords"] = {"count": m.get("cn_keywords", 0), "min": kspec["min"], "max": kspec["max"], "passed": kspec["min"] <= m.get("cn_keywords", 0) <= kspec["max"], "terms": m.get("cn_keywords_list", [])}
    validation["en_keywords"] = {"count": m.get("en_keywords", 0), "terms": m.get("en_keywords_list", [])}
    validation["ack"] = {"present": bool(m.get("ack")), "chars": m.get("ack_chars", 0), "max": rd["checks.ack_length"]["spec"]["max_cjk_chars"], "passed": bool(m.get("ack")) and m.get("ack_chars", 0) <= rd["checks.ack_length"]["spec"]["max_cjk_chars"]}
    validation["references"] = {"count": m.get("references", 0), "min": rd["checks.refs_count"]["spec"]["min_entries"], "passed": m.get("references", 0) >= rd["checks.refs_count"]["spec"]["min_entries"]}
    validation["word_count"] = {"cjk_chars": stats["cjk_chars"], "min": rd["checks.min_words"]["spec"]["min_cjk_chars"], "passed": stats["cjk_chars"] >= rd["checks.min_words"]["spec"]["min_cjk_chars"]}
    audit = citation_audit(model, rd["body.citations"]["spec"]["pattern"], m)
    validation["citations"] = audit
    renumber = model.source_flags.get("citation_renumbering") or {}

    applied: list[dict] = []

    def apply(rule_id: str, detail: str):
        r = rd[rule_id]
        applied.append({"id": rule_id, "category": r["category"], "title": r["title"], "detail": detail, "automation": r["automation"]})

    paper = rd["page.paper"]["spec"]
    paper_width_cm = float(paper.get("width_cm", 21.0))
    paper_height_cm = float(paper.get("height_cm", 29.7))
    paper_width_twips = int(round(paper_width_cm * 1440.0 / 2.54))
    paper_height_twips = int(round(paper_height_cm * 1440.0 / 2.54))
    paper_orientation = "横向" if paper_width_cm > paper_height_cm else "纵向"
    apply("page.paper", f"已设为 {paper_width_cm:g} × {paper_height_cm:g} cm（{paper_width_twips} × {paper_height_twips} twips），{paper_orientation}。")
    margins = rd["page.margins"]["spec"]
    distances = rd["page.header_footer_distance"]["spec"]
    apply("page.margins", f"上 {margins.get('top_cm', 2.54):g} cm、下 {margins.get('bottom_cm', 2.54):g} cm，左 {margins.get('left_cm', 3.17):g} cm、右 {margins.get('right_cm', 3.17):g} cm，装订线 0 cm。")
    apply("page.header_footer_distance", f"页眉 {distances.get('header_cm', 1.5):g} cm、页脚 {distances.get('footer_cm', 1.75):g} cm（距页面边界）。")
    apply("page.header_clean", "已移除模板及原稿的页眉引用，成稿页眉为空白；红色格式说明不进入论文。")
    apply("page.numbering", "封面无页码；目录起在页脚居中显示 PAGE 域，小五号 Times New Roman，页码自 1 起连续。")
    apply("typography.default_fonts", "中文字体按角色统一为宋体 / 黑体；西文与阿拉伯数字用 Times New Roman；全文字色为黑色。")
    brand = rd["cover.brand"]["spec"]
    cover_style = rd["cover.fields_style"]["spec"]
    if m.get("cover_custom"):
        apply("cover.brand", f"已使用自定义封面模板“{m.get('cover_custom_name') or '自定义封面'}”，保留模板原有版式、校徽与标题文字。")
        apply("cover.fields_style", "封面信息栏按自定义模板原有的字体、字号与下划线样式填写，只替换识别到的栏目内容。")
    else:
        apply("cover.brand", f"已按封面模板重建独立封面：校徽与校名题字、“{brand.get('heading', '本科生毕业论文')}”、信息填写栏及页底“{brand.get('issuer', '吉首大学教务处制')}”；封面题目栏按要求留空，题目显示在正文首页。")
        apply("cover.fields_style", f"封面栏目{cover_style.get('font', '宋体')} {cover_style.get('size_pt', 18):g} 磅{'加粗' if cover_style.get('labels_bold', True) else '常规'}，填写值{cover_style.get('font', '宋体')} {cover_style.get('size_pt', 18):g} 磅{'加粗' if cover_style.get('values_bold', False) else '常规'}，下划线填写栏统一。")
    filled = [FIELD_LABELS[k] for k in FIELD_LABELS if m.get("metadata", {}).get(k)]
    missing_fields = m.get("missing_fields", [])
    cover_detail = f"已写入 {len(filled)}/8 项：" + ("、".join(filled) if filled else "无") + "。"
    if missing_fields:
        cover_detail += "缺失留空：" + "、".join(FIELD_LABELS[k] for k in missing_fields) + "。"
    apply("cover.metadata_fill", cover_detail)
    toc_title = rd["toc.title"]["spec"]
    toc_entry = rd["toc.entries_font"]["spec"]
    apply("toc.title", f"“{toc_title.get('text', '目　　录')}”已另起一页，居中，{toc_title.get('size_pt', 16):g} 磅 {toc_title.get('font', '黑体')}，行距 {toc_title.get('line_pt', 35):g} 磅。")
    apply("toc.entries_font", f"目录 {m.get('toc_entries', 0)} 条，条目用 {toc_entry.get('size_pt', 12):g} 磅 {toc_entry.get('font', '宋体')} / {toc_entry.get('latin', 'Times New Roman')}、固定行距 {toc_entry.get('line_pt', 30):g} 磅；二级条目缩进 {toc_entry.get('level2_left_chars', 2):g} 字符。")
    apply("toc.levels", f"按顺序收录到二级标题，共 {m.get('toc_entries', 0)} 条；三级标题不进入目录。")
    refresh_ok = bool(toc_refresh.get("refreshed"))
    resolved = sum(1 for i in result.toc_items if i.get("resolved"))
    if refresh_ok and resolved == len(result.toc_items):
        page_preview = "、".join(f"{i['title']} {i['page']}" for i in result.toc_items[:5])
        apply("toc.leaders_pages", f"已插入点线右对齐页码，并由 Microsoft Word 更新书签引用域；{resolved}/{len(result.toc_items)} 条页码已解析。")
    elif refresh_ok:
        apply("toc.leaders_pages", f"已插入点线右对齐页码并刷新域；{resolved}/{len(result.toc_items)} 条已解析，其余需人工更新。")

    if m.get("cn_title"):
        apply("front.cn_title", f"“{m.get('title_main', '')}”用小二号黑体居中，不缩进；主标题 {title_chars} 个汉字。")
    if m.get("cn_subtitle"):
        apply("front.cn_subtitle", "副标题另起一行，小三号宋体居中，以“——”开头。")
    if m.get("cn_author"):
        apply("front.cn_author", f"作者“{m.get('author', '')}”用四号宋体居中。")
    if m.get("cn_affiliation"):
        apply("front.cn_affiliation", f"单位“{m.get('affiliation', '')}”用小四号宋体居中。")
    if m.get("cn_abstract"):
        apply("front.cn_abstract_label", "“摘要：”用小四号黑体，与摘要正文同段，段首缩进 2 字符。")
        apply("front.cn_abstract_body", f"摘要正文 {cn_len} 个汉字，用五号宋体，固定行距 20 磅，段前段后 0。")
    if m.get("cn_keywords"):
        apply("front.cn_keywords", f"已规范“关键词：”标签及分号，小四号黑体标签 + 五号宋体术语，共 {m.get('cn_keywords')} 个关键词。")
    if m.get("en_title"):
        apply("front.en_title", "英文主标题用三号 Times New Roman、加粗、居中。")
    if m.get("en_subtitle"):
        apply("front.en_subtitle", f"英文副标题用小三号 Times New Roman 居中不加粗，其后留 {m.get('en_subtitle_blank_lines', 0)} 个空行。")
    if m.get("en_author"):
        apply("front.en_author", f"英文署名“{m.get('en_author', '')}”用四号 Times New Roman 居中。")
    if m.get("en_affiliation"):
        apply("front.en_affiliation", "英文单位用小四号 Times New Roman 居中。")
    if m.get("en_abstract"):
        apply("front.en_abstract_label", "“Abstract:”用小四号 Times New Roman 加粗，仅首字母大写，与正文同段。")
        apply("front.en_abstract_body", f"英文摘要 {m.get('en_abstract_words', 0)} 个英文词，用小四号 Times New Roman 常规体、固定行距 20 磅。")
    if m.get("en_keywords"):
        apply("front.en_keywords", f"标签统一为“Key words:”并加粗；{m.get('en_keywords')} 个关键词用英文分号和小四号 Times New Roman 常规体排印。")
    if m.get("body_paragraphs"):
        body_font = rd["body.text_font"]["spec"]
        indent = rd["body.first_line_indent"]["spec"]
        align = rd["body.alignment"]["spec"]
        align_text = {"both": "两端对齐", "left": "左对齐", "center": "居中", "right": "右对齐"}.get(align.get("alignment", "both"), align.get("alignment", "both"))
        first_pt = float(indent.get("first_line_chars", 2)) * float(body_font.get("size_pt", 12))
        apply("body.text_font", f"{m.get('body_paragraphs', 0)} 个正文自然段统一为 {body_font.get('size_pt', 12):g} 磅 {body_font.get('cjk_font', '宋体')} / {body_font.get('latin_font', 'Times New Roman')}、黑色；已清除原有字体、字号、颜色、下划线等直接格式。")
        apply("body.first_line_indent", f"正文自然段首行缩进 {indent.get('first_line_chars', 2):g} 字符（{first_pt:g} pt），左右缩进为 0；清除手工空格缩进。")
        apply("body.alignment", f"正文{align_text}，行距固定值 {align.get('line_pt', 20):g} 磅，段前 {align.get('before_pt', 0):g}、段后 {align.get('after_pt', 0):g}，关闭网格对齐。")
    def _heading_applied(rule_id: str, count: int, extra: str = ""):
        spec = rd[rule_id]["spec"]
        align_text = {"left": "居左", "center": "居中", "right": "居右"}.get(spec.get("alignment", "left"), spec.get("alignment", "left"))
        bold = "加粗" if spec.get("bold") else "常规"
        apply(rule_id, f"{count} 个{'一' if rule_id == 'body.h1' else '二' if rule_id == 'body.h2' else '三'}级标题：{spec.get('size_pt', 12):g} 磅 {spec.get('font', '黑体')}{bold}，{align_text}，首行缩进 {spec.get('first_line_indent_chars', 2):g} 字符，行距 {spec.get('line_pt', 20):g} 磅{extra}。")
    if m.get("h1"):
        _heading_applied("body.h1", m.get("h1", 0), "，独立成段")
    if m.get("h2"):
        _heading_applied("body.h2", m.get("h2", 0), "，统一全角中文序号")
    if m.get("h3"):
        extra = f"，其中 {m.get('h3_inline', 0)} 个为标题后同段接排正文" if m.get("h3_inline") else ""
        _heading_applied("body.h3", m.get("h3", 0), f"，阿拉伯数字后用英文句点{extra}；按单独成段/后接正文分别处理句号")
    if m.get("h1", 0) >= 2:
        apply("body.h1_spacing", "自第二个一级标题起，每个一级标题前保留一个空行；第一个一级标题前不加。")
    if m.get("citations"):
        fields = m.get("citation_fields", 0)
        if renumber:
            apply("body.citations", f"已将正文中 {m.get('citations')} 处方括号文献序号设为上标并替换为 Word 交叉引用域（引用类型“编号项”、引用内容“段落编号”，共 {fields} 个 REF 域），指向 {m.get('citation_targets', 0)} 条参考文献的自动编号；序号按正文首次引用顺序排列，同一文献重复引用沿用首次编号。")
        else:
            apply("body.citations", f"已将正文中 {m.get('citations')} 处方括号文献序号设为上标并替换为 Word 交叉引用域（共 {fields} 个 REF 域）。")
    if m.get("cross_references"):
        apply("body.cross_references", f"已将正文中 {m.get('cross_references')} 处表/图引用改为 Word 交叉引用域（REF），指向 {m.get('cross_reference_targets', 0)} 个图表题注书签；更新域后编号会随题注同步。")
    if m.get("tables"):
        apply("tables.three_line", f"{m.get('tables')} 张表已改为三线表：顶线、底线 1.5 pt，表头下分隔线 0.75 pt；竖线、左右框线、内部横线、底纹全部清除，表头跨页重复。")
        apply("tables.font", f"表内 {m.get('table_cells', 0)} 个单元格文字统一为五号宋体 / Times New Roman、黑色、固定行距 20 磅。")
        apply("tables.alignment", "表内各单元格水平及垂直居中；单位信息放在表题行右侧。")
        if m.get("table_captions"):
            apply("tables.caption", f"{m.get('table_captions')} 个表题置于表格上方：表号居左、表名居中、单位居右（其中 {m.get('table_units', 0)} 个含单位）。")
        if m.get("table_notes"):
            apply("tables.source_note", f"{m.get('table_notes')} 条资料来源注记紧跟表下，用五号宋体、左对齐。")
        apply("tables.spacing", "表格整体已在相邻正文之间保留一个空行。")
    if m.get("figures"):
        apply("figures.position", f"{m.get('figures')} 幅插图已独立成段并居中；原图尺寸、像素与嵌入对象均保留。")
        if m.get("figure_captions"):
            apply("figures.caption", f"{m.get('figure_captions')} 个图名已置于图下，居中，五号宋体 / Times New Roman。")
        apply("figures.spacing", "插图整体已在相邻正文之间保留一个空行。")
    if m.get("ack"):
        if m.get("refs_heading"):
            apply("back.ack_spacing", "最后正文与致谢之间、致谢与参考文献之间各留一个空行。")
        apply("back.ack_style", f"致谢与“致谢：”标签同段为四号宋体、首行缩进 2 字符、固定行距 20 磅，共 {m.get('ack_chars', 0)} 个汉字。")
    if m.get("refs_heading") or m.get("references"):
        refs_heading = rd["back.refs_heading"]["spec"]
        align_text = {"left": "居左", "center": "居中", "right": "居右"}.get(refs_heading.get("alignment", "left"), refs_heading.get("alignment", "left"))
        apply("back.refs_heading", f"参考文献标题“{refs_heading.get('label', '参考文献：')}”用 {refs_heading.get('size_pt', 12):g} 磅 {refs_heading.get('font', '黑体')}，{align_text}，不缩进。")
    if m.get("references"):
        refs_entry = rd["back.refs_entries"]["spec"]
        apply("back.refs_entries", f"{m.get('references')} 条参考文献已按正文首次引用顺序重排并使用 Word 自动编号（[1]、[2]…）：{refs_entry.get('size_pt', 10.5):g} 磅 {refs_entry.get('font', '宋体')} / {refs_entry.get('latin', 'Times New Roman')}、固定行距 {refs_entry.get('line_pt', 20):g} 磅、黑色、不首行缩进。")
        apply("back.refs_first_citation_order", f"已按正文首次引用顺序重排文献表并使用 Word 编号功能自动编号：从 [1] 开始，共 {renumber.get('cited_unique', 0)} 篇被引文献；正文引用为指向编号项的交叉引用域，增删文献后列表编号自动更新，按 Ctrl+A 后 F9 更新域即可刷新正文引用；同一文献重复引用沿用首次编号；未引用条目保留在文献表末尾并提示核对。")

    if not profile.get("builtin", True):
        disabled_labels = [DISABLED_GROUP_LABELS.get(group_id, group_id) for group_id in (profile.get("disabled_groups") or [])]
        disabled_note = ""
        if disabled_labels:
            disabled_note = f"已停用分组：{'、'.join(disabled_labels)}（这些分组沿用内置默认规则）。"
        apply("custom.profile", f"本次使用自定义模板“{profile.get('name', '我的模板')}”：覆盖 {profile.get('overrides_count', 0)} 项参数，未覆盖项继续使用内置默认值。{disabled_note}")
    if custom_checks:
        apply("custom.checklist", f"已启用 {len(custom_checks)} 条自定义检查项，列入人工确认清单；不自动改动论文内容。")
    if validation["word_count"]["passed"]:
        apply("checks.min_words", f"全文语义内容汉字数 {stats['cjk_chars']}，达到不少于 {validation['word_count']['min']} 字的要求（保守统计，不含目录重复项）。")
    if validation["title_chars"]["passed"]:
        apply("checks.title_length", f"中文主标题 {title_chars} 个汉字，未超过 {validation['title_chars']['max']} 字建议上限。")
    if validation["cn_keywords"]["passed"]:
        apply("checks.cn_keywords_count", f"识别到 {m.get('cn_keywords')} 个中文关键词，在 {validation['cn_keywords']['min']}～{validation['cn_keywords']['max']} 个范围内，并已用“；”分隔。")
    if validation["ack"]["passed"]:
        apply("checks.ack_length", f"致谢正文 {m.get('ack_chars', 0)} 个汉字，不超过 {validation['ack']['max']} 字。")
    if validation["references"]["passed"]:
        apply("checks.refs_count", f"共识别 {m.get('references')} 条参考文献，不少于 {validation['references']['min']} 篇。")
    if audit["passed"]:
        apply("checks.citation_order", f"正文 {audit['markers']} 处引用按首次出现顺序为 {audit['first_use_order']}，与文献表编号一一对应，无缺号、无未引用条目。")

    manual: list[dict] = []
    suggestions: list[dict] = []
    if m.get("cover_built"):
        values = "；".join(f"{FIELD_LABELS[k]}：{m.get('metadata', {}).get(k) or '（未识别，成稿留空）'}" for k in FIELD_LABELS)
        detail = f"程序从原稿提取并写入：{values}。"
        if missing_fields:
            detail += " 未识别到的栏目已留空：" + "、".join(FIELD_LABELS[k] for k in missing_fields) + "。"
            if model.source_flags.get("college_defaulted"):
                detail += " 原稿未注明所属学院，已按本模板预设为“商学院”。"
            suggestions.append(_suggestion(
                "cover.autofill", "封面已自动补齐，缺失信息已留空", detail,
                "需要的话，打开成稿在封面空白栏补填姓名、学号、指导教师等信息；不补填也可以直接使用当前成稿。",
                category="cover",
            ))
        else:
            if model.source_flags.get("college_defaulted"):
                detail += " 原稿未注明所属学院，已按本模板预设为“商学院”。"
            manual.append(_manual_item("cover.verify", "核对封面信息", detail, "打开成稿，逐项核对姓名、学号、专业年级、指导教师及职称、完成日期；信息有误可直接在封面修改。", level="review", category="cover"))

    missing_sections = []
    if not m.get("cn_title"):
        missing_sections.append("中文题目")
    if m.get("cn_abstract") is None:
        missing_sections.append("中文摘要")
    if not m.get("cn_keywords"):
        missing_sections.append("中文关键词")
    if not m.get("en_title"):
        missing_sections.append("英文题目")
    if not m.get("en_author"):
        missing_sections.append("英文作者")
    if m.get("en_abstract") is None:
        missing_sections.append("英文摘要")
    if not m.get("en_keywords"):
        missing_sections.append("英文关键词")
    if not m.get("cn_affiliation"):
        missing_sections.append("中文作者单位")
    if not m.get("en_affiliation"):
        missing_sections.append("英文作者单位")
    if not m.get("ack"):
        missing_sections.append("致谢")
    if not m.get("refs_heading") and not m.get("references"):
        missing_sections.append("参考文献")
    if missing_sections:
        suggestions.append(_suggestion(
            "structure.missing", "原稿中未识别到部分栏目", "未识别到：" + "、".join(missing_sections) + "。程序不会编造单位、摘要、致谢或文献内容，成稿仅排版已识别内容。",
            "如需要这些栏目，可在原稿补写后重新排版，或直接在成稿中补充；不影响本次成稿生成。",
            category="structure",
        ))

    if toc_refresh.get("engine") == "内置分页引擎" and toc_refresh.get("refreshed"):
        suggestions.append(_suggestion(
            "toc.builtin", "目录页码已由内置分页引擎写入",
            f"当前环境没有 Microsoft Word，目录页码按模板的 {float(rd['page.paper']['spec'].get('width_cm', 21.0)):g} × {float(rd['page.paper']['spec'].get('height_cm', 29.7)):g} cm 页面、字号、行距和图表尺寸自动计算并写入成稿。",
            "一般可直接使用；如更换了字体、手动改动了版式或内容，请在 WPS/Word 中更新目录域以重新分页。",
            category="toc",
        ))

    renumbered = int(model.source_flags.get("renumbered_headings") or 0)
    if renumbered:
        suggestions.append(_suggestion(
            "headings.renumbered", "标题编号已转换为模板格式",
            f"原稿中有 {renumbered} 个标题使用阿拉伯数字或罗马数字编号，已按模板转换为“一、”“（一）”“1.”等编号。",
            "请核对转换后的标题层级与编号；正文文字没有改动。",
            category="body",
        ))

    if not validation["title_chars"]["passed"] and m.get("cn_title"):
        suggestions.append(_suggestion(
            "title.length", "建议：中文主标题可再精简", f"当前识别到 {title_chars} 个汉字，模板建议一般不超过 {validation['title_chars']['max']} 字。",
            "可考虑精简主标题，或用破折号把副标题拆开；不修改也不影响本次成稿。",
            category="front",
        ))
    if m.get("cn_subtitle") or m.get("en_subtitle"):
        manual.append(_manual_item("title.subtitle", "核对主、副标题的拆分", "程序按破折号自动拆分了主标题与副标题，并分别套用字号；不以冒号等其他符号猜测副标题。", "请确认拆分位置正确；若误拆，可调整原稿题目中的破折号后重新排版。", level="review", category="front"))

    if m.get("cn_abstract") is not None:
        status = f"在建议的 {validation['cn_abstract']['acceptable_range'][0]}～{validation['cn_abstract']['acceptable_range'][1]} 字长度区间内" if validation["cn_abstract"]["length_in_range"] else f"不在建议的 {validation['cn_abstract']['acceptable_range'][0]}～{validation['cn_abstract']['acceptable_range'][1]} 字长度区间内，请重点核对"
        manual.append(_manual_item("cn_abstract.content", "人工确认中文摘要的内容与篇幅", f"已识别摘要正文 {cn_len} 个汉字，{status}。模板建议约 300 字，并应包含写作目的、意义、研究方法、研究过程、主体内容、结论及创新点。", "通读摘要，确认要素完整、表述准确、无错别字；程序只负责格式，不评价内容质量。", level="review", category="front"))

    if m.get("en_abstract") is not None or m.get("en_keywords"):
        en_terms = m.get("en_keywords_list", [])
        en_detail = f"识别到 {m.get('en_abstract_words', 0)} 个英文摘要词、{len(en_terms)} 个英文关键词（{'；'.join(en_terms) if en_terms else '未识别'}）。"
        manual.append(_manual_item("en.language", "人工校核英文摘要、关键词的翻译与大小写", en_detail + " 程序统一了“Abstract:”“Key words:”标签和分号，但保留关键词原大小写，未自动改单复数或翻译。", "请核对英文摘要与中文摘要内容一致、语法准确；关键词除专有名词外用小写，并与中文关键词一一对应。", level="review", category="front"))
    if m.get("figures"):
        manual.append(_manual_item("figures.text", "确认图中文字为五号宋体", f"成稿保留了 {m.get('figures')} 幅插图的原始图像或嵌入对象，只调整了图片居中与图名。位图、截图和嵌入图表中的文字无法在 Word 中安全地逐字改字体。", "在 Word 中放大检查图内标签、坐标轴、图例是否为五号（10.5 pt）宋体；如不符合，请在原始绘图工具中修改字号字体后替换图片。", level="review", category="figures"))

    ref_markers = Counter()
    for block in model.body:
        if block["type"] == "ref":
            for marker in re.findall(r"\[([A-Z]{1,2}(?:/OL)?)\]", block.get("text", "")):
                ref_markers[marker] += 1
    marker_summary = "、".join(f"[{k}]×{v}" for k, v in ref_markers.items()) if ref_markers else "未识别到文献类型标志"
    if m.get("references") or m.get("refs_heading"):
        manual.append(_manual_item("references.accuracy", "核对参考文献著录内容与真伪", f"已统一条目版式并按正文首次引用顺序重排，使用 Word 自动编号 {m.get('references', 0)} 条（正文引用为交叉引用域）；识别到类型标志：{marker_summary}。程序不改写作者、出版社、年卷期、页码或网址。", "逐条核对文献真实存在且可溯源；按模板检查 [M]/[J]/[N]/[D]/[EB/OL] 等类型标志、出版信息、起止页码与网址；所引作者只列前三名，超过三名在第三作者后写“，等”。", level="review", category="back"))
    else:
        suggestions.append(_suggestion(
            "references.missing", "建议：补充参考文献", "未识别到参考文献标题或条目；程序不会生成或伪造文献。",
            f"如需要，可按模板补充不少于 {validation['references']['min']} 篇真实文献，每条独立成段（编号可写成 [序号]，排版时会转为 Word 自动编号）；不补充也不影响本次成稿。",
            category="back",
        ))

    if m.get("citations") or m.get("references"):
        if audit["passed"]:
            cite_detail = f"已将正文 {audit['markers']} 处引用设为上标并替换为交叉引用域，按首次引用顺序编号；顺序审计通过：首次引用顺序 {audit['first_use_order']}，文献表编号与之一一对应，重复引用沿用首次编号。"
            cite_level = "review"
        else:
            problems = []
            if not audit["markers"]:
                problems.append("正文未识别到 [n] 引用标记")
            if audit["missing_in_references"]:
                problems.append("引用但文献表缺少序号：" + "、".join(map(str, audit["missing_in_references"])))
            if audit["uncited_references"]:
                problems.append("文献表列出但正文未引用：" + "、".join(map(str, audit["uncited_references"])))
            if not audit["ascending_first_use"]:
                problems.append("首次出现顺序不是升序：" + str(audit["first_use_order"]))
            if audit["markers"] and not audit["starts_at_one"]:
                problems.append("首次引用序号不是 1")
            if not audit.get("sequential_from_one", True):
                problems.append("首次引用编号不是从 1 连续递增")
            if audit.get("duplicate_reference_numbers"):
                problems.append("文献表存在重复编号")
            if not audit.get("reference_order_matches", True):
                problems.append("文献表顺序与首次引用顺序不一致")
            if audit["unnumbered_reference_entries"]:
                problems.append(f"{audit['unnumbered_reference_entries']} 条文献缺少形如 [1] 的开头序号")
            cite_detail = f"已把正文 {audit['markers']} 处形如 [n] 的标记设为上标。自动审计发现问题：" + "；".join(problems) + "。"
            cite_level = "warning"
        manual.append(_manual_item("citations.correspondence", "核对正文引用、观点与文献的对应关系", cite_detail + " 上标格式不能证明引文真实支持相应论述。", "按正文引用顺序核对每条文献是否确实支撑该处观点、作者年份与文献表是否一致；如顺序或编号有误，请修正原稿后重新排版；在 Word 中增删文献后，列表编号自动更新，按 Ctrl+A、F9 更新域可刷新正文引用。", level=cite_level, category="back"))

    if m.get("ack") and not validation["ack"]["passed"]:
        suggestions.append(_suggestion(
            "ack.length", f"建议：致谢可精简至 {validation['ack']['max']} 字内", f"识别到致谢正文 {m.get('ack_chars', 0)} 个汉字，模板建议不超过 {validation['ack']['max']} 字。",
            "可精简致谢内容；不修改也不影响本次成稿，程序不会擅自删改你的致谢。",
            category="back",
        ))
    if m.get("ack") and validation["ack"]["passed"]:
        manual.append(_manual_item("ack.content", "确认致谢对象与措辞", f"致谢正文 {m.get('ack_chars', 0)} 个汉字，长度校验通过。", "核对被致谢的姓名、称谓与措辞是否准确；程序不做事实核验。", level="info", category="back"))

    if m.get("cn_keywords") and not (validation["cn_keywords"]["min"] <= m.get("cn_keywords", 0) <= validation["cn_keywords"]["max"]):
        kw_min, kw_max = validation["cn_keywords"]["min"], validation["cn_keywords"]["max"]
        suggestions.append(_suggestion(
            "keywords.count", f"建议：中文关键词可调整到 {kw_min}～{kw_max} 个", f"当前有 {m.get('cn_keywords')} 个关键词。",
            f"可增删为 {kw_min}～{kw_max} 个能反映论文主要内容的规范名词性术语；不调整也不影响本次成稿，程序不擅自增删内容。",
            category="front",
        ))

    if not validation["references"]["passed"] and m.get("refs_heading"):
        suggestions.append(_suggestion(
            "references.count", f"建议：参考文献少于 {validation['references']['min']} 篇", f"当前识别到 {m.get('references', 0)} 条，模板建议不少于 {validation['references']['min']} 篇。",
            "可补充真实、与论文相关的参考文献；不补充也不影响本次成稿，程序不会补造文献。",
            category="back",
        ))
    if not validation["word_count"]["passed"]:
        suggestions.append(_suggestion(
            "wordcount.short", f"建议：全文汉字数不足 {validation['word_count']['min']} 字", f"保守统计语义内容汉字 {stats['cjk_chars']} 个（不含标点、空白、英文单词字母及目录重复项），模板建议全文不少于 {validation['word_count']['min']} 字。",
            "可扩写论证、案例或分析；不扩写也不影响本次成稿，程序不会灌水凑字。",
            category="checks",
        ))

    for warn in m.get("warnings", []):
        manual.append(_manual_item("input." + warn.get("code", "note").lower(), "原稿结构提示：" + warn.get("message", ""), "该提示来自自动结构识别，可能影响一处标题、图表或栏目的归类。", "请对照成稿检查相关位置；如识别不当，请调整原稿的标题/图表格式后重新排版。", level="review", category="structure"))

    if m.get("formulas_preserved") or (model.source_flags.get("equations") and not m.get("formulas_preserved")):
        manual.append(_manual_item("formulas.preserved", "公式与特殊符号保留原样，请人工核对", f"检测到公式对象；保留 {m.get('formulas_preserved', 0)} 个独立公式段落。模板未给出公式字体、编号与对齐规范，程序未擅自改写。", "请在 Word 中检查公式能否正常显示、编号是否连续，并遵循学院对公式的补充要求。", level="review", category="body"))
    if m.get("nested_tables"):
        manual.append(_manual_item("tables.nested", "存在嵌套表格，需人工检查", f"检测到 {m.get('nested_tables')} 处嵌套表格；外层已改为三线表，内层边框与宽度未单独重设。", "建议将嵌套表格拆为独立表格，或人工调整内层框线。", level="warning", category="tables"))
    merge_count = m.get("table_merged_cells", 0)
    if merge_count:
        manual.append(_manual_item("tables.merged", "表格含合并单元格，请目视核对", f"检测到 {merge_count} 个跨列或纵向合并单元格，已保留原合并关系并设置三条横线。", "请打开成稿确认跨行/跨列处无多余边线、文字未被裁切。", level="review", category="tables"))

    for index, check in enumerate(custom_checks, 1):
        manual.append(_manual_item(
            f"custom.check.{index}", check.get("title") or "自定义检查项", check.get("detail") or "请按自定义模板的检查项核对。",
            "请按自定义检查清单人工核对；该检查项不自动修改文档内容。", level="review", category="custom",
        ))

    flags = model.source_flags
    extras = []
    if flags.get("tracked_changes"):
        extras.append("修订标记")
    if flags.get("comments"):
        extras.append("批注")
    if flags.get("textboxes"):
        extras.append("文本框")
    if extras:
        manual.append(_manual_item("input.review_objects", "原稿含修订、批注或文本框，需核对内容取舍", "检测到：" + "、".join(extras) + "。成稿只保留识别出的论文正文，批注不在成稿中显示；文本框内的独立内容可能未进入正文。", "请确认修订已处理、批注无需输出，并对照原稿补回需保留的文本框内容。", level="warning", category="structure"))

    if not refresh_ok or resolved != len(result.toc_items):
        reason = toc_refresh.get("reason") or "部分 PAGEREF 域尚未解析出数字页码。"
        manual.append(_manual_item("toc.update", "目录页码需在 Word 中更新域", f"目录版式与书签已生成，但自动刷新未完全成功：{reason}", "在 Microsoft Word 中打开成稿，按 Ctrl+A 后再按 F9，选择“只更新页码/更新整个目录”，保存后即可。", level="warning", category="toc"))

    category_order = {c["id"]: c["index"] for c in ruleset["categories"]}
    applied.sort(key=lambda x: category_order.get(x["category"], "99"))
    manual_order = {"cover": "01", "structure": "02", "front": "03", "body": "04", "tables": "05", "figures": "06", "back": "07", "toc": "08", "checks": "09", "custom": "10"}
    manual.sort(key=lambda x: manual_order.get(x["category"], "99"))
    suggestions.sort(key=lambda x: manual_order.get(x["category"], "99"))

    auto_count = sum(1 for r in rules if r["automation"] in ("automatic", "validate"))
    report = {
        "schema_version": "1.0",
        "engine": {"name": "页律论文排版引擎", "version": "1.0.0"},
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "source": source_info,
        "output": output_info,
        "ruleset": {
            "id": ruleset["id"], "title": ruleset["title"], "version": ruleset["version"], "sha256": ruleset["source"]["sha256"],
            "total_rules": len(rules), "automatable_rules": auto_count, "applied_count": len(applied),
        },
        "rule_profile": {
            "id": profile.get("id"), "name": profile.get("name") or "内置默认", "builtin": bool(profile.get("builtin", True)),
            "overrides_count": int(profile.get("overrides_count", 0)), "custom_checks_count": len(custom_checks),
            **({"disabled_groups": list(profile.get("disabled_groups") or [])} if profile.get("disabled_groups") else {}),
        },
        "document": {
            "title": m.get("title") or "未识别题目",
            "subtitle": None,
            "title_full": m.get("title_full") or model.metadata.get("title") or "",
            "author": m.get("author") or "",
            "metadata": m.get("metadata", {}),
            "statistics": {
                "cjk_chars": stats["cjk_chars"], "latin_words": stats["latin_words"],
                "body_paragraphs": m.get("body_paragraphs", 0), "h1": m.get("h1", 0), "h2": m.get("h2", 0), "h3": m.get("h3", 0),
                "tables": m.get("tables", 0), "table_rows": m.get("table_rows", 0), "figures": m.get("figures", 0),
                "references": m.get("references", 0), "citations": m.get("citations", 0), "citation_fields": m.get("citation_fields", 0), "cross_references": m.get("cross_references", 0), "toc_entries": m.get("toc_entries", len(result.toc_items)),
                "cn_abstract_chars": m.get("cn_abstract_chars", 0), "cn_keywords": m.get("cn_keywords", 0), "en_keywords": m.get("en_keywords", 0),
            },
        },
        "applied": applied,
        "manual": manual,
        "suggestions": suggestions,
        "validation": validation,
        "toc": {"refreshed": refresh_ok, "engine": toc_refresh.get("engine"), "entries": [{k: item.get(k) for k in ("title", "level", "page", "resolved", "bookmark")} for item in result.toc_items]},
    }
    # Derive subtitle for the Chinese title; kept separate from the full display title used on the cover.
    from .analyzer import split_cn_title
    report["document"]["subtitle"] = split_cn_title(m.get("title_full", ""))[1]
    return report


def public_rules_for_ui(ruleset: dict | None = None) -> dict:
    ruleset = ruleset or load_ruleset()
    cats = ruleset["categories"]
    counts = Counter(r["category"] for r in ruleset["rules"])
    auto = Counter(r["category"] for r in ruleset["rules"] if r["automation"] in ("automatic", "validate"))
    return {
        "title": ruleset["title"], "short_title": ruleset["short_title"], "version": ruleset["version"],
        "source": {"file_name": ruleset["source"]["file_name"], "format": ruleset["source"]["format"], "sha256": ruleset["source"]["sha256"]},
        "total": len(ruleset["rules"]),
        "categories": [{"id": c["id"], "name": c["name"], "index": c["index"], "count": counts[c["id"]], "automatic": auto[c["id"]]} for c in cats],
        "rules": [{k: r.get(k) for k in ("id", "category", "title", "statement", "automation", "when")} for r in ruleset["rules"]],
    }
