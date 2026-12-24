"""Import and apply layout templates for table/form-like documents."""
from __future__ import annotations

import copy
import json
import logging
import re
import shutil
import struct
import subprocess
import threading
import uuid
import zipfile
import zlib
from datetime import datetime
from pathlib import Path

from docx import Document
from lxml import etree

log = logging.getLogger(__name__)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"w": W_NS, "a": A_NS, "c": C_NS}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

FORMAT = "yelv-layout-templates"
FORMAT_VERSION = 1
MAX_TEMPLATES = 20
MAX_NAME_LENGTH = 30
KNOWN_LABELS = ["实验目的", "人员分工", "实验设备", "实验步骤", "实验内容", "实验结论", "个人结论", "小组结论"]
COVER_LABELS = {"姓名", "学号", "系别专业", "年级班次", "指导老师", "指导教师"}
TOP_HEADING_RE = re.compile(r"^\s*(?:[一二三四五六七八九十百零〇]+[、.．]|第[一二三四五六七八九十百零〇\d]+[章节部分篇编])\s*")


class LayoutTemplateError(ValueError):
    pass


def _now() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _qn(tag: str) -> str:
    prefix, local = tag.split(":", 1)
    return "{%s}%s" % (NS[prefix], local)


def _text(element) -> str:
    return "".join(element.xpath(".//w:t/text()", namespaces=NS))


def _label(text: str) -> str:
    return re.sub(r"[\s:：]+", "", text or "")


def _paragraph_text(element) -> str:
    return _text(element).strip()


def _raw_zip_entry(zf: zipfile.ZipFile, info: zipfile.ZipInfo) -> bytes:
    if info.flag_bits & 0x1:
        raise LayoutTemplateError("模板文档包含加密条目，无法读取。")
    with open(zf.filename, "rb") as handle:
        handle.seek(info.header_offset)
        header = handle.read(30)
        if len(header) != 30:
            raise LayoutTemplateError("模板文档的 ZIP 头损坏。")
        _, _, _, method, _, _, _, _, _, name_len, extra_len = struct.unpack("<IHHHHHIIIHH", header)
        handle.seek(info.header_offset + 30 + name_len + extra_len)
        payload = handle.read(info.compress_size)
    if method == zipfile.ZIP_STORED:
        return payload
    if method == zipfile.ZIP_DEFLATED:
        return zlib.decompress(payload, -15)
    raise LayoutTemplateError("模板文档包含暂不支持的压缩方式。")


def repair_docx(source: Path, target: Path) -> int:
    """Copy a DOCX, repairing entries whose stored CRC is incorrect."""
    repaired = 0
    source = Path(source)
    target = Path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    try:
        with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.is_dir():
                    continue
                try:
                    data = zin.read(info)
                except (zipfile.BadZipFile, zlib.error, EOFError, OSError):
                    data = _raw_zip_entry(zin, info)
                    repaired += 1
                zout.writestr(info.filename, data)
    except (zipfile.BadZipFile, zlib.error, OSError) as exc:
        raise LayoutTemplateError(f"无法读取 Word 文档：{exc}") from exc
    return repaired


def _is_legacy_doc(path: Path) -> bool:
    try:
        with Path(path).open("rb") as handle:
            return handle.read(8) == OLE_SIGNATURE
    except OSError:
        return False


def _convert_legacy_doc_to_docx(source: Path, destination: Path, warnings: list[str], all_tables: bool = True) -> Path:
    source = Path(source)
    destination.mkdir(parents=True, exist_ok=True)
    target = destination / "converted.docx"
    try:
        from .doc_native import build_docx_from_model, extract_doc_model
        model = extract_doc_model(source, all_tables=all_tables)
    except Exception as exc:
        raise LayoutTemplateError(f"旧版 .doc 解析失败：{exc}") from exc
    if model is not None:
        try:
            build_docx_from_model(model, target)
        except Exception as exc:
            raise LayoutTemplateError(f"旧版 .doc 转换失败：{exc}") from exc
        warnings.append("旧版 .doc 已通过手机原生解析转换为 DOCX；复杂文本框、图片和精确行高可能无法完整保留。")
        return target
    try:
        from .toc_refresh import convert_legacy_doc_with_word, word_available
    except Exception:
        convert_legacy_doc_with_word = None
        word_available = lambda: False  # noqa: E731
    if convert_legacy_doc_with_word is not None and word_available():
        outcome = convert_legacy_doc_with_word(source, target)
        if outcome.get("ok") and target.is_file():
            warnings.append("旧版 .doc 已通过 Microsoft Word 转换为 DOCX。")
            return target
        warnings.append(outcome.get("reason") or "Microsoft Word 转换未生成文件。")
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
            raise LayoutTemplateError(f"旧版 .doc 转换失败：{exc}") from exc
        candidates = sorted(destination.glob("*.docx"))
        if completed.returncode == 0 and candidates:
            result = candidates[0]
            if result != target:
                shutil.copyfile(result, target)
            warnings.append("旧版 .doc 已通过 LibreOffice 转换为 DOCX。")
            return target
        detail = (completed.stderr or completed.stdout or "").strip()
        raise LayoutTemplateError("旧版 .doc 转换失败" + (f"：{detail[:160]}" if detail else "，请先在 Word/WPS 中另存为 .docx 后重试。"))
    raise LayoutTemplateError("旧版 .doc 需要手机原生解析器或本机 Word/LibreOffice 才能转换；请先在 WPS 中另存为 .docx 后重试。")


def _read_document_xml(path: Path):
    try:
        with zipfile.ZipFile(path) as zf:
            return etree.fromstring(zf.read("word/document.xml"))
    except (KeyError, zipfile.BadZipFile, etree.XMLSyntaxError, OSError) as exc:
        raise LayoutTemplateError(f"无法读取 Word 文档结构：{exc}") from exc


def _write_document_xml(source: Path, target: Path, root) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    try:
        with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.is_dir():
                    continue
                data = zin.read(info)
                if info.filename == "word/document.xml":
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                zout.writestr(info.filename, data)
    except (zipfile.BadZipFile, OSError) as exc:
        raise LayoutTemplateError(f"无法写出 Word 文档：{exc}") from exc


def _table_rows(table) -> list:
    return table.xpath("./w:tr", namespaces=NS)


def _row_cells(row) -> list:
    return row.xpath("./w:tc", namespaces=NS)


def _row_values(row) -> list[str]:
    return [_paragraph_text(cell).strip() for cell in _row_cells(row)]


def _is_cover_table(table) -> bool:
    labels = {_label(text) for text in _row_values_for_table(table) if _label(text)}
    return len(labels & COVER_LABELS) >= 2


def _row_values_for_table(table) -> list[str]:
    values = []
    for row in _table_rows(table):
        cells = _row_cells(row)
        if len(cells) >= 2:
            values.append(_paragraph_text(cells[0]))
    return values


def _content_cell_labels(cell) -> list[str]:
    labels = []
    for paragraph in cell.xpath("./w:p", namespaces=NS):
        text = _label(_paragraph_text(paragraph))
        if text in KNOWN_LABELS:
            labels.append(text)
    return labels


def _find_content_cell(root):
    best = None
    best_labels: list[str] = []
    for cell in root.xpath(".//w:tc", namespaces=NS):
        labels = _content_cell_labels(cell)
        if len(labels) > len(best_labels):
            best = cell
            best_labels = labels
    return best, best_labels


def _find_main_table(root):
    for table in root.xpath("./w:body/w:tbl", namespaces=NS):
        labels = {_label(text) for text in _row_values_for_table(table) if _label(text)}
        if labels & {"课程名称", "实验名称"}:
            return table
    return None


def _inspect_template(path: Path) -> dict:
    root = _read_document_xml(path)
    tables = root.xpath(".//w:tbl", namespaces=NS)
    top_tables = root.xpath("./w:body/w:tbl", namespaces=NS)
    max_rows = max((len(_table_rows(t)) for t in tables), default=0)
    merged = 0
    for table in tables:
        for attr in table.xpath(".//w:gridSpan | .//w:vMerge", namespaces=NS):
            if etree.QName(attr).localname == "vMerge" or attr.get(_qn("w:val"), "1") != "1":
                merged += 1
    content_cell, fill_labels = _find_content_cell(root)
    cover_tables = [t for t in tables if _is_cover_table(t)]
    cover_labels: list[str] = []
    for table in cover_tables:
        for row in _table_rows(table):
            cells = _row_cells(row)
            if len(cells) >= 2:
                label = _label(_paragraph_text(cells[0]))
                if label in COVER_LABELS and label not in cover_labels:
                    cover_labels.append(label)
    features = {
        "top_tables": len(top_tables),
        "all_tables": len(tables),
        "max_rows": max_rows,
        "merged_cells": merged,
        "images": len(root.xpath(".//a:blip", namespaces=NS)),
        "charts": len(root.xpath(".//c:chart", namespaces=NS)),
        "textboxes": len(root.xpath(".//w:txbxContent", namespaces=NS)),
        "paragraphs": len(root.xpath(".//w:p", namespaces=NS)),
    }
    return {
        "features": features,
        "fill_labels": fill_labels,
        "fill_cell_found": content_cell is not None and bool(fill_labels),
        "cover_labels": cover_labels,
        "has_main_table": _find_main_table(root) is not None,
    }


def _suggest_name(filename: str) -> str:
    stem = Path(filename).stem
    stem = re.sub(r"\s*[（(]\s*\d*\s*[）)]\s*$", "", stem).strip()
    return (stem or "版式模板")[:MAX_NAME_LENGTH]


def _clean_name(name: str | None, fallback: str) -> str:
    raw = (name or fallback or "版式模板").strip()
    if not raw:
        raise LayoutTemplateError("版式模板名称不能为空。")
    raw = re.sub(r"[\r\n\t]+", " ", raw).strip()
    return raw[:MAX_NAME_LENGTH]


def _unique_name(name: str, used: set[str]) -> str:
    if name not in used:
        return name
    for index in range(2, 1000):
        suffix = f" {index}"
        candidate = name[: MAX_NAME_LENGTH - len(suffix)] + suffix
        if candidate not in used:
            return candidate
    return (name[:20] + " " + uuid.uuid4().hex[:6])[:MAX_NAME_LENGTH]


def _set_paragraph_text(paragraph, text: str) -> None:
    rpr = None
    for run in paragraph.xpath("./w:r", namespaces=NS):
        node = run.find("w:rPr", NS)
        if node is not None and rpr is None:
            rpr = copy.deepcopy(node)
    for child in list(paragraph):
        if child.tag != _qn("w:pPr"):
            paragraph.remove(child)
    run = etree.SubElement(paragraph, _qn("w:r"))
    if rpr is not None:
        run.append(rpr)
    for index, line in enumerate(str(text).split("\n")):
        if index:
            etree.SubElement(run, _qn("w:br"))
        node = etree.SubElement(run, _qn("w:t"))
        node.set(XML_SPACE, "preserve")
        node.text = line


def _first_run_rpr(cell):
    if cell is None:
        return None
    for paragraph in cell.xpath(".//w:p", namespaces=NS):
        for run in paragraph.xpath("./w:r", namespaces=NS):
            rpr = run.find("w:rPr", NS)
            if rpr is not None:
                return copy.deepcopy(rpr)
    return None


def _set_cell_text(cell, text: str, style_cell=None) -> None:
    paragraphs = cell.xpath("./w:p", namespaces=NS)
    if not paragraphs:
        paragraph = etree.SubElement(cell, _qn("w:p"))
    else:
        paragraph = paragraphs[0]
        for extra in paragraphs[1:]:
            cell.remove(extra)
    rpr = None
    for run in paragraph.xpath("./w:r", namespaces=NS):
        node = run.find("w:rPr", NS)
        if node is not None:
            rpr = copy.deepcopy(node)
            break
    if rpr is None:
        rpr = _first_run_rpr(style_cell)
    for child in list(paragraph):
        if child.tag != _qn("w:pPr"):
            paragraph.remove(child)
    run = etree.SubElement(paragraph, _qn("w:r"))
    if rpr is not None:
        run.append(rpr)
    node = etree.SubElement(run, _qn("w:t"))
    node.set(XML_SPACE, "preserve")
    node.text = text


def _style_cell_for_table(table):
    for row in _table_rows(table):
        cells = _row_cells(row)
        for cell in cells[1:]:
            if _paragraph_text(cell).strip():
                return cell
    for row in _table_rows(table):
        for cell in _row_cells(row):
            if _paragraph_text(cell).strip():
                return cell
    return None


def _fill_value_cells(root, fields: dict[str, str], style_hint=None) -> None:
    for table in root.xpath(".//w:tbl", namespaces=NS):
        rows = _table_rows(table)
        style_cell = style_hint
        if style_cell is None:
            style_cell = _style_cell_for_table(table)
        for row in rows:
            cells = _row_cells(row)
            if len(cells) < 2:
                continue
            label = _label(_paragraph_text(cells[0]))
            if label in fields and fields[label]:
                target = cells[1]
                if not _paragraph_text(target).strip():
                    _set_cell_text(target, fields[label], style_cell=style_cell)


def _section_classification(title: str, labels: list[str]) -> str | None:
    normalized = _label(title)
    if "人员" in normalized and "分工" in normalized:
        return "人员分工"
    if "实验设备" in normalized:
        return "实验设备"
    if "实验目的" in normalized:
        return "实验目的"
    if "个人结论" in normalized:
        return "个人结论"
    if "小组结论" in normalized:
        return "小组结论"
    if "步骤" in normalized:
        return "实验步骤"
    if "结论" in normalized or "总结" in normalized or "反思" in normalized:
        return "实验结论"
    if "实验内容" in normalized:
        return "实验内容"
    return None


def _detect_source_fields(text: str) -> dict[str, str]:
    fields: dict[str, str] = {}
    wanted = ["姓名", "学号", "系别专业", "年级班次", "指导老师", "指导教师", "课程名称", "实验名称", "学期"]
    for label in wanted:
        match = re.search(re.escape(label) + r"\s*[:：]\s*([^\n\r]+)", text)
        if match:
            value = match.group(1).strip()
            if value:
                fields[label] = value
    return fields


def _source_sections(paragraphs: list[str]) -> tuple[list[str], list[dict]]:
    indexes = [i for i, text in enumerate(paragraphs) if text and TOP_HEADING_RE.match(text)]
    if not indexes:
        return paragraphs, []
    sections = []
    for pos, start in enumerate(indexes):
        end = indexes[pos + 1] if pos + 1 < len(indexes) else len(paragraphs)
        body = [paragraphs[i] for i in range(start + 1, end) if paragraphs[i]]
        sections.append({"title": paragraphs[start], "body": body})
    return paragraphs[: indexes[0]], sections


def _source_experiment_name(prefix: list[str], fields: dict[str, str], filename: str) -> str:
    if fields.get("实验名称"):
        return fields["实验名称"]
    for text in prefix:
        if re.match(r"^实验[一二三四五六七八九十百零〇\d]+", text):
            return text
    return (prefix[0] if prefix else Path(filename).stem)[:120]


def _source_title(prefix: list[str], filename: str) -> str:
    for text in prefix:
        if text:
            return text
    return Path(filename).stem


def _source_prefix_title_used(sections: list[dict], prefix: list[str]) -> list[str]:
    return []


def _append_content_paragraph(parent, text: str, ppr, rpr, *, bold=False, indent=False, heading=False) -> None:
    paragraph = etree.SubElement(parent, _qn("w:p"))
    if ppr is not None:
        copied = copy.deepcopy(ppr)
        if indent:
            for existing in copied.xpath("./w:ind", namespaces=NS):
                copied.remove(existing)
            ind = etree.Element(_qn("w:ind"))
            ind.set(_qn("w:firstLine"), "420")
            ind.set(_qn("w:firstLineChars"), "200")
            rpr_node = copied.find("w:rPr", NS)
            if rpr_node is not None:
                copied.insert(list(copied).index(rpr_node), ind)
            else:
                copied.append(ind)
        paragraph.append(copied)
    run = etree.SubElement(paragraph, _qn("w:r"))
    run_rpr = copy.deepcopy(rpr) if rpr is not None else None
    if run_rpr is not None:
        if bold:
            for existing in run_rpr.xpath("./w:b", namespaces=NS):
                run_rpr.remove(existing)
            etree.SubElement(run_rpr, _qn("w:b"))
        run.append(run_rpr)
    node = etree.SubElement(run, _qn("w:t"))
    node.set(XML_SPACE, "preserve")
    node.text = text


def _fill_content_cell(root, mapped: dict[str, list[tuple[str, str]]]) -> int:
    cell, labels = _find_content_cell(root)
    if cell is None or not labels:
        return 0
    original = list(cell.xpath("./w:p", namespaces=NS))
    tc_pr = cell.find("w:tcPr", NS)
    for paragraph in original:
        cell.remove(paragraph)
    written = 0
    fallback = "实验内容" if "实验内容" in labels else labels[0]
    for paragraph in original:
        original_text = _paragraph_text(paragraph)
        label = _label(original_text)
        if label not in labels:
            continue
        items = mapped.get(label) or []
        if not items:
            cell.append(copy.deepcopy(paragraph))
            continue
        ppr = paragraph.find("w:pPr", NS)
        rpr = None
        for run in paragraph.xpath("./w:r", namespaces=NS):
            node = run.find("w:rPr", NS)
            if node is not None:
                rpr = copy.deepcopy(node)
                break
        _append_content_paragraph(cell, original_text, ppr, rpr)
        for kind, text in items:
            indent = kind == "body"
            _append_content_paragraph(cell, text, ppr, rpr, bold=kind == "heading", indent=indent, heading=kind == "heading")
            written += 1
    if not cell.xpath("./w:p", namespaces=NS):
        etree.SubElement(cell, _qn("w:p"))
    return written


def _source_stats(source_path: Path, doc, paragraphs: list[str], sections: list[dict]) -> dict:
    root = None
    try:
        root = _read_document_xml(source_path)
    except LayoutTemplateError:
        pass
    image_count = len(root.xpath(".//a:blip", namespaces=NS)) if root is not None else 0
    chart_count = len(root.xpath(".//c:chart", namespaces=NS)) if root is not None else 0
    tables = len(root.xpath(".//w:tbl", namespaces=NS)) if root is not None else len(doc.tables)
    return {
        "cjk_chars": len(re.findall(r"[\u4e00-\u9fff]", "\n".join(paragraphs))),
        "body_paragraphs": sum(len(section["body"]) for section in sections) or len([p for p in paragraphs if p]),
        "h1": len(sections),
        "h2": sum(1 for p in paragraphs if re.match(r"^[（(]?[一二三四五六七八九十\d]+[）).、．]", p)),
        "h3": 0,
        "tables": tables,
        "figures": image_count,
        "charts": chart_count,
        "references": 0,
        "citations": 0,
        "toc_entries": 0,
    }


def _make_report(template: dict, source_filename: str, title: str, experiment_name: str, source_stats: dict,
                 mapped: dict[str, list[tuple[str, str]]], filled: list[str], blank: list[str], paragraph_count: int,
                 source_notes: list[str] | None = None) -> dict:
    name = template.get("name") or "版式模板"
    download_name = Path(source_filename).stem + "_版式套用.docx"
    applied = [
        {"category": "layout", "title": "套用版式模板", "detail": f"已使用版式模板“{name}”，保留模板中的表格、文本框、图片与页面设置。"},
        {"category": "layout", "title": "填充源稿内容", "detail": f"已填充 {len(filled)} 个栏目：{'、'.join(filled) if filled else '无'}；写入 {paragraph_count} 段正文。"},
    ]
    applied.extend(
        {"category": "layout", "title": f"保留空白栏目：{label}", "detail": "源稿中未找到对应内容，版式模板中的栏目标题已保留，请打开成稿补充。"}
        for label in blank
    )
    manual = [
        {"level": "review", "title": f"补充空白栏目：{label}", "detail": "源稿中没有识别到与这个栏目对应的内容，成稿保留了模板栏目标题。", "action": "打开成稿，在该栏目后补充内容；如不需要该栏目，可在 Word 中删除。"}
        for label in blank
    ]
    manual.append({"level": "info", "title": "版式模板第一版输出 DOCX", "detail": "第一版只保留版式并输出 DOCX；PDF 输出暂不支持版式模板。", "action": "请在 Word 或 WPS 中打开成稿后另存为 PDF。"})
    for note in source_notes or []:
        manual.append({"level": "info", "title": "旧版 .doc 源稿转换提示", "detail": note, "action": "请在 Word 或 WPS 中核对源稿转换后的栏目内容；如需精确对照，可先用 WPS 将源稿另存为 .docx。"})
    if source_stats.get("figures") or source_stats.get("charts"):
        manual.append({"level": "review", "title": "源稿中的图片或图表未自动迁移", "detail": f"源稿检测到 {source_stats.get('figures', 0)} 张图片、{source_stats.get('charts', 0)} 个图表；第一版只迁移文字内容。", "action": "打开成稿后，将源稿中的图片或图表插入相应栏目。"})
    features = template.get("features") or {}
    layout = {
        "template_id": template.get("id", ""),
        "template_name": name,
        "features": features,
        "fill_labels": list(mapped.keys()),
        "filled_fields": filled,
        "blank_fields": blank,
        "filled_paragraphs": paragraph_count,
        "source_sections": len([v for v in mapped.values() if v]),
    }
    return {
        "output": {"download_name": download_name},
        "applied": applied,
        "manual": manual,
        "suggestions": [],
        "document": {
            "title": title,
            "title_full": experiment_name or title,
            "author": "",
            "metadata": {},
            "statistics": source_stats,
        },
        "toc": {"entries": []},
        "ruleset": {"version": "layout-v1", "total_rules": len(applied), "automatable_rules": len(applied)},
        "rule_profile": {"name": f"版式模板：{name}", "builtin": False},
        "layout": layout,
        "generated_at": _now(),
    }


def apply_layout_template(template: dict, template_path: Path, source_path: Path, output_path: Path, source_filename: str) -> dict:
    work_source = Path(source_path)
    temp_repair = None
    temp_dir = None
    source_notes: list[str] = []
    try:
        if _is_legacy_doc(work_source):
            temp_dir = Path(output_path).parent / f".layout-source-{uuid.uuid4().hex}"
            temp_dir.mkdir(parents=True, exist_ok=True)
            work_source = _convert_legacy_doc_to_docx(work_source, temp_dir, source_notes, all_tables=True)
        else:
            try:
                Document(str(work_source))
            except Exception:
                temp_repair = Path(output_path).parent / f".layout-source-{uuid.uuid4().hex}.docx"
                repair_docx(work_source, temp_repair)
                work_source = temp_repair
                Document(str(work_source))
        doc = Document(str(work_source))
        paragraphs = [re.sub(r"\s+", " ", (p.text or "").strip()) for p in doc.paragraphs if (p.text or "").strip()]
        text_all = "\n".join(paragraphs)
        fields = _detect_source_fields(text_all)
        prefix, sections = _source_sections(paragraphs)
        experiment_name = _source_experiment_name(prefix, fields, source_filename)
        title = _source_title(prefix, source_filename)
        template_root = _read_document_xml(template_path)
        _, labels = _find_content_cell(template_root)
        if not labels:
            raise LayoutTemplateError("版式模板中没有识别到可填充的正文栏目。")
        fallback = "实验内容" if "实验内容" in labels else labels[0]
        mapped: dict[str, list[tuple[str, str]]] = {label: [] for label in labels}
        if sections:
            for section in sections:
                target = _section_classification(section["title"], labels)
                if target not in mapped:
                    target = fallback
                if target == fallback and "实验内容" not in _label(section["title"]):
                    mapped[target].append(("heading", section["title"]))
                for body_text in section["body"]:
                    mapped[target].append(("body", body_text))
        else:
            content = [p for p in paragraphs if p not in {title, experiment_name}]
            mapped[fallback] = [("body", text) for text in content]
        fill_fields = dict(fields)
        if experiment_name:
            fill_fields["实验名称"] = experiment_name
        _fill_value_cells(template_root, fill_fields)
        paragraph_count = _fill_content_cell(template_root, mapped)
        _write_document_xml(template_path, output_path, template_root)
        filled = [label for label in labels if mapped.get(label)]
        blank = [label for label in labels if not mapped.get(label)]
        source_stats = _source_stats(work_source, doc, paragraphs, sections)
        return _make_report(template, source_filename, title, experiment_name, source_stats, mapped, filled, blank, paragraph_count, source_notes)
    finally:
        if temp_repair is not None:
            temp_repair.unlink(missing_ok=True)
        if temp_dir is not None:
            shutil.rmtree(temp_dir, ignore_errors=True)


class LayoutTemplateStore:
    def __init__(self, runtime_root: Path | str):
        self.root = Path(runtime_root) / "layout_templates"
        self.root.mkdir(parents=True, exist_ok=True)
        self.index_path = self.root / "index.json"
        self._lock = threading.RLock()

    def _load(self) -> dict:
        if not self.index_path.is_file():
            return {"format": FORMAT, "version": FORMAT_VERSION, "active": None, "templates": []}
        try:
            state = json.loads(self.index_path.read_text(encoding="utf-8"))
            if not isinstance(state, dict) or not isinstance(state.get("templates"), list):
                raise ValueError("invalid layout index")
            state.setdefault("format", FORMAT)
            state.setdefault("version", FORMAT_VERSION)
            state.setdefault("active", None)
            return state
        except Exception as exc:
            log.warning("版式模板索引损坏，已忽略：%s", exc)
            return {"format": FORMAT, "version": FORMAT_VERSION, "active": None, "templates": []}

    def _save(self, state: dict) -> None:
        temp = self.index_path.with_name(f".{self.index_path.name}.{uuid.uuid4().hex}.tmp")
        try:
            temp.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            temp.replace(self.index_path)
        finally:
            temp.unlink(missing_ok=True)

    def _public(self, template: dict) -> dict:
        return {
            "id": template["id"],
            "name": template["name"],
            "source_filename": template.get("source_filename", ""),
            "created_at": template.get("created_at", ""),
            "updated_at": template.get("updated_at", ""),
            "features": template.get("features") or {},
            "fill_labels": template.get("fill_labels") or [],
            "cover_labels": template.get("cover_labels") or [],
            "warnings": template.get("warnings") or [],
        }

    def summary(self) -> dict:
        with self._lock:
            state = self._load()
            return {"active": state.get("active"), "templates": [self._public(t) for t in state["templates"]]}

    def get(self, template_id: str) -> dict | None:
        with self._lock:
            state = self._load()
            for template in state["templates"]:
                if template["id"] == template_id:
                    return self._public(template)
            return None

    def active_template(self) -> dict | None:
        with self._lock:
            state = self._load()
            active = state.get("active")
            if not active:
                return None
            for template in state["templates"]:
                if template["id"] == active:
                    return self._public(template)
            return None

    def template_path(self, template_id: str) -> Path:
        return self.root / template_id / "layout.docx"

    def import_file(self, source_path: Path, original_filename: str, name: str | None = None) -> tuple[dict, list[str]]:
        with self._lock:
            state = self._load()
            if len(state["templates"]) >= MAX_TEMPLATES:
                raise LayoutTemplateError(f"最多保存 {MAX_TEMPLATES} 个版式模板，请先删除不用的模板。")
            template_id = uuid.uuid4().hex
            folder = self.root / template_id
            folder.mkdir(parents=True, exist_ok=False)
            target = folder / "layout.docx"
            warnings: list[str] = []
            converted = None
            try:
                source_for_repair = Path(source_path)
                if _is_legacy_doc(source_for_repair):
                    converted = _convert_legacy_doc_to_docx(source_for_repair, folder, warnings, all_tables=True)
                    source_for_repair = converted
                repaired = repair_docx(source_for_repair, target)
                inspection = _inspect_template(target)
                if not inspection["fill_labels"]:
                    raise LayoutTemplateError("没有识别到可填充的实验正文栏目；第一版暂不支持这种版式。")
                if repaired:
                    warnings.append(f"导入时修复了 {repaired} 个 ZIP CRC 校验异常条目。")
                if inspection["features"].get("textboxes"):
                    warnings.append("模板包含文本框及兼容副本，填充时会同步更新。")
                if inspection["features"].get("charts"):
                    warnings.append("模板中的原生图表按原样保留，不自动修改图表数据。")
                used = {t["name"] for t in state["templates"]}
                base_name = _clean_name(name, _suggest_name(original_filename))
                template = {
                    "id": template_id,
                    "name": _unique_name(base_name, used),
                    "source_filename": Path(original_filename).name,
                    "created_at": _now(),
                    "updated_at": _now(),
                    "features": inspection["features"],
                    "fill_labels": inspection["fill_labels"],
                    "cover_labels": inspection["cover_labels"],
                    "warnings": warnings,
                }
                state["templates"].append(template)
                self._save(state)
                if converted is not None:
                    converted.unlink(missing_ok=True)
                return self._public(template), warnings
            except Exception:
                shutil.rmtree(folder, ignore_errors=True)
                raise

    def set_active(self, template_id: str | None) -> str | None:
        with self._lock:
            state = self._load()
            if template_id in (None, ""):
                state["active"] = None
            else:
                if not any(t["id"] == template_id for t in state["templates"]):
                    raise LayoutTemplateError("版式模板不存在或已被删除。")
                state["active"] = template_id
            self._save(state)
            return state["active"]

    def delete(self, template_id: str) -> None:
        with self._lock:
            state = self._load()
            before = len(state["templates"])
            state["templates"] = [t for t in state["templates"] if t["id"] != template_id]
            if len(state["templates"]) == before:
                raise LayoutTemplateError("版式模板不存在或已被删除。")
            if state.get("active") == template_id:
                state["active"] = None
            self._save(state)
            shutil.rmtree(self.root / template_id, ignore_errors=True)
