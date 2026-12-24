"""Bridge between the Android HWPF extractor and the Python template inference code."""
from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, Twips


class DocNativeError(Exception):
    pass


def extract_doc_model(path: str | Path, all_tables: bool = False) -> dict | None:
    """Return a docx-like model from the Android Java extractor.

    Returns None when the Java bridge is not present (desktop/test runs), so
    the caller can fall back to the existing Word/LibreOffice conversion.
    """
    try:
        from com.yelv.thesisformatter.docimport import DocFormatExtractor
    except Exception:
        return None
    try:
        if all_tables and hasattr(DocFormatExtractor, "extractAll"):
            payload = DocFormatExtractor.extractAll(str(path))
        else:
            payload = DocFormatExtractor.extract(str(path))
        return json.loads(str(payload))
    except Exception as exc:
        raise DocNativeError(f"旧版 .doc 解析失败：{exc}") from exc


def _set_twips(target, attribute: str, value):
    if value is None or isinstance(value, bool):
        return
    try:
        number = float(value)
    except (TypeError, ValueError):
        return
    if number <= 0:
        return
    setattr(target, attribute, Twips(int(round(number))))


def _heading_style(document, name: str):
    match = re.match(r"^(?:heading|标题)\s*([1-6])$", (name or "").strip(), re.I)
    if not match:
        return None
    level = int(match.group(1))
    if level > 3:
        return None
    try:
        return document.styles[f"Heading {level}"]
    except Exception:
        return None


def _fill_paragraph(paragraph, data: dict) -> None:
    style = _heading_style(paragraph.part.document, str(data.get("style") or ""))
    if style is not None:
        paragraph.style = style
    fmt = paragraph.paragraph_format
    alignment = data.get("alignment")
    alignment_map = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    if alignment in alignment_map:
        fmt.alignment = alignment_map[alignment]
    for field_name, key in (
        ("space_before", "spaceBeforeTwips"),
        ("space_after", "spaceAfterTwips"),
        ("first_line_indent", "firstLineIndentTwips"),
        ("left_indent", "leftIndentTwips"),
    ):
        value = data.get(key)
        if value is not None:
            setattr(fmt, field_name, Twips(int(round(float(value)))))
    spacing = data.get("lineSpacing")
    if isinstance(spacing, dict):
        mode = spacing.get("mode")
        try:
            value = float(spacing.get("value"))
        except (TypeError, ValueError):
            value = None
        if value and mode == "multiple":
            fmt.line_spacing = value
        elif value and mode == "exact":
            fmt.line_spacing = Pt(value)

    runs = data.get("runs") or []
    if not runs:
        runs = [{"text": data.get("text") or ""}]
    for run_data in runs:
        text = str(run_data.get("text") or "")
        if not text:
            continue
        run = paragraph.add_run(text)
        ascii_font = run_data.get("font") or run_data.get("eastAsiaFont")
        east_asia = run_data.get("eastAsiaFont")
        if ascii_font:
            run.font.name = str(ascii_font)
        if east_asia:
            run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), str(east_asia))
        size = run_data.get("sizePt")
        if size is not None:
            try:
                run.font.size = Pt(float(size))
            except (TypeError, ValueError):
                pass
        if "bold" in run_data:
            run.font.bold = bool(run_data.get("bold"))


def _add_table(document, data: dict) -> None:
    rows = data.get("rows") or []
    if not rows:
        return
    cells_per_row = [len(row.get("cells") or []) for row in rows]
    columns = max(cells_per_row) if cells_per_row else 0
    if columns <= 0:
        return
    table = document.add_table(rows=len(rows), cols=columns)
    for row_index, row in enumerate(rows):
        cells = row.get("cells") or []
        height = row.get("height")
        if height:
            try:
                table.rows[row_index].height = Twips(int(round(float(height))))
            except (TypeError, ValueError):
                pass
        for cell_index, cell_data in enumerate(cells):
            cell = table.cell(row_index, cell_index)
            width = cell_data.get("width")
            if width:
                try:
                    cell.width = Twips(int(round(float(width))))
                except (TypeError, ValueError):
                    pass
            paragraphs = cell_data.get("paragraphs") or []
            for paragraph_index, paragraph_data in enumerate(paragraphs):
                paragraph = cell.paragraphs[0] if paragraph_index == 0 else cell.add_paragraph()
                _fill_paragraph(paragraph, paragraph_data)
    merges = []
    for row_index, row in enumerate(rows):
        cells = row.get("cells") or []
        start = None
        for cell_index, cell_data in enumerate(cells):
            if cell_data.get("hMerge") == "restart":
                start = cell_index
            elif cell_data.get("hMerge") == "continue" and start is not None:
                merges.append((row_index, start, row_index, cell_index))
            else:
                start = None
    for column_index in range(columns):
        start_row = None
        for row_index, row in enumerate(rows):
            cells = row.get("cells") or []
            if column_index >= len(cells):
                start_row = None
                continue
            cell_data = cells[column_index]
            if cell_data.get("vMerge") == "restart":
                start_row = row_index
            elif cell_data.get("vMerge") == "continue" and start_row is not None:
                merges.append((start_row, column_index, row_index, column_index))
            else:
                start_row = None
    for row1, col1, row2, col2 in merges:
        try:
            table.cell(row1, col1).merge(table.cell(row2, col2))
        except Exception:
            pass


def build_docx_from_model(model: dict, output_path: str | Path) -> None:
    document = Document()
    section = document.sections[0]
    page = model.get("page") or {}
    _set_twips(section, "page_width", page.get("pageWidthTwips"))
    _set_twips(section, "page_height", page.get("pageHeightTwips"))
    _set_twips(section, "top_margin", page.get("marginTopTwips"))
    _set_twips(section, "bottom_margin", page.get("marginBottomTwips"))
    _set_twips(section, "left_margin", page.get("marginLeftTwips"))
    _set_twips(section, "right_margin", page.get("marginRightTwips"))
    _set_twips(section, "header_distance", page.get("headerTwips"))
    _set_twips(section, "footer_distance", page.get("footerTwips"))
    for block in model.get("blocks") or []:
        kind = block.get("type")
        if kind == "table":
            _add_table(document, block)
        elif kind == "paragraph":
            paragraph = document.add_paragraph()
            _fill_paragraph(paragraph, block)
    document.save(str(output_path))
