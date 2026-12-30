#!/usr/bin/env python3
"""Repeatable checks for the v2.0.0 audit fixes (no browser required)."""
from __future__ import annotations

import io
import json
import os
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "app" / "src" / "main" / "assets" / "app"
os.environ.setdefault("YELV_RESOURCE_ROOT", str(ASSETS))
os.environ.setdefault("THESIS_RUNTIME", tempfile.mkdtemp(prefix="yelv-audit-regressions-"))
sys.path.insert(0, str(ROOT / "app" / "src" / "main" / "python"))

from app import app, custom_store  # noqa: E402
from engine.custom_templates import CJK_FONT_OPTIONS, TemplateValidationError, build_schema, validate_overrides  # noqa: E402
from engine.rules import load_ruleset  # noqa: E402
from engine.template_infer import TemplateInferenceError, infer_template  # noqa: E402
from engine.doc_native import build_docx_from_model  # noqa: E402
from engine.service import format_document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402


def check(name: str, fn):
    fn()
    print(f"PASS  {name}")


def expect_reject(overrides: dict, message: str):
    try:
        validate_overrides(overrides, load_ruleset())
    except TemplateValidationError as exc:
        assert message in str(exc), f"expected {message!r}, got {exc}"
    else:
        raise AssertionError(f"expected rejection: {overrides}")


def import_payload(client, payload: dict):
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    return client.post(
        "/api/custom/import",
        data={"file": (io.BytesIO(body), "rules.json")},
        content_type="multipart/form-data",
    )


def test_static_pages():
    index = (ASSETS / "web" / "index.html").read_text(encoding="utf-8")
    rules_page = (ASSETS / "web" / "rules.html").read_text(encoding="utf-8")
    app_js = (ASSETS / "web" / "static" / "app.js").read_text(encoding="utf-8")
    rules_js = (ASSETS / "web" / "static" / "rules.js").read_text(encoding="utf-8")
    css = (ASSETS / "web" / "static" / "app.css").read_text(encoding="utf-8")
    assert 'id="standards"' not in index and "#standards" not in index
    assert 'id="sample"' not in index and "#sample" not in index
    assert "trust-strip" not in index and "先读懂，再动手" not in index
    assert 'id="customEditorToggle"' in index and 'id="customEditorBody"' in index and "is-collapsed" in index
    assert "window.confirm" not in app_js
    assert "window.yelvHandleBack" in app_js
    assert "renderCustomEditorBody" in app_js and "editorRenderedTemplateId" in app_js
    assert "window.yelvDownloadFinished" in app_js and "正在导出" in app_js
    assert 'id="pdfDownloadLink"' not in index and 'id="pdfProgress"' not in index
    assert "beginPdfExport" not in app_js and "pdfBusy" not in app_js
    assert 'id="coverUploadBtn"' in index and "/api/cover/upload" in app_js and "/api/cover/summary" in app_js
    assert '"/api/rules/summary"' in app_js and '"/api/custom/summary"' in app_js
    assert "ensureFullCustomMeta" in app_js
    assert 'id="layoutTemplateList"' in index and 'id="layoutImportBtn"' in index and 'id="layoutDeleteBtn"' in index
    assert '"/api/layout/summary"' in app_js and '"/api/layout/import"' in app_js and "layoutIsActive" in app_js
    assert "layout-template-section" in css
    assert 'accept=".doc,.docx' in index and "docx?$/i.test(file.name)" in app_js
    app_py = (ROOT / "app" / "src" / "main" / "python" / "app.py").read_text(encoding="utf-8")
    assert 'Path(original_name).suffix.lower() not in (".docx", ".doc")' in app_py
    assert "/api/pdf/" not in app_py and "_PDF_RENDER_LOCK" not in app_py and "YELV_PDF_DOWNLOAD" not in app_py
    assert "pdf" not in app_py.lower()
    assert "formatPdf" not in index and "pdfNote" not in index and "format-option" not in index
    assert "pdf" not in app_js.lower() and "format-picker" not in css
    toc_refresh = (ROOT / "app" / "src" / "main" / "python" / "engine" / "toc_refresh.py").read_text(encoding="utf-8")
    desktop_config = (ROOT / "app" / "src" / "main" / "python" / "engine" / "desktop_config.py").read_text(encoding="utf-8")
    assert "export_pdf" not in toc_refresh and "pdf" not in toc_refresh.lower()
    assert "pdf" not in desktop_config.lower()
    assert "/api/cover/summary" in app_py and "/api/cover/upload" in app_py and "/api/cover/reset" in app_py
    assert not (ROOT / "app" / "src" / "main" / "python" / "engine" / "pdf_render.py").exists()
    assert not (ASSETS / "samples" / "示例论文_成稿预览.pdf").exists()
    gradle = (ROOT / "app" / "build.gradle").read_text(encoding="utf-8")
    assert "fpdf2" not in gradle and "fonttools" not in gradle and "Pillow" not in gradle
    select_source = app_js[app_js.index("function selectCustomOption"):app_js.index("function renderCustomTemplateList")]
    assert select_source.index("closeCustomSelect(holder)") < select_source.index("hidden.value = value")
    assert ".custom-field-picker .rule-picker-option.is-selected::after" in css
    assert "openActionConfirm" in app_js and "syncCustomEditorCollapsed" in app_js
    assert ".custom-btn.confirm-primary" in css and ".custom-editor-toggle" in css
    assert "#standards" not in rules_page and "#sample" not in rules_page
    assert 'class="footer-rules-entry"' not in index and "查看全部内置规则" not in index
    assert 'class="footer-copyright"' in index and "Xiaochen（晓尘）" in index and 'href="/license"' in index
    assert (ASSETS / "LICENSE").is_file() and "Copyright (c) 2026 Xiaochen (晓尘)" in (ASSETS / "LICENSE").read_text(encoding="utf-8")
    license_page = (ASSETS / "web" / "license.html").read_text(encoding="utf-8")
    transitions_css = (ASSETS / "web" / "static" / "page-transitions.css").read_text(encoding="utf-8")
    transitions_js = (ASSETS / "web" / "static" / "page-transitions.js").read_text(encoding="utf-8")
    rules_css = (ASSETS / "web" / "static" / "rules.css").read_text(encoding="utf-8")
    for page in (index, rules_page, license_page):
        assert "page-transitions.css" in page and "page-transitions.js" in page
    assert "data-page-back" in rules_page and "data-page-back" in license_page
    assert "pt-enter-forward" in transitions_css and "pt-leaving-back" in transitions_css
    assert "prefers-reduced-motion" in transitions_css and "prefers-reduced-motion" in transitions_js
    assert "pt-section-settle" in transitions_js and "data-page-back" in transitions_js
    assert "rb-license" in rules_css
    interaction_css = (ASSETS / "web" / "static" / "interaction-feedback.css").read_text(encoding="utf-8")
    for page in (index, rules_page, license_page):
        assert "interaction-feedback.css" in page
    assert "-webkit-tap-highlight-color: transparent" in interaction_css
    assert "backdrop-filter" not in css and "backdrop-filter" not in rules_css
    assert "transition: all" not in css
    assert ":focus:not(:focus-visible)" in interaction_css
    assert "opacity: .78" in interaction_css and "prefers-reduced-motion" in interaction_css
    license_response = app.test_client().get("/license")
    assert license_response.status_code == 200 and "text/html" in license_response.content_type
    assert b"MIT License" in license_response.data and "晓尘".encode("utf-8") in license_response.data and b'id="licenseText"' in license_response.data
    assert "id=\"activeRuleSelect\"" not in index
    assert ".custom-layout { grid-template-columns: minmax(0, 1fr); }" in css
    assert "white-space: normal; overflow-wrap: anywhere;" in css
    assert "rememberResultForNavigation" in app_js and "/api/result/" in app_js
    assert "sessionStorage" not in app_js
    assert "rbCategories" in rules_page and "rbCategories" in rules_js
    java = (ROOT / "app" / "src" / "main" / "java" / "com" / "yelv" / "thesisformatter" / "docimport" / "DocFormatExtractor.java").read_text(encoding="utf-8")
    assert "HWPFDocument" in java and "getFtcFE" in java and "displayText" in java
    gradle = (ROOT / "app" / "build.gradle").read_text(encoding="utf-8")
    assert "org.apache.poi:poi:3.17" in gradle and "org.apache.poi:poi-scratchpad:3.17" in gradle


def test_validation_messages():
    expect_reject({"body.text_font": {"size_pt": 72}, "body.alignment": {"line_pt": 8}}, "正文字号 72pt 大于固定行距 8pt")
    expect_reject({"body.h1": {"size_pt": 48, "line_pt": 8}}, "一级标题字号 48pt 大于固定行距 8pt")
    expect_reject({"body.h2": {"size_pt": 30, "line_pt": 20}}, "二级标题字号 30pt 大于固定行距 20pt")
    expect_reject({"body.h3": {"size_pt": 30, "line_pt": 20}}, "三级标题字号 30pt 大于固定行距 20pt")
    expect_reject({"toc.title": {"size_pt": 36, "line_pt": 10}}, "目录标题字号 36pt 大于目录标题行距 10pt")
    expect_reject({"toc.entries_font": {"size_pt": 20, "line_pt": 10}}, "目录条目字号 20pt 大于目录条目行距 10pt")
    expect_reject({"back.refs_entries": {"size_pt": 20, "line_pt": 8}}, "参考文献条目字号 20pt 大于固定行距 8pt")
    expect_reject({"cover.brand": {"heading_size_pt": 80}}, "封面主标题字号 80pt 大于固定行高 66pt")
    expect_reject({"cover.brand": {"issuer_size_pt": 48}}, "封面落款字号 48pt 大于固定行高 32pt")
    expect_reject({"cover.fields_style": {"size_pt": 36}}, "封面信息栏字号 36pt 大于固定行高 28pt")
    expect_reject({"back.refs_heading": {"size_pt": 24}}, "参考文献标题字号 24pt 大于固定行高 20pt")
    # Valid boundary pairs remain accepted.
    validate_overrides({
        "body.text_font": {"size_pt": 20}, "body.alignment": {"line_pt": 20},
        "cover.brand": {"heading_size_pt": 66, "issuer_size_pt": 32},
        "cover.fields_style": {"size_pt": 28}, "back.refs_heading": {"size_pt": 20},
    }, load_ruleset())


def test_import_validation():
    client = app.test_client()
    base = {
        "format": "yelv-custom-rules", "format_version": 1, "name": "导入校验模板",
        "base_ruleset_version": "2026.12", "overrides": {}, "custom_checks": [],
    }
    for label, change, expected in [
        ("bool version", {"format_version": True}, "整数版本 1"),
        ("float version", {"format_version": 1.0}, "整数版本 1"),
        ("newline name", {"name": "hi\nnext"}, "控制字符"),
        ("control custom check", {"custom_checks": [{"title": "a\tb", "detail": ""}]}, "控制字符"),
        ("control text override", {"overrides": {"toc.title": {"text": "目\n录"}}}, "控制字符"),
    ]:
        payload = dict(base)
        payload.update(change)
        response = import_payload(client, payload)
        assert response.status_code == 400, (label, response.status_code)
        message = response.get_json()["error"]["message"]
        assert expected in message, (label, message)
    payload = dict(base)
    payload.pop("format_version")
    assert "format_version" in import_payload(client, payload).get_json()["error"]["message"]
    ok = import_payload(client, base)
    assert ok.status_code == 200, ok.get_data(as_text=True)


def test_route_body_validation():
    client = app.test_client()
    for path in ["/api/custom/templates", "/api/custom/active", "/api/custom/templates/missing/duplicate"]:
        response = client.post(path, json=[1])
        assert response.status_code == 400, (path, response.status_code)
        assert "请求体必须是 JSON 对象" in response.get_json()["error"]["message"]
    for path in ["/api/custom/templates", "/api/custom/active"]:
        response = client.post(path, data='"x"', content_type='application/json')
        assert response.status_code == 400, (path, response.status_code)


def test_crud_active_flow():
    client = app.test_client()
    template = client.post("/api/custom/templates", json={"name": "CRUD模板"}).get_json()["template"]
    tid = template["id"]
    response = client.put(f"/api/custom/templates/{tid}", json={
        "name": "CRUD改名", "overrides": {"body.text_font": {"size_pt": 12.5}},
        "custom_checks": [{"title": "人工检查", "detail": ""}],
    })
    assert response.status_code == 200 and response.get_json()["template"]["name"] == "CRUD改名"
    duplicate = client.post(f"/api/custom/templates/{tid}/duplicate", json={}).get_json()["template"]
    assert duplicate["name"] == "CRUD改名 副本" and duplicate["overrides_count"] == 1
    assert client.post("/api/custom/active", json={"id": tid}).get_json()["active"] == tid
    assert client.post(f"/api/custom/templates/{tid}/reset", json={}).get_json()["template"]["overrides_count"] == 0
    summary = client.get("/api/custom/summary").get_json()
    assert summary["ok"] and "schema" not in summary
    summary_template = next(item for item in summary["templates"] if item["id"] == tid)
    assert summary_template["name"] == "CRUD改名" and summary_template["overrides_count"] == 0
    assert client.delete(f"/api/custom/templates/{tid}").status_code == 200
    assert client.get("/api/custom/meta").get_json()["active"] is None


def test_font_options():
    values = [item["value"] for item in CJK_FONT_OPTIONS]
    for font in ["宋体", "黑体", "楷体", "仿宋", "微软雅黑", "等线", "楷体_GB2312", "仿宋_GB2312", "方正小标宋简体", "方正楷体", "方正仿宋", "思源宋体", "思源黑体", "隶书", "幼圆", "华文行楷", "华文楷体", "华文仿宋", "华文中宋"]:
        assert font in values, font
    schema = build_schema(load_ruleset())
    for group in schema["groups"]:
        for field in group["fields"]:
            if field["type"] == "select":
                allowed = [option["value"] for option in field.get("options", [])]
                assert str(field.get("default")) in allowed, (field["rule"], field["key"], field.get("default"))
    issuer = next(
        field for group in schema["groups"] for field in group["fields"]
        if field["rule"] == "cover.brand" and field["key"] == "issuer_font"
    )
    assert issuer["default"] == "隶书"
    assert "隶书" in [option["value"] for option in issuer["options"]]
    latin = next(field for field in build_schema(load_ruleset())["groups"][1]["fields"] if field["key"] == "latin_font")
    latin_values = [option["value"] for option in latin["options"]]
    for font in ["Arial", "Times New Roman", "Calibri", "Cambria", "Verdana", "Tahoma", "Garamond"]:
        assert font in latin_values, font
    validate_overrides({"cover.brand": {"issuer_font": "隶书"}, "body.text_font": {"cjk_font": "幼圆"}}, load_ruleset())
    validate_overrides({"page.paper": {"width_cm": 29.7, "height_cm": 21.0}}, load_ruleset())
    try:
        validate_overrides({"page.paper": {"width_cm": 10.0}, "page.margins": {"left_cm": 5.0, "right_cm": 5.0}}, load_ruleset())
    except TemplateValidationError as exc:
        assert "左右页边距之和必须小于页面宽度" in str(exc)
    else:
        raise AssertionError("page width/margin conflict was accepted")


def test_template_inference():
    sample_dir = ASSETS / "samples"
    formatted = infer_template(sample_dir / "示例论文_一键排版成稿.docx", "示例论文_一键排版成稿.docx", load_ruleset())
    assert formatted["source"]["format"] == "docx"
    groups = {group["id"]: group for group in formatted["groups"]}
    assert groups["body"]["recognized"] == groups["body"]["total"]
    assert groups["toc"]["recognized"] == groups["toc"]["total"]
    assert groups["cover"]["recognized"] == groups["cover"]["total"]
    assert groups["refs"]["recognized"] == groups["refs"]["total"]
    assert groups["checks"]["status"] == "default"
    assert "custom_checks" in groups
    # A real .doc is converted first; only run when Word or LibreOffice is available on the host.
    try:
        legacy = infer_template(sample_dir / "示例论文_旧版原稿.doc", "示例论文_旧版原稿.doc", load_ruleset())
    except TemplateInferenceError as exc:
        print(f"SKIP  .doc inference: {exc}")
    else:
        assert legacy["source"]["format"] == "doc" and legacy["source"]["converted_from_doc"] is True
        assert any(group["id"] == "body" and group["recognized"] > 0 for group in legacy["groups"])
        legacy_page = legacy["overrides"].get("page.paper", {})
        assert legacy_page.get("width_cm") == 21.59 and legacy_page.get("height_cm") == 27.94, legacy_page
    # No external conversion is needed for the DOCX endpoint itself.
    client = app.test_client()
    with (sample_dir / "示例论文_一键排版成稿.docx").open("rb") as handle:
        response = client.post("/api/custom/infer", data={"file": (io.BytesIO(handle.read()), "示例论文_一键排版成稿.docx")}, content_type="multipart/form-data")
    assert response.status_code == 200 and response.get_json()["ok"]
    bad = client.post("/api/custom/infer", data={"file": (io.BytesIO(b"x"), "x.txt")}, content_type="multipart/form-data")
    assert bad.status_code == 415


def test_native_doc_adapter():
    from docx import Document
    with tempfile.TemporaryDirectory(prefix="yelv-native-adapter-") as tmp:
        out = Path(tmp) / "native.docx"
        model = {
            "page": {
                "pageWidthTwips": 11906, "pageHeightTwips": 16838,
                "marginTopTwips": 1440, "marginBottomTwips": 1440,
                "marginLeftTwips": 1797, "marginRightTwips": 1797,
                "headerTwips": 850, "footerTwips": 992,
            },
            "blocks": [
                {"type": "paragraph", "text": "本科生毕业论文", "style": "Normal", "alignment": "center",
                 "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 0, "leftIndentTwips": 0,
                 "lineSpacing": {"mode": "exact", "value": 66},
                 "runs": [{"text": "本科生毕业论文", "font": "黑体", "eastAsiaFont": "黑体", "sizePt": 51, "bold": True}]},
                {"type": "paragraph", "text": "吉首大学教务处制", "style": "Normal", "alignment": "center",
                 "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 0, "leftIndentTwips": 0,
                 "lineSpacing": {"mode": "exact", "value": 32},
                 "runs": [{"text": "吉首大学教务处制", "font": "隶书", "eastAsiaFont": "隶书", "sizePt": 21, "bold": True}]},
                {"type": "table", "rows": [
                    {"cells": [
                        {"paragraphs": [{"type": "paragraph", "text": "题目：", "style": "Normal", "alignment": "both",
                                         "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 0, "leftIndentTwips": 0,
                                         "lineSpacing": {"mode": "exact", "value": 28},
                                         "runs": [{"text": "题目：", "font": "宋体", "eastAsiaFont": "宋体", "sizePt": 18, "bold": True}]}]},
                        {"paragraphs": [{"type": "paragraph", "text": "测试题目", "style": "Normal", "alignment": "both",
                                         "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 0, "leftIndentTwips": 0,
                                         "lineSpacing": {"mode": "exact", "value": 28},
                                         "runs": [{"text": "测试题目", "font": "宋体", "eastAsiaFont": "宋体", "sizePt": 18, "bold": False}]}]},
                    ]}
                ]},
                {"type": "paragraph", "text": "目　　录", "style": "Normal", "alignment": "center",
                 "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 0, "leftIndentTwips": 0,
                 "lineSpacing": {"mode": "exact", "value": 35},
                 "runs": [{"text": "目　　录", "font": "黑体", "eastAsiaFont": "黑体", "sizePt": 16, "bold": False}]},
                {"type": "paragraph", "text": "一、绪论	1", "style": "Normal", "alignment": "left",
                 "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 0, "leftIndentTwips": 0,
                 "lineSpacing": {"mode": "exact", "value": 30},
                 "runs": [{"text": "一、绪论	1", "font": "宋体", "eastAsiaFont": "宋体", "sizePt": 12, "bold": False}]},
                {"type": "paragraph", "text": "（一）研究背景\t1", "style": "Normal", "alignment": "left",
                 "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 0, "leftIndentTwips": 420,
                 "lineSpacing": {"mode": "exact", "value": 30},
                 "runs": [{"text": "（一）研究背景\t1", "font": "宋体", "eastAsiaFont": "宋体", "sizePt": 12, "bold": False}]},
                {"type": "paragraph", "text": "一、绪论", "style": "Heading 1", "alignment": "left",
                 "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 600, "leftIndentTwips": 0,
                 "lineSpacing": {"mode": "exact", "value": 20},
                 "runs": [{"text": "一、绪论", "font": "Times New Roman", "eastAsiaFont": "黑体", "sizePt": 15, "bold": False}]},
                {"type": "paragraph", "text": "这是用来测试原生模板适配层的正文段落，内容长度足以参与正文样式识别。", "style": "Normal", "alignment": "both",
                 "spaceBeforeTwips": 0, "spaceAfterTwips": 0, "firstLineIndentTwips": 480, "leftIndentTwips": 0,
                 "lineSpacing": {"mode": "exact", "value": 20},
                 "runs": [{"text": "这是用来测试原生模板适配层的正文段落，内容长度足以参与正文样式识别。", "font": "Times New Roman", "eastAsiaFont": "宋体", "sizePt": 12, "bold": False}]},
            ],
        }
        build_docx_from_model(model, out)
        document = Document(str(out))
        assert len(document.paragraphs) >= 6 and len(document.tables) == 1
        assert document.tables[0].cell(0, 0).text.strip() == "题目："
        assert document.paragraphs[0].runs[0].font.size.pt == 51
        assert document.paragraphs[0].runs[0]._element.rPr.rFonts.get(qn("w:eastAsia")) == "黑体"
        assert abs(document.sections[0].top_margin.cm - 2.54) < 0.02
        result = infer_template(out, "native.docx", load_ruleset())
        groups = {group["id"]: group for group in result["groups"]}
        assert groups["cover"]["recognized"] == groups["cover"]["total"], groups["cover"]
        assert groups["toc"]["recognized"] == groups["toc"]["total"], groups["toc"]
        assert groups["body"]["recognized"] > 0


def test_cover_layout():
    from docx import Document
    from docx.oxml.ns import qn
    with tempfile.TemporaryDirectory(prefix="yelv-cover-") as tmp:
        out = Path(tmp) / "cover.docx"
        format_document(ASSETS / "samples" / "示例论文_未排版原稿.docx", out, "示例论文_未排版原稿.docx", refresh_toc=False)
        document = Document(str(out))
        first_section = document.sections[0]._sectPr
        assert not first_section.xpath("./w:headerReference"), "封面不应带顶部页眉横线"
        assert (ASSETS / "cover" / "cover_template.docx").is_file()
        assert any(p._p.xpath(".//w:pict") for p in document.paragraphs[:2]), "封面应带封面模板的校徽与校名题字"
        cover = next(t for t in document.tables if len(t.columns) == 4 and t.rows[0].cells[0].text.strip().startswith("题"))
        widths = [int(g.get(qn("w:w"))) for g in cover._tbl.tblGrid.gridCol_lst]
        assert widths == [2103, 2606, 1393, 2420], widths
        assert cover.rows[0].cells[0].paragraphs[0]._p.xpath("./w:pPr/w:jc/@w:val") == ["distribute"]
        assert cover.rows[6].cells[2].paragraphs[0]._p.xpath("./w:pPr/w:jc/@w:val") == ["center"]
        assert cover.rows[6].cells[2].paragraphs[0]._p.xpath("./w:pPr/w:ind/@w:left") == ["-105"]
        heading = next(p for p in document.paragraphs if p.text.strip() == "本科生毕业论文")
        assert heading._p.xpath("./w:pPr/w:ind/@w:firstLineChars") == ["0"], "封面段落不应继承正文 Normal 的首行缩进"
        assert any(p.text.strip() == "吉首大学教务处制" for p in document.paragraphs)
        image_parts = [rel for rel in document.part.rels.values() if rel.reltype.endswith("/image")]
        assert len(image_parts) >= 5, "校名题字、校徽与组合图片应来自封面模板"
        compat = document.settings.element.xpath("./w:compat/w:compatSetting[@w:name='compatibilityMode']/@w:val")
        assert compat == ["11"], "成稿应沿用封面模板的 Word 2003 兼容模式"


def test_subtitle_appendix_and_blank_line():
    from docx import Document
    from docx.oxml.ns import qn
    from engine.analyzer import analyze_document
    with tempfile.TemporaryDirectory(prefix="yelv-fix-") as tmp:
        tmp_path = Path(tmp)
        src = tmp_path / "原稿.docx"
        doc = Document()
        for text in (
            "管理心理学期末课程论文",
            "教师工作动机的潜在剖面及其激励启示",
            "——基于自我决定理论的实证研究",
            "摘要：本文基于自我决定理论研究教师工作动机的潜在剖面，并分析其影响因素与结果差异。",
            "关键词：教师工作动机；自我决定理论；潜在剖面分析",
            "一、问题提出",
            "教师是教育活动的直接承担者，其工作状态会影响课堂教学质量。",
            "参考文献",
            "[1] 苏东水. 管理心理学[M]. 上海: 复旦大学出版社, 2013.",
            "[2] 张剑, 张建兵. 促进工作动机的有效路径[J]. 心理科学进展, 2010, 18(5): 752-759.",
            "附录　教师行业工作动机与激励状况调查问卷（节选）",
            "一、工作动机量表",
            "内在激励：A1 我从事教师工作，主要是因为真心喜欢和学生相处。",
        ):
            doc.add_paragraph(text)
        doc.save(src)

        model = analyze_document(Document(str(src)))
        assert model.metadata["title"] == "教师工作动机的潜在剖面及其激励启示——基于自我决定理论的实证研究"
        types = [block["type"] for block in model.body]
        assert types.count("appendix_heading") == 1
        appendix_at = types.index("appendix_heading")
        assert all(block["type"] == "body" for block in model.body[appendix_at + 1:])
        assert sum(1 for block in model.body if block["type"] == "ref") == 2
        assert not any(block["type"] == "ref" and "工作动机量表" in block.get("text", "") for block in model.body)

        out = tmp_path / "成稿.docx"
        format_document(src, out, src.name, refresh_toc=False)
        result = Document(str(out))
        paragraphs = [p for p in result.paragraphs if "\t" not in p.text]
        texts = [p.text.strip() for p in paragraphs]
        assert "——基于自我决定理论的实证研究" in texts
        sub_index = texts.index("——基于自我决定理论的实证研究")
        assert paragraphs[sub_index].runs[0].font.size.pt == 15.0
        kw_index = next(i for i, t in enumerate(texts) if t.startswith("关键词："))
        assert texts[kw_index + 1] == "", "摘要区与正文之间应留一个空行"
        assert texts[kw_index + 2] == "一、问题提出"
        appendix_index = next(i for i, t in enumerate(texts) if t.startswith("附录"))
        assert not any(t.startswith("[3]") for t in texts), "附录不应被编号为参考文献"
        assert texts[appendix_index + 1] == "一、工作动机量表"
        assert paragraphs[appendix_index].runs[0]._element.rPr.rFonts.get(qn("w:eastAsia")) == "黑体"
        cover = next(t for t in result.tables if len(t.columns) == 4 and t.rows[0].cells[0].text.strip().startswith("题"))
        assert cover.rows[0].cells[1].text.strip() == "", "内置封面题目栏按要求留空，避免长题目换行撑开版面"
        assert cover.rows[1].cells[1].text.strip() == ""
        assert "教师工作动机的潜在剖面及其激励启示" in texts, "题目仍应显示在正文首页"


def test_page_size_formatting():
    client = app.test_client()
    template = client.post("/api/custom/templates", json={"name": "页面尺寸测试"}).get_json()["template"]
    tid = template["id"]
    response = client.put(f"/api/custom/templates/{tid}", json={
        "name": template["name"],
        "overrides": {
            "page.paper": {"width_cm": 29.7, "height_cm": 21.0},
            "page.margins": {"top_cm": 2.0, "bottom_cm": 2.0, "left_cm": 2.54, "right_cm": 2.54},
            "page.header_footer_distance": {"header_cm": 1.0, "footer_cm": 1.0},
        },
        "disabled_groups": [],
    })
    assert response.status_code == 200, response.get_data(as_text=True)
    with tempfile.TemporaryDirectory(prefix="yelv-page-size-") as tmp:
        out = Path(tmp) / "landscape.docx"
        format_document(ASSETS / "samples" / "示例论文_未排版原稿.docx", out, "示例论文_未排版原稿.docx", refresh_toc=False, ruleset=custom_store().merged_ruleset(tid))
        from docx import Document
        from docx.oxml.ns import qn
        document = Document(str(out))
        section = document.sections[0]
        assert abs(section.page_width.cm - 29.7) < 0.02 and abs(section.page_height.cm - 21.0) < 0.02
        orientation = section._sectPr.find(qn("w:pgSz")).get(qn("w:orient"))
        assert orientation == "landscape", orientation


def test_sample_privacy():
    report = json.loads((ASSETS / "samples" / "示例论文_排版报告.json").read_text(encoding="utf-8"))
    assert report["document"]["author"] == "示例学生"
    assert report["document"]["metadata"].get("student_id") == "0000000000"
    assert report["document"]["metadata"].get("advisor") == "示例教师"
    for path in (ASSETS / "samples").glob("*.docx"):
        import zipfile
        with zipfile.ZipFile(path) as archive:
            xml = archive.read("word/document.xml").decode("utf-8", "ignore")
        assert any(token in xml for token in ("示例学生", "示例教师", "0000000000")), path.name
        if "学号" in xml:
            assert "0000000000" in xml, path.name


def test_group_toggles():
    client = app.test_client()
    template = client.post("/api/custom/templates", json={"name": "停用分组模板"}).get_json()["template"]
    tid = template["id"]
    response = client.put(f"/api/custom/templates/{tid}", json={
        "name": "停用分组模板",
        "overrides": {
            "cover.brand": {"heading_size_pt": 60.0},
            "toc.title": {"size_pt": 18.0},
            "body.text_font": {"size_pt": 12.5},
            "checks.min_words": {"min_cjk_chars": 5000},
        },
        "custom_checks": [{"title": "人工检查", "detail": ""}],
        "disabled_groups": ["cover", "custom_checks"],
    })
    assert response.status_code == 200, response.get_data(as_text=True)
    saved = response.get_json()["template"]
    assert saved["disabled_groups"] == ["cover", "custom_checks"]
    assert saved["overrides_count"] == 3 and saved["custom_checks_count"] == 0
    rules = custom_store().merged_ruleset(tid)
    def spec(rule_id):
        return next(rule for rule in rules["rules"] if rule["id"] == rule_id).get("spec", {})
    assert spec("cover.brand").get("heading_size_pt") == 51.0
    assert spec("toc.title").get("size_pt") == 18.0
    assert rules["profile"]["disabled_groups"] == ["cover", "custom_checks"]
    assert rules["profile"]["overrides_count"] == 3 and rules["profile"]["custom_checks"] == []
    # Invalid group id is rejected; export/import round-trips the disabled groups.
    bad = client.put(f"/api/custom/templates/{tid}", json={"disabled_groups": ["not-a-group"]})
    assert bad.status_code == 400 and "不支持的规则组" in bad.get_json()["error"]["message"]
    exported = client.get(f"/api/custom/export/{tid}").get_json()
    assert exported["disabled_groups"] == ["cover", "custom_checks"]
    imported = import_payload(client, exported)
    assert imported.status_code == 200, imported.get_data(as_text=True)
    legacy = dict(exported)
    legacy.pop("disabled_groups")
    legacy["name"] = "旧规则包"
    assert import_payload(client, legacy).status_code == 200
    duplicate = client.post(f"/api/custom/templates/{tid}/duplicate", json={}).get_json()["template"]
    assert duplicate["disabled_groups"] == ["cover", "custom_checks"]
    reset = client.post(f"/api/custom/templates/{tid}/reset", json={}).get_json()["template"]
    assert reset["disabled_groups"] == [] and reset["overrides_count"] == 0


def test_rules_and_sample_consistency():
    client = app.test_client()
    rules = client.get("/api/rules").get_json()["ruleset"]
    assert rules["total"] == 62
    assert len(rules["categories"]) == 11
    assert sum(cat["automatic"] for cat in rules["categories"]) == 57
    summary_rules = client.get("/api/rules/summary").get_json()["ruleset"]
    assert summary_rules["total"] == 62 and len(summary_rules["categories"]) == 11 and "rules" not in summary_rules
    page = client.get("/rules")
    assert page.status_code == 200 and b"rbCategories" in page.data
    report_response = client.get("/api/samples/report")
    assert report_response.status_code == 200
    report = json.loads(report_response.data)
    assert report["ruleset"]["total_rules"] == 62
    assert report["ruleset"]["automatable_rules"] == 57
    assert report.get("rule_profile", {}).get("name") == "内置默认"


def test_layout_templates():
    from docx import Document
    from docx.shared import Pt
    from zipfile import ZipFile

    client = app.test_client()
    with tempfile.TemporaryDirectory(prefix="yelv-layout-fixture-") as tmp:
        tmp_path = Path(tmp)
        template_path = tmp_path / "实验报告模板.docx"
        doc = Document()
        doc.add_paragraph("测试大学")
        doc.add_paragraph("学生实验报告")
        table = doc.add_table(rows=3, cols=2)
        table.cell(0, 0).text = "课程名称"
        table.cell(0, 1).text = "测试课程"
        table.cell(1, 0).text = "实验名称"
        table.cell(1, 1).text = ""
        content = table.cell(2, 1)
        content.text = "实验目的："
        for label in ("实验步骤：", "实验内容：", "实验结论："):
            content.add_paragraph(label)
        doc.save(template_path)

        source_path = tmp_path / "已填实验报告.docx"
        source = Document()
        source.add_paragraph("测试实验报告")
        source.add_paragraph("实验一 测试实验")
        source.add_paragraph("一、实验目的")
        source.add_paragraph("这是实验目的正文。")
        source.add_paragraph("二、实验步骤")
        source.add_paragraph("这是实验步骤正文。")
        source.add_paragraph("三、实验内容")
        source.add_paragraph("这是实验内容正文。")
        source.add_paragraph("四、总结与反思")
        source.add_paragraph("这是实验结论正文。")
        source.save(source_path)

        with template_path.open("rb") as handle:
            response = client.post("/api/layout/import", data={"file": (handle, template_path.name)}, content_type="multipart/form-data")
        assert response.status_code == 200, response.get_data(as_text=True)
        payload = response.get_json()
        template = payload["template"]
        assert template["fill_labels"] == ["实验目的", "实验步骤", "实验内容", "实验结论"]
        active = client.get("/api/layout/summary").get_json()
        assert active["active"] == template["id"]

        with source_path.open("rb") as handle:
            response = client.post("/api/format", data={"file": (handle, source_path.name)}, content_type="multipart/form-data")
        assert response.status_code == 200, response.get_data(as_text=True)
        result = response.get_json()
        assert "pdf_url" not in result
        assert client.get(f"/api/pdf/{result['job_id']}").status_code == 404
        report = result["report"]
        assert report["layout"]["filled_fields"] == ["实验目的", "实验步骤", "实验内容", "实验结论"]
        assert report["layout"]["blank_fields"] == []
        assert report["layout"]["features"]["top_tables"] == 1
        assert report["rule_profile"]["name"].startswith("版式模板：")

        download = client.get(result["download_url"])
        assert download.status_code == 200
        with ZipFile(io.BytesIO(download.data)) as zf:
            xml = zf.read("word/document.xml").decode("utf-8")
        for text in ("实验目的：", "这是实验目的正文。", "实验步骤：", "这是实验步骤正文。", "这是实验结论正文。"):
            assert text in xml
        # Switching back to a rule template clears the layout template active state.
        assert client.post("/api/custom/active", json={"id": None}).status_code == 200
        assert client.get("/api/layout/summary").get_json()["active"] is None


def test_cover_template_upload():
    from docx import Document
    from docx.shared import Cm
    client = app.test_client()
    client.post("/api/cover/reset")
    summary = client.get("/api/cover/summary").get_json()["cover"]
    assert summary["active"] is False and summary["builtin"] is True

    with tempfile.TemporaryDirectory(prefix="yelv-cover-upload-") as tmp:
        tmp_path = Path(tmp)
        plain = tmp_path / "普通文档.docx"
        Document().add_paragraph("这只是一份普通文档。")
        Document().save(plain)
        with plain.open("rb") as handle:
            rejected = client.post("/api/cover/upload", data={"file": (handle, plain.name)}, content_type="multipart/form-data")
        assert rejected.status_code == 422, rejected.get_data(as_text=True)

        cover_path = tmp_path / "自定义封面.docx"
        cover = Document()
        section = cover.sections[0]
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        cover.add_paragraph("某某大学本科生课程论文")
        rows = [
            ("论文题目：", ""),
            ("副标题：", ""),
            ("学生姓名：", "占位姓名"),
            ("学号：", "0000000000"),
            ("学院：", "商学院"),
            ("专业班级：", "占位专业"),
            ("指导教师：", "占位教师"),
            ("职称：", "占位职称"),
            ("完成日期：", "2026年1月"),
        ]
        table = cover.add_table(rows=len(rows), cols=2)
        for index, (label, value) in enumerate(rows):
            table.cell(index, 0).text = label
            table.cell(index, 1).text = value
        cover.add_paragraph("某某大学教务处制")
        cover.save(cover_path)

        with cover_path.open("rb") as handle:
            response = client.post("/api/cover/upload", data={"file": (handle, cover_path.name)}, content_type="multipart/form-data")
        assert response.status_code == 200, response.get_data(as_text=True)
        payload = response.get_json()["cover"]
        assert payload["active"] is True and payload["builtin"] is False
        assert set(payload["fields"]) == {"题目", "副标题", "作者", "学号", "所属学院", "专业年级", "指导教师", "职称", "完成时间"}
        cached = client.get("/api/cover/summary").get_json()["cover"]
        assert cached["active"] is True and cached["filename"] == cover_path.name

        with (ASSETS / "samples" / "示例论文_未排版原稿.docx").open("rb") as handle:
            formatted = client.post("/api/format", data={"file": (handle, "示例论文_未排版原稿.docx")}, content_type="multipart/form-data")
        assert formatted.status_code == 200, formatted.get_data(as_text=True)
        result = formatted.get_json()
        details = {item["id"]: item["detail"] for item in result["report"]["applied"]}
        assert "自定义封面模板" in details["cover.brand"] and cover_path.name in details["cover.brand"]
        downloaded = client.get(result["download_url"])
        assert downloaded.status_code == 200
        output = Document(io.BytesIO(downloaded.data))
        texts = [p.text.strip() for p in output.paragraphs]
        assert "某某大学本科生课程论文" in texts, "自定义封面的标题文字应保持不变"
        assert "某某大学教务处制" in texts, "自定义封面的落款应保持不变"
        cover_table = next(t for t in output.tables if len(t.columns) == 2 and t.rows[0].cells[0].text.strip().startswith("论文题目"))
        expected = [
            "论文题目：", "零售企业数字化转型的运营效率研究",
            "副标题：", "——以A连锁零售企业为例",
            "学生姓名：", "示例学生",
            "学号：", "0000000000",
            "学院：", "商学院",
            "专业班级：", "工商管理专业2022级",
            "指导教师：", "示例教师",
            "职称：", "教授",
            "完成日期：", "2026年5月",
        ]
        actual = []
        for row in cover_table.rows:
            actual.extend(cell.text.strip() for cell in row.cells)
        assert actual == expected, actual

    reset = client.post("/api/cover/reset").get_json()["cover"]
    assert reset["active"] is False and reset["builtin"] is True
    assert client.get("/api/cover/summary").get_json()["cover"]["active"] is False


def test_cover_paragraph_layouts():
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    from zipfile import ZipFile
    client = app.test_client()
    client.post("/api/cover/reset")
    sample = ASSETS / "samples" / "示例论文_未排版原稿.docx"

    def upload_and_format(cover_path):
        with cover_path.open("rb") as handle:
            response = client.post("/api/cover/upload", data={"file": (handle, cover_path.name)}, content_type="multipart/form-data")
        assert response.status_code == 200, response.get_data(as_text=True)
        with sample.open("rb") as handle:
            formatted = client.post("/api/format", data={"file": (handle, sample.name)}, content_type="multipart/form-data")
        assert formatted.status_code == 200, formatted.get_data(as_text=True)
        result = formatted.get_json()
        downloaded = client.get(result["download_url"])
        assert downloaded.status_code == 200
        return response.get_json()["cover"], downloaded.data

    with tempfile.TemporaryDirectory(prefix="yelv-cover-layouts-") as tmp:
        tmp_path = Path(tmp)
        path = tmp_path / "段落式封面.docx"
        paragraph_cover = Document()
        for text in (
            "某 某 学 院",
            "本科毕业论文（设计）",
            "毕业论文（设计）题名（黑体小二）",
            "毕业论文（设计）副题名（黑体三号）",
            "（题名和副题名）",
            "（说明：该横线标明填写位置，填写完毕后删除该线）",
            "所    在    学    院",
            "专    业    名    称",
            "学生姓名、学号",
            "指导教师姓名、职称",
            "完    成    日   期      年    月    日",
        ):
            paragraph_cover.add_paragraph(text)
        paragraph_cover.save(path)
        cover, data = upload_and_format(path)
        assert {"题目", "副标题", "所属学院", "专业", "姓名与学号", "指导教师与职称", "完成时间"} <= set(cover["fields"]), cover
        output = Document(io.BytesIO(data))
        texts = [p.text.strip() for p in output.paragraphs]
        assert "零售企业数字化转型的运营效率研究" in texts, texts[:15]
        assert "——以A连锁零售企业为例" in texts
        assert any("商学院" in text for text in texts if text.startswith("所")), texts[:15]
        assert any("工商管理专业2022级" in text for text in texts)
        assert any("示例学生" in text and "0000000000" in text for text in texts)
        assert any("示例教师" in text and "教授" in text for text in texts)
        assert any("2026年5月" in text for text in texts)
        assert not any("填写完毕后删除" in text for text in texts), "模板说明段落不应保留"

        path = tmp_path / "多栏同段封面.docx"
        inline_cover = Document()
        for text in (
            "本科毕业论文",
            "题    目",
            "学生姓名：         申请学位门类：",
            "学    号：",
            "专    业：",
            "学    院：",
            "指导教师：           职称：",
            "二0  年 月   日",
        ):
            inline_cover.add_paragraph(text)
        inline_cover.save(path)
        cover, data = upload_and_format(path)
        assert {"题目", "作者", "学号", "专业", "所属学院", "指导教师", "职称", "完成时间"} <= set(cover["fields"]), cover
        texts = [p.text.strip() for p in Document(io.BytesIO(data)).paragraphs]
        assert any("学生姓名：示例学生" in text and "申请学位门类：" in text for text in texts), texts[:15]
        assert any("指导教师：示例教师" in text and "职称：教授" in text for text in texts), texts[:15]
        assert any(text.startswith("题") and "零售企业数字化转型的运营效率研究" in text for text in texts), texts[:15]
        assert any("2026年5月" in text for text in texts)

        path = tmp_path / "含SVG封面.docx"
        svg_cover = Document()
        svg_cover.add_paragraph("某大学本科毕业论文")
        table = svg_cover.add_table(rows=4, cols=2)
        for index, (label, value) in enumerate((("题目：", ""), ("姓名：", ""), ("学号：", ""), ("学院：", ""))):
            table.cell(index, 0).text = label
            table.cell(index, 1).text = value
        svg_part = Part(
            PackURI("/word/media/logo.svg"),
            "image/svg+xml",
            b'<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10"/></svg>',
        )
        svg_cover.part.relate_to(svg_part, RT.IMAGE)
        svg_cover.save(path)
        cover, data = upload_and_format(path)
        assert {"题目", "作者", "学号", "所属学院"} <= set(cover["fields"]), cover
        with ZipFile(io.BytesIO(data)) as archive:
            media = [name for name in archive.namelist() if name.startswith("word/media/yelvCover") and name.endswith(".svg")]
            assert media, "SVG 校徽应以原始部件形式保留在成稿中"
        texts = [p.text.strip() for p in Document(io.BytesIO(data)).paragraphs]
        assert "某大学本科毕业论文" in texts
    client.post("/api/cover/reset")


def test_cross_references():
    from docx import Document
    from docx.shared import Inches
    from zipfile import ZipFile
    with tempfile.TemporaryDirectory(prefix="yelv-crossref-") as tmp:
        tmp_path = Path(tmp)
        png = tmp_path / "dot.png"
        png.write_bytes(bytes.fromhex(
            "89504e470d0a1a0a0000000d4948445200000002000000020802000000fdd49a73"
            "0000001349444154789c63fcffff3f0303031303180000240603015da24e880000000049454e44ae426082"
        ))
        source = tmp_path / "跨引用原稿.docx"
        doc = Document()
        for text in (
            "交叉引用测试论文",
            "摘要：本文用于测试表图交叉引用功能。",
            "关键词：交叉引用；题注；图表",
            "一、问题提出",
            "本研究结果如表1所示，具体数据见表2，并见图1。",
            "引用不应误改的词语包括代表1人与发表2篇。",
            "表1 第一张测试表",
        ):
            doc.add_paragraph(text)
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "项目"
        table.cell(0, 1).text = "数值"
        table.cell(1, 0).text = "A"
        table.cell(1, 1).text = "1"
        doc.add_paragraph("表2 第二张测试表")
        table2 = doc.add_table(rows=2, cols=2)
        table2.cell(0, 0).text = "项目"
        table2.cell(0, 1).text = "数值"
        table2.cell(1, 0).text = "B"
        table2.cell(1, 1).text = "2"
        doc.add_picture(str(png), width=Inches(1))
        doc.add_paragraph("图1 测试图")
        doc.add_paragraph("二、结论")
        doc.add_paragraph("结论正文。")
        doc.save(source)

        output = tmp_path / "成稿.docx"
        report = format_document(source, output, source.name, refresh_toc=False)
        applied_ids = [item["id"] for item in report["applied"]]
        assert "body.cross_references" in applied_ids, applied_ids
        assert report["document"]["statistics"]["cross_references"] == 3
        with ZipFile(output) as archive:
            xml = archive.read("word/document.xml").decode("utf-8")
        assert xml.count(" REF _YlRef") == 3, "表1、表2、图1应各生成一个 REF 交叉引用域"
        for name in ("_YlRef001", "_YlRef002", "_YlRef003"):
            assert name in xml
        assert "代表1人" in xml and "发表2篇" in xml, "代表1人/发表2篇不应被误当图表引用"


def test_reference_numbering_and_citations():
    from docx import Document
    from zipfile import ZipFile
    with tempfile.TemporaryDirectory(prefix="yelv-refs-") as tmp:
        tmp_path = Path(tmp)
        source = tmp_path / "参考文献编号原稿.docx"
        doc = Document()
        for text in (
            "引用编号测试论文",
            "摘要：本文用于测试参考文献自动编号与正文交叉引用。",
            "关键词：参考文献；自动编号；交叉引用",
            "一、绪论",
            "这里引用第二篇文献[2]，随后引用第一篇[1]，再次引用[2]，并综合引用[1-2]，最后引用第三篇[3]。",
            "二、结论",
            "结论正文。",
            "参考文献",
            "[1] 作者甲. 文献甲[M]. 北京：出版社，2020.",
            "[2] 作者乙. 文献乙[J]. 期刊，2021.",
            "[3] 作者丙. 文献丙[M]. 北京：出版社，2022.",
        ):
            doc.add_paragraph(text)
        doc.save(source)

        output = tmp_path / "成稿.docx"
        report = format_document(source, output, source.name, refresh_toc=False)
        assert report["validation"]["citations"]["passed"], report["validation"]["citations"]
        assert report["validation"]["citations"]["reference_numbers"] == [1, 2, 3]
        assert report["document"]["statistics"]["citation_fields"] == 6
        details = {item["id"]: item["detail"] for item in report["applied"]}
        assert "REF" in details["body.citations"] and "交叉引用域" in details["body.citations"]
        assert "Word 自动编号" in details["back.refs_entries"]

        with ZipFile(output) as archive:
            xml = archive.read("word/document.xml").decode("utf-8")
            numbering = archive.read("word/numbering.xml").decode("utf-8")
        assert "[%1]" in numbering, "参考文献应使用 Word 编号定义，编号格式为 [1]"
        assert xml.count("<w:numPr>") == 3, "三条参考文献都应带自动编号"
        assert "REF _YlCite001 \\n \\h" in xml
        assert xml.count("REF _YlCite") == 6, "重复引用与多篇引用应各自生成交叉引用域"
        assert xml.count('w:name="_YlCite') == 3
        for name in ("_YlCite001", "_YlCite002", "_YlCite003"):
            assert name in xml

        output_doc = Document(str(output))
        ref_paragraphs = [p for p in output_doc.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None]
        assert len(ref_paragraphs) == 3, len(ref_paragraphs)
        ref_texts = [p.text.strip() for p in ref_paragraphs]
        assert all(not text.startswith("[") for text in ref_texts), ref_texts
        assert any("文献甲" in text for text in ref_texts)
        assert any("文献乙" in text for text in ref_texts)
        assert any("文献丙" in text for text in ref_texts)

        body_texts = [p for p in output_doc.paragraphs if "综合引用" in p.text]
        assert body_texts and "[1][2]" in body_texts[0].text, body_texts[0].text if body_texts else "missing"
        superscript_runs = [run for paragraph in body_texts for run in paragraph.runs if run.font.superscript and run.text in ("[1]", "[2]", "[3]")]
        assert len(superscript_runs) == 6, len(superscript_runs)

        # Documents produced by some editors have no numbering part at all;
        # the formatter must create one before adding the reference list numbering.
        import re
        from zipfile import ZIP_DEFLATED, ZipFile
        no_numbering = tmp_path / "无编号部件原稿.docx"
        with ZipFile(source) as zin:
            parts = {name: zin.read(name) for name in zin.namelist()}
        parts.pop("word/numbering.xml", None)
        rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
        rels = re.sub(r"<Relationship[^>]*relationships/numbering\"[^>]*/>", "", rels)
        parts["word/_rels/document.xml.rels"] = rels.encode("utf-8")
        content_types = parts["[Content_Types].xml"].decode("utf-8")
        content_types = re.sub(r"<Override[^>]*numbering\.xml\"[^>]*/>", "", content_types)
        parts["[Content_Types].xml"] = content_types.encode("utf-8")
        with ZipFile(no_numbering, "w", ZIP_DEFLATED) as zout:
            for name, data in parts.items():
                zout.writestr(name, data)
        assert "word/numbering.xml" not in ZipFile(no_numbering).namelist()
        output2 = tmp_path / "无编号部件成稿.docx"
        format_document(no_numbering, output2, no_numbering.name, refresh_toc=False)
        with ZipFile(output2) as archive:
            assert "word/numbering.xml" in archive.namelist(), "输出应补建编号部件"
            assert "[%1]" in archive.read("word/numbering.xml").decode("utf-8")
            xml2 = archive.read("word/document.xml").decode("utf-8")
            assert xml2.count("<w:numPr>") == 3
            assert "REF _YlCite001 \\n \\h" in xml2


def test_android_config():
    gradle = (ROOT / "app" / "build.gradle").read_text(encoding="utf-8")
    manifest = (ROOT / "app" / "src" / "main" / "AndroidManifest.xml").read_text(encoding="utf-8")
    activity = (ROOT / "app" / "src" / "main" / "java" / "com" / "yelv" / "thesisformatter" / "MainActivity.java").read_text(encoding="utf-8")
    index = (ASSETS / "web" / "index.html").read_text(encoding="utf-8")
    assert 'versionName "2.1.1"' in gradle
    assert "versionCode 45" in gradle
    assert 'android:label="页律"' in manifest
    assert "ASSETS_VERSION = 43" in activity
    assert "evaluateJavascript" in activity and "onBackPressed" in activity
    assert "new Dialog(this)" in activity and "dialog_download_complete" in activity
    assert "notifyDownloadFinished" in activity and "yelvDownloadFinished" in activity
    assert 'setTitle("下载完成")' not in activity
    layout = (ROOT / "app" / "src" / "main" / "res" / "layout" / "dialog_download_complete.xml").read_text(encoding="utf-8")
    assert "downloadCompleteMessage" in layout and "dialog_surface" in layout
    assert "dialog_button_primary" in layout and "dialog_button_secondary" in layout
    assert 'app.css?v=2.1.1-r6' in index and 'app.js?v=2.1.1-r6' in index


def main():
    checks = [
        ("静态页面无旧锚点、CSS/长名与恢复实现", test_static_pages),
        ("字号/行距/封面固定行高联动校验", test_validation_messages),
        ("封面模板原样嵌入、首行缩进隔离与无页眉横线", test_cover_layout),
        ("副标题保留、附录不并入参考文献、摘要后隔一行", test_subtitle_appendix_and_blank_line),
        ("规则包导入格式与控制字符校验", test_import_validation),
        ("自定义 JSON 路由请求体类型校验", test_route_body_validation),
        ("模板 CRUD 与当前使用流程", test_crud_active_flow),
        ("常用字体选项与隶书默认显示", test_font_options),
        ("版式模板导入与实验报告套版", test_layout_templates),
        ("范文/模板自动识别（docx/doc）", test_template_inference),
        ("原生 DOC 格式模型适配层", test_native_doc_adapter),
        ("自定义页面长宽与横向排版", test_page_size_formatting),
        ("示例文件隐私字段已脱敏", test_sample_privacy),
        ("自定义分组启停、规则回退与导入导出", test_group_toggles),
        ("自定义封面模板上传、识别、套用与恢复内置", test_cover_template_upload),
        ("真实封面版式：段落式、同段多栏与 SVG 校徽", test_cover_paragraph_layouts),
        ("图表交叉引用域与题注书签", test_cross_references),
        ("参考文献 Word 自动编号与正文交叉引用域", test_reference_numbering_and_citations),
        ("62/57/11 规则页与示例报告一致", test_rules_and_sample_consistency),
        ("Android 版本/应用名/资源版本一致", test_android_config),
    ]
    for name, fn in checks:
        check(name, fn)
    print(f"ALL PASS  ({len(checks)} groups)")


if __name__ == "__main__":
    main()
