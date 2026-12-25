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
    assert '"/api/rules/summary"' in app_js and '"/api/custom/summary"' in app_js
    assert "ensureFullCustomMeta" in app_js
    assert 'id="layoutTemplateList"' in index and 'id="layoutImportBtn"' in index and 'id="layoutDeleteBtn"' in index
    assert '"/api/layout/summary"' in app_js and '"/api/layout/import"' in app_js and "layoutIsActive" in app_js
    assert "layout-template-section" in css
    assert 'accept=".doc,.docx' in index and "docx?$/i.test(file.name)" in app_js
    app_py = (ROOT / "app" / "src" / "main" / "python" / "app.py").read_text(encoding="utf-8")
    assert 'Path(original_name).suffix.lower() not in (".docx", ".doc")' in app_py
    assert "PDF_NOT_SUPPORTED" in app_py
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
    bad = client.post("/api/custom/infer", data={"file": (io.BytesIO(b"x"), "x.pdf")}, content_type="multipart/form-data")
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
        cover = next(t for t in document.tables if len(t.columns) == 4 and t.rows[0].cells[0].text.strip().startswith("题"))
        widths = [int(g.get(qn("w:w"))) for g in cover._tbl.tblGrid.gridCol_lst]
        assert widths == [2103, 2606, 1393, 2420], widths
        assert cover._tbl.tblPr.xpath("./w:jc/@w:val") == ["start"]
        assert cover.rows[0].cells[0].paragraphs[0]._p.xpath("./w:pPr/w:jc/@w:val") == ["distribute"]
        assert cover.rows[6].cells[2].paragraphs[0]._p.xpath("./w:pPr/w:jc/@w:val") == ["center"]
        assert cover.rows[6].cells[2].paragraphs[0]._p.xpath("./w:pPr/w:ind/@w:left") == ["-105"]
        assert document.paragraphs[0].alignment == 0  # left
        assert any(p.text.strip() == "吉首大学教务处制" for p in document.paragraphs)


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
    assert rules["total"] == 61
    assert len(rules["categories"]) == 11
    assert sum(cat["automatic"] for cat in rules["categories"]) == 56
    summary_rules = client.get("/api/rules/summary").get_json()["ruleset"]
    assert summary_rules["total"] == 61 and len(summary_rules["categories"]) == 11 and "rules" not in summary_rules
    page = client.get("/rules")
    assert page.status_code == 200 and b"rbCategories" in page.data
    report_response = client.get("/api/samples/report")
    assert report_response.status_code == 200
    report = json.loads(report_response.data)
    assert report["ruleset"]["total_rules"] == 61
    assert report["ruleset"]["automatable_rules"] == 56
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
        assert result["pdf_url"] is None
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


def test_android_config():
    gradle = (ROOT / "app" / "build.gradle").read_text(encoding="utf-8")
    manifest = (ROOT / "app" / "src" / "main" / "AndroidManifest.xml").read_text(encoding="utf-8")
    activity = (ROOT / "app" / "src" / "main" / "java" / "com" / "yelv" / "thesisformatter" / "MainActivity.java").read_text(encoding="utf-8")
    index = (ASSETS / "web" / "index.html").read_text(encoding="utf-8")
    assert 'versionName "2.1.0"' in gradle
    assert "versionCode 39" in gradle
    assert 'android:label="页律"' in manifest
    assert "ASSETS_VERSION = 37" in activity
    assert "evaluateJavascript" in activity and "onBackPressed" in activity
    assert "new Dialog(this)" in activity and "dialog_download_complete" in activity
    assert "notifyDownloadFinished" in activity and "yelvDownloadFinished" in activity
    assert 'setTitle("下载完成")' not in activity
    layout = (ROOT / "app" / "src" / "main" / "res" / "layout" / "dialog_download_complete.xml").read_text(encoding="utf-8")
    assert "downloadCompleteMessage" in layout and "dialog_surface" in layout
    assert "dialog_button_primary" in layout and "dialog_button_secondary" in layout
    assert 'app.css?v=2.1.0-r7' in index and 'app.js?v=2.1.0-r7' in index


def main():
    checks = [
        ("静态页面无旧锚点、CSS/长名与恢复实现", test_static_pages),
        ("字号/行距/封面固定行高联动校验", test_validation_messages),
        ("新版封面网格、对齐与无页眉横线", test_cover_layout),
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
        ("61/56/11 规则页与示例报告一致", test_rules_and_sample_consistency),
        ("Android 版本/应用名/资源版本一致", test_android_config),
    ]
    for name, fn in checks:
        check(name, fn)
    print(f"ALL PASS  ({len(checks)} groups)")


if __name__ == "__main__":
    main()
