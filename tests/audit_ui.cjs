/* Repeatable UI checks for the v2.0.0 audit fixes.
 * Run with: AUDIT_BASE=http://127.0.0.1:<port>/ NODE_PATH=/root/workspace/shot/node_modules node tests/audit_ui.cjs
 */
const path = require("path");
const { chromium } = require("playwright");

const base = process.env.AUDIT_BASE;
if (!base) throw new Error("Set AUDIT_BASE to a running 页律 local server, e.g. http://127.0.0.1:43791/");
const sampleDoc = path.resolve(__dirname, "../app/src/main/assets/app/samples/示例论文_未排版原稿.docx");
const widths = [320, 360, 390];
let failures = 0;

async function api(urlPath, body) {
  const response = await fetch(new URL(urlPath, base), {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  return response.json();
}

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

function mathMin(values) { return Math.min(...values); }
function mathMax(values) { return Math.max(...values); }

async function cleanupAuditTemplates() {
  const meta = await (await fetch(new URL("/api/custom/meta", base))).json();
  for (const template of meta.templates || []) {
    if (template.name.startsWith("审计")) {
      await fetch(new URL(`/api/custom/templates/${template.id}`, base), { method: "DELETE" });
    }
  }
}

(async () => {
  await cleanupAuditTemplates();
  const stamp = String(Date.now()).slice(-6);
  const longTemplate = (await api("/api/custom/templates", { name: (`审计长模板${stamp}名称验证三档宽度布局不溢出也不截断文案` + "一二三四五六七八九十").slice(0, 30) })).template;
  const shortTemplate = (await api("/api/custom/templates", { name: `审计短模板${stamp}` })).template;
  const toggleTemplate = (await api("/api/custom/templates", { name: `审计启停模板${stamp}` })).template;
  const deleteTemplate = (await api("/api/custom/templates", { name: `审计删除模板${stamp}` })).template;
  const actionTemplate = (await api("/api/custom/templates", { name: `审计操作模板${stamp}` })).template;
  await api("/api/custom/active", { id: null });
  console.log(`PASS  seeded templates long=${longTemplate.name.length} chars, short=${shortTemplate.name}`);
  const browser = await chromium.launch();

  // 1. Widths with the longest allowed template name; result action layout.
  for (const width of widths) {
    const context = await browser.newContext({ viewport: { width, height: 760 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (error) => errors.push(String(error)));
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(350);
    const layout = await page.evaluate((id) => {
      const root = document.documentElement;
      const item = document.querySelector(`.custom-template-item[data-template-id="${id}"] strong`);
      const style = item ? getComputedStyle(item) : null;
      const sidebar = document.querySelector(".custom-sidebar")?.getBoundingClientRect();
      const promiseRects = [...document.querySelectorAll(".hero-promises > div")].map((element) => element.getBoundingClientRect());
      return {
        scrollWidth: root.scrollWidth, innerWidth: window.innerWidth, visualWidth: window.visualViewport?.width,
        oldStandards: !!document.querySelector("#standards"),
        oldNativeSelect: !!document.querySelector("#activeRuleSelect"),
        trustStrip: !!document.querySelector(".trust-strip"),
        footerRulesBox: !!document.querySelector(".footer-rules-entry"),
        footerCopyright: document.querySelector(".footer-copyright")?.textContent || "",
        licenseHref: document.querySelector(".footer-copyright a")?.getAttribute("href") || "",
        promiseCount: promiseRects.length,
        promiseTops: promiseRects.map((rect) => rect.top),
        longName: item?.textContent || "",
        whiteSpace: style?.whiteSpace, textOverflow: style?.textOverflow, overflowWrap: style?.overflowWrap,
        sidebarWidth: sidebar?.width,
      };
    }, longTemplate.id);
    assert(layout.scrollWidth === width && layout.innerWidth === width, `width ${width}: page expanded to ${layout.scrollWidth}/${layout.innerWidth}`);
    assert(!layout.oldStandards && !layout.oldNativeSelect, `width ${width}: old controls remain`);
    assert(layout.longName === longTemplate.name, `width ${width}: long template name missing`);
    assert(layout.whiteSpace === "normal" && layout.textOverflow !== "ellipsis" && layout.overflowWrap === "anywhere", `width ${width}: long name truncation style retained`);
    assert(layout.sidebarWidth <= width, `width ${width}: sidebar overflows`);
    assert(!layout.trustStrip, `width ${width}: trust strip still exists`);
    assert(!layout.footerRulesBox, `width ${width}: footer rulebook box still exists`);
    assert(layout.footerCopyright.includes("Xiaochen（晓尘）") && layout.licenseHref === "/license", `width ${width}: footer copyright/license link missing`);
    assert(layout.promiseCount === 3 && mathMax(layout.promiseTops) - mathMin(layout.promiseTops) < 1, `width ${width}: hero promises are not in one parallel row`);
    assert(await page.evaluate(() => document.querySelector("#customEditorBody").classList.contains("is-collapsed")), `width ${width}: editor should default collapsed`);

    await page.locator(`.custom-template-item[data-template-id="${longTemplate.id}"]`).click();
    await page.waitForTimeout(160);
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(160);
    const fontPicker = await page.evaluate(() => {
      const hidden = document.querySelector('#customGroups input[data-rule="cover.brand"][data-key="issuer_font"]');
      if (!hidden) return { found: false, nativeSelects: document.querySelectorAll("#customGroups select").length };
      const holder = hidden.closest("[data-custom-select]");
      holder.querySelector("[data-custom-select-trigger]").click();
      const trigger = holder.querySelector("[data-custom-select-trigger]").getBoundingClientRect();
      const menu = holder.querySelector(".rule-picker-menu").getBoundingClientRect();
      return {
        found: true, value: holder.querySelector(".rule-picker-value").innerText,
        nativeSelects: document.querySelectorAll("#customGroups select").length,
        below: menu.top >= trigger.bottom - 0.5, left: menu.left, right: menu.right, viewport: window.innerWidth,
        options: [...holder.querySelectorAll("[data-custom-select-option]")].map((item) => item.dataset.value),
      };
    });
    assert(fontPicker.found && fontPicker.nativeSelects === 0, `width ${width}: template select is still native`);
    assert(fontPicker.value === "隶书", `width ${width}: issuer font displays ${fontPicker.value} instead of 隶书`);
    assert(fontPicker.options.includes("隶书") && fontPicker.options.includes("幼圆"), `width ${width}: new font options missing`);
    assert(fontPicker.below && fontPicker.left >= 0 && fontPicker.right <= fontPicker.viewport, `width ${width}: font picker menu leaves viewport`);
    assert(fontPicker.options.includes("等线") && fontPicker.options.includes("楷体_GB2312") && fontPicker.options.includes("方正小标宋简体") && fontPicker.options.includes("思源宋体"), `width ${width}: new Chinese font options missing`);
    const pageFields = await page.evaluate(() => ({
      width: !!document.querySelector('#customGroups [data-rule="page.paper"][data-key="width_cm"]'),
      height: !!document.querySelector('#customGroups [data-rule="page.paper"][data-key="height_cm"]'),
    }));
    assert(pageFields.width && pageFields.height, `width ${width}: editable page width/height fields missing`);
    await page.keyboard.press("Escape");

    await page.locator("#rulePickerTrigger").click();
    await page.waitForTimeout(120);
    const picker = await page.evaluate(() => {
      const trigger = document.querySelector("#rulePickerTrigger").getBoundingClientRect();
      const menu = document.querySelector("#rulePickerMenu").getBoundingClientRect();
      return { below: menu.top >= trigger.bottom - 0.5, right: menu.right, left: menu.left, width: window.innerWidth };
    });
    assert(picker.below && picker.left >= 0 && picker.right <= picker.width, `width ${width}: picker menu leaves viewport`);
    await page.keyboard.press("Escape");

    await page.setInputFiles("#fileInput", sampleDoc);
    await page.waitForSelector("#fileCard:not(.is-hidden)");
    await page.click("#formatBtn");
    await page.waitForSelector("#resultPanel:not(.is-hidden)", { timeout: 120000 });
    await page.waitForTimeout(450);
    const result = await page.evaluate(() => {
      const actions = document.querySelector("#downloadActions").getBoundingClientRect();
      const docx = document.querySelector("#downloadLink").getBoundingClientRect();
      const label = document.querySelector("#downloadLink span");
      const links = [...document.querySelectorAll(".result-links a, .result-links button")].map((element) => Math.round(element.getBoundingClientRect().height));
      return { fullWidth: Math.abs(docx.width - actions.width) < 2, label: label.scrollWidth <= label.clientWidth + 1, links, hasPdf: Boolean(document.querySelector("#pdfDownloadLink")), scrollWidth: document.documentElement.scrollWidth, innerWidth: window.innerWidth };
    });
    assert(result.fullWidth, `width ${width}: download button does not fill the row`);
    assert(result.label, `width ${width}: a download label is clipped`);
    assert(!result.hasPdf, `width ${width}: the PDF download button should be gone`);
    assert(result.links.every((height) => height === 44), `width ${width}: result link height ${result.links}`);
    assert(result.scrollWidth === width && result.innerWidth === width, `width ${width}: result page overflows`);
    assert(errors.length === 0, `width ${width}: page errors ${errors.join("; ")}`);
    console.log(`PASS  width ${width}: long-name layout, custom font picker, single full-width download button, links 44px, no overflow`);
    await context.close();
  }

  // 2. Rules page counts and complete rule text.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const ruleset = (await (await fetch(new URL("/api/rules", base))).json()).ruleset;
    await page.goto(new URL("/rules", base).href, { waitUntil: "networkidle" });
    await page.waitForTimeout(250);
    const totals = await page.evaluate(() => ({ total: document.querySelector("#rbTotal").innerText, auto: document.querySelector("#rbAuto").innerText, cats: document.querySelectorAll(".rb-cat").length }));
    assert(ruleset.total === 62 && ruleset.categories.length === 11 && totals.cats === 11 && totals.total === "62" && totals.auto === "57", `rules page counts mismatch: ${JSON.stringify({ rulesetTotal: ruleset.total, cats: ruleset.categories.length, ...totals })}`);
    const tapHighlight = await page.evaluate(() => getComputedStyle(document.querySelector(".rb-cat")).webkitTapHighlightColor);
    assert(["rgba(0, 0, 0, 0)", "transparent"].includes(tapHighlight), `rules page blue tap highlight still active: ${tapHighlight}`);
    await page.locator(".rb-cat").nth(7).click();
    await page.waitForTimeout(140);
    const clickedFocus = await page.evaluate(() => {
      const element = document.activeElement;
      const style = getComputedStyle(element);
      return { outline: style.outlineStyle, color: style.outlineColor };
    });
    assert(clickedFocus.outline === "none", `touch/click focus outline still visible: ${JSON.stringify(clickedFocus)}`);
    await page.keyboard.press("Tab");
    await page.waitForTimeout(90);
    const keyboardFocus = await page.evaluate(() => {
      const element = document.activeElement;
      const style = getComputedStyle(element);
      return { outline: style.outlineStyle, color: style.outlineColor };
    });
    assert(keyboardFocus.outline === "solid" && keyboardFocus.color.includes("176, 71, 44"), `keyboard focus outline missing or not accent-colored: ${JSON.stringify(keyboardFocus)}`);
    const seen = [];
    for (let index = 0; index < totals.cats; index += 1) {
      await page.locator(".rb-cat").nth(index).click();
      await page.waitForTimeout(60);
      seen.push(...await page.evaluate(() => [...document.querySelectorAll("#rbRules details")].map((item) => ({ title: item.querySelector(".rb-rule-title").textContent.trim(), statement: item.querySelector("p").textContent.trim() }))));
    }
    const missing = ruleset.rules.filter((rule) => !seen.some((item) => item.title === rule.title.trim() && item.statement === rule.statement.trim()));
    assert(seen.length === 62 && missing.length === 0, `rules page coverage ${seen.length}/62, missing ${missing.length}`);
    console.log("PASS  /rules shows 62 rules / 57 automatic / 11 categories and contains all rule texts");
    await context.close();
  }

  // 3. Return from /rules restores the last result and report without browser storage.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (error) => errors.push(String(error)));
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(250);
    await page.setInputFiles("#fileInput", sampleDoc);
    await page.waitForSelector("#fileCard:not(.is-hidden)");
    await page.click("#formatBtn");
    await page.waitForSelector("#resultPanel:not(.is-hidden)", { timeout: 120000 });
    await page.waitForTimeout(350);
    const before = await page.evaluate(() => ({ download: document.querySelector("#downloadLink").getAttribute("href"), profile: document.querySelector("#reportRuleProfile").innerText }));
    const rulesLink = page.locator('.custom-note a[href="/rules"]');
    await rulesLink.scrollIntoViewIfNeeded();
    await Promise.all([page.waitForURL("**/rules", { timeout: 15000 }), rulesLink.click()]);
    await page.waitForTimeout(250);
    await page.locator("#rbBack").click();
    await page.waitForFunction((href) => {
      const result = document.querySelector("#resultPanel");
      return result && !result.classList.contains("is-hidden") && document.querySelector("#downloadLink").getAttribute("href") === href;
    }, before.download, { timeout: 15000 });
    const after = await page.evaluate(() => ({ resultVisible: !document.querySelector("#resultPanel").classList.contains("is-hidden"), reportVisible: !document.querySelector("#report").classList.contains("is-hidden"), download: document.querySelector("#downloadLink").getAttribute("href"), profile: document.querySelector("#reportRuleProfile").innerText, url: location.href }));
    assert(after.resultVisible && after.reportVisible, "restored result/report not visible");
    assert(after.download === before.download && after.profile === before.profile, "restored result differs from before navigation");
    assert(!after.url.includes("restore="), `restore token was not cleaned from URL: ${after.url}`);
    assert(errors.length === 0, `restore page errors: ${errors.join("; ")}`);
    console.log("PASS  /rules back restores result, report, profile, and download link via /api/result + URL token");
    await context.close();
  }

  // 4. Unsaved custom edits are protected with branded dialogs; validation error reaches the UI.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const nativeDialogs = [];
    page.on("dialog", async (dialog) => { nativeDialogs.push(dialog.message()); await dialog.dismiss(); });
    const readConfirmAndCancel = async (expectedText) => {
      await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)", { timeout: 5000 });
      const data = await page.evaluate(() => ({
        title: document.querySelector("#deleteTemplateTitle").textContent,
        message: document.querySelector("#deleteTemplateMessage").textContent,
        ariaHidden: document.querySelector("#deleteTemplateModal").getAttribute("aria-hidden"),
      }));
      assert(data.message.includes(expectedText), `custom confirmation text mismatch: ${data.message}`);
      assert(data.ariaHidden === "false", "custom confirmation did not open");
      await page.click("#deleteTemplateCancelBtn");
      await page.waitForTimeout(130);
      assert(await page.locator("#deleteTemplateModal").getAttribute("aria-hidden") === "true", "custom confirmation did not close on cancel");
    };
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(300);
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.locator(`.custom-template-item[data-template-id="${shortTemplate.id}"]`).click();
    await page.waitForTimeout(150);
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(140);
    const issuerBefore = await page.evaluate(() => {
      const hidden = document.querySelector('#customGroups input[data-rule="cover.brand"][data-key="issuer_font"]');
      return hidden ? hidden.closest("[data-custom-select]").querySelector(".rule-picker-value").innerText : "";
    });
    assert(issuerBefore === "隶书", `issuer font should display 隶书, got ${issuerBefore}`);
    const selectedFont = await page.evaluate(() => {
      const hidden = document.querySelector('#customGroups input[data-rule="cover.brand"][data-key="issuer_font"]');
      const holder = hidden.closest("[data-custom-select]");
      holder.querySelector("[data-custom-select-trigger]").click();
      const option = [...holder.querySelectorAll("[data-custom-select-option]")].find((item) => item.dataset.value === "幼圆");
      if (!option) return null;
      option.click();
      return {
        shown: holder.querySelector(".rule-picker-value").innerText,
        saved: holder.querySelector('input[type="hidden"][data-rule]').value,
      };
    });
    assert(selectedFont && selectedFont.shown === "幼圆" && selectedFont.saved === "幼圆", "new font selection did not update the template field");
    const size = page.locator('[data-rule="body.text_font"][data-key="size_pt"]');
    await size.fill("12.5");
    // Footer link guard: branded modal, not a browser confirm.
    await page.locator('.custom-note a[href="/rules"]').scrollIntoViewIfNeeded();
    await page.locator('.custom-note a[href="/rules"]').click();
    await readConfirmAndCancel("查看内置规则集");
    assert(page.url() === base || page.url() === base.replace(/\/$/, ""), `footer navigation was not blocked by unsaved-changes guard: ${page.url()}`);
    // Switch template guard.
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.locator(`.custom-template-item[data-template-id="${longTemplate.id}"]`).click();
    await readConfirmAndCancel("切换模板");
    assert(await size.inputValue() === "12.5", "unsaved value was lost after dismissed template switch");
    // Re-selecting the same template also asks before discarding.
    await page.locator(`.custom-template-item[data-template-id="${shortTemplate.id}"]`).click();
    await readConfirmAndCancel("切换模板");
    assert(await size.inputValue() === "12.5", "unsaved value was lost after selecting the current template again");
    // Activating as the current rule asks with the activation wording.
    await page.click("#customActivateBtn");
    await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)");
    const activationMessage = await page.locator("#deleteTemplateMessage").innerText();
    assert(activationMessage.includes("切换“本次使用”规则"), `activation guard text mismatch: ${activationMessage}`);
    await page.click("#deleteTemplateConfirmBtn");
    await page.waitForTimeout(1100);
    assert(await page.locator('[data-rule="body.text_font"][data-key="size_pt"]').inputValue() === "12", "accepted discard did not reload saved template value");
    const issuerAfter = await page.evaluate(() => {
      const hidden = document.querySelector('#customGroups input[data-rule="cover.brand"][data-key="issuer_font"]');
      return hidden ? hidden.closest("[data-custom-select]").querySelector(".rule-picker-value").innerText : "";
    });
    assert(issuerAfter === "隶书", "accepted discard did not reload the saved issuer font");
    assert(nativeDialogs.length === 0, `native dialog appeared: ${nativeDialogs.join("; ")}`);
    // UI validation message.
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.locator('[data-rule="body.text_font"][data-key="size_pt"]').fill("72");
    await page.locator('[data-rule="body.alignment"][data-key="line_pt"]').fill("8");
    await page.click("#customSaveBtn");
    await page.waitForTimeout(650);
    const feedback = (await page.locator("#customFeedback").innerText()).trim();
    assert(feedback.includes("正文字号 72pt 大于固定行距 8pt"), `UI validation message mismatch: ${feedback}`);
    console.log("PASS  issuer font displays 隶书, custom font selection updates field, branded unsaved guards, clear validation message");
    await context.close();
  }

  // 4b. Template editor dropdowns: second-click collapse, outside click, Escape, and back.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const errors = [];
    const requests = [];
    page.on("pageerror", (error) => errors.push(String(error)));
    page.on("request", (request) => { try { requests.push(new URL(request.url()).pathname); } catch (_error) { /* non-http */ } });
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(300);
    assert(requests.includes("/api/rules/summary") && requests.includes("/api/custom/summary"), `startup summaries not requested: ${requests.join(", ")}`);
    assert(!requests.includes("/api/rules") && !requests.includes("/api/custom/meta"), `startup fetched full rules/meta: ${requests.join(", ")}`);
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.locator(`.custom-template-item[data-template-id="${shortTemplate.id}"]`).click();
    await page.waitForTimeout(160);
    const collapsedEditor = await page.evaluate(() => ({
      groups: document.querySelector("#customGroups").children.length,
      controls: document.querySelectorAll("#customGroups input, #customGroups button, #customGroups select").length,
      checks: document.querySelector("#customCheckList").children.length,
    }));
    assert(collapsedEditor.groups === 0 && collapsedEditor.controls === 0 && collapsedEditor.checks === 0, `collapsed editor should not build fields: ${JSON.stringify(collapsedEditor)}`);
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(200);
    assert(requests.includes("/api/custom/meta"), "expanding the editor did not load full template schema");
    const selectCount = await page.locator("#customGroups [data-custom-select]").count();
    assert(selectCount === 19, `template editor should have 19 select dropdowns, got ${selectCount}`);
    const holder = page.locator("#customGroups [data-custom-select]").filter({ has: page.locator('[data-rule="cover.brand"][data-key="issuer_font"]') });
    const trigger = holder.locator("[data-custom-select-trigger]");
    const menu = holder.locator(".rule-picker-menu");
    const menuHidden = async () => menu.evaluate((element) => element.classList.contains("is-hidden"));
    assert(await menuHidden(), "dropdown should initially be closed");
    await trigger.click();
    await page.waitForTimeout(100);
    assert(!(await menuHidden()) && await trigger.getAttribute("aria-expanded") === "true", "dropdown did not open");
    await trigger.click();
    await page.waitForTimeout(100);
    assert(await menuHidden() && await trigger.getAttribute("aria-expanded") === "false", "second click did not close the dropdown");
    await trigger.click();
    await page.waitForTimeout(100);
    await page.locator("#customHeading").click();
    await page.waitForTimeout(100);
    assert(await menuHidden(), "outside click did not close the dropdown");
    await trigger.click();
    await page.waitForTimeout(100);
    await page.keyboard.press("Escape");
    await page.waitForTimeout(100);
    assert(await menuHidden(), "Escape did not close the dropdown");
    await trigger.click();
    await page.waitForTimeout(100);
    const handled = await page.evaluate(() => window.yelvHandleBack && window.yelvHandleBack());
    assert(handled === true && await menuHidden(), "back handler did not close the dropdown");
    // The main rule picker shares the same back-close contract.
    await page.locator(".site-header").scrollIntoViewIfNeeded();
    await page.locator("#rulePickerTrigger").click();
    await page.waitForTimeout(100);
    const rulePickerOpen = await page.evaluate(() => !document.querySelector("#rulePickerMenu").classList.contains("is-hidden"));
    assert(rulePickerOpen, "main rule picker did not open");
    const ruleHandled = await page.evaluate(() => window.yelvHandleBack && window.yelvHandleBack());
    const rulePickerClosed = await page.evaluate(() => document.querySelector("#rulePickerMenu").classList.contains("is-hidden"));
    assert(ruleHandled === true && rulePickerClosed, "back handler did not close the main rule picker");
    // A render-free collapse/expand must preserve unsaved edits.
    await trigger.click();
    await page.waitForTimeout(100);
    await holder.locator('[data-custom-select-option][data-value="幼圆"]').click();
    await page.waitForTimeout(100);
    await page.locator("#customEditorToggle").click();
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(100);
    const preservedValue = await holder.locator(".rule-picker-value").innerText();
    assert(preservedValue === "幼圆", `collapse/expand lost unsaved edit: ${preservedValue}`);
    assert(errors.length === 0, `dropdown page errors: ${errors.join("; ")}`);
    console.log("PASS  template dropdowns: 19 controls, second-click/outside/Escape/back all close; collapsed editor lazy-renders");
    await context.close();
  }

  // 5. Group enable/disable switches.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (error) => errors.push(String(error)));
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(300);
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.locator(`.custom-template-item[data-template-id="${toggleTemplate.id}"]`).click();
    await page.waitForTimeout(180);
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(140);
    const initial = await page.evaluate(() => ({
      groupToggles: document.querySelectorAll("#customGroups .custom-group-toggle").length,
      checksToggle: !!document.querySelector("#customChecksToggle"),
      coverChecked: document.querySelector('.custom-group[data-group="cover"] [data-group-toggle]')?.getAttribute("aria-checked"),
      coverFieldDisabled: document.querySelector('#customGroups input[data-rule="cover.brand"][data-key="heading"]')?.disabled,
    }));
    assert(initial.groupToggles === 6, `expected 6 rule-group switches, got ${initial.groupToggles}`);
    assert(initial.checksToggle && initial.coverChecked === "true" && initial.coverFieldDisabled === false, "initial group switch state is wrong");
    const bodySize = page.locator('[data-rule="body.text_font"][data-key="size_pt"]');
    await bodySize.fill("12.5");
    await page.locator('.custom-group[data-group="cover"] [data-group-toggle]').click();
    await page.waitForTimeout(150);
    const coverOff = await page.evaluate(() => {
      const section = document.querySelector('.custom-group[data-group="cover"]');
      const toggle = section.querySelector("[data-group-toggle]");
      return {
        checked: toggle.getAttribute("aria-checked"), text: toggle.querySelector(".custom-toggle-text").textContent,
        disabledClass: section.classList.contains("is-disabled"),
        fieldDisabled: section.querySelector('input[data-rule="cover.brand"][data-key="heading"]').disabled,
      };
    });
    assert(coverOff.checked === "false" && coverOff.text === "停用" && coverOff.disabledClass && coverOff.fieldDisabled, "cover switch did not disable its fields");
    assert(await bodySize.inputValue() === "12.5", "toggling a group discarded unsaved field edits");
    await page.locator("#customChecksToggle").click();
    await page.waitForTimeout(150);
    const checksOff = await page.evaluate(() => {
      const section = document.querySelector(".custom-checks");
      return {
        checked: document.querySelector("#customChecksToggle").getAttribute("aria-checked"),
        disabledClass: section.classList.contains("is-disabled"),
        addDisabled: document.querySelector("#customAddCheckBtn").disabled,
      };
    });
    assert(checksOff.checked === "false" && checksOff.disabledClass && checksOff.addDisabled, "custom checklist switch did not disable its controls");
    await page.click("#customSaveBtn");
    await page.waitForTimeout(900);
    const meta = await (await fetch(new URL("/api/custom/meta", base))).json();
    const saved = meta.templates.find((item) => item.id === toggleTemplate.id);
    assert(saved && saved.disabled_groups.includes("cover") && saved.disabled_groups.includes("custom_checks"), `disabled groups were not saved: ${JSON.stringify(saved && saved.disabled_groups)}`);
    assert(errors.length === 0, `group toggle page errors: ${errors.join("; ")}`);
    console.log("PASS  group switches: 6 rule groups + checklist, disabled fields, edits preserved, state persisted");
    await context.close();
  }

  // 6. Branded delete-confirmation modal.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const nativeDialogs = [];
    page.on("dialog", async (dialog) => { nativeDialogs.push(dialog.message()); await dialog.dismiss(); });
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(300);
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.locator(`.custom-template-item[data-template-id="${deleteTemplate.id}"]`).click();
    await page.waitForTimeout(180);
    await page.click("#customDeleteBtn");
    await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)", { timeout: 5000 });
    const modal = await page.evaluate(() => ({
      message: document.querySelector("#deleteTemplateMessage").textContent,
      visible: !document.querySelector("#deleteTemplateModal").classList.contains("is-hidden"),
      ariaHidden: document.querySelector("#deleteTemplateModal").getAttribute("aria-hidden"),
      nativeBackdrop: !!document.querySelector("#deleteTemplateModal .confirm-dialog"),
      cancelFocus: document.activeElement === document.querySelector("#deleteTemplateCancelBtn"),
    }));
    assert(modal.visible && modal.ariaHidden === "false" && modal.nativeBackdrop, "delete modal did not open");
    assert(modal.message === `确定删除模板“${deleteTemplate.name}”吗？删除后无法恢复。`, `delete modal message mismatch: ${modal.message}`);
    assert(nativeDialogs.length === 0, `native dialog appeared: ${nativeDialogs.join("; ")}`);
    await page.click("#deleteTemplateCancelBtn");
    await page.waitForTimeout(150);
    const afterCancel = await page.evaluate(() => ({ hidden: document.querySelector("#deleteTemplateModal").classList.contains("is-hidden"), ariaHidden: document.querySelector("#deleteTemplateModal").getAttribute("aria-hidden") }));
    assert(afterCancel.hidden && afterCancel.ariaHidden === "true", "delete modal did not close on cancel");
    const stillThere = (await (await fetch(new URL("/api/custom/meta", base))).json()).templates.some((item) => item.id === deleteTemplate.id);
    assert(stillThere, "template disappeared after cancel");
    await page.click("#customDeleteBtn");
    await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)");
    await page.click("#deleteTemplateConfirmBtn");
    await page.waitForTimeout(900);
    const gone = !(await (await fetch(new URL("/api/custom/meta", base))).json()).templates.some((item) => item.id === deleteTemplate.id);
    assert(gone, "template was not deleted after confirm");
    assert(nativeDialogs.length === 0, `native dialog appeared: ${nativeDialogs.join("; ")}`);
    console.log("PASS  delete confirmation uses branded modal, exact template name message, cancel/confirm work");
    await context.close();
  }

  // 7. Template inference from a formatted DOCX and a legacy DOC.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (error) => errors.push(String(error)));
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(300);
    await page.locator("#custom").scrollIntoViewIfNeeded();
    const inferName = `审计范文模板${stamp}`;
    await page.setInputFiles("#customInferInput", path.resolve(__dirname, "../app/src/main/assets/app/samples/示例论文_一键排版成稿.docx"));
    await page.waitForSelector("#inferModal:not(.is-hidden)", { timeout: 30000 });
    const preview = await page.evaluate(() => ({
      groups: document.querySelectorAll("#inferGroups details").length,
      text: document.querySelector("#inferModal").innerText,
      name: document.querySelector("#inferNameInput").value,
      source: document.querySelector("#inferSource").innerText,
    }));
    assert(preview.groups === 7, `inference preview groups: ${preview.groups}`);
    assert(preview.name.length > 0 && preview.source.includes(".docx"), "inference preview metadata missing");
    assert(preview.text.includes("页面") && preview.text.includes("封面") && preview.text.includes("沿用默认"), "inference preview summary missing groups/default note");
    await page.fill("#inferNameInput", inferName);
    await page.click("#inferCreateActiveBtn");
    await page.waitForFunction((name) => [...document.querySelectorAll("#customTemplateList strong")].some((item) => item.textContent === name), inferName, { timeout: 30000 });
    const meta = await (await fetch(new URL("/api/custom/meta", base))).json();
    const createdTemplate = meta.templates.find((item) => item.name === inferName);
    assert(createdTemplate && meta.active === createdTemplate.id, "inferred template was not created and activated");
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.setInputFiles("#customInferInput", path.resolve(__dirname, "../app/src/main/assets/app/samples/示例论文_旧版原稿.doc"));
    await page.waitForSelector("#inferModal:not(.is-hidden)", { timeout: 60000 });
    const legacyPreview = await page.evaluate(() => ({
      source: document.querySelector("#inferSource").innerText,
      groups: document.querySelectorAll("#inferGroups details").length,
      error: document.querySelector("#inferError").classList.contains("is-hidden") ? "" : document.querySelector("#inferError").innerText,
    }));
    assert(!legacyPreview.error && legacyPreview.groups === 7, `legacy .doc inference failed: ${legacyPreview.error || legacyPreview.groups}`);
    assert(legacyPreview.source.includes("已由 .doc 转换识别"), `legacy .doc source metadata missing: ${legacyPreview.source}`);
    await page.click("#inferCancelBtn");
    await page.waitForTimeout(200);
    assert(await page.locator("#inferModal").getAttribute("aria-hidden") === "true", "inference modal did not close");
    assert(errors.length === 0, `inference page errors: ${errors.join("; ")}`);
    console.log("PASS  template inference previews DOCX and DOC, creates and activates a template");
    await context.close();
  }

  // 8. Editor starts collapsed; duplicate/import/reset use the branded dialog; animations are present.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const errors = [];
    const nativeDialogs = [];
    page.on("pageerror", (error) => errors.push(String(error)));
    page.on("dialog", async (dialog) => { nativeDialogs.push(dialog.message()); await dialog.dismiss(); });
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(300);
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.locator(`.custom-template-item[data-template-id="${actionTemplate.id}"]`).click();
    await page.waitForTimeout(180);
    const collapsed = await page.evaluate(() => ({
      collapsed: document.querySelector("#customEditorBody").classList.contains("is-collapsed"),
      display: getComputedStyle(document.querySelector("#customEditorBody")).display,
      expanded: document.querySelector("#customEditorToggle").getAttribute("aria-expanded"),
      toggleText: document.querySelector("#customEditorToggleText").textContent,
      summary: document.querySelector("#customEditorSummary").textContent,
    }));
    assert(collapsed.collapsed && collapsed.display === "none" && collapsed.expanded === "false" && collapsed.toggleText === "展开编辑", `editor should start collapsed: ${JSON.stringify(collapsed)}`);
    assert(collapsed.summary.includes(actionTemplate.name), `collapsed editor summary missing template name: ${collapsed.summary}`);
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(120);
    const expanded = await page.evaluate(() => ({
      collapsed: document.querySelector("#customEditorBody").classList.contains("is-collapsed"),
      expanded: document.querySelector("#customEditorToggle").getAttribute("aria-expanded"),
      toggleText: document.querySelector("#customEditorToggleText").textContent,
    }));
    assert(!expanded.collapsed && expanded.expanded === "true" && expanded.toggleText === "收起编辑", `editor did not expand: ${JSON.stringify(expanded)}`);
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(120);
    assert(await page.evaluate(() => document.querySelector("#customEditorBody").classList.contains("is-collapsed")), "editor did not collapse again");

    // Duplicate: branded confirmation, copy button is primary (not destructive).
    await page.click("#customDuplicateBtn");
    await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)");
    const duplicateModal = await page.evaluate(() => ({
      title: document.querySelector("#deleteTemplateTitle").textContent,
      message: document.querySelector("#deleteTemplateMessage").textContent,
      confirmClass: document.querySelector("#deleteTemplateConfirmBtn").className,
      backdropAnimation: getComputedStyle(document.querySelector("#deleteTemplateModal")).animationName,
      dialogAnimation: getComputedStyle(document.querySelector("#deleteTemplateModal .confirm-dialog")).animationName,
    }));
    assert(duplicateModal.title === "复制模板" && duplicateModal.message === `确定复制模板“${actionTemplate.name}”吗？复制后会生成一个副本。`, `duplicate modal text mismatch: ${JSON.stringify(duplicateModal)}`);
    assert(duplicateModal.confirmClass.includes("confirm-primary") && !duplicateModal.confirmClass.includes("destructive"), `duplicate confirm button style mismatch: ${duplicateModal.confirmClass}`);
    assert(duplicateModal.backdropAnimation === "confirmFade" && duplicateModal.dialogAnimation === "confirmRise", `confirm animation missing: ${JSON.stringify(duplicateModal)}`);
    await page.click("#deleteTemplateCancelBtn");
    await page.waitForTimeout(120);
    const beforeCount = (await (await fetch(new URL("/api/custom/meta", base))).json()).templates.length;
    await page.click("#customDuplicateBtn");
    await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)");
    await page.click("#deleteTemplateConfirmBtn");
    await page.waitForTimeout(1000);
    const afterDuplicate = await (await fetch(new URL("/api/custom/meta", base))).json();
    assert(afterDuplicate.templates.length === beforeCount + 1, "duplicate confirmation did not create a template copy");
    // Select the source template again; editor collapses by default.
    await page.locator(`.custom-template-item[data-template-id="${actionTemplate.id}"]`).click();
    await page.waitForTimeout(180);
    assert(await page.evaluate(() => document.querySelector("#customEditorBody").classList.contains("is-collapsed")), "editor should collapse after switching template");
    assert(await page.evaluate(() => document.querySelector("#customGroups").children.length === 0), "switching template while collapsed should clear old editor fields");

    // Reset: branded dialog; dirty note appears when there are unsaved edits.
    await page.click("#customResetBtn");
    await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)");
    const resetModal = await page.evaluate(() => ({
      title: document.querySelector("#deleteTemplateTitle").textContent,
      message: document.querySelector("#deleteTemplateMessage").textContent,
      confirmClass: document.querySelector("#deleteTemplateConfirmBtn").className,
    }));
    assert(resetModal.title === "恢复默认" && resetModal.message === `确定把“${actionTemplate.name}”恢复为内置默认吗？这会把覆盖参数和自定义检查项全部清空。`, `reset modal text mismatch: ${JSON.stringify(resetModal)}`);
    assert(resetModal.confirmClass.includes("destructive"), "reset confirm should be destructive");
    await page.click("#deleteTemplateCancelBtn");
    await page.waitForTimeout(120);

    // Import with unsaved edits: branded warning dialog, no browser confirm.
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(120);
    const size = page.locator('[data-rule="body.text_font"][data-key="size_pt"]');
    await size.fill("12.5");
    await page.click("#customImportBtn");
    await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)");
    const importModal = await page.evaluate(() => ({
      title: document.querySelector("#deleteTemplateTitle").textContent,
      message: document.querySelector("#deleteTemplateMessage").textContent,
      confirmClass: document.querySelector("#deleteTemplateConfirmBtn").className,
    }));
    assert(importModal.title === "导入规则包" && importModal.message === "当前模板有未保存的修改，导入规则包后将丢失。仍要继续吗？", `import modal text mismatch: ${JSON.stringify(importModal)}`);
    assert(importModal.confirmClass.includes("destructive"), "import warning confirm should be destructive");
    await page.click("#deleteTemplateCancelBtn");
    await page.waitForTimeout(120);
    // Reset with unsaved edits shows the extra note and still works.
    await page.click("#customResetBtn");
    await page.waitForSelector("#deleteTemplateModal:not(.is-hidden)");
    const resetNote = await page.evaluate(() => ({
      note: document.querySelector("#deleteTemplateNote").textContent,
      noteHidden: document.querySelector("#deleteTemplateNote").classList.contains("is-hidden"),
    }));
    assert(!resetNote.noteHidden && resetNote.note === "当前未保存的修改也会一并丢失。", `reset dirty note mismatch: ${JSON.stringify(resetNote)}`);
    await page.click("#deleteTemplateConfirmBtn");
    await page.waitForTimeout(1000);
    assert(nativeDialogs.length === 0, `native dialog appeared during custom actions: ${nativeDialogs.join("; ")}`);
    assert(errors.length === 0, `action dialog page errors: ${errors.join("; ")}`);
    console.log("PASS  editor defaults collapsed, duplicate/import/reset use branded dialogs with animations, no native confirms");
    await context.close();
  }

  // 8b. Export rules package: progress changes to a finished state.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, acceptDownloads: true });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (error) => errors.push(String(error)));
    page.on("download", async (download) => { try { await download.cancel(); } catch (_error) { /* download may already be finished */ } });
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(300);
    await page.locator("#custom").scrollIntoViewIfNeeded();
    await page.locator(`.custom-template-item[data-template-id="${shortTemplate.id}"]`).click();
    await page.waitForTimeout(160);
    await page.locator("#customEditorToggle").click();
    await page.waitForTimeout(140);
    await page.locator("#customExportBtn").click();
    await page.waitForTimeout(220);
    const progress = await page.evaluate(() => {
      const node = document.querySelector("#customFeedback");
      return { text: node.textContent.trim(), className: node.className };
    });
    assert(progress.text === `正在导出“${shortTemplate.name}”规则包…` && progress.className.includes("is-success"), `export progress feedback mismatch: ${JSON.stringify(progress)}`);
    await page.evaluate((id) => window.yelvDownloadFinished(`/api/custom/export/${id}`, true), shortTemplate.id);
    await page.waitForTimeout(120);
    const finished = await page.evaluate(() => {
      const node = document.querySelector("#customFeedback");
      return { text: node.textContent.trim(), className: node.className };
    });
    assert(finished.text === `已导出“${shortTemplate.name}”规则包。` && finished.className.includes("is-success"), `export finished feedback mismatch: ${JSON.stringify(finished)}`);
    await page.locator("#customExportBtn").click();
    await page.waitForTimeout(220);
    const progressAgain = await page.locator("#customFeedback").innerText();
    assert(progressAgain === `正在导出“${shortTemplate.name}”规则包…`, `second export progress mismatch: ${progressAgain}`);
    await page.evaluate((id) => window.yelvDownloadFinished(`/api/custom/export/${id}`, false), shortTemplate.id);
    await page.waitForTimeout(120);
    const failed = await page.evaluate(() => {
      const node = document.querySelector("#customFeedback");
      return { text: node.textContent.trim(), className: node.className };
    });
    assert(failed.text === "规则包导出失败，请稍后重试。" && failed.className.includes("is-error"), `export failure feedback mismatch: ${JSON.stringify(failed)}`);
    assert(errors.length === 0, `export feedback page errors: ${errors.join("; ")}`);
    console.log("PASS  export rules package switches feedback from in-progress to finished/failure");
    await context.close();
  }

  // 9. License page, back navigation, and reduced-motion behavior.
  {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (error) => errors.push(String(error)));
    await page.goto(base, { waitUntil: "networkidle" });
    await page.waitForTimeout(300);
    const licenseLink = page.locator('.footer-copyright a[href="/license"]');
    await licenseLink.scrollIntoViewIfNeeded();
    await licenseLink.click();
    await page.waitForURL((url) => url.pathname === "/license", { timeout: 15000 });
    await page.waitForTimeout(350);
    const licensePage = await page.evaluate(() => ({
      heading: document.querySelector("#licenseHeading")?.textContent || "",
      text: document.querySelector("#licenseText")?.textContent || "",
      back: !!document.querySelector("#licenseBack"),
      copyright: document.querySelector(".rb-copyright")?.textContent || "",
    }));
    assert(licensePage.heading === "MIT License" && licensePage.text.includes("Permission is hereby granted") && licensePage.text.includes("Xiaochen (晓尘)"), `license page content missing: ${JSON.stringify(licensePage)}`);
    assert(licensePage.back && licensePage.copyright.includes("Xiaochen（晓尘）"), "license back/copyright missing");
    const licenseAnimation = await page.evaluate(() => {
      document.documentElement.classList.add("pt-enter-forward");
      const name = getComputedStyle(document.querySelector("main")).animationName;
      document.documentElement.classList.remove("pt-enter-forward");
      return name;
    });
    assert(licenseAnimation === "ptEnterForward", `page transition CSS not applied: ${licenseAnimation}`);
    await page.click("#licenseBack");
    await page.waitForURL((url) => url.pathname === "/", { timeout: 15000 });
    await page.waitForTimeout(350);
    assert(await page.locator('.footer-copyright a[href="/license"]').count() === 1, "home footer license link missing after back");
    assert(errors.length === 0, `license page errors: ${errors.join("; ")}`);
    await context.close();

    const reduced = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, reducedMotion: "reduce" });
    const reducedPage = await reduced.newPage();
    await reducedPage.goto(base, { waitUntil: "networkidle" });
    await reducedPage.waitForTimeout(250);
    const reducedStyle = await reducedPage.evaluate(() => ({
      main: getComputedStyle(document.querySelector("main")).animationName,
      classes: document.documentElement.className,
    }));
    assert(reducedStyle.main === "none" && !reducedStyle.classes.includes("pt-"), `reduced-motion animation still active: ${JSON.stringify(reducedStyle)}`);
    await reducedPage.locator('.custom-note a[href="/rules"]').click();
    await reducedPage.waitForURL((url) => url.pathname === "/rules", { timeout: 15000 });
    await reducedPage.waitForTimeout(250);
    const reducedRules = await reducedPage.evaluate(() => ({
      animation: getComputedStyle(document.querySelector("main")).animationName,
      classes: document.documentElement.className,
    }));
    assert(reducedRules.animation === "none" && !reducedRules.classes.includes("pt-"), `reduced-motion rules transition still active: ${JSON.stringify(reducedRules)}`);
    await reduced.close();
    console.log("PASS  license page uses unified transitions, back works, reduced-motion disables page motion");
  }

  await cleanupAuditTemplates();
  await browser.close();
  console.log("ALL UI PASS");
})().catch((error) => {
  console.error("FAIL", error.message);
  process.exit(1);
});
