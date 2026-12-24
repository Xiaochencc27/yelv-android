(() => {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const SPECIMENS = {
    page: "A4 · 210 × 297 mm · 页脚居中",
    typography: "宋体 / Times New Roman / 黑色",
    cover: "校徽题字 · 本科生毕业论文",
    toc: "目　　录 ········ 1",
    front: "摘要：小四黑体 · 五号宋体",
    body: "一、绪论　固定值 20 磅",
    tables: "三线表 · 五号宋体 · 单位居右",
    figures: "图名在图下 · 居中 · 五号宋体",
    back: "五号宋体 · 部分条目需核对",
    checks: "不少于 8000 字 · 引用对应",
    custom: "我的模板 · 规则覆盖 · 自定义检查清单"
  };
  const AUTOMATION = {
    automatic: { label: "自动", cls: "is-auto" },
    validate: { label: "校验", cls: "is-validate" },
    manual: { label: "人工", cls: "is-manual" }
  };
  const state = { ruleset: null, activeId: null };

  function escapeHtml(value) {
    return String(value == null ? "" : value).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
  }

  function setToggleLabel(allOpen) {
    const button = $("rbToggleAll");
    if (!button) return;
    button.textContent = allOpen ? "收起全部规则" : "展开全部规则";
    button.setAttribute("aria-expanded", String(allOpen));
  }

  function syncToggleLabel() {
    const details = Array.from($("rbRules").querySelectorAll("details"));
    setToggleLabel(details.length > 0 && details.every((item) => item.open));
  }

  function renderPanel() {
    const ruleset = state.ruleset;
    if (!ruleset) return;
    const cat = ruleset.categories.find((item) => item.id === state.activeId) || ruleset.categories[0];
    if (!cat) return;
    state.activeId = cat.id;
    const rules = ruleset.rules.filter((rule) => rule.category === cat.id);
    const auto = rules.filter((rule) => ["automatic", "validate"].includes(rule.automation)).length;
    $("rbPanelIndex").textContent = `板块 ${cat.index}`;
    $("rbPanelTitle").textContent = cat.name;
    $("rbPanelSpecimen").textContent = SPECIMENS[cat.id] || "";
    $("rbPanelCount").textContent = `${rules.length} 条规则`;
    $("rbPanelAuto").textContent = auto === rules.length ? "均可自动" : `${auto} 项可自动`;
    $("rbPanelSummary").textContent = `共 ${rules.length} 条 · ${auto} 项可自动执行或校验 · ${rules.length - auto} 项需人工判断`;
    $("rbPanel").setAttribute("aria-labelledby", `rb-tab-${cat.id}`);
    $("rbRules").innerHTML = rules.map((rule) => {
      const tag = AUTOMATION[rule.automation] || { label: "规则", cls: "" };
      return `<details class="rb-rule">
        <summary><span class="rb-rule-title">${escapeHtml(rule.title)}</span><span class="rb-rule-tag ${tag.cls}">${escapeHtml(tag.label)}</span></summary>
        <p>${escapeHtml(rule.statement)}</p>
      </details>`;
    }).join("") || '<p class="rb-loading">这个板块暂时没有规则。</p>';
    setToggleLabel(false);
    document.querySelectorAll(".rb-cat").forEach((button) => {
      const active = button.dataset.cat === cat.id;
      button.classList.toggle("is-active", active);
      button.setAttribute("aria-selected", String(active));
      button.tabIndex = active ? 0 : -1;
    });
  }

  function render(ruleset) {
    state.ruleset = ruleset;
    state.activeId = ruleset.categories[0] ? ruleset.categories[0].id : null;
    $("rbTotal").textContent = ruleset.total;
    $("rbAuto").textContent = ruleset.categories.reduce((sum, cat) => sum + cat.automatic, 0);
    $("rbCats").textContent = ruleset.categories.length;
    $("rbVersion").textContent = ruleset.version;
    $("rbCategories").innerHTML = ruleset.categories.map((cat) => `<button type="button" class="rb-cat" role="tab" id="rb-tab-${escapeHtml(cat.id)}" aria-controls="rbPanel" aria-selected="false" data-cat="${escapeHtml(cat.id)}">
      <span class="rb-cat-index">${escapeHtml(cat.index)}</span><strong>${escapeHtml(cat.name)}</strong><small>${cat.count} 条</small>
    </button>`).join("");
    $("rbCategories").addEventListener("click", (event) => {
      const button = event.target.closest("[data-cat]");
      if (!button) return;
      state.activeId = button.dataset.cat;
      renderPanel();
    });
    $("rbRules").addEventListener("toggle", () => syncToggleLabel(), true);
    $("rbToggleAll").addEventListener("click", () => {
      const details = Array.from($("rbRules").querySelectorAll("details"));
      const allOpen = details.length > 0 && details.every((item) => item.open);
      details.forEach((item) => { item.open = !allOpen; });
      setToggleLabel(!allOpen);
    });
    renderPanel();
  }

  async function load() {
    try {
      const response = await fetch("/api/rules", { headers: { Accept: "application/json" } });
      const payload = await response.json();
      if (!response.ok || !payload.ok) throw new Error((payload && payload.error && payload.error.message) || "规则集暂时无法加载");
      render(payload.ruleset);
    } catch (error) {
      $("rbRules").innerHTML = `<p class="rb-load-error">${escapeHtml(error.message || "规则集暂时无法加载，请返回后重试。")}</p>`;
      $("rbPanelTitle").textContent = "规则集加载失败";
      $("rbPanelSpecimen").textContent = "";
      $("rbPanelCount").textContent = "";
      $("rbPanelAuto").textContent = "";
    }
  }

  document.querySelectorAll('#rbBack, a.rb-brand[href="/"]').forEach((link) => {
    link.addEventListener("click", (event) => {
      try {
        if (window.history.length > 1 && document.referrer && new URL(document.referrer).origin === window.location.origin) {
          event.preventDefault();
          window.history.back();
        }
      } catch (_error) { /* 使用 href="/" 返回 */ }
    });
  });

  load();
})();
