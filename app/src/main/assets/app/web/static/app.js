(() => {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const els = {
    dropzone: $("dropzone"), fileInput: $("fileInput"), fileCard: $("fileCard"), fileName: $("fileName"), fileMeta: $("fileMeta"),
    removeFile: $("removeFile"), errorBox: $("errorBox"), errorTitle: $("errorTitle"), errorMessage: $("errorMessage"),
    formatBtn: $("formatBtn"), formatBtnText: $("formatBtnText"), progressBox: $("progressBox"), progressText: $("progressText"),
    progressTitle: $("progressTitle"), uploadControls: $("uploadControls"), resultPanel: $("resultPanel"), resultFileName: $("resultFileName"),
    resultApplied: $("resultApplied"), resultManual: $("resultManual"), resultSuggestions: $("resultSuggestions"), downloadLink: $("downloadLink"), restartBtn: $("restartBtn"),
    jumpReport: $("jumpReport"), toast: $("toast"), downloadLabel: $("downloadLabel"),
    coverCurrentName: $("coverCurrentName"), coverUploadBtn: $("coverUploadBtn"), coverInput: $("coverInput"), coverResetBtn: $("coverResetBtn"),
    desktopPrefs: $("desktopPrefs"), changeDirBtn: $("changeDirBtn"), exportDirText: $("exportDirText"),
    prefSaved: $("prefSaved"), localNoteText: $("localNoteText"), underHintText: $("underHintText"),
    exportResult: $("exportResult"), exportResultTitle: $("exportResultTitle"), exportSavedPath: $("exportSavedPath"), exportWarning: $("exportWarning"), openFolderBtn: $("openFolderBtn"),
    rulesetVersion: $("rulesetVersion"),
    report: $("report"), reportApplied: $("reportApplied"), reportManual: $("reportManual"), reportClearance: $("reportClearance"),
    reportDocTitle: $("reportDocTitle"), reportByline: $("reportByline"), reportFileName: $("reportFileName"), statGrid: $("statGrid"),
    appliedGroups: $("appliedGroups"), appliedCountPill: $("appliedCountPill"), manualList: $("manualList"), manualCountPill: $("manualCountPill"),
    suggestionsPanel: $("suggestionsPanel"), suggestionsList: $("suggestionsList"), suggestionsCountPill: $("suggestionsCountPill"),
    reportRulesVersion: $("reportRulesVersion"), reportTimestamp: $("reportTimestamp"), reportRulesTotal: $("reportRulesTotal"),
    rulePickerTrigger: $("rulePickerTrigger"), rulePickerValue: $("rulePickerValue"), rulePickerMenu: $("rulePickerMenu"), rulePicker: $("rulePicker"), reportRuleProfile: $("reportRuleProfile"),
    customTemplateList: $("customTemplateList"), customTemplateCount: $("customTemplateCount"), customEditor: $("customEditor"), customEmpty: $("customEmpty"),
    customEditorToggle: $("customEditorToggle"), customEditorBody: $("customEditorBody"), customEditorSummary: $("customEditorSummary"), customEditorToggleText: $("customEditorToggleText"),
    customNameInput: $("customNameInput"), customGroups: $("customGroups"), customCheckList: $("customCheckList"), customCheckEmpty: null,
    customNewBtn: $("customNewBtn"), customEmptyNewBtn: $("customEmptyNewBtn"), customDuplicateBtn: $("customDuplicateBtn"), customDeleteBtn: $("customDeleteBtn"),
    customImportBtn: $("customImportBtn"), customImportInput: $("customImportInput"), customResetBtn: $("customResetBtn"),
    customSaveBtn: $("customSaveBtn"), customExportBtn: $("customExportBtn"), customActivateBtn: $("customActivateBtn"), customActiveBadge: $("customActiveBadge"),
    customAddCheckBtn: $("customAddCheckBtn"), customChecksToggle: $("customChecksToggle"), customFeedback: $("customFeedback"),
    customInferBtn: $("customInferBtn"), customInferInput: $("customInferInput"),
    layoutTemplateList: $("layoutTemplateList"), layoutTemplateCount: $("layoutTemplateCount"), layoutImportBtn: $("layoutImportBtn"), layoutImportInput: $("layoutImportInput"), layoutDeleteBtn: $("layoutDeleteBtn"),
    inferModal: $("inferModal"), inferSource: $("inferSource"), inferSummary: $("inferSummary"), inferGroups: $("inferGroups"), inferWarnings: $("inferWarnings"),
    inferNameInput: $("inferNameInput"), inferError: $("inferError"), inferCancelBtn: $("inferCancelBtn"), inferCloseBtn: $("inferCloseBtn"),
    inferCreateBtn: $("inferCreateBtn"), inferCreateActiveBtn: $("inferCreateActiveBtn"),
    deleteTemplateModal: $("deleteTemplateModal"), deleteTemplateMessage: $("deleteTemplateMessage"), deleteTemplateNote: $("deleteTemplateNote"),
    confirmTemplateMark: $("confirmTemplateMark"), confirmTemplateKicker: $("confirmTemplateKicker"), deleteTemplateTitle: $("deleteTemplateTitle"),
    deleteTemplateCancelBtn: $("deleteTemplateCancelBtn"), deleteTemplateConfirmBtn: $("deleteTemplateConfirmBtn")
  };

  const state = { file: null, busy: false, result: null, rules: null, stageTimer: null, toastTimer: null, desktop: false, desktopInfo: null, exporting: false, cover: null, coverBusy: false, customMeta: null, customSelected: null, customBusy: false, customDirty: false, editorExpanded: false, editorRenderedTemplateId: null, exportingTemplateNames: {}, inferResult: null, inferBusy: false, layoutMeta: null, layoutBusy: false };
  const MAX_BYTES = 25 * 1024 * 1024;
  let actionConfirmResolver = null;
  let actionConfirmPreviousFocus = null;
  const reduceMotion = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;


  const PROGRESS_MESSAGES = [
    "正在读取文档结构与原稿样式…",
    "正在识别标题层级、摘要、图表与文献…",
    "正在应用内置版式规则并生成三线表…",
    "正在编排封面、目录并校核真实页码…"
  ];
  const LAYOUT_PROGRESS_MESSAGES = [
    "正在读取版式模板与原稿…",
    "正在匹配实验栏目与原稿内容…",
    "正在填充表格、封面与栏目…",
    "正在生成套版后的 DOCX…"
  ];

  function escapeHtml(value) {
    return String(value == null ? "" : value).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
  }

  function formatBytes(bytes) {
    if (!Number.isFinite(bytes)) return "";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(bytes < 10240 ? 1 : 0)} KB`;
    return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
  }

  function formatInteger(value) {
    return new Intl.NumberFormat("zh-CN").format(Number(value) || 0);
  }

  function showToast(message) {
    clearTimeout(state.toastTimer);
    els.toast.textContent = message;
    els.toast.classList.remove("is-hidden");
    state.toastTimer = setTimeout(() => els.toast.classList.add("is-hidden"), 3600);
  }

  function renderCoverSummary(cover) {
    const active = Boolean(cover && cover.active);
    if (els.coverCurrentName) {
      els.coverCurrentName.textContent = active ? cover.filename : "内置封面（本科生毕业论文）";
      els.coverCurrentName.title = active
        ? `${cover.filename} · 已识别 ${cover.fields_count || 0} 个信息栏：${(cover.fields || []).join("、")}`
        : "内置封面（本科生毕业论文）";
    }
    if (els.coverResetBtn) els.coverResetBtn.classList.toggle("is-hidden", !active);
  }

  async function loadCoverSummary() {
    try {
      const response = await fetch("/api/cover/summary", { headers: { Accept: "application/json" } });
      const data = await response.json();
      if (response.ok && data && data.ok) {
        state.cover = data.cover;
        renderCoverSummary(data.cover);
      }
    } catch (_error) { /* keep the built-in cover label */ }
  }

  async function uploadCoverTemplate(file) {
    if (!file || state.coverBusy) return;
    if (!/\.(docx|doc)$/i.test(file.name)) {
      showToast("请选择 .docx 或 .doc 封面模板");
      return;
    }
    if (file.size > MAX_BYTES) {
      showToast("封面模板超过 25 MB 上限");
      return;
    }
    state.coverBusy = true;
    if (els.coverUploadBtn) {
      els.coverUploadBtn.disabled = true;
      if (els.coverCurrentName) els.coverCurrentName.textContent = "正在识别封面模板…";
    }
    try {
      const formData = new FormData();
      formData.append("file", file, file.name);
      const response = await fetch("/api/cover/upload", { method: "POST", body: formData, headers: { Accept: "application/json" } });
      let data = null;
      try { data = await response.json(); } catch (_parseError) { /* handled below */ }
      if (!response.ok || !data || !data.ok) {
        throw new Error(data && data.error && data.error.message ? data.error.message : "封面模板识别失败，请确认 Word 文档包含封面信息栏。");
      }
      state.cover = data.cover;
      renderCoverSummary(data.cover);
      showToast(`封面模板已识别并保存：${data.cover.filename}（${data.cover.fields_count} 个信息栏）`);
    } catch (error) {
      showToast(error.message || "封面模板识别失败");
    } finally {
      state.coverBusy = false;
      if (els.coverUploadBtn) els.coverUploadBtn.disabled = false;
      renderCoverSummary(state.cover);
      if (els.coverInput) els.coverInput.value = "";
    }
  }

  async function resetCoverTemplate() {
    if (state.coverBusy) return;
    state.coverBusy = true;
    if (els.coverResetBtn) els.coverResetBtn.disabled = true;
    try {
      const response = await fetch("/api/cover/reset", { method: "POST", headers: { Accept: "application/json" } });
      const data = await response.json();
      if (!response.ok || !data || !data.ok) throw new Error(data && data.error && data.error.message ? data.error.message : "恢复内置封面失败");
      state.cover = data.cover;
      renderCoverSummary(data.cover);
      showToast("已恢复内置封面");
    } catch (error) {
      showToast(error.message || "恢复内置封面失败");
    } finally {
      state.coverBusy = false;
      if (els.coverResetBtn) els.coverResetBtn.disabled = false;
    }
  }

  function showError(message, title = "没能完成排版") {
    els.errorTitle.textContent = title;
    els.errorMessage.textContent = message;
    els.errorBox.classList.remove("is-hidden");
  }

  function clearError() {
    els.errorBox.classList.add("is-hidden");
  }

  function stopProgress() {
    clearInterval(state.stageTimer);
    state.stageTimer = null;
  }

  function layoutIsActive() {
    return Boolean(state.layoutMeta && state.layoutMeta.active);
  }

  function formatIdleText() {
    return layoutIsActive() ? "套用版式" : "一键排版";
  }

  function refreshFormatIdleLabel() {
    if (!state.busy) els.formatBtnText.textContent = formatIdleText();
  }

  function setBusy(busy) {
    state.busy = busy;
    document.getElementById("workspace").classList.toggle("format-busy", busy);
    els.formatBtn.classList.toggle("is-loading", busy);
    els.formatBtnText.textContent = busy ? (layoutIsActive() ? "正在套版…" : "正在排版…") : formatIdleText();
    els.formatBtn.disabled = busy || !state.file;
    els.removeFile.disabled = busy;
    if (busy) {
      clearError();
      els.progressBox.classList.remove("is-hidden");
      els.progressTitle.textContent = layoutIsActive() ? "正在套用版式" : "正在排版";
      const messages = layoutIsActive() ? LAYOUT_PROGRESS_MESSAGES : PROGRESS_MESSAGES;
      let stage = 0;
      els.progressText.textContent = messages[0];
      stopProgress();
      state.stageTimer = setInterval(() => {
        stage = Math.min(stage + 1, messages.length - 1);
        els.progressText.textContent = messages[stage];
      }, 1250);
    } else {
      stopProgress();
      els.progressBox.classList.add("is-hidden");
    }
  }

  function clearFileOnly() {
    state.file = null;
    if (els.fileInput) els.fileInput.value = "";
    els.fileCard.classList.add("is-hidden");
    els.dropzone.classList.remove("is-hidden", "is-dragover");
    els.formatBtn.disabled = true;
    els.fileName.textContent = "";
    els.fileMeta.textContent = "";
    clearError();
  }

  function validateFile(file) {
    if (!file) return "没有读取到文件，请重新选择。";
    if (!/\.(docx|doc)$/i.test(file.name)) return "仅支持 .docx 与旧版 .doc 两种 Word 文档。为保护原文件，其他格式不会被读取或修改。";
    if (file.size === 0) return "这个文件是空的，请选择包含论文内容的 Word 文档。";
    if (file.size > MAX_BYTES) return "文件超过 25 MB 上限，请压缩文档中的图片或拆分后再上传。";
    return null;
  }

  async function readJson(response) {
    try { return await response.json(); } catch (_error) { return null; }
  }

  function updateDesktopControls(info) {
    state.desktop = Boolean(info && info.desktop);
    if (!state.desktop) return;
    state.desktopInfo = info;
    els.exportDirText.textContent = info.export_dir || "";
    els.changeDirBtn.title = `当前导出文件夹：${info.export_dir || ""}（点击更改）`;
    refreshExportButtonLabel();
  }

  function refreshExportButtonLabel() {
    if (!state.desktop) return;
    els.downloadLabel.innerHTML = '导出 Word 成稿到文件夹 <small>.docx</small>';
  }

  async function initDesktop() {
    try {
      const response = await fetch("/api/desktop/info", { headers: { Accept: "application/json" } });
      const info = await response.json();
      if (!response.ok || !info.ok || !info.desktop) return;
      els.desktopPrefs.classList.remove("is-hidden");
      els.localNoteText.textContent = "本地桌面版 · 文档不出本机";
      els.underHintText.textContent = "成稿将直接导出到你选择的文件夹；原稿不会被修改，临时文件保存在应用数据目录。";
      updateDesktopControls(info);
      // Keep the page in sync when the folder is changed from the native control window.
      window.setInterval(async () => {
        if (state.busy || state.exporting) return;
        try {
          const latest = await (await fetch("/api/desktop/info", { headers: { Accept: "application/json" } })).json();
          if (latest.ok && latest.desktop) updateDesktopControls(latest);
        } catch (_error) { /* local service may be shutting down */ }
      }, 2200);
    } catch (_error) { /* browser/development mode */ }
  }

  els.changeDirBtn.addEventListener("click", async () => {
    if (!state.desktop || state.busy || state.exporting) return;
    const oldHtml = els.changeDirBtn.innerHTML;
    els.changeDirBtn.disabled = true;
    els.changeDirBtn.innerHTML = '<span class="folder-label">请在桌面弹窗中选择文件夹…</span>';
    try {
      const response = await fetch("/api/desktop/choose-folder", { method: "POST", headers: { Accept: "application/json" } });
      const data = await readJson(response);
      if (!response.ok || !data || !data.ok) throw new Error((data && data.error && data.error.message) || "无法更改导出文件夹");
      els.changeDirBtn.innerHTML = oldHtml;
      els.changeDirBtn.disabled = false;
      if (data.cancelled) { showToast("已取消更改，导出文件夹保持不变。"); return; }
      updateDesktopControls(data);
      els.prefSaved.innerHTML = '<i aria-hidden="true"></i>已保存到本机配置';
      els.exportResult.classList.add("is-hidden");
      showToast("导出文件夹已更新。");
    } catch (error) {
      els.changeDirBtn.innerHTML = oldHtml;
      els.changeDirBtn.disabled = false;
      showToast(error.message || "无法更改导出文件夹，请重试。");
    }
  });
  els.openFolderBtn.addEventListener("click", async () => {
    if (els.openFolderBtn.dataset.action === "retry") return;
    try {
      const response = await fetch("/api/desktop/open-folder", { method: "POST", headers: { Accept: "application/json" } });
      const data = await readJson(response);
      if (!response.ok || !data || !data.ok) showToast((data && data.error && data.error.message) || "无法打开导出文件夹。");
    } catch (_error) { showToast("无法连接本机服务来打开文件夹。"); }
  });

  function selectFile(file) {
    if (state.busy) return;
    const problem = validateFile(file);
    if (problem) {
      if (state.file || !els.fileCard.classList.contains("is-hidden")) clearFileOnly();
      else { els.fileInput.value = ""; els.formatBtn.disabled = true; }
      showError(problem, "这个文件暂时不能排版");
      return;
    }
    state.file = file;
    clearError();
    els.fileName.textContent = file.name;
    els.fileMeta.textContent = `${formatBytes(file.size)} · 原稿已就绪，点击下方按钮开始`;
    els.fileCard.classList.remove("is-hidden");
    els.dropzone.classList.add("is-hidden");
    els.formatBtn.disabled = false;
  }

  function handleFiles(files) {
    if (!files || !files.length) return;
    selectFile(files[0]);
  }

  // ---------- upload controls ----------
  els.dropzone.addEventListener("click", () => { if (!state.busy) els.fileInput.click(); });
  els.dropzone.addEventListener("keydown", (event) => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      if (!state.busy) els.fileInput.click();
    }
  });
  els.fileInput.addEventListener("change", () => {
    const file = els.fileInput.files && els.fileInput.files[0];
    handleFiles(els.fileInput.files);
    if (file) els.fileInput.value = "";
  });
  els.removeFile.addEventListener("click", () => {
    if (state.busy) return;
    clearFileOnly();
    els.dropzone.focus();
  });
  ["dragenter", "dragover"].forEach((type) => {
    els.dropzone.addEventListener(type, (event) => {
      event.preventDefault();
      if (!state.busy) els.dropzone.classList.add("is-dragover");
    });
  });
  ["dragleave", "dragend"].forEach((type) => {
    els.dropzone.addEventListener(type, (event) => {
      event.preventDefault();
      if (type === "dragleave" && event.relatedTarget && els.dropzone.contains(event.relatedTarget)) return;
      els.dropzone.classList.remove("is-dragover");
    });
  });
  els.dropzone.addEventListener("drop", (event) => {
    event.preventDefault();
    els.dropzone.classList.remove("is-dragover");
    if (event.dataTransfer && event.dataTransfer.files) handleFiles(event.dataTransfer.files);
  });
  window.addEventListener("dragover", (event) => event.preventDefault());
  window.addEventListener("drop", (event) => event.preventDefault());

  els.formatBtn.addEventListener("click", async () => {
    if (state.busy || !state.file) return;
    if (layoutIsActive() && !/\.docx?$/i.test(state.file.name)) {
      showError("版式模板只支持上传 .docx 或旧版 .doc 原稿。", "文件格式不支持");
      return;
    }
    clearError();
    setBusy(true);
    const formData = new FormData();
    formData.append("file", state.file, state.file.name);
    try {
      let response;
      try {
        response = await fetch("/api/format", { method: "POST", body: formData, headers: { Accept: "application/json" } });
      } catch (_networkError) {
        const network = new Error("无法连接本地排版服务。请确认启动窗口仍在运行，然后重试。");
        network.title = "连接不上排版引擎";
        throw network;
      }
      let data = null;
      try { data = await response.json(); } catch (_parseError) { /* handled below */ }
      if (!response.ok || !data || !data.ok) {
        const message = data && data.error && data.error.message ? data.error.message : `排版服务返回异常（HTTP ${response.status}），请稍后重试。`;
        const error = new Error(message);
        if (response.status === 413) error.title = "文件超过大小上限";
        else if (response.status === 415) error.title = "文件格式不支持";
        else if (response.status === 422) error.title = "原稿需要调整后才能排版";
        else error.title = "没能完成排版";
        throw error;
      }
      state.result = data;
      setBusy(false);
      renderSuccess(data);
    } catch (error) {
      setBusy(false);
      showError(error.message || "发生了未预期的错误，请重试。", error.title || "没能完成排版");
      els.formatBtn.disabled = !state.file;
    }
  });

  // ---------- built-in rules ----------
  async function loadRules() {
    try {
      const response = await fetch("/api/rules/summary", { headers: { Accept: "application/json" } });
      if (!response.ok) throw new Error("rules endpoint unavailable");
      const payload = await response.json();
      if (!payload.ok) throw new Error("invalid rules payload");
      state.rules = payload.ruleset;
      if (els.rulesetVersion) els.rulesetVersion.textContent = `规则集 v${payload.ruleset.version}`;
    } catch (_error) { /* the rulebook page will show its own error if it cannot load */ }
  }

  // ---------- custom rules / templates ----------
  function customFeedback(message, kind = "success") {
    if (!els.customFeedback) return;
    if (!message) {
      els.customFeedback.classList.add("is-hidden");
      els.customFeedback.classList.remove("is-error", "is-success");
      els.customFeedback.textContent = "";
      return;
    }
    els.customFeedback.textContent = message;
    els.customFeedback.classList.remove("is-hidden", "is-error", "is-success");
    els.customFeedback.classList.add(kind === "error" ? "is-error" : "is-success");
  }

  async function customRequest(url, options) {
    let response;
    try {
      response = await fetch(url, options);
    } catch (_error) {
      throw new Error("无法连接本地服务，请确认页面仍在运行后重试。");
    }
    let data = null;
    try { data = await response.json(); } catch (_error) { /* handled below */ }
    if (!response.ok || !data || !data.ok) {
      throw new Error((data && data.error && data.error.message) || `操作失败（HTTP ${response.status}）`);
    }
    return data;
  }

  function customFindField(rule, key) {
    if (!state.customMeta) return null;
    for (const group of state.customMeta.schema.groups) {
      for (const field of group.fields) {
        if (field.rule === rule && field.key === key) return field;
      }
    }
    return null;
  }

  function customTemplateById(id) {
    if (!state.customMeta) return null;
    return state.customMeta.templates.find((item) => item.id === id) || null;
  }

  function layoutTemplateById(id) {
    if (!state.layoutMeta) return null;
    return state.layoutMeta.templates.find((item) => item.id === id) || null;
  }

  function customValuesEqual(field, value) {
    if (field.type === "boolean") return Boolean(value) === Boolean(field.default);
    if (field.type === "number" || field.type === "integer") return Math.abs(Number(value) - Number(field.default)) < 1e-9;
    return String(value) === String(field.default);
  }

  function syncModalBodyClass() {
    const open = !els.deleteTemplateModal.classList.contains("is-hidden") || !els.inferModal.classList.contains("is-hidden");
    document.body.classList.toggle("modal-open", open);
  }

  async function confirmCustomDiscard(action) {
    if (!state.customDirty) return true;
    return openActionConfirm({
      mark: "!",
      kicker: "MY TEMPLATES · 未保存修改",
      title: "未保存的修改",
      message: `当前模板有未保存的修改，${action}后将丢失。仍要继续吗？`,
      confirmLabel: "继续",
      destructive: true,
    });
  }

  function markCustomDirty() {
    if (state.customSelected) state.customDirty = true;
  }

  function layoutDetail(template) {
    const f = template.features || {};
    const parts = [];
    if (f.top_tables) parts.push(`表格 ${f.top_tables}`);
    if (f.max_rows) parts.push(`${f.max_rows} 行`);
    if (f.images) parts.push(`图片 ${f.images}`);
    if (f.charts) parts.push(`图表 ${f.charts}`);
    return `版式模板${parts.length ? ` · ${parts.join(" · ")}` : ""}`;
  }

  function renderActiveRuleSelect() {
    if (!els.rulePickerTrigger || !els.rulePickerMenu) return;
    const meta = state.customMeta;
    if (!meta) return;
    const layoutMeta = state.layoutMeta;
    const layoutActive = layoutMeta && layoutMeta.active ? layoutMeta.active : "";
    const active = meta.active || "";
    const items = [{
      id: "", kind: "rule", name: "内置默认", detail: `只读 · 规则集 v${meta.builtin.version || ""}`,
    }].concat(meta.templates.map((template) => ({
      id: template.id, kind: "rule", name: template.name,
      detail: `自定义模板 · 修改 ${template.overrides_count} 项${template.custom_checks_count ? ` · 检查项 ${template.custom_checks_count} 条` : ""}`,
    }))).concat((layoutMeta ? layoutMeta.templates : []).map((template) => ({
      id: template.id, kind: "layout", name: template.name, detail: layoutDetail(template),
    })));
    const current = layoutActive
      ? (items.find((item) => item.kind === "layout" && item.id === layoutActive) || items[0])
      : (items.find((item) => item.kind === "rule" && item.id === active) || items[0]);
    els.rulePickerValue.textContent = current.name;
    els.rulePickerMenu.innerHTML = items.map((item) => {
      const selected = item.kind === "layout" ? item.id === layoutActive : (!layoutActive && item.id === active);
      const attr = item.kind === "layout" ? `data-layout-option="${escapeHtml(item.id)}"` : `data-rule-option="${escapeHtml(item.id)}"`;
      const kindLabel = item.kind === "layout" ? ' <span class="rule-option-kind">版式</span>' : "";
      return `<button type="button" class="rule-picker-option${selected ? " is-selected" : ""}" role="option" aria-selected="${selected}" ${attr}>
        <span class="rule-option-copy"><strong>${escapeHtml(item.name)}${kindLabel}</strong><small>${escapeHtml(item.detail)}</small></span>
        ${selected ? '<span class="rule-option-check" aria-hidden="true">✓</span>' : ""}
      </button>`;
    }).join("");
  }

  function closeRulePicker() {
    if (!els.rulePickerMenu || !els.rulePickerTrigger) return;
    els.rulePickerMenu.classList.add("is-hidden");
    els.rulePickerTrigger.setAttribute("aria-expanded", "false");
  }

  function closeCustomSelect(holder) {
    if (!holder) return;
    const menu = holder.querySelector(".rule-picker-menu");
    const trigger = holder.querySelector("[data-custom-select-trigger]");
    if (menu && !menu.classList.contains("is-hidden")) menu.classList.add("is-hidden");
    if (trigger && trigger.getAttribute("aria-expanded") !== "false") trigger.setAttribute("aria-expanded", "false");
  }

  function closeCustomSelects(except = null) {
    if (!els.customGroups || !els.customGroups.children.length) return;
    els.customGroups.querySelectorAll("[data-custom-select]").forEach((holder) => {
      if (holder !== except) closeCustomSelect(holder);
    });
  }

  function selectCustomOption(option, focusTrigger = false) {
    const holder = option.closest("[data-custom-select]");
    if (!holder) return;
    const value = option.dataset.value || "";
    const hidden = holder.querySelector('input[type="hidden"][data-rule]');
    const valueEl = holder.querySelector(".rule-picker-value");
    const labelEl = option.querySelector(".rule-option-copy strong");
    const previous = holder.querySelector("[data-custom-select-option].is-selected");
    const trigger = holder.querySelector("[data-custom-select-trigger]");
    closeCustomSelect(holder);
    if (hidden) hidden.value = value;
    if (valueEl) valueEl.textContent = labelEl ? labelEl.textContent : value;
    if (previous && previous !== option) {
      previous.classList.remove("is-selected");
      previous.setAttribute("aria-selected", "false");
    }
    option.classList.add("is-selected");
    option.setAttribute("aria-selected", "true");
    if (focusTrigger && trigger) trigger.focus({ preventScroll: true });
    markCustomDirty();
  }

  function renderCustomTemplateList() {
    const meta = state.customMeta;
    if (!meta) return;
    els.customTemplateCount.textContent = `${meta.templates.length} 个`;
    const builtinSelected = !meta.active;
    const items = [`<button type="button" class="custom-template-item${builtinSelected ? " is-selected" : ""}" data-builtin="1" title="内置默认规则只读，点击可设为本次使用">
      <span class="tpl-copy"><strong>内置默认</strong><small>只读 · 规则集 v${escapeHtml(meta.builtin.version || "")}</small></span>
      ${builtinSelected ? '<span class="tpl-tag">使用中</span>' : '<span class="tpl-tag is-readonly">只读</span>'}
    </button>`];
    meta.templates.forEach((template) => {
      const selected = template.id === state.customSelected;
      const active = template.id === meta.active;
      items.push(`<button type="button" class="custom-template-item${selected ? " is-selected" : ""}" data-template-id="${escapeHtml(template.id)}">
        <span class="tpl-copy"><strong>${escapeHtml(template.name)}</strong><small>修改 ${template.overrides_count} 项 · 检查项 ${template.custom_checks_count} 条${(template.disabled_groups || []).length ? ` · 停用 ${template.disabled_groups.length} 组` : ""}</small></span>
        ${active ? '<span class="tpl-tag">使用中</span>' : ""}
      </button>`);
    });
    els.customTemplateList.innerHTML = items.join("");
    els.customDuplicateBtn.disabled = !state.customSelected;
    els.customDeleteBtn.disabled = !state.customSelected;
    els.customResetBtn.disabled = !state.customSelected;
  }

  function customCheckRowHtml(index, title, detail) {
    return `<div class="custom-check-row" data-check-index="${index}">
      <input type="text" data-check="title" maxlength="60" placeholder="检查项标题（必填）" value="${escapeHtml(title || "")}" aria-label="自定义检查项标题">
      <input type="text" data-check="detail" maxlength="300" placeholder="补充说明（选填）" value="${escapeHtml(detail || "")}" aria-label="自定义检查项说明">
      <button type="button" class="custom-check-remove" aria-label="删除这条检查项">×</button>
    </div>`;
  }

  function applyGroupDisabledState(section, disabled) {
    if (!section) return;
    section.classList.toggle("is-disabled", disabled);
    const toggle = section.querySelector("[data-group-toggle]");
    if (toggle) {
      toggle.setAttribute("aria-checked", String(!disabled));
      const text = toggle.querySelector(".custom-toggle-text");
      if (text) text.textContent = disabled ? "停用" : "启用";
      const label = toggle.dataset.groupLabel || "规则组";
      toggle.setAttribute("aria-label", `${label}规则：${disabled ? "已停用，点击启用" : "已启用，点击停用"}`);
    }
    section.querySelectorAll("input, button, select, textarea").forEach((element) => {
      if (element.matches("[data-group-toggle]")) return;
      element.disabled = disabled;
    });
  }

  function syncCustomGroupStates(template) {
    const disabledGroups = new Set(template.disabled_groups || []);
    els.customGroups.querySelectorAll(".custom-group[data-group]").forEach((section) => {
      applyGroupDisabledState(section, disabledGroups.has(section.dataset.group));
    });
    applyGroupDisabledState(els.customCheckList.closest(".custom-checks"), disabledGroups.has("custom_checks"));
  }

  function toggleCustomGroup(groupId) {
    const template = customTemplateById(state.customSelected);
    if (!template) return;
    const disabled = new Set(template.disabled_groups || []);
    const nextDisabled = !disabled.has(groupId);
    if (nextDisabled) disabled.add(groupId);
    else disabled.delete(groupId);
    const order = [...(state.customMeta.schema.groups || []).map((group) => group.id), "custom_checks"];
    template.disabled_groups = order.filter((id) => disabled.has(id));
    closeCustomSelects();
    closeRulePicker();
    const section = groupId === "custom_checks"
      ? els.customCheckList.closest(".custom-checks")
      : els.customGroups.querySelector(`.custom-group[data-group="${groupId}"]`);
    applyGroupDisabledState(section, nextDisabled);
    markCustomDirty();
  }

  function syncCustomEditorCollapsed() {
    const expanded = Boolean(state.editorExpanded);
    els.customEditorBody.classList.toggle("is-collapsed", !expanded);
    els.customEditorToggle.setAttribute("aria-expanded", String(expanded));
    els.customEditorToggleText.textContent = expanded ? "收起编辑" : "展开编辑";
  }

  function renderCustomEditorBody(template) {
    const overrides = template.overrides || {};
    els.customGroups.innerHTML = state.customMeta.schema.groups.map((group) => {
      const fields = group.fields.map((field) => {
        const ruleValues = overrides[field.rule] || {};
        const value = Object.prototype.hasOwnProperty.call(ruleValues, field.key) ? ruleValues[field.key] : field.default;
        const label = `${field.label}${field.unit ? `（${field.unit}）` : ""}`;
        const attrs = `data-rule="${escapeHtml(field.rule)}" data-key="${escapeHtml(field.key)}" data-type="${escapeHtml(field.type)}"`;
        if (field.type === "boolean") {
          return `<label class="custom-toggle"><input type="checkbox" ${attrs} ${value ? "checked" : ""}><span>${escapeHtml(label)}</span></label>`;
        }
        if (field.type === "select") {
          const selectedOption = (field.options || []).find((option) => String(option.value) === String(value));
          const selectedLabel = selectedOption ? selectedOption.label : String(value);
          const options = (field.options || []).map((option) => {
            const selected = String(option.value) === String(value);
            return `<button type="button" class="rule-picker-option${selected ? " is-selected" : ""}" role="option" aria-selected="${selected}" data-custom-select-option data-value="${escapeHtml(option.value)}"><span class="rule-option-copy"><strong>${escapeHtml(option.label)}</strong></span></button>`;
          }).join("");
          return `<div class="custom-field custom-select-field"><span>${escapeHtml(label)}</span>
            <div class="rule-picker custom-field-picker" data-custom-select>
              <button type="button" class="rule-picker-trigger" data-custom-select-trigger aria-haspopup="listbox" aria-expanded="false" aria-label="${escapeHtml(label)}">
                <span class="rule-picker-value">${escapeHtml(selectedLabel)}</span><span class="rule-picker-caret" aria-hidden="true"></span>
              </button>
              <div class="rule-picker-menu is-hidden" role="listbox" aria-label="${escapeHtml(label)}">${options}</div>
              <input type="hidden" ${attrs} value="${escapeHtml(value)}">
            </div>
          </div>`;
        }
        if (field.type === "number" || field.type === "integer") {
          return `<label class="custom-field"><span>${escapeHtml(label)}</span><input type="number" ${attrs} value="${escapeHtml(value)}" min="${escapeHtml(field.min)}" max="${escapeHtml(field.max)}" step="${escapeHtml(field.step)}"></label>`;
        }
        return `<label class="custom-field"><span>${escapeHtml(label)}</span><input type="text" ${attrs} value="${escapeHtml(value)}" maxlength="${escapeHtml(field.max_length || 100)}"></label>`;
      }).join("");
      const disabled = (template.disabled_groups || []).includes(group.id);
      return `<section class="custom-group" data-group="${escapeHtml(group.id)}">
        <div class="custom-group-head"><h4>${escapeHtml(group.title)}</h4><button type="button" class="custom-group-toggle" role="switch" aria-checked="${!disabled}" aria-label="${escapeHtml(group.title)}规则：${disabled ? "已停用，点击启用" : "已启用，点击停用"}" data-group-toggle="${escapeHtml(group.id)}" data-group-label="${escapeHtml(group.title)}"><span class="custom-toggle-track" aria-hidden="true"><span class="custom-toggle-knob"></span></span><span class="custom-toggle-text">${disabled ? "停用" : "启用"}</span></button></div>
        ${group.note ? `<p class="custom-group-note">${escapeHtml(group.note)}</p>` : ""}<div class="custom-grid">${fields}</div></section>`;
    }).join("");
    const checks = template.custom_checks || [];
    els.customCheckList.innerHTML = checks.length
      ? checks.map((check, index) => customCheckRowHtml(index, check.title, check.detail)).join("")
      : '<p class="custom-check-empty">还没有自定义检查项。点击“添加检查项”添加一条。</p>';
    syncCustomGroupStates(template);
    state.editorRenderedTemplateId = template.id;
  }

  function hasFullCustomMeta() {
    return Boolean(state.customMeta && state.customMeta.schema);
  }

  function renderCustomEditor() {
    state.customDirty = false;
    state.editorRenderedTemplateId = null;
    const template = customTemplateById(state.customSelected);
    if (!template) {
      els.customGroups.innerHTML = "";
      els.customCheckList.innerHTML = "";
      els.customEditor.classList.add("is-hidden");
      els.customEmpty.classList.remove("is-hidden");
      [els.customDuplicateBtn, els.customDeleteBtn, els.customResetBtn, els.customSaveBtn, els.customExportBtn, els.customActivateBtn].forEach((button) => { button.disabled = true; });
      return;
    }
    els.customEmpty.classList.add("is-hidden");
    els.customEditor.classList.remove("is-hidden");
    els.customNameInput.value = template.name;
    const active = state.customMeta.active === template.id;
    els.customActiveBadge.classList.toggle("is-hidden", !active);
    els.customActivateBtn.disabled = active;
    els.customActivateBtn.textContent = active ? "当前使用中" : "设为本次使用";
    els.customDuplicateBtn.disabled = false;
    els.customDeleteBtn.disabled = false;
    els.customResetBtn.disabled = false;
    els.customSaveBtn.disabled = false;
    els.customExportBtn.disabled = false;
    if (!state.editorExpanded || !hasFullCustomMeta()) {
      els.customGroups.innerHTML = "";
      els.customCheckList.innerHTML = "";
    }
    els.customEditorSummary.textContent = `${template.name} · ${active ? "当前使用" : "未设为本次使用"}`;
    if (state.editorExpanded && hasFullCustomMeta()) renderCustomEditorBody(template);
    syncCustomEditorCollapsed();
  }

  async function loadCustomMeta(preferredId, summaryOnly = false) {
    try {
      const endpoint = summaryOnly ? "/api/custom/summary" : "/api/custom/meta";
      const data = await customRequest(endpoint, { headers: { Accept: "application/json" } });
      state.customMeta = data;
      const ids = new Set(data.templates.map((template) => template.id));
      if (preferredId && ids.has(preferredId)) state.customSelected = preferredId;
      else if (!state.customSelected || !ids.has(state.customSelected)) {
        state.customSelected = data.active && ids.has(data.active) ? data.active : (data.templates[0] ? data.templates[0].id : null);
      }
      renderCustomTemplateList();
      renderActiveRuleSelect();
      renderCustomEditor();
    } catch (error) {
      if (els.customTemplateList) {
        els.customTemplateList.innerHTML = `<p class="custom-feedback is-error">${escapeHtml(error.message || "自定义模板加载失败")}</p>`;
      }
      if (els.customEditor) els.customEditor.classList.add("is-hidden");
      if (els.customEmpty) {
        els.customEmpty.classList.remove("is-hidden");
        els.customEmpty.querySelector("h3").textContent = "自定义模板暂时没有加载出来";
        els.customEmpty.querySelector("p").textContent = error.message || "请刷新页面后重试。";
      }
    }
  }

  function loadCustomSummary(preferredId) {
    return loadCustomMeta(preferredId, true);
  }

  async function ensureFullCustomMeta() {
    if (hasFullCustomMeta()) return true;
    await loadCustomMeta(state.customSelected);
    return hasFullCustomMeta();
  }

  function reloadCustomMeta(preferredId) {
    const wantsFull = hasFullCustomMeta() || state.editorExpanded;
    return loadCustomMeta(preferredId, !wantsFull);
  }

  function renderLayoutTemplateList() {
    if (!els.layoutTemplateList || !state.layoutMeta) return;
    const meta = state.layoutMeta;
    const templates = meta.templates || [];
    els.layoutTemplateCount.textContent = `${templates.length} 个`;
    if (!templates.length) {
      els.layoutTemplateList.innerHTML = '<p class="custom-check-empty">还没有版式模板。点击“导入版式模板”导入实验报告等表格/表单。</p>';
    } else {
      els.layoutTemplateList.innerHTML = templates.map((template) => {
        const selected = template.id === meta.active;
        return `<button type="button" class="custom-template-item${selected ? " is-selected" : ""}" data-layout-id="${escapeHtml(template.id)}">
          <span class="tpl-copy"><strong>${escapeHtml(template.name)}</strong><small>${escapeHtml(layoutDetail(template))}</small></span>
          ${selected ? '<span class="tpl-tag">使用中</span>' : ""}
        </button>`;
      }).join("");
    }
    if (els.layoutDeleteBtn) els.layoutDeleteBtn.disabled = !meta.active || state.layoutBusy;
    if (els.layoutImportBtn) els.layoutImportBtn.disabled = state.layoutBusy;
    refreshFormatIdleLabel();
  }

  async function loadLayoutSummary() {
    try {
      const data = await customRequest("/api/layout/summary", { headers: { Accept: "application/json" } });
      state.layoutMeta = data;
      renderLayoutTemplateList();
      renderActiveRuleSelect();
    } catch (error) {
      if (els.layoutTemplateList) {
        els.layoutTemplateList.innerHTML = `<p class="custom-feedback is-error">${escapeHtml(error.message || "版式模板加载失败")}</p>`;
      }
    }
  }

  async function setActiveLayout(templateId) {
    if (state.customBusy || state.layoutBusy) return;
    if (!(await confirmCustomDiscard("切换“本次使用”版式"))) return;
    state.layoutBusy = true;
    try {
      const data = await customRequest("/api/layout/active", {
        method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" },
        body: JSON.stringify({ id: templateId }),
      });
      if (state.layoutMeta) state.layoutMeta.active = data.active;
      if (state.customMeta) state.customMeta.active = null;
      renderCustomTemplateList();
      renderCustomEditor();
      renderLayoutTemplateList();
      renderActiveRuleSelect();
      refreshFormatIdleLabel();
      const selected = templateId ? layoutTemplateById(templateId) : null;
      showToast(`本次使用版式：${selected ? selected.name : "无"}`);
      customFeedback(templateId ? `已设为本次使用：“${selected ? selected.name : ""}”。上传填好的原稿后点击“套用版式”。` : "已取消版式模板。", "success");
    } catch (error) {
      showToast(error.message || "切换版式失败");
      customFeedback(error.message || "切换版式失败", "error");
    } finally {
      state.layoutBusy = false;
      renderLayoutTemplateList();
    }
  }

  async function importLayoutTemplate(file) {
    if (!file || state.layoutBusy) return;
    if (!/\.docx?$/i.test(file.name)) {
      customFeedback("版式模板只支持 .docx 或旧版 .doc 表格/表单模板。", "error");
      showToast("请选择 .docx 或 .doc 版式模板");
      return;
    }
    if (file.size > MAX_BYTES) {
      customFeedback("版式模板超过 25 MB 上限，请压缩后再试。", "error");
      showToast("版式模板超过 25 MB 上限");
      return;
    }
    if (!(await confirmCustomDiscard("导入版式模板"))) return;
    state.layoutBusy = true;
    renderLayoutTemplateList();
    customFeedback("正在解析版式模板，请稍候…", "success");
    try {
      const formData = new FormData();
      formData.append("file", file, file.name);
      const data = await customRequest("/api/layout/import", { method: "POST", body: formData, headers: { Accept: "application/json" } });
      if (state.customMeta) state.customMeta.active = null;
      await loadLayoutSummary();
      renderCustomTemplateList();
      renderCustomEditor();
      const warnings = data.warnings || [];
      customFeedback(`已导入版式模板“${data.template.name}”并设为本次使用。${warnings.length ? " " + warnings.join(" ") : ""}`, "success");
      showToast(`已导入版式模板：${data.template.name}`);
    } catch (error) {
      customFeedback(error.message || "导入版式模板失败", "error");
      showToast(error.message || "导入版式模板失败");
    } finally {
      state.layoutBusy = false;
      renderLayoutTemplateList();
      refreshFormatIdleLabel();
    }
  }

  async function deleteActiveLayout() {
    if (state.layoutBusy || !state.layoutMeta || !state.layoutMeta.active) return;
    const template = layoutTemplateById(state.layoutMeta.active);
    if (!template) return;
    const confirmed = await openActionConfirm({
      mark: "删",
      kicker: "LAYOUT TEMPLATES · 删除版式模板",
      title: "删除版式模板",
      message: `确定删除版式模板“${template.name}”吗？`,
      note: "删除后该版式模板的本地副本将一并移除，不影响已下载的成稿。",
      confirmLabel: "确定删除",
      destructive: true,
    });
    if (!confirmed) return;
    state.layoutBusy = true;
    try {
      await customRequest(`/api/layout/templates/${encodeURIComponent(template.id)}`, { method: "DELETE", headers: { Accept: "application/json" } });
      await loadLayoutSummary();
      renderActiveRuleSelect();
      customFeedback(`已删除版式模板“${template.name}”。`, "success");
      showToast(`已删除版式模板：${template.name}`);
    } catch (error) {
      customFeedback(error.message || "删除版式模板失败", "error");
      showToast(error.message || "删除版式模板失败");
    } finally {
      state.layoutBusy = false;
      renderLayoutTemplateList();
      refreshFormatIdleLabel();
    }
  }

  async function setActiveRule(templateId) {
    if (state.customBusy) return;
    if (!(await confirmCustomDiscard("切换“本次使用”规则"))) return;
    state.customBusy = true;
    try {
      const data = await customRequest("/api/custom/active", {
        method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" },
        body: JSON.stringify({ id: templateId || null }),
      });
      if (state.customMeta) state.customMeta.active = data.active;
      if (state.layoutMeta) state.layoutMeta.active = null;
      renderCustomTemplateList();
      renderLayoutTemplateList();
      renderActiveRuleSelect();
      renderCustomEditor();
      refreshFormatIdleLabel();
      const selected = templateId ? customTemplateById(templateId) : null;
      showToast(`本次使用：${selected ? selected.name : "内置默认"}`);
      customFeedback(templateId ? `已设为本次使用：“${selected ? selected.name : ""}”。` : "已切换为内置默认。", "success");
    } catch (error) {
      showToast(error.message || "切换规则失败");
      customFeedback(error.message || "切换规则失败", "error");
    } finally {
      state.customBusy = false;
    }
  }

  async function createCustomTemplate() {
    if (state.customBusy) return;
    if (!(await confirmCustomDiscard("新建模板"))) return;
    state.customBusy = true;
    customFeedback("");
    try {
      const data = await customRequest("/api/custom/templates", {
        method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" },
        body: JSON.stringify({ name: "" }),
      });
      state.editorExpanded = true;
      await loadCustomMeta(data.template.id);
      customFeedback(`已新建“${data.template.name}”。它从内置默认复制而来，修改后点击“保存模板”。`, "success");
      showToast(`已新建模板：${data.template.name}`);
    } catch (error) {
      customFeedback(error.message || "新建模板失败", "error");
      showToast(error.message || "新建模板失败");
    } finally {
      state.customBusy = false;
    }
  }

  async function duplicateCustomTemplate() {
    const template = customTemplateById(state.customSelected);
    if (!template || state.customBusy) return;
    const confirmed = await openActionConfirm({
      mark: "复",
      kicker: "MY TEMPLATES · 复制模板",
      title: "复制模板",
      message: `确定复制模板“${template.name}”吗？复制后会生成一个副本。`,
      note: state.customDirty ? "当前未保存的修改不会复制，并将丢失。" : "",
      confirmLabel: "复制模板",
      destructive: false,
    });
    if (!confirmed) return;
    state.customBusy = true;
    customFeedback("");
    try {
      const data = await customRequest(`/api/custom/templates/${encodeURIComponent(template.id)}/duplicate`, {
        method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" }, body: "{}",
      });
      state.editorExpanded = true;
      await loadCustomMeta(data.template.id);
      customFeedback(`已复制为“${data.template.name}”。`, "success");
      showToast(`已复制模板：${data.template.name}`);
    } catch (error) {
      customFeedback(error.message || "复制模板失败", "error");
      showToast(error.message || "复制模板失败");
    } finally {
      state.customBusy = false;
    }
  }

  function openActionConfirm({ mark = "!", kicker = "MY TEMPLATES", title = "确认操作", message = "", note = "", confirmLabel = "确定", destructive = true }) {
    if (actionConfirmResolver) {
      const previous = actionConfirmResolver;
      actionConfirmResolver = null;
      previous(false);
    }
    return new Promise((resolve) => {
      actionConfirmResolver = resolve;
      els.confirmTemplateMark.textContent = mark;
      els.confirmTemplateKicker.textContent = kicker;
      els.deleteTemplateTitle.textContent = title;
      els.deleteTemplateMessage.textContent = message;
      els.deleteTemplateNote.textContent = note;
      els.deleteTemplateNote.classList.toggle("is-hidden", !note);
      els.deleteTemplateConfirmBtn.textContent = confirmLabel;
      els.deleteTemplateConfirmBtn.classList.toggle("destructive", Boolean(destructive));
      els.deleteTemplateConfirmBtn.classList.toggle("confirm-primary", !destructive);
      actionConfirmPreviousFocus = document.activeElement;
      els.deleteTemplateModal.classList.remove("is-hidden");
      els.deleteTemplateModal.setAttribute("aria-hidden", "false");
      syncModalBodyClass();
      window.setTimeout(() => els.deleteTemplateCancelBtn.focus({ preventScroll: true }), 0);
    });
  }

  function closeActionConfirm(confirmed) {
    if (!actionConfirmResolver) return;
    const resolve = actionConfirmResolver;
    actionConfirmResolver = null;
    els.deleteTemplateModal.classList.add("is-hidden");
    els.deleteTemplateModal.setAttribute("aria-hidden", "true");
    syncModalBodyClass();
    if (actionConfirmPreviousFocus && document.contains(actionConfirmPreviousFocus)) {
      actionConfirmPreviousFocus.focus({ preventScroll: true });
    }
    actionConfirmPreviousFocus = null;
    resolve(Boolean(confirmed));
  }

  function inferValueText(field, value) {
    if (field.type === "boolean") return value ? "开启" : "关闭";
    if (field.type === "select") {
      const option = (field.options || []).find((item) => String(item.value) === String(value));
      return option ? option.label : String(value);
    }
    if (field.type === "number" || field.type === "integer") return `${value}${field.unit || ""}`;
    return String(value);
  }

  function renderInferPreview(data) {
    const schema = state.customMeta && state.customMeta.schema;
    const schemaGroups = new Map(((schema && schema.groups) || []).map((group) => [group.id, group]));
    const overrides = data.overrides || {};
    const source = data.source || {};
    const sourceNote = source.extraction_method === "poi" ? " · 已从 .doc 读取版式" : (source.converted_from_doc ? " · 已由 .doc 转换识别" : "");
    els.inferSource.textContent = `${source.filename || "范文文档"}${sourceNote}`;
    const changeCount = Object.values(overrides).reduce((total, values) => total + (values && typeof values === "object" ? Object.keys(values).length : 0), 0);
    const warningCount = (data.warnings || []).length;
    els.inferSummary.textContent = `识别到 ${changeCount} 项与内置默认不同的设置${warningCount ? `，另有 ${warningCount} 条识别提示` : ""}。`;
    els.inferNameInput.value = data.name || "范文模板";
    els.inferError.classList.add("is-hidden");
    els.inferError.textContent = "";
    const groups = data.groups || [];
    els.inferGroups.innerHTML = groups.map((group) => {
      const schemaGroup = schemaGroups.get(group.id);
      const changes = [];
      if (schemaGroup) {
        for (const field of schemaGroup.fields) {
          const ruleValues = overrides[field.rule];
          if (ruleValues && Object.prototype.hasOwnProperty.call(ruleValues, field.key)) {
            changes.push({ field, value: ruleValues[field.key] });
          }
        }
      }
      const status = group.status || "missing";
      const statusText = status === "recognized" ? "已识别" : status === "partial" ? "部分识别" : status === "missing" ? "未识别" : "沿用默认";
      const badgeClass = status === "partial" ? " is-partial" : status === "missing" ? " is-missing" : status === "default" ? " is-default" : "";
      const meta = group.total ? `${group.recognized}/${group.total} 项` : "不自动生成";
      let emptyText = "未识别到该部分，沿用内置默认。";
      if (group.id === "checks") emptyText = "检查阈值不从范文推断，沿用内置默认。";
      else if (group.id === "custom_checks") emptyText = "自定义检查清单不自动生成。";
      else if (changes.length === 0 && status !== "missing") emptyText = "识别结果与内置默认一致，无需覆盖。";
      const changesHtml = changes.length
        ? `<div class="infer-changes">${changes.map(({ field, value }) => `<div class="infer-change"><span>${escapeHtml(field.label)}</span><b>${escapeHtml(inferValueText(field, value))}</b></div>`).join("")}</div>`
        : `<p class="infer-group-empty">${escapeHtml(emptyText)}</p>`;
      return `<details class="infer-group"${changes.length ? " open" : ""}><summary><span class="infer-group-title">${escapeHtml(group.title)}</span><span class="infer-group-meta">${escapeHtml(meta)}</span><span class="infer-badge${badgeClass}">${escapeHtml(statusText)}</span></summary>${changesHtml}</details>`;
    }).join("");
    const warnings = data.warnings || [];
    if (warnings.length) {
      els.inferWarnings.classList.remove("is-hidden");
      els.inferWarnings.innerHTML = `<p>识别提示</p><ul>${warnings.map((warning) => `<li>${escapeHtml(warning)}</li>`).join("")}</ul>`;
    } else {
      els.inferWarnings.classList.add("is-hidden");
      els.inferWarnings.innerHTML = "";
    }
  }

  function setInferBusy(busy) {
    state.inferBusy = busy;
    [els.inferCreateBtn, els.inferCreateActiveBtn, els.inferCancelBtn, els.inferCloseBtn].forEach((button) => { button.disabled = busy; });
    els.inferNameInput.disabled = busy;
    els.customInferBtn.disabled = busy;
    els.inferCreateBtn.textContent = busy ? "正在创建…" : "仅创建模板";
    els.inferCreateActiveBtn.textContent = busy ? "正在创建…" : "创建并设为本次使用";
  }

  function openInferModal(data) {
    state.inferResult = data;
    renderInferPreview(data);
    els.inferModal.classList.remove("is-hidden");
    els.inferModal.setAttribute("aria-hidden", "false");
    syncModalBodyClass();
    window.setTimeout(() => {
      els.inferNameInput.focus({ preventScroll: true });
      els.inferNameInput.select();
    }, 0);
  }

  function closeInferModal() {
    if (state.inferBusy) return;
    if (!els.deleteTemplateModal.classList.contains("is-hidden")) return;
    els.inferModal.classList.add("is-hidden");
    els.inferModal.setAttribute("aria-hidden", "true");
    syncModalBodyClass();
    state.inferResult = null;
  }

  async function inferTemplateFromFile(file) {
    if (!file || state.inferBusy) return;
    if (!/\.docx?$/i.test(file.name)) {
      customFeedback("请选择 .docx 或 .doc 范文/模板文档。", "error");
      showToast("请选择 .docx 或 .doc 范文/模板文档");
      return;
    }
    if (file.size > MAX_BYTES) {
      customFeedback("范文文档超过 25 MB 上限，请压缩后再试。", "error");
      showToast("范文文档超过 25 MB 上限");
      return;
    }
    if (!(await ensureFullCustomMeta())) {
      customFeedback("规则模板加载失败，请稍后重试。", "error");
      showToast("规则模板加载失败，请稍后重试");
      return;
    }
    state.inferBusy = true;
    const oldLabel = els.customInferBtn.textContent;
    els.customInferBtn.disabled = true;
    els.customInferBtn.textContent = "正在识别…";
    customFeedback("正在识别文档版式，请稍候…", "success");
    showToast("正在识别版式，请稍候…");
    try {
      const formData = new FormData();
      formData.append("file", file, file.name);
      const data = await customRequest("/api/custom/infer", { method: "POST", body: formData, headers: { Accept: "application/json" } });
      customFeedback("");
      openInferModal(data);
    } catch (error) {
      const message = error.message || "识别范文失败";
      customFeedback(message, "error");
      showToast(message);
    } finally {
      state.inferBusy = false;
      els.customInferBtn.disabled = false;
      els.customInferBtn.textContent = oldLabel;
    }
  }

  async function createInferredTemplate(activate) {
    if (state.inferBusy || !state.inferResult) return;
    const name = els.inferNameInput.value.trim();
    if (!name) {
      els.inferError.textContent = "模板名称不能为空。";
      els.inferError.classList.remove("is-hidden");
      els.inferNameInput.focus({ preventScroll: true });
      return;
    }
    if (!(await confirmCustomDiscard("从范文创建新模板"))) return;
    els.inferError.classList.add("is-hidden");
    const inferred = state.inferResult;
    let createdId = null;
    setInferBusy(true);
    try {
      const created = await customRequest("/api/custom/templates", {
        method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" },
        body: JSON.stringify({ name }),
      });
      createdId = created.template.id;
      const savedName = created.template.name;
      await customRequest(`/api/custom/templates/${encodeURIComponent(createdId)}`, {
        method: "PUT", headers: { "Content-Type": "application/json", Accept: "application/json" },
        body: JSON.stringify({
          name: savedName,
          overrides: inferred.overrides || {},
          custom_checks: [],
          disabled_groups: inferred.disabled_groups || [],
        }),
      });
      if (activate) {
        await customRequest("/api/custom/active", {
          method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" },
          body: JSON.stringify({ id: createdId }),
        });
      }
      setInferBusy(false);
      closeInferModal();
      state.editorExpanded = true;
      await loadCustomMeta(createdId);
      customFeedback(`已根据范文创建模板“${savedName}”。${activate ? "已设为本次使用。" : "可在模板列表中继续编辑。"}`, "success");
      showToast(activate ? `已创建并使用：${savedName}` : `已创建模板：${savedName}`);
    } catch (error) {
      if (createdId) {
        try {
          await customRequest(`/api/custom/templates/${encodeURIComponent(createdId)}`, { method: "DELETE", headers: { Accept: "application/json" } });
        } catch (_ignored) { /* keep the original error visible */ }
      }
      els.inferError.textContent = error.message || "创建模板失败，请稍后重试。";
      els.inferError.classList.remove("is-hidden");
      showToast(error.message || "创建模板失败");
      setInferBusy(false);
    }
  }

  async function deleteCustomTemplate() {
    const template = customTemplateById(state.customSelected);
    if (!template || state.customBusy) return;
    const confirmed = await openActionConfirm({
      mark: "删",
      kicker: "MY TEMPLATES · 删除确认",
      title: "删除模板",
      message: `确定删除模板“${template.name}”吗？删除后无法恢复。`,
      note: state.customDirty ? "当前未保存的修改也会一并丢失。" : "",
      confirmLabel: "确定删除",
      destructive: true,
    });
    if (!confirmed) return;
    state.customBusy = true;
    customFeedback("");
    try {
      await customRequest(`/api/custom/templates/${encodeURIComponent(template.id)}`, { method: "DELETE", headers: { Accept: "application/json" } });
      state.customSelected = null;
      state.editorExpanded = false;
      await reloadCustomMeta();
      customFeedback(`已删除模板“${template.name}”。`, "success");
      showToast("模板已删除");
    } catch (error) {
      customFeedback(error.message || "删除模板失败", "error");
      showToast(error.message || "删除模板失败");
    } finally {
      state.customBusy = false;
    }
  }

  async function resetCustomTemplate() {
    const template = customTemplateById(state.customSelected);
    if (!template || state.customBusy) return;
    const confirmed = await openActionConfirm({
      mark: "重",
      kicker: "MY TEMPLATES · 恢复默认",
      title: "恢复默认",
      message: `确定把“${template.name}”恢复为内置默认吗？这会把覆盖参数和自定义检查项全部清空。`,
      note: state.customDirty ? "当前未保存的修改也会一并丢失。" : "",
      confirmLabel: "恢复默认",
      destructive: true,
    });
    if (!confirmed) return;
    state.customBusy = true;
    customFeedback("");
    try {
      await customRequest(`/api/custom/templates/${encodeURIComponent(template.id)}/reset`, { method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" }, body: "{}" });
      await reloadCustomMeta(template.id);
      customFeedback("已恢复为内置默认值。", "success");
      showToast("模板已恢复默认");
    } catch (error) {
      customFeedback(error.message || "恢复默认失败", "error");
      showToast(error.message || "恢复默认失败");
    } finally {
      state.customBusy = false;
    }
  }

  function collectCustomTemplate() {
    const name = els.customNameInput.value.trim();
    if (!name) throw new Error("模板名称不能为空。");
    const currentTemplate = customTemplateById(state.customSelected);
    const overrides = {};
    els.customGroups.querySelectorAll("[data-rule][data-key]").forEach((input) => {
      const rule = input.dataset.rule;
      const key = input.dataset.key;
      const type = input.dataset.type;
      const field = customFindField(rule, key);
      let value;
      if (type === "boolean") {
        value = Boolean(input.checked);
      } else if (type === "number" || type === "integer") {
        if (String(input.value).trim() === "") throw new Error(`请填写“${field ? field.label : key}”。`);
        value = Number(input.value);
        if (!Number.isFinite(value)) throw new Error(`“${field ? field.label : key}”必须是数字。`);
      } else {
        value = input.value;
      }
      if (field && !customValuesEqual(field, value)) {
        if (!overrides[rule]) overrides[rule] = {};
        overrides[rule][key] = type === "select" || type === "text" ? String(value).trim() : value;
      }
    });
    const customChecks = [];
    els.customCheckList.querySelectorAll(".custom-check-row").forEach((row) => {
      const titleInput = row.querySelector('[data-check="title"]');
      const detailInput = row.querySelector('[data-check="detail"]');
      const title = titleInput ? titleInput.value.trim() : "";
      const detail = detailInput ? detailInput.value.trim() : "";
      if (!title && !detail) return;
      if (!title) throw new Error("自定义检查项需要填写标题。");
      customChecks.push({ title, detail });
    });
    return { name, overrides, custom_checks: customChecks, disabled_groups: Array.isArray(currentTemplate?.disabled_groups) ? [...currentTemplate.disabled_groups] : [] };
  }

  async function saveCustomTemplate() {
    const template = customTemplateById(state.customSelected);
    if (!template || state.customBusy) return;
    let payload;
    try {
      payload = collectCustomTemplate();
    } catch (error) {
      customFeedback(error.message || "请检查模板内容", "error");
      return;
    }
    state.customBusy = true;
    customFeedback("");
    try {
      const data = await customRequest(`/api/custom/templates/${encodeURIComponent(template.id)}`, {
        method: "PUT", headers: { "Content-Type": "application/json", Accept: "application/json" }, body: JSON.stringify(payload),
      });
      await loadCustomMeta(data.template.id);
      customFeedback(`已保存“${data.template.name}”。可在排版工作台的“本次使用”中选择它。`, "success");
      showToast("模板已保存");
    } catch (error) {
      customFeedback(error.message || "保存模板失败", "error");
      showToast(error.message || "保存模板失败");
    } finally {
      state.customBusy = false;
    }
  }

  async function importCustomTemplate(file) {
    if (!file || state.customBusy) return;
    if (!/\.json$/i.test(file.name)) {
      customFeedback("请选择 .json 规则包文件。", "error");
      return;
    }
    if (file.size > 400 * 1024) {
      customFeedback("规则包文件过大（最多 400 KB）。", "error");
      return;
    }
    state.customBusy = true;
    customFeedback("");
    try {
      const formData = new FormData();
      formData.append("file", file, file.name);
      const data = await customRequest("/api/custom/import", { method: "POST", body: formData, headers: { Accept: "application/json" } });
      state.editorExpanded = true;
      await loadCustomMeta(data.template.id);
      customFeedback(data.warning || `已导入模板“${data.template.name}”。`, data.warning ? "error" : "success");
      showToast(`已导入模板：${data.template.name}`);
    } catch (error) {
      customFeedback(error.message || "规则包导入失败", "error");
      showToast(error.message || "规则包导入失败");
    } finally {
      state.customBusy = false;
    }
  }

  function exportCustomTemplate() {
    const template = customTemplateById(state.customSelected);
    if (!template) return;
    state.exportingTemplateNames[template.id] = template.name;
    const link = document.createElement("a");
    link.href = `/api/custom/export/${encodeURIComponent(template.id)}`;
    link.download = "";
    document.body.appendChild(link);
    link.click();
    link.remove();
    customFeedback(`正在导出“${template.name}”规则包…`, "success");
  }

  // The Android download listener calls this after the file is actually saved.
  window.yelvDownloadFinished = (url, success) => {
    const value = typeof url === "string" ? url : "";
    const match = value.match(/\/api\/custom\/export\/([^/?#]+)/);
    if (!match) return;
    let templateId = match[1];
    try {
      templateId = decodeURIComponent(templateId);
    } catch (_error) {
      // keep the raw id
    }
    const template = customTemplateById(templateId);
    const name = state.exportingTemplateNames[templateId] || (template ? template.name : "当前模板");
    delete state.exportingTemplateNames[templateId];
    customFeedback(success ? `已导出“${name}”规则包。` : "规则包导出失败，请稍后重试。", success ? "success" : "error");
  };

  function addCustomCheckRow(title = "", detail = "") {
    if (els.customCheckList.querySelectorAll(".custom-check-row").length >= 30) {
      customFeedback("自定义检查清单最多添加 30 条。", "error");
      return;
    }
    const empty = els.customCheckList.querySelector(".custom-check-empty");
    if (empty) empty.remove();
    els.customCheckList.insertAdjacentHTML("beforeend", customCheckRowHtml(0, title, detail));
    markCustomDirty();
    const rows = els.customCheckList.querySelectorAll(".custom-check-row");
    const last = rows[rows.length - 1];
    rows.forEach((row, index) => { row.dataset.checkIndex = String(index); });
    const input = last ? last.querySelector('[data-check="title"]') : null;
    if (input) input.focus();
  }

  // ---------- rendering the result report ----------
  function rememberResultForNavigation() {
    if (!state.result || !state.result.job_id) return;
    try {
      const url = new URL(window.location.href);
      url.searchParams.set("restore", state.result.job_id);
      history.replaceState(null, "", url.pathname + url.search + url.hash);
    } catch (_error) { /* URL history unavailable */ }
  }

  async function restoreLastResult() {
    let jobId = null;
    try {
      jobId = new URLSearchParams(window.location.search).get("restore");
    } catch (_error) { return; }
    if (!jobId) return;
    try {
      const url = new URL(window.location.href);
      url.searchParams.delete("restore");
      history.replaceState(null, "", url.pathname + url.search + url.hash);
    } catch (_error) { /* keep query if history cannot be updated */ }
    try {
      const response = await fetch(`/api/result/${encodeURIComponent(jobId)}`, { headers: { Accept: "application/json" } });
      let data = null;
      try { data = await response.json(); } catch (_error) { /* handled below */ }
      if (!response.ok || !data || !data.ok || !data.report || !data.download_url) return;
      state.result = { job_id: data.job_id, report: data.report, download_url: data.download_url };
      renderSuccess(state.result, { scroll: false });
      showToast("已恢复上次排版结果");
    } catch (_error) { /* result expired or service unavailable */ }
  }

  function renderSuccess(payload, options = {}) {
    const report = payload.report;
    els.resultFileName.textContent = report.output.download_name;
    els.resultApplied.textContent = report.applied.length;
    els.resultManual.textContent = report.manual.length;
    els.resultSuggestions.textContent = (report.suggestions || []).length;
    els.downloadLink.href = payload.download_url;
    if (!state.desktop) els.downloadLabel.innerHTML = report.layout ? '下载套版后的文档 <small>.docx</small>' : '下载排版后的论文 <small>.docx</small>';
    els.exportResult.classList.add("is-hidden");
    els.exportResult.classList.remove("is-fallback");
    els.downloadLink.classList.remove("is-exporting");
    els.downloadLink.removeAttribute("aria-busy");
    els.uploadControls.classList.add("is-hidden");
    els.resultPanel.classList.remove("is-hidden");
    refreshExportButtonLabel();
    renderReport(report);
    if (options.scroll !== false) {
      window.setTimeout(() => {
        els.resultPanel.scrollIntoView({ behavior: reduceMotion ? "auto" : "smooth", block: "center" });
      }, 160);
    }
  }

  function layoutStatCells(report) {
    const f = report.layout.features || {};
    const s = report.document.statistics;
    const layout = report.layout;
    return [
      { value: f.top_tables || 0, unit: "张", label: "模板表格" },
      { value: f.max_rows || 0, unit: "行", label: "最大表行数" },
      { value: f.merged_cells || 0, unit: "处", label: "合并单元格" },
      { value: f.images || 0, unit: "张", label: "模板图片" },
      { value: f.charts || 0, unit: "个", label: "原生图表" },
      { value: f.textboxes || 0, unit: "个", label: "文本框" },
      { value: (layout.filled_fields || []).length, unit: "项", label: "已填栏目" },
      { value: (layout.blank_fields || []).length, unit: "项", label: "保留空白" },
      { value: layout.filled_paragraphs || s.body_paragraphs || 0, unit: "段", label: "填充段落" },
      { value: s.cjk_chars || 0, unit: "字", label: "源稿汉字" }
    ].map((item) => `<div class="stat-cell"><div class="stat-value"><strong>${escapeHtml(item.value)}</strong><small>${escapeHtml(item.unit)}</small></div><div class="stat-label">${escapeHtml(item.label)}</div></div>`).join("");
  }

  function statCells(report) {
    if (report.layout) return layoutStatCells(report);
    const s = report.document.statistics;
    return [
      { value: formatInteger(s.cjk_chars), unit: "字", label: "全文汉字" },
      { value: s.body_paragraphs, unit: "段", label: "正文自然段" },
      { value: s.h1, unit: "个", label: "一级标题" },
      { value: s.h2, unit: "个", label: "二级标题" },
      { value: s.h3, unit: "个", label: "三级标题" },
      { value: s.tables, unit: "张", label: "三线表格" },
      { value: s.figures, unit: "幅", label: "居中插图" },
      { value: s.references, unit: "条", label: "参考文献" },
      { value: s.citations, unit: "处", label: "上标引用" },
      { value: s.toc_entries || s.tocEntries || report.toc.entries.length, unit: "条", label: "目录条目" }
    ].map((item) => `<div class="stat-cell"><div class="stat-value"><strong>${escapeHtml(item.value)}</strong><small>${escapeHtml(item.unit)}</small></div><div class="stat-label">${escapeHtml(item.label)}</div></div>`).join("");
  }

  function renderReport(report) {
    els.report.classList.remove("is-hidden");
    els.reportApplied.textContent = report.applied.length;
    els.reportManual.textContent = report.manual.length;
    const warnings = report.manual.filter((item) => item.level === "warning").length;
    const automatable = report.ruleset.automatable_rules;
    const clearance = report.applied.length >= automatable && warnings === 0
      ? "自动项全部通过"
      : warnings > 0 ? `${warnings} 项警告待处理` : `可自动 ${automatable} 项中已应用 ${report.applied.length} 项`;
    els.reportClearance.textContent = clearance;
    els.reportClearance.parentElement.classList.toggle("has-warning", warnings > 0 || report.applied.length < automatable);
    els.reportDocTitle.textContent = report.document.title_full || report.document.title || "未识别题目";
    const meta = report.document.metadata || {};
    els.reportByline.textContent = [report.document.author || "作者未识别", meta.college || "", meta.major_grade || "", meta.student_id ? `学号 ${meta.student_id}` : ""].filter(Boolean).join("  ·  ");
    els.reportFileName.textContent = report.output.download_name;
    const ruleProfile = report.rule_profile || { name: "内置默认", builtin: true };
    els.reportRuleProfile.textContent = `使用规则：${ruleProfile.name || "内置默认"}`;
    els.statGrid.innerHTML = statCells(report);
    els.appliedCountPill.textContent = `${report.applied.length} 项`;
    els.manualCountPill.textContent = `${report.manual.length} 项`;
    els.reportRulesVersion.textContent = report.ruleset.version;
    els.reportRulesTotal.textContent = report.ruleset.total_rules;
    const generated = new Date(report.generated_at);
    els.reportTimestamp.textContent = Number.isNaN(generated.getTime()) ? "" : `${generated.toLocaleString("zh-CN", { hour12: false })} 生成`;

    const categoryInfo = new Map();
    if (state.rules) {
      state.rules.categories.forEach((cat) => categoryInfo.set(cat.id, cat));
    } else {
      [["page", "页面与页码", "01"], ["typography", "全局字体约定", "02"], ["cover", "封面", "03"], ["toc", "目录", "04"], ["front", "题名、摘要与关键词", "05"], ["body", "正文与标题层级", "06"], ["tables", "表格", "07"], ["figures", "插图", "08"], ["back", "致谢与参考文献", "09"], ["checks", "内容规范校验", "10"], ["custom", "自定义排版", "11"]].forEach(([id, name, index]) => categoryInfo.set(id, { id, name, index }));
    }
    categoryInfo.set("layout", { id: "layout", name: "版式模板", index: "01" });
    const grouped = new Map();
    report.applied.forEach((item) => {
      if (!grouped.has(item.category)) grouped.set(item.category, []);
      grouped.get(item.category).push(item);
    });
    const orderedIds = [...categoryInfo.keys()].filter((id) => grouped.has(id));
    grouped.forEach((_items, id) => { if (!orderedIds.includes(id)) orderedIds.push(id); });
    els.appliedGroups.innerHTML = orderedIds.map((id) => {
      const items = grouped.get(id);
      const info = categoryInfo.get(id) || { name: id, index: "··" };
      return `<section class="rule-group" aria-label="${escapeHtml(info.name)}">
        <div class="rule-group-head"><span class="group-no">${escapeHtml(info.index)}</span><h4>${escapeHtml(info.name)}</h4><span class="group-count">${items.length} 条已应用</span></div>
        <div class="group-rules">${items.map((item) => `<div class="applied-item"><span class="applied-tick" aria-hidden="true">✓</span><div><div class="applied-title">${escapeHtml(item.title)}</div><div class="applied-detail">${escapeHtml(item.detail)}</div></div></div>`).join("")}</div>
      </section>`;
    }).join("");

    const suggestions = Array.isArray(report.suggestions) ? report.suggestions : [];
    els.suggestionsPanel.classList.toggle("is-hidden", suggestions.length === 0);
    els.suggestionsCountPill.textContent = `${suggestions.length} 条`;
    els.suggestionsList.innerHTML = suggestions.map((item) => `<article class="suggestion-card">
        <h5>${escapeHtml(item.title)}</h5>
        <p>${escapeHtml(item.detail)}</p>
        ${item.action ? `<div class="suggestion-action">${escapeHtml(item.action)}</div>` : ""}
      </article>`).join("");

    els.manualList.innerHTML = report.manual.map((item) => {
      const level = ["review", "warning", "info"].includes(item.level) ? item.level : "review";
      const signal = level === "info" ? "i" : level === "warning" ? "!" : "?";
      return `<article class="manual-card level-${level}">
        <div class="manual-head"><span class="manual-signal" aria-hidden="true">${signal}</span><h5>${escapeHtml(item.title)}</h5></div>
        <p class="manual-detail">${escapeHtml(item.detail)}</p>
        <div class="manual-action">${escapeHtml(item.action)}</div>
      </article>`;
    }).join("");
  }

  async function exportToFolder() {
    if (state.exporting || !state.result || !state.desktop) return;
    state.exporting = true;
    els.downloadLink.classList.add("is-exporting");
    els.downloadLink.setAttribute("aria-busy", "true");
    els.downloadLabel.textContent = "正在写入导出文件夹…";
    try {
      let response;
      try {
        response = await fetch(`/api/export/${state.result.job_id}`, { method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" }, body: "{}" });
      } catch (_networkError) {
        throw new Error("无法连接本机服务，请确认桌面程序仍在运行后重试。");
      }
      const data = await readJson(response);
      if (!response.ok || !data || !data.ok) throw new Error((data && data.error && data.error.message) || `导出失败（HTTP ${response.status}），请重试。`);
      els.exportResult.classList.remove("is-hidden", "is-fallback");
      els.exportResultTitle.textContent = "Word 成稿已成功导出到所选文件夹";
      els.exportSavedPath.textContent = data.saved_path;
      els.exportWarning.classList.add("is-hidden");
      els.openFolderBtn.textContent = "打开文件夹";
      els.openFolderBtn.dataset.action = "open";
      showToast(`已成功导出：${data.filename}`);
    } catch (error) {
      els.exportResult.classList.remove("is-hidden");
      els.exportResult.classList.add("is-fallback");
      els.exportResultTitle.textContent = "导出未完成，请处理后重试";
      els.exportSavedPath.textContent = "";
      els.exportWarning.textContent = error.message || "无法写入导出文件夹，请重试。";
      els.exportWarning.classList.remove("is-hidden");
      els.openFolderBtn.textContent = "重试导出";
      els.openFolderBtn.dataset.action = "retry";
      showToast(error.message || "导出失败，请重试。");
    } finally {
      state.exporting = false;
      els.downloadLink.classList.remove("is-exporting");
      els.downloadLink.removeAttribute("aria-busy");
      refreshExportButtonLabel();
    }
  }

  els.openFolderBtn.addEventListener("click", () => {
    if (els.openFolderBtn.dataset.action === "retry") exportToFolder();
  });

  els.downloadLink.addEventListener("click", (event) => {
    if (state.desktop && state.result) {
      event.preventDefault();
      exportToFolder();
      return;
    }
    window.setTimeout(() => showToast("已开始下载成稿，请到浏览器的下载列表查看。"), 220);
  });

  els.restartBtn.addEventListener("click", () => {
    if (state.busy) return;
    state.result = null;
    clearFileOnly();
    setBusy(false);
    els.uploadControls.classList.remove("is-hidden");
    els.resultPanel.classList.add("is-hidden");
    els.report.classList.add("is-hidden");
    els.exportResult.classList.add("is-hidden");
    els.exportResult.classList.remove("is-fallback");
    els.formatBtn.classList.remove("is-loading");
    els.formatBtnText.textContent = formatIdleText();
    els.formatBtn.disabled = true;
    els.removeFile.disabled = false;
    document.getElementById("workspace").scrollIntoView({ behavior: reduceMotion ? "auto" : "smooth", block: "start" });
    window.setTimeout(() => els.dropzone.focus({ preventScroll: true }), reduceMotion ? 0 : 450);
  });

  // ---------- navigation highlight ----------
  if ("IntersectionObserver" in window && window.matchMedia("(min-width: 821px)").matches) {
    const navLinks = Array.from(document.querySelectorAll(".main-nav a"));
    const navSections = navLinks.map((link) => document.querySelector(link.getAttribute("href"))).filter(Boolean);
    const navObserver = new IntersectionObserver((entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        navLinks.forEach((link) => link.classList.toggle("is-active", link.getAttribute("href") === `#${entry.target.id}`));
      });
    }, { rootMargin: "-25% 0px -62% 0px", threshold: 0 });
    navSections.forEach((section) => navObserver.observe(section));
  }

  // custom template events
  els.rulePickerTrigger.addEventListener("click", async (event) => {
    event.stopPropagation();
    if (!state.customMeta) return;
    const menuHidden = els.rulePickerMenu.classList.contains("is-hidden");
    if (menuHidden) {
      if (!state.layoutMeta) await loadLayoutSummary();
      renderActiveRuleSelect();
      els.rulePickerMenu.classList.remove("is-hidden");
    } else {
      els.rulePickerMenu.classList.add("is-hidden");
    }
    els.rulePickerTrigger.setAttribute("aria-expanded", String(menuHidden));
  });
  els.rulePickerMenu.addEventListener("click", (event) => {
    const layoutOption = event.target.closest("[data-layout-option]");
    if (layoutOption) {
      const layoutId = layoutOption.dataset.layoutOption || null;
      closeRulePicker();
      if (layoutId) setActiveLayout(layoutId);
      return;
    }
    const option = event.target.closest("[data-rule-option]");
    if (!option) return;
    const templateId = option.dataset.ruleOption || null;
    closeRulePicker();
    setActiveRule(templateId);
  });
  document.addEventListener("click", (event) => {
    if (els.rulePicker && !els.rulePicker.contains(event.target)) closeRulePicker();
  });
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape") {
      closeRulePicker();
      closeCustomSelects();
    }
  });
  els.customTemplateList.addEventListener("click", async (event) => {
    const builtin = event.target.closest("[data-builtin]");
    if (builtin) {
      setActiveRule(null);
      return;
    }
    const item = event.target.closest("[data-template-id]");
    if (!item) return;
    if (!(await confirmCustomDiscard("切换模板"))) return;
    state.customSelected = item.dataset.templateId;
    state.editorExpanded = false;
    customFeedback("");
    renderCustomTemplateList();
    renderCustomEditor();
  });
  els.customEditorToggle.addEventListener("click", async () => {
    state.editorExpanded = !state.editorExpanded;
    if (state.editorExpanded && !hasFullCustomMeta()) {
      await ensureFullCustomMeta();
      if (!state.editorExpanded) {
        syncCustomEditorCollapsed();
        return;
      }
    }
    if (state.editorExpanded && state.editorRenderedTemplateId !== state.customSelected) {
      const template = customTemplateById(state.customSelected);
      if (template && hasFullCustomMeta()) renderCustomEditorBody(template);
    }
    syncCustomEditorCollapsed();
  });
  els.customNewBtn.addEventListener("click", createCustomTemplate);
  els.customEmptyNewBtn.addEventListener("click", createCustomTemplate);
  els.customDuplicateBtn.addEventListener("click", duplicateCustomTemplate);
  els.customDeleteBtn.addEventListener("click", deleteCustomTemplate);
  els.deleteTemplateCancelBtn.addEventListener("click", () => closeActionConfirm(false));
  els.deleteTemplateConfirmBtn.addEventListener("click", () => closeActionConfirm(true));
  els.deleteTemplateModal.addEventListener("click", (event) => {
    if (event.target === els.deleteTemplateModal) closeActionConfirm(false);
  });
  document.addEventListener("keydown", (event) => {
    if (els.deleteTemplateModal.classList.contains("is-hidden")) return;
    if (event.key === "Escape") {
      event.preventDefault();
      closeActionConfirm(false);
    } else if (event.key === "Tab") {
      event.preventDefault();
      const next = document.activeElement === els.deleteTemplateCancelBtn ? els.deleteTemplateConfirmBtn : els.deleteTemplateCancelBtn;
      next.focus({ preventScroll: true });
    }
  });
  els.customResetBtn.addEventListener("click", resetCustomTemplate);
  els.customSaveBtn.addEventListener("click", saveCustomTemplate);
  els.customExportBtn.addEventListener("click", exportCustomTemplate);
  els.customActivateBtn.addEventListener("click", () => {
    if (state.customSelected) setActiveRule(state.customSelected);
  });
  els.customAddCheckBtn.addEventListener("click", () => addCustomCheckRow());
  els.customChecksToggle.addEventListener("click", () => toggleCustomGroup("custom_checks"));
  els.customCheckList.addEventListener("click", (event) => {
    const remove = event.target.closest(".custom-check-remove");
    if (!remove) return;
    const row = remove.closest(".custom-check-row");
    if (row) {
      row.remove();
      markCustomDirty();
    }
    if (!els.customCheckList.querySelector(".custom-check-row") && !els.customCheckList.querySelector(".custom-check-empty")) {
      els.customCheckList.innerHTML = '<p class="custom-check-empty">还没有自定义检查项。点击“添加检查项”添加一条。</p>';
    }
  });
  els.customImportBtn.addEventListener("click", async () => {
    if (state.customBusy) return;
    if (state.customDirty) {
      const confirmed = await openActionConfirm({
        mark: "导",
        kicker: "MY TEMPLATES · 导入规则包",
        title: "导入规则包",
        message: "当前模板有未保存的修改，导入规则包后将丢失。仍要继续吗？",
        confirmLabel: "继续导入",
        destructive: true,
      });
      if (!confirmed) return;
    }
    els.customImportInput.click();
  });
  els.customImportInput.addEventListener("change", () => {
    const file = els.customImportInput.files && els.customImportInput.files[0];
    els.customImportInput.value = "";
    importCustomTemplate(file);
  });
  els.customInferBtn.addEventListener("click", () => {
    if (!state.customBusy && !state.inferBusy) els.customInferInput.click();
  });
  els.customInferInput.addEventListener("change", () => {
    const file = els.customInferInput.files && els.customInferInput.files[0];
    els.customInferInput.value = "";
    inferTemplateFromFile(file);
  });
  els.layoutImportBtn.addEventListener("click", () => {
    if (!state.layoutBusy) els.layoutImportInput.click();
  });
  els.layoutImportInput.addEventListener("change", () => {
    const file = els.layoutImportInput.files && els.layoutImportInput.files[0];
    els.layoutImportInput.value = "";
    importLayoutTemplate(file);
  });
  els.layoutDeleteBtn.addEventListener("click", deleteActiveLayout);
  els.layoutTemplateList.addEventListener("click", async (event) => {
    const item = event.target.closest("[data-layout-id]");
    if (!item) return;
    if (item.dataset.layoutId === (state.layoutMeta && state.layoutMeta.active)) return;
    setActiveLayout(item.dataset.layoutId);
  });
  els.inferCancelBtn.addEventListener("click", closeInferModal);
  els.inferCloseBtn.addEventListener("click", closeInferModal);
  els.inferCreateBtn.addEventListener("click", () => createInferredTemplate(false));
  els.inferCreateActiveBtn.addEventListener("click", () => createInferredTemplate(true));
  els.inferModal.addEventListener("click", (event) => {
    if (event.target === els.inferModal) closeInferModal();
  });
  document.addEventListener("keydown", (event) => {
    if (event.defaultPrevented || els.inferModal.classList.contains("is-hidden")) return;
    if (event.key === "Escape") {
      event.preventDefault();
      closeInferModal();
    }
  });
  els.inferNameInput.addEventListener("input", () => els.inferError.classList.add("is-hidden"));

  // Android WebView back key: close an open template dropdown/overlay before navigating.
  window.yelvHandleBack = () => {
    if (!els.deleteTemplateModal.classList.contains("is-hidden")) {
      closeActionConfirm(false);
      return true;
    }
    if (!els.inferModal.classList.contains("is-hidden")) {
      closeInferModal();
      return true;
    }
    const rulePickerOpen = !!(els.rulePickerMenu && !els.rulePickerMenu.classList.contains("is-hidden"));
    const customOpen = !!(els.customGroups && Array.from(els.customGroups.querySelectorAll("[data-custom-select] .rule-picker-menu")).some((menu) => !menu.classList.contains("is-hidden")));
    if (rulePickerOpen || customOpen) {
      closeRulePicker();
      closeCustomSelects();
      return true;
    }
    return false;
  };

  els.customNameInput.addEventListener("input", markCustomDirty);
  els.customGroups.addEventListener("input", markCustomDirty);
  els.customGroups.addEventListener("change", markCustomDirty);
  els.customGroups.addEventListener("click", (event) => {
    const groupToggle = event.target.closest("[data-group-toggle]");
    if (groupToggle) {
      toggleCustomGroup(groupToggle.dataset.groupToggle);
      return;
    }
    const trigger = event.target.closest("[data-custom-select-trigger]");
    if (trigger) {
      event.stopPropagation();
      const holder = trigger.closest("[data-custom-select]");
      const menu = holder ? holder.querySelector(".rule-picker-menu") : null;
      if (!holder || !menu) return;
      const willOpen = menu.classList.contains("is-hidden");
      closeCustomSelects(holder);
      closeRulePicker();
      if (willOpen) {
        menu.classList.remove("is-hidden");
      } else {
        menu.classList.add("is-hidden");
      }
      trigger.setAttribute("aria-expanded", String(willOpen));
      return;
    }
    const option = event.target.closest("[data-custom-select-option]");
    if (option) selectCustomOption(option, event.detail === 0);
  });
  document.addEventListener("click", (event) => {
    if (!event.target.closest("[data-custom-select]")) closeCustomSelects();
  });
  els.customCheckList.addEventListener("input", markCustomDirty);
  document.addEventListener("click", async (event) => {
    const link = event.target.closest('a[href="/rules"]');
    if (!link) return;
    if (state.customDirty) {
      event.preventDefault();
      if (!(await confirmCustomDiscard("查看内置规则集"))) return;
      state.customDirty = false;
      rememberResultForNavigation();
      window.location.href = link.getAttribute("href") || "/rules";
      return;
    }
    rememberResultForNavigation();
  });
  window.addEventListener("beforeunload", (event) => {
    if (!state.customDirty) return;
    event.preventDefault();
    event.returnValue = "";
  });

  // Layout templates require python-docx/lxml on the Python side. Defer that
  // import until the template area is near the viewport or the rule picker is
  // opened, so the home screen becomes usable without waiting for it.
  if ("IntersectionObserver" in window && els.layoutTemplateList) {
    const layoutObserver = new IntersectionObserver((entries, observer) => {
      if (state.layoutMeta || !entries.some((entry) => entry.isIntersecting)) return;
      observer.disconnect();
      loadLayoutSummary();
    }, { rootMargin: "240px 0px" });
    layoutObserver.observe(els.layoutTemplateList);
  }

  if (els.coverUploadBtn && els.coverInput) {
    els.coverUploadBtn.addEventListener("click", () => els.coverInput.click());
    els.coverInput.addEventListener("change", () => uploadCoverTemplate(els.coverInput.files && els.coverInput.files[0]));
  }
  if (els.coverResetBtn) els.coverResetBtn.addEventListener("click", resetCoverTemplate);

  loadRules();
  loadCustomSummary();
  loadCoverSummary();
  restoreLastResult();
  initDesktop();
})();
