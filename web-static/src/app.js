(function () {
  "use strict";
  var state = { items: [], results: [], busy: false, template: null, profileId: "network_college" };
  var types = ["自动识别", "通知", "请示", "报告", "函", "纪要", "通用材料"];
  var $ = function (id) { return document.getElementById(id); };
  var dropZone = $("dropZone"), fileInput = $("fileInput"), chooseButton = $("chooseButton");
  var queue = $("queue"), emptyState = $("emptyState"), startButton = $("startButton");
  var clearButton = $("clearButton"), summaryText = $("summaryText"), fontStatus = $("fontStatus");
  var resultsCard = $("resultsCard"), resultsBox = $("results"), downloadAllButton = $("downloadAllButton");
  var templateInput = $("templateInput"), templateButton = $("templateButton");
  var templateStatus = $("templateStatus"), templateClearButton = $("templateClearButton");
  var profileSelect = $("profileSelect"), profileDescription = $("profileDescription");
  var personalNote = $("personalNote"), personalNoteText = $("personalNoteText");
  var adminBackdrop = $("adminBackdrop"), adminPassword = $("adminPassword"), adminNoteInput = $("adminNoteInput");
  var adminStatus = $("adminStatus"), adminCancelButton = $("adminCancelButton"), adminSaveButton = $("adminSaveButton");
  var DEFAULT_PERSONAL_NOTE = "欢迎大家悄悄的用，请勿转发和传播，感谢反馈bug及优化建议";
  var ADMIN_PASSWORD_SHA256 = "b7d6086019f8f79dbcb61a9022f79d7b9dd940e3d8150627929a3ecb3a786d69";

  function setPersonalNote(value) {
    var text = String(value || "").replace(/^\s+|\s+$/g, "") || DEFAULT_PERSONAL_NOTE;
    if (text.length > 200) text = DEFAULT_PERSONAL_NOTE;
    if (personalNoteText) personalNoteText.textContent = text;
    return text;
  }

  function loadPersonalNote() {
    var value = DEFAULT_PERSONAL_NOTE;
    try { value = localStorage.getItem("gongwen-personal-note-v1") || value; } catch (_error) {}
    return setPersonalNote(value);
  }

  function openAdminSettings() {
    if (!adminBackdrop) return;
    if (adminPassword) adminPassword.value = "";
    if (adminNoteInput) adminNoteInput.value = personalNoteText ? personalNoteText.textContent : DEFAULT_PERSONAL_NOTE;
    if (adminStatus) { adminStatus.className = "admin-status"; adminStatus.textContent = ""; }
    adminBackdrop.hidden = false;
    if (adminPassword) adminPassword.focus();
  }

  function closeAdminSettings() {
    if (adminBackdrop) adminBackdrop.hidden = true;
  }

  function asciiBuffer(value) {
    var bytes = new Uint8Array(value.length);
    for (var index = 0; index < value.length; index += 1) {
      var code = value.charCodeAt(index);
      if (code > 127) return null;
      bytes[index] = code;
    }
    return bytes.buffer;
  }

  async function saveAdminNote() {
    var password = adminPassword ? adminPassword.value : "";
    var buffer = asciiBuffer(password);
    if (!buffer || !window.GongwenEngine || !window.GongwenEngine._test) {
      adminStatus.className = "admin-status error";
      adminStatus.textContent = "无法验证管理员密码。";
      return;
    }
    var digest = await window.GongwenEngine._test.sha256(buffer);
    if (digest !== ADMIN_PASSWORD_SHA256) {
      adminStatus.className = "admin-status error";
      adminStatus.textContent = "管理员密码不正确。";
      if (adminPassword) { adminPassword.select(); adminPassword.focus(); }
      return;
    }
    var value = String(adminNoteInput ? adminNoteInput.value : "").replace(/^\s+|\s+$/g, "") || DEFAULT_PERSONAL_NOTE;
    if (value.length > 200) {
      adminStatus.className = "admin-status error";
      adminStatus.textContent = "悬停文字不能超过 200 个字符。";
      return;
    }
    setPersonalNote(value);
    try {
      localStorage.setItem("gongwen-personal-note-v1", value);
    } catch (_error) {
      adminStatus.className = "admin-status error";
      adminStatus.textContent = "浏览器禁止本地保存，本次修改只在当前页面有效。";
      return;
    }
    closeAdminSettings();
  }

  function selectedProfileName() {
    if (!profileSelect || profileSelect.selectedIndex < 0) return "网络学院文本材料格式规范";
    return profileSelect.options[profileSelect.selectedIndex].text;
  }

  function updateProfileDescription() {
    if (!profileDescription) return;
    var descriptions = {
      network_college: "按网络学院规范设置常规页边距、固定30磅行距，正文和四级标题均首行缩进2字符。",
      gbt9704: "按 GB/T 9704-2012 设置公文页面、字体、字号、表格与四级大纲。",
      academic: "采用常用论文页边距、宋体类正文和黑体类分级标题，并保留安全保护规则。",
      legal: "采用常用法律文书页边距、宋体类正文及黑体类一二级标题。"
    };
    profileDescription.textContent = descriptions[state.profileId] || descriptions.network_college;
  }

  function updateTemplateStatus() {
    if (!templateStatus) return;
    if (!state.template) {
      templateStatus.className = "status-line pending";
      templateStatus.textContent = "当前使用：" + selectedProfileName();
      if (templateClearButton) templateClearButton.hidden = true;
      return;
    }
    var count = Object.keys(state.template.roles || {}).length;
    var ready = state.template.ready !== false;
    templateStatus.className = "status-line " + (ready ? "ok" : "error");
    templateStatus.textContent = ready
      ? "已载入：" + state.template.name + "（识别 " + count + " 类格式，字体已严格匹配）"
      : "样稿已识别，但缺少同名字体：" + (state.template.unresolvedFonts || []).join("、");
    if (templateClearButton) templateClearButton.hidden = false;
  }

  function saveTemplateLocally() {
    try {
      if (state.template) localStorage.setItem("gongwen-standard-template-v1", JSON.stringify(state.template));
      else localStorage.removeItem("gongwen-standard-template-v1");
    } catch (_error) {
      // Some office-network file:// policies disable persistent storage. The
      // template still remains active for the current page session.
    }
  }

  async function loadTemplate(file) {
    if (!file || state.busy) return;
    templateStatus.className = "status-line pending";
    templateStatus.textContent = "正在分析标准样稿…";
    try {
      state.template = await window.GongwenEngine.inspectTemplate(file);
      saveTemplateLocally();
      updateTemplateStatus();
    } catch (error) {
      state.template = null;
      templateStatus.className = "status-line error";
      templateStatus.textContent = error && error.message ? error.message : String(error);
    }
    templateInput.value = "";
  }

  function formatSize(bytes) {
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(0) + " KB";
    return (bytes / 1024 / 1024).toFixed(1) + " MB";
  }

  function escapeHtml(value) {
    return String(value == null ? "" : value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function downloadBlob(blob, name) {
    if (window.navigator && window.navigator.msSaveOrOpenBlob) {
      window.navigator.msSaveOrOpenBlob(blob, name);
      return;
    }
    var objectUrl = window.URL || window.webkitURL;
    if (!objectUrl || !objectUrl.createObjectURL) throw new Error("当前浏览器不支持保存生成文件，请使用兼容版 Edge、IE 11 或桌面程序");
    var url = objectUrl.createObjectURL(blob);
    var anchor = document.createElement("a");
    anchor.href = url; anchor.download = name; anchor.style.display = "none";
    document.body.appendChild(anchor); anchor.click();
    if (anchor.parentNode) anchor.parentNode.removeChild(anchor);
    setTimeout(function () { objectUrl.revokeObjectURL(url); }, 30000);
  }

  function updateFontStatus() {
    var pack = window.GONGWEN_PRIVATE_FONTS;
    if (!pack || !pack.ready || !pack.fonts) {
      fontStatus.className = "status-line error";
      fontStatus.textContent = "内置字体包缺失，无法开始整理";
      return false;
    }
    var required = ["title", "body", "hei", "kai", "fallback"];
    var missing = required.filter(function (role) {
      var font = pack.fonts[role];
      return !font || (!font.archiveBase64 && !font.base64);
    });
    if (missing.length) {
      fontStatus.className = "status-line error";
      fontStatus.textContent = "字体包不完整：" + missing.join("、");
      return false;
    }
    fontStatus.className = "status-line ok";
    fontStatus.textContent = "5 款字体已内置，可完整嵌入 DOCX";
    return true;
  }

  function renderQueue() {
    emptyState.hidden = state.items.length > 0;
    queue.hidden = state.items.length === 0;
    queue.innerHTML = "";
    state.items.forEach(function (item, index) {
      var row = document.createElement("div"); row.className = "queue-item";
      var statusClass = item.error ? "error" : (item.inspection ? "ok" : "warn");
      var statusText = item.error ? item.error : (item.inspection ? "分析完成" : "正在分析…");
      var analysis = item.inspection && item.inspection.analysis;
      var options = types.map(function (type) {
        var selected = item.overrideType === type || (!item.overrideType && type === "自动识别") ? " selected" : "";
        return "<option" + selected + ">" + type + "</option>";
      }).join("");
      row.innerHTML = "<div class='file-main'><div class='file-name'>" + escapeHtml(item.file.name) + "</div><div class='file-meta'><span class='pill'>" + formatSize(item.file.size) + "</span><span class='pill " + statusClass + "'>" + escapeHtml(statusText) + "</span>" + (analysis ? "<span class='pill'>识别：" + escapeHtml(analysis.documentType) + " · " + Math.round(analysis.confidence * 100) + "%</span><span class='pill'>表格 " + analysis.tableCount + " 个</span>" : "") + "</div>" + (item.progressText ? "<div class='progress'><span style='width:" + item.progress + "%'></span></div><div class='result-message'>" + escapeHtml(item.progressText) + "</div>" : "") + "</div><div class='row-actions'><select aria-label='手动选择文种' data-type-index='" + index + "' " + (state.busy ? "disabled" : "") + ">" + options + "</select><button class='text-button' data-remove-index='" + index + "' " + (state.busy ? "disabled" : "") + ">移除</button></div>";
      queue.appendChild(row);
    });
    clearButton.disabled = !state.items.length || state.busy;
    var ready = state.items.filter(function (item) { return item.inspection && !item.error; }).length;
    var templateReady = !state.template || state.template.ready !== false;
    startButton.disabled = state.busy || !state.items.length || ready !== state.items.length || !updateFontStatus() || !templateReady;
    startButton.textContent = state.busy ? "正在整理…" : "开始整理";
    summaryText.textContent = state.busy ? "文件只在当前浏览器页面内处理，请勿关闭页面" : (state.items.length ? "已添加 " + state.items.length + " 份文件，" + ready + " 份可处理" : "添加文件后即可开始");
  }

  async function addFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    for (var i = 0; i < files.length; i += 1) {
      var file = files[i];
      var duplicate = state.items.some(function (item) { return item.file.name === file.name && item.file.size === file.size && item.file.lastModified === file.lastModified; });
      if (duplicate) continue;
      var item = { file: file, inspection: null, error: "", overrideType: "" };
      state.items.push(item); renderQueue();
      try { item.inspection = await window.GongwenEngine.inspect(file); }
      catch (error) { item.error = error && error.message ? error.message : String(error); }
      renderQueue();
    }
    fileInput.value = "";
  }

  function renderResults() {
    resultsCard.hidden = state.results.length === 0;
    resultsBox.innerHTML = "";
    state.results.forEach(function (entry, index) {
      var row = document.createElement("div"); row.className = "result-item";
      if (entry.error) {
        row.innerHTML = "<div class='file-main'><div class='file-name'>" + escapeHtml(entry.sourceName) + "</div><div class='result-message' style='color:var(--red)'>处理失败：" + escapeHtml(entry.error) + "</div></div>";
      } else {
        row.innerHTML = "<div class='file-main'><div class='file-name'>" + escapeHtml(entry.outputName) + "</div><div class='file-meta'><span class='pill ok'>处理成功</span><span class='pill'>修改 " + entry.changedCount + " 项</span><span class='pill warn'>提示 " + entry.warningCount + " 项</span><span class='pill'>" + formatSize(entry.outputBlob.size) + "</span></div></div><div class='download-actions'><button class='secondary' data-download-doc='" + index + "'>下载 DOCX</button><button class='secondary' data-download-report='" + index + "'>检查报告</button></div>";
      }
      resultsBox.appendChild(row);
    });
    downloadAllButton.hidden = state.results.filter(function (item) { return !item.error; }).length < 2;
  }

  async function startProcessing() {
    if (state.busy || startButton.disabled) return;
    state.busy = true; state.results = []; renderResults(); renderQueue();
    for (var i = 0; i < state.items.length; i += 1) {
      var item = state.items[i];
      item.progress = 0; item.progressText = "准备处理"; renderQueue();
      try {
        var result = await window.GongwenEngine.process(item.inspection, item.overrideType && item.overrideType !== "自动识别" ? item.overrideType : "", state.template, function (percent, text) {
          item.progress = percent; item.progressText = text; renderQueue();
        }, state.profileId);
        state.results.push(result);
      } catch (error) {
        state.results.push({ sourceName: item.file.name, error: error && error.message ? error.message : String(error) });
        item.progressText = "未完成：" + state.results[state.results.length - 1].error;
      }
      renderResults(); renderQueue();
    }
    state.busy = false; renderQueue(); renderResults();
  }

  async function downloadAll() {
    var good = state.results.filter(function (item) { return !item.error; });
    if (good.length < 2) return;
    var zip = new JSZip();
    good.forEach(function (item) { zip.file(item.outputName, item.outputBlob); zip.file(item.reportName, item.reportBlob); });
    var summaryRows = good.map(function (item) { return "<tr><td>" + escapeHtml(item.sourceName) + "</td><td>" + escapeHtml(item.documentType) + "</td><td>" + item.changedCount + "</td><td>" + item.warningCount + "</td></tr>"; }).join("");
    zip.file("批量处理汇总.html", "<!doctype html><meta charset='utf-8'><title>批量处理汇总</title><style>body{font-family:Microsoft YaHei;margin:36px}table{border-collapse:collapse;width:100%}th,td{padding:10px;border:1px solid #ddd;text-align:left}</style><h1>批量处理汇总</h1><p>全部文件均在本地浏览器处理。</p><table><tr><th>原文件</th><th>识别文种</th><th>修改</th><th>提示</th></tr>" + summaryRows + "</table>");
    var blob = await zip.generateAsync({ type: "blob", compression: "DEFLATE", compressionOptions: { level: 6 } });
    downloadBlob(blob, "公文格式整理结果_" + new Date().toISOString().replace(/[-:]/g, "").slice(0, 15) + ".zip");
  }

  chooseButton.addEventListener("click", function (event) { event.stopPropagation(); fileInput.click(); });
  dropZone.addEventListener("click", function () { if (!state.busy) fileInput.click(); });
  dropZone.addEventListener("keydown", function (event) { if ((event.key === "Enter" || event.key === " ") && !state.busy) { event.preventDefault(); fileInput.click(); } });
  fileInput.addEventListener("change", function () { addFiles(fileInput.files); });
  ["dragenter", "dragover"].forEach(function (name) { dropZone.addEventListener(name, function (event) { event.preventDefault(); if (!state.busy) dropZone.classList.add("dragging"); }); });
  ["dragleave", "drop"].forEach(function (name) { dropZone.addEventListener(name, function (event) { event.preventDefault(); dropZone.classList.remove("dragging"); }); });
  dropZone.addEventListener("drop", function (event) { if (!state.busy) addFiles(event.dataTransfer.files); });
  queue.addEventListener("change", function (event) { var index = event.target.getAttribute("data-type-index"); if (index != null) state.items[Number(index)].overrideType = event.target.value; });
  queue.addEventListener("click", function (event) { var index = event.target.getAttribute("data-remove-index"); if (index != null && !state.busy) { state.items.splice(Number(index), 1); renderQueue(); } });
  clearButton.addEventListener("click", function () { if (!state.busy) { state.items = []; state.results = []; renderQueue(); renderResults(); } });
  startButton.addEventListener("click", startProcessing);
  resultsBox.addEventListener("click", function (event) {
    var docIndex = event.target.getAttribute("data-download-doc"), reportIndex = event.target.getAttribute("data-download-report");
    if (docIndex != null) downloadBlob(state.results[Number(docIndex)].outputBlob, state.results[Number(docIndex)].outputName);
    if (reportIndex != null) downloadBlob(state.results[Number(reportIndex)].reportBlob, state.results[Number(reportIndex)].reportName);
  });
  downloadAllButton.addEventListener("click", downloadAll);
  if (templateButton && templateInput) {
    templateButton.addEventListener("click", function () { if (!state.busy) templateInput.click(); });
    templateInput.addEventListener("change", function () { if (templateInput.files && templateInput.files[0]) loadTemplate(templateInput.files[0]); });
  }
  if (templateClearButton) templateClearButton.addEventListener("click", function () { state.template = null; saveTemplateLocally(); updateTemplateStatus(); });
  if (profileSelect) profileSelect.addEventListener("change", function () {
    state.profileId = profileSelect.value || "network_college";
    try { localStorage.setItem("gongwen-builtin-profile-v2", state.profileId); } catch (_error) {}
    updateProfileDescription();
    updateTemplateStatus();
  });
  if (personalNote) {
    personalNote.addEventListener("click", openAdminSettings);
    personalNote.addEventListener("keydown", function (event) {
      if (event.key === "Enter" || event.key === " ") { event.preventDefault(); openAdminSettings(); }
    });
  }
  if (adminCancelButton) adminCancelButton.addEventListener("click", closeAdminSettings);
  if (adminSaveButton) adminSaveButton.addEventListener("click", saveAdminNote);
  if (adminBackdrop) adminBackdrop.addEventListener("click", function (event) { if (event.target === adminBackdrop) closeAdminSettings(); });
  loadPersonalNote();
  if (!window.GongwenEngine) {
    fontStatus.className = "status-line error";
    fontStatus.textContent = "处理引擎未能加载，请改用兼容版单文件页面";
    startButton.disabled = true;
  } else {
    try {
      var savedTemplate = localStorage.getItem("gongwen-standard-template-v1");
      if (savedTemplate) state.template = JSON.parse(savedTemplate);
      var savedProfile = localStorage.getItem("gongwen-builtin-profile-v2");
      if (savedProfile && profileSelect && profileSelect.querySelector("option[value='" + savedProfile + "']")) {
        state.profileId = savedProfile;
        profileSelect.value = savedProfile;
      }
    } catch (_error) { state.template = null; }
    updateProfileDescription();
    updateTemplateStatus();
    updateFontStatus(); renderQueue();
    var compatibility = $("compatibilityStatus");
    if (compatibility) compatibility.textContent = "浏览器兼容检查通过，可离线读取 DOCX";
  }
})();
