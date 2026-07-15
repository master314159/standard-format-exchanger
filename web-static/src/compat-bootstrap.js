(function () {
  "use strict";
  function show(message) {
    var status = document.getElementById("compatibilityStatus");
    var summary = document.getElementById("summaryText");
    if (status) { status.className = "status-line error"; status.innerText = message; }
    if (summary) summary.innerText = message;
  }
  window.GONGWEN_SHOW_COMPAT_ERROR = show;
  window.onerror = function (message) {
    show("页面组件加载失败：" + String(message || "未知错误") + "。请打开兼容版单文件页面，或使用桌面程序。");
    return false;
  };
  if (typeof Uint8Array === "undefined" || typeof Blob === "undefined" || typeof DOMParser === "undefined") {
    show("当前浏览器版本过旧，缺少本地 DOCX 处理能力；请使用 IE 11、Edge 或桌面程序。");
  }
})();
