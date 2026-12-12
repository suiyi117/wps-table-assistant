(function (root) {
  "use strict";
  function openTool(page, title, width) {
    var url = root.location.href.split(/[?#]/)[0].replace(/[^/]*$/, "ui/" + page + ".html");
    try {
      if (root.wps.ShowDialog(url, title, width, 680, false, true) === false) {
        throw new Error("WPS 未打开窗口");
      }
    } catch (e) { root.alert("无法打开" + title + "窗口，请检查 WPS 加载项环境。"); }
  }
  root.ribbon = {
    OnAddinLoad: function () { return true; },
    OnMatch: function () { openTool("match", "智能匹配", 940); },
    OnNames: function () { openTool("names", "名称匹配", 1040); }
  };
})(window);
