(function (root) {
  "use strict";
  var ICONS = {
    staNames: "images/names.png",
    staMatch: "images/match.png",
    staPanel: "images/panel.png",
    staGuide: "images/guide.png",
    staBoundary: "images/shield.png"
  };
  var panelPane = null;

  function pageUrl(page, hash) {
    var base = root.location.href.split(/[?#]/)[0].replace(/[^/]*$/, "ui/" + page + ".html");
    return hash ? base + "#" + hash : base;
  }

  function fitSize(width, height) {
    var w = width, h = height;
    try {
      if (root.screen && root.screen.availWidth > 0) {
        w = Math.max(Math.min(w, root.screen.availWidth - 48), Math.min(w, 840));
      }
      if (root.screen && root.screen.availHeight > 0) {
        h = Math.max(Math.min(h, root.screen.availHeight - 64), Math.min(h, 580));
      }
    } catch (ignore) {}
    return { width: w, height: h };
  }

  function openTool(page, title, width, height, hash) {
    var url = pageUrl(page, hash);
    var size = fitSize(width, height || 700);
    try {
      if (root.wps.ShowDialog(url, title, size.width, size.height, false, true) === false) {
        throw new Error("WPS 未打开窗口");
      }
    } catch (e) { root.alert("无法打开" + title + "窗口，请检查 WPS 加载项环境。"); }
  }

  function taskPaneHost() {
    var host = root.wps;
    if (!host) return null;
    if (typeof host.CreateTaskPane === "function") return host;
    if (host.Application && typeof host.Application.CreateTaskPane === "function") return host.Application;
    return null;
  }

  function openPanel() {
    var url = pageUrl("panel");
    var host = taskPaneHost();
    if (host) {
      if (panelPane) {
        try {
          panelPane.Visible = !panelPane.Visible;
          return;
        } catch (ignore) { panelPane = null; }
      }
      try {
        panelPane = host.CreateTaskPane(url, "表格助手");
        if (panelPane) {
          try {
            var wps = root.wps;
            var dock = (wps.Enum && wps.Enum.msoCTPDockPositionRight) ||
              (wps.Application && wps.Application.Enum && wps.Application.Enum.JSKsoEnum_msoCTPDockPositionRight) || 2;
            panelPane.DockPosition = dock;
          } catch (ignore) {}
          panelPane.Visible = true;
          return;
        }
      } catch (ignore) { panelPane = null; }
    }
    openTool("panel", "表格助手", 420, 660);
  }

  function getImage(control) {
    var id = control && (control.Id || control.id);
    return (id && ICONS[id]) || "";
  }

  root.ribbon = {
    OnAddinLoad: function () { return true; },
    GetImage: getImage,
    OnMatch: function () { openTool("match", "智能匹配", 980, 700); },
    OnNames: function () { openTool("names", "名称匹配", 1080, 700); },
    OnPanel: openPanel,
    OnGuide: function () { openTool("panel", "表格助手 · 使用指南", 440, 620, "guide"); },
    OnBoundary: function () { openTool("panel", "表格助手 · 只读边界", 440, 620, "boundary"); }
  };
})(window);
