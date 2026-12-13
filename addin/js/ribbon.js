(function (root) {
  "use strict";
  var ICONS = {
    staNames: "images/names.png",
    staMatch: "images/match.png",
    staPanel: "images/panel.png",
    staGuide: "images/guide.png",
    staBoundary: "images/shield.png"
  };
  var panes = {}, activePane;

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
    var url = page === "panel" ? pageUrl(page, hash) : pageUrl("dock") + "?floating#" + page;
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

  function openPane(page, title, width, height) {
    var host = taskPaneHost(), pane = panes[page], panel = page === "panel";
    var url = panel ? pageUrl("panel") : pageUrl("dock", page);
    if (host) {
      if (pane) {
        try {
          if (panel && pane.Visible) {
            pane.Visible = false;
            return;
          }
          pane.Visible = true;
        } catch (ignore) { pane = null; }
      }
      if (!pane) {
        try {
          pane = host.CreateTaskPane(url, title);
          if (pane) {
            try {
              var wps = root.wps;
              pane.DockPosition = (wps.Enum && wps.Enum.msoCTPDockPositionRight) ||
                (wps.Application && wps.Application.Enum && wps.Application.Enum.JSKsoEnum_msoCTPDockPositionRight) || 2;
              pane.Width = panel ? 360 : 460;
            } catch (ignore) {}
            pane.Visible = true;
            panes[page] = pane;
          }
        } catch (ignore) { pane = null; }
      }
      if (pane) {
        if (activePane && activePane !== pane) {
          try { activePane.Visible = false; } catch (ignore) {}
        }
        activePane = pane;
        return;
      }
    }
    openTool(page, title, width, height);
  }

  function getImage(control) {
    var id = control && (control.Id || control.id);
    return (id && ICONS[id]) || "";
  }

  root.ribbon = {
    OnAddinLoad: function () { return true; },
    GetImage: getImage,
    OnMatch: function () { openPane("match", "智能匹配", 980, 700); },
    OnNames: function () { openPane("names", "名称匹配", 1080, 700); },
    OnPanel: function () { openPane("panel", "表格助手", 420, 660); },
    OnGuide: function () { openTool("panel", "表格助手 · 使用指南", 440, 620, "guide"); },
    OnBoundary: function () { openTool("panel", "表格助手 · 只读边界", 440, 620, "boundary"); }
  };
})(window);
