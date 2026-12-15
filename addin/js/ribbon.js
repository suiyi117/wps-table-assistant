(function (root) {
  "use strict";
  var ICONS = {
    staNames: "images/names.png",
    staMatch: "images/match.png",
    staMerge: "images/merge.png",
    staClean: "images/clean.png",
    staReconcile: "images/reconcile.png",
    staPanel: "images/panel.png",
    staGuide: "images/guide.png",
    staInspect: "images/inspect.png",
    staVersion: "images/info.png"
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

  function openPage(page, title, width, height, hash) {
    var url = pageUrl(page, hash);
    var size = fitSize(width, height || 720);
    try {
      if (root.wps.ShowDialog(url, title, size.width, size.height, false, true) === false) {
        throw new Error("WPS 未打开窗口");
      }
    } catch (e) { root.alert("无法打开" + title + "窗口，请检查 WPS 加载项环境。"); }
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
      var previous = activePane;
      if (previous && previous !== pane) {
        // 先释放旧窗格的停靠空间，避免两个网页同时参与宿主布局。
        try {
          if (previous.Visible) previous.Visible = false;
          else previous = null;
        } catch (ignore) { previous = null; }
      }
      if (pane) {
        try {
          if (pane.Visible) {
            if (panel) {
              pane.Visible = false;
              activePane = null;
            } else {
              activePane = pane;
            }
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
            } catch (ignore) {}
            pane.Visible = true;
            // Mac 由宿主同步外框与网页宽度。Windows 仅在首次显示后设置初始宽度。
            if (root.navigator && /^Win/.test(root.navigator.platform)) {
              try { pane.Width = panel ? 360 : 460; } catch (ignore) {}
            }
            panes[page] = pane;
          }
        } catch (ignore) { pane = null; }
      }
      if (pane) {
        activePane = pane;
        return;
      }
      activePane = null;
      if (previous && previous !== panes[page]) {
        try {
          previous.Visible = true;
          activePane = previous;
        } catch (ignore) {}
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
    OnMatch: function () { openPane("match", "跨表匹配", 980, 700); },
    OnNames: function () { openPane("names", "名称标准化", 1080, 700); },
    OnMerge: function () { openPage("merge", "表格汇总", 1120, 740); },
    OnClean: function () { openPage("clean", "数据清洗", 1100, 740); },
    OnReconcile: function () { openPage("reconcile", "双向名单核对", 1120, 740); },
    OnWorkflow: function () { openPage("workflow", "报名全流程", 1160, 760); },
    OnPanel: function () { openPane("panel", "工作台", 420, 660); },
    OnInspect: function () { openTool("panel", "检查选区", 440, 420, "inspect"); },
    OnGuide: function () { openTool("panel", "表格助手 · 使用指南", 440, 620, "guide"); },
    OnBoundary: function () { openTool("panel", "关于表格助手", 440, 620, "boundary"); }
  };
})(window);
