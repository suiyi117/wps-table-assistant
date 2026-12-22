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

  function openPage(page, title, width, height, hash) {
    var url = page === "names" || page === "match" ?
      pageUrl("dock") + "?floating#" + page : pageUrl(page, hash);
    try {
      if (!root.TableFloating.open(root.wps, url, title, width, height)) throw new Error();
    } catch (e) { root.alert("无法打开" + title + "窗口，请检查 WPS 加载项环境。"); }
  }

  function openPane(page, title, width, height) {
    var host = root.TableFloating.paneHost(root.wps), pane = panes[page], panel = page === "panel";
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
    openPage(page, title, width, height);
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
    OnInspect: function () { openPage("panel", "检查选区", 440, 420, "inspect"); },
    OnGuide: function () { openPage("panel", "表格助手 · 使用指南", 440, 620, "guide"); },
    OnBoundary: function () { openPage("panel", "关于表格助手", 440, 620, "boundary"); }
  };
})(window);
