(function (root) {
  "use strict";
  var ICONS = {
    staNames: "images/names.png",
    staClean: "images/clean.png",
    staMatch: "images/match.png",
    staReconcile: "images/reconcile.png",
    staQuickTrim: "images/trim.png",
    staHighlight: "images/highlight.png",
    staFreeze: "images/freeze.png",
    staUndo: "images/undo.png",
    staGuide: "images/guide.png",
    staVersion: "images/info.png"
  };
  var panes = {}, activePane;

  if (root.TableWriter && typeof root.TableWriter.startUndoHub === "function") {
    root.TableWriter.startUndoHub(root.wps);
  }

  function pageUrl(page, hash) {
    var base = root.location.href.split(/[?#]/)[0].replace(/[^/]*$/, "ui/" + page + ".html");
    return hash ? base + "#" + hash : base;
  }

  function openPage(page, title, width, height, hash) {
    var url = page === "names" ?
      pageUrl("dock") + "?floating#" + page : pageUrl(page, hash);
    try {
      if (!root.TableFloating.open(root.wps, url, title, width, height)) throw new Error();
    } catch (e) { root.alert("无法打开" + title + "窗口，请检查 WPS 加载项环境。"); }
  }

  function openPane(page, title, width, height, winWidth) {
    var host = root.TableFloating.paneHost(root.wps), pane = panes[page];
    var url = page === "names" ? pageUrl("dock", "names") : pageUrl(page);
    if (host) {
      var previous = activePane;
      if (previous && previous !== pane) {
        try {
          if (previous.Visible) previous.Visible = false;
          else previous = null;
        } catch (ignore) { previous = null; }
      }
      if (pane) {
        try {
          if (pane.Visible) {
            activePane = pane;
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
            if (root.navigator && /^Win/.test(root.navigator.platform)) {
              try { pane.Width = winWidth || 440; } catch (ignore) {}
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

  function inform(msg) {
    if (typeof root.alert === "function") root.alert(msg);
  }

  function runQuick(fn) {
    if (!root.TableWriter) {
      inform("写入模块尚未加载，请重启 WPS 后重试。");
      return;
    }
    try {
      fn();
    } catch (e) {
      inform(e && e.message ? e.message : "操作失败，请检查当前选区。");
    }
  }

  root.ribbon = {
    OnAddinLoad: function () {
      if (root.TableWriter && typeof root.TableWriter.startUndoHub === "function") {
        root.TableWriter.startUndoHub(root.wps);
      }
      return true;
    },
    GetImage: getImage,
    OnNames: function () { openPane("names", "内容标准化", 1080, 700, 460); },
    OnClean: function () { openPane("clean", "数据清洗", 900, 680, 420); },
    OnMatch: function () { openPane("match", "跨表匹配 · 公式助手", 900, 680, 440); },
    OnReconcile: function () { openPane("reconcile", "双向核对 · 公式助手", 900, 680, 450); },
    OnQuickTrim: function () {
      runQuick(function () {
        var res = root.TableWriter.quickCleanWhitespace(root.wps);
        if (!res.changed) {
          inform("当前选区未发现多余空格或不可见字符，无需写入。");
        } else {
          inform("已清理 " + res.changed + " / " + res.total + " 处空白，结果写入空白列 " + res.address + "（可随时点「撤回写入」还原）。");
        }
      });
    },
    OnHighlightExceptions: function () {
      runQuick(function () {
        var res = root.TableWriter.applyExceptionHighlight(root.wps);
        if (res.alreadyHighlighted) {
          inform(res.address + " 已存在动态异常标色规则，无需重复添加。");
        } else {
          inform("已为 " + res.address + " 添加 " + res.addedCount + " 条动态异常标色规则（修复数据后自动消色，可点「撤回写入」移除）。");
        }
      });
    },
    OnFreezeFormulas: function () {
      runQuick(function () {
        var res = root.TableWriter.freezeSelectionFormulas(root.wps);
        if (!res.cancelled) {
          inform("已将 " + res.address + " 中的 " + res.formulaCount + " 个公式单元格固化为纯值（可点「撤回写入」恢复原公式）。");
        }
      });
    },
    OnUndoWrite: function () {
      runQuick(function () {
        var msg = root.TableWriter.undoLast(root.wps);
        inform(msg);
      });
    },
    OnGuide: function () { openPage("panel", "表格助手 · 使用指南", 460, 620, "guide"); },
    OnBoundary: function () { openPage("panel", "关于表格助手", 460, 620, "boundary"); }
  };
})(window);
