(function (root) {
  "use strict";
  var windows = !!(root.navigator && (/^Win/.test(root.navigator.platform) || /Windows/i.test(root.navigator.userAgent)));
  var tracked = [];

  function workbookWindow(host) {
    try {
      var app = host.EtApplication ? host.EtApplication() : host.Application;
      var win = app && app.ActiveWindow;
      if (!app) return null;
      var book;
      try { book = app.ActiveWorkbook; } catch (ignore) {}
      return { app: app, win: win, book: book };
    } catch (ignore) { return null; }
  }

  function restoreWindow(parent) {
    // 交还系统前台与切换表格内部活动窗口是两个动作。宿主可能只支持其中一部分。
    if (!parent) return;
    var win = parent.win, app = parent.app;
    try {
      if (app.WindowState === -4140 || (win && (win.Visible === false || win.Visible === 0 || win.WindowState === -4140))) return;
    } catch (ignore) { return; }
    try { if (typeof app.Activate === "function") app.Activate(); } catch (ignore) {}
    try { if (parent.book && typeof parent.book.Activate === "function") parent.book.Activate(); } catch (ignore) {}
    try { if (win && typeof win.Activate === "function") win.Activate(); } catch (ignore) {}
    try { if (win && typeof win.SetFocus === "function") win.SetFocus(); } catch (ignore) {}
  }

  // ShowDialog 没有可轮询的句柄。只让最近打开的窗口向打开页发送一次关闭通知。
  var pending, generation = 0;
  function windowsDialog(host, url, title, width, height, parent) {
    var size = dialogSize(host, width, height), bus, path = dialogUrl(url);
    var id = ++generation;
    if (parent && root.BroadcastChannel && root.crypto && root.setTimeout) {
      try {
        var key = Array.prototype.join.call(root.crypto.getRandomValues(new Uint32Array(4)), "-");
        bus = new root.BroadcastChannel("table-close-" + key);
        path = path.replace(/([?&])dialog(?=&|#|$)/, "$1dialog&returnTo=" + key);
        bus.onmessage = function (event) {
          if (event.data !== "closed" || pending !== bus) return;
          pending = null;
          bus.close();
          if (id !== generation || tracked.length) return;
          restoreWindow(parent);
          root.setTimeout(function () {
            if (id === generation && !tracked.length) restoreWindow(parent);
          }, 150);
        };
      } catch (ignore) { bus = null; }
    }
    try {
      // 非模态子窗口跟随 WPS 层级。仅创建时置前，选区变化期间由表格持有焦点。
      if (host.ShowDialog(path, title, size.width, size.height, false, true, 2, "", 0, true, false, true) !== false) {
        if (pending) pending.close();
        pending = bus;
        return true;
      }
    } catch (ignore) {}
    if (bus) bus.close();
    return false;
  }

  var closingParent, handedOff = false, closing = false;
  function beforeClose() {
    if (handedOff || !windows || !root.wps) return;
    handedOff = true;
    try { if (root.document.activeElement) root.document.activeElement.blur(); } catch (ignore) {}
    restoreWindow(closingParent);
    try { if (root.blur) root.blur(); } catch (ignore) {}
    var match = /[?&]returnTo=([0-9-]+)(&|$)/.exec(root.location.search);
    if (match && root.BroadcastChannel) {
      try {
        var port = new root.BroadcastChannel("table-close-" + match[1]);
        port.postMessage("closed");
        port.close();
      } catch (ignore) {}
    }
  }

  function closeDialog() {
    if (!closingParent) { root.close(); return; }
    if (closing) return;
    closing = true;
    beforeClose();
    // 先把焦点交还 WPS，再让宿主销毁当前浮窗。
    root.setTimeout(function () { root.close(); }, 80);
  }

  function watchClose(handle, parent) {
    if (!windows || !parent || !root.setInterval || !root.clearInterval) return handle;
    // 宿主的右上角关闭可能只隐藏 WebDialog，不触发网页卸载。
    var entry = { parent: parent };
    tracked.push(entry);
    var timer = root.setInterval(function () {
      try { if (handle.Visible !== false) return; } catch (ignore) {}
      root.clearInterval(timer);
      var i = tracked.indexOf(entry);
      if (i < 0) return;
      tracked.splice(i, 1);
      if (!tracked.length) restoreWindow(entry.parent);
    }, 180);
    return handle;
  }

  function paneHost(host) {
    if (!host) return null;
    if (typeof host.CreateTaskPane === "function") return host;
    if (host.Application && typeof host.Application.CreateTaskPane === "function") return host.Application;
    return null;
  }

  function dispose(pane) {
    try { pane.Visible = false; } catch (ignore) {}
    try { if (typeof pane.Delete === "function") pane.Delete(); } catch (ignore) {}
  }

  function sizePane(pane, width, height) {
    try { pane.Width = width; } catch (ignore) {}
    try { pane.Height = height; } catch (ignore) {}
  }

  function dialogSize(host, width, height) {
    // 窗口尺寸只用于限制大小。位置由 WPS 的父窗口决定，不换算屏幕原点或标题栏偏移。
    var screen = root.screen || {}, w = screen.availWidth, h = screen.availHeight;
    try {
      var app = host.EtApplication ? host.EtApplication() : host.Application;
      if (app && isFinite(app.Width) && app.Width >= 320 && isFinite(app.Height) && app.Height >= 240) {
        w = app.Width;
        h = app.Height;
      }
    } catch (ignore) {}
    return {
      width: Math.min(width, 900, w >= 320 ? Math.floor(w - 32) : 900),
      height: Math.min(height, 680, h >= 240 ? Math.floor(h - 60) : 680)
    };
  }

  function dialogUrl(url) {
    var path = url.split("#")[0], hash = url.slice(path.length);
    if (/[?&]dialog(&|$)/.test(path)) return url;
    return path + (path.indexOf("?") < 0 ? "?" : "&") + "dialog" + hash;
  }

  function centeredDialog(host, url, title, width, height) {
    var dialog;
    try {
      var owner = typeof host.CreateWebDialog === "function" ? host : host.Application;
      if (!owner || typeof owner.CreateWebDialog !== "function") return null;
      var size = dialogSize(host, width, height);
      dialog = owner.CreateWebDialog(dialogUrl(url), title, size.width, size.height,
        false, true, 2, "", 0, true, false, -1, -1);
      if (!dialog) return null;
      dialog.Visible = true;
      if (dialog.Visible === false) throw new Error();
      return dialog;
    } catch (e) {
      if (dialog) dispose(dialog);
      return null;
    }
  }

  function floatingPane(host, url, title, width, height) {
    var pane, floating = 4; // msoCTPDockPositionFloating
    try {
      var owner = paneHost(host);
      if (!owner) return null;
      pane = owner.CreateTaskPane(url, title);
      if (!pane) return null;
      pane.DockPosition = floating;
      // Mac 显示后再写宽高可能只改变外框，网页仍停留在原侧栏宽度。
      if (!windows) sizePane(pane, width, height);
      pane.Visible = true;
      // 有些版本会忽略浮动设置，避免覆盖用户正在使用的侧栏。
      if (pane.DockPosition !== floating || pane.Visible === false) throw new Error();
      if (windows) sizePane(pane, width, height);
      return pane;
    } catch (e) {
      if (pane) dispose(pane);
      return null;
    }
  }

  function open(host, url, title, width, height) {
    if (!host) return false;
    var parent = windows ? workbookWindow(host) : null;
    if (windows && typeof host.ShowDialog === "function" && windowsDialog(host, url, title, width, height, parent)) return true;
    var dialog = centeredDialog(host, url, title, width, height);
    if (dialog) return watchClose(dialog, parent);
    if (windows) {
      width = Math.min(width, 900);
      height = Math.min(height, 680);
    }
    var screen = root.screen || {};
    if (screen.availWidth > 0) width = Math.min(width, Math.max(840, screen.availWidth - 48));
    if (screen.availHeight > 0) height = Math.min(height, Math.max(580, screen.availHeight - 64));
    var pane = floatingPane(host, url, title, width, height);
    if (pane) return watchClose(pane, parent);
    if (typeof host.ShowDialog !== "function") return false;
    // 兼容无对话框和工作窗格接口的宿主。非模态子窗口，显示时提到前面。
    try {
      if (host.ShowDialog(dialogUrl(url), title, width, height, false, true) !== false) return true;
    } catch (ignore) {}
    return false;
  }

  function dismissButton(doc, label, title) {
    var button = doc.createElement("button");
    button.type = "button";
    button.className = "dismiss";
    button.textContent = label;
    button.title = title;
    button.onclick = closeDialog;
    return button;
  }

  function addDismiss(doc) {
    if (!root.wps) return;
    var added = 0;
    var closeTitle = "关闭窗口，放弃本窗口中未送回的内容";
    function put(container, before) {
      if (!container || container.querySelector(".dismiss")) return;
      container.insertBefore(dismissButton(doc, "取消", closeTitle), before || null);
      added++;
    }
    // 侧边栏降级为独立浮窗时的底部操作栏。
    Array.prototype.forEach.call(doc.querySelectorAll("footer.actionCard, footer.footBar .footBtns"), function (footer) {
      put(footer, footer.querySelector("#message"));
    });
    // 内容标准化各步骤的操作栏。
    var run = doc.getElementById("run");
    if (run) put(run, run.querySelector(".primary"));
    var extractFoot = doc.querySelector(".extractFoot");
    if (extractFoot) put(extractFoot, extractFoot.querySelector(".primary"));
    var workFooter = doc.querySelector("#work > footer");
    if (workFooter) put(workFooter, workFooter.querySelector(".primary"));
    var resultHead = doc.querySelector("#result > .resultHead");
    if (resultHead) put(resultHead, resultHead.querySelector("#copy"));
    // 侧栏页以独立浮窗打开时，在底部说明旁提供关闭入口。
    if (/[?&]floating(&|$)/.test(root.location.search)) {
      var footer = doc.querySelector("main > #content > footer");
      if (footer) {
        var close = dismissButton(doc, "关闭", closeTitle);
        close.className = "dismiss dialogClose";
        footer.appendChild(close);
        added++;
      }
    }
    // 工作台等无主操作栏的页面：底部放置关闭按钮。
    if (!added && !doc.querySelector(".frames")) {
      var main = doc.querySelector("main");
      if (main) {
        var bar = doc.createElement("div");
        bar.className = "dialogBar";
        bar.appendChild(dismissButton(doc, "关闭", closeTitle));
        main.appendChild(bar);
      }
    }
  }

  root.TableFloating = { open: open, closeDialog: closeDialog, beforeClose: beforeClose, paneHost: paneHost, dispose: dispose, dialogUrl: dialogUrl };

  if (root.document && root.document.body && /[?&]dialog(&|$)/.test(root.location.search)) {
    root.document.body.classList.add("dialog");
    addDismiss(root.document);
    // 仅真实独立浮窗交还前台。流程页的内嵌页面销毁时不能激活其他窗口。
    if (windows && root.wps && root.addEventListener && (!root.parent || root.parent === root)) {
      closingParent = workbookWindow(root.wps);
      root.addEventListener("beforeunload", beforeClose);
      root.addEventListener("pagehide", beforeClose);
    }
  }
})(window);
