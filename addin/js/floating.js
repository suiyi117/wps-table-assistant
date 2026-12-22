(function (root) {
  "use strict";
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

  function bounds(left, top, width, height) {
    if (typeof left === "number" && isFinite(left) && typeof top === "number" && isFinite(top) &&
        isFinite(width) && width >= 320 && isFinite(height) && height >= 240) {
      return { left: left, top: top, width: width, height: height };
    }
    return null;
  }

  function workArea(host) {
    // 功能区的隐藏网页可能报告虚拟屏幕尺寸。先取 ET 用户窗口，不读取选区。
    try {
      var app = host.EtApplication ? host.EtApplication() : host.Application;
      var area = app && bounds(app.Left, app.Top, app.Width, app.Height);
      if (area) return area;
    } catch (ignore) {}
    var screen = root.screen || {};
    return bounds(screen.availLeft || 0, screen.availTop || 0, screen.availWidth, screen.availHeight);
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
      var area = workArea(host), x = -1, y = -1;
      // Mac 的外框比传入的高度多出标题栏。只在创建时定位，允许用户随后移动。
      var caption = root.navigator && /^Mac/.test(root.navigator.platform) ? 28 : 0;
      width = Math.min(width, 900);
      height = Math.min(height, 680);
      if (area) {
        width = Math.min(width, Math.floor(area.width - 32));
        height = Math.min(height, Math.floor(area.height - caption - 32));
        x = Math.round(area.left + (area.width - width) / 2);
        y = Math.round(area.top + (area.height - height - caption) / 2);
      }
      dialog = owner.CreateWebDialog(dialogUrl(url), title, width, height, false, true, 2, "", 0, true, false, x, y);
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
      var windows = root.navigator && /^Win/.test(root.navigator.platform);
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
    var dialog = centeredDialog(host, url, title, width, height);
    if (dialog) return dialog;
    var screen = root.screen || {};
    if (screen.availWidth > 0) width = Math.min(width, Math.max(840, screen.availWidth - 48));
    if (screen.availHeight > 0) height = Math.min(height, Math.max(580, screen.availHeight - 64));
    var pane = floatingPane(host, url, title, width, height);
    if (pane) return pane;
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
    button.onclick = function () { root.close(); };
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
    // 四个工具的页脚：主按钮在前，行反向排列；取消紧随主按钮。
    Array.prototype.forEach.call(doc.querySelectorAll("footer.actionCard"), function (footer) {
      put(footer, footer.querySelector("#message"));
    });
    // 名称标准化各步骤的操作栏。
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

  root.TableFloating = { open: open, paneHost: paneHost, dispose: dispose, dialogUrl: dialogUrl };

  if (root.document && root.document.body && /[?&]dialog(&|$)/.test(root.location.search)) {
    root.document.body.classList.add("dialog");
    addDismiss(root.document);
  }
})(window);
