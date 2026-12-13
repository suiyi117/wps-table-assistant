(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var host = root.wps;

  function showNotice(text) {
    var box = get("panelNotice");
    box.hidden = !text;
    box.textContent = text;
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

  function launch(page, title, width, height) {
    showNotice("");
    if (!root.location.hash && host && (host.CreateTaskPane || (host.Application && host.Application.CreateTaskPane))) {
      root.location.replace("dock.html?from=panel#" + page);
      return;
    }
    var url = root.location.href.split(/[?#]/)[0].replace(/[^/]*$/, "dock.html?floating#" + page);
    if (host && typeof host.ShowDialog === "function") {
      var size = fitSize(width, height);
      try {
        if (host.ShowDialog(url, title, size.width, size.height, false, true) === false) {
          throw new Error("WPS 未打开窗口");
        }
      } catch (e) {
        showNotice("无法打开" + title + "窗口，请检查 WPS 加载项环境。");
      }
      return;
    }
    root.location.href = url;
  }

  function inspectSelection() {
    var box = get("selectionResult");
    if (!host) return;
    try {
      var app = host.EtApplication ? host.EtApplication() : host.Application;
      var range = app && app.Selection;
      var rows = range && range.Rows && Number(range.Rows.Count);
      var cols = range && range.Columns && Number(range.Columns.Count);
      var areas = range && range.Areas ? Number(range.Areas.Count) : 1;
      if (!rows || !cols) throw new Error("未检测到有效单元格选区");
      var addr = "";
      var sheet = "";
      try {
        addr = root.TableInput.rangeAddress(range);
        sheet = range.Worksheet && range.Worksheet.Name ? range.Worksheet.Name + "!" : "";
      } catch (ignore) {}
      var prefix = (sheet || addr ? sheet + addr + " · " : "") + rows + " 行 × " + cols + " 列";
      if (areas !== 1) {
        box.className = "selectionBox warn";
        box.textContent = prefix + "（检测到 " + areas + " 个不连续区域，请改选连续区域）";
        return;
      }
      if (rows > 10000) {
        box.className = "selectionBox warn";
        box.textContent = prefix + "（超过 10,000 行上限，请分批选择）";
        return;
      }
      var hint = cols === 1 ? "适合「名称匹配」单列读取" :
        cols === 2 ? "适合「智能匹配」待查名单（来源名单需至少 3 列）" :
        "适合「智能匹配」待查或来源名单";
      box.className = "selectionBox ok";
      box.textContent = prefix + " · " + hint;
    } catch (e) {
      box.className = "selectionBox warn";
      box.textContent = "未能读取选区概况，请先在工作表中选中连续单元格后重试。";
    }
  }

  function activateTab(name, focusCard) {
    var isBoundary = name === "boundary";
    get("tabGuide").setAttribute("aria-selected", String(!isBoundary));
    get("tabBoundary").setAttribute("aria-selected", String(isBoundary));
    get("guideSection").hidden = isBoundary;
    get("boundarySection").hidden = !isBoundary;
    var card = get("infoCard");
    if (focusCard && card) {
      card.className = "card infoCard highlight";
      if (card.scrollIntoView) card.scrollIntoView(true);
    } else if (card) {
      card.className = "card infoCard";
    }
  }

  function syncHash() {
    var hash = (root.location.hash || "").replace(/^#/, "");
    if (hash === "boundary" || hash === "guide") activateTab(hash, true);
  }

  var badge = get("envBadge");
  if (host) {
    badge.textContent = "WPS 表格 · 只读";
    badge.className = "envBadge wps";
    get("selectionCard").hidden = false;
  }

  get("inspectSelection").onclick = inspectSelection;
  get("openNames").onclick = function () { launch("names", "名称匹配", 1080, 700); };
  get("openMatch").onclick = function () { launch("match", "智能匹配", 980, 700); };
  get("tabGuide").onclick = function () { activateTab("guide", false); };
  get("tabBoundary").onclick = function () { activateTab("boundary", false); };
  root.onhashchange = syncHash;
  syncHash();
})(window);
