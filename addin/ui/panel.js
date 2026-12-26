(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var host = root.wps;

  function showNotice(text) {
    var box = get("panelNotice");
    if (!box) return;
    box.hidden = !text;
    box.textContent = text;
  }

  function launch(page, title, width, height) {
    showNotice("");
    var path = page === "names" ? "dock.html?floating#names" : page + ".html";
    var url = root.location.href.split(/[?#]/)[0].replace(/[^/]*$/, path);
    if (!host) {
      root.location.href = url;
      return;
    }
    try {
      if (!root.TableFloating.open(host, url, title, width, height)) throw new Error();
    } catch (e) {
      showNotice("无法打开" + title + "窗口，请检查 WPS 加载项环境。");
    }
  }

  function activateTab(name) {
    var isBoundary = name === "boundary";
    get("tabGuide").setAttribute("aria-selected", String(!isBoundary));
    get("tabBoundary").setAttribute("aria-selected", String(isBoundary));
    get("guideSection").hidden = isBoundary;
    get("boundarySection").hidden = !isBoundary;
  }

  function syncHash() {
    var hash = (root.location.hash || "").replace(/^#/, "");
    var help = hash === "boundary" || hash === "guide";
    get("tools").hidden = help;
    get("infoCard").hidden = false;
    if (help) activateTab(hash);
  }

  var badge = get("envBadge");
  if (host && badge) {
    badge.textContent = "WPS 表格";
    badge.className = "envBadge wps";
  }

  if (get("openNames")) get("openNames").onclick = function () { launch("names", "内容标准化", 1080, 700); };
  if (get("openClean")) get("openClean").onclick = function () { launch("clean", "数据清洗", 900, 680); };
  if (get("openMatch")) get("openMatch").onclick = function () { launch("match", "跨表匹配 · 公式助手", 900, 680); };
  if (get("openReconcile")) get("openReconcile").onclick = function () { launch("reconcile", "双向核对 · 公式助手", 900, 680); };
  get("tabGuide").onclick = function () { activateTab("guide"); };
  get("tabBoundary").onclick = function () { activateTab("boundary"); };
  root.onhashchange = syncHash;
  syncHash();
})(window);
