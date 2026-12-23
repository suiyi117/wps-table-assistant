(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var isBrowser = typeof document.querySelectorAll === "function";
  var standalone = isBrowser && !/^#(review|embedded)-/.test(root.location.hash);
  var columns, aliasDrafts = {}, byColumn = false, resultKeys = 2, firstRow = 0;
  var target = get("target"), source = get("source"), aliases = get("aliases");
  var output = get("body"), message = get("message");
  var filter = get("filter"), copy = get("copy"), manual = get("manual");
  var records = [], visible = [], priority = false;
  var sourceRows = [], active = null, pageSize = 20;
  var resultPage = 0, resultPageSize = 200;
  var keyCount = 2, manualKeys = false, captures = {};
  var leftTitles = [], rightTitles = [];
  var extraSelects = [], returnTitles = ["提取列"];
  var panel = get("candidates"), details = get("candidateBody");

  function countLines(text) {
    if (!text || !text.trim()) return 0;
    return text.replace(/\r\n?/g, "\n").replace(/\n$/, "").split("\n").length;
  }
  function updateCardMeta(id, text, hasHeader, width) {
    if (!isBrowser) return;
    var meta = get(id + "Meta"), card = get(id + "Card");
    var total = countLines(text);
    if (card) card.className = total ? "card has-data" : "card";
    if (!meta) return;
    if (!total) { meta.textContent = "尚未输入"; return; }
    var dataRows = hasHeader ? Math.max(0, total - 1) : total;
    meta.textContent = dataRows + " 行 · " + width + " 列";
  }
  function updateAliasMeta() {
    if (!isBrowser) return;
    var meta = get("aliasMeta");
    if (!meta) return;
    var n = aliases.value.split(/\r?\n/).filter(function (s) { return !!s.trim(); }).length;
    meta.textContent = n ? n + " 条规则" : "未配置";
  }
  function syncSelectHighlight(selects) {
    if (!isBrowser) return;
    selects.forEach(function (select) {
      select.className = select.value === "-1" ? "unmapped" : "";
    });
  }
  function syncQuickFilters() {
    if (!isBrowser) return;
    var mode = filter.value;
    var matchedCount = 0;
    records.forEach(function (row) { if (row.matched) matchedCount++; });
    var counts = { all: records.length, review: records.length - matchedCount, matched: matchedCount };
    var defs = [
      ["qfAll", "all", "全部"],
      ["qfReview", "review", "待核实"],
      ["qfMatched", "matched", "唯一命中"]
    ];
    defs.forEach(function (item) {
      var btn = get(item[0]);
      if (!btn) return;
      btn.textContent = item[2] + " " + counts[item[1]];
      btn.setAttribute("aria-pressed", String(mode === item[1]));
    });
  }
  function statusClass(status) {
    if (status === "别名匹配") return "status-alias";
    if (status === "多条待核实") return "status-multi";
    if (status === "未找到") return "status-missing";
    if (status === "缺少匹配字段") return "status-incomplete";
    return "status-exact";
  }

  function closeCandidates() {
    if (active) active.button.setAttribute("aria-expanded", "false");
    active = null;
    panel.hidden = true;
    details.textContent = get("candidateTitle").textContent = get("pageInfo").textContent = "";
  }
  function showPage(start) {
    var hits = active.hits;
    active.start = start;
    details.textContent = "";
    hits.slice(start, start + pageSize).forEach(function (index) {
      var tr = details.insertRow(-1);
      [String(index + 1)].concat(sourceRows[index]).forEach(function (v) {
        tr.insertCell(-1).textContent = v;
      });
    });
    var end = Math.min(hits.length, start + pageSize);
    get("pages").hidden = hits.length <= pageSize;
    get("previous").disabled = start === 0;
    get("next").disabled = end === hits.length;
    get("pageInfo").textContent = (start + 1) + "–" + end + " / " + hits.length;
  }
  function addCandidates(cell, row) {
    var button = document.createElement("button");
    button.type = "button";
    button.className = "candidateLink";
    button.textContent = "查看候选（" + row.hits.length + "）";
    button.setAttribute("aria-controls", "candidates");
    button.setAttribute("aria-expanded", "false");
    button.onclick = function () {
      var same = active && active.button === button;
      closeCandidates();
      if (same) return;
      active = { button: button, hits: row.hits };
      button.setAttribute("aria-expanded", "true");
      get("candidateTitle").textContent = "待查 " + row.cells[0] + " · " + row.cells.slice(1, resultKeys + 1).join(" · ") + "（" + row.hits.length + " 条候选）";
      showPage(0);
      panel.hidden = false;
      get("closeCandidates").focus();
      panel.scrollIntoView(true);
    };
    cell.appendChild(button);
  }
  get("closeCandidates").onclick = function () {
    if (!active) return;
    var button = active.button;
    closeCandidates();
    button.focus();
  };
  get("previous").onclick = function () { showPage(active.start - pageSize); };
  get("next").onclick = function () { showPage(active.start + pageSize); };
  function clearCopy() {
    manual.hidden = true;
    manual.value = get("copyStatus").textContent = "";
    if (isBrowser) {
      get("copyStatus").removeAttribute("data-state");
      copy.className = "soft";
    }
  }
  function reset() {
    if (standalone) {
      get("setup").hidden = get("startBar").hidden = false;
      get("resultSummary").hidden = get("resultBar").hidden = true;
      get("demo").hidden = false;
      get("moreMatch").hidden = (byColumn && columns ? columns.count() : keyCount) < 2;
      get("aliasCard").hidden = get("moreMatch").hidden;
    }
    closeCandidates();
    sourceRows = [];
    records = [];
    visible = [];
    clearCopy();
    if (isBrowser) get("deliver").disabled = true;
    copy.disabled = get("controls").hidden = true;
    filter.value = "all";
    get("results").hidden = true;
    resultPage = 0;
    if (isBrowser && get("resultPages")) get("resultPages").hidden = true;
    output.textContent = message.textContent = message.className = "";
  }
  function report(error) {
    if (standalone && get("startBar").hidden) reset();
    if (standalone && /别名/.test(error.message)) get("moreMatch").open = true;
    message.className = "error";
    message.textContent = error.message;
  }
  function schema(id) {
    var text = get(id).value;
    var first = text.split(/[\r\n]/, 1)[0].split("\t");
    var titles = get(id + "Header").checked ? first.map(function (v) { return v.trim(); }) : [];
    return { width: text ? first.length : id === "target" ? 2 : 3, titles: titles };
  }
  function title(info, col) {
    var name = info.titles[col];
    var number = "第 " + (col + 1) + " 列";
    return !name ? number : info.titles.indexOf(name) === info.titles.lastIndexOf(name) ? name : name + "（" + number + "）";
  }
  function populate(select, info, value) {
    select.options.length = 0;
    select.add(new Option("请选择", "-1"));
    for (var j = 0; j < info.width; j++) {
      select.add(new Option("第 " + (j + 1) + " 列" + (info.titles[j] ? " · " + info.titles[j] : ""), String(j)));
    }
    select.value = String(value >= 0 && value < info.width ? value : -1);
    select.onchange = function () { syncSelectHighlight([select]); reset(); };
    syncSelectHighlight([select]);
  }
  function bindList(id, label) {
    var field = get(id), header = get(id + "Header"), previous;
    var keys = [get(id + "0"), get(id + "1")];
    var output = id === "source" ? get("source2") : null;
    function resize() {
      if (!isBrowser) return;
      keys[1].parentNode.hidden = keyCount === 1;
      while (keys.length > Math.max(2, keyCount)) {
        var node = keys.pop().parentNode;
        node.parentNode.removeChild(node);
      }
      while (keys.length < keyCount) {
        var wrap = document.createElement("label"), select = document.createElement("select");
        wrap.textContent = "条件 " + (keys.length + 1);
        select.setAttribute("aria-label", label + wrap.textContent);
        wrap.appendChild(select);
        get(id + "Keys").insertBefore(wrap, output ? output.parentNode : null);
        keys.push(select);
        populate(select, schema(id), -1);
      }
    }
    function refresh(force) {
      reset();
      var info = schema(id), signature = JSON.stringify(info);
      updateCardMeta(id, field.value, header.checked, info.width);
      if (!force && previous === signature) return;
      previous = signature;
      var names = ["姓名", "单位"];
      function preferred(name, index) {
        if (!header.checked) return index;
        var col = info.titles.indexOf(name);
        if (col >= 0) return info.titles.lastIndexOf(name) === col ? col : -1;
        if (info.titles.indexOf("姓名") >= 0 || info.titles.indexOf("单位") >= 0) return -1;
        return index;
      }
      keys.forEach(function (select, i) { populate(select, info, preferred(names[i] || "条件 " + (i + 1), i)); });
      if (output) populate(output, info, preferred("提取列", keyCount));
    }
    field.oninput = function () {
      captures[id] = null;
      get(id === "target" ? "appendTarget" : "appendSource").hidden = true;
      autoKeys();
      refresh(false);
    };
    header.onchange = function () { refresh(false); };
    refresh(true);
    return {
      keys: keys, resize: resize,
      refresh: function () { refresh(true); },
      sync: function () { syncSelectHighlight(output ? keys.concat(output) : keys); },
      columns: function () { return keys.slice(0, keyCount).map(function (sel) { return Number(sel.value); }); }
    };
  }
  var leftList = bindList("target", "待查名单");
  var rightList = bindList("source", "来源名单");
  function alignPairs() {
    var grid = get("tablePairs");
    grid.hidden = false;
    grid.textContent = "";
    leftList.keys.forEach(function (select, i) {
      var row = document.createElement("div"), equal = document.createElement("span");
      row.className = "mapGrid";
      row.hidden = i >= keyCount;
      equal.className = "equals";
      equal.textContent = "＝";
      row.appendChild(select.parentNode);
      row.appendChild(equal);
      row.appendChild(rightList.keys[i].parentNode);
      grid.appendChild(row);
    });
  }
  function setKeys(count, preserve) {
    keyCount = count;
    leftList.resize();
    rightList.resize();
    if (standalone) alignPairs();
    if (isBrowser) {
      get("aliasCard").hidden = count === 1;
      get("removeKey").disabled = count === 1;
      get("keyInfo").textContent = count === 1 ? "按单列匹配" : count + " 个条件须同时满足";
    }
    if (!preserve) { leftList.refresh(); rightList.refresh(); }
    reset();
  }
  function autoKeys() {
    if (manualKeys) return;
    var count = (target.value && schema("target").width === 1 || source.value && schema("source").width <= 2) ? 1 : 2;
    if (count !== keyCount) setKeys(count, false);
  }
  get("addKey").onclick = function () { manualKeys = true; setKeys(keyCount + 1, true); };
  get("removeKey").onclick = function () {
    if (keyCount > 1) { manualKeys = true; setKeys(keyCount - 1, true); }
  };
  setKeys(2, true);
  function populateExtraSelect(select, keepValue) {
    populate(select, schema("source"), keepValue);
  }
  function refreshExtraSelects() {
    if (!isBrowser) return;
    extraSelects.forEach(function (select) {
      populateExtraSelect(select, select.value);
    });
  }
  function addExtraColumn(initialValue) {
    if (!isBrowser || !get("extraCols")) return;
    var wrap = document.createElement("span");
    wrap.className = "extraColItem";
    var label = document.createElement("span");
    label.textContent = "提取列" + (extraSelects.length + 2);
    var select = document.createElement("select");
    select.setAttribute("aria-label", "额外提取列");
    populateExtraSelect(select, initialValue);
    select.onchange = function () {
      select.className = select.value === "-1" ? "unmapped" : "";
      reset();
    };
    var remove = document.createElement("button");
    remove.type = "button";
    remove.className = "link danger";
    remove.textContent = "移除";
    remove.onclick = function () {
      var idx = extraSelects.indexOf(select);
      if (idx >= 0) extraSelects.splice(idx, 1);
      wrap.parentNode.removeChild(wrap);
      Array.prototype.forEach.call(get("extraCols").children, function (node, i) {
        node.firstChild.textContent = "提取列" + (i + 2);
      });
      reset();
    };
    wrap.appendChild(label);
    wrap.appendChild(select);
    wrap.appendChild(remove);
    get("extraCols").appendChild(wrap);
    extraSelects.push(select);
    reset();
  }
  function clearExtraColumns() {
    if (!isBrowser || !get("extraCols")) return;
    extraSelects = [];
    get("extraCols").textContent = "";
  }
  if (isBrowser && get("addExtraCol")) {
    get("addExtraCol").onclick = function () { addExtraColumn("-1"); };
    var origSourceInput = source.oninput;
    var origHeader = get("sourceHeader").onchange;
    get("sourceHeader").onchange = function () { origHeader(); refreshExtraSelects(); };
    source.oninput = function () {
      origSourceInput();
      refreshExtraSelects();
    };
  }
  function reportHeaders() {
    return [firstRow ? "原行" : "待查序号"].concat(leftTitles, ["状态", "来源序号"], returnTitles);
  }
  function displayCells(cells) {
    if (!byColumn) return cells;
    return cells.slice(0, resultKeys + 1).concat(cells.slice(resultKeys + 3), [cells[resultKeys + 1]]);
  }
  function isReturn(i) {
    return byColumn ? i > resultKeys && i <= resultKeys + returnTitles.length : i >= resultKeys + 3;
  }
  function syncTableHeaders() {
    if (!isBrowser) return;
    var headRow = get("headings");
    var baseHeads = displayCells(reportHeaders());
    headRow.textContent = "";
    baseHeads.forEach(function (t, i) {
      var th = document.createElement("th");
      th.textContent = t;
      if (standalone && isReturn(i)) th.className = "returnValue";
      headRow.appendChild(th);
    });
    var candHead = get("candidateHead");
    if (candHead) {
      candHead.textContent = "";
      ["来源序号"].concat(rightTitles, returnTitles).forEach(function (t) {
        var th = document.createElement("th");
        th.textContent = t;
        candHead.appendChild(th);
      });
    }
  }
  function pick(id, append) {
    try {
      var capture = root.TableInput.captureSelection(root.wps, 1, false);
      if (append) capture = root.TableInput.appendColumn(captures[id], capture);
      captures[id] = capture;
      get(id).value = capture.data.values.join("\n");
      get(id === "target" ? "appendTarget" : "appendSource").hidden = false;
      autoKeys();
      (id === "target" ? leftList : rightList).refresh();
      refreshExtraSelects();
    } catch (e) { report(new Error((id === "target" ? "待查名单" : "来源名单") + "读取失败。" + e.message)); }
  }
  function preview() {
    reset();
    try {
      var left, right;
      if (byColumn) {
        var data = columns.read();
        left = data.left;
        right = data.right;
        leftTitles = data.leftTitles;
        rightTitles = data.rightTitles;
        returnTitles = data.returns;
        firstRow = data.start;
      } else {
        var leftCols = leftList.columns(), rightCols = rightList.columns();
        rightCols.push(Number(get("source2").value));
        extraSelects.forEach(function (sel) { rightCols.push(Number(sel.value)); });
        left = root.TableInput.project(target.value, leftCols, get("targetHeader").checked, "待查名单");
        right = root.TableInput.project(source.value, rightCols, get("sourceHeader").checked, "来源名单");
        if (!left.length || !right.length) throw new Error("两份名单都需要至少一行数据。");
        var l = schema("target"), r = schema("source");
        leftTitles = leftCols.map(function (c) { return title(l, c); });
        rightTitles = rightCols.slice(0, keyCount).map(function (c) { return title(r, c); });
        returnTitles = rightCols.slice(keyCount).map(function (c) { return title(r, c); });
        firstRow = captures.target && captures.target.data.start || 0;
        if (firstRow && get("targetHeader").checked) firstRow++;
      }
      resultKeys = leftTitles.length;
      syncTableHeaders();
      var results = root.TableMatch.previewFields(left, right, resultKeys > 1 ? root.TableInput.parse(aliases.value) : [], resultKeys);
      sourceRows = right;
      var count = 0;
      records = results.map(function (item, i) {
        var matched = item.hits.length === 1;
        if (matched) count++;
        var rows = item.hits.slice(0, 10).map(function (n) { return n + 1; }).join("、");
        if (item.hits.length > 10) rows += "…共 " + item.hits.length + " 条";
        var extracted = item.values || returnTitles.map(function () { return ""; });
        return {
          matched: matched, status: item.status, hits: item.hits,
          cells: [String(i + (firstRow || 1))].concat(left[i], [item.status, rows], extracted)
        };
      });
      message.textContent = "共 " + left.length + " 条，唯一命中 " + count + " 条，待核实 " + (left.length - count) + " 条。两份名单的序号均从 1 开始，不含表头。";
      if (standalone) {
        get("setup").hidden = get("startBar").hidden = get("demo").hidden = true;
        get("resultBar").hidden = get("resultSummary").hidden = false;
        get("resultCount").textContent = "共 " + left.length + " 条，匹配成功 " + count + " 条，待核实 " + (left.length - count) + " 条";
        get("mappingSummary").textContent = leftTitles.map(function (name, i) { return name + " ＝ " + rightTitles[i]; }).join("、") +
          "　·　返回 " + returnTitles.join("、");
        get("copyReturns").textContent = returnTitles.length === 1 && returnTitles[0].length <= 10 ? "复制" + returnTitles[0] : "复制返回列";
        document.querySelector(".content").scrollTop = 0;
      }
      if (priority && count < records.length) filter.value = "review";
      get("controls").hidden = false;
      render();
    } catch (e) { report(e); }
  }
  function renderRowsPage() {
    closeCandidates();
    output.textContent = "";
    var paged = isBrowser && visible.length > resultPageSize;
    var start = paged ? resultPage * resultPageSize : 0;
    var end = paged ? Math.min(visible.length, start + resultPageSize) : visible.length;
    visible.slice(start, end).forEach(function (row) {
      var tr = output.insertRow(-1);
      if (!row.matched) tr.className = "warn";
      displayCells(row.cells).forEach(function (v, col) {
        var cell = tr.insertCell(-1);
        cell.textContent = v;
        if (standalone && isReturn(col)) cell.className = "returnValue";
        var statusIndex = resultKeys + 1 + (byColumn ? returnTitles.length : 0);
        if (col === statusIndex) cell.className = statusClass(row.status);
        if (col === statusIndex + (byColumn ? 0 : 1) && row.hits.length > 1) {
          if (byColumn) cell.textContent = "";
          addCandidates(cell, row);
        }
      });
    });
    if (isBrowser && get("resultPages")) {
      get("resultPages").hidden = !paged;
      if (paged) {
        get("resPrev").disabled = resultPage === 0;
        get("resNext").disabled = end >= visible.length;
        get("resPageInfo").textContent = "第 " + (start + 1) + "–" + end + " / " + visible.length + " 条";
        get("resCopyHint").textContent = "复制将输出当前筛选全部 " + visible.length + " 条";
      }
    }
  }
  function render() {
    closeCandidates();
    clearCopy();
    resultPage = 0;
    var mode = filter.value;
    syncQuickFilters();
    visible = records.filter(function (row) {
      if (mode === "review") return !row.matched;
      if (mode === "matched") return row.matched;
      return mode === "all" || mode === row.status;
    });
    renderRowsPage();
    get("shown").textContent = visible.length ? "显示 " + visible.length + " 条" : "没有符合条件的记录";
    copy.disabled = get("results").hidden = !visible.length;
    if (isBrowser) get("deliver").disabled = !visible.length;
    if (standalone) {
      get("copyReturns").disabled = mode !== "all" || !records.length;
      get("copyHint").hidden = false;
      get("copyHint").textContent = mode !== "all" ? "当前已筛选。请切回「全部」再复制返回列，以免粘贴错行。完整结果只复制当前筛选。" :
        "返回列按原序复制全部 " + records.length + " 行，不含表头。待核实的位置留空。完整结果含表头和来源序号。";
    }
  }
  if (isBrowser && get("resPrev")) {
    get("resPrev").onclick = function () { if (resultPage > 0) { resultPage--; renderRowsPage(); } };
    get("resNext").onclick = function () {
      if ((resultPage + 1) * resultPageSize < visible.length) { resultPage++; renderRowsPage(); }
    };
  }
  function asText(value) {
    // 将可能被表格当作公式或引号字段解析的内容按文本复制。
    return /^[\s\u200b]*[=+@"-]/.test(value) ? "'" + value : value;
  }
  filter.onchange = render;
  if (isBrowser) {
    ["qfAll", "qfReview", "qfMatched"].forEach(function (id) {
      var btn = get(id);
      if (!btn) return;
      btn.onclick = function () {
        filter.value = btn.getAttribute("data-mode");
        render();
      };
    });
    document.onkeydown = function (e) {
      if (e.key === "Escape" && active) {
        e.preventDefault();
        get("closeCandidates").onclick();
        return;
      }
      if (byColumn && !get("columnEditor").hidden && e.key === "Escape") { columns.cancel(); return; }
      if ((e.ctrlKey || e.metaKey) && e.key === "Enter" && !get("startBar").hidden) {
        e.preventDefault();
        preview();
      }
    };
  }
  function copyText(snapshot) {
    var headings = byColumn ? reportHeaders() : Array.prototype.map.call(get("headings").cells, function (th) { return th.textContent; });
    var lines = snapshot.map(function (row) { return row.cells.map(asText).join("\t"); });
    return headings.map(asText).join("\t") + "\n" + lines.join("\n");
  }
  copy.onclick = function () { copyRows(false); };
  function copyRows(onlyReturns) {
    if (!visible.length || (onlyReturns && filter.value !== "all")) return;
    var snapshot = visible, status = get("copyStatus");
    var text = onlyReturns ? snapshot.map(function (row) {
      return row.cells.slice(resultKeys + 3).map(asText).join("\t");
    }).join("\n") : copyText(snapshot);
    clearCopy();
    if (onlyReturns && !text.replace(/[\t\n]/g, "")) {
      status.textContent = "返回列全部为空，未复制。请核对匹配条件或查看完整结果。";
      return;
    }
    function fallback() {
      if (snapshot !== visible) return;
      status.textContent = "请按 Ctrl+C 或 ⌘C 复制下方已选内容。";
      manual.value = text;
      manual.hidden = false;
      manual.focus();
      manual.select();
    }
    try {
      var clipboard = root.navigator && root.navigator.clipboard;
      if (!clipboard || !clipboard.writeText) return fallback();
      clipboard.writeText(text).then(function () {
        if (snapshot === visible) {
          status.textContent = onlyReturns ? "已复制 " + snapshot.length + " 行返回值，不含表头。" : "已复制 " + snapshot.length + " 条记录及表头。";
          if (isBrowser && !onlyReturns) {
            status.setAttribute("data-state", "ok");
            copy.className = "soft copied";
            root.setTimeout(function () {
              if (snapshot === visible) copy.className = "soft";
            }, 1800);
          }
        }
      }, fallback);
    } catch (e) { fallback(); }
  }
  aliases.oninput = function () {
    updateAliasMeta();
    reset();
  };
  get("preview").onclick = preview;
  ["Target", "Source"].forEach(function (suffix) {
    get("pick" + suffix).onclick = function () { pick(suffix.toLowerCase(), false); };
    get("append" + suffix).onclick = function () { pick(suffix.toLowerCase(), true); };
  });
  function setHeaders(checked) {
    captures = {};
    get("appendTarget").hidden = get("appendSource").hidden = true;
    manualKeys = false;
    clearExtraColumns();
    setKeys(2, true);
    get("targetHeader").checked = get("sourceHeader").checked = checked;
    leftList.refresh();
    rightList.refresh();
  }
  function mode(useColumns) {
    if (useColumns !== byColumn) {
      aliasDrafts[byColumn] = aliases.value;
      aliases.value = aliasDrafts[useColumns] || "";
      updateAliasMeta();
    }
    byColumn = useColumns;
    get("columnMode").setAttribute("aria-pressed", String(useColumns));
    get("tableMode").setAttribute("aria-pressed", String(!useColumns));
    get("columnSetup").hidden = !useColumns;
    get("tableSetup").hidden = useColumns;
    reset();
  }
  if (standalone) {
    document.body.classList.add("matchWorkspace");
    get("chooseMode").hidden = false;
    get("moreMatch").open = false;
    columns = root.MatchColumns.create(reset, report);
    columns.clear();
    mode(true);
    get("columnMode").onclick = function () { mode(true); };
    get("tableMode").onclick = function () { mode(false); };
    get("copyReturns").onclick = function () { copyRows(true); };
    get("backSetup").onclick = function () { reset(); get("preview").focus(); };
    copy.textContent = "复制完整结果";
    get("resultBar").insertBefore(copy, get("backSetup"));
    get("clear").title = "清空两种选取方式的数据、别名与匹配结果";
  }
  get("clear").onclick = function () {
    aliasDrafts = {};
    if (columns) { columns.clear(); get("moreMatch").open = false; }
    target.value = source.value = aliases.value = "";
    updateAliasMeta();
    setHeaders(false);
  };
  get("demo").onclick = function () {
    if ((target.value || source.value || aliases.value || aliasDrafts[!byColumn] || (columns && columns.hasData())) && !root.confirm("用虚构示例替换窗口中的数据？")) return;
    if (standalone) get("clear").onclick();
    target.value = "姓名\t单位\n张伟\t市人社局\n李明\t青川市财政局\n王芳\t市人社局\n赵云\t市教育局";
    source.value = "姓名\t单位\t职务\n张伟\t青川市财政局\t科员\n张伟\t青川市人力资源和社会保障局\t主任\n李明\t青川市财政局\t科长\n王芳\t市人社局\t科员\n王芳\t市人社局\t副科长";
    aliases.value = "青川市人力资源和社会保障局\t市人社局";
    updateAliasMeta();
    if (byColumn) {
      columns.sample(root.TableInput.parse(target.value), root.TableInput.parse(source.value));
      target.value = source.value = "";
      preview();
      return;
    }
    setHeaders(true);
    get("source2").value = "2";
    rightList.sync();
    preview();
  };
  var settings = ["target0", "target1", "source0", "source1", "source2", "aliases", "filter"];
  if (root.TableBridge) root.TableBridge.receive(function (snapshot) {
    var state = snapshot.state;
    priority = !!snapshot.priority;
    target.value = snapshot.fields.first.text;
    source.value = snapshot.fields.second.text;
    target.readOnly = source.readOnly = true;
    ["demo", "clear", "pickTarget", "pickSource"].forEach(function (id) { get(id).hidden = true; });
    document.querySelector(".intro").textContent = "请设置表头与字段。请返回输入区修改原始名单。";
    get("targetHeader").checked = !!(state && state.targetHeader);
    get("sourceHeader").checked = !!(state && state.sourceHeader);
    autoKeys();
    if (state) { manualKeys = true; setKeys(state.keyCount || 2, true); }
    leftList.refresh();
    rightList.refresh();
    if (state) {
      settings.forEach(function (id) { get(id).value = state[id]; });
      (state.pairs || []).forEach(function (pair, i) {
        leftList.keys[i].value = pair[0];
        rightList.keys[i].value = pair[1];
      });
      (state.extra || []).forEach(addExtraColumn);
      leftList.sync();
      rightList.sync();
      updateAliasMeta();
      preview();
      filter.value = state.filter;
      render();
      get("controls").scrollIntoView();
    }
  }, function () {
    if (!visible.length) return;
    var state = { targetHeader: get("targetHeader").checked, sourceHeader: get("sourceHeader").checked };
    state.keyCount = keyCount;
    state.pairs = leftList.keys.slice(0, keyCount).map(function (sel, i) { return [sel.value, rightList.keys[i].value]; });
    state.extra = extraSelects.map(function (sel) { return sel.value; });
    settings.forEach(function (id) { state[id] = get(id).value; });
    var count = visible.filter(function (item) { return !item.matched; }).length;
    var colCount = get("headings").cells.length;
    var headLabel = colCount === 6 ? "六列表头" : colCount + " 列表头";
    return {
      state: state, text: copyText(visible),
      summary: "共 " + records.length + " 条 · 当前筛选 " + visible.length + " 条\n其中待核实 " +
        count + " 条，复制包含" + headLabel + "。"
    };
  });
})(window);
