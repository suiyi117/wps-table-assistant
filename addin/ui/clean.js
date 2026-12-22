(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var host = root.wps;
  var parsedHeaders = [], parsedRows = [], colRules = {};
  var session = null, diffMode = "all", page = 0, pageSize = 100, copyToken = 0;
  var upstreamUnprocessed = 0;

  var RULE_OPTIONS = [
    ["none", "不清洗"],
    ["name_trim", "姓名 / 文本去空格"],
    ["unit_alias", "单位统一（对照/全称）"],
    ["date_iso", "日期统一 YYYY-MM-DD"],
    ["phone_text", "电话去空格保文本"]
  ];

  if (host) get("pickSelection").hidden = false;

  function clearCopy() {
    copyToken++;
    get("manual").hidden = true;
    get("manual").value = "";
    get("copyStatus").textContent = "";
  }

  function invalidate() {
    session = null;
    page = 0;
    clearCopy();
    get("resultSection").hidden = true;
    get("message").textContent = "";
    get("message").className = "";
    if (root.TableBridge) root.TableBridge.notifyUpstreamChanged("clean");
  }

  function setError(msg) {
    get("message").className = "error";
    get("message").textContent = msg;
  }

  function refreshSchema(autoGuess) {
    invalidate();
    var text = get("rawInput").value;
    var hasHeader = get("hasHeader").checked;
    if (!text.trim()) {
      parsedHeaders = [];
      parsedRows = [];
      colRules = {};
      get("inputMeta").textContent = "尚未输入";
      get("rulesWrap").hidden = true;
      return;
    }
    var rows = root.TableInput.parse(text);
    var width = rows.length ? rows[0].length : 0;
    if (hasHeader) {
      parsedHeaders = rows[0].map(function (s, i) { return s.trim() || ("第 " + (i + 1) + " 列"); });
      parsedRows = rows.slice(1);
    } else {
      parsedHeaders = [];
      for (var c = 0; c < width; c++) parsedHeaders.push("第 " + (c + 1) + " 列");
      parsedRows = rows;
    }
    get("inputMeta").textContent = parsedRows.length + " 行 · " + width + " 列";
    var nextRules = {};
    parsedHeaders.forEach(function (name, i) {
      if (!autoGuess && colRules[i]) nextRules[i] = colRules[i];
      else nextRules[i] = root.TableClean.guessRule(name);
    });
    colRules = nextRules;
    renderRules();
  }

  function renderRules() {
    var box = get("rulesList");
    box.textContent = "";
    get("rulesWrap").hidden = !parsedHeaders.length;
    parsedHeaders.forEach(function (name, idx) {
      var item = document.createElement("div");
      item.className = "ruleItem";
      var label = document.createElement("label");
      label.textContent = "第 " + (idx + 1) + " 列 · " + name;
      var select = document.createElement("select");
      select.setAttribute("aria-label", name + "清洗规则");
      select.setAttribute("data-col", String(idx));
      RULE_OPTIONS.forEach(function (opt) {
        select.add(new Option(opt[1], opt[0]));
      });
      select.value = colRules[idx] || "none";
      item.setAttribute("data-rule", select.value);
      select.onchange = function () {
        colRules[idx] = select.value;
        item.setAttribute("data-rule", select.value);
        invalidate();
      };
      item.appendChild(label);
      item.appendChild(select);
      box.appendChild(item);
    });
  }

  function renderDiffs() {
    if (!session) return;
    var items = session.getItems();
    var sum = session.summary();
    var defs = [
      ["dfAll", "all", "全部 " + sum.totalItems],
      ["dfApplied", "applied", "将应用 " + sum.applied],
      ["dfAmbiguous", "ambiguous", "歧义保留 " + sum.ambiguous],
      ["dfExcluded", "excluded", "已排除 " + sum.excluded]
    ];
    defs.forEach(function (d) {
      var btn = get(d[0]);
      btn.textContent = d[2];
      btn.setAttribute("aria-pressed", String(diffMode === d[1]));
    });
    get("diffSummary").textContent = "共 " + sum.totalRows + " 行 · 将应用 " + sum.applied +
      " 处，歧义保留 " + sum.ambiguous + " 处，已排除 " + sum.excluded + " 处";

    var filtered = items.filter(function (item) {
      if (diffMode === "applied") return item.status === "可应用" && !item.excluded;
      if (diffMode === "ambiguous") return item.status === "歧义保留";
      if (diffMode === "excluded") return item.excluded;
      return true;
    });

    var tbody = get("diffBody");
    tbody.textContent = "";
    if (!filtered.length) {
      var emptyRow = tbody.insertRow(-1);
      var emptyCell = emptyRow.insertCell(-1);
      emptyCell.colSpan = 7;
      emptyCell.textContent = "当前筛选下没有清洗项。";
      return;
    }
    filtered.forEach(function (item) {
      var tr = tbody.insertRow(-1);
      tr.insertCell(-1).textContent = String(item.displayRow);
      tr.insertCell(-1).textContent = item.colName;
      tr.insertCell(-1).textContent = item.original;
      var sugCell = tr.insertCell(-1);
      sugCell.textContent = item.suggested;
      if (item.excluded) sugCell.className = "st-excluded";
      tr.insertCell(-1).textContent = item.reason;
      var stCell = tr.insertCell(-1);
      stCell.textContent = item.status === "歧义保留" ? "歧义保留" : (item.excluded ? "已排除" : "将应用");
      stCell.className = item.status === "歧义保留" ? "st-ambiguous" : (item.excluded ? "st-excluded" : "st-apply");
      var opCell = tr.insertCell(-1);
      if (item.status === "可应用") {
        var btn = document.createElement("button");
        btn.type = "button";
        btn.className = "link";
        btn.setAttribute("data-item-id", item.id);
        btn.textContent = item.excluded ? "恢复应用" : "排除此项";
        btn.onclick = function () {
          session.toggleExclude(item.id);
          clearCopy();
          renderDiffs();
          renderCleanTable();
        };
        opCell.appendChild(btn);
      } else {
        opCell.textContent = "保留原文";
      }
    });
  }

  function renderCleanTable() {
    if (!session) return;
    var outRows = session.outputRows();
    var head = get("cleanHead");
    head.textContent = "";
    session.headers.forEach(function (h) {
      var th = document.createElement("th");
      th.textContent = h;
      head.appendChild(th);
    });
    var changed = Object.create(null);
    session.getItems().forEach(function (item) {
      if (item.status === "可应用" && !item.excluded) {
        changed[item.rowIndex + ":" + item.colIndex] = true;
      }
    });
    var tbody = get("cleanBody");
    tbody.textContent = "";
    var start = page * pageSize;
    var end = Math.min(outRows.length, start + pageSize);
    outRows.slice(start, end).forEach(function (row, idx) {
      var r = start + idx;
      var tr = tbody.insertRow(-1);
      row.forEach(function (val, c) {
        var td = tr.insertCell(-1);
        td.textContent = val;
        if (changed[r + ":" + c]) td.className = "changedCell";
      });
    });
    var paged = outRows.length > pageSize;
    get("cleanPages").hidden = !paged;
    if (paged) {
      get("prevPage").disabled = page === 0;
      get("nextPage").disabled = end >= outRows.length;
      get("pageInfo").textContent = "第 " + (start + 1) + "–" + end + " / " + outRows.length + " 行";
      get("copyAllHint").textContent = "复制将输出全部 " + outRows.length + " 行";
    }
  }

  function runPreview() {
    invalidate();
    if (!parsedRows.length) {
      setError("请先输入或读取至少一行数据。");
      get("rawInput").focus();
      return;
    }
    try {
      var aliasRows = root.TableInput.parse(get("aliases").value);
      var stdLines = get("standards").value.replace(/\r\n?/g, "\n").split("\n").map(function (s) { return s.trim(); }).filter(Boolean);
      session = root.TableClean.createSession(parsedHeaders, parsedRows, {
        rules: colRules,
        aliases: aliasRows,
        standards: stdLines,
        startRow: get("hasHeader").checked ? 2 : 1
      });
      diffMode = "all";
      page = 0;
      get("resultSection").hidden = false;
      var sum = session.summary();
      get("message").textContent = "预览完成：共 " + sum.totalRows + " 行，识别 " + sum.applied +
        " 处可应用建议、" + sum.ambiguous + " 处歧义保留。";
      renderDiffs();
      renderCleanTable();
    } catch (e) {
      setError(e.message);
    }
  }

  function copyCleanResult() {
    if (!session) return;
    clearCopy();
    var token = copyToken;
    var text = session.toTsv(get("hasHeader").checked);
    var status = get("copyStatus"), manual = get("manual");
    function fallback() {
      if (token !== copyToken) return;
      status.textContent = "请按 Ctrl+C 或 ⌘C 复制下方已选内容。";
      manual.value = text;
      manual.hidden = false;
      manual.focus();
      manual.select();
    }
    try {
      var cb = root.navigator && root.navigator.clipboard;
      if (!cb || !cb.writeText) return fallback();
      cb.writeText(text).then(function () {
        if (token === copyToken) status.textContent = "已复制清洗后的全部 " + session.originalRows.length + " 行。";
      }, fallback);
    } catch (e) { fallback(); }
  }

  get("rawInput").oninput = function () { refreshSchema(true); };
  get("hasHeader").onchange = function () { refreshSchema(true); };
  get("aliases").oninput = invalidate;
  get("standards").oninput = invalidate;
  get("preview").onclick = runPreview;
  get("copyClean").onclick = copyCleanResult;
  get("prevPage").onclick = function () { if (page > 0) { page--; renderCleanTable(); } };
  get("nextPage").onclick = function () {
    if (session && (page + 1) * pageSize < session.originalRows.length) { page++; renderCleanTable(); }
  };

  ["dfAll", "dfApplied", "dfAmbiguous", "dfExcluded"].forEach(function (id) {
    get(id).onclick = function () {
      diffMode = this.getAttribute("data-mode");
      renderDiffs();
    };
  });

  get("pickSelection").onclick = function () {
    try {
      var sel = root.TableInput.readSelectionTable(host);
      get("rawInput").value = sel.text;
      refreshSchema(true);
    } catch (e) { setError(e.message); }
  };

  get("toReconcile").onclick = function () {
    if (!session) return;
    var hasHeader = get("hasHeader").checked;
    root.TableBridge.sendHandoff("reconcile.html", {
      actualTsv: session.toTsv(hasHeader, true),
      actualHeader: hasHeader,
      unprocessedTables: upstreamUnprocessed
    }, host, function (msg) { get("copyStatus").textContent = msg; });
  };

  get("demo").onclick = function () {
    if (get("rawInput").value && !root.confirm("用虚构四类字段示例替换当前内容？")) return;
    get("hasHeader").checked = true;
    get("rawInput").value = [
      "姓名\t单位\t报到日期\t联系电话",
      "张　桐\t青川教局\t2026.12.1\t010 0000 0000",
      "林禾\t云城市府办\t03/04/05\t1012345678",
      "方宁\t青川市教育局\t2026年12月5日\t138 0000 0000"
    ].join("\n");
    get("aliases").value = "青川市教育局\t青川教局";
    get("standards").value = "云城市人民政府办公室\n青川市教育局";
    refreshSchema(true);
    runPreview();
  };

  document.onkeydown = function (event) {
    if ((event.ctrlKey || event.metaKey) && event.key === "Enter") {
      event.preventDefault();
      runPreview();
    }
  };

  get("clear").onclick = function () {
    upstreamUnprocessed = 0;
    get("rawInput").value = "";
    get("aliases").value = "";
    get("standards").value = "";
    get("hasHeader").checked = true;
    refreshSchema(true);
  };

  if (root.TableBridge) {
    root.TableBridge.receiveHandoff("clean", function (payload) {
      if (!payload) return;
      if (payload.clear) { get("clear").onclick(); return; }
      if (typeof payload.aliases === "string") get("aliases").value = payload.aliases;
      if (typeof payload.standards === "string") get("standards").value = payload.standards;
      if (typeof payload.unprocessedTables === "number") upstreamUnprocessed = payload.unprocessedTables;
      if (typeof payload.tsv === "string") {
        get("hasHeader").checked = payload.hasHeader !== false;
        get("rawInput").value = payload.tsv;
        refreshSchema(true);
        runPreview();
      }
    });
  }
})(window);
