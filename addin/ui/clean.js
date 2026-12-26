(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var host = root.wps;
  var PAGE_SIZE = 100;

  var state = {
    source: null, // { book, sheet, startRow, startCol, endRow, endCol, label, rawRows }
    scan: null,
    selectedRules: Object.create(null),
    linebreakMode: "remove",
    session: null,
    filterMode: "all",
    page: 0,
    customOut: null,
    resolvedOut: null,
    revision: 0
  };

  if (host) {
    get("scanBtn").hidden = false;
    if (root.TableWriter && typeof root.TableWriter.onUndoChange === "function") {
      root.TableWriter.onUndoChange(function (has) {
        get("undoBtn").hidden = !has;
      });
    }
  } else {
    get("pasteDetails").open = true;
    get("writeBtn").hidden = true;
    get("copyBtn").className = "primary";
  }

  function setStatus(text, ok, err) {
    var el = get("statusMsg");
    el.textContent = text || "";
    el.className = err ? "err" : ok ? "ok" : "";
  }

  function clearManual() {
    state.revision++;
    get("manual").hidden = true;
    get("manual").value = "";
  }

  function splitSource() {
    if (!state.source || !state.source.rawRows.length) return null;
    var hasHeader = get("hasHeader").checked && state.source.rawRows.length >= 2;
    var headers = hasHeader ? state.source.rawRows[0].slice() :
      state.source.rawRows[0].map(function (_, i) {
        return state.source.startCol ? TableFormula.colName(state.source.startCol + i) + "列" : ("第" + (i + 1) + "列");
      });
    var rows = hasHeader ? state.source.rawRows.slice(1) : state.source.rawRows.slice(0);
    var dataStartRow = (state.source.startRow || 1) + (hasHeader ? 1 : 0);
    return { headers: headers, rows: rows, hasHeader: hasHeader, dataStartRow: dataStartRow };
  }

  function loadRaw(sourceObj, autoSelectRules) {
    state.source = sourceObj;
    state.customOut = null;
    state.filterMode = "all";
    state.page = 0;

    var meta = get("sourceMeta");
    if (!sourceObj || !sourceObj.rawRows.length) {
      meta.className = "sourceMeta";
      meta.textContent = "尚未读取数据";
      get("rulesCard").hidden = true;
      get("diffCard").hidden = true;
      get("writeBtn").disabled = true;
      get("copyBtn").disabled = true;
      state.scan = null;
      state.session = null;
      return;
    }

    var split = splitSource();
    meta.className = "sourceMeta hasData";
    meta.textContent = (sourceObj.label ? sourceObj.label + " · " : "") +
      split.rows.length + " 行数据 × " + split.headers.length + " 列";

    state.scan = TableClean.scan(split.headers, split.rows);
    if (autoSelectRules) {
      state.selectedRules = Object.create(null);
      state.scan.recommended.forEach(function (id) { state.selectedRules[id] = true; });
    }
    renderRules();
    rebuildSession();
  }

  function renderRules() {
    if (!state.scan) return;
    get("rulesCard").hidden = false;
    var scan = state.scan;
    var strip = get("diagStrip");
    strip.textContent = "";
    var hits = 0;
    TableClean.RULES.forEach(function (rule) {
      var n = scan.counts[rule.id] || 0;
      if (n > 0) {
        hits += n;
        var pill = document.createElement("span");
        pill.className = "diagPill";
        pill.textContent = rule.name.replace(/（.*）/, "") + " " + n + " 处";
        strip.appendChild(pill);
      }
    });
    if (!hits) {
      var okPill = document.createElement("span");
      okPill.className = "diagPill clean";
      okPill.textContent = "未检出明显格式异常（仍可手动勾选规则）";
      strip.appendChild(okPill);
    }
    get("scanMeta").textContent = "可自由叠加勾选";

    var list = get("ruleList");
    list.textContent = "";
    TableClean.RULES.forEach(function (rule) {
      var active = !!state.selectedRules[rule.id];
      var count = scan.counts[rule.id] || 0;
      var label = document.createElement("label");
      label.className = "ruleItem" + (active ? " active" : "");

      var cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = active;
      cb.onchange = function () {
        if (cb.checked) {
          state.selectedRules[rule.id] = true;
          if (rule.id === "all_spaces") delete state.selectedRules.trim;
          if (rule.id === "trim") delete state.selectedRules.all_spaces;
        } else {
          delete state.selectedRules[rule.id];
        }
        state.page = 0;
        renderRules();
        rebuildSession();
      };
      label.appendChild(cb);

      var body = document.createElement("div");
      body.className = "ruleBody";
      var top = document.createElement("div");
      top.className = "ruleTop";
      var strong = document.createElement("strong");
      strong.textContent = rule.name;
      top.appendChild(strong);
      var hit = document.createElement("span");
      hit.className = "ruleHit" + (count ? "" : " zero");
      hit.textContent = count ? (count + " 处") : "0";
      top.appendChild(hit);
      body.appendChild(top);

      var desc = document.createElement("div");
      desc.className = "ruleDesc";
      desc.textContent = rule.desc;
      body.appendChild(desc);

      if (rule.id === "linebreaks" && active) {
        var subOpt = document.createElement("div");
        subOpt.className = "ruleSubOpt";
        subOpt.onclick = function (e) { if (e) e.stopPropagation(); };
        var subLab = document.createElement("span");
        subLab.textContent = "处理方式：";
        subOpt.appendChild(subLab);
        var sel = document.createElement("select");
        sel.id = "linebreakModeSelect";
        sel.setAttribute("aria-label", "换行处理方式");
        sel.add(new Option("直接删去换行与制表符", "remove"));
        sel.add(new Option("转为单个空格", "space"));
        sel.value = state.linebreakMode;
        sel.onchange = function (e) {
          if (e) e.stopPropagation();
          state.linebreakMode = sel.value === "space" ? "space" : "remove";
          state.page = 0;
          rebuildSession();
        };
        subOpt.appendChild(sel);
        body.appendChild(subOpt);
      }

      label.appendChild(body);
      list.appendChild(label);
    });
  }

  function resolveOutput(split) {
    if (!host || !state.source || !state.source.startCol || !root.TableWriter) return null;
    var startRow = split.hasHeader ? state.source.startRow : split.dataStartRow;
    var endRow = state.source.endRow;
    var colCount = split.headers.length;
    if (state.customOut) {
      if ((state.source.sheet && state.customOut.sheet && state.customOut.sheet !== state.source.sheet) ||
          (state.source.book && state.customOut.book && state.customOut.book !== state.source.book)) {
        throw new Error("请在同一工作表「" + state.source.sheet + "」中选择写入空白列起点。");
      }
      return {
        book: state.source.book || state.customOut.book,
        sheet: state.source.sheet || state.customOut.sheet,
        startCol: state.customOut.col,
        startRow: startRow,
        includeHeader: split.hasHeader,
        label: (state.source.sheet ? state.source.sheet + "!" : "") +
          TableFormula.colName(state.customOut.col) + startRow + ":" +
          TableFormula.colName(state.customOut.col + colCount - 1) + endRow + "（已对齐行号）"
      };
    }
    var blank = TableWriter.findBlankColumn(host, {
      book: state.source.book,
      sheet: state.source.sheet,
      startRow: startRow,
      endRow: endRow,
      afterCol: state.source.endCol,
      colCount: colCount
    });
    return {
      book: blank.book,
      sheet: blank.sheet,
      startCol: blank.startCol,
      startRow: startRow,
      includeHeader: split.hasHeader,
      label: blank.label + "（空白列）"
    };
  }

  function rebuildSession() {
    clearManual();
    var split = splitSource();
    if (!split) return;
    var rules = Object.keys(state.selectedRules);
    state.session = TableClean.createSession(split.headers, split.rows, {
      startRow: split.dataStartRow,
      rules: rules,
      linebreakMode: state.linebreakMode
    });

    get("diffCard").hidden = false;
    var targetBar = get("targetBar");
    state.resolvedOut = null;
    if (host && state.source.startCol) {
      targetBar.hidden = false;
      try {
        state.resolvedOut = resolveOutput(split);
        get("targetAddr").textContent = state.resolvedOut.label;
      } catch (e) {
        get("targetAddr").textContent = "未找到空白列，请改选起点";
        setStatus(e.message, false, true);
      }
    } else {
      targetBar.hidden = true;
    }
    renderDiff();
  }

  function renderDiff() {
    if (!state.session) return;
    var stats = state.session.summary();
    var allItems = state.session.getItems();
    var visible = allItems.filter(function (item) {
      if (state.filterMode === "applied") return item.status === "可应用" && !item.excluded;
      if (state.filterMode === "ambiguous") return item.status === "歧义保留";
      if (state.filterMode === "excluded") return item.excluded;
      return true;
    });

    get("dfAll").textContent = "全部 " + stats.totalItems;
    get("dfApplied").textContent = "将应用 " + stats.applied;
    get("dfAmbiguous").textContent = "歧义 " + stats.ambiguous;
    get("dfExcluded").textContent = "已排除 " + stats.excluded;
    ["dfAll", "dfApplied", "dfAmbiguous", "dfExcluded"].forEach(function (id) {
      var btn = get(id);
      btn.setAttribute("aria-pressed", String(btn.getAttribute("data-mode") === state.filterMode));
    });

    var rulesCount = Object.keys(state.selectedRules).length;
    var extraHints = [];
    if (state.session.noDetectedDateCols) extraHints.push("多列模式下未检出日期列（如需强转某列请单选该列）");
    if (state.session.noDetectedPhoneCols) extraHints.push("多列模式下未检出电话/证件列（如需强转某列请单选该列）");
    var baseSummary = !rulesCount ? "请至少勾选一条清洗规则。" :
      stats.totalItems ?
        "共 " + stats.totalRows + " 行数据：将应用 " + stats.applied + " 处改动，歧义保留 " + stats.ambiguous + " 处，已排除 " + stats.excluded + " 处。" :
        "当前勾选规则下没有需要修改的单元格。";
    get("diffSummary").textContent = extraHints.length ? baseSummary + " " + extraHints.join("；") + "。" : baseSummary;

    var pages = Math.max(1, Math.ceil(visible.length / PAGE_SIZE));
    state.page = Math.min(state.page, pages - 1);
    var body = get("diffBody");
    body.textContent = "";

    if (!visible.length) {
      var tr0 = body.insertRow();
      var td0 = tr0.insertCell();
      td0.colSpan = 5;
      td0.textContent = stats.totalItems ? "当前筛选下没有记录。" : "暂无需要改动的单元格。";
    } else {
      visible.slice(state.page * PAGE_SIZE, (state.page + 1) * PAGE_SIZE).forEach(function (item) {
        var tr = body.insertRow();
        if (item.excluded) tr.className = "rowExcluded";
        tr.insertCell().textContent = String(item.displayRow);
        tr.insertCell().textContent = item.colName;
        var valTd = tr.insertCell();
        if (item.status === "歧义保留") {
          var keep = document.createElement("span");
          keep.textContent = item.original;
          valTd.appendChild(keep);
          var tag = document.createElement("span");
          tag.className = "pill warn";
          tag.style.marginLeft = "6px";
          tag.textContent = "保留原文";
          valTd.appendChild(tag);
        } else {
          var oldEl = document.createElement("span");
          oldEl.className = "oldVal";
          oldEl.textContent = item.original.replace(/\r?\n/g, "↵");
          valTd.appendChild(oldEl);
          valTd.appendChild(document.createTextNode(" → "));
          var newEl = document.createElement("span");
          newEl.className = "newVal";
          newEl.textContent = item.suggested;
          valTd.appendChild(newEl);
        }
        tr.insertCell().textContent = item.reason;
        var opTd = tr.insertCell();
        if (item.status === "可应用") {
          var btn = document.createElement("button");
          btn.type = "button";
          btn.className = "link";
          btn.textContent = item.excluded ? "恢复" : "排除";
          btn.onclick = function () {
            state.session.toggleExclude(item.id);
            renderDiff();
          };
          opTd.appendChild(btn);
        } else {
          var sp = document.createElement("span");
          sp.className = "pill warn";
          sp.textContent = "待人工";
          opTd.appendChild(sp);
        }
      });
    }

    get("diffPager").hidden = pages <= 1;
    get("pageInfo").textContent = (state.page + 1) + " / " + pages;
    get("prevPage").disabled = state.page <= 0;
    get("nextPage").disabled = state.page >= pages - 1;

    get("writeBtn").disabled = !host || !state.resolvedOut || !rulesCount;
    get("copyBtn").disabled = false;
  }

  get("scanBtn").onclick = function () {
    if (!host) return;
    try {
      var sel = TableInput.readDirtySelection(host, { maxRows: 10000 });
      get("rawInput").value = "";
      loadRaw({
        book: sel.book, sheet: sel.sheet,
        startRow: sel.startRow, endRow: sel.endRow,
        startCol: sel.startCol, endCol: sel.endCol,
        label: sel.label, rawRows: sel.rows
      }, true);
      setStatus("已扫描选区 " + sel.label + "，自动勾选命中的清洗规则。", true);
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("rawInput").oninput = function () {
    var text = this.value;
    if (!text.trim()) {
      loadRaw(null, false);
      return;
    }
    var rows = TableInput.parseClipboardTsv ? TableInput.parseClipboardTsv(text) : TableInput.parse(text);
    var width = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    var padded = rows.map(function (r) {
      var copy = r.slice();
      while (copy.length < width) copy.push("");
      return copy;
    });
    loadRaw({
      book: "", sheet: "", startRow: 1, endRow: padded.length,
      startCol: 0, endCol: 0, label: "粘贴数据", rawRows: padded
    }, true);
  };

  get("hasHeader").onchange = function () {
    if (state.source) loadRaw(state.source, true);
  };

  ["dfAll", "dfApplied", "dfAmbiguous", "dfExcluded"].forEach(function (id) {
    get(id).onclick = function () {
      state.filterMode = this.getAttribute("data-mode");
      state.page = 0;
      renderDiff();
    };
  });

  get("prevPage").onclick = function () { state.page--; renderDiff(); };
  get("nextPage").onclick = function () { state.page++; renderDiff(); };

  get("pickOut").onclick = function () {
    if (!host) return;
    try {
      state.customOut = RangePicker.pickCellStart(host, null);
      setStatus("已改选写入起点：" + state.customOut.label, true);
      rebuildSession();
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("writeBtn").onclick = function () {
    if (!host || !state.session || !state.resolvedOut) return;
    try {
      var out = state.resolvedOut;
      var matrix = out.includeHeader ? [state.session.headers].concat(state.session.outputRows()) :
        state.session.outputRows();
      var written = TableWriter.writeMatrix(host, {
        book: out.book, sheet: out.sheet, startRow: out.startRow, startCol: out.startCol
      }, matrix, {
        asFormula: false,
        textFormat: state.session.textFormatCols,
        label: "数据清洗写入"
      });
      get("undoBtn").hidden = false;
      var stats = state.session.summary();
      state.customOut = null;
      var split = splitSource();
      if (split) {
        try {
          state.resolvedOut = resolveOutput(split);
          get("targetAddr").textContent = state.resolvedOut.label;
        } catch (ignore) {}
      }
      setStatus("已将清洗结果（应用 " + stats.applied + " 处改动）写入空白列 " + written.label + "。", true);
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("copyBtn").onclick = function () {
    if (!state.session) return;
    var rev = ++state.revision;
    var split = splitSource();
    var text = state.session.toTsv(split && split.hasHeader, false);
    RangePicker.copyWithFallback(text, get("manual"), function (msg, ok) {
      setStatus(msg, ok, !ok);
    }, function () { return rev === state.revision; });
  };

  get("undoBtn").onclick = function () {
    if (!host || !root.TableWriter) return;
    TableWriter.undoLast(host, function (ok, msg) {
      setStatus(msg, ok, !ok);
      get("undoBtn").hidden = !TableWriter.hasLocalUndo();
      rebuildSession();
    });
  };

  get("demo").onclick = function () {
    get("hasHeader").checked = true;
    var sampleRows = [
      ["姓名", "报到日期", "联系电话"],
      ["张　桐", "2026.12.1", "010 0000 0000"],
      ["林\u200b禾 ", "2026/12/05", "１３８００００１１１１"],
      ["方宁\n（代）", "03/04/05", "1000000000"],
      ["周岚", "46357", "139 0000 2222"]
    ];
    get("rawInput").value = sampleRows.map(function (r) {
      return r.map(function (c) {
        return /[\n\t"]/.test(c) ? "\"" + c.replace(/"/g, "\"\"") + "\"" : c;
      }).join("\t");
    }).join("\n");
    loadRaw({
      book: "", sheet: "", startRow: 1, endRow: sampleRows.length,
      startCol: 0, endCol: 0, label: "虚构示例", rawRows: sampleRows
    }, true);
    setStatus("已载入虚构示例（自动识别全角空格、零宽字符、换行、全角数字、非标/序列日期与歧义日期/疑似丢零电话）。", true);
  };

  get("clear").onclick = function () {
    get("rawInput").value = "";
    state.selectedRules = Object.create(null);
    state.linebreakMode = "remove";
    loadRaw(null, false);
    setStatus("");
  };

  document.onkeydown = function (e) {
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      if (host && !get("writeBtn").disabled) get("writeBtn").click();
      else if (!get("copyBtn").disabled) get("copyBtn").click();
    } else if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === "z") {
      var tag = document.activeElement && document.activeElement.tagName;
      if (tag !== "INPUT" && tag !== "TEXTAREA" && !get("undoBtn").hidden) {
        e.preventDefault();
        get("undoBtn").click();
      }
    }
  };
})(window);
