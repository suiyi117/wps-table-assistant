(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  function add(parent, tag, text) {
    var node = document.createElement(tag);
    node.textContent = text;
    parent.appendChild(node);
    return node;
  }
  function button(parent, text, action, style) {
    var node = add(parent, "button", text);
    node.type = "button";
    node.className = style || "";
    node.onclick = action;
    return node;
  }
  var host = root.wps, columns = {}, session, results, entries, selectedRow, trigger;
  var history = [], mode = "all", page = 0, size = 50, version = 0, manual = get("manual");
  var filters = ["all", "todo", "missing", "done"], labels = ["全部", "待核对", "未找到", "已处理"];
  var bridged = false;

  function hasHeader(id) {
    var cb = get(id + "Header");
    return !!(cb && cb.checked);
  }

  function updateStepper(stage) {
    var s1 = get("stepSetup"), s2 = get("stepWork"), s3 = get("stepResult");
    if (!s1 || !s2 || !s3) return;
    s1.className = "step" + (stage === "setup" || stage === "extraction" ? " active" : " done");
    s2.className = "step" + (stage === "work" ? " active" : stage === "result" ? " done" : "");
    s3.className = "step" + (stage === "result" ? " active" : "");
    [s1, s2, s3].forEach(function (step) { step.removeAttribute("aria-current"); });
    (stage === "result" ? s3 : stage === "work" ? s2 : s1).setAttribute("aria-current", "step");
    s2.disabled = !session;
    s3.disabled = !session;
  }
  function notice(text) {
    var box = get("notice");
    box.hidden = !text;
    box.textContent = text;
    if (!text) box.className = "";
    else if (text.indexOf("已一键确认") >= 0) box.className = "notice-good";
    else if (/(失败|多列|为空|10000|只选一列|连续|换行|请先提供|至少保留)/.test(text)) box.className = "notice-error";
    else box.className = "";
  }
  function clearCopy() {
    version++;
    var status = get("copyStatus");
    status.textContent = manual.value = "";
    status.className = "";
    get("copy").className = host && !bridged ? "soft" : "primary";
    manual.hidden = true;
  }
  function close() {
    get("overlay").hidden = true;
    get("list").textContent = get("title").textContent = get("error").textContent = "";
    get("custom").value = get("search").value = "";
    if (trigger) trigger.focus();
    trigger = selectedRow = null;
  }
  var extracted = false;
  function editInputs() {
    clearCopy();
    notice("");
    get("setup").hidden = false;
    get("work").hidden = get("result").hidden = get("extraction").hidden = true;
    get("pasteNames").hidden = true;
    get("start").textContent = session ? "继续核对" : "查找标准值";
    updateStepper("setup");
    get("inputs").focus();
  }
  function invalidate() {
    if (session) session.clear();
    session = results = entries = null;
    history = [];
    extracted = false;
    mode = "all";
    page = 0;
    if (get("tableSearch")) get("tableSearch").value = "";
    clearCopy();
    close();
    notice("");
    get("setup").hidden = false;
    get("work").hidden = get("result").hidden = get("extraction").hidden = true;
    get("pasteNames").hidden = true;
    get("start").textContent = "查找标准值";
    get("rows").textContent = get("body").textContent = get("original").textContent = "";
    get("draft").value = get("scope").textContent = get("summary").textContent = "";
    if (get("draftCount")) get("draftCount").textContent = "";
    updateStepper("setup");
  }
  function paragraph() {
    return columns.inputs && columns.inputs.text && TableInput.isNotice(get("inputs").value);
  }
  function displayColumn(id) {
    var data = columns[id], card = get(id + "Card"), modeEl = get("mode");
    var dataLen = data ? Math.max(0, data.values.length - (hasHeader(id) && data.values.length ? 1 : 0)) : 0;
    get(id + "Info").textContent = !data ? "尚未输入" : id === "inputs" && paragraph() ?
      "识别到一段文字" : (data.label ? data.label + " · " : "") + dataLen + " 行" + (hasHeader(id) && data.values.length ? "（跳过表头）" : "");
    if (card) card.className = data ? "card has-data" : "card";
    get("hint").textContent = paragraph() ? "下一步先核对提取的条目，再匹配标准值。" :
      host ? "可直接粘贴，或在工作表框选一列后点击对应的「读取选区」。" : "两栏均可直接粘贴，按 Ctrl+Enter 或 ⌘+Enter 可快速开始。";
    get("start").textContent = paragraph() ? "提取条目" : "查找标准值";
    var isSample = (columns.standards && columns.standards.example) || (columns.inputs && columns.inputs.example);
    modeEl.textContent = isSample ? "含示例数据" : host ? "WPS 表格" : "浏览器试用";
    modeEl.className = isSample ? "mode-sample" : host ? "mode-wps" : "mode-browser";
  }
  function setColumn(id, data) {
    columns[id] = data;
    get(id).value = data ? data.values.join("\n") : "";
    displayColumn(id);
  }
  function bindColumn(id, label) {
    var suffix = id === "standards" ? "Standards" : "Inputs";
    var pick = get("pick" + suffix);
    pick.hidden = !host;
    pick.onclick = function () {
      try {
        var data = TableInput.nameColumn(host);
        invalidate();
        setColumn(id, data);
      } catch (e) { notice(label + "读取失败。" + e.message + " 请重新选取一列或粘贴内容。"); }
    };
    get("clear" + suffix).onclick = function () {
      invalidate();
      setColumn(id, null);
      get(id).focus();
    };
    get(id).oninput = function () {
      invalidate();
      columns[id] = this.value ? { values: TableInput.parse(this.value), text: true, start: 0 } : null;
      displayColumn(id);
    };
    var cb = get(id + "Header");
    if (cb) {
      cb.onchange = function () {
        invalidate();
        displayColumn(id);
      };
    }
  }
  function read(id, label) {
    var data = columns[id];
    if (!data) throw new Error("请先提供" + label + "。");
    var values = data.values.map(function (row, i) {
      if (!Array.isArray(row)) return row;
      if (row.length !== 1) throw new Error(label + "第 " + (i + 1) + " 行有多列，请只提供单列内容。");
      return row[0];
    });
    // 整段通知文本不存在表头行，忽略 inputsHeader 勾选避免误裁整段通知。
    var skipHeader = hasHeader(id) && !(id === "inputs" && paragraph());
    var sliced = skipHeader && values.length ? values.slice(1) : values;
    if (!sliced.some(function (name) { return String(name || "").trim(); })) {
      throw new Error(label + "有效内容为空，请检查选区或表头勾选。");
    }
    return sliced;
  }
  function updateDraftCount() {
    var counter = get("draftCount");
    if (!counter) return;
    var count = get("draft").value.split("\n").filter(function (s) { return !!s.trim(); }).length;
    counter.textContent = "共 " + count + " 项";
  }
  function extract(standards) {
    var original = get("original"), text = get("inputs").value, last = 0;
    original.textContent = "";
    function findKnown(terms) {
      var known = Object.create(null);
      TableNames.preview(standards, terms).forEach(function (entry) {
        known[entry.name] = entry.candidates.length > 0;
      });
      return known;
    }
    get("draft").value = TableInput.extractNames(text, findKnown).map(function (item) {
      original.appendChild(document.createTextNode(text.slice(last, item.start)));
      add(original, "mark", item.name);
      last = item.end;
      return item.name;
    }).join("\n");
    original.appendChild(document.createTextNode(text.slice(last)));
    updateDraftCount();
    get("setup").hidden = true;
    get("extraction").hidden = false;
    updateStepper("extraction");
    notice(get("draft").value ? "" : "没有提取到条目，请在清单中手动补充。");
  }
  function start(path) {
    if (session) return back();
    try {
      var standards = read("standards", "标准清单"), inputs = read("inputs", "待整理内容");
      if (!path && paragraph()) return extract(standards);
      extracted = path === "draft";
      if (extracted) {
        inputs = get("draft").value.split("\n").map(function (name) {
          if (/\t/.test(name)) throw new Error("提取清单请每行填写一个条目，不要粘贴多列。");
          return name.trim();
        }).filter(function (name) { return !!name; });
        if (!inputs.length) throw new Error("请在提取清单中至少保留一个条目。");
      }
      columns.standards.activeValues = standards;
      session = TableNames.createReview(standards, inputs);
      entries = [];
      session.groups.forEach(function (entry) {
        entry.rows.forEach(function (row) { entries[row] = entry; });
      });
      get("line").textContent = get("number").textContent = columns.inputs.start ? "行号" : "序号";
      notice("");
      back();
    } catch (e) { notice(e.message); }
  }
  function inputStartRow() {
    if (extracted) return 1;
    var base = columns.inputs && columns.inputs.start || 1;
    return base + (hasHeader("inputs") ? 1 : 0);
  }
  function stdStartRow() {
    var base = columns.standards && columns.standards.start || 1;
    return base + (hasHeader("standards") ? 1 : 0);
  }
  function line(row) { return row + inputStartRow(); }
  function pending(i) {
    return !results[i].confirmed && entries[i].status !== "原文一致" && entries[i].status !== "缺少名称";
  }
  function label(i) {
    var entry = entries[i], row = results[i];
    if (row.confirmed) return row.value === row.original ? "已保留" : "已确认";
    if (!pending(i)) return entry.status === "缺少名称" ? "空行" : "原文一致";
    if (!entry.candidates.length) return "未找到";
    if (entry.candidates.length > 1) return "多个候选";
    return entry.candidates[0].warning ? "同音待核" : "待确认";
  }
  function commit(i, action) {
    try { action(); }
    catch (e) {
      if (!get("overlay").hidden) get("error").textContent = e.message;
      else notice(e.message);
      return;
    }
    history.push(i);
    close();
    notice("");
    render();
  }
  function custom(i, name) {
    commit(i, function () { session.custom(entries[i], name, [i]); });
  }
  function search() {
    var term = get("search").value.trim(), lower = term.toLowerCase(), list = get("list");
    list.textContent = "";
    var stdList = columns.standards.activeValues || columns.standards.values;
    var fragment = document.createDocumentFragment();
    var matched = 0, limit = 200;
    stdList.forEach(function (name, index) {
      var text = String(name || "");
      if (!text.trim() || (lower && text.toLowerCase().indexOf(lower) < 0)) return;
      matched++;
      if (matched > limit) return;
      button(fragment, (index + stdStartRow()) + "　" + text, function () {
        var i = selectedRow;
        commit(i, function () { session.chooseStandard(entries[i], index, [i]); });
      });
    });
    if (matched > limit) {
      add(fragment, "p", "仅显示前 " + limit + " / " + matched + " 条，请输入更精确关键词筛选。");
    }
    list.appendChild(fragment);
    if (!matched) add(list, "p", "没有找到，可在上方手动填写标准值。");
  }
  function edit(i, source) {
    selectedRow = i;
    trigger = source;
    get("overlay").hidden = false;
    get("title").textContent = "第 " + line(i) + " 行 · " + results[i].original;
    get("custom").value = results[i].confirmed ? results[i].value : "";
    search();
    get("custom").focus();
  }
  get("custom").onkeydown = function (e) {
    if (e.key === "Enter" && !e.isComposing) get("apply").click();
  };
  get("apply").onclick = function () { custom(selectedRow, get("custom").value.trim()); };
  get("keep").onclick = function () { custom(selectedRow, results[selectedRow].original); };
  get("search").oninput = search;
  get("search").onkeydown = function (e) {
    if (e.key === "Enter" && !e.isComposing) {
      var first = get("list").querySelector("button");
      if (first) {
        e.preventDefault();
        first.click();
      }
    }
  };
  get("cancel").onclick = close;
  get("overlay").onclick = function (e) {
    if (e.target === this) close();
  };
  get("draft").oninput = updateDraftCount;
  if (get("tableSearch")) {
    get("tableSearch").oninput = function () { page = 0; render(); };
  }
  document.onkeydown = function (e) {
    if (!get("overlay").hidden) {
      if (e.key === "Escape") { e.preventDefault(); close(); }
      if (e.key === "Tab") {
        var first = get("cancel"), last = get("keep");
        if (e.shiftKey && document.activeElement === first) { e.preventDefault(); last.focus(); }
        else if (!e.shiftKey && document.activeElement === last) { e.preventDefault(); first.focus(); }
      }
      return;
    }
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      if (!get("setup").hidden) { e.preventDefault(); get("start").click(); }
      else if (!get("extraction").hidden) { e.preventDefault(); get("useDraft").click(); }
      return;
    }
    if ((e.ctrlKey || e.metaKey) && !e.shiftKey && (e.key === "z" || e.key === "Z")) {
      var tag = document.activeElement && document.activeElement.tagName;
      if (!get("work").hidden && tag !== "INPUT" && tag !== "TEXTAREA" && !get("undo").disabled) {
        e.preventDefault();
        get("undo").click();
      }
    }
  };
  function candidateButton(cell, i, candidate) {
    var b = button(cell, "", function () {
      commit(i, function () { session.confirm(entries[i], candidate, [i]); });
    });
    var k = 0, pos = 0, j, ch;
    for (j = 0; j < candidate.name.length; j++) {
      ch = candidate.name.charAt(j);
      if (!/[\s\u200b\u200c\u200d\u00ad\u2060]/.test(ch) && pos++ === candidate.positions[k]) {
        add(b, "mark", ch);
        k++;
      } else b.appendChild(document.createTextNode(ch));
    }
    b.title = candidate.reason + " · 标准清单第 " + candidate.rows.map(function (n) {
      return n + stdStartRow();
    }).join("、") + " 行";
    b.setAttribute("aria-pressed", String(results[i].confirmed && results[i].value === candidate.name));
  }
  function renderRow(i) {
    var row = results[i], entry = entries[i], tr = add(get("rows"), "tr", "");
    var statusText = label(i);
    tr.className = row.confirmed ? "row-done" : !pending(i) ? "row-quiet" :
      statusText === "未找到" ? "row-missing" : statusText === "同音待核" ? "row-warn" : "";
    add(tr, "td", line(i));
    add(tr, "td", row.original);
    var status = add(add(tr, "td", ""), "span", statusText);
    var pillClass = row.confirmed ? "good" : !pending(i) ? "quiet" :
      statusText === "待确认" ? "" : statusText === "未找到" ? "danger" : "warn";
    status.className = "pill" + (pillClass ? " " + pillClass : "");
    var cell = add(add(tr, "td", ""), "div", ""), actions = add(tr, "td", "");
    cell.className = "actions";
    if (!pending(i) && !row.confirmed) {
      cell.textContent = row.value || "—";
      return;
    }
    var candidates = entry.candidates;
    if (row.confirmed) {
      add(cell, "strong", row.value);
      var left = entry.rows.filter(pending).length;
      if (left) button(cell, "应用到其余 " + left + " 行", function () {
        commit(i, function () { session.custom(entry, row.value); });
      }, "link apply-rest");
    } else {
      candidates.slice(0, 3).forEach(function (candidate) { candidateButton(cell, i, candidate); });
      if (candidates.length > 3) {
        var more = button(cell, "另有 " + (candidates.length - 3) + " 项", function () {
          cell.removeChild(more);
          candidates.slice(3).forEach(function (candidate) { candidateButton(cell, i, candidate); });
        }, "link");
      }
      if (!candidates.length) {
        button(cell, "填写标准值", function () { edit(i, this); });
        button(cell, "保留原文", function () { custom(i, row.original); });
      }
      if (candidates.length && candidates[0].warning) add(cell, "small", candidates[0].reason + " · 同音可能是不同内容");
    }
    button(actions, row.confirmed ? "改选" : "另选", function () { edit(i, this); }, "link");
  }
  function matchesQuery(i, query) {
    var row = results[i], entry = entries[i];
    if (row.original.toLowerCase().indexOf(query) >= 0) return true;
    if (row.value.toLowerCase().indexOf(query) >= 0) return true;
    return entry.candidates.some(function (c) { return c.name.toLowerCase().indexOf(query) >= 0; });
  }
  function render() {
    results = session.results();
    var searchInput = get("tableSearch");
    var rawQuery = searchInput ? searchInput.value.trim() : "";
    var query = rawQuery.toLowerCase();
    var visible = [], counts = { all: results.length, todo: 0, missing: 0, done: 0 }, unique = 0;
    results.forEach(function (row, i) {
      var todo = pending(i), entry = entries[i], missing = todo && !entry.candidates.length;
      if (todo) counts.todo++;
      if (todo && entry.status === "待确认" && entry.candidates.length === 1 && !entry.candidates[0].warning) unique++;
      if (missing) counts.missing++;
      if (row.confirmed) counts.done++;
      if ((mode === "all" || (mode === "todo" && todo) || (mode === "missing" && missing) ||
          (mode === "done" && row.confirmed)) && (!query || matchesQuery(i, query))) visible.push(i);
    });
    filters.forEach(function (id, i) {
      get(id).textContent = labels[i] + " " + counts[id];
      get(id).setAttribute("aria-pressed", String(mode === id));
    });
    var fill = get("progressFill");
    if (fill) {
      var actionable = counts.todo + counts.done;
      var pct = actionable ? Math.round((counts.done / actionable) * 100) : 100;
      fill.style.width = pct + "%";
      fill.className = counts.todo === 0 ? "complete" : "";
      var progress = get("progressBar");
      if (progress) {
        progress.setAttribute("aria-valuenow", String(pct));
        progress.setAttribute("aria-valuetext", counts.done + " / " + actionable + " 行已处理");
      }
    }
    var batch = get("confirmUnique");
    batch.disabled = !unique;
    batch.textContent = unique ? "一键确认唯一项（" + unique + "）" : "一键确认唯一项";
    var pages = Math.max(1, Math.ceil(visible.length / size));
    page = Math.min(page, pages - 1);
    get("rows").textContent = "";
    visible.slice(page * size, (page + 1) * size).forEach(renderRow);
    if (!visible.length) {
      var empty = add(add(get("rows"), "tr", ""), "td", "");
      empty.colSpan = 5;
      empty.className = "emptyCell";
      if (rawQuery) {
        add(empty, "span", "没有匹配「" + rawQuery + "」的记录。");
        button(empty, "清除搜索", function () {
          get("tableSearch").value = "";
          page = 0;
          render();
        }, "link emptyAction");
      } else if (mode !== "all") {
        add(empty, "span", "当前筛选下没有记录。");
        button(empty, "查看全部", function () { mode = "all"; page = 0; render(); }, "link emptyAction");
      } else {
        add(empty, "span", "没有可核对的记录。");
      }
    }
    get("undo").disabled = !history.length;
    get("page").textContent = (page + 1) + " / " + pages;
    get("prev").disabled = !page;
    get("next").disabled = page + 1 === pages;
    ["prev", "next", "page"].forEach(function (id) { get(id).hidden = pages === 1; });
    get("summary").textContent = "点击候选仅确认当前行 · " + counts.todo + " 行待核对";
  }
  filters.forEach(function (id) {
    get(id).onclick = function () { mode = id; page = 0; render(); };
  });
  get("confirmUnique").onclick = function () {
    var count = session.confirmUnique();
    if (!count) return;
    history.push(page * size);
    close();
    render();
    var left = results.filter(function (_, i) { return pending(i); }).length;
    notice(left ? "已一键确认 " + count + " 行唯一候选，剩余 " + left + " 行（多个候选、同音待核或未找到）请人工核对。" :
      "已一键确认 " + count + " 行唯一候选，全部核对完成。");
  };
  get("prev").onclick = function () { page--; render(); get("rows").parentNode.parentNode.scrollTop = 0; };
  get("next").onclick = function () { page++; render(); get("rows").parentNode.parentNode.scrollTop = 0; };
  get("undo").onclick = function () {
    if (!session.undo()) return;
    mode = "all";
    if (get("tableSearch")) get("tableSearch").value = "";
    page = Math.floor(history.pop() / size);
    notice("");
    render();
  };
  function back() {
    clearCopy();
    get("result").hidden = true;
    get("work").hidden = false;
    get("setup").hidden = get("extraction").hidden = true;
    get("pasteNames").hidden = false;
    updateStepper("work");
    render();
  }
  function openPreview() {
    if (!session) return;
    get("work").hidden = true;
    get("setup").hidden = true;
    get("extraction").hidden = true;
    get("result").hidden = false;
    get("pasteNames").hidden = false;
    if (get("writeBlank")) get("writeBlank").hidden = !host || bridged;
    get("copy").className = host && !bridged ? "soft" : "primary";
    updateStepper("result");
    var body = get("body"), left = 0, changed = 0;
    body.textContent = "";
    var fragment = document.createDocumentFragment();
    results.forEach(function (row, i) {
      var tr = add(fragment, "tr", "");
      if (pending(i)) left++;
      var edited = row.original !== row.value;
      if (edited) changed++;
      add(tr, "td", line(i));
      add(tr, "td", row.original);
      var value = add(tr, "td", row.value);
      if (edited) value.className = "changed";
      var status = add(add(tr, "td", ""), "span", pending(i) ? "待核对" : label(i));
      status.className = "pill " + (pending(i) ? "warn" : edited ? "good" : "quiet");
    });
    body.appendChild(fragment);
    body.parentNode.parentNode.scrollTop = 0;
    get("scope").textContent = (extracted ? "通知清单 " : "共 ") + results.length + " 行　·　已调整 " + changed + " 行　·　" +
      (left ? left + " 行待核对，暂留原文" : "全部核对完成");
  }
  get("back").onclick = back;
  get("preview").onclick = openPreview;
  if (get("stepSetup")) get("stepSetup").onclick = function () {
    if (get("setup").hidden) editInputs();
  };
  if (get("stepWork")) get("stepWork").onclick = function () {
    if (session && get("work").hidden) back();
  };
  if (get("stepResult")) get("stepResult").onclick = function () {
    if (session && get("result").hidden) openPreview();
  };

  if (get("writeBlank")) {
    get("writeBlank").onclick = function () {
      if (!host || !results || !root.TableWriter) return;
      clearCopy();
      var status = get("copyStatus");
      try {
        var col = columns.inputs;
        var values = results.map(function (r) { return [r.value]; });
        var target, matrix = values;
        if (!extracted && col && col.sheet && col.col && col.start) {
          var useHeader = hasHeader("inputs");
          var startRow = useHeader ? col.start : inputStartRow();
          var endRow = startRow + values.length - (useHeader ? 0 : 1);
          if (useHeader) {
            var h = col.values && col.values[0] ? col.values[0] + "（标准）" : "标准结果";
            matrix = [[h]].concat(values);
          }
          var blank = TableWriter.findBlankColumn(host, {
            book: col.book, sheet: col.sheet,
            startRow: startRow, endRow: endRow,
            afterCol: col.col, colCount: 1
          });
          target = { book: blank.book, sheet: blank.sheet, startRow: startRow, startCol: blank.startCol };
        } else {
          var ref = TableInput.captureRangeRef(host, { sampleLimit: 1 });
          target = { book: ref.book, sheet: ref.sheet, startRow: ref.startRow, startCol: ref.startCol };
        }
        var written = TableWriter.writeMatrix(host, target, matrix, {
          asFormula: false, label: "内容标准化写入"
        });
        status.className = "status-good";
        status.textContent = "已写入 " + values.length + " 行标准结果到 " + written.label + "（可随时撤回）。";
        get("undoWrite").hidden = false;
      } catch (e) {
        status.className = "";
        status.textContent = e.message || "写入失败，请改用「复制结果列」。";
      }
    };
  }

  if (get("undoWrite")) {
    if (host && root.TableWriter && typeof root.TableWriter.onUndoChange === "function") {
      root.TableWriter.onUndoChange(function (has) {
        get("undoWrite").hidden = !has;
      });
    }
    get("undoWrite").onclick = function () {
      if (!host || !root.TableWriter) return;
      TableWriter.undoLast(host, function (ok, msg) {
        var status = get("copyStatus");
        status.className = ok ? "status-good" : "";
        status.textContent = msg;
        get("undoWrite").hidden = !TableWriter.hasLocalUndo();
      });
    };
  }

  get("copy").onclick = function () {
    clearCopy();
    var token = version, status = get("copyStatus"), text = TableBridge.nameText(results);
    function fallback() {
      if (token !== version) return;
      status.className = "";
      status.textContent = "请按 Ctrl+C 或 ⌘C 复制下方已选内容。";
      manual.hidden = false;
      manual.value = text;
      manual.focus();
      manual.select();
    }
    try {
      root.navigator.clipboard.writeText(text).then(function () {
        if (token === version) {
          status.className = "status-good";
          status.textContent = "已复制 " + results.length + " 行结果。";
          get("copy").className = (host && !bridged ? "soft" : "primary") + " copied";
          root.setTimeout(function () {
            if (token === version) get("copy").className = host && !bridged ? "soft" : "primary";
          }, 1800);
        }
      }, fallback);
    } catch (e) { fallback(); }
  };
  get("pasteNames").onclick = editInputs;
  get("editText").onclick = editInputs;
  get("asLines").onclick = function () { start("lines"); };
  get("useDraft").onclick = function () { start("draft"); };
  bindColumn("standards", "标准清单");
  bindColumn("inputs", "待整理内容");
  get("start").onclick = function () { start(); };
  get("clear").onclick = function () {
    invalidate();
    if (get("standardsHeader")) get("standardsHeader").checked = false;
    if (get("inputsHeader")) get("inputsHeader").checked = false;
    setColumn("standards", null);
    setColumn("inputs", null);
    var modeEl = get("mode");
    modeEl.textContent = host ? "WPS 表格" : "浏览器试用";
    modeEl.className = host ? "mode-wps" : "mode-browser";
  };
  function demo() {
    invalidate();
    if (get("standardsHeader")) get("standardsHeader").checked = false;
    if (get("inputsHeader")) get("inputsHeader").checked = false;
    var sample = NameSamples.names();
    setColumn("standards", { example: true, start: 2, label: "虚构标准清单", values: sample.standards });
    setColumn("inputs", { example: true, start: 2, label: "虚构待整理列", values: sample.inputs });
    start();
  }
  get("demo").onclick = function () {
    if ((!columns.inputs && !columns.standards) || root.confirm("用示例替换当前输入和确认记录？")) demo();
  };
  get("noticeDemo").onclick = function () {
    if ((columns.inputs || columns.standards) && !root.confirm("用通知示例替换当前输入和确认记录？")) return;
    get("clear").onclick();
    setColumn("standards", { example: true, values: [
      "青河中路社区", "青河西路社区", "中共云城市委员会办公室", "云城市人民政府办公室",
      "云城建设投资集团有限公司", "云城城市建设投资有限公司", "云杉建筑工程公司"
    ] });
    setColumn("inputs", { example: true, text: true, values: [
      "参加会议的单位有青中、青西社区、市委办、市府办、建投、城投、云杉建筑公司，请各单位按时参加。"
    ] });
    start();
  };
  get("clear").onclick();
  if (root.TableBridge) root.TableBridge.receive(function (snapshot) {
    bridged = true;
    function restore(id, field) {
      if (field.selection) setColumn(id, field.selection);
      else {
        get(id).value = field.text;
        get(id).oninput();
      }
      get(id).readOnly = true;
    }
    if (snapshot.headers) {
      if (get("standardsHeader")) {
        get("standardsHeader").checked = !!snapshot.headers.first;
        get("standardsHeader").disabled = true;
      }
      if (get("inputsHeader")) {
        get("inputsHeader").checked = !!snapshot.headers.second;
        get("inputsHeader").disabled = true;
      }
    }
    restore("standards", snapshot.fields.first);
    restore("inputs", snapshot.fields.second);
    ["demo", "noticeDemo", "clear", "pickStandards", "pickInputs", "clearStandards", "clearInputs"].forEach(function (id) {
      if (get(id)) get(id).hidden = true;
    });
    get("pasteNames").textContent = "查看输入";
    get("mode").textContent = "详细核对";
    get("hint").textContent = "请返回输入区修改原始列表。";
    var state = snapshot.state;
    if (state && state.extracted) get("draft").value = state.draft;
    start(state ? (state.extracted ? "draft" : "lines") : "");
    if (state && session) {
      state.choices.forEach(function (choice, i) {
        if (choice !== null) session.custom(entries[i], choice, [i]);
      });
      var focus = snapshot.focusRow;
      if (typeof focus === "number") page = Math.floor(focus / size);
      render();
      if (typeof focus === "number") {
        var target = get("rows").rows[focus % size];
        if (target) {
          target.className += " focusRow";
          target.scrollIntoView({ block: "center" });
        }
      }
    }
  }, function () {
    return {
      text: TableBridge.nameText(results),
      summary: get("scope").textContent + "\n可写入空白列或复制结果列。",
      state: {
        extracted: extracted, draft: get("draft").value,
        choices: results.map(function (row) { return row.confirmed ? row.value : null; })
      }
    };
  });
})(window);
