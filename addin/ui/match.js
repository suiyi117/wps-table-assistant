(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var isBrowser = typeof document.querySelectorAll === "function";
  var target = get("target"), source = get("source"), aliases = get("aliases");
  var output = get("body"), message = get("message");
  var filter = get("filter"), copy = get("copy"), manual = get("manual");
  var records = [], visible = [], priority = false;
  var sourceRows = [], active = null, pageSize = 20;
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
    if (status === "缺少姓名或单位") return "status-incomplete";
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
      get("candidateTitle").textContent = "待查 " + row.cells[0] + " · " + row.cells[1] + " · " + row.cells[2] + "（" + row.hits.length + " 条候选）";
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
    closeCandidates();
    sourceRows = [];
    records = [];
    visible = [];
    clearCopy();
    copy.disabled = get("controls").hidden = true;
    filter.value = "all";
    get("results").hidden = true;
    output.textContent = message.textContent = message.className = "";
  }
  function report(error) {
    message.className = "error";
    message.textContent = error.message;
  }
  function bindList(id, label, names) {
    var field = get(id), header = get(id + "Header"), previous;
    var selects = names.map(function (_, i) {
      var select = get(id + i);
      select.onchange = function () {
        syncSelectHighlight(selects);
        reset();
      };
      return select;
    });
    function refresh(force) {
      reset();
      var first = field.value.split(/[\r\n]/, 1)[0].split("\t");
      var width = field.value ? first.length : names.length;
      updateCardMeta(id, field.value, header.checked, width);
      var titles = header.checked ? first.map(function (s) { return s.trim(); }) : [];
      var schema = JSON.stringify([width, titles]);
      if (!force && previous === schema) return;
      previous = schema;
      selects.forEach(function (select, i) {
        select.options.length = 0;
        select.add(new Option("请选择", "-1"));
        for (var j = 0; j < width; j++) {
          select.add(new Option("第 " + (j + 1) + " 列" + (titles[j] ? " · " + titles[j] : ""), String(j)));
        }
        var col = titles.indexOf(names[i]);
        if (!header.checked) col = i < width ? i : -1;
        else if (titles.lastIndexOf(names[i]) !== col) col = -1;
        select.value = String(col);
      });
      syncSelectHighlight(selects);
    }
    field.oninput = header.onchange = function () { refresh(false); };
    refresh(true);
    return {
      refresh: function () { refresh(true); },
      sync: function () { syncSelectHighlight(selects); },
      read: function () {
        var columns = selects.map(function (select) { return Number(select.value); });
        return root.TableInput.project(field.value, columns, header.checked, label);
      }
    };
  }
  var leftList = bindList("target", "待查名单", ["姓名", "单位"]);
  var rightList = bindList("source", "来源名单", ["姓名", "单位", "提取列"]);
  function pick(field, width, list) {
    reset();
    try { field.value = root.TableInput.selection(root.wps, width); list.refresh(); }
    catch (e) { report(e); }
  }
  function preview() {
    reset();
    try {
      var left = leftList.read();
      var right = rightList.read();
      if (!left.length || !right.length) throw new Error("两份名单都需要至少一行数据。");
      var results = root.TableMatch.preview(left, right, root.TableInput.parse(aliases.value));
      sourceRows = right;
      var count = 0;
      records = results.map(function (item, i) {
        var matched = item.hits.length === 1;
        if (matched) count++;
        var rows = item.hits.slice(0, 10).map(function (n) { return n + 1; }).join("、");
        if (item.hits.length > 10) rows += "…共 " + item.hits.length + " 条";
        return {
          matched: matched, status: item.status, hits: item.hits,
          cells: [String(i + 1), left[i][0], left[i][1], item.status, rows, item.value == null ? "" : item.value]
        };
      });
      message.textContent = "共 " + left.length + " 条，唯一命中 " + count + " 条，待核实 " + (left.length - count) + " 条。两份名单的序号均从 1 开始，不含表头。";
      if (priority && count < records.length) filter.value = "review";
      get("controls").hidden = false;
      render();
    } catch (e) { report(e); }
  }
  function render() {
    closeCandidates();
    clearCopy();
    output.textContent = "";
    var mode = filter.value;
    syncQuickFilters();
    visible = records.filter(function (row) {
      if (mode === "review") return !row.matched;
      if (mode === "matched") return row.matched;
      return mode === "all" || mode === row.status;
    });
    visible.forEach(function (row) {
      var tr = output.insertRow(-1);
      if (!row.matched) tr.className = "warn";
      row.cells.forEach(function (v, col) {
        var cell = tr.insertCell(-1);
        cell.textContent = v;
        if (col === 3) cell.className = statusClass(row.status);
        if (col === 4 && row.hits.length > 1) addCandidates(cell, row);
      });
    });
    get("shown").textContent = visible.length ? "显示 " + visible.length + " 条" : "没有符合条件的记录";
    copy.disabled = get("results").hidden = !visible.length;
    if (isBrowser) get("deliver").disabled = !visible.length;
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
      if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
        e.preventDefault();
        preview();
      }
    };
  }
  function copyText(snapshot) {
    var headings = Array.prototype.map.call(get("headings").cells, function (th) { return th.textContent; });
    var lines = snapshot.map(function (row) { return row.cells.map(asText).join("\t"); });
    return headings.join("\t") + "\n" + lines.join("\n");
  }
  copy.onclick = function () {
    if (!visible.length) return;
    var snapshot = visible, status = get("copyStatus"), text = copyText(snapshot);
    clearCopy();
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
          status.textContent = "已复制 " + snapshot.length + " 条记录及表头。";
          if (isBrowser) {
            status.setAttribute("data-state", "ok");
            copy.className = "soft copied";
            root.setTimeout(function () {
              if (snapshot === visible) copy.className = "soft";
            }, 1800);
          }
        }
      }, fallback);
    } catch (e) { fallback(); }
  };
  aliases.oninput = function () {
    updateAliasMeta();
    reset();
  };
  get("preview").onclick = preview;
  get("pickTarget").onclick = function () { pick(target, 2, leftList); };
  get("pickSource").onclick = function () { pick(source, 3, rightList); };
  function setHeaders(checked) {
    get("targetHeader").checked = get("sourceHeader").checked = checked;
    leftList.refresh();
    rightList.refresh();
  }
  get("clear").onclick = function () {
    target.value = source.value = aliases.value = "";
    updateAliasMeta();
    setHeaders(false);
  };
  get("demo").onclick = function () {
    if ((target.value || source.value || aliases.value) && !root.confirm("用虚构示例替换窗口中的数据？")) return;
    target.value = "姓名\t单位\n张伟\t市人社局\n李明\t青川市财政局\n王芳\t市人社局\n赵云\t市教育局";
    source.value = "姓名\t单位\t职务\n张伟\t青川市财政局\t科员\n张伟\t青川市人力资源和社会保障局\t主任\n李明\t青川市财政局\t科长\n王芳\t市人社局\t科员\n王芳\t市人社局\t副科长";
    aliases.value = "青川市人力资源和社会保障局\t市人社局";
    updateAliasMeta();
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
    leftList.refresh();
    rightList.refresh();
    if (state) {
      settings.forEach(function (id) { get(id).value = state[id]; });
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
    settings.forEach(function (id) { state[id] = get(id).value; });
    var count = visible.filter(function (item) { return !item.matched; }).length;
    return {
      state: state, text: copyText(visible),
      summary: "共 " + records.length + " 条 · 当前筛选 " + visible.length + " 条\n其中待核实 " +
        count + " 条，复制包含六列表头。"
    };
  });
})(window);
