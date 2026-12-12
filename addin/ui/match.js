(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var target = get("target"), source = get("source"), aliases = get("aliases");
  var output = get("body"), message = get("message");
  var filter = get("filter"), copy = get("copy"), manual = get("manual");
  var records = [], visible = [];
  var sourceRows = [], active = null, pageSize = 20;
  var panel = get("candidates"), details = get("candidateBody");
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
    var button = active.button;
    closeCandidates();
    button.focus();
  };
  get("previous").onclick = function () { showPage(active.start - pageSize); };
  get("next").onclick = function () { showPage(active.start + pageSize); };
  function clearCopy() {
    manual.hidden = true;
    manual.value = get("copyStatus").textContent = "";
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
      select.onchange = reset;
      return select;
    });
    function refresh(force) {
      reset();
      var first = field.value.split(/[\r\n]/, 1)[0].split("\t");
      var width = field.value ? first.length : names.length;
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
    }
    field.oninput = header.onchange = function () { refresh(false); };
    refresh(true);
    return {
      refresh: function () { refresh(true); },
      read: function () {
        var columns = selects.map(function (select) { return Number(select.value); });
        return root.TableInput.project(field.value, columns, header.checked, label);
      }
    };
  }
  var leftList = bindList("target", "待查名单", ["姓名", "单位"]);
  var rightList = bindList("source", "来源名单", ["姓名", "单位", "返回值"]);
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
      get("controls").hidden = false;
      render();
    } catch (e) { report(e); }
  }
  function render() {
    closeCandidates();
    clearCopy();
    output.textContent = "";
    var mode = filter.value;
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
        if (col === 4 && row.hits.length > 1) addCandidates(cell, row);
      });
    });
    get("shown").textContent = visible.length ? "显示 " + visible.length + " 条" : "没有符合条件的记录";
    copy.disabled = get("results").hidden = !visible.length;
  }
  function asText(value) {
    // 将可能被表格当作公式或引号字段解析的内容按文本复制。
    return /^[\s\u200b]*[=+@"-]/.test(value) ? "'" + value : value;
  }
  filter.onchange = render;
  copy.onclick = function () {
    if (!visible.length) return;
    var snapshot = visible, status = get("copyStatus");
    var headings = Array.prototype.map.call(get("headings").cells, function (th) { return th.textContent; });
    var lines = snapshot.map(function (row) { return row.cells.map(asText).join("\t"); });
    var text = headings.join("\t") + "\n" + lines.join("\n");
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
        if (snapshot === visible) status.textContent = "已复制 " + snapshot.length + " 条记录及表头。";
      }, fallback);
    } catch (e) { fallback(); }
  };
  aliases.oninput = reset;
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
    setHeaders(false);
  };
  get("demo").onclick = function () {
    if ((target.value || source.value || aliases.value) && !root.confirm("用虚构示例替换窗口中的数据？")) return;
    target.value = "姓名\t单位\n张伟\t市人社局\n李明\t青川市财政局\n王芳\t市人社局\n赵云\t市教育局";
    source.value = "姓名\t单位\t职务\n张伟\t青川市财政局\t科员\n张伟\t青川市人力资源和社会保障局\t主任\n李明\t青川市财政局\t科长\n王芳\t市人社局\t科员\n王芳\t市人社局\t副科长";
    aliases.value = "青川市人力资源和社会保障局\t市人社局";
    setHeaders(true);
    get("source2").value = "2";
    preview();
  };
})(window);
