(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  function node(parent, tag, style, text) {
    var el = document.createElement(tag);
    el.className = style;
    if (text) el.textContent = text;
    parent.appendChild(el);
    return el;
  }
  function button(parent, text, label, click) {
    var el = node(parent, "button", "link", text);
    el.type = "button";
    el.setAttribute("aria-label", label);
    el.onclick = click;
    return el;
  }
  function create(change, report) {
    var input = root.TableInput, sides = [], pairs, returns, editing;
    var editor = get("columnEditor"), text = get("columnText");
    function cancel() {
      editing = null;
      editor.hidden = true;
      text.value = "";
    }
    function side(index, label) {
      var box = node(get("bookRow"), "div", "bookBox");
      node(box, "strong", "", label);
      var menu = node(box, "select", "bookMenu");
      menu.setAttribute("aria-label", label + "来源窗口");
      menu.hidden = !root.wps;
      var line = node(box, "label", "header-option");
      var header = node(line, "input", "");
      header.type = "checkbox";
      header.checked = true;
      node(line, "span", "", "首行为表头");
      var data = { label: label, header: header, pin: null, menu: menu };
      var options = [];
      function refresh() {
        try { options = input.windowSources(root.wps); } catch (ignore) { options = []; }
        menu.options.length = 0;
        menu.add(new Option("跟随当前窗口", ""));
        options.forEach(function (item, i) { menu.add(new Option(item.title, String(i))); });
        if (data.pin) {
          menu.add(new Option("已固定 · " + data.pin.title, "fixed"));
          menu.value = "fixed";
        }
      }
      menu.add(new Option("跟随当前窗口", ""));
      menu.onpointerdown = menu.onfocus = refresh;
      menu.onchange = function () {
        if (menu.value === "fixed") return;
        var pin = menu.value === "" ? null : options[Number(menu.value)];
        try {
          if (pin) input.activateSource(root.wps, pin);
          data.pin = pin;
          change();
        } catch (e) { report(new Error(label + "无法激活来源，请重新选择窗口。")); }
        refresh();
      };
      header.onchange = draw;
      sides[index] = data;
    }
    side(0, "待补充的表");
    node(get("bookRow"), "span", "equals");
    side(1, "从这张表查找");
    function list(index) {
      var keys = pairs.map(function (pair) { return pair[index]; });
      return index ? keys.concat(returns) : keys;
    }
    function name(slot) {
      var c = slot.capture;
      return c && sides[slot.side].header.checked && c.data.values[0].trim() ||
        (c && c.address ? c.address.split(":")[0].replace(/[0-9$]/g, "") + " 列" : slot.label);
    }
    function assign(slot, capture) {
      if (capture.data.values.some(function (v) { return v.indexOf("\t") >= 0; })) {
        throw new Error("请只选择一列，或切换到整表选取。");
      }
      var others = list(slot.side).filter(function (item) { return item !== slot && item.capture; });
      input.checkColumns(others.map(function (item) { return item.capture; }).concat(capture), slot.label);
      slot.capture = capture;
      draw();
    }
    function paste(slot) {
      editing = slot;
      get("columnLabel").textContent = sides[slot.side].label + " · " + slot.label + "（粘贴一列）";
      text.value = slot.capture ? slot.capture.data.values.join("\n") : "";
      if (slot.capture && /\n$/.test(text.value)) text.value += "\n";
      editor.hidden = false;
      text.focus();
    }
    get("cancelColumn").onclick = cancel;
    get("applyColumn").onclick = function () {
      try {
        var lines = input.parse(text.value).map(function (row) { return row.join("\t"); });
        if (!lines.length || lines.length > 10000) throw new Error("请粘贴 1 至 10000 行数据。");
        assign(editing, { pasted: true, data: { values: lines, label: "粘贴" } });
      } catch (e) { report(e); }
    };
    function cell(parent, slot, index, label) {
      slot.side = index;
      slot.label = label;
      var capture = slot.capture, side = sides[index], desc = side.label + label;
      var box = node(parent, "div", "mapCell" + (capture ? " filled" : ""));
      var info = node(box, "div", "mapInfo");
      node(info, "strong", "", capture ? name(slot) : label);
      if (capture) {
        var count = capture.data.values.length - (side.header.checked ? 1 : 0);
        node(info, "small", "", capture.data.label + " · " + count + " 行");
      }
      if (root.wps) button(box, capture ? "重选" : "读取选区", desc + "读取选区", function () {
        try {
          var result = side.pin ? input.captureWindow(root.wps, side.pin, 1, false) : input.captureSelection(root.wps, 1, false);
          assign(slot, result);
        } catch (e) { report(new Error(desc + "读取失败。" + e.message)); }
      });
      button(box, "粘贴", desc + "粘贴", function () { paste(slot); });
      if (capture) button(box, "×", "清空" + desc, function () { slot.capture = null; draw(); });
    }
    function draw() {
      cancel();
      var left = get("pairedColumns"), right = get("returnColumns");
      left.textContent = right.textContent = "";
      pairs.forEach(function (pair, i) {
        var row = node(left, "div", "mapGrid");
        cell(row, pair[0], 0, "条件 " + (i + 1));
        node(row, "span", "equals", "＝");
        cell(row, pair[1], 1, "条件 " + (i + 1));
        if (i) button(row, "移除", "移除条件 " + (i + 1), function () { pairs.splice(i, 1); draw(); });
      });
      returns.forEach(function (slot, i) {
        var row = node(right, "div", "returnRow");
        cell(row, slot, 1, "返回列 " + (i + 1));
        if (i) button(row, "移除", "移除返回列 " + (i + 1), function () { returns.splice(i, 1); draw(); });
      });
      change();
    }
    function clear() {
      pairs = [[{}, {}]];
      returns = [{}];
      sides.forEach(function (s) { s.header.checked = true; s.pin = null; s.menu.value = ""; });
      draw();
    }
    get("columnHelp").textContent = root.wps ? "先在表格中框选一列，再点对应的「读取选区」。同一张表的各列请选相同的起止行。" :
      "分别粘贴要对照的列和希望取回的列。同一张表的各列请从相同行开始粘贴。";
    get("newPair").onclick = function () { pairs.push([{}, {}]); draw(); };
    get("newReturn").onclick = function () { returns.push({}); draw(); };
    function sample(left, right) {
      function sampleColumn(rows, column) {
        return { capture: { pasted: true, data: { label: "示例", values: rows.map(function (row) { return row[column]; }) } } };
      }
      pairs = [[sampleColumn(left, 0), sampleColumn(right, 0)], [sampleColumn(left, 1), sampleColumn(right, 1)]];
      returns = [sampleColumn(right, 2)];
      draw();
    }
    function read() {
      if (editing) throw new Error("请先使用或取消正在粘贴的列。");
      function rows(i) {
        return input.projectColumns(list(i).map(function (slot) { return slot.capture; }), sides[i].header.checked, sides[i].label);
      }
      var left = rows(0), right = rows(1);
      var start = pairs[0][0].capture.data.start;
      return { left: left, right: right, start: start ? start + (sides[0].header.checked ? 1 : 0) : 0,
        leftTitles: list(0).map(name), rightTitles: list(1).slice(0, pairs.length).map(name), returns: returns.map(name) };
    }
    return { read: read, clear: clear, sample: sample, cancel: cancel, count: function () { return pairs.length; },
      hasData: function () { return !!text.value || list(0).concat(list(1)).some(function (slot) { return !!slot.capture; }); } };
  }
  root.MatchColumns = { create: create };
})(window);
