(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var names = root.location.hash === "#names";
  var page = names ? "names" : "match", title = names ? "名称标准化" : "跨表匹配";
  var host = root.wps, fields = {}, delivered, cancel, revision = 0;
  var review, entries, actions = 0, mode = "all", expanded = -1;
  var manual = get("manual"), status = get("status");
  var origins = {}, editor = "", pins = {}, sourceMenus = {};
  var floating = /[?&]floating(&|$)/.test(root.location.search);
  get("standalone").hidden = floating;
  if (floating) document.querySelector("footer small").textContent = "本地只读 · 关闭浮窗后清空";
  document.body.classList.toggle("floating", floating);
  document.title = get("title").textContent = title;
  get("guideLabel").hidden = !host;
  function guide() {
    var missing = !fields.first || !fields.first.text.trim() ? "first" :
      !fields.second || !fields.second.text.trim() ? "second" : "";
    var next = host && get("guide").checked && missing;
    get("pickFirst").classList.toggle("suggested", next === "first");
    get("pickSecond").classList.toggle("suggested", next === "second");
    var tip = names ? "左侧放标准名称表，右侧放待匹配名单或通知，先填哪一栏都可以。每次一列，不含表头。" : "左侧放待查数据，右侧放匹配字段和要提取的列。读取后可追加不相邻的列。";
    if (next && get(next + "Label").textContent) {
      tip = "在" + (pins[next] ? "固定窗口" : "当前窗口") + "选中" + get(next + "Label").textContent +
        (names ? "（单列，不含表头）" : next === "first" ? "（至少一列）" : "（至少两列）") + "，再点「读取选区」。";
    } else if (!names && !missing && fields.second.text.split("\n")[0].indexOf("\t") < 0) {
      tip = "来源只有一列。请从同一工作表选择相同行范围，点「追加列」补充提取数据，或粘贴完整来源表。";
    } else if (!missing) {
      tip = names ? "两栏都准备好了。点下方「查找全称」，两栏无需逐行对齐。" : "两栏都准备好了。点「选列并核对」，再选择匹配条件和提取列。";
    }
    get("tip").textContent = tip;
  }
  get("guide").onchange = guide;
  function expand(id) {
    editor = id;
    get("columns").className = id;
    ["first", "second"].forEach(function (key) {
      var button = get(key + "Expand");
      button.title = key === id ? "收起（Esc）" : "展开编辑";
      button.setAttribute("aria-label", (key === id ? "收起" : "展开") + get(key + "Label").textContent);
      button.setAttribute("aria-pressed", String(key === id));
    });
    if (id) get(id).focus();
  }
  get("copy").textContent = names ? "复制结果列" : "复制筛选结果（含表头）";

  function setStatus(message, success) {
    status.classList.toggle("success", !!success);
    status.textContent = message;
  }
  function resetCopy() {
    revision++;
    manual.hidden = true;
    manual.value = "";
    setStatus("");
  }
  if (names) get("resume").textContent = "展开工作区 ↗";
  get("resultTitle").hidden = names;
  get("review").hidden = !names;

  function show(result) {
    resetCopy();
    if (!result && review) {
      review.clear();
      review = entries = null;
      get("grid").onscroll = null;
      get("rows").textContent = "";
    }
    delivered = result;
    get("launch").textContent = names ? "查找全称" : "选列并核对";
    var returning = !result && get("prepare").hidden;
    get("examples").hidden = get("prepare").hidden = !!result;
    get("delivery").hidden = !result;
    if (returning) fitColumns();
    get("summary").textContent = result && result.summary || "";
  }
  function update(id, capture) {
    origins[id] = capture || null;
    get(id === "first" ? "appendFirst" : "appendSecond").hidden = names || !capture;
    var selection = capture && capture.data;
    var address = get(id + "Locate");
    address.hidden = !selection || !selection.label || !capture.locate;
    address.textContent = address.hidden ? "" : selection.label;
    address.title = address.hidden ? "" : "定位 " + selection.label;
    show(null);
    get(id).hoverIndex = null;
    get(id).title = "";
    var text = get(id).value;
    var rows = selection ? selection.values : TableInput.parse(text);
    fields[id] = { text: text, selection: names && selection ? selection : null };
    get(id === "first" ? "clearFirst" : "clearSecond").hidden = !text && !selection;
    get(id + "Info").textContent = !rows.length ? "尚未输入" :
      (selection && address.hidden && selection.label && selection.label !== rows.length + " 行" ? selection.label + " · " : "") + rows.length + " 行";
    guide();
    get("swap").disabled = !(fields.first && fields.first.text || fields.second && fields.second.text);
    if (names && fields.second && !fields.second.selection && TableInput.isNotice(fields.second.text)) get("launch").textContent = "提取通知名称 ↗";
    if (!names && rows.length) {
      get(id + "Info").textContent += " · " + text.split("\n")[0].split("\t").length + " 列";
    }
  }
  var windowTarget;
  function closeWindows() {
    windowTarget = null;
    get("windowText").value = "";
    get("windowBox").hidden = true;
    get("prepare").classList.remove("choosing");
    fitColumns();
    setStatus("");
  }
  get("windowClose").onclick = closeWindows;

  // 刷新只更新可选项，不能用同名窗口或易变的下标替换已固定的引用。
  function bindSource(id, suffix, label) {
    var list = get("window" + suffix), refresh = get("refresh" + suffix), sources = [];
    list.parentNode.hidden = !host;
    list.setAttribute("aria-label", label + "来源窗口");
    refresh.setAttribute("aria-label", "刷新" + label + "窗口列表");
    function paint(stale) {
      var pin = pins[id];
      list.className = stale ? "unavailable" : pin ? "pinned" : "";
      list.title = pin ? "固定来源 · " + pin.title : "选择要固定的窗口";
    }
    function populate() {
      var pin = pins[id], selected = "", hits = 0;
      list.options.length = 0;
      list.add(new Option("跟随当前窗口", ""));
      sources.forEach(function (source, i) {
        list.add(new Option(source.title, String(i)));
        if (pin && pin.title === source.title) {
          selected = String(i);
          hits++;
        }
      });
      if (pin && hits !== 1) {
        selected = "stale";
        list.add(new Option("失效 · " + pin.title, selected));
        list.options[list.options.length - 1].disabled = true;
      }
      list.value = selected;
      paint(selected === "stale");
    }
    function reload() {
      sources = [];
      try { sources = TableInput.windowSources(host); } catch (ignore) {}
      populate();
      if (!sources.length) setStatus("没有可用的来源窗口，可复制后粘贴。");
    }
    list.onpointerdown = reload;
    list.onkeydown = function (e) {
      if (!sources.length && (e.key === " " || e.key === "ArrowDown")) reload();
    };
    refresh.onclick = function () {
      setStatus("");
      reload();
      list.focus();
    };
    list.onchange = function () {
      if (list.value === "stale") return;
      var source = sources[list.value];
      pins[id] = source || null;
      paint(false);
      guide();
      if (!source) {
        setStatus(label + "将跟随当前窗口。", true);
        return;
      }
      try {
        TableInput.activateSource(host, source);
        setStatus(label + "已固定到「" + source.title + "」。选择区域后点「读取选区」。", true);
      } catch (e) {
        paint(true);
        setStatus(label + "无法激活该窗口，请重新选择或粘贴。");
      }
    };
    sourceMenus[id] = {
      sync: function () {
        sources = pins[id] ? [pins[id]] : [];
        populate();
      },
      paint: paint
    };
  }
  get("windowApply").onclick = function () {
    var id = windowTarget, text = get("windowText").value, rows = TableInput.parse(text);
    var minimum = id === "first" || names ? 1 : 2;
    if (!rows.length || rows.length > 10000 || rows.some(function (row) {
      return names ? row.length !== 1 : row.join("").trim() && row.length < minimum;
    })) {
      setStatus(get(id + "Label").textContent + (names ? "请粘贴单列" : "请粘贴至少 " + minimum + " 列") + "，每批 1 至 10000 行。");
      return;
    }
    closeWindows();
    get(id).value = text;
    update(id);
    expand("");
  };
  function bind(id, label, hint) {
    get(id + "Label").textContent = label;
    get(id + "Expand").title = "展开编辑";
    var field = get(id), pick = get(id === "first" ? "pickFirst" : "pickSecond");
    field.placeholder = hint;
    get(id + "Locate").onclick = function () {
      try {
        origins[id].locate();
        setStatus("已定位 " + origins[id].data.label + "。数据未重新读取。", true);
      } catch (e) {
        setStatus(label + "原选区不可用，请打开原工作簿后重新读取。");
      }
    };
    get(id + "Expand").onclick = function () { expand(editor === id ? "" : id); };
    field.ondragover = function (event) {
      event.preventDefault();
      if (get("prepare").disabled) return;
      event.dataTransfer.dropEffect = "copy";
      field.classList.add("dragging");
    };
    field.ondragleave = function () { field.classList.remove("dragging"); };
    field.ondrop = function (event) {
      event.preventDefault();
      field.classList.remove("dragging");
      if (get("prepare").disabled) return;
      var transfer = event.dataTransfer;
      var text = transfer.files && transfer.files.length ? "" : transfer.getData("text/plain");
      if (!text) {
        setStatus(label + "未收到纯文字，请复制并粘贴到本栏。");
        return;
      }
      field.value += (field.value && !/\n$/.test(field.value) ? "\n" : "") + text;
      update(id);
      field.focus();
      field.scrollTop = field.scrollHeight;
    };
    field.onmousemove = function (e) {
      var y = e.clientY - field.getBoundingClientRect().top + field.scrollTop;
      var index = Math.floor(y / 32);
      if (field.hoverIndex === index) return;
      field.hoverIndex = index;
      field.title = field.value.split("\n")[index] || "可粘贴或拖入纯文字，拖入会追加到末尾";
    };
    field.oninput = function () { update(id); };
    var suffix = id === "first" ? "First" : "Second";
    bindSource(id, suffix, label);
    get("clear" + suffix).setAttribute("aria-label", "清空" + label);
    get("clear" + suffix).onclick = function () { clear(id); field.focus(); };
    pick.parentNode.hidden = !host;
    var paste = get("paste" + suffix);
    paste.setAttribute("aria-label", "粘贴到" + label);
    paste.onclick = function () {
      windowTarget = id;
      setStatus("");
      get("windowTitle").textContent = label + " · 粘贴选区";
      get("windowBox").hidden = false;
      get("prepare").classList.add("choosing");
      get("windowText").focus();
    };
    pick.setAttribute("aria-label", label + "读取选区");
    function readColumns(append) {
      try {
        var capture = pins[id] ? TableInput.captureWindow(host, pins[id], 1, names) :
          TableInput.captureSelection(host, 1, names);
        if (append) capture = TableInput.appendColumn(origins[id], capture);
        sourceMenus[id].paint(false);
        field.value = capture.data.values.join("\n");
        update(id, capture);
        if (get("guide").checked) expand("");
      } catch (e) { setStatus(label + "读取失败。" + e.message + " 可重新选取或粘贴。"); }
    }
    pick.onclick = function () { readColumns(false); };
    get("append" + suffix).onclick = function () { readColumns(true); };
    update(id);
  }
  bind("first", names ? "标准名称库" : "待查名单", names ? "每行粘贴一个全称" : "粘贴待查数据");
  bind("second", names ? "待匹配名称" : "来源名单", names ? "输入简称或粘贴通知" : "粘贴匹配字段和提取列");

  get("swap").onclick = function () {
    var first = fields.first.text, origin = origins.first;
    expand("");
    var pin = pins.first;
    pins.first = pins.second;
    pins.second = pin;
    sourceMenus.first.sync();
    sourceMenus.second.sync();
    get("first").value = fields.second.text;
    get("second").value = first;
    update("first", origins.second);
    update("second", origin);
  };
  function resize(percent) {
    var width = get("columns").clientWidth;
    var min = Math.min(50, Math.max(30, Math.ceil(13400 / width)));
    var left = Math.max(min, Math.min(100 - min, Math.round(percent)));
    document.body.style.setProperty("--left", left + "%");
    get("split").setAttribute("aria-valuemin", min);
    get("split").setAttribute("aria-valuemax", 100 - min);
    get("split").setAttribute("aria-valuenow", left);
  }
  var split = get("split");
  resize(50);
  split.onpointerdown = function (e) { split.setPointerCapture(e.pointerId); };
  split.onpointermove = function (e) {
    if (!split.hasPointerCapture(e.pointerId)) return;
    var box = get("columns").getBoundingClientRect();
    resize((e.clientX - box.left) * 100 / box.width);
  };
  split.ondblclick = function () { resize(50); };
  split.onkeydown = function (e) {
    if (e.key !== "ArrowLeft" && e.key !== "ArrowRight") return;
    e.preventDefault();
    resize(Number(split.getAttribute("aria-valuenow")) + (e.key === "ArrowLeft" ? -5 : 5));
  };
  function fitColumns() {
    if (get("columns").clientWidth) resize(Number(split.getAttribute("aria-valuenow")));
  }
  root.addEventListener("resize", fitColumns);
  if (root.ResizeObserver) {
    new root.ResizeObserver(fitColumns).observe(get("columns"));
  }

  function values(field) {
    return field.selection ? field.selection.values :
      TableInput.parse(field.text).map(function (row) { return row[0]; });
  }
  function startReview(state) {
    var inputs = state && state.extracted ? state.draft.split("\n").map(function (s) {
      return s.trim();
    }).filter(Boolean) : values(fields.second);
    if (review) review.clear();
    review = TableNames.createReview(values(fields.first), inputs);
    entries = [];
    review.groups.forEach(function (entry) {
      entry.rows.forEach(function (index) { entries[index] = entry; });
    });
    if (state) {
      state.choices.forEach(function (choice, index) {
        if (choice !== null) review.custom(entries[index], choice, [index]);
      });
    }
    actions = 0;
    get("priorityReview").checked = get("priority").checked;
    show({ state: state || { extracted: false, draft: "" } });
    filter("all");
  }
  function add(parent, tag, text, style) {
    var el = document.createElement(tag);
    el.textContent = text;
    el.className = style || "";
    if (tag === "button") el.type = "button";
    parent.appendChild(el);
    return el;
  }
  function change(fn) {
    fn();
    actions++;
    expanded = -1;
    render();
  }
  function rowView(parent, row, index, pending) {
    var entry = entries[index], list = entry.candidates;
    var start = fields.second.selection && fields.second.selection.start || 1;
    var line = add(parent, "div", "", "compare");
    var left = add(line, "span", "", "original");
    add(left, "small", start + index);
    add(left, "span", row.original || "—").title = row.original;
    if (!pending && !row.confirmed) {
      add(line, "span", row.value || "—").title = row.value;
      add(line, "small", row.original ? "原文一致" : "空行", "wide");
      return;
    }
    var warning = list.length && list[0].warning;
    var label = !list.length ? "未找到" : list.length > 1 ? list.length + " 个候选" :
      warning ? "同音待核" : list[0].name;
    if (row.confirmed) label = row.value;
    var button = add(line, "button", label, row.confirmed ? "candidate confirmed" : "candidate");
    button.title = label + " · 点击核对";
    button.setAttribute("aria-expanded", String(expanded === index));
    button.onclick = function () {
      expanded = expanded === index ? -1 : index;
      render();
      if (expanded === index) get("options").scrollIntoView({ block: "nearest" });
    };
    if (pending && entry.status === "待确认" && !warning) {
      add(line, "button", "确认此项", "link wide").onclick = function () {
        change(function () { review.confirm(entry, list[0], [index]); });
      };
    } else {
      add(line, "button", row.confirmed ? "改选" : "查看详情", "link wide").onclick = button.onclick;
    }
    if (index !== expanded) return;
    var options = add(parent, "div", "", "options");
    options.id = "options";
    add(options, "small", "第 " + (start + index) + " 行 · " + row.original);
    list.slice(0, 4).forEach(function (candidate) {
      if (candidate.warning) add(options, "p", candidate.reason + " · 同音可能是不同名称");
      var select = add(options, "button", candidate.name);
      select.title = candidate.reason;
      select.onclick = function () {
        change(function () { review.confirm(entry, candidate, [index]); });
      };
    });
    add(options, "button", "保留原名", "link").onclick = function () {
      change(function () { review.custom(entry, row.original, [index]); });
    };
    add(options, "button", list.length > 4 ? "查看全部候选 ↗" : "另选或手填 ↗", "link").onclick = function () {
      launch(true, index);
    };
  }
  function render() {
    resetCopy();
    var results = review.results(), shown = [], counts = { all: results.length, todo: 0, done: 0 };
    var priority = get("priorityReview").checked;
    var exceptions = [], simple = [], complete = [];
    var unique = 0, rows = get("rows"), grid = get("grid"), top = grid.scrollTop;
    results.forEach(function (row, i) {
      var entry = entries[i];
      var pending = !row.confirmed && entry.status !== "原文一致" && entry.status !== "缺少名称";
      var group = pending ? "todo" : "done";
      counts[group]++;
      var safe = pending && entry.status === "待确认" && !entry.candidates[0].warning;
      if (safe) unique++;
      if (mode !== "all" && mode !== group) return;
      var bucket = !priority ? shown : !pending ? complete : safe ? simple : exceptions;
      bucket.push({ index: i, pending: pending });
    });
    if (priority) shown = exceptions.concat(simple, complete);
    ["all", "todo", "done"].forEach(function (key, i) {
      get(key).textContent = ["全部", "待核对", "已处理"][i] + " " + counts[key];
      get(key).setAttribute("aria-pressed", String(mode === key));
    });
    get("unique").hidden = !unique || mode === "done";
    get("reviewTip").hidden = !get("unique").hidden;
    get("unique").textContent = "确认唯一项 " + unique;
    get("undo").disabled = !actions;
    get("summary").textContent = priority ? "多候选、同音和未找到优先。复制前请恢复原序。" : mode !== "all" ? "复制前请返回全部，保留原始行序。" :
      counts.todo ? counts.todo + " 行待核对，未确认时保留原名。" : "核对完成，按原始行序复制，不含表头。";
    get("copy").textContent = priority ? "按原序查看全部" : mode === "all" ? "复制结果列" : "查看全部结果";
    delivered.state.choices = results.map(function (row) { return row.confirmed ? row.value : null; });
    delivered.text = TableBridge.nameText(results);
    rows.textContent = "";
    if (!shown.length) add(rows, "p", "没有符合条件的记录", "empty");
    var cursor = 0;
    function more() {
      var end = Math.min(cursor + 100, shown.length);
      var fragment = document.createDocumentFragment();
      while (cursor < end) {
        var item = shown[cursor++];
        rowView(fragment, results[item.index], item.index, item.pending);
      }
      rows.appendChild(fragment);
    }
    more();
    while (cursor < shown.length && grid.scrollHeight < top + grid.clientHeight + 100) more();
    grid.scrollTop = top;
    grid.onscroll = function () {
      if (cursor < shown.length && grid.scrollTop + grid.clientHeight >= grid.scrollHeight - 150) more();
    };
  }
  function filter(key) {
    mode = key;
    expanded = -1;
    get("grid").scrollTop = 0;
    render();
  }
  ["all", "todo", "done"].forEach(function (key) {
    get(key).onclick = function () { filter(key); };
  });
  get("priorityReview").onchange = function () {
    get("priority").checked = this.checked;
    filter(mode === "done" ? "all" : mode);
  };
  get("priority").onchange = function () { get("priorityReview").checked = this.checked; };
  get("unique").onclick = function () {
    change(function () { review.confirmUnique(); });
  };
  get("undo").onclick = function () {
    if (actions && review.undo()) {
      actions--;
      filter("all");
    }
  };

  function open(hash) {
    var path = hash ? page + ".html" + hash : "dock.html?floating#" + page;
    if (floating && hash) {
      get("leaveReview").textContent = get("delivery").hidden ? "← 返回输入" : "← 返回结果";
      get("workspace").hidden = false;
      document.querySelector("main").hidden = true;
      get("detail").src = path;
      return true;
    }
    var url = root.location.href.split(/[?#]/)[0].replace(/[^/]*$/, path);
    if (!host) return !!root.open(url, "_blank");
    return root.TableFloating.open(host, url, title, names ? 1080 : 980, 700);
  }
  function busy(value) {
    get("prepare").disabled = value;
    get("review").disabled = value;
    ["clear", "examples", "standalone", "copy", "next", "edit", "resume", "home"].forEach(function (id) {
      get(id).disabled = value;
    });
    get("cancel").hidden = !value;
  }
  function launch(inWindow, focusRow) {
    expand("");
    resetCopy();
    var missing = !fields.first.text.trim() ? "first" : !fields.second.text.trim() ? "second" : "";
    if (missing) {
      setStatus("请先读取或粘贴" + get(missing + "Label").textContent + "。");
      get(missing).focus();
      return;
    }
    if (names && (/\t/.test(fields.first.text) || /\t/.test(fields.second.text))) {
      setStatus((/\t/.test(fields.first.text) ? "标准名称库" : "待匹配名称") + "有多列，请每行只粘贴一个名称。");
      return;
    }
    if (!names && fields.second.text.split("\n")[0].split("\t").length < 2) {
      setStatus("来源名单至少需要一个匹配字段和一个提取列，请追加列或重新粘贴。");
      return;
    }
    if (names && !inWindow) {
      if (review) {
        show(delivered);
        render();
        return;
      }
      if (fields.second.selection || !TableInput.isNotice(fields.second.text)) {
        startReview(null);
        return;
      }
    }
    busy(true);
    setStatus(floating ? "" : "请在浮窗核对，预览后点「送回侧栏」。");
    try {
      cancel = TableBridge.launch(open, { fields: fields, priority: get("priority").checked, focusRow: focusRow, state: delivered && delivered.state }, function (result, message) {
        if (floating) {
          get("workspace").hidden = true;
          document.querySelector("main").hidden = false;
          // 连续核对同一工具时，必须销毁旧页面，避免只更新 URL 片段而跳过新会话的握手。
          var previous = get("detail"), fresh = previous.cloneNode(false);
          fresh.removeAttribute("src");
          previous.parentNode.replaceChild(fresh, previous);
        }
        busy(false);
        if (result && names) startReview(result.state);
        else if (result) show(result);
        setStatus(message);
      }, floating ? get("detail") : null);
    } catch (e) {
      busy(false);
      setStatus(floating ? "无法载入核对页面，请重试。" : "无法建立本地连接，请使用独立浮窗。");
    }
  }
  get("launch").onclick = function () { launch(false); };
  get("resume").onclick = function () { launch(true); };
  document.onkeydown = function (event) {
    if (get("prepare").disabled) return;
    if (names && !get("delivery").hidden && (event.ctrlKey || event.metaKey) &&
        !event.shiftKey && event.key.toLowerCase() === "z" && !get("undo").disabled) {
      event.preventDefault();
      get("undo").click();
      return;
    }
    if (windowTarget) {
      if (event.key === "Escape") closeWindows();
      return;
    }
    if (event.key === "Escape" && editor) expand("");
    if ((event.ctrlKey || event.metaKey) && event.key === "Enter" &&
        !get("prepare").hidden && !get("prepare").disabled) {
      event.preventDefault();
      launch();
    }
  };
  get("cancel").onclick = function () { if (cancel) cancel(); };
  get("leaveReview").onclick = get("cancel").onclick;
  root.addEventListener("pagehide", function () { if (cancel) cancel(); });
  get("standalone").onclick = function () {
    try {
      if (open("") === false) throw new Error();
      setStatus("独立浮窗需重新读取或粘贴，两边数据互不影响。");
    } catch (e) { setStatus("未能打开独立浮窗，请检查 WPS 加载项环境。"); }
  };
  get("copy").onclick = function () {
    resetCopy();
    if (names && (mode !== "all" || get("priorityReview").checked)) {
      get("priorityReview").checked = get("priority").checked = false;
      filter("all");
      return;
    }
    var token = revision, text = delivered.text;
    function fallback() {
      if (token !== revision) return;
      manual.hidden = false;
      manual.value = text;
      manual.focus();
      manual.select();
      setStatus("请按 Ctrl+C 或 ⌘C 复制已选内容。");
    }
    try {
      root.navigator.clipboard.writeText(text).then(function () {
        if (token === revision) setStatus("已复制，请粘贴到空白区域。", true);
      }, fallback);
    } catch (e) { fallback(); }
  };
  function clear(id) {
    get(id).value = "";
    update(id);
  }
  get("next").onclick = function () {
    expand("");
    var id = names ? "second" : "first";
    clear(id);
    get(id).focus();
  };
  get("edit").onclick = function () {
    resetCopy();
    get("examples").hidden = get("prepare").hidden = false;
    get("delivery").hidden = true;
    fitColumns();
    get("launch").textContent = "继续核对";
  };
  get("clear").onclick = function () {
    closeWindows();
    expand("");
    pins = {};
    sourceMenus.first.sync();
    sourceMenus.second.sync();
    clear("first");
    clear("second");
  };
  if (!names) get("examples").remove(2);
  get("examples").onchange = function () {
    var example = this.value;
    this.value = "";
    if (!example || ((fields.first.text || fields.second.text) &&
        !root.confirm("用虚构示例替换两栏数据和本批核对结果？"))) return;
    closeWindows();
    expand("");
    if (names && example === "list") {
      var sample = NameSamples.names();
      ["first", "second"].forEach(function (id) {
        var lines = id === "first" ? sample.standards : sample.inputs;
        get(id).value = lines.join("\n");
        update(id, { data: { values: lines, start: 2, example: true, label: "虚构示例" } });
      });
    } else {
      get("first").value = names ? "青河中路社区\n青河西路社区\n云城市人民政府办公室" :
        "张伟\t甲局\n王芳\t乙局\n赵云\t丙局";
      get("second").value = names ? "参会单位有青中、青西社区、云城市府办，请按时参加。" :
        "张伟\t甲局\t主任\n王芳\t乙局\t科员\n王芳\t乙局\t副科长";
      update("first");
      update("second");
    }
    setStatus("已载入虚构示例。" + (pins.first || pins.second ? "固定窗口未改变。" : ""), true);
  };
  get("home").hidden = root.location.search !== "?from=panel";
  get("home").onclick = function () {
    if ((!fields.first.text && !fields.second.text) || root.confirm("返回工作台会清空本批数据，继续吗？")) {
      root.location.replace("panel.html");
    }
  };
})(window);
