(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var host = root.wps;
  var keyPairs = [{ name: "姓名", exp: -1, act: -1 }, { name: "单位", exp: -1, act: -1 }];
  var compPairs = [{ name: "职务", exp: -1, act: -1 }];
  var expSchema = { width: 0, titles: [], rows: [] };
  var actSchema = { width: 0, titles: [], rows: [] };
  var lastResult = null, visible = [], filterMode = "all";
  var page = 0, pageSize = 100, copyToken = 0, upstreamUnprocessed = 0, dupButton = null;

  if (host) {
    get("pickExp").hidden = false;
    get("pickAct").hidden = false;
  }

  function clearCopy() {
    copyToken++;
    get("manual").hidden = true;
    get("manual").value = "";
    get("copyStatus").textContent = "";
  }

  function invalidate() {
    lastResult = null;
    visible = [];
    page = 0;
    clearCopy();
    if (dupButton) dupButton.setAttribute("aria-expanded", "false");
    dupButton = null;
    get("dupDetail").hidden = true;
    get("resultSection").hidden = true;
    get("message").textContent = "";
    get("message").className = "";
  }

  function setError(msg) {
    get("message").className = "error";
    get("message").textContent = msg;
  }

  function parseSide(text, hasHeader) {
    if (!text.trim()) return { width: 0, titles: [], rows: [] };
    var all = root.TableInput.parse(text);
    var width = all.length ? all[0].length : 0;
    if (hasHeader) {
      return {
        width: width,
        titles: all[0].map(function (s) { return s.trim(); }),
        rows: all.slice(1)
      };
    }
    return { width: width, titles: [], rows: all };
  }

  function findUniqueTitle(titles, name) {
    if (!titles.length || !name) return -1;
    var idx = titles.indexOf(name);
    return idx >= 0 && titles.lastIndexOf(name) === idx ? idx : -1;
  }

  function autoMapPairs(pairs, startFallback) {
    pairs.forEach(function (pair, i) {
      if (expSchema.titles.length) {
        pair.exp = findUniqueTitle(expSchema.titles, pair.name);
      } else if (expSchema.width > startFallback + i) {
        pair.exp = startFallback + i;
      } else {
        pair.exp = -1;
      }
      if (actSchema.titles.length) {
        pair.act = findUniqueTitle(actSchema.titles, pair.name);
      } else if (actSchema.width > startFallback + i) {
        pair.act = startFallback + i;
      } else {
        pair.act = -1;
      }
    });
  }

  function buildSelect(schema, selectedVal, label) {
    var sel = document.createElement("select");
    sel.setAttribute("aria-label", label);
    sel.add(new Option("请选择", "-1"));
    for (var i = 0; i < schema.width; i++) {
      sel.add(new Option("第 " + (i + 1) + " 列" + (schema.titles[i] ? " · " + schema.titles[i] : ""), String(i)));
    }
    sel.value = selectedVal >= 0 && selectedVal < schema.width ? String(selectedVal) : "-1";
    return sel;
  }

  function renderAliasSelector() {
    var sel = get("aliasKeySelect");
    var prev = sel.value;
    sel.options.length = 0;
    sel.add(new Option("不启用", "-1"));
    keyPairs.forEach(function (pair, i) {
      sel.add(new Option("身份列 " + (i + 1) + " · " + (pair.name || "未命名"), String(i)));
    });
    if (prev !== "-1" && Number(prev) < keyPairs.length) sel.value = prev;
    else sel.value = "-1";
  }

  function renderPairs() {
    function renderList(containerId, list, isKey) {
      var box = get(containerId);
      box.textContent = "";
      var head = document.createElement("div");
      head.className = "pairRow pairHeaderRow";
      head.setAttribute("aria-hidden", "true");
      ["字段名", "应报名单列", "实报名单列", ""].forEach(function (text) {
        var span = document.createElement("span");
        span.textContent = text;
        head.appendChild(span);
      });
      box.appendChild(head);
      list.forEach(function (pair, idx) {
        var row = document.createElement("div");
        row.className = "pairRow";
        var nameInput = document.createElement("input");
        nameInput.type = "text";
        nameInput.value = pair.name;
        nameInput.placeholder = isKey ? "身份字段名" : "比较字段名";
        nameInput.setAttribute("aria-label", (isKey ? "身份字段名 " : "比较字段名 ") + (idx + 1));
        nameInput.onchange = function () {
          pair.name = nameInput.value.trim();
          invalidate();
          renderAliasSelector();
        };

        var expSel = buildSelect(expSchema, pair.exp, "应报 " + pair.name);
        expSel.onchange = function () { pair.exp = Number(expSel.value); invalidate(); };
        var actSel = buildSelect(actSchema, pair.act, "实报 " + pair.name);
        actSel.onchange = function () { pair.act = Number(actSel.value); invalidate(); };

        row.appendChild(nameInput);
        row.appendChild(expSel);
        row.appendChild(actSel);

        if (!isKey || list.length > 1) {
          var del = document.createElement("button");
          del.type = "button";
          del.className = "link danger";
          del.textContent = "删";
          del.onclick = function () {
            list.splice(idx, 1);
            invalidate();
            renderPairs();
          };
          row.appendChild(del);
        }
        box.appendChild(row);
      });
    }
    renderList("keyPairs", keyPairs, true);
    renderList("compPairs", compPairs, false);
    renderAliasSelector();
  }

  function refreshInputs(shouldAutoMap) {
    invalidate();
    expSchema = parseSide(get("expInput").value, get("expHeader").checked);
    actSchema = parseSide(get("actInput").value, get("actHeader").checked);
    get("expMeta").textContent = expSchema.width ? expSchema.rows.length + " 行 · " + expSchema.width + " 列" : "尚未输入";
    get("actMeta").textContent = actSchema.width ? actSchema.rows.length + " 行 · " + actSchema.width + " 列" : "尚未输入";
    if (shouldAutoMap) {
      autoMapPairs(keyPairs, 0);
      autoMapPairs(compPairs, keyPairs.length);
    }
    renderPairs();
  }

  function detectTraceCols(titles) {
    if (!titles || !titles.length) return null;
    var f = titles.indexOf("来源文件"), s = titles.indexOf("工作表"), r = titles.indexOf("原行号");
    if (f < 0 && s < 0 && r < 0) return null;
    return { file: f >= 0 ? f : null, sheet: s >= 0 ? s : null, row: r >= 0 ? r : null };
  }

  function statusClass(group) {
    if (group === "已报名") return "st-ok";
    if (group === "未报名" || group === "身份字段缺失") return "st-err";
    return "st-warn";
  }

  function showDupDetail(rec, source) {
    if (dupButton) dupButton.setAttribute("aria-expanded", "false");
    dupButton = source || null;
    if (dupButton) dupButton.setAttribute("aria-expanded", "true");
    get("dupTitle").textContent = "重复来源明细：" + rec.keys.join(" / ") + "（" + rec.status + "）";
    var head = get("dupHead");
    head.textContent = "";
    ["来源侧", "位置与来源"].concat(lastResult.keyNames, lastResult.compareNames).forEach(function (h) {
      var th = document.createElement("th");
      th.textContent = h;
      head.appendChild(th);
    });
    var body = get("dupBody");
    body.textContent = "";
    function appendEntries(sideLabel, entries) {
      entries.forEach(function (e) {
        var tr = body.insertRow(-1);
        [sideLabel, e.trace].concat(e.keys, e.compares).forEach(function (v) {
          tr.insertCell(-1).textContent = v;
        });
      });
    }
    appendEntries("应报名单", rec.expectedEntries);
    appendEntries("实报名单", rec.actualEntries);
    get("dupDetail").hidden = false;
  }

  function renderPage() {
    var body = get("resBody");
    body.textContent = "";
    var start = page * pageSize;
    var end = Math.min(visible.length, start + pageSize);
    visible.slice(start, end).forEach(function (rec, idx) {
      var tr = body.insertRow(-1);
      tr.insertCell(-1).textContent = String(start + idx + 1);
      rec.keys.forEach(function (k) { tr.insertCell(-1).textContent = k; });
      var stCell = tr.insertCell(-1);
      stCell.className = statusClass(rec.group);
      var st = document.createElement("span");
      st.className = "statusPill " + statusClass(rec.group);
      st.textContent = rec.status;
      stCell.appendChild(st);
      var posCell = tr.insertCell(-1);
      posCell.textContent = rec.position;
      posCell.className = "posCell";
      var detCell = tr.insertCell(-1);
      detCell.textContent = rec.detail;
      if (rec.group === "重复复核") {
        var btn = document.createElement("button");
        btn.type = "button";
        btn.className = "candidateLink";
        btn.textContent = "展开全部来源";
        btn.setAttribute("aria-expanded", "false");
        btn.setAttribute("aria-controls", "dupDetail");
        btn.onclick = function () { showDupDetail(rec, btn); };
        detCell.appendChild(btn);
      }
    });
    if (!visible.length) {
      var empty = body.insertRow(-1);
      var cell = empty.insertCell(-1);
      cell.colSpan = 4 + lastResult.keyNames.length;
      cell.className = "emptyCell";
      cell.textContent = "当前筛选下没有记录，可切换其他状态查看。";
    }
    var paged = visible.length > pageSize;
    get("resPages").hidden = !paged;
    if (paged) {
      get("prevPage").disabled = page === 0;
      get("nextPage").disabled = end >= visible.length;
      get("pageInfo").textContent = "第 " + (start + 1) + "–" + end + " / " + visible.length + " 条";
      get("copyAllHint").textContent = "复制将输出当前筛选全部 " + visible.length + " 条";
    }
  }

  function renderFiltered() {
    if (!lastResult) return;
    clearCopy();
    get("dupDetail").hidden = true;
    page = 0;
    var c = lastResult.counts;
    var defs = [
      ["fAll", "all", "全部 " + c.all],
      ["fFollowup", "followup", "待跟进 " + c.followup],
      ["fUnreg", "未报名", "未报名 " + c.unregistered],
      ["fAdded", "新增待确认", "新增 " + c.added],
      ["fChanged", "信息变化", "变化 " + c.changed],
      ["fDup", "重复复核", "重复 " + c.duplicate],
      ["fMissing", "身份字段缺失", "缺项 " + c.missing],
      ["fMatched", "已报名", "已报名无变化 " + c.matched]
    ];
    defs.forEach(function (d) {
      var btn = get(d[0]);
      btn.textContent = d[2];
      btn.setAttribute("aria-pressed", String(filterMode === d[1]));
    });

    visible = lastResult.records.filter(function (rec) {
      if (filterMode === "all") return true;
      if (filterMode === "followup") return rec.group !== "已报名";
      return rec.group === filterMode;
    });
    get("shown").textContent = visible.length ? "当前显示 " + visible.length + " 条" : "当前筛选无记录";
    get("copy").disabled = !visible.length;
    renderPage();
  }

  function runPreview() {
    invalidate();
    if (!expSchema.rows.length || !actSchema.rows.length) {
      setError("应报名单和实报名单均需至少包含一行数据。");
      return;
    }
    try {
      var res = root.TableReconcile.reconcile(expSchema.rows, actSchema.rows, {
        expectedKeyCols: keyPairs.map(function (p) { return p.exp; }),
        actualKeyCols: keyPairs.map(function (p) { return p.act; }),
        keyNames: keyPairs.map(function (p, i) { return p.name || ("身份" + (i + 1)); }),
        expectedCompareCols: compPairs.map(function (p) { return p.exp; }),
        actualCompareCols: compPairs.map(function (p) { return p.act; }),
        compareNames: compPairs.map(function (p, i) { return p.name || ("比较" + (i + 1)); }),
        expectedStartRow: get("expHeader").checked ? 2 : 1,
        actualStartRow: get("actHeader").checked ? 2 : 1,
        expectedTraceCols: detectTraceCols(expSchema.titles),
        actualTraceCols: detectTraceCols(actSchema.titles),
        aliases: root.TableInput.parse(get("aliases").value),
        aliasKeyIndex: Number(get("aliasKeySelect").value),
        unprocessedTables: upstreamUnprocessed
      });
      lastResult = res;
      filterMode = "all";
      get("resultSection").hidden = false;
      var warnBox = get("warningsBox");
      warnBox.textContent = "";
      res.warnings.forEach(function (w) {
        var div = document.createElement("div");
        div.className = "warnBanner";
        div.textContent = w;
        warnBox.appendChild(div);
      });

      var head = get("resHead");
      head.textContent = "";
      ["序号"].concat(res.keyNames, ["状态", "原位置与来源", "详情与变化"]).forEach(function (h) {
        var th = document.createElement("th");
        th.textContent = h;
        head.appendChild(th);
      });

      var c = res.counts;
      get("message").textContent = "核对完成：共 " + c.all + " 项（未报名 " + c.unregistered +
        "、新增 " + c.added + "、信息变化 " + c.changed + "、重复 " + c.duplicate +
        "、缺项 " + c.missing + "、已报名无变化 " + c.matched + "）。";
      renderFiltered();
    } catch (e) {
      setError(e.message);
    }
  }

  get("copy").onclick = function () {
    if (!lastResult || !visible.length) return;
    clearCopy();
    var token = copyToken;
    var text = lastResult.formatCopy(visible);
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
        if (token === copyToken) status.textContent = "已复制当前筛选全部 " + visible.length + " 条及表头。";
      }, fallback);
    } catch (e) { fallback(); }
  };

  document.onkeydown = function (event) {
    if (event.key === "Escape" && !get("dupDetail").hidden) {
      event.preventDefault();
      get("closeDup").onclick();
      return;
    }
    if ((event.ctrlKey || event.metaKey) && event.key === "Enter") {
      event.preventDefault();
      runPreview();
    }
  };
  get("expInput").oninput = function () { refreshInputs(true); };
  get("actInput").oninput = function () { refreshInputs(true); };
  get("expHeader").onchange = function () { refreshInputs(true); };
  get("actHeader").onchange = function () { refreshInputs(true); };
  get("aliases").oninput = function () {
    if (get("aliases").value.trim() && get("aliasKeySelect").value === "-1") {
      for (var i = 0; i < keyPairs.length; i++) {
        if (/(单位|部门|机构)/.test(keyPairs[i].name)) {
          get("aliasKeySelect").value = String(i);
          break;
        }
      }
    }
    invalidate();
  };
  get("aliasKeySelect").onchange = invalidate;
  get("preview").onclick = runPreview;
  get("closeDup").onclick = function () {
    get("dupDetail").hidden = true;
    if (dupButton) {
      dupButton.setAttribute("aria-expanded", "false");
      dupButton.focus();
      dupButton = null;
    }
  };
  get("prevPage").onclick = function () { if (page > 0) { page--; renderPage(); } };
  get("nextPage").onclick = function () {
    if ((page + 1) * pageSize < visible.length) { page++; renderPage(); }
  };

  get("addKeyPair").onclick = function () {
    keyPairs.push({ name: "身份" + (keyPairs.length + 1), exp: -1, act: -1 });
    invalidate();
    renderPairs();
  };
  get("addCompPair").onclick = function () {
    compPairs.push({ name: "比较" + (compPairs.length + 1), exp: -1, act: -1 });
    invalidate();
    renderPairs();
  };

  ["fAll", "fFollowup", "fUnreg", "fAdded", "fChanged", "fDup", "fMissing", "fMatched"].forEach(function (id) {
    get(id).onclick = function () {
      filterMode = this.getAttribute("data-mode");
      renderFiltered();
    };
  });

  function pickTo(fieldId) {
    try {
      var sel = root.TableInput.readSelectionTable(host);
      get(fieldId).value = sel.text;
      refreshInputs(true);
    } catch (e) { setError(e.message); }
  }
  get("pickExp").onclick = function () { pickTo("expInput"); };
  get("pickAct").onclick = function () { pickTo("actInput"); };

  get("demoRoster").onclick = function () {
    if ((get("expInput").value || get("actInput").value) && !root.confirm("用虚构报名核对示例替换当前数据？")) return;
    keyPairs = [{ name: "姓名", exp: 0, act: 0 }, { name: "单位", exp: 1, act: 1 }];
    compPairs = [{ name: "职务", exp: 2, act: 2 }];
    get("expHeader").checked = get("actHeader").checked = true;
    get("expInput").value = "姓名\t单位\t职务\n张桐\t青川市教育局\t科员\n林禾\t甲局\t主任\n方宁\t乙局\t科员\n周岚\t丙局\t科员";
    get("actInput").value = "姓名\t单位\t职务\n张桐\t青川市教育局\t科员\n林禾\t甲局\t主任\n林禾\t甲局\t主任\n方宁\t乙局\t主任\n陈星\t丁局\t科员\n\t乙局\t科员";
    get("aliases").value = "";
    refreshInputs(true);
    runPreview();
  };

  get("demoTransfer").onclick = function () {
    if ((get("expInput").value || get("actInput").value) && !root.confirm("用虚构人员调动示例替换当前数据？")) return;
    keyPairs = [{ name: "人员编号", exp: 0, act: 0 }];
    compPairs = [{ name: "单位", exp: 2, act: 2 }, { name: "职务", exp: 3, act: 3 }];
    get("expHeader").checked = get("actHeader").checked = true;
    get("expInput").value = "人员编号\t姓名\t单位\t职务\nE01\t张桐\t甲局\t科员\nE02\t林禾\t乙局\t主任";
    get("actInput").value = "人员编号\t姓名\t单位\t职务\nE01\t张桐\t乙局\t主任\nE02\t林禾\t乙局\t主任";
    get("aliases").value = "";
    refreshInputs(true);
    runPreview();
  };

  get("clear").onclick = function () {
    upstreamUnprocessed = 0;
    get("expInput").value = "";
    get("actInput").value = "";
    get("aliases").value = "";
    keyPairs = [{ name: "姓名", exp: -1, act: -1 }, { name: "单位", exp: -1, act: -1 }];
    compPairs = [{ name: "职务", exp: -1, act: -1 }];
    refreshInputs(true);
  };

  if (root.TableBridge) {
    root.TableBridge.receiveHandoff("reconcile", function (payload) {
      if (!payload) return;
      if (payload.clear) { get("clear").onclick(); return; }
      if (typeof payload.unprocessedTables === "number") upstreamUnprocessed = payload.unprocessedTables;
      if (typeof payload.expectedTsv === "string") {
        get("expHeader").checked = payload.expectedHeader !== false;
        get("expInput").value = payload.expectedTsv;
      }
      if (typeof payload.actualTsv === "string") {
        get("actHeader").checked = payload.actualHeader !== false;
        get("actInput").value = payload.actualTsv;
      }
      refreshInputs(true);
      if (expSchema.rows.length && actSchema.rows.length) {
        runPreview();
      }
    });
  }

  refreshInputs(true);
})(window);
