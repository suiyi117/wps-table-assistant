(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var host = root.wps;
  var schema = root.TableMerge.defaultSchema().columns;
  var tables = [];
  var lastResult = null;
  var nextSchemaId = 4, nextTableId = 1;
  var page = 0, pageSize = 100, copyToken = 0;

  if (host) {
    get("pickSelection").hidden = false;
    get("openSheetPicker").hidden = false;
  }

  function clearCopy() {
    copyToken++;
    get("manual").hidden = true;
    get("manual").value = "";
    get("copyStatus").textContent = "";
  }

  function invalidate() {
    lastResult = null;
    page = 0;
    clearCopy();
    get("resultSection").hidden = true;
    get("message").textContent = "";
    get("message").className = "";
    if (root.TableBridge) root.TableBridge.notifyUpstreamChanged("merge");
  }

  function setError(msg) {
    get("message").className = "error";
    get("message").textContent = msg;
  }

  function renderSchema() {
    var box = get("schemaList");
    box.textContent = "";
    schema.forEach(function (col, idx) {
      var item = document.createElement("div");
      item.className = "schemaItem";
      var input = document.createElement("input");
      input.type = "text";
      input.value = col.name;
      input.setAttribute("aria-label", "目标列名 " + (idx + 1));
      input.onchange = function () {
        col.name = input.value.trim();
        recomputeAllAutoMappings();
        invalidate();
        renderTables();
      };
      var reqLabel = document.createElement("label");
      var req = document.createElement("input");
      req.type = "checkbox";
      req.checked = !!col.required;
      req.onchange = function () {
        col.required = req.checked;
        invalidate();
        renderTables();
      };
      reqLabel.appendChild(req);
      reqLabel.appendChild(document.createTextNode("必需"));
      item.appendChild(input);
      item.appendChild(reqLabel);
      if (schema.length > 1) {
        var del = document.createElement("button");
        del.type = "button";
        del.className = "link danger";
        del.textContent = "删除";
        del.onclick = function () {
          schema.splice(idx, 1);
          recomputeAllAutoMappings();
          invalidate();
          renderSchema();
          renderTables();
        };
        item.appendChild(del);
      }
      box.appendChild(item);
    });
  }

  function initTableMapping(table, resetHeader) {
    if (table.error || !table.rawRows || !table.rawRows.length) return;
    try {
      var pref = resetHeader ? null : table.headerRow;
      var det = root.TableMerge.detectHeaderAndMapping(table.rawRows, { columns: schema }, pref);
      table.headerRow = det.headerRow;
      table.mapping = det.mapping;
      table.duplicateHeaders = det.duplicateHeaders;
      table.confirmed = det.autoResolved;
    } catch (ignore) {}
  }

  function recomputeAllAutoMappings() {
    tables.forEach(function (t) { initTableMapping(t, false); });
  }

  function tableStatus(table) {
    if (table.error) return { label: "读取失败", cls: "err", hint: table.error, unmappedOpt: [] };
    if (!table.rawRows || !table.rawRows.length) return { label: "无数据", cls: "err", hint: "表格为空", unmappedOpt: [] };
    var missing = [];
    var unmappedOpt = [];
    var used = Object.create(null);
    var dup = false;
    schema.forEach(function (col) {
      var idx = table.mapping && typeof table.mapping[col.id] === "number" ? table.mapping[col.id] : -1;
      if (idx < 0) {
        if (col.required) missing.push(col.name);
        else unmappedOpt.push(col.name);
      } else {
        if (used[idx]) dup = true;
        used[idx] = true;
      }
    });
    if (dup) return { label: "映射冲突", cls: "warn", hint: "存在多个目标列指向同一源列", unmappedOpt: unmappedOpt };
    if (missing.length) return { label: "缺必需列", cls: "warn", hint: "请指定：" + missing.join("、"), unmappedOpt: unmappedOpt };
    if (unmappedOpt.length && !table.confirmed) {
      return { label: "待确认", cls: "warn", hint: "可选列未映射：" + unmappedOpt.join("、"), unmappedOpt: unmappedOpt };
    }
    return { label: "就绪", cls: "", hint: "", unmappedOpt: unmappedOpt };
  }

  function renderTables() {
    var box = get("tablesList");
    box.textContent = "";
    get("tableCount").textContent = tables.length ? "已导入 " + tables.length + " 份表" : "尚未导入";
    if (!tables.length) {
      var empty = document.createElement("div");
      empty.className = "emptyState tablesEmpty";
      var emptyTitle = document.createElement("strong");
      emptyTitle.textContent = "还没有上报表格";
      empty.appendChild(emptyTitle);
      empty.appendChild(document.createTextNode("可粘贴表格内容、选择本地 CSV / TSV 文件，或将文件拖到上方导入。"));
      box.appendChild(empty);
    }
    tables.forEach(function (table, tIdx) {
      var st = tableStatus(table);
      var card = document.createElement("div");
      card.className = "tableItem" + (st.cls ? " " + st.cls : "");
      card.setAttribute("data-table-id", table.id);

      var head = document.createElement("div");
      head.className = "tableItemHead";
      var title = document.createElement("strong");
      title.textContent = table.fileName + " · " + table.sheetName;
      var badge = document.createElement("span");
      badge.className = "badge" + (st.cls ? " " + st.cls : "");
      badge.textContent = st.label;
      var meta = document.createElement("small");
      meta.textContent = table.error ? st.hint :
        (table.rawRows.length + " 行" + (st.hint ? " · " + st.hint : ""));
      var toggleBtn = null;
      if (!table.error && table.rawRows.length) {
        toggleBtn = document.createElement("button");
        toggleBtn.type = "button";
        toggleBtn.className = "link tableToggle";
        toggleBtn.textContent = table.collapsed ? "展开详情" : "收起详情";
        toggleBtn.setAttribute("aria-expanded", String(!table.collapsed));
        toggleBtn.onclick = function () {
          table.collapsed = !table.collapsed;
          renderTables();
        };
      }
      var removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.className = "link danger right";
      removeBtn.textContent = "移除";
      removeBtn.setAttribute("aria-label", "移除 " + table.fileName + " " + table.sheetName);
      removeBtn.onclick = function () {
        tables.splice(tIdx, 1);
        invalidate();
        renderTables();
      };
      head.appendChild(title);
      head.appendChild(badge);
      head.appendChild(meta);
      if (st.label === "待确认" && st.unmappedOpt && st.unmappedOpt.length) {
        var confirmBtn = document.createElement("button");
        confirmBtn.type = "button";
        confirmBtn.className = "soft confirmOptional";
        confirmBtn.textContent = "确认留空纳入";
        confirmBtn.onclick = function () {
          table.confirmed = true;
          invalidate();
          renderTables();
        };
        head.appendChild(confirmBtn);
      }
      if (toggleBtn) head.appendChild(toggleBtn);
      head.appendChild(removeBtn);
      card.appendChild(head);

      if (table.collapsed && !table.error && table.rawRows.length) {
        var summary = document.createElement("small");
        summary.className = "collapsedHint";
        summary.textContent = "表头：" + (table.headerRow > 0 ? "第 " + table.headerRow + " 行" : "无表头") +
          " · 已收起映射与原始预览";
        card.appendChild(summary);
      }

      if (!table.error && table.rawRows.length && !table.collapsed) {
        var maxWidth = 0;
        table.rawRows.forEach(function (r) { if (r.length > maxWidth) maxWidth = r.length; });
        var titles = table.headerRow > 0 && table.rawRows[table.headerRow - 1] ?
          table.rawRows[table.headerRow - 1].map(function (s) { return String(s || "").trim(); }) : [];

        var mapRow = document.createElement("div");
        mapRow.className = "mappingRow";

        var hLabel = document.createElement("label");
        hLabel.appendChild(document.createTextNode("表头行"));
        var hSel = document.createElement("select");
        hSel.setAttribute("aria-label", table.fileName + "表头行");
        hSel.add(new Option("无表头", "0"));
        var maxHeaderOption = Math.min(5, table.rawRows.length);
        for (var r = 1; r <= maxHeaderOption; r++) {
          hSel.add(new Option("第 " + r + " 行", String(r)));
        }
        hSel.value = String(table.headerRow);
        hSel.onchange = function () {
          table.headerRow = Number(hSel.value);
          initTableMapping(table, false);
          invalidate();
          renderTables();
        };
        hLabel.appendChild(hSel);
        mapRow.appendChild(hLabel);

        schema.forEach(function (col) {
          var cLabel = document.createElement("label");
          cLabel.appendChild(document.createTextNode(col.name + (col.required ? " *" : "（选填）")));
          var cSel = document.createElement("select");
          cSel.setAttribute("aria-label", table.fileName + " " + col.name + "列");
          cSel.setAttribute("data-col-id", col.id);
          cSel.add(new Option("不映射", "-1"));
          for (var c = 0; c < maxWidth; c++) {
            var labelText = "第 " + (c + 1) + " 列" + (titles[c] ? " · " + titles[c] : "");
            cSel.add(new Option(labelText, String(c)));
          }
          var currentVal = table.mapping && typeof table.mapping[col.id] === "number" ? table.mapping[col.id] : -1;
          cSel.value = String(currentVal);
          if (currentVal < 0 && col.required) cSel.className = "unmapped";
          cSel.onchange = function () {
            table.mapping[col.id] = Number(cSel.value);
            table.confirmed = true;
            invalidate();
            renderTables();
          };
          cLabel.appendChild(cSel);
          mapRow.appendChild(cLabel);
        });
        card.appendChild(mapRow);

        // 预览前 5 行原数据
        var previewWrap = document.createElement("div");
        previewWrap.className = "miniPreview";
        var miniTable = document.createElement("table");
        var miniBody = document.createElement("tbody");
        var limit = Math.min(5, table.rawRows.length);
        for (var pr = 0; pr < limit; pr++) {
          var tr = miniBody.insertRow(-1);
          if (table.headerRow === pr + 1) tr.className = "headerRow";
          var numCell = tr.insertCell(-1);
          numCell.textContent = String((table.startRow || 1) + pr);
          for (var pc = 0; pc < maxWidth; pc++) {
            tr.insertCell(-1).textContent = table.rawRows[pr][pc] || "";
          }
        }
        miniTable.appendChild(miniBody);
        previewWrap.appendChild(miniTable);
        card.appendChild(previewWrap);
      }

      box.appendChild(card);
    });
  }

  function addTable(fileName, sheetName, rawRows, startRow, error) {
    var table = {
      id: "t" + (nextTableId++),
      fileName: fileName || ("表格 " + (tables.length + 1)),
      sheetName: sheetName || "Sheet1",
      startRow: startRow || 1,
      rawRows: rawRows || [],
      headerRow: null,
      mapping: Object.create(null),
      confirmed: false,
      error: error || ""
    };
    initTableMapping(table, true);
    tables.push(table);
    invalidate();
    renderTables();
  }

  function renderMergedPage() {
    var tbody = get("mergedBody");
    tbody.textContent = "";
    if (!lastResult) return;
    var rows = lastResult.rows;
    var start = page * pageSize;
    var end = Math.min(rows.length, start + pageSize);
    rows.slice(start, end).forEach(function (row) {
      var tr = tbody.insertRow(-1);
      if (row.hasMissingRequired) tr.className = "missingRow";
      [row.fileName, row.sheetName, String(row.sourceRow)].concat(row.values).forEach(function (val) {
        tr.insertCell(-1).textContent = val;
      });
    });
    var paged = rows.length > pageSize;
    get("mergedPages").hidden = !paged;
    if (paged) {
      get("prevPage").disabled = page === 0;
      get("nextPage").disabled = end >= rows.length;
      get("pageInfo").textContent = "第 " + (start + 1) + "–" + end + " / " + rows.length + " 行";
      get("copyAllHint").textContent = "复制将输出全部 " + rows.length + " 行";
    }
  }

  function runPreview() {
    invalidate();
    if (!tables.length) {
      setError("请先导入至少一份上报表格。");
      return;
    }
    try {
      var res = root.TableMerge.merge(tables, { columns: schema });
      lastResult = res;
      get("resultSection").hidden = false;
      var warn = get("incompleteBanner");
      warn.hidden = !res.incompleteWarning;
      warn.textContent = res.incompleteWarning;

      var repBody = get("reportBody");
      repBody.textContent = "";
      res.report.forEach(function (item, idx) {
        var tr = repBody.insertRow(-1);
        [
          String(idx + 1), item.fileName, item.sheetName, item.status,
          String(item.includedRows), String(item.skippedEmpty),
          String(item.skippedHeaders), String(item.pendingRows), item.reason
        ].forEach(function (val, ci) {
          var td = tr.insertCell(-1);
          td.textContent = val;
          if (ci === 3 && item.status !== "已纳入") {
            td.style.color = item.status === "读取失败" ? "var(--red)" : "var(--amber)";
          }
        });
      });

      var okCount = res.report.length - res.unprocessedCount;
      get("reportSummary").textContent = "共 " + res.report.length + " 份表：已纳入 " + okCount + " 份，未处理 " + res.unprocessedCount + " 份";
      get("mergedInfo").textContent = "总表共 " + res.rows.length + " 行";
      get("message").textContent = "汇总完成：共 " + res.rows.length + " 行（已纳入 " + okCount + "/" + res.report.length + " 份表）。";

      var head = get("mergedHead");
      head.textContent = "";
      res.headers.forEach(function (h) {
        var th = document.createElement("th");
        th.textContent = h;
        head.appendChild(th);
      });
      page = 0;
      renderMergedPage();

      var empty = !res.rows.length;
      get("copyWithTrace").disabled = empty;
      get("copyDataOnly").disabled = empty;
      get("toClean").disabled = empty;
      get("toReconcile").disabled = empty;
    } catch (e) {
      setError(e.message);
    }
  }

  function copyResult(includeTrace) {
    if (!lastResult || !lastResult.rows.length) return;
    clearCopy();
    var token = copyToken;
    var text = lastResult.toTsv(includeTrace);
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
        if (token === copyToken) {
          status.textContent = "已复制全部 " + lastResult.rows.length + " 行及表头。";
        }
      }, fallback);
    } catch (e) { fallback(); }
  }

  get("addSchemaCol").onclick = function () {
    schema.push({ id: "c" + (nextSchemaId++), name: "字段" + (schema.length + 1), required: false });
    recomputeAllAutoMappings();
    invalidate();
    renderSchema();
    renderTables();
  };

  get("addPasted").onclick = function () {
    var text = get("pasteText").value;
    if (!text.trim()) { setError("请先粘贴表格内容。"); return; }
    try {
      var rows = root.TableInput.parse(text);
      addTable(
        get("pasteFile").value.trim() || ("粘贴表格 " + (tables.length + 1)),
        get("pasteSheet").value.trim() || "Sheet1",
        rows, 1, ""
      );
      get("pasteFile").value = "";
      get("pasteSheet").value = "";
      get("pasteText").value = "";
    } catch (e) { setError(e.message); }
  };

  function importFiles(files) {
    Array.prototype.slice.call(files || []).forEach(function (file) {
      var reader = new root.FileReader();
      var isCsv = /\.csv$/i.test(file.name);
      reader.onload = function () {
        try {
          var rows = root.TableInput.parseDelimited(String(reader.result || ""), isCsv);
          addTable(file.name, "文件正文", rows, 1, "");
        } catch (e) {
          addTable(file.name, "文件正文", [], 1, e.message);
        }
      };
      reader.onerror = function () {
        addTable(file.name, "文件正文", [], 1, "无法读取本地文件");
      };
      reader.readAsText(file, "utf-8");
    });
  }

  get("fileInput").onchange = function () {
    var files = Array.prototype.slice.call(this.files || []);
    this.value = "";
    importFiles(files);
  };

  var importCard = get("importCard");
  if (importCard) {
    var dragDepth = 0;
    function dragTypes(transfer) {
      return transfer && transfer.types ? Array.prototype.slice.call(transfer.types) : [];
    }
    function isEditable(node) {
      return node && /^(INPUT|TEXTAREA|SELECT)$/.test(node.tagName);
    }
    importCard.ondragenter = function (event) {
      if (dragTypes(event.dataTransfer).indexOf("Files") < 0) return;
      event.preventDefault();
      dragDepth++;
      importCard.classList.add("dragging");
    };
    importCard.ondragover = function (event) {
      var types = dragTypes(event.dataTransfer);
      if (types.indexOf("Files") >= 0 || (types.indexOf("text/plain") >= 0 && !isEditable(event.target))) {
        event.preventDefault();
        event.dataTransfer.dropEffect = "copy";
      }
    };
    importCard.ondragleave = function () {
      dragDepth = Math.max(0, dragDepth - 1);
      if (!dragDepth) importCard.classList.remove("dragging");
    };
    importCard.ondrop = function (event) {
      dragDepth = 0;
      importCard.classList.remove("dragging");
      var transfer = event.dataTransfer;
      if (!transfer) return;
      var files = transfer.files && transfer.files.length ? transfer.files : null;
      if (files) {
        event.preventDefault();
        importFiles(files);
        return;
      }
      var text = transfer.getData && transfer.getData("text/plain");
      if (text && !isEditable(event.target)) {
        event.preventDefault();
        get("pasteText").value = text;
        get("pasteText").focus();
        get("message").className = "";
        get("message").textContent = "已填入拖入的文字，请确认来源名称后点击「添加为一张表」。";
      }
    };
  }

  get("pickSelection").onclick = function () {
    try {
      var sel = root.TableInput.readSelectionTable(host);
      var parts = sel.label.split("!");
      addTable("当前选区", parts.length > 1 ? parts[0] : sel.label, sel.rows, sel.start, "");
    } catch (e) { setError(e.message); }
  };

  get("openSheetPicker").onclick = function () {
    try {
      var info = root.TableInput.workbookSheets(host);
      get("bookTitle").textContent = "当前工作簿：" + info.book;
      var wrap = get("sheetChecks");
      wrap.textContent = "";
      info.sheets.forEach(function (name) {
        var label = document.createElement("label");
        var cb = document.createElement("input");
        cb.type = "checkbox";
        cb.value = name;
        cb.checked = true;
        label.appendChild(cb);
        label.appendChild(document.createTextNode(name));
        wrap.appendChild(label);
      });
      get("sheetPicker").hidden = false;
    } catch (e) { setError(e.message); }
  };

  get("closeSheetPicker").onclick = function () { get("sheetPicker").hidden = true; };

  get("importSheets").onclick = function () {
    var checks = get("sheetChecks").querySelectorAll("input[type=checkbox]:checked");
    if (!checks.length) { setError("请至少勾选一个工作表。"); return; }
    Array.prototype.forEach.call(checks, function (cb) {
      var name = cb.value;
      try {
        var data = root.TableInput.readSheet(host, name, 10000);
        addTable(data.book, data.sheet, data.rows, data.startRow, "");
      } catch (e) {
        addTable("当前工作簿", name, [], 1, e.message);
      }
    });
    get("sheetPicker").hidden = true;
  };

  get("preview").onclick = runPreview;
  get("copyWithTrace").onclick = function () { copyResult(true); };
  get("copyDataOnly").onclick = function () { copyResult(false); };
  get("prevPage").onclick = function () { if (page > 0) { page--; renderMergedPage(); } };
  get("nextPage").onclick = function () {
    if (lastResult && (page + 1) * pageSize < lastResult.rows.length) { page++; renderMergedPage(); }
  };

  get("toClean").onclick = function () {
    if (!lastResult || !lastResult.rows.length) return;
    root.TableBridge.sendHandoff("clean.html", {
      tsv: lastResult.toTsv(true, true),
      hasHeader: true,
      unprocessedTables: lastResult.unprocessedCount,
      fromMerge: true
    }, host, function (msg) { get("copyStatus").textContent = msg; });
  };

  get("toReconcile").onclick = function () {
    if (!lastResult || !lastResult.rows.length) return;
    root.TableBridge.sendHandoff("reconcile.html", {
      actualTsv: lastResult.toTsv(true, true),
      actualHeader: true,
      unprocessedTables: lastResult.unprocessedCount
    }, host, function (msg) { get("copyStatus").textContent = msg; });
  };

  function loadJointDemo() {
    schema = root.TableMerge.defaultSchema().columns;
    tables = [];
    renderSchema();
    addTable("甲单位上报.xlsx", "报名表", [
      ["姓名", "单位", "职务"],
      ["张　桐", "青川教局", "科员"]
    ], 1, "");
    addTable("乙单位上报.xlsx", "Sheet1", [
      ["职务", "单位", "姓名"],
      ["主任", "甲局", "林禾"],
      ["主任", "甲局", "林禾"]
    ], 1, "");
    addTable("丙单位上报.xlsx", "参会人员", [
      ["人员", "部门", "岗位"],
      ["方宁", "乙局", "主任"],
      ["陈星", "丁局", "科员"]
    ], 1, "");
    runPreview();
  }

  get("demo").onclick = function () {
    if (tables.length && !root.confirm("用虚构三表联合示例替换当前已导入的表格？")) return;
    loadJointDemo();
  };

  get("clear").onclick = function () {
    tables = [];
    schema = root.TableMerge.defaultSchema().columns;
    get("pasteFile").value = "";
    get("pasteSheet").value = "";
    get("pasteText").value = "";
    get("sheetPicker").hidden = true;
    invalidate();
    renderSchema();
    renderTables();
  };

  if (root.TableBridge) {
    root.TableBridge.receiveHandoff("merge", function (payload) {
      if (payload && payload.demo === "joint") {
        loadJointDemo();
      } else if (payload && payload.clear) {
        get("clear").onclick();
      }
    });
  }

  document.onkeydown = function (event) {
    if (event.key === "Escape" && !get("sheetPicker").hidden) {
      get("sheetPicker").hidden = true;
      get("openSheetPicker").focus();
      return;
    }
    if ((event.ctrlKey || event.metaKey) && event.key === "Enter") {
      event.preventDefault();
      runPreview();
    }
  };

  renderSchema();
  renderTables();
})(window);
