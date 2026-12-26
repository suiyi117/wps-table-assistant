(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var host = root.wps;

  var state = {
    inputMode: "table",
    tableA: null,
    tableB: null,
    keys: [{ refA: null, refB: null, colAIdx: -1, colBIdx: -1 }],
    comps: [],
    customOutA: null,
    customOutB: null,
    previewTab: "A", // "A" | "B" | "summary"
    formulaColIdx: 0,
    built: null,
    revision: 0
  };

  var winAPicker = RangePicker.bindWindowPicker(
    get("winA"), get("refreshWinA"), host,
    function (src) { setStatus(src ? "表 A 已固定到「" + src.title + "」。" : "表 A 跟随当前窗口。", true); },
    function (err) { setStatus(err, false, true); }
  );
  var winBPicker = RangePicker.bindWindowPicker(
    get("winB"), get("refreshWinB"), host,
    function (src) { setStatus(src ? "表 B 已固定到「" + src.title + "」。" : "表 B 跟随当前窗口。", true); },
    function (err) { setStatus(err, false, true); }
  );

  if (!host) {
    get("writeBothBtn").hidden = true;
    get("copyCurrentBtn").className = "primary";
  } else if (root.TableWriter && typeof root.TableWriter.onUndoChange === "function") {
    root.TableWriter.onUndoChange(function (has) {
      get("undoBtn").hidden = !has;
    });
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

  function setInputMode(mode) {
    state.inputMode = mode;
    get("modeTable").setAttribute("aria-pressed", String(mode === "table"));
    get("modeCol").setAttribute("aria-pressed", String(mode === "column"));
    get("tablePickArea").hidden = mode !== "table";
    state.customOutA = state.customOutB = null;
    renderConfig();
    recompute();
  }

  function autoMapTables() {
    if (!state.tableA || !state.tableB) return;
    var aCols = state.tableA.columns, bCols = state.tableB.columns;
    var pairs = [];
    aCols.forEach(function (ac) {
      if (!ac.rawHeader) return;
      for (var i = 0; i < bCols.length; i++) {
        if (bCols[i].rawHeader && bCols[i].rawHeader === ac.rawHeader) {
          pairs.push({ colAIdx: ac.index, colBIdx: bCols[i].index, name: ac.rawHeader });
          break;
        }
      }
    });
    if (pairs.length >= 2) {
      var keyCount = pairs.length >= 3 ? 2 : 1;
      state.keys = pairs.slice(0, keyCount).map(function (p) {
        return { refA: null, refB: null, colAIdx: p.colAIdx, colBIdx: p.colBIdx };
      });
      state.comps = pairs.slice(keyCount).map(function (p) {
        return { refA: null, refB: null, colAIdx: p.colAIdx, colBIdx: p.colBIdx };
      });
    } else if (pairs.length === 1) {
      state.keys = [{ refA: null, refB: null, colAIdx: pairs[0].colAIdx, colBIdx: pairs[0].colBIdx }];
      state.comps = [];
    } else {
      state.keys = [{
        refA: null, refB: null,
        colAIdx: aCols.length ? 0 : -1,
        colBIdx: bCols.length ? 0 : -1
      }];
      state.comps = [];
    }
  }

  function populateSelect(select, columns, selectedIdx) {
    select.options.length = 0;
    select.add(new Option("请选择列…", "-1"));
    (columns || []).forEach(function (col) {
      select.add(new Option(col.label, String(col.index)));
    });
    select.value = selectedIdx >= 0 && columns && selectedIdx < columns.length ? String(selectedIdx) : "-1";
  }

  function renderPairList(container, list, prefix, allowEmpty) {
    container.textContent = "";
    list.forEach(function (pair, idx) {
      var row = document.createElement("div");
      row.className = "pairRow";

      var top = document.createElement("div");
      top.className = "pairTop";
      var badge = document.createElement("span");
      badge.className = "pairIdx";
      badge.textContent = prefix + " " + (idx + 1);
      top.appendChild(badge);
      if (allowEmpty || list.length > 1) {
        var del = document.createElement("button");
        del.type = "button";
        del.className = "link danger right";
        del.textContent = "移除";
        del.onclick = function () {
          list.splice(idx, 1);
          renderConfig();
          recompute();
        };
        top.appendChild(del);
      }
      row.appendChild(top);

      var cols = document.createElement("div");
      cols.className = "pairCols";

      function buildSide(side, labelText, tableRef, refKey, idxKey, winPicker, headerCheckbox) {
        var slot = document.createElement("div");
        slot.className = "colSlot";
        var sm = document.createElement("small");
        sm.textContent = labelText;
        slot.appendChild(sm);
        if (state.inputMode === "table") {
          var sel = document.createElement("select");
          populateSelect(sel, tableRef && tableRef.columns, pair[idxKey]);
          sel.onchange = function () {
            pair[idxKey] = Number(sel.value);
            recompute();
          };
          slot.appendChild(sel);
        } else {
          var pick = document.createElement("div");
          pick.className = "pickInline";
          var cur = pair[refKey];
          if (host) {
            var chip = document.createElement("span");
            chip.className = "chip" + (cur ? " filled" : "");
            chip.textContent = cur ? (cur.header + " · " + cur.label) : "未拾取";
            chip.title = chip.textContent;
            pick.appendChild(chip);
            var btn = document.createElement("button");
            btn.type = "button";
            btn.className = "soft";
            btn.textContent = "拾取";
            btn.onclick = function () {
              try {
                pair[refKey] = RangePicker.pickColumnRef(host, winPicker.getPin(), get(headerCheckbox).checked);
                if (side === "A") state.customOutA = null;
                else state.customOutB = null;
                var note = pair[refKey].trimmedWholeColumn ? "（整列已收敛至有效末行）" : "";
                setStatus("已拾取" + labelText + "：" + pair[refKey].label + note, true);
                renderConfig();
                recompute();
              } catch (e) { setStatus(e.message, false, true); }
            };
            pick.appendChild(btn);
          } else {
            var mInp = document.createElement("input");
            mInp.type = "text";
            mInp.style.width = "100%";
            mInp.placeholder = side === "A" ? "例如 表A!A2:A100" : "例如 表B!A2:A100";
            mInp.value = cur ? cur.label : "";
            mInp.onchange = function () {
              pair[refKey] = null;
              try {
                pair[refKey] = parseManualCol(mInp.value, prefix + (idx + 1));
                setStatus("");
                recompute();
              } catch (e) {
                recompute();
                setStatus(e.message, false, true);
              }
            };
            pick.appendChild(mInp);
          }
          slot.appendChild(pick);
        }
        return slot;
      }

      cols.appendChild(buildSide("A", "表 A 列", state.tableA, "refA", "colAIdx", winAPicker, "aHeader"));
      var arrow = document.createElement("span");
      arrow.className = "pairArrow";
      arrow.textContent = "↔";
      cols.appendChild(arrow);
      cols.appendChild(buildSide("B", "表 B 列", state.tableB, "refB", "colBIdx", winBPicker, "bHeader"));
      row.appendChild(cols);
      container.appendChild(row);
    });
  }

  function renderConfig() {
    var a = state.tableA, b = state.tableB;
    get("tableABox").classList.toggle("ready", !!a);
    get("tableAAddr").textContent = a ? a.label : "尚未拾取";
    get("tableAMeta").textContent = a ? (a.rowCount + " 行数据 · " + a.colCount + " 列") : "在 WPS 框选表 A 后点「拾取整表」";
    get("tableBBox").classList.toggle("ready", !!b);
    get("tableBAddr").textContent = b ? b.label : "尚未拾取";
    get("tableBMeta").textContent = b ? (b.rowCount + " 行数据 · " + b.colCount + " 列") : "在 WPS 框选表 B 后点「拾取整表」";
    get("pickTableA").hidden = !host;
    get("pickTableB").hidden = !host;

    renderPairList(get("keyList"), state.keys, "身份", false);
    renderPairList(get("compList"), state.comps, "比较", true);
    get("compEmpty").hidden = state.comps.length > 0;
  }

  function buildConfig() {
    var tableAInfo, tableBInfo, keyPairs = [], compPairs = [], samplesA = [], samplesB = [];
    if (state.inputMode === "table") {
      if (!state.tableA || !state.tableB) return null;
      var a = state.tableA, b = state.tableB;
      if (!state.keys.every(function (k) { return k.colAIdx >= 0 && k.colBIdx >= 0; })) return null;
      if (!state.comps.every(function (c) { return c.colAIdx >= 0 && c.colBIdx >= 0; })) return null;
      tableAInfo = { book: a.book, sheet: a.sheet, startRow: a.startRow, endRow: a.endRow, afterCol: a.endCol, hasHeader: a.hasHeader };
      tableBInfo = { book: b.book, sheet: b.sheet, startRow: b.startRow, endRow: b.endRow, afterCol: b.endCol, hasHeader: b.hasHeader };
      keyPairs = state.keys.map(function (k) {
        return {
          colA: a.columns[k.colAIdx].col, headerA: a.columns[k.colAIdx].header,
          colB: b.columns[k.colBIdx].col, headerB: b.columns[k.colBIdx].header
        };
      });
      compPairs = state.comps.map(function (c) {
        return {
          colA: a.columns[c.colAIdx].col, headerA: a.columns[c.colAIdx].header,
          colB: b.columns[c.colBIdx].col, headerB: b.columns[c.colBIdx].header
        };
      });
      samplesA = a.samples.slice(0, 6).map(function (row) {
        return {
          keys: state.keys.map(function (k) { return row[k.colAIdx]; }),
          comps: state.comps.map(function (c) { return row[c.colAIdx]; })
        };
      });
      samplesB = b.samples.slice(0, 6).map(function (row) {
        return {
          keys: state.keys.map(function (k) { return row[k.colBIdx]; }),
          comps: state.comps.map(function (c) { return row[c.colBIdx]; })
        };
      });
    } else {
      if (!state.keys.every(function (k) { return k.refA && k.refB; })) return null;
      if (!state.comps.every(function (c) { return c.refA && c.refB; })) return null;
      var a0 = state.keys[0].refA, b0 = state.keys[0].refB;
      var maxA = a0.col, maxB = b0.col;
      state.keys.concat(state.comps).forEach(function (pair, idx) {
        if (pair.refA.book !== a0.book || pair.refA.sheet !== a0.sheet ||
            pair.refA.startRow !== a0.startRow || pair.refA.endRow !== a0.endRow) {
          throw new Error("表 A 第 " + (idx + 1) + " 列与首列的工作表或起止行不一致，请重新拾取。");
        }
        if (pair.refB.book !== b0.book || pair.refB.sheet !== b0.sheet ||
            pair.refB.startRow !== b0.startRow || pair.refB.endRow !== b0.endRow) {
          throw new Error("表 B 第 " + (idx + 1) + " 列与首列的工作表或起止行不一致，请重新拾取。");
        }
        if (pair.refA.col > maxA) maxA = pair.refA.col;
        if (pair.refB.col > maxB) maxB = pair.refB.col;
      });
      tableAInfo = { book: a0.book, sheet: a0.sheet, startRow: a0.startRow, endRow: a0.endRow, afterCol: maxA, hasHeader: a0.hasHeader };
      tableBInfo = { book: b0.book, sheet: b0.sheet, startRow: b0.startRow, endRow: b0.endRow, afterCol: maxB, hasHeader: b0.hasHeader };
      keyPairs = state.keys.map(function (k) {
        return { colA: k.refA.col, headerA: k.refA.header, colB: k.refB.col, headerB: k.refB.header };
      });
      compPairs = state.comps.map(function (c) {
        return { colA: c.refA.col, headerA: c.refA.header, colB: c.refB.col, headerB: c.refB.header };
      });
      for (var i = 0; i < Math.min(6, a0.samples.length); i++) {
        samplesA.push({
          keys: state.keys.map(function (k) { return k.refA.samples[i]; }),
          comps: state.comps.map(function (c) { return c.refA.samples[i]; })
        });
      }
      for (var j = 0; j < Math.min(6, b0.samples.length); j++) {
        samplesB.push({
          keys: state.keys.map(function (k) { return k.refB.samples[j]; }),
          comps: state.comps.map(function (c) { return c.refB.samples[j]; })
        });
      }
    }

    var includeHeader = get("writeHeader").checked;
    var aColCount = 1 + (compPairs.length ? 1 : 0) + (get("includeBValues").checked && compPairs.length ? compPairs.length : 0);
    var outA = resolveTarget(tableAInfo, state.customOutA, aColCount, includeHeader, []);
    var sameSheetAB = (tableAInfo.book || "") === (tableBInfo.book || "") &&
      (tableAInfo.sheet || "") === (tableBInfo.sheet || "");
    var reservedForB = sameSheetAB && outA.ok ?
      [{ startCol: outA.startCol, endCol: outA.startCol + aColCount - 1 }] : [];
    var outB = resolveTarget(tableBInfo, state.customOutB, 1, includeHeader, reservedForB);

    tableAInfo.outStartCol = outA.startCol;
    tableBInfo.outStartCol = outB.startCol;

    return {
      config: {
        tableA: tableAInfo,
        tableB: tableBInfo,
        keyPairs: keyPairs,
        compPairs: compPairs,
        rangeMode: get("rangeMode").value,
        extendRows: 500,
        includeBValues: get("includeBValues").checked,
        includeSummary: get("includeSummary").checked,
        labels: {
          onlyA: get("lblOnlyA").value.trim() || "仅A表",
          onlyB: get("lblOnlyB").value.trim() || "仅B表",
          equal: get("lblEqual").value.trim() || "一致",
          diff: get("lblDiff").value.trim() || "有差异",
          matched: get("lblMatched").value.trim() || "已匹配",
          missing: get("lblMissing").value.trim() || "缺项"
        }
      },
      outA: outA,
      outB: outB,
      samplesA: samplesA,
      samplesB: samplesB
    };
  }

  function parseManualCol(text, fallbackHeader) {
    var trimmed = String(text || "").trim();
    if (!trimmed) return null;
    var parsed = TableFormula.parseRangeAddress(trimmed);
    if (parsed.startCol !== parsed.endCol) throw new Error("请填写单列地址，例如 表A!A2:A100。");
    if (parsed.wholeColumn) throw new Error("请填写具体起止行号，例如 表A!A2:A100。");
    var letter = TableFormula.colName(parsed.startCol);
    return {
      book: parsed.book, sheet: parsed.sheet, col: parsed.startCol,
      rawStartRow: parsed.startRow, startRow: parsed.startRow, endRow: parsed.endRow,
      rowCount: parsed.endRow - parsed.startRow + 1,
      header: fallbackHeader || (letter + "列"), hasHeader: false,
      address: letter + parsed.startRow + ":" + letter + parsed.endRow,
      label: trimmed, samples: []
    };
  }

  function resolveTarget(info, custom, colCount, wantHeader, reservedCols) {
    var includeHeader = wantHeader && info.startRow > 1;
    var startRow = includeHeader ? info.startRow - 1 : info.startRow;
    var endRow = info.endRow;
    if (custom) {
      if ((info.sheet && custom.sheet && custom.sheet !== info.sheet) ||
          (info.book && custom.book && custom.book !== info.book)) {
        return {
          book: info.book, sheet: info.sheet, startCol: info.afterCol + 1, startRow: startRow,
          includeHeader: includeHeader, ok: false,
          error: "公式需写在原工作表「" + info.sheet + "」的空白列中，请切回该表改选起点。",
          label: "跨表无效，请改选"
        };
      }
      return {
        book: info.book || custom.book,
        sheet: info.sheet || custom.sheet,
        startCol: custom.col,
        startRow: startRow,
        includeHeader: includeHeader,
        ok: true,
        label: (info.sheet ? info.sheet + "!" : "") +
          TableFormula.colName(custom.col) + startRow + ":" +
          TableFormula.colName(custom.col + colCount - 1) + endRow + "（已对齐行号）"
      };
    }
    if (host && root.TableWriter) {
      try {
        var blank = TableWriter.findBlankColumn(host, {
          book: info.book, sheet: info.sheet,
          startRow: startRow, endRow: endRow,
          afterCol: info.afterCol, colCount: colCount,
          reservedCols: reservedCols || []
        });
        return {
          book: blank.book, sheet: blank.sheet,
          startCol: blank.startCol, startRow: startRow,
          includeHeader: includeHeader, ok: true,
          label: blank.label + "（空白列）"
        };
      } catch (e) {
        return {
          book: info.book, sheet: info.sheet,
          startCol: info.afterCol + 1, startRow: startRow,
          includeHeader: includeHeader, ok: false, error: e.message,
          label: "未找到空白列，请改选起点"
        };
      }
    }
    var col = info.afterCol + 1;
    while (reservedCols && reservedCols.some(function (r) { return col <= r.endCol && col + colCount - 1 >= r.startCol; })) {
      col++;
    }
    return {
      book: info.book, sheet: info.sheet,
      startCol: col, startRow: startRow,
      includeHeader: includeHeader, ok: true,
      label: (info.sheet ? info.sheet + "!" : "") +
        TableFormula.colName(col) + startRow + ":" +
        TableFormula.colName(col + colCount - 1) + endRow
    };
  }

  function tagClass(kind) {
    if (kind === "ok") return "tag ok";
    if (kind === "diff") return "tag diff";
    if (kind === "dup") return "tag dup";
    return "tag miss";
  }

  function renderPreview() {
    if (!state.built) return;
    var built = state.built.result;
    var cfg = state.built.cfg;
    var evalRes = state.built.evalRes;

    get("tabPrevSum").hidden = !built.summary;
    if (state.previewTab === "summary" && !built.summary) state.previewTab = "A";
    get("tabPrevA").setAttribute("aria-pressed", String(state.previewTab === "A"));
    get("tabPrevB").setAttribute("aria-pressed", String(state.previewTab === "B"));
    get("tabPrevSum").setAttribute("aria-pressed", String(state.previewTab === "summary"));

    var head = get("previewHead"), body = get("previewBody");
    head.textContent = "";
    body.textContent = "";

    if (state.previewTab === "summary" && built.summary) {
      get("formulaArea").hidden = true;
      var sumRows = built.summary.matrix;
      sumRows[0].forEach(function (h) {
        var th = document.createElement("th");
        th.textContent = h;
        head.appendChild(th);
      });
      sumRows.slice(1).forEach(function (row) {
        var tr = body.insertRow();
        row.forEach(function (cell) { tr.insertCell().textContent = cell; });
      });
      get("copyCurrentBtn").textContent = "复制汇总块公式";
      return;
    }

    get("formulaArea").hidden = false;
    var side = state.previewTab === "A" ? built.tableA : built.tableB;
    get("copyCurrentBtn").textContent = state.previewTab === "A" ? "复制表 A 公式" : "复制表 B 公式";

    var tabs = get("formulaTabs");
    tabs.textContent = "";
    if (state.formulaColIdx >= side.headers.length) state.formulaColIdx = 0;
    side.headers.forEach(function (h, idx) {
      var btn = document.createElement("button");
      btn.type = "button";
      btn.textContent = h;
      btn.setAttribute("aria-pressed", String(idx === state.formulaColIdx));
      btn.onclick = function () {
        state.formulaColIdx = idx;
        renderPreview();
      };
      tabs.appendChild(btn);
    });
    get("formulaCode").textContent = side.sampleFormulas[state.formulaColIdx] || "";

    var cols = ["行"].concat(cfg.keyPairs.map(function (p) {
      return state.previewTab === "A" ? p.headerA : p.headerB;
    }), ["核对状态"]);
    if (state.previewTab === "A" && cfg.compPairs.length) cols.push("差异说明");
    cols.forEach(function (c) {
      var th = document.createElement("th");
      th.textContent = c;
      head.appendChild(th);
    });

    var previewRows = state.previewTab === "A" ? evalRes.previewA : evalRes.previewB;
    if (!previewRows.length) {
      var tr0 = body.insertRow();
      var td0 = tr0.insertCell();
      td0.colSpan = cols.length;
      td0.textContent = "公式已生成，可直接写入或复制。";
      return;
    }
    previewRows.forEach(function (item) {
      var tr = body.insertRow();
      tr.insertCell().textContent = String(item.rowNum);
      item.keys.forEach(function (k) { tr.insertCell().textContent = k || "（空）"; });
      var tdSt = tr.insertCell();
      var sp = document.createElement("span");
      sp.className = tagClass(item.kind);
      sp.textContent = item.status;
      tdSt.appendChild(sp);
      if (state.previewTab === "A" && cfg.compPairs.length) {
        tr.insertCell().textContent = item.diff || "—";
      }
    });
  }

  function recompute() {
    clearManual();
    var errCard = get("errorCard"), warnCard = get("warnCard"), prevCard = get("previewCard");
    errCard.hidden = true;
    errCard.textContent = "";
    warnCard.hidden = true;
    warnCard.textContent = "";
    state.built = null;
    get("writeBothBtn").disabled = true;
    get("copyCurrentBtn").disabled = true;

    var bundle;
    try {
      bundle = buildConfig();
    } catch (e) {
      prevCard.hidden = true;
      errCard.hidden = false;
      errCard.textContent = e.message;
      return;
    }
    if (!bundle) {
      prevCard.hidden = true;
      return;
    }

    var built;
    try {
      var previewCfg = { previewOnly: true };
      Object.keys(bundle.config).forEach(function (k) { previewCfg[k] = bundle.config[k]; });
      built = TableFormula.buildReconcileFormulas(previewCfg);
    } catch (e) {
      prevCard.hidden = true;
      errCard.hidden = false;
      errCard.textContent = e.message;
      return;
    }

    var evalRes = TableFormula.evaluateReconcilePreview(bundle.config, bundle.samplesA, bundle.samplesB);
    state.built = { cfg: bundle.config, result: built, outA: bundle.outA, outB: bundle.outB, evalRes: evalRes };

    var allWarnings = built.warnings.slice();
    var rowsA = bundle.config.tableA.endRow - bundle.config.tableA.startRow + 1;
    var rowsB = bundle.config.tableB.endRow - bundle.config.tableB.startRow + 1;
    if ((bundle.samplesA.length && rowsA > bundle.samplesA.length) ||
        (bundle.samplesB.length && rowsB > bundle.samplesB.length)) {
      allWarnings.push("本地预览仅抽样两表前几行估算（表 A 共 " + rowsA + " 行，表 B 共 " + rowsB + " 行）；写入工作表后原生公式将对全部行实时核对。");
    }
    if (allWarnings.length) {
      warnCard.hidden = false;
      allWarnings.forEach(function (w) {
        var p = document.createElement("p");
        p.textContent = w;
        warnCard.appendChild(p);
      });
    }

    prevCard.hidden = false;
    get("targetStack").hidden = !host;
    if (host) {
      get("outAddrA").textContent = bundle.outA.label;
      get("outAddrB").textContent = bundle.outB.label;
      if (get("writeABtn")) get("writeABtn").disabled = !bundle.outA.ok;
      if (get("writeBBtn")) get("writeBBtn").disabled = !bundle.outB.ok;
      if (!bundle.outA.ok || !bundle.outB.ok) {
        errCard.hidden = false;
        errCard.textContent = bundle.outA.error || bundle.outB.error || "请改选空白列起点。";
      }
    }
    get("writeBothBtn").disabled = !host || !bundle.outA.ok || !bundle.outB.ok;
    get("copyCurrentBtn").disabled = false;
    renderPreview();
  }

  get("modeTable").onclick = function () { setInputMode("table"); };
  get("modeCol").onclick = function () { setInputMode("column"); };

  get("pickTableA").onclick = function () {
    try {
      state.tableA = RangePicker.pickTableRef(host, winAPicker.getPin(), get("aHeader").checked);
      state.customOutA = null;
      autoMapTables();
      var note = state.tableA.trimmedWholeColumn ? "（整列已收敛至有效末行）" : "";
      setStatus("已拾取表 A：" + state.tableA.label + note, true);
      renderConfig();
      recompute();
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("pickTableB").onclick = function () {
    try {
      state.tableB = RangePicker.pickTableRef(host, winBPicker.getPin(), get("bHeader").checked);
      state.customOutB = null;
      autoMapTables();
      var note = state.tableB.trimmedWholeColumn ? "（整列已收敛至有效末行）" : "";
      setStatus("已拾取表 B：" + state.tableB.label + note, true);
      renderConfig();
      recompute();
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("addKey").onclick = function () {
    state.keys.push({ refA: null, refB: null, colAIdx: -1, colBIdx: -1 });
    renderConfig();
    recompute();
  };

  get("addComp").onclick = function () {
    state.comps.push({ refA: null, refB: null, colAIdx: -1, colBIdx: -1 });
    renderConfig();
    recompute();
  };

  ["rangeMode", "includeBValues", "includeSummary", "writeHeader"].forEach(function (id) {
    get(id).onchange = function () {
      state.customOutA = state.customOutB = null;
      recompute();
    };
  });
  get("aHeader").onchange = function () {
    var checked = this.checked;
    state.customOutA = null;
    if (state.tableA && state.tableA.rawSamples) {
      state.tableA = RangePicker.applyTableHeader(state.tableA, checked);
    }
    state.keys.concat(state.comps).forEach(function (p) {
      if (p.refA && p.refA.rawSamples) p.refA = RangePicker.applyColumnHeader(p.refA, checked);
    });
    renderConfig();
    recompute();
  };
  get("bHeader").onchange = function () {
    var checked = this.checked;
    state.customOutB = null;
    if (state.tableB && state.tableB.rawSamples) {
      state.tableB = RangePicker.applyTableHeader(state.tableB, checked);
    }
    state.keys.concat(state.comps).forEach(function (p) {
      if (p.refB && p.refB.rawSamples) p.refB = RangePicker.applyColumnHeader(p.refB, checked);
    });
    renderConfig();
    recompute();
  };
  ["lblOnlyA", "lblOnlyB", "lblEqual", "lblDiff", "lblMatched", "lblMissing"].forEach(function (id) {
    get(id).oninput = recompute;
  });

  get("tabPrevA").onclick = function () { state.previewTab = "A"; state.formulaColIdx = 0; renderPreview(); };
  get("tabPrevB").onclick = function () { state.previewTab = "B"; state.formulaColIdx = 0; renderPreview(); };
  get("tabPrevSum").onclick = function () { state.previewTab = "summary"; renderPreview(); };

  get("pickOutA").onclick = function () {
    try {
      state.customOutA = RangePicker.pickCellStart(host, winAPicker.getPin());
      setStatus("表 A 写入起点已改选为 " + state.customOutA.label, true);
      recompute();
    } catch (e) { setStatus(e.message, false, true); }
  };
  get("pickOutB").onclick = function () {
    try {
      state.customOutB = RangePicker.pickCellStart(host, winBPicker.getPin());
      setStatus("表 B 写入起点已改选为 " + state.customOutB.label, true);
      recompute();
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("copyFirst").onclick = function () {
    if (!state.built) return;
    var rev = ++state.revision;
    var side = state.previewTab === "A" ? state.built.result.tableA : state.built.result.tableB;
    RangePicker.copyWithFallback(side.sampleFormulas[state.formulaColIdx] || "", get("manual"), function (msg, ok) {
      setStatus(msg, ok, !ok);
    }, function () { return rev === state.revision; });
  };

  get("copyCurrentBtn").onclick = function () {
    if (!state.built) return;
    var rev = ++state.revision;
    var full = TableFormula.buildReconcileFormulas(state.built.cfg);
    var lines = [];
    if (state.previewTab === "summary" && full.summary) {
      full.summary.matrix.forEach(function (r) { lines.push(r.join("\t")); });
    } else {
      var side = state.previewTab === "A" ? full.tableA : full.tableB;
      if (get("writeHeader").checked) lines.push(side.headers.join("\t"));
      side.matrix.forEach(function (r) { lines.push(r.join("\t")); });
    }
    RangePicker.copyWithFallback(lines.join("\n"), get("manual"), function (msg, ok) {
      setStatus(msg, ok, !ok);
    }, function () { return rev === state.revision; });
  };

  function writeOneSide(sideKey) {
    if (!host || !state.built) return;
    var out = sideKey === "A" ? state.built.outA : state.built.outB;
    if (!out || !out.ok) return;
    try {
      var full = TableFormula.buildReconcileFormulas(state.built.cfg);
      var side = sideKey === "A" ? full.tableA : full.tableB;
      var safeHeaders = side.headers.map(TableFormula.escapeFormulaHeader);
      var rows = out.includeHeader ? [safeHeaders].concat(side.matrix) : side.matrix;
      var written = TableWriter.writeMatrix(host, {
        book: out.book, sheet: out.sheet, startRow: out.startRow, startCol: out.startCol
      }, rows, {
        asFormula: true,
        label: sideKey === "A" ? "双向核对 · 表A公式" : "双向核对 · 表B公式"
      });
      get("undoBtn").hidden = false;
      if (sideKey === "A") state.customOutA = null;
      else state.customOutB = null;
      recompute();
      setStatus("已将表 " + sideKey + " 公式写入 " + written.label + "（可点「撤回写入」还原）。", true);
    } catch (e) {
      setStatus(e.message, false, true);
    }
  }

  if (get("writeABtn")) get("writeABtn").onclick = function () { writeOneSide("A"); };
  if (get("writeBBtn")) get("writeBBtn").onclick = function () { writeOneSide("B"); };

  get("writeBothBtn").onclick = function () {
    if (!host || !state.built) return;
    var outA = state.built.outA, outB = state.built.outB;
    try {
      var full = TableFormula.buildReconcileFormulas(state.built.cfg);
      var headersA = full.tableA.headers.map(TableFormula.escapeFormulaHeader);
      var headersB = full.tableB.headers.map(TableFormula.escapeFormulaHeader);
      var rowsA = outA.includeHeader ? [headersA].concat(full.tableA.matrix) : full.tableA.matrix;
      var rowsB = outB.includeHeader ? [headersB].concat(full.tableB.matrix) : full.tableB.matrix;
      var batch = [
        {
          target: { book: outA.book, sheet: outA.sheet, startRow: outA.startRow, startCol: outA.startCol },
          matrix: rowsA,
          options: { asFormula: true, label: "双向核对 · 表A公式" }
        },
        {
          target: { book: outB.book, sheet: outB.sheet, startRow: outB.startRow, startCol: outB.startCol },
          matrix: rowsB,
          options: { asFormula: true, label: "双向核对 · 表B公式" }
        }
      ];
      if (full.summary) {
        var reserved = [{ startCol: outA.startCol, endCol: outA.startCol + full.tableA.headers.length - 1 }];
        if ((outA.book || "") === (outB.book || "") && (outA.sheet || "") === (outB.sheet || "")) {
          reserved.push({ startCol: outB.startCol, endCol: outB.startCol });
        }
        var blankSum = TableWriter.findBlankColumn(host, {
          book: outA.book, sheet: outA.sheet,
          startRow: full.summary.startRow,
          endRow: full.summary.startRow + full.summary.matrix.length - 1,
          afterCol: outA.startCol + full.tableA.headers.length,
          colCount: 3,
          reservedCols: reserved
        });
        batch.push({
          target: { book: blankSum.book, sheet: blankSum.sheet, startRow: full.summary.startRow, startCol: blankSum.startCol },
          matrix: full.summary.matrix,
          options: { asFormula: true, label: "双向核对 · 统计汇总块" }
        });
      }
      var res = TableWriter.writeBatch(host, batch, "双向核对双表公式");
      var sumNote = res.results[2] ? "，汇总块写入 " + res.results[2].label : "";
      get("undoBtn").hidden = false;
      state.customOutA = state.customOutB = null;
      recompute();
      setStatus("已写入表 A（" + res.results[0].label + "）与表 B（" + res.results[1].label + "）" + sumNote + "（点「撤回写入」可一次全部还原）。", true);
    } catch (e) {
      setStatus(e.message, false, true);
    }
  };

  get("undoBtn").onclick = function () {
    if (!host || !root.TableWriter) return;
    TableWriter.undoLast(host, function (ok, msg) {
      setStatus(msg, ok, !ok);
      get("undoBtn").hidden = !TableWriter.hasLocalUndo();
      recompute();
    });
  };

  get("demo").onclick = function () {
    state.inputMode = "table";
    get("modeTable").setAttribute("aria-pressed", "true");
    get("modeCol").setAttribute("aria-pressed", "false");
    get("tablePickArea").hidden = false;
    state.customOutA = state.customOutB = null;
    get("aHeader").checked = true;
    get("bHeader").checked = true;
    state.tableA = RangePicker.applyTableHeader({
      book: "", sheet: "应报名单", startCol: 1, endCol: 3, rawStartRow: 1, rawRowCount: 5, endRow: 5,
      colCount: 3, address: "A1:C5",
      rawSamples: [
        ["姓名", "单位", "职务"],
        ["张桐", "青川市教育局", "科员"],
        ["林禾", "甲局", "主任"],
        ["方宁", "乙局", "科员"],
        ["周岚", "丙局", "科员"]
      ]
    }, true);
    state.tableB = RangePicker.applyTableHeader({
      book: "", sheet: "实报名单", startCol: 1, endCol: 3, rawStartRow: 1, rawRowCount: 6, endRow: 6,
      colCount: 3, address: "A1:C6",
      rawSamples: [
        ["姓名", "单位", "职务"],
        ["张桐", "青川市教育局", "科员"],
        ["林禾", "甲局", "主任"],
        ["林禾", "甲局", "主任"],
        ["方宁", "乙局", "主任"],
        ["陈星", "丁局", "科员"]
      ]
    }, true);
    get("includeSummary").checked = true;
    autoMapTables();
    renderConfig();
    recompute();
    setStatus("已载入虚构示例（可切换表 A / 表 B / 汇总块查看动态公式与预览结果）。", true);
  };

  get("clear").onclick = function () {
    winAPicker.reset();
    winBPicker.reset();
    state.tableA = state.tableB = null;
    state.keys = [{ refA: null, refB: null, colAIdx: -1, colBIdx: -1 }];
    state.comps = [];
    state.customOutA = state.customOutB = null;
    state.previewTab = "A";
    state.formulaColIdx = 0;
    get("includeBValues").checked = false;
    get("includeSummary").checked = false;
    get("rangeMode").value = "locked";
    get("lblOnlyA").value = "仅A表";
    get("lblOnlyB").value = "仅B表";
    get("lblEqual").value = "一致";
    get("lblDiff").value = "有差异";
    get("lblMatched").value = "已匹配";
    get("lblMissing").value = "缺项";
    renderConfig();
    recompute();
    setStatus("");
  };

  document.onkeydown = function (e) {
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      if (host && !get("writeBothBtn").disabled) get("writeBothBtn").click();
      else if (!get("copyCurrentBtn").disabled) get("copyCurrentBtn").click();
    } else if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === "z") {
      var tag = document.activeElement && document.activeElement.tagName;
      if (tag !== "INPUT" && tag !== "TEXTAREA" && !get("undoBtn").hidden) {
        e.preventDefault();
        get("undoBtn").click();
      }
    }
  };

  renderConfig();
})(window);
