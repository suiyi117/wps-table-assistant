(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var host = root.wps;
  var state = {
    inputMode: "column", // "column" | "table"
    targetTable: null,
    sourceTable: null,
    conditions: [{ target: null, source: null, targetColIdx: -1, sourceColIdx: -1 }],
    returns: [{ source: null, sourceColIdx: -1, header: "" }],
    customOut: null,
    activeFormulaTab: 0,
    built: null,
    revision: 0
  };

  var targetWinPicker = RangePicker.bindWindowPicker(
    get("targetWin"), get("refreshTargetWin"), host,
    function (src) { setStatus(src ? "待查表已固定到「" + src.title + "」。" : "待查表跟随当前窗口。", true); },
    function (err) { setStatus(err, false, true); }
  );
  var sourceWinPicker = RangePicker.bindWindowPicker(
    get("sourceWin"), get("refreshSourceWin"), host,
    function (src) { setStatus(src ? "来源表已固定到「" + src.title + "」。" : "来源表跟随当前窗口。", true); },
    function (err) { setStatus(err, false, true); }
  );

  if (!host) {
    get("writeBtn").hidden = true;
    get("copyAllBtn").className = "primary";
    get("copyAllBtn").textContent = "复制整列公式";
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
    get("modeCol").setAttribute("aria-pressed", String(mode === "column"));
    get("modeTable").setAttribute("aria-pressed", String(mode === "table"));
    get("tablePickArea").hidden = mode !== "table";
    state.customOut = null;
    renderConfig();
    recompute();
  }

  function autoMapTable() {
    if (!state.targetTable || !state.sourceTable) return;
    var tCols = state.targetTable.columns;
    var sCols = state.sourceTable.columns;
    var matched = [];
    tCols.forEach(function (tc) {
      if (!tc.rawHeader) return;
      for (var i = 0; i < sCols.length; i++) {
        if (sCols[i].rawHeader && sCols[i].rawHeader === tc.rawHeader) {
          matched.push({ targetColIdx: tc.index, sourceColIdx: sCols[i].index });
          break;
        }
      }
    });
    if (matched.length) {
      state.conditions = matched.slice(0, 2).map(function (m) {
        return { target: null, source: null, targetColIdx: m.targetColIdx, sourceColIdx: m.sourceColIdx };
      });
    } else {
      state.conditions = [{
        target: null, source: null,
        targetColIdx: tCols.length ? 0 : -1,
        sourceColIdx: sCols.length ? 0 : -1
      }];
    }
    var usedSource = Object.create(null);
    state.conditions.forEach(function (c) { if (c.sourceColIdx >= 0) usedSource[c.sourceColIdx] = true; });
    var retIdx = -1;
    for (var j = 0; j < sCols.length; j++) {
      if (!usedSource[j]) { retIdx = j; break; }
    }
    if (retIdx < 0 && sCols.length) retIdx = sCols.length - 1;
    state.returns = [{
      source: null,
      sourceColIdx: retIdx,
      header: retIdx >= 0 ? sCols[retIdx].header : ""
    }];
  }

  function renderTableBoxes() {
    var tb = state.targetTable, sb = state.sourceTable;
    get("targetTableBox").classList.toggle("ready", !!tb);
    get("targetTableAddr").textContent = tb ? tb.label : "尚未拾取";
    get("targetTableMeta").textContent = tb ? (tb.rowCount + " 行数据 · " + tb.colCount + " 列") : "在 WPS 框选待查表后点「拾取整表」";
    get("sourceTableBox").classList.toggle("ready", !!sb);
    get("sourceTableAddr").textContent = sb ? sb.label : "尚未拾取";
    get("sourceTableMeta").textContent = sb ? (sb.rowCount + " 行数据 · " + sb.colCount + " 列") : "在 WPS 框选来源表后点「拾取整表」";
    get("pickTargetTable").hidden = !host;
    get("pickSourceTable").hidden = !host;
  }

  function populateSelect(select, columns, selectedIdx) {
    select.options.length = 0;
    select.add(new Option("请选择列…", "-1"));
    (columns || []).forEach(function (col) {
      select.add(new Option(col.label, String(col.index)));
    });
    select.value = selectedIdx >= 0 && columns && selectedIdx < columns.length ? String(selectedIdx) : "-1";
  }

  function renderConfig() {
    renderTableBoxes();
    var condList = get("condList");
    condList.textContent = "";
    state.conditions.forEach(function (cond, idx) {
      var row = document.createElement("div");
      row.className = "pairRow";

      var top = document.createElement("div");
      top.className = "pairTop";
      var badge = document.createElement("span");
      badge.className = "pairIdx";
      badge.textContent = "条件 " + (idx + 1);
      top.appendChild(badge);
      if (state.conditions.length > 1) {
        var del = document.createElement("button");
        del.type = "button";
        del.className = "link danger right";
        del.textContent = "移除";
        del.onclick = function () {
          state.conditions.splice(idx, 1);
          renderConfig();
          recompute();
        };
        top.appendChild(del);
      }
      row.appendChild(top);

      var cols = document.createElement("div");
      cols.className = "pairCols";

      // 待查列
      var leftSlot = document.createElement("div");
      leftSlot.className = "colSlot";
      var lLab = document.createElement("small");
      lLab.textContent = "待查列";
      leftSlot.appendChild(lLab);
      if (state.inputMode === "table") {
        var tSel = document.createElement("select");
        populateSelect(tSel, state.targetTable && state.targetTable.columns, cond.targetColIdx);
        tSel.onchange = function () {
          cond.targetColIdx = Number(tSel.value);
          recompute();
        };
        leftSlot.appendChild(tSel);
      } else {
        var lPick = document.createElement("div");
        lPick.className = "pickInline";
        if (host) {
          var lChip = document.createElement("span");
          lChip.className = "chip" + (cond.target ? " filled" : "");
          lChip.textContent = cond.target ? (cond.target.header + " · " + cond.target.label) : "未拾取";
          lChip.title = lChip.textContent;
          lPick.appendChild(lChip);
          var lBtn = document.createElement("button");
          lBtn.type = "button";
          lBtn.className = "soft";
          lBtn.textContent = "拾取";
          lBtn.onclick = function () {
            try {
              cond.target = RangePicker.pickColumnRef(host, targetWinPicker.getPin(), get("targetHeader").checked);
              state.customOut = null;
              var note = cond.target.trimmedWholeColumn ? "（整列已收敛至有效末行）" : "";
              setStatus("已拾取待查条件 " + (idx + 1) + "：" + cond.target.label + note, true);
              renderConfig();
              recompute();
            } catch (e) { setStatus(e.message, false, true); }
          };
          lPick.appendChild(lBtn);
        } else {
          var lInp = document.createElement("input");
          lInp.type = "text";
          lInp.style.width = "100%";
          lInp.placeholder = "例如 报名表!A2:A100";
          lInp.value = cond.target ? cond.target.label : "";
          lInp.onchange = function () {
            cond.target = null;
            try {
              cond.target = parseManualCol(lInp.value, "待查" + (idx + 1));
              setStatus("");
              recompute();
            } catch (e) {
              recompute();
              setStatus(e.message, false, true);
            }
          };
          lPick.appendChild(lInp);
        }
        leftSlot.appendChild(lPick);
      }
      cols.appendChild(leftSlot);

      var arrow = document.createElement("span");
      arrow.className = "pairArrow";
      arrow.textContent = "=";
      cols.appendChild(arrow);

      // 来源列
      var rightSlot = document.createElement("div");
      rightSlot.className = "colSlot";
      var rLab = document.createElement("small");
      rLab.textContent = "来源列";
      rightSlot.appendChild(rLab);
      if (state.inputMode === "table") {
        var sSel = document.createElement("select");
        populateSelect(sSel, state.sourceTable && state.sourceTable.columns, cond.sourceColIdx);
        sSel.onchange = function () {
          cond.sourceColIdx = Number(sSel.value);
          recompute();
        };
        rightSlot.appendChild(sSel);
      } else {
        var rPick = document.createElement("div");
        rPick.className = "pickInline";
        if (host) {
          var rChip = document.createElement("span");
          rChip.className = "chip" + (cond.source ? " filled" : "");
          rChip.textContent = cond.source ? (cond.source.header + " · " + cond.source.label) : "未拾取";
          rChip.title = rChip.textContent;
          rPick.appendChild(rChip);
          var rBtn = document.createElement("button");
          rBtn.type = "button";
          rBtn.className = "soft";
          rBtn.textContent = "拾取";
          rBtn.onclick = function () {
            try {
              cond.source = RangePicker.pickColumnRef(host, sourceWinPicker.getPin(), get("sourceHeader").checked);
              var note = cond.source.trimmedWholeColumn ? "（整列已收敛至有效末行）" : "";
              setStatus("已拾取来源条件 " + (idx + 1) + "：" + cond.source.label + note, true);
              renderConfig();
              recompute();
            } catch (e) { setStatus(e.message, false, true); }
          };
          rPick.appendChild(rBtn);
        } else {
          var rInp = document.createElement("input");
          rInp.type = "text";
          rInp.style.width = "100%";
          rInp.placeholder = "例如 通讯录!A2:A500";
          rInp.value = cond.source ? cond.source.label : "";
          rInp.onchange = function () {
            cond.source = null;
            try {
              cond.source = parseManualCol(rInp.value, "来源" + (idx + 1));
              setStatus("");
              recompute();
            } catch (e) {
              recompute();
              setStatus(e.message, false, true);
            }
          };
          rPick.appendChild(rInp);
        }
        rightSlot.appendChild(rPick);
      }
      cols.appendChild(rightSlot);
      row.appendChild(cols);
      condList.appendChild(row);
    });

    // 返回列列表
    var retList = get("retList");
    retList.textContent = "";
    state.returns.forEach(function (ret, idx) {
      var row = document.createElement("div");
      row.className = "retRow";

      var colSlot = document.createElement("div");
      colSlot.className = "colSlot";
      var lab = document.createElement("small");
      lab.textContent = "返回列 " + (idx + 1);
      colSlot.appendChild(lab);
      if (state.inputMode === "table") {
        var sel = document.createElement("select");
        populateSelect(sel, state.sourceTable && state.sourceTable.columns, ret.sourceColIdx);
        sel.onchange = function () {
          ret.sourceColIdx = Number(sel.value);
          if (state.sourceTable && ret.sourceColIdx >= 0) {
            ret.header = state.sourceTable.columns[ret.sourceColIdx].header;
          }
          renderConfig();
          recompute();
        };
        colSlot.appendChild(sel);
      } else {
        var pick = document.createElement("div");
        pick.className = "pickInline";
        if (host) {
          var chip = document.createElement("span");
          chip.className = "chip" + (ret.source ? " filled" : "");
          chip.textContent = ret.source ? (ret.source.header + " · " + ret.source.label) : "未拾取";
          chip.title = chip.textContent;
          pick.appendChild(chip);
          var btn = document.createElement("button");
          btn.type = "button";
          btn.className = "soft";
          btn.textContent = "拾取";
          btn.onclick = function () {
            try {
              ret.source = RangePicker.pickColumnRef(host, sourceWinPicker.getPin(), get("sourceHeader").checked);
              if (!ret.header) ret.header = ret.source.header;
              var note = ret.source.trimmedWholeColumn ? "（整列已收敛至有效末行）" : "";
              setStatus("已拾取返回列 " + (idx + 1) + "：" + ret.source.label + note, true);
              renderConfig();
              recompute();
            } catch (e) { setStatus(e.message, false, true); }
          };
          pick.appendChild(btn);
        } else {
          var mInp = document.createElement("input");
          mInp.type = "text";
          mInp.style.width = "100%";
          mInp.placeholder = "例如 通讯录!C2:C500";
          mInp.value = ret.source ? ret.source.label : "";
          mInp.onchange = function () {
            ret.source = null;
            try {
              ret.source = parseManualCol(mInp.value, "返回列" + (idx + 1));
              if (ret.source && !ret.header) ret.header = ret.source.header;
              setStatus("");
              renderConfig();
              recompute();
            } catch (e) {
              recompute();
              setStatus(e.message, false, true);
            }
          };
          pick.appendChild(mInp);
        }
        colSlot.appendChild(pick);
      }
      row.appendChild(colSlot);

      var nameSlot = document.createElement("div");
      nameSlot.className = "colSlot";
      var nLab = document.createElement("small");
      nLab.textContent = "写入列标题";
      nameSlot.appendChild(nLab);
      var inp = document.createElement("input");
      inp.type = "text";
      inp.value = ret.header || "";
      inp.placeholder = "例如：职务";
      inp.oninput = function () {
        ret.header = inp.value;
        recompute();
      };
      nameSlot.appendChild(inp);
      row.appendChild(nameSlot);

      if (state.returns.length > 1) {
        var del = document.createElement("button");
        del.type = "button";
        del.className = "link danger";
        del.textContent = "×";
        del.title = "移除该返回列";
        del.onclick = function () {
          state.returns.splice(idx, 1);
          if (state.activeFormulaTab >= state.returns.length) state.activeFormulaTab = 0;
          renderConfig();
          recompute();
        };
        row.appendChild(del);
      } else {
        var spacer = document.createElement("span");
        row.appendChild(spacer);
      }
      retList.appendChild(row);
    });
  }

  function buildConfig() {
    var conditions = [], returns = [], targetSamples = [], sourceSamples = [];
    var targetBook = "", targetSheet = "", targetStartRow = 2, targetEndRow = 2, targetAfterCol = 1;
    var targetHasHeader = get("targetHeader").checked;

    if (state.inputMode === "table") {
      if (!state.targetTable || !state.sourceTable) return null;
      var tb = state.targetTable, sb = state.sourceTable;
      targetBook = tb.book;
      targetSheet = tb.sheet;
      targetStartRow = tb.startRow;
      targetEndRow = tb.endRow;
      targetAfterCol = tb.endCol;
      targetHasHeader = tb.hasHeader;
      var validCond = state.conditions.every(function (c) { return c.targetColIdx >= 0 && c.sourceColIdx >= 0; });
      var validRet = state.returns.every(function (r) { return r.sourceColIdx >= 0; });
      if (!validCond || !validRet) return null;

      conditions = state.conditions.map(function (c) {
        var tc = tb.columns[c.targetColIdx], sc = sb.columns[c.sourceColIdx];
        return {
          targetCol: tc.col, targetHeader: tc.header,
          sourceCol: sc.col, sourceHeader: sc.header,
          sourceBook: sb.book, sourceSheet: sb.sheet,
          sourceStartRow: sb.startRow, sourceEndRow: sb.endRow
        };
      });
      returns = state.returns.map(function (r) {
        var sc = sb.columns[r.sourceColIdx];
        return {
          sourceCol: sc.col, sourceHeader: sc.header,
          outputHeader: (r.header || sc.header || "").trim(),
          sourceBook: sb.book, sourceSheet: sb.sheet,
          sourceStartRow: sb.startRow, sourceEndRow: sb.endRow
        };
      });
      targetSamples = tb.samples.slice(0, 5).map(function (row) {
        return { keys: state.conditions.map(function (c) { return row[c.targetColIdx]; }) };
      });
      sourceSamples = sb.samples.map(function (row) {
        return {
          keys: state.conditions.map(function (c) { return row[c.sourceColIdx]; }),
          returns: state.returns.map(function (r) { return row[r.sourceColIdx]; })
        };
      });
    } else {
      var readyC = state.conditions.every(function (c) { return c.target && c.source; });
      var readyR = state.returns.every(function (r) { return r.source; });
      if (!readyC || !readyR) return null;
      var t0 = state.conditions[0].target;
      targetBook = t0.book;
      targetSheet = t0.sheet;
      targetStartRow = t0.startRow;
      targetEndRow = t0.endRow;
      targetHasHeader = t0.hasHeader;
      targetAfterCol = t0.col;

      state.conditions.forEach(function (c, idx) {
        if (c.target.book !== targetBook || c.target.sheet !== targetSheet ||
            c.target.startRow !== targetStartRow || c.target.endRow !== targetEndRow) {
          throw new Error("第 " + (idx + 1) + " 项待查条件与第 1 项待查列的工作表或起止行不一致，请重新拾取。");
        }
        if (c.target.col > targetAfterCol) targetAfterCol = c.target.col;
      });
      conditions = state.conditions.map(function (c) {
        return {
          targetCol: c.target.col, targetHeader: c.target.header,
          sourceCol: c.source.col, sourceHeader: c.source.header,
          sourceBook: c.source.book, sourceSheet: c.source.sheet,
          sourceStartRow: c.source.startRow, sourceEndRow: c.source.endRow
        };
      });
      returns = state.returns.map(function (r) {
        return {
          sourceCol: r.source.col, sourceHeader: r.source.header,
          outputHeader: (r.header || r.source.header || "").trim(),
          sourceBook: r.source.book, sourceSheet: r.source.sheet,
          sourceStartRow: r.source.startRow, sourceEndRow: r.source.endRow
        };
      });
      var tLen = t0.samples.length;
      for (var i = 0; i < Math.min(5, tLen); i++) {
        targetSamples.push({
          keys: state.conditions.map(function (c) { return c.target.samples[i]; })
        });
      }
      var sLen = state.conditions[0].source.samples.length;
      for (var j = 0; j < sLen; j++) {
        sourceSamples.push({
          keys: state.conditions.map(function (c) { return c.source.samples[j]; }),
          returns: state.returns.map(function (r) { return r.source.samples[j]; })
        });
      }
    }

    return {
      config: {
        targetBook: targetBook,
        targetSheet: targetSheet,
        targetStartRow: targetStartRow,
        targetEndRow: targetEndRow,
        targetHasHeader: targetHasHeader,
        targetAfterCol: targetAfterCol,
        conditions: conditions,
        returns: returns,
        mode: get("formulaMode").value,
        rangeMode: get("rangeMode").value,
        extendRows: 500,
        missingText: get("missingText").value,
        notFoundText: get("notFoundText").value
      },
      targetSamples: targetSamples,
      sourceSamples: sourceSamples
    };
  }

  function parseManualCol(text, fallbackHeader) {
    var trimmed = String(text || "").trim();
    if (!trimmed) return null;
    var parsed = TableFormula.parseRangeAddress(trimmed);
    if (parsed.startCol !== parsed.endCol) throw new Error("请填写单列地址，例如 通讯录!A2:A500。");
    if (parsed.wholeColumn) throw new Error("请填写具体起止行号，例如 通讯录!A2:A500（整列可在下方「来源引用范围」切换）。");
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

  function resolveOutputTarget(cfg, colCount) {
    var includeHeader = get("writeHeader").checked && cfg.targetStartRow > 1;
    var startRow = includeHeader ? cfg.targetStartRow - 1 : cfg.targetStartRow;
    var endRow = cfg.targetEndRow;
    if (state.customOut) {
      if ((cfg.targetSheet && state.customOut.sheet && state.customOut.sheet !== cfg.targetSheet) ||
          (cfg.targetBook && state.customOut.book && state.customOut.book !== cfg.targetBook)) {
        throw new Error("公式需写在待查工作表「" + cfg.targetSheet + "」的空白列中，请切回该表改选起点。");
      }
      return {
        book: cfg.targetBook || state.customOut.book,
        sheet: cfg.targetSheet || state.customOut.sheet,
        startCol: state.customOut.col,
        startRow: startRow,
        includeHeader: includeHeader,
        label: (cfg.targetSheet ? cfg.targetSheet + "!" : "") +
          TableFormula.colName(state.customOut.col) + startRow + ":" +
          TableFormula.colName(state.customOut.col + colCount - 1) + endRow + "（已对齐行号）"
      };
    }
    if (host && root.TableWriter) {
      var blank = TableWriter.findBlankColumn(host, {
        book: cfg.targetBook,
        sheet: cfg.targetSheet,
        startRow: startRow,
        endRow: endRow,
        afterCol: cfg.targetAfterCol,
        colCount: colCount
      });
      return {
        book: blank.book,
        sheet: blank.sheet,
        startCol: blank.startCol,
        startRow: startRow,
        includeHeader: includeHeader,
        label: blank.label + "（空白列）"
      };
    }
    var col = cfg.targetAfterCol + 1;
    return {
      book: cfg.targetBook,
      sheet: cfg.targetSheet,
      startCol: col,
      startRow: startRow,
      includeHeader: includeHeader,
      label: (cfg.targetSheet ? cfg.targetSheet + "!" : "") +
        TableFormula.colName(col) + startRow + ":" +
        TableFormula.colName(col + colCount - 1) + endRow
    };
  }

  function renderFormulaTabs(built) {
    var tabs = get("formulaTabs");
    tabs.textContent = "";
    if (state.activeFormulaTab >= built.columns.length) state.activeFormulaTab = 0;
    built.columns.forEach(function (col, idx) {
      var btn = document.createElement("button");
      btn.type = "button";
      btn.textContent = col.header;
      btn.setAttribute("aria-pressed", String(idx === state.activeFormulaTab));
      btn.onclick = function () {
        state.activeFormulaTab = idx;
        renderFormulaTabs(built);
      };
      tabs.appendChild(btn);
    });
    get("formulaCode").textContent = built.columns[state.activeFormulaTab].sampleFormula;
  }

  function recompute() {
    clearManual();
    var errCard = get("errorCard"), warnCard = get("warnCard"), prevCard = get("previewCard");
    errCard.hidden = true;
    errCard.textContent = "";
    warnCard.hidden = true;
    warnCard.textContent = "";
    state.built = null;
    get("writeBtn").disabled = true;
    get("copyAllBtn").disabled = true;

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
      built = TableFormula.buildLookupFormulas(previewCfg);
    } catch (e) {
      prevCard.hidden = true;
      errCard.hidden = false;
      errCard.textContent = e.message;
      return;
    }

    state.built = { cfg: bundle.config, result: built };
    var srcTotal = bundle.config.conditions[0].sourceEndRow - bundle.config.conditions[0].sourceStartRow + 1;
    var allWarnings = built.warnings.slice();
    if (bundle.sourceSamples.length && srcTotal > bundle.sourceSamples.length) {
      allWarnings.push("来源表共 " + srcTotal + " 行，下方本地预览仅抽样前 " + bundle.sourceSamples.length +
        " 行估算；写入工作表后原生公式将对全部 " + srcTotal + " 行实时计算。");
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
    get("previewMeta").textContent = "共 " + built.rowCount + " 行 · " + built.columns.length + " 列公式";
    renderFormulaTabs(built);

    // 渲染前 5 行模拟计算预览
    var head = get("previewHead"), body = get("previewBody");
    head.textContent = "";
    body.textContent = "";
    ["行"].concat(
      bundle.config.conditions.map(function (c) { return c.targetHeader; }),
      built.headers
    ).forEach(function (h) {
      var th = document.createElement("th");
      th.textContent = h;
      head.appendChild(th);
    });

    var previewRows = TableFormula.evaluateLookupPreview(bundle.config, bundle.targetSamples, bundle.sourceSamples);
    if (!previewRows.length) {
      var tr0 = body.insertRow();
      var td0 = tr0.insertCell();
      td0.colSpan = 1 + bundle.config.conditions.length + built.headers.length;
      td0.textContent = "已完成公式生成，可直接写入或复制公式。";
    } else {
      previewRows.forEach(function (item) {
        var tr = body.insertRow();
        tr.insertCell().textContent = String(item.rowNum);
        item.keys.forEach(function (k) {
          tr.insertCell().textContent = k || "（空）";
        });
        item.values.forEach(function (v) {
          var td = tr.insertCell();
          var span = document.createElement("span");
          span.className = "tag " + (item.status === "matched" || item.status === "first_hit" ? "ok" :
            item.status === "duplicate" ? "dup" : item.status === "not_found" ? "miss" : "blank");
          span.textContent = v === "" ? "（空）" : v;
          td.appendChild(span);
        });
      });
    }

    // 目标空白列提示
    var targetBar = get("targetBar");
    targetBar.hidden = !host;
    if (host) {
      try {
        var out = resolveOutputTarget(bundle.config, built.columns.length);
        state.built.out = out;
        get("targetOutAddr").textContent = out.label;
      } catch (e) {
        state.built.out = null;
        get("targetOutAddr").textContent = "未找到空白列，请点「改选起点」";
        errCard.hidden = false;
        errCard.textContent = e.message;
      }
    }

    get("writeBtn").disabled = !host || !state.built.out;
    get("copyAllBtn").disabled = false;
  }

  get("modeCol").onclick = function () { setInputMode("column"); };
  get("modeTable").onclick = function () { setInputMode("table"); };

  function refreshOutputTarget() {
    if (!host || !state.built) return;
    var errCard = get("errorCard");
    try {
      var out = resolveOutputTarget(state.built.cfg, state.built.result.columns.length);
      state.built.out = out;
      get("targetOutAddr").textContent = out.label;
      get("writeBtn").disabled = false;
    } catch (e) {
      state.built.out = null;
      get("targetOutAddr").textContent = "未找到空白列，请点「改选起点」";
      errCard.hidden = false;
      errCard.textContent = e.message;
      get("writeBtn").disabled = true;
    }
  }

  get("pickTargetTable").onclick = function () {
    try {
      state.targetTable = RangePicker.pickTableRef(host, targetWinPicker.getPin(), get("targetHeader").checked);
      state.customOut = null;
      autoMapTable();
      var note = state.targetTable.trimmedWholeColumn ? "（整列已收敛至有效末行）" : "";
      setStatus("已拾取待查表：" + state.targetTable.label + note, true);
      renderConfig();
      recompute();
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("pickSourceTable").onclick = function () {
    try {
      state.sourceTable = RangePicker.pickTableRef(host, sourceWinPicker.getPin(), get("sourceHeader").checked);
      autoMapTable();
      var note = state.sourceTable.trimmedWholeColumn ? "（整列已收敛至有效末行）" : "";
      setStatus("已拾取来源表：" + state.sourceTable.label + note, true);
      renderConfig();
      recompute();
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("addCond").onclick = function () {
    state.conditions.push({ target: null, source: null, targetColIdx: -1, sourceColIdx: -1 });
    renderConfig();
    recompute();
  };

  get("addRet").onclick = function () {
    state.returns.push({ source: null, sourceColIdx: -1, header: "" });
    renderConfig();
    recompute();
  };

  ["formulaMode", "rangeMode", "writeHeader"].forEach(function (id) {
    get(id).onchange = function () {
      state.customOut = null;
      recompute();
    };
  });
  get("targetHeader").onchange = function () {
    var checked = this.checked;
    state.customOut = null;
    if (state.targetTable && state.targetTable.rawSamples) {
      state.targetTable = RangePicker.applyTableHeader(state.targetTable, checked);
    }
    state.conditions.forEach(function (c) {
      if (c.target && c.target.rawSamples) c.target = RangePicker.applyColumnHeader(c.target, checked);
    });
    renderConfig();
    recompute();
  };
  get("sourceHeader").onchange = function () {
    var checked = this.checked;
    if (state.sourceTable && state.sourceTable.rawSamples) {
      state.sourceTable = RangePicker.applyTableHeader(state.sourceTable, checked);
    }
    state.conditions.forEach(function (c) {
      if (c.source && c.source.rawSamples) c.source = RangePicker.applyColumnHeader(c.source, checked);
    });
    state.returns.forEach(function (r) {
      if (r.source && r.source.rawSamples) {
        var oldHeader = r.source.header;
        r.source = RangePicker.applyColumnHeader(r.source, checked);
        if (!r.header || r.header === oldHeader) r.header = r.source.header;
      } else if (state.inputMode === "table" && state.sourceTable && r.sourceColIdx >= 0) {
        r.header = state.sourceTable.columns[r.sourceColIdx].header;
      }
    });
    renderConfig();
    recompute();
  };
  ["notFoundText", "missingText"].forEach(function (id) {
    get(id).oninput = recompute;
  });

  get("pickTargetOut").onclick = function () {
    if (!host) return;
    try {
      state.customOut = RangePicker.pickCellStart(host, targetWinPicker.getPin());
      setStatus("已改选写入起点：" + state.customOut.label, true);
      recompute();
    } catch (e) { setStatus(e.message, false, true); }
  };

  get("copyFirst").onclick = function () {
    if (!state.built) return;
    var rev = ++state.revision;
    var text = state.built.result.columns[state.activeFormulaTab].sampleFormula;
    RangePicker.copyWithFallback(text, get("manual"), function (msg, ok) {
      setStatus(msg, ok, !ok);
    }, function () { return rev === state.revision; });
  };

  get("copyAllBtn").onclick = function () {
    if (!state.built) return;
    var rev = ++state.revision;
    var full = TableFormula.buildLookupFormulas(state.built.cfg);
    var lines = [];
    if (get("writeHeader").checked) lines.push(full.headers.join("\t"));
    full.matrix.forEach(function (row) { lines.push(row.join("\t")); });
    RangePicker.copyWithFallback(lines.join("\n"), get("manual"), function (msg, ok) {
      setStatus(msg, ok, !ok);
    }, function () { return rev === state.revision; });
  };

  get("writeBtn").onclick = function () {
    if (!host || !state.built || !state.built.out) return;
    try {
      var out = state.built.out;
      var full = TableFormula.buildLookupFormulas(state.built.cfg);
      var safeHeaders = full.headers.map(TableFormula.escapeFormulaHeader);
      var rows = out.includeHeader ? [safeHeaders].concat(full.matrix) : full.matrix;
      var written = TableWriter.writeMatrix(host, {
        book: out.book, sheet: out.sheet, startRow: out.startRow, startCol: out.startCol
      }, rows, {
        asFormula: true,
        label: "跨表匹配公式"
      });
      get("undoBtn").hidden = false;
      state.customOut = null;
      refreshOutputTarget();
      setStatus("已写入 " + full.rowCount + " 行 × " + full.columns.length + " 列公式到 " + written.label + "（可点「撤回写入」还原）。", true);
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
    get("modeCol").setAttribute("aria-pressed", "false");
    get("modeTable").setAttribute("aria-pressed", "true");
    get("tablePickArea").hidden = false;
    state.customOut = null;
    get("targetHeader").checked = true;
    get("sourceHeader").checked = true;
    state.targetTable = RangePicker.applyTableHeader({
      book: "", sheet: "报名表", startCol: 1, endCol: 2, rawStartRow: 1, rawRowCount: 5, endRow: 5,
      colCount: 2, address: "A1:B5",
      rawSamples: [
        ["姓名", "单位"],
        ["张伟", "甲局"],
        ["李明", "乙局"],
        ["王芳", "乙局"],
        ["赵云", "丙局"]
      ]
    }, true);
    state.sourceTable = RangePicker.applyTableHeader({
      book: "", sheet: "通讯录", startCol: 1, endCol: 3, rawStartRow: 1, rawRowCount: 6, endRow: 6,
      colCount: 3, address: "A1:C6",
      rawSamples: [
        ["姓名", "单位", "职务"],
        ["张伟", "甲局", "主任"],
        ["李明", "乙局", "0"],
        ["王芳", "乙局", "科员"],
        ["王芳", "乙局", "副科长"],
        ["", "丙局", "无"]
      ]
    }, true);
    autoMapTable();
    renderConfig();
    recompute();
    setStatus("已载入虚构示例（张伟唯一命中、李明返回数字 0、王芳重名防错、赵云未找到）。", true);
  };

  get("clear").onclick = function () {
    targetWinPicker.reset();
    sourceWinPicker.reset();
    state.targetTable = null;
    state.sourceTable = null;
    state.conditions = [{ target: null, source: null, targetColIdx: -1, sourceColIdx: -1 }];
    state.returns = [{ source: null, sourceColIdx: -1, header: "" }];
    state.customOut = null;
    state.activeFormulaTab = 0;
    get("formulaMode").value = "safe";
    get("rangeMode").value = "locked";
    get("notFoundText").value = "未找到";
    get("missingText").value = "";
    get("writeHeader").checked = true;
    renderConfig();
    recompute();
    setStatus("");
  };

  document.onkeydown = function (e) {
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      if (host && !get("writeBtn").disabled) get("writeBtn").click();
      else if (!get("copyAllBtn").disabled) get("copyAllBtn").click();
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
