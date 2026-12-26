(function (root) {
  "use strict";

  var UNDO_CHANNEL = "table-undo-bus";
  var MAX_UNDO = 20;
  var MAX_ROW = 1048576;
  var MAX_COL = 16384;
  var CHUNK_ROWS = 5000;
  var localStack = [];
  var hubStack = [];
  var hubChannel = null;
  var clientChannel = null;
  var hubActive = false;
  var hubHost = null;
  var listeners = [];
  var seq = 0;

  function emitUndoChange() {
    var has = (hubActive ? hubStack : localStack).length > 0;
    listeners.slice().forEach(function (fn) {
      try { fn(has); } catch (ignore) {}
    });
  }

  function onUndoChange(fn) {
    if (typeof fn !== "function") return function () {};
    ensureClientListener();
    listeners.push(fn);
    return function () {
      var idx = listeners.indexOf(fn);
      if (idx >= 0) listeners.splice(idx, 1);
    };
  }

  function ensureClientListener() {
    if (hubActive || clientChannel || !root.BroadcastChannel) return;
    try {
      clientChannel = new root.BroadcastChannel(UNDO_CHANNEL);
      clientChannel.onmessage = function (event) {
        var data = event.data || {};
        if (data.type === "popped" && data.id) {
          var before = localStack.length;
          localStack = localStack.filter(function (item) { return item.id !== data.id; });
          if (localStack.length !== before) emitUndoChange();
        }
      };
    } catch (ignore) {}
  }

  function colName(n) {
    if (root.TableFormula && typeof root.TableFormula.colName === "function") {
      return root.TableFormula.colName(n);
    }
    var num = Math.floor(Number(n) || 0), out = "";
    while (num > 0) {
      var rem = (num - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      num = Math.floor((num - 1) / 26);
    }
    return out;
  }

  function bgr(r, g, b) {
    return (b << 16) | (g << 8) | r;
  }

  function getApp(host) {
    if (!host) throw new Error("当前不在 WPS 表格环境中，请使用复制功能手动粘贴。");
    var app = host.EtApplication ? host.EtApplication() : host.Application;
    if (!app) throw new Error("未检测到 WPS 表格应用实例。");
    return app;
  }

  function findWorkbook(app, bookName) {
    if (!bookName) return app.ActiveWorkbook;
    if (app.ActiveWorkbook && String(app.ActiveWorkbook.Name) === bookName) {
      return app.ActiveWorkbook;
    }
    var books = app.Workbooks;
    if (books && typeof books.Item === "function") {
      for (var i = 1; i <= books.Count; i++) {
        try {
          var wb = books.Item(i);
          if (wb && String(wb.Name) === bookName) return wb;
        } catch (ignore) {}
      }
    }
    throw new Error("未找到工作簿「" + bookName + "」，请确认该文件仍处于打开状态。");
  }

  function findSheet(host, bookName, sheetName) {
    var app = getApp(host);
    var wb = findWorkbook(app, bookName);
    if (!wb) throw new Error("未检测到活动工作簿。");
    if (!sheetName) {
      if (!wb.ActiveSheet) throw new Error("未检测到活动工作表。");
      return { app: app, book: wb, sheet: wb.ActiveSheet };
    }
    var sheets = wb.Worksheets;
    if (sheets && typeof sheets.Item === "function") {
      for (var i = 1; i <= sheets.Count; i++) {
        try {
          var ws = sheets.Item(i);
          if (ws && String(ws.Name) === sheetName) return { app: app, book: wb, sheet: ws };
        } catch (ignore) {}
      }
    }
    if (wb.ActiveSheet && String(wb.ActiveSheet.Name) === sheetName) {
      return { app: app, book: wb, sheet: wb.ActiveSheet };
    }
    throw new Error("未找到工作表「" + sheetName + "」，可能已被删除或重命名。");
  }

  function rangeByCoords(sheet, startRow, startCol, rowCount, colCount) {
    var addr = colName(startCol) + startRow + ":" +
      colName(startCol + colCount - 1) + (startRow + rowCount - 1);
    return { range: sheet.Range(addr), address: addr };
  }

  // 兼容 1x1 标量、1xN 扁平数组与 MxN 二维数组；遇缺失/截断返回 null 阻止误判空白。
  function readMatrixProp(range, prop, rowCount, colCount) {
    if (!range) return null;
    var raw;
    try { raw = range[prop]; } catch (e) { return null; }
    if (rowCount === 1 && colCount === 1 && !Array.isArray(raw)) {
      return [[raw == null ? "" : raw]];
    }
    if (rowCount === 1 && colCount > 1 && Array.isArray(raw) && !Array.isArray(raw[0]) && raw.length === colCount) {
      raw = [raw];
    }
    if (!Array.isArray(raw) || raw.length !== rowCount) return null;
    var out = [], r, c;
    for (r = 0; r < rowCount; r++) {
      var srcRow = raw[r];
      if (!Array.isArray(srcRow) || srcRow.length !== colCount) return null;
      var row = [];
      for (c = 0; c < colCount; c++) {
        row.push(srcRow[c] == null ? "" : srcRow[c]);
      }
      out.push(row);
    }
    return out;
  }

  function isBlankValue(v) {
    return v == null || v === "";
  }

  function firstNonEmptyInfo(values, formulas, startRow, startCol) {
    var r, c;
    var rows = values ? values.length : (formulas ? formulas.length : 0);
    for (r = 0; r < rows; r++) {
      var cols = (values && values[r] ? values[r].length : 0) || (formulas && formulas[r] ? formulas[r].length : 0);
      for (c = 0; c < cols; c++) {
        var v = values && values[r] ? values[r][c] : "";
        var f = formulas && formulas[r] ? formulas[r][c] : "";
        if (!isBlankValue(v) || !isBlankValue(f)) {
          return { coord: colName(startCol + c) + (startRow + r), col: startCol + c, row: startRow + r };
        }
      }
    }
    return null;
  }

  function readRegionProp(sheet, prop, startRow, startCol, rowCount, colCount) {
    if (rowCount <= CHUNK_ROWS) {
      var hit = rangeByCoords(sheet, startRow, startCol, rowCount, colCount);
      return readMatrixProp(hit.range, prop, rowCount, colCount);
    }
    var out = [], offset = 0;
    while (offset < rowCount) {
      var len = Math.min(CHUNK_ROWS, rowCount - offset);
      var chunkHit = rangeByCoords(sheet, startRow + offset, startCol, len, colCount);
      var part = readMatrixProp(chunkHit.range, prop, len, colCount);
      if (!part) return null;
      for (var i = 0; i < part.length; i++) out.push(part[i]);
      offset += len;
    }
    return out;
  }

  function writeRegionProp(sheet, prop, startRow, startCol, matrix) {
    var rowCount = matrix.length, colCount = matrix[0].length;
    if (rowCount <= CHUNK_ROWS) {
      var hit = rangeByCoords(sheet, startRow, startCol, rowCount, colCount);
      assignRange(hit.range, prop, matrix);
      return;
    }
    var offset = 0;
    while (offset < rowCount) {
      var len = Math.min(CHUNK_ROWS, rowCount - offset);
      var chunkHit = rangeByCoords(sheet, startRow + offset, startCol, len, colCount);
      assignRange(chunkHit.range, prop, matrix.slice(offset, offset + len));
      offset += len;
    }
  }

  function valueNeedsTextProtection(val) {
    if (val == null || typeof val === "number" || typeof val === "boolean") return false;
    var text = String(val);
    return /^0\d+$/.test(text) || /^\d{12,}$/.test(text) || /^[\s\u200b]*[=+@-]/.test(text);
  }

  // 检查非公式纯值是否包含前导零数字、12 位以上长编号/身份证号或公式引导符，防止 WPS 静默吞零或转科学计数法。
  function needsTextProtection(matrix) {
    var r, c;
    for (r = 0; r < matrix.length; r++) {
      for (c = 0; c < matrix[r].length; c++) {
        if (valueNeedsTextProtection(matrix[r][c])) return true;
      }
    }
    return false;
  }

  function colNeedsTextProtection(matrix, colIdx) {
    for (var r = 0; r < matrix.length; r++) {
      if (valueNeedsTextProtection(matrix[r][colIdx])) return true;
    }
    return false;
  }

  function colOverlaps(c, colCount, reserved) {
    if (!reserved || !reserved.length) return false;
    var end = c + colCount - 1;
    for (var i = 0; i < reserved.length; i++) {
      var r = reserved[i];
      if (!r) continue;
      if (c <= r.endCol && end >= r.startCol) return true;
    }
    return false;
  }

  function findBlankColumn(host, opts) {
    var cfg = opts || {};
    var ctx = findSheet(host, cfg.book, cfg.sheet);
    var startRow = Number(cfg.startRow) || 1;
    var endRow = Number(cfg.endRow) || startRow;
    if (startRow < 1 || endRow < startRow || endRow > MAX_ROW) {
      throw new Error("空白列探测的起止行范围无效。");
    }
    var rowCount = endRow - startRow + 1;
    var colCount = Math.max(1, Number(cfg.colCount) || 1);
    var afterCol = Math.max(1, Number(cfg.afterCol) || 1);
    var reserved = cfg.reservedCols || [];
    var maxScan = Math.min(MAX_COL - colCount + 1, afterCol + 120);
    var c;
    for (c = afterCol + 1; c <= maxScan; c++) {
      if (colOverlaps(c, colCount, reserved)) continue;
      var vals = readRegionProp(ctx.sheet, "Value2", startRow, c, rowCount, colCount);
      var forms = null;
      try { forms = readRegionProp(ctx.sheet, "Formula", startRow, c, rowCount, colCount); } catch (ignore) {}
      if (!vals && !forms) continue;
      var conflict = firstNonEmptyInfo(vals, forms, startRow, c);
      if (!conflict) {
        var addr = colName(c) + startRow + ":" + colName(c + colCount - 1) + endRow;
        return {
          book: String(ctx.book.Name || ""),
          sheet: String(ctx.sheet.Name || ""),
          startCol: c,
          endCol: c + colCount - 1,
          startRow: startRow,
          endRow: endRow,
          address: addr,
          label: (ctx.sheet.Name ? ctx.sheet.Name + "!" : "") + addr
        };
      }
      if (conflict.col > c) c = conflict.col;
    }
    throw new Error("数据区右侧连续 120 列均非空，请手动选择目标空白起点。");
  }

  function pushRecord(entry) {
    if (hubActive) {
      hubStack.push(entry);
      if (hubStack.length > MAX_UNDO) hubStack.shift();
      emitUndoChange();
      return;
    }
    ensureClientListener();
    localStack.push(entry);
    if (localStack.length > MAX_UNDO) localStack.shift();
    emitUndoChange();
    if (clientChannel) {
      try { clientChannel.postMessage({ type: "push", entry: entry }); } catch (ignore) {}
    } else if (root.BroadcastChannel) {
      try {
        var ch = new root.BroadcastChannel(UNDO_CHANNEL);
        ch.postMessage({ type: "push", entry: entry });
        ch.close();
      } catch (ignore) {}
    }
  }

  function notifyPopped(id) {
    if (hubActive) {
      hubStack = hubStack.filter(function (item) { return item.id !== id; });
      if (hubChannel) {
        try { hubChannel.postMessage({ type: "popped", id: id }); } catch (ignore) {}
      }
      emitUndoChange();
      return;
    }
    emitUndoChange();
    if (clientChannel) {
      try { clientChannel.postMessage({ type: "popped", id: id }); } catch (ignore) {}
    } else if (root.BroadcastChannel) {
      try {
        var ch = new root.BroadcastChannel(UNDO_CHANNEL);
        ch.postMessage({ type: "popped", id: id });
        ch.close();
      } catch (ignore) {}
    }
  }

  function assignRange(range, prop, matrix) {
    if (matrix.length === 1 && matrix[0].length === 1) {
      range[prop] = matrix[0][0];
    } else {
      range[prop] = matrix;
    }
  }

  function snapshotFormats(sheet, startRow, startCol, rowCount, colCount, wholeRange) {
    var prevFormat = null;
    try { prevFormat = wholeRange.NumberFormat; } catch (ignore) {}
    var prevColFormats = null;
    if (colCount > 1 && (prevFormat == null || prevFormat === "")) {
      prevColFormats = [];
      for (var c = 0; c < colCount; c++) {
        var nf = null;
        try { nf = rangeByCoords(sheet, startRow, startCol + c, rowCount, 1).range.NumberFormat; } catch (ignore) {}
        prevColFormats.push(nf);
      }
    }
    return { prevFormat: prevFormat, prevColFormats: prevColFormats };
  }

  function restoreFormats(sheet, startRow, startCol, rowCount, colCount, wholeRange, entry) {
    if (entry.prevColFormats && entry.prevColFormats.length === colCount) {
      for (var c = 0; c < colCount; c++) {
        if (entry.prevColFormats[c] != null) {
          try { rangeByCoords(sheet, startRow, startCol + c, rowCount, 1).range.NumberFormat = entry.prevColFormats[c]; } catch (ignore) {}
        }
      }
    } else if (entry.prevFormat != null) {
      try { wholeRange.NumberFormat = entry.prevFormat; } catch (ignore) {}
    }
  }

  function inspectAndPrepare(host, target, matrix, options) {
    if (!matrix || !matrix.length || !matrix[0] || !matrix[0].length) {
      throw new Error("没有可写入的数据。");
    }
    var opts = options || {};
    var rowCount = matrix.length;
    var colCount = matrix[0].length;
    var ctx = findSheet(host, target.book, target.sheet);
    var startRow = Number(target.startRow) || 1;
    var startCol = Number(target.startCol) || 1;
    if (startRow < 1 || startRow + rowCount - 1 > MAX_ROW) {
      throw new Error("写入行范围超出表格最大行数（" + MAX_ROW + "）。");
    }
    if (startCol < 1 || startCol + colCount - 1 > MAX_COL) {
      throw new Error("写入列范围超出表格最大列数（" + MAX_COL + "）。");
    }
    var hit = rangeByCoords(ctx.sheet, startRow, startCol, rowCount, colCount);
    var range = hit.range;

    var prevValues = readRegionProp(ctx.sheet, "Value2", startRow, startCol, rowCount, colCount);
    var prevFormulas = null;
    try { prevFormulas = readRegionProp(ctx.sheet, "Formula", startRow, startCol, rowCount, colCount); } catch (ignore) {}
    if (!prevValues && !prevFormulas) {
      throw new Error("无法读取目标区域内容，为防覆盖已中止写入。");
    }
    if (!prevFormulas) prevFormulas = prevValues;

    if (!opts.allowNonEmpty) {
      var conflict = firstNonEmptyInfo(prevValues, prevFormulas, startRow, startCol);
      if (conflict) {
        throw new Error("目标区域 " + (ctx.sheet.Name ? ctx.sheet.Name + "!" : "") + conflict.coord +
          " 已有内容，已阻止覆盖。请改选右侧空白列。");
      }
    }

    var fmts = snapshotFormats(ctx.sheet, startRow, startCol, rowCount, colCount, range);

    return {
      ctx: ctx, range: range, address: hit.address,
      startRow: startRow, startCol: startCol, rowCount: rowCount, colCount: colCount,
      prevFormulas: prevFormulas, prevFormat: fmts.prevFormat, prevColFormats: fmts.prevColFormats,
      matrix: matrix, opts: opts
    };
  }

  function commitPrepared(prep) {
    if (!prep.opts.asFormula) {
      if (prep.opts.textFormat === true) {
        try { prep.range.NumberFormat = "@"; } catch (ignore) {}
      } else {
        var explicitCols = Array.isArray(prep.opts.textFormat) ? prep.opts.textFormat : null;
        if (prep.colCount === 1) {
          if ((explicitCols && explicitCols.indexOf(0) >= 0) || colNeedsTextProtection(prep.matrix, 0)) {
            try { prep.range.NumberFormat = "@"; } catch (ignore) {}
          }
        } else {
          for (var c = 0; c < prep.colCount; c++) {
            if ((explicitCols && explicitCols.indexOf(c) >= 0) || colNeedsTextProtection(prep.matrix, c)) {
              try {
                rangeByCoords(prep.ctx.sheet, prep.startRow, prep.startCol + c, prep.rowCount, 1).range.NumberFormat = "@";
              } catch (ignore) {}
            }
          }
        }
      }
    }
    writeRegionProp(prep.ctx.sheet, prep.opts.asFormula ? "Formula" : "Value2",
      prep.startRow, prep.startCol, prep.matrix);
    return {
      id: "u-" + Date.now() + "-" + (++seq),
      kind: "cells",
      label: prep.opts.label || "写入表格",
      book: String(prep.ctx.book.Name || ""),
      sheet: String(prep.ctx.sheet.Name || ""),
      startRow: prep.startRow,
      startCol: prep.startCol,
      rowCount: prep.rowCount,
      colCount: prep.colCount,
      address: prep.address,
      prevFormulas: prep.prevFormulas,
      prevFormat: prep.prevFormat,
      prevColFormats: prep.prevColFormats
    };
  }

  function writeMatrix(host, target, matrix, options) {
    var prep = inspectAndPrepare(host, target, matrix, options);
    var entry = commitPrepared(prep);
    pushRecord(entry);
    return {
      book: entry.book,
      sheet: entry.sheet,
      address: entry.address,
      label: (entry.sheet ? entry.sheet + "!" : "") + entry.address,
      rowCount: prep.rowCount,
      colCount: prep.colCount,
      undoId: entry.id
    };
  }

  // 原子批量写入：先校验所有目标区域均非空，再依次落表，合并为单条撤回记录（一次撤回全部还原）。
  function writeBatch(host, items, batchLabel) {
    if (!items || !items.length) throw new Error("没有可写入的目标。");
    var prepared = items.map(function (item) {
      return inspectAndPrepare(host, item.target, item.matrix, item.options);
    });
    // 检测批次内部同表坐标重叠
    for (var i = 0; i < prepared.length; i++) {
      for (var j = i + 1; j < prepared.length; j++) {
        var a = prepared[i], b = prepared[j];
        if (String(a.ctx.book.Name || "") === String(b.ctx.book.Name || "") &&
            String(a.ctx.sheet.Name || "") === String(b.ctx.sheet.Name || "")) {
          var rowOverlap = a.startRow <= b.startRow + b.rowCount - 1 && b.startRow <= a.startRow + a.rowCount - 1;
          var colOverlap = a.startCol <= b.startCol + b.colCount - 1 && b.startCol <= a.startCol + a.colCount - 1;
          if (rowOverlap && colOverlap) {
            throw new Error("同一工作表「" + a.ctx.sheet.Name + "」上的两个写入目标重叠（" + a.address + " 与 " + b.address + "），请改选空白列。");
          }
        }
      }
    }
    var entries = [];
    var results = [];
    try {
      prepared.forEach(function (prep) {
        var entry = commitPrepared(prep);
        entries.push(entry);
        results.push({
          book: entry.book, sheet: entry.sheet, address: entry.address,
          label: (entry.sheet ? entry.sheet + "!" : "") + entry.address,
          rowCount: prep.rowCount, colCount: prep.colCount
        });
      });
    } catch (e) {
      for (var k = entries.length - 1; k >= 0; k--) {
        try { restoreEntry(host, entries[k]); } catch (ignore) {}
      }
      throw e;
    }
    var batchEntry = {
      id: "ub-" + Date.now() + "-" + (++seq),
      kind: "batch",
      label: batchLabel || "批量写入表格",
      entries: entries
    };
    pushRecord(batchEntry);
    return { results: results, undoId: batchEntry.id };
  }

  function restoreEntry(host, entry) {
    if (entry.kind === "batch") {
      var labels = [];
      for (var k = entry.entries.length - 1; k >= 0; k--) {
        restoreEntry(host, entry.entries[k]);
        var sub = entry.entries[k];
        labels.unshift((sub.sheet ? sub.sheet + "!" : "") + sub.address);
      }
      return "已撤回：" + entry.label + "（" + labels.join("、") + "）";
    }
    var ctx = findSheet(host, entry.book, entry.sheet);
    var hit = rangeByCoords(ctx.sheet, entry.startRow, entry.startCol, entry.rowCount, entry.colCount);
    var range = hit.range;
    if (entry.kind === "cf") {
      if (range.FormatConditions && typeof range.FormatConditions.Count === "number") {
        var removed = 0;
        var targets = Array.isArray(entry.addedFormulas) ? entry.addedFormulas.slice() : null;
        if (targets && targets.length && typeof range.FormatConditions.Item === "function") {
          for (var j = range.FormatConditions.Count; j >= 1 && targets.length; j--) {
            try {
              var rule = range.FormatConditions.Item(j);
              var pos = rule && rule.Formula1 ? targets.indexOf(String(rule.Formula1)) : -1;
              if (pos >= 0 && typeof rule.Delete === "function") {
                rule.Delete();
                targets.splice(pos, 1);
                removed++;
              }
            } catch (ignore) {}
          }
        }
        if (removed === 0) {
          var toRemove = Math.min(entry.addedCount || 0, range.FormatConditions.Count);
          for (var i = 0; i < toRemove; i++) {
            try {
              var item = range.FormatConditions.Item(range.FormatConditions.Count);
              if (item && typeof item.Delete === "function") item.Delete();
            } catch (ignore) {}
          }
        }
      }
      return "已撤回：" + entry.label + "（" + (entry.sheet ? entry.sheet + "!" : "") + entry.address + "）";
    }
    restoreFormats(ctx.sheet, entry.startRow, entry.startCol, entry.rowCount, entry.colCount, range, entry);
    writeRegionProp(ctx.sheet, "Formula", entry.startRow, entry.startCol, entry.prevFormulas);
    return "已撤回：" + entry.label + "（" + (entry.sheet ? entry.sheet + "!" : "") + entry.address + "）";
  }

  function undoLast(host, onDone) {
    var stack = hubActive ? hubStack : localStack;
    if (stack.length) {
      var entry = stack.pop();
      try {
        var msg = restoreEntry(host, entry);
        notifyPopped(entry.id);
        if (onDone) onDone(true, msg);
        return msg;
      } catch (e) {
        stack.push(entry);
        if (onDone) onDone(false, e.message);
        throw e;
      }
    }
    if (!hubActive && root.BroadcastChannel && onDone) {
      var reqId = "req-" + Date.now() + "-" + (++seq);
      var ch, done = false, timer;
      try {
        ch = new root.BroadcastChannel(UNDO_CHANNEL);
      } catch (e) {
        onDone(false, "当前会话暂无可撤回的插件写入记录。");
        return "";
      }
      timer = typeof root.setTimeout === "function" ? root.setTimeout(function () {
        if (done) return;
        done = true;
        try { ch.close(); } catch (ignore) {}
        onDone(false, "当前会话暂无可撤回的插件写入记录。");
      }, 1500) : null;
      ch.onmessage = function (event) {
        var data = event.data || {};
        if (done || data.type !== "undo-result" || data.requestId !== reqId) return;
        done = true;
        if (timer && typeof root.clearTimeout === "function") root.clearTimeout(timer);
        try { ch.close(); } catch (ignore) {}
        onDone(!!data.ok, data.message || "");
      };
      ch.postMessage({ type: "undo-request", requestId: reqId });
      return "";
    }
    var emptyMsg = "当前会话暂无可撤回的插件写入记录。";
    if (onDone) onDone(false, emptyMsg);
    throw new Error(emptyMsg);
  }

  function startUndoHub(host) {
    hubActive = true;
    if (host) hubHost = host;
    if (!root.BroadcastChannel || hubChannel) return;
    try {
      hubChannel = new root.BroadcastChannel(UNDO_CHANNEL);
      hubChannel.onmessage = function (event) {
        var data = event.data || {};
        if (data.type === "push" && data.entry) {
          hubStack.push(data.entry);
          if (hubStack.length > MAX_UNDO) hubStack.shift();
          emitUndoChange();
        } else if (data.type === "popped" && data.id) {
          hubStack = hubStack.filter(function (item) { return item.id !== data.id; });
          emitUndoChange();
        } else if (data.type === "undo-request" && data.requestId) {
          if (!hubStack.length) {
            hubChannel.postMessage({
              type: "undo-result", requestId: data.requestId,
              ok: false, message: "当前会话暂无可撤回的插件写入记录。"
            });
            return;
          }
          var entry = hubStack.pop();
          try {
            var msg = restoreEntry(hubHost || root.wps, entry);
            emitUndoChange();
            try { hubChannel.postMessage({ type: "popped", id: entry.id }); } catch (ignore) {}
            hubChannel.postMessage({ type: "undo-result", requestId: data.requestId, ok: true, message: msg });
          } catch (e) {
            hubStack.push(entry);
            hubChannel.postMessage({ type: "undo-result", requestId: data.requestId, ok: false, message: e.message });
          }
        }
      };
    } catch (ignore) {}
  }

  function freezeSelectionFormulas(host, confirmFn) {
    var app = getApp(host);
    var range = app.Selection;
    var rowCount = range && range.Rows && Number(range.Rows.Count);
    var colCount = range && range.Columns && Number(range.Columns.Count);
    if (!rowCount || !colCount || (range.Areas && range.Areas.Count !== 1)) {
      throw new Error("请先选中一片连续单元格区域。");
    }
    if (rowCount * colCount > 50000) {
      throw new Error("单次最多固化 50,000 个单元格，请分批选择。");
    }
    var startRow = Number(range.Row) || 1;
    var startCol = Number(range.Column) || 1;
    var sheet = range.Worksheet;
    var book = (sheet && sheet.Parent) || app.ActiveWorkbook;
    var sheetName = sheet && sheet.Name ? String(sheet.Name) : "";
    var bookName = book && book.Name ? String(book.Name) : "";
    var address = colName(startCol) + startRow + ":" +
      colName(startCol + colCount - 1) + (startRow + rowCount - 1);

    var formulas = readMatrixProp(range, "Formula", rowCount, colCount);
    var values = readMatrixProp(range, "Value2", rowCount, colCount);
    if (!formulas || !values) throw new Error("无法读取当前选区公式。");

    var formulaCount = 0, nextMatrix = [], textProtectedCols = Object.create(null), r, c;
    for (r = 0; r < rowCount; r++) {
      var outRow = [];
      for (c = 0; c < colCount; c++) {
        var f = String(formulas[r][c] == null ? "" : formulas[r][c]);
        if (f.charAt(0) === "=") {
          formulaCount++;
          var frozenVal = values[r][c] == null ? "" : values[r][c];
          if (valueNeedsTextProtection(frozenVal)) textProtectedCols[c] = true;
          outRow.push(frozenVal);
        } else {
          outRow.push(values[r][c] == null ? "" : values[r][c]);
        }
      }
      nextMatrix.push(outRow);
    }
    if (!formulaCount) throw new Error("当前选区中没有公式单元格。");

    var ask = confirmFn || function (msg) { return typeof root.confirm === "function" ? root.confirm(msg) : true; };
    if (!ask("确认将 " + (sheetName ? sheetName + "!" : "") + address + " 中的 " + formulaCount +
        " 个公式单元格原地固化为纯值吗？（之后仍可点「撤回写入」恢复原公式）")) {
      return { cancelled: true };
    }

    var fmts = sheet ? snapshotFormats(sheet, startRow, startCol, rowCount, colCount, range) : { prevFormat: null, prevColFormats: null };
    var protectedIndices = Object.keys(textProtectedCols).map(Number);
    if (protectedIndices.length) {
      if (colCount === 1 || !sheet || typeof sheet.Range !== "function") {
        try { range.NumberFormat = "@"; } catch (ignore) {}
      } else {
        protectedIndices.forEach(function (colIdx) {
          try {
            rangeByCoords(sheet, startRow, startCol + colIdx, rowCount, 1).range.NumberFormat = "@";
          } catch (ignore) {}
        });
      }
    }
    if (sheet && typeof sheet.Range === "function" && rowCount > CHUNK_ROWS) {
      writeRegionProp(sheet, "Value2", startRow, startCol, nextMatrix);
    } else {
      assignRange(range, "Value2", nextMatrix);
    }

    pushRecord({
      id: "u-" + Date.now() + "-" + (++seq),
      kind: "cells",
      label: "公式转纯值（" + formulaCount + " 格）",
      book: bookName,
      sheet: sheetName,
      startRow: startRow,
      startCol: startCol,
      rowCount: rowCount,
      colCount: colCount,
      address: address,
      prevFormulas: formulas,
      prevFormat: fmts.prevFormat,
      prevColFormats: fmts.prevColFormats
    });
    return {
      cancelled: false,
      formulaCount: formulaCount,
      address: (sheetName ? sheetName + "!" : "") + address
    };
  }

  function applyExceptionHighlight(host) {
    var app = getApp(host);
    var range = app.Selection;
    var rowCount = range && range.Rows && Number(range.Rows.Count);
    var colCount = range && range.Columns && Number(range.Columns.Count);
    if (!rowCount || !colCount || (range.Areas && range.Areas.Count !== 1)) {
      throw new Error("请先选中需要标色的结果列或连续区域。");
    }
    if (!range.FormatConditions || typeof range.FormatConditions.Add !== "function") {
      throw new Error("当前 WPS 宿主不支持条件格式接口。");
    }
    var startRow = Number(range.Row) || 1;
    var startCol = Number(range.Column) || 1;
    var sheet = range.Worksheet;
    var book = (sheet && sheet.Parent) || app.ActiveWorkbook;
    var sheetName = sheet && sheet.Name ? String(sheet.Name) : "";
    var bookName = book && book.Name ? String(book.Name) : "";
    var address = colName(startCol) + startRow + ":" +
      colName(startCol + colCount - 1) + (startRow + rowCount - 1);
    var anchor = colName(startCol) + startRow;

    var xlExpression = (app.Enum && app.Enum.XlFormatConditionType && app.Enum.XlFormatConditionType.xlExpression) || 2;
    var specs = [
      {
        formula: "=OR(LEFT(" + anchor + ",3)=\"未找到\"," + anchor + "=\"仅A表\"," + anchor + "=\"缺项\")",
        bg: bgr(251, 234, 234),
        fg: bgr(168, 59, 42)
      },
      {
        formula: "=OR(LEFT(" + anchor + ",5)=\"多条待核实\",LEFT(" + anchor + ",4)=\"本表重复\",LEFT(" + anchor + ",4)=\"对方重复\")",
        bg: bgr(251, 242, 223),
        fg: bgr(138, 85, 18)
      },
      {
        formula: "=OR(" + anchor + "=\"有差异\"," + anchor + "=\"仅B表\")",
        bg: bgr(234, 241, 245),
        fg: bgr(54, 95, 115)
      }
    ];

    // 避免同一区域重复点击叠加重复规则
    var existing = Object.create(null);
    if (typeof range.FormatConditions.Count === "number" && typeof range.FormatConditions.Item === "function") {
      for (var i = 1; i <= range.FormatConditions.Count; i++) {
        try {
          var item = range.FormatConditions.Item(i);
          if (item && item.Formula1) existing[String(item.Formula1)] = true;
        } catch (ignore) {}
      }
    }

    var added = 0, addedFormulas = [];
    specs.forEach(function (spec) {
      if (existing[spec.formula]) return;
      var rule = range.FormatConditions.Add(xlExpression, undefined, spec.formula);
      if (rule) {
        try { rule.Interior.Color = spec.bg; } catch (ignore) {}
        try { rule.Font.Color = spec.fg; } catch (ignore) {}
        added++;
        addedFormulas.push(spec.formula);
      }
    });

    if (added > 0) {
      pushRecord({
        id: "u-" + Date.now() + "-" + (++seq),
        kind: "cf",
        label: "高亮异常结果",
        book: bookName,
        sheet: sheetName,
        startRow: startRow,
        startCol: startCol,
        rowCount: rowCount,
        colCount: colCount,
        address: address,
        addedCount: added,
        addedFormulas: addedFormulas
      });
    }
    return {
      addedCount: added,
      alreadyHighlighted: added === 0,
      address: (sheetName ? sheetName + "!" : "") + address
    };
  }

  function quickCleanWhitespace(host) {
    if (!root.TableInput || !root.TableClean) {
      throw new Error("缺少读取或清洗模块，无法执行一键去空白。");
    }
    var sel = root.TableInput.readDirtySelection(host, { singleColumn: true, maxRows: 10000 });
    var session = root.TableClean.createSession([], sel.rows, {
      startRow: sel.startRow,
      rules: ["invisible", "all_spaces"]
    });
    var stats = session.summary();
    if (!stats.applied) {
      return { changed: 0, total: sel.rowCount, address: "" };
    }
    var blank = findBlankColumn(host, {
      book: sel.book,
      sheet: sel.sheet,
      startRow: sel.startRow,
      endRow: sel.endRow,
      afterCol: sel.endCol,
      colCount: 1
    });
    var target = {
      book: blank.book,
      sheet: blank.sheet,
      startRow: sel.startRow,
      startCol: blank.startCol
    };
    var written = writeMatrix(host, target, session.outputRows(), {
      asFormula: false,
      label: "一键去空白"
    });
    return {
      changed: stats.applied,
      total: sel.rowCount,
      address: written.label
    };
  }

  function hasLocalUndo() {
    return (hubActive ? hubStack : localStack).length > 0;
  }

  function resetStacks() {
    localStack = [];
    hubStack = [];
    emitUndoChange();
  }

  root.TableWriter = {
    findBlankColumn: findBlankColumn,
    writeMatrix: writeMatrix,
    writeBatch: writeBatch,
    undoLast: undoLast,
    startUndoHub: startUndoHub,
    onUndoChange: onUndoChange,
    freezeSelectionFormulas: freezeSelectionFormulas,
    applyExceptionHighlight: applyExceptionHighlight,
    quickCleanWhitespace: quickCleanWhitespace,
    hasLocalUndo: hasLocalUndo,
    resetStacks: resetStacks,
    needsTextProtection: needsTextProtection
  };
})(typeof window !== "undefined" ? window : this);
