(function (root) {
  "use strict";
  function parse(text, width) {
    if (!text.trim()) return [];
    return text.replace(/\r\n?/g, "\n").replace(/\n$/, "").split("\n").map(function (line, i) {
      var row = line.split("\t");
      if (width && row.length !== width && line.trim()) {
        throw new Error("第 " + (i + 1) + " 行需要 " + width + " 列，请用制表符分隔。");
      }
      return row;
    });
  }
  // 识别列举式通知，保留原文偏移，避免重复出现的名称被合并。
  function extractNames(text, findKnown) {
    var items = [], depth = 0, start = 0, i, ch;
    function take(end) {
      var part = text.slice(start, end);
      var name = part.trim()
        .replace(/^(?:[（(]?\d+[）).、]|[-•●])\s*/, "")
        .replace(/^.*?(?:参会单位名单|参会单位|参加单位|出席单位|报名单位|受邀单位|有关单位|参加会议的单位|参会人员所在单位|参加会议的有|参会的有|参会名单|单位名单)(?:名单)?(?:如下|分别为|包括|有|为)?\s*[：:]?\s*/, "")
        .replace(/^(?:请|通知|邀请|以及|还有|包括|分别为|及)\s*/, "")
        .replace(/(?:等(?:相关)?单位|等)?(?:派员|派代表|按时|准时|参加会议|参加本次会议|参会|出席|到场|报到|于明天|于今日|于\d).*$/, "")
        .replace(/等(?:相关)?单位$/, "").trim();
      if (!name || /^(?:各单位|各部门|相关单位|会议通知|会议时间|会议地点|联系人|时间|地点|请于|务必|按时|准时|于\d|明天|今天|本次会议|本周|注意事项|如下|联系电话)/.test(name)) return;
      var offset = start + part.lastIndexOf(name);
      items.push({ name: name, start: offset, end: offset + name.length });
    }
    for (i = 0; i < text.length; i++) {
      ch = text.charAt(i);
      if (/[（(【]/.test(ch)) depth++;
      if (/[）)】]/.test(ch) && depth) depth--;
      if (ch === "\n" || (!depth && /[、，,。；;！!?？]/.test(ch))) {
        take(i);
        start = i + 1;
        depth = 0;
      }
    }
    take(text.length);
    if (!findKnown) return items;
    var terms = [], options = items.map(function (item) {
      var cuts = [], joiner = /以及|和|及|与/g, found;
      if (/[（(【]/.test(item.name) || item.name.length > 100) return cuts;
      while ((found = joiner.exec(item.name))) {
        var left = item.name.slice(0, found.index).trim();
        var right = item.name.slice(joiner.lastIndex).trim();
        if (left.length < 2 || right.length < 2) continue;
        terms.push(item.name, left, right);
        cuts.push({ left: left, right: right });
      }
      return cuts;
    });
    if (!terms.length) return items;
    var known = findKnown(terms), split = [];
    items.forEach(function (item, index) {
      var separated = !known[item.name] && options[index].some(function (cut) {
        if (!known[cut.left] || !known[cut.right]) return false;
        split.push({ name: cut.left, start: item.start, end: item.start + cut.left.length });
        split.push({ name: cut.right, start: item.end - cut.right.length, end: item.end });
        return true;
      });
      if (!separated) split.push(item);
    });
    return split;
  }

  function isNotice(text) {
    return !/\t/.test(text) && /[、，,。；;！!?？]|(?:单位|名单)(?:有|如下|包括|分别为|[：:])|(?:参会|参加会议|派员|出席)$/.test(text.trim());
  }

  function project(text, columns, hasHeader, label) {
    var rows = parse(text);
    if (!rows.length) return [];
    var width = rows[0].length;
    if (width < columns.length) throw new Error(label + "至少需要 " + columns.length + " 列。");
    columns.forEach(function (col, i) {
      if (!(col >= 0 && col < width)) throw new Error("请先选齐" + label + "的列。");
      if (columns.indexOf(col) !== i) throw new Error(label + "的各字段不能选择同一列。");
    });
    var start = hasHeader ? 1 : 0;
    return rows.slice(start).map(function (row, i) {
      if (row.length !== width && row.join("").trim()) {
        throw new Error(label + "第 " + (i + start + 1) + " 行与首行列数不一致，应为 " + width + " 列。");
      }
      return columns.map(function (col) { return row[col] || ""; });
    });
  }
  function rangeAddress(range) {
    var value = typeof range.Address === "function" ? range.Address(false, false) : range.Address;
    return typeof value === "string" ? value.replace(/\$/g, "") : "";
  }
  function normalizeMatrix(raw, rowCount, colCount) {
    if (rowCount === 1 && colCount === 1 && !Array.isArray(raw)) return [[raw]];
    if (rowCount === 1 && colCount > 1 && Array.isArray(raw) && !Array.isArray(raw[0]) && raw.length === colCount) {
      return [raw];
    }
    if (!Array.isArray(raw) || raw.length !== rowCount) return null;
    return raw;
  }
  // 解析从 WPS/Excel 剪贴板粘贴的含双引号换行单元格的 TSV 文本，专供数据清洗。
  function parseClipboardTsv(text) {
    if (!text || !text.trim()) return [];
    var src = String(text).replace(/^\ufeff/, "").replace(/\r\n?/g, "\n").replace(/\n$/, "");
    var rows = [], row = [], field = "", inQuotes = false, i, ch;
    for (i = 0; i < src.length; i++) {
      ch = src.charAt(i);
      if (inQuotes) {
        if (ch === "\"") {
          if (i + 1 < src.length && src.charAt(i + 1) === "\"") {
            field += "\"";
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          field += ch;
        }
      } else {
        if (ch === "\t") {
          row.push(field);
          field = "";
        } else if (ch === "\n") {
          row.push(field);
          rows.push(row);
          row = [];
          field = "";
        } else if (ch === "\"" && !field) {
          inQuotes = true;
        } else {
          field += ch;
        }
      }
    }
    row.push(field);
    rows.push(row);
    return rows;
  }
  function readSelection(host, minimum, single, details, capture, application) {
    if (!host) throw new Error("请在 WPS 表格中读取选区，或直接粘贴数据。");
    var app = application || (host.EtApplication ? host.EtApplication() : host.Application);
    var range = app.Selection;
    if (application && range && range.Worksheet && range.Worksheet.Parent && app.ActiveWorkbook &&
        range.Worksheet.Parent.Name !== app.ActiveWorkbook.Name) {
      throw new Error("选区与目标工作簿不一致，请重新框选。");
    }
    var width = range && range.Columns && range.Columns.Count;
    if (!width || width < minimum ||
        (range.Areas && range.Areas.Count !== 1)) {
      throw new Error("请连续选中至少 " + minimum + " 列数据。");
    }
    if (single && width !== 1) throw new Error("请只选一列内容。");
    if (range.Rows.Count > 10000) throw new Error("请分批选择，每次最多 10000 行。");
    var rows = normalizeMatrix(range.Value2, range.Rows.Count, width);
    if (!rows) throw new Error("无法读取选区，请复制后粘贴。");
    var lines = rows.map(function (row) {
      if (!Array.isArray(row) || row.length !== width) throw new Error("选区格式有误，请复制后粘贴。");
      return row.map(function (cell) {
        var text = cell == null ? "" : String(cell);
        if (/[\t\r\n]/.test(text)) throw new Error("暂不支持含换行或制表符的单元格，请先用「数据清洗」处理。");
        return text;
      }).join("\t");
    });
    if (!single && !details) return lines.join("\n");
    var address = "", sheet = "", row = 0, col = 0, bookName = "";
    try {
      row = Number(range.Row) || 0;
      col = Number(range.Column) || 0;
      address = rangeAddress(range);
      sheet = range.Worksheet && range.Worksheet.Name;
      var book = (range.Worksheet && range.Worksheet.Parent) || app.ActiveWorkbook;
      if (book && book.Name) bookName = String(book.Name);
    } catch (ignore) {}
    if (capture) {
      capture.address = address;
      capture.book = bookName;
      capture.sheet = sheet || "";
      capture.startCol = col;
      capture.endCol = col ? col + width - 1 : 0;
      capture.startRow = row;
      capture.endRow = row ? row + lines.length - 1 : 0;
    }
    if (capture && sheet) {
      try {
        var wb = range.Worksheet.Parent || app.ActiveWorkbook;
        if (wb && wb.Name) capture.origin = JSON.stringify([String(wb.FullName || wb.Name), String(sheet)]);
      } catch (ignore) {}
    }
    if (capture && address) {
      try {
        var source = range.Worksheet;
        if (source && typeof source.Activate === "function" && typeof range.Select === "function") {
          capture.locate = function () {
            if (rangeAddress(range) !== address || source.Name !== sheet ||
                source.Activate() === false || range.Select() === false) {
              throw new Error("原区域已变化或无法选中。");
            }
          };
        }
      } catch (ignore) {}
    }
    return {
      values: lines, start: row, col: col, book: bookName, sheet: sheet || "",
      label: (sheet ? sheet + "!" : "") + (address || lines.length + " 行")
    };
  }

  // 检测用户点击整列列标（如 A:A 含 65536/1048576 行），自动收敛到工作表 UsedRange 末行，防写入百万行卡死。
  function trimWholeColumnRange(range, startRow, endRow) {
    var rowCount = endRow - startRow + 1;
    if (startRow !== 1 || rowCount < 65536) {
      return { endRow: endRow, rowCount: rowCount, trimmed: false };
    }
    try {
      var used = range.Worksheet && range.Worksheet.UsedRange;
      var uStart = used && Number(used.Row);
      var uRows = used && used.Rows && Number(used.Rows.Count);
      if (uStart >= 1 && uRows > 0) {
        var uEnd = uStart + uRows - 1;
        if (uEnd < endRow) {
          var nextEnd = Math.max(startRow, uEnd);
          return { endRow: nextEnd, rowCount: nextEnd - startRow + 1, trimmed: true };
        }
      }
    } catch (ignore) {}
    throw new Error("检测到整列选区，请框选含数据的具体行范围（如 A1:A500），不要直接点击整列列标。");
  }

  // 读取选区精确地址与少量预览样本（最多 6 行），不拉取整张大表全量数据，供公式工具使用。
  function captureRangeRef(host, options) {
    if (!host) throw new Error("请在 WPS 表格中先框选单元格区域。");
    var opts = options || {};
    var app = opts.source ? activateSource(host, opts.source) :
      (host.EtApplication ? host.EtApplication() : host.Application);
    var range = app && app.Selection;
    if (opts.source && range && range.Worksheet && range.Worksheet.Parent && app.ActiveWorkbook &&
        range.Worksheet.Parent.Name !== app.ActiveWorkbook.Name) {
      throw new Error("选区与固定窗口工作簿不一致，请重新框选。");
    }
    var rowCount = range && range.Rows && Number(range.Rows.Count);
    var colCount = range && range.Columns && Number(range.Columns.Count);
    if (!rowCount || !colCount || (range.Areas && range.Areas.Count !== 1)) {
      throw new Error("请选中一块连续的单元格区域。");
    }
    if (opts.singleColumn && colCount !== 1) {
      throw new Error("请只选中单列区域（当前选中了 " + colCount + " 列）。");
    }
    if (opts.minCols && colCount < opts.minCols) {
      throw new Error("请至少选中 " + opts.minCols + " 列区域。");
    }
    var startRow = Number(range.Row) || 1;
    var startCol = Number(range.Column) || 1;
    var rawEndRow = startRow + rowCount - 1;
    var trimmedInfo = trimWholeColumnRange(range, startRow, rawEndRow);
    var endRow = trimmedInfo.endRow;
    rowCount = trimmedInfo.rowCount;
    var endCol = startCol + colCount - 1;
    var sheet = "", book = "", address = "";
    try {
      address = trimmedInfo.trimmed && root.TableFormula ?
        (root.TableFormula.colName(startCol) + startRow + ":" + root.TableFormula.colName(endCol) + endRow) :
        rangeAddress(range);
      sheet = range.Worksheet && range.Worksheet.Name ? String(range.Worksheet.Name) : "";
      var wb = (range.Worksheet && range.Worksheet.Parent) || app.ActiveWorkbook;
      if (wb && wb.Name) book = String(wb.Name);
    } catch (ignore) {}
    if (!address && root.TableFormula) {
      address = root.TableFormula.colName(startCol) + startRow + ":" +
        root.TableFormula.colName(endCol) + endRow;
    }

    // 只读取前 sampleLimit 行，突破 1 万行限制。
    var sampleLimit = Math.min(rowCount, Number(opts.sampleLimit) || 6);
    var samples = [];
    try {
      var sampleRange = range;
      var readCount = trimmedInfo.trimmed ? sampleLimit : (sampleLimit < rowCount ? sampleLimit : rowCount);
      if ((sampleLimit < rowCount || trimmedInfo.trimmed) && range.Worksheet && typeof range.Worksheet.Range === "function" &&
          root.TableFormula) {
        var sAddr = root.TableFormula.colName(startCol) + startRow + ":" +
          root.TableFormula.colName(endCol) + (startRow + sampleLimit - 1);
        sampleRange = range.Worksheet.Range(sAddr);
      } else if ((sampleLimit < rowCount || trimmedInfo.trimmed) && typeof range.Resize === "function") {
        sampleRange = range.Resize(sampleLimit, colCount);
      }
      var raw = normalizeMatrix(sampleRange.Value2, readCount, colCount);
      if (raw) {
        samples = raw.slice(0, sampleLimit).map(function (row) {
          return row.map(function (cell) { return cell == null ? "" : String(cell); });
        });
      }
    } catch (ignore) {}

    return {
      book: book,
      sheet: sheet,
      startRow: startRow,
      endRow: endRow,
      startCol: startCol,
      endCol: endCol,
      rowCount: rowCount,
      colCount: colCount,
      trimmedWholeColumn: trimmedInfo.trimmed,
      address: address,
      label: (book ? book + " · " : "") + (sheet ? sheet + "!" : "") + address,
      samples: samples
    };
  }

  // 专供「数据清洗」与「一键去空白」：允许单元格内含换行或制表符。
  function readDirtySelection(host, options) {
    if (!host) throw new Error("请在 WPS 表格中读取选区，或直接粘贴数据。");
    var opts = options || {};
    var app = opts.source ? activateSource(host, opts.source) :
      (host.EtApplication ? host.EtApplication() : host.Application);
    var range = app && app.Selection;
    if (opts.source && range && range.Worksheet && range.Worksheet.Parent && app.ActiveWorkbook &&
        range.Worksheet.Parent.Name !== app.ActiveWorkbook.Name) {
      throw new Error("选区与固定窗口工作簿不一致，请重新框选。");
    }
    var rowCount = range && range.Rows && Number(range.Rows.Count);
    var colCount = range && range.Columns && Number(range.Columns.Count);
    if (!rowCount || !colCount || (range.Areas && range.Areas.Count !== 1)) {
      throw new Error("请先在表格中选中一块连续区域。");
    }
    if (opts.singleColumn && colCount !== 1) {
      throw new Error("请只选中单列区域。");
    }
    var startRow = Number(range.Row) || 1;
    var startCol = Number(range.Column) || 1;
    var rawEndRow = startRow + rowCount - 1;
    var trimmedInfo = trimWholeColumnRange(range, startRow, rawEndRow);
    var endRow = trimmedInfo.endRow;
    rowCount = trimmedInfo.rowCount;
    var endCol = startCol + colCount - 1;
    var limit = Number(opts.maxRows) || 10000;
    if (rowCount > limit) throw new Error("请分批选择，每次最多 " + limit + " 行。");
    var readRange = range;
    if (trimmedInfo.trimmed && range.Worksheet && typeof range.Worksheet.Range === "function" && root.TableFormula) {
      readRange = range.Worksheet.Range(
        root.TableFormula.colName(startCol) + startRow + ":" + root.TableFormula.colName(endCol) + endRow
      );
    } else if (trimmedInfo.trimmed && typeof range.Resize === "function") {
      readRange = range.Resize(rowCount, colCount);
    }
    var raw = normalizeMatrix(readRange.Value2, rowCount, colCount);
    if (!raw) throw new Error("无法读取选区内容，请复制后粘贴。");
    var rows = raw.map(function (row) {
      if (!Array.isArray(row) || row.length !== colCount) throw new Error("选区格式有误，请重新框选。");
      return row.map(function (cell) { return cell == null ? "" : String(cell); });
    });
    var sheet = "", book = "", address = "";
    try {
      address = trimmedInfo.trimmed && root.TableFormula ?
        (root.TableFormula.colName(startCol) + startRow + ":" + root.TableFormula.colName(endCol) + endRow) :
        rangeAddress(range);
      sheet = range.Worksheet && range.Worksheet.Name ? String(range.Worksheet.Name) : "";
      var wb = (range.Worksheet && range.Worksheet.Parent) || app.ActiveWorkbook;
      if (wb && wb.Name) book = String(wb.Name);
    } catch (ignore) {}
    return {
      book: book,
      sheet: sheet,
      startRow: startRow,
      endRow: endRow,
      startCol: startCol,
      endCol: endCol,
      rowCount: rowCount,
      colCount: colCount,
      trimmedWholeColumn: trimmedInfo.trimmed,
      address: address,
      label: (sheet ? sheet + "!" : "") + (address || rowCount + " 行"),
      rows: rows
    };
  }

  function appendColumn(base, next) {
    if (!base || !base.origin || base.origin !== next.origin) {
      throw new Error("请先读取本栏数据，再从同一工作簿的同一工作表追加列。");
    }
    var a = base.data, b = next.data;
    if (!a.start || a.start !== b.start || a.values.length !== b.values.length) {
      throw new Error("起止行不一致或无法确认，请重新选择与原区域相同的行范围。");
    }
    if (b.values.some(function (line) { return line.indexOf("\t") >= 0; })) {
      throw new Error("每次只能追加一列，请重新框选。");
    }
    return { origin: base.origin, locate: null, data: {
      start: a.start, label: a.label + "、" + b.label,
      values: a.values.map(function (line, i) { return line + "\t" + b.values[i]; })
    } };
  }
  function checkColumns(columns, label) {
    var anchor, used = Object.create(null);
    columns.forEach(function (column, i) {
      if (!column) throw new Error(label + "第 " + (i + 1) + " 列尚未选择，请读取或粘贴。");
      if (column.data.values.length !== columns[0].data.values.length) {
        throw new Error(label + "第 " + (i + 1) + " 列行数不一致，请选择相同的行范围。");
      }
      if (column.pasted) return;
      if (anchor && (!anchor.origin || anchor.origin !== column.origin || !anchor.data.start ||
          anchor.data.start !== column.data.start)) {
        throw new Error(label + "请从同一工作表选择起止行相同的列。可清空原列后重新选择。");
      }
      if (column.address && used[column.address]) throw new Error(label + "重复选择了 " + column.address + "，请改选其他列。");
      if (column.address) used[column.address] = true;
      anchor = column;
    });
  }
  function projectColumns(columns, header, label) {
    checkColumns(columns, label);
    var start = header ? 1 : 0;
    if (columns[0].data.values.length <= start) throw new Error(label + "没有数据行，请检查首行表头设置。");
    return columns[0].data.values.slice(start).map(function (_, i) {
      return columns.map(function (column) { return column.data.values[i + start]; });
    });
  }
  function captureSelection(host, minimum, single) {
    var capture = { locate: null };
    capture.data = readSelection(host, minimum, single, true, capture);
    return capture;
  }
  function windowSources(host) {
    var app = host.EtApplication ? host.EtApplication() : host.Application;
    var windows = app.Windows, sources = [];
    if (!windows || typeof windows.Item !== "function") return sources;
    for (var i = 1; i <= windows.Count; i++) {
      try {
        var win = windows.Item(i);
        if (win.Visible && win.Caption) sources.push({ title: String(win.Caption), window: win });
      } catch (ignore) {}
    }
    return sources;
  }
  function activateSource(host, source) {
    var app = host.EtApplication ? host.EtApplication() : host.Application;
    var win = source.window;
    var matches = windowSources(host).filter(function (item) { return item.title === source.title; });
    if (matches.length !== 1 || !win.Visible || win.Caption !== source.title ||
        win.Activate() === false || (app.ActiveWindow || app.Windows.Item(1)).Caption !== source.title) {
      throw new Error("无法确认固定窗口，请重新选择来源或粘贴。");
    }
    return app;
  }
  function captureWindow(host, source, minimum, single) {
    var app = activateSource(host, source);
    var capture = { locate: null };
    capture.data = readSelection(host, minimum, single, true, capture, app);
    capture.data.label = source.title + " · " + capture.data.label;
    var locate = capture.locate;
    if (locate) capture.locate = function () {
      activateSource(host, source);
      locate();
    };
    return capture;
  }
  function asText(value) {
    var text = value == null ? "" : String(value);
    return /^[\s\u200b]*[=+@"-]/.test(text) ? "'" + text : text;
  }
  function parseCsv(text) {
    if (!text) return [];
    var clean = String(text).replace(/^\ufeff/, "").replace(/\r\n?/g, "\n").replace(/\n$/, "");
    if (!clean.trim()) return [];
    var lines = clean.split("\n"), rows = [], i;
    for (i = 0; i < lines.length; i++) {
      var line = lines[i], row = [], field = "", inQuotes = false, j, ch;
      for (j = 0; j < line.length; j++) {
        ch = line.charAt(j);
        if (inQuotes) {
          if (ch === "\"") {
            if (j + 1 < line.length && line.charAt(j + 1) === "\"") {
              field += "\"";
              j++;
            } else {
              inQuotes = false;
            }
          } else {
            field += ch;
          }
        } else {
          if (ch === ",") {
            row.push(field);
            field = "";
          } else if (ch === "\"" && !field) {
            inQuotes = true;
          } else {
            field += ch;
          }
        }
      }
      if (inQuotes) {
        throw new Error("CSV 第 " + (i + 1) + " 行存在未闭合引号或单元格内换行，暂不支持。");
      }
      row.push(field);
      rows.push(row);
    }
    return rows;
  }
  function parseDelimited(text, isCsv) {
    return isCsv ? parseCsv(text) : parse(text);
  }
  function workbookSheets(host) {
    if (!host) throw new Error("请在 WPS 表格中读取工作表。");
    var app = host.EtApplication ? host.EtApplication() : host.Application;
    var book = app && app.ActiveWorkbook;
    var sheets = book && book.Worksheets;
    if (!book || !sheets || typeof sheets.Item !== "function") {
      throw new Error("未检测到活动工作簿，请先打开表格文件。");
    }
    var list = [], i;
    for (i = 1; i <= sheets.Count; i++) {
      try {
        var ws = sheets.Item(i);
        if (ws && ws.Name) list.push(String(ws.Name));
      } catch (ignore) {}
    }
    return { book: String(book.Name || "当前工作簿"), sheets: list };
  }
  function selection(host, minimum) { return readSelection(host, minimum, false); }
  function listColumn(host, minimum) { return readSelection(host, minimum, false, true); }
  function nameColumn(host) { return readSelection(host, 1, true); }
  root.TableInput = {
    windowSources: windowSources, activateSource: activateSource, captureWindow: captureWindow,
    parse: parse, parseCsv: parseCsv, parseDelimited: parseDelimited, parseClipboardTsv: parseClipboardTsv, asText: asText,
    checkColumns: checkColumns, projectColumns: projectColumns,
    project: project, appendColumn: appendColumn, rangeAddress: rangeAddress, captureSelection: captureSelection,
    captureRangeRef: captureRangeRef, readDirtySelection: readDirtySelection,
    selection: selection, listColumn: listColumn, nameColumn: nameColumn,
    workbookSheets: workbookSheets,
    isNotice: isNotice, extractNames: extractNames
  };
})(typeof window !== "undefined" ? window : this);
