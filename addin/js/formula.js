(function (root) {
  "use strict";

  var MAX_ROW = 1048576;
  var MAX_COL = 16384;

  function colName(index) {
    var num = Math.floor(Number(index) || 0), out = "";
    if (num < 1) throw new Error("列号必须为正整数。");
    if (num > MAX_COL) throw new Error("列号超出表格最大列数（16384）。");
    while (num > 0) {
      var rem = (num - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      num = Math.floor((num - 1) / 26);
    }
    return out;
  }

  function colIndex(letters) {
    var clean = String(letters == null ? "" : letters).replace(/\$/g, "").trim().toUpperCase();
    if (!/^[A-Z]{1,3}$/.test(clean)) throw new Error("无效列标：「" + letters + "」。");
    var n = 0, i;
    for (i = 0; i < clean.length; i++) n = n * 26 + (clean.charCodeAt(i) - 64);
    if (n > MAX_COL) throw new Error("列标超出表格范围：「" + letters + "」。");
    return n;
  }

  function excelString(text) {
    var s = String(text == null ? "" : text);
    if (/[\r\n]/.test(s)) {
      return s.replace(/\r\n?/g, "\n").split("\n").map(function (part) {
        return "\"" + part.replace(/"/g, "\"\"") + "\"";
      }).join("&CHAR(10)&");
    }
    return "\"" + s.replace(/"/g, "\"\"") + "\"";
  }

  function escapeFormulaHeader(text) {
    var s = String(text == null ? "" : text);
    return /^[\s\u200b]*=/.test(s) ? "'" + s : s;
  }

  function needsQuotes(sheet) {
    if (!sheet) return false;
    if (/^\s|\s$/.test(sheet)) return true;
    if (/^(?:TRUE|FALSE)$/i.test(sheet)) return true;
    if (/^[A-Za-z]{1,3}\d+$/.test(sheet) || /^[Rr]\d*(?:[Cc]\d*)?$/.test(sheet) || /^[Cc]\d*$/.test(sheet)) return true;
    if (/^\d/.test(sheet)) return true;
    return !/^[A-Za-z_\u4e00-\u9fa5][A-Za-z0-9_.\u4e00-\u9fa5]*$/.test(sheet);
  }

  function quoteSheet(sheet, book) {
    var rawS = String(sheet == null ? "" : sheet);
    var rawB = String(book == null ? "" : book);
    var s = rawS.trim() ? rawS : "";
    var b = rawB.trim() ? rawB : "";
    if (!s && !b) return "";
    if (b) {
      var inner = "[" + b + "]" + (s || "Sheet1");
      return "'" + inner.replace(/'/g, "''") + "'!";
    }
    if (needsQuotes(s)) return "'" + s.replace(/'/g, "''") + "'!";
    return s + "!";
  }

  function isCrossBook(bookA, bookB) {
    var a = String(bookA == null ? "" : bookA);
    var b = String(bookB == null ? "" : bookB);
    return !!(a.trim() && b.trim() && a !== b);
  }

  function sameSheet(bookA, sheetA, bookB, sheetB) {
    if (isCrossBook(bookA, bookB)) return false;
    var a = String(sheetA == null ? "" : sheetA);
    var b = String(sheetB == null ? "" : sheetB);
    if (!a.trim() || !b.trim()) return a.trim() === b.trim();
    return a === b;
  }

  function parseCellAddress(text) {
    var raw = String(text == null ? "" : text).trim();
    var sheet = "", book = "", rest = raw;
    var bang = raw.lastIndexOf("!");
    if (bang >= 0) {
      var prefix = raw.slice(0, bang).trim();
      rest = raw.slice(bang + 1).trim();
      if (prefix.charAt(0) === "'" && prefix.charAt(prefix.length - 1) === "'") {
        prefix = prefix.slice(1, -1).replace(/''/g, "'");
      }
      var bm = /^\[([^\]]+)\](.*)$/.exec(prefix);
      if (bm) {
        book = bm[1];
        sheet = bm[2];
      } else {
        sheet = prefix;
      }
    }
    var m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(rest);
    if (!m) throw new Error("单元格地址格式无效：「" + raw + "」（示例：E2 或 表1!E2）。");
    var row = Number(m[2]);
    if (row < 1 || row > MAX_ROW) throw new Error("行号超出表格范围（1–" + MAX_ROW + "）：「" + raw + "」。");
    return { book: book, sheet: sheet, col: colIndex(m[1]), row: row };
  }

  function parseRangeAddress(text) {
    var raw = String(text == null ? "" : text).trim();
    var sheet = "", book = "", rest = raw;
    var bang = raw.lastIndexOf("!");
    if (bang >= 0) {
      var prefix = raw.slice(0, bang).trim();
      rest = raw.slice(bang + 1).trim();
      if (prefix.charAt(0) === "'" && prefix.charAt(prefix.length - 1) === "'") {
        prefix = prefix.slice(1, -1).replace(/''/g, "'");
      }
      var bm = /^\[([^\]]+)\](.*)$/.exec(prefix);
      if (bm) {
        book = bm[1];
        sheet = bm[2];
      } else {
        sheet = prefix;
      }
    }
    var parts = rest.split(":");
    var left = parts[0].trim();
    var right = (parts[1] || parts[0]).trim();
    var whole = /^\$?([A-Za-z]{1,3})$/.exec(left);
    if (whole) {
      var wholeRight = /^\$?([A-Za-z]{1,3})$/.exec(right);
      if (!wholeRight) throw new Error("区域格式无效：「" + raw + "」。");
      var wc1 = colIndex(whole[1]), wc2 = colIndex(wholeRight[1]);
      return {
        book: book, sheet: sheet,
        startCol: Math.min(wc1, wc2), endCol: Math.max(wc1, wc2),
        startRow: 1, endRow: 0, wholeColumn: true
      };
    }
    var m1 = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(left);
    var m2 = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(right);
    if (!m1 || !m2) throw new Error("区域地址格式无效：「" + raw + "」（示例：A2:A100 或 通讯录!A2:C200）。");
    var c1 = colIndex(m1[1]), c2 = colIndex(m2[1]);
    var r1 = Number(m1[2]), r2 = Number(m2[2]);
    if (r1 < 1 || r2 < 1 || r1 > MAX_ROW || r2 > MAX_ROW) {
      throw new Error("行号超出表格范围（1–" + MAX_ROW + "）：「" + raw + "」。");
    }
    return {
      book: book, sheet: sheet,
      startCol: Math.min(c1, c2), endCol: Math.max(c1, c2),
      startRow: Math.min(r1, r2), endRow: Math.max(r1, r2),
      wholeColumn: false
    };
  }

  function buildRangeRef(ref, options) {
    var opts = options || {};
    var rangeMode = opts.rangeMode || "locked";
    var extendRows = Number(opts.extendRows);
    if (!(extendRows > 0)) extendRows = 500;
    var col = typeof ref.col === "number" ? colName(ref.col) : colName(colIndex(ref.col));
    var prefix = opts.sameSheet ? "" : quoteSheet(ref.sheet, opts.crossBook ? ref.book : "");
    if (rangeMode === "whole") {
      return prefix + "$" + col + ":$" + col;
    }
    var startRow = Number(ref.startRow) || 1;
    var endRow = Number(ref.endRow) || startRow;
    if (startRow < 1 || startRow > MAX_ROW || endRow < startRow || endRow > MAX_ROW) {
      throw new Error("引用起止行超出表格范围（1–" + MAX_ROW + "）。");
    }
    if (rangeMode === "extend") endRow = Math.min(MAX_ROW, endRow + extendRows);
    return prefix + "$" + col + "$" + startRow + ":$" + col + "$" + endRow;
  }

  function blankTestExpr(cells) {
    if (cells.length === 1) return cells[0] + "=\"\"";
    return "OR(" + cells.map(function (c) { return c + "=\"\""; }).join(",") + ")";
  }

  // 文本安全相等比较：(range&""=cell&"")。
  // 同时规避 Excel/WPS 的五大坑：18 位身份证截断、前导零 "001"="1"、* ? 通配符、空白扩展行与数字 0 误匹配、文本数字混存不命中。
  function textEqProduct(cells, ranges) {
    if (cells.length === 1) {
      return "((" + ranges[0] + "&\"\")=(" + cells[0] + "&\"\"))*1";
    }
    return cells.map(function (c, i) {
      return "((" + ranges[i] + "&\"\")=(" + c + "&\"\"))";
    }).join("*");
  }

  // 有限范围统一使用 SUMPRODUCT（兼容全版本、关闭跨簿不报 #VALUE!、防 18 位号截断与通配符）。
  // 仅整列引用（同工作簿）时回退 COUNTIF/COUNTIFS 避免扫描百万行。
  function countExpr(cells, ranges, crossBook, rangeMode) {
    if (rangeMode === "whole" && !crossBook) {
      if (cells.length === 1) return "COUNTIF(" + ranges[0] + "," + cells[0] + ")";
      var args = [];
      cells.forEach(function (c, i) { args.push(ranges[i], c); });
      return "COUNTIFS(" + args.join(",") + ")";
    }
    return "SUMPRODUCT(" + textEqProduct(cells, ranges) + ")";
  }

  function buildSingleCellRef(ref, options) {
    var opts = options || {};
    var col = typeof ref.col === "number" ? colName(ref.col) : colName(colIndex(ref.col));
    var prefix = opts.sameSheet ? "" : quoteSheet(ref.sheet, opts.crossBook ? ref.book : "");
    var row = Number(ref.startRow) || 1;
    return prefix + "$" + col + "$" + row;
  }

  function rawLookupExpr(cells, srcRanges, retRange, rangeMode, singleCellRef) {
    if (singleCellRef) return singleCellRef;
    if (cells.length === 1 && rangeMode === "whole") {
      // 同工作簿整列单条件配合 COUNTIF：回退匹配文本/数值混存，避免 COUNTIF 命中而 MATCH 报 #N/A。
      var c0 = cells[0], r0 = srcRanges[0];
      return "INDEX(" + retRange + ",IFERROR(MATCH(" + c0 + "," + r0 + ",0),IFERROR(MATCH(" + c0 + "&\"\"," + r0 + ",0),MATCH(VALUE(" + c0 + ")," + r0 + ",0))))";
    }
    return "INDEX(" + retRange + ",MATCH(1,INDEX(" + textEqProduct(cells, srcRanges) + ",0),0))";
  }

  function blankSafeExpr(expr) {
    return "IF(" + expr + "=\"\",\"\"," + expr + ")";
  }

  function xlookupExpr(cells, srcRanges, retRange, notFoundLit) {
    if (cells.length === 1) {
      return "XLOOKUP(" + cells[0] + "," + srcRanges[0] + "," + retRange + "," + notFoundLit + ")";
    }
    // 使用不可见单元分隔符 CHAR(31) 拼接多条件，杜绝字段值含竖线 "|" 等常见符号时串值误配。
    var keyJoined = cells.join("&CHAR(31)&");
    var rangeJoined = srcRanges.join("&CHAR(31)&");
    return "XLOOKUP(" + keyJoined + "," + rangeJoined + "," + retRange + "," + notFoundLit + ")";
  }

  function buildLookupFormulas(config) {
    var cfg = config || {};
    var conditions = cfg.conditions || [];
    var returns = cfg.returns || [];
    if (!conditions.length) throw new Error("请至少配置 1 对匹配条件列。");
    if (!returns.length) throw new Error("请至少选择 1 个需要带回的返回列。");

    var targetStart = Number(cfg.targetStartRow) || 2;
    var targetEnd = Number(cfg.targetEndRow) || targetStart;
    if (targetStart < 1 || targetEnd < targetStart || targetEnd > MAX_ROW) {
      throw new Error("待查区域起止行无效，请检查选区范围。");
    }

    var srcAnchor = conditions[0];
    var srcBook = srcAnchor.sourceBook || "";
    var srcSheet = srcAnchor.sourceSheet || "";
    var srcStart = Number(srcAnchor.sourceStartRow) || 2;
    var srcEnd = Number(srcAnchor.sourceEndRow) || srcStart;
    if (srcStart < 1 || srcEnd < srcStart || srcEnd > MAX_ROW) {
      throw new Error("来源区域起止行无效，请检查选区范围。");
    }

    var usedTargetCols = Object.create(null);
    var usedSourceCols = Object.create(null);
    conditions.forEach(function (cond, idx) {
      var tc = Number(cond.targetCol), sc = Number(cond.sourceCol);
      if (!(tc >= 1)) throw new Error("第 " + (idx + 1) + " 项匹配条件缺少待查列。");
      if (!(sc >= 1)) throw new Error("第 " + (idx + 1) + " 项匹配条件缺少来源列。");
      if (usedTargetCols[tc]) throw new Error("待查条件列重复选择了 " + colName(tc) + " 列，请修改。");
      if (usedSourceCols[sc]) throw new Error("来源条件列重复选择了 " + colName(sc) + " 列，请修改。");
      usedTargetCols[tc] = true;
      usedSourceCols[sc] = true;
      if ((cond.sourceBook || "") !== srcBook || (cond.sourceSheet || "") !== srcSheet ||
          Number(cond.sourceStartRow) !== srcStart || Number(cond.sourceEndRow) !== srcEnd) {
        throw new Error("第 " + (idx + 1) + " 项来源条件与第 1 项来源工作表或起止行不一致，请从同一张来源表选取相同行范围。");
      }
    });

    returns.forEach(function (ret, idx) {
      var rc = Number(ret.sourceCol);
      if (!(rc >= 1)) throw new Error("第 " + (idx + 1) + " 个返回列尚未选择。");
      if ((ret.sourceBook || "") !== srcBook || (ret.sourceSheet || "") !== srcSheet ||
          Number(ret.sourceStartRow) !== srcStart || Number(ret.sourceEndRow) !== srcEnd) {
        throw new Error("返回列「" + (ret.outputHeader || ret.sourceHeader || ("第 " + (idx + 1) + " 列")) +
          "」与来源条件列的工作表或起止行不一致，请从同一张来源表选取相同行范围。");
      }
    });

    var mode = cfg.mode === "simple" ? "simple" : "safe";
    var rangeMode = cfg.rangeMode === "whole" ? "whole" : cfg.rangeMode === "extend" ? "extend" : "locked";
    var extendRows = Number(cfg.extendRows) > 0 ? Math.floor(Number(cfg.extendRows)) : 500;
    var crossBook = isCrossBook(cfg.targetBook, srcBook);
    var isSameSheet = sameSheet(cfg.targetBook, cfg.targetSheet, srcBook, srcSheet);

    var missingLit = excelString(cfg.missingText != null ? cfg.missingText : "");
    var notFoundLit = excelString(cfg.notFoundText != null ? cfg.notFoundText : "未找到");
    var dupPrefix = String(cfg.dupPrefix || "多条待核实");

    var warnings = [];
    if (crossBook && rangeMode === "whole") {
      warnings.push("跨工作簿公式不建议整列引用：关闭来源工作簿时整列计算容易卡顿，建议改用「锁定范围」或「预留扩展行」。");
    } else if (rangeMode === "whole") {
      warnings.push(conditions.length > 1 ?
        "多条件整列引用可能导致大表重算变慢，且 COUNTIFS 对 18 位身份证/前导零可能按数值近似比较；建议改用「锁定范围」或「预留扩展行」。" :
        "整列引用使用 COUNTIF，对超过 15 位的身份证号或含 * / ? 符号的编号建议使用「锁定范围」或「预留扩展行」。");
    }
    if (crossBook && mode === "safe") {
      warnings.push("检测到来源位于另一工作簿，已采用 SUMPRODUCT 文本安全公式，关闭来源文件后仍可保持计算。");
    }
    if (mode === "simple") {
      warnings.push("简洁模式使用 XLOOKUP 且不检测重复项（重名将直接返回首条，空单元格将显示 0），老旧版本 Excel 或 WPS 企业版可能不支持 XLOOKUP。");
      if (rangeMode === "whole" && conditions.length > 1) {
        warnings.push("多条件 XLOOKUP 拼接整列会构造百万行数组，可能导致卡顿，建议改用「锁定范围」或「预留扩展行」。");
      }
    }

    var srcCondRanges = conditions.map(function (cond) {
      return buildRangeRef({
        book: srcBook, sheet: srcSheet, col: cond.sourceCol, startRow: srcStart, endRow: srcEnd
      }, { rangeMode: rangeMode, extendRows: extendRows, crossBook: crossBook, sameSheet: isSameSheet });
    });

    var retRanges = returns.map(function (ret) {
      return buildRangeRef({
        book: srcBook, sheet: srcSheet, col: ret.sourceCol, startRow: srcStart, endRow: srcEnd
      }, { rangeMode: rangeMode, extendRows: extendRows, crossBook: crossBook, sameSheet: isSameSheet });
    });
    // 来源仅有 1 行且为锁定模式时直接引用单格，避免旧版 WPS/Excel 对 1x1 范围做隐式交集导致 MATCH(1,1,0) 报 #N/A。
    var singleRetCells = (rangeMode === "locked" && srcStart === srcEnd) ? returns.map(function (ret) {
      return buildSingleCellRef({
        book: srcBook, sheet: srcSheet, col: ret.sourceCol, startRow: srcStart
      }, { crossBook: crossBook, sameSheet: isSameSheet });
    }) : null;

    function formulaFor(rowNum, retIdx) {
      var cells = conditions.map(function (cond) { return colName(cond.targetCol) + rowNum; });
      var blankTest = blankTestExpr(cells);
      if (mode === "simple") {
        // 简洁模式单次调用 XLOOKUP，保持短小易读。
        return "=IF(" + blankTest + "," + missingLit + "," +
          xlookupExpr(cells, srcCondRanges, retRanges[retIdx], notFoundLit) + ")";
      }
      var cnt = countExpr(cells, srcCondRanges, crossBook, rangeMode);
      var rawVal = rawLookupExpr(cells, srcCondRanges, retRanges[retIdx], rangeMode, singleRetCells ? singleRetCells[retIdx] : "");
      var dupText = excelString(dupPrefix + "(") + "&" + cnt + "&" + excelString("条)");
      return "=IF(" + blankTest + "," + missingLit + ",IF(" + cnt + "=0," + notFoundLit +
        ",IF(" + cnt + ">1," + dupText + "," + blankSafeExpr(rawVal) + ")))";
    }

    var headers = returns.map(function (ret, idx) {
      return ret.outputHeader || ret.sourceHeader || ("返回列" + (idx + 1));
    });
    var columns = returns.map(function (_, idx) {
      return { header: headers[idx], sampleFormula: formulaFor(targetStart, idx), formulas: [] };
    });
    var matrix = [];
    var previewOnly = !!cfg.previewOnly;
    var loopEnd = previewOnly ? targetStart : targetEnd;
    var r, c;
    for (r = targetStart; r <= loopEnd; r++) {
      var rowArr = [];
      for (c = 0; c < returns.length; c++) {
        var f = r === targetStart ? columns[c].sampleFormula : formulaFor(r, c);
        columns[c].formulas.push(f);
        rowArr.push(f);
      }
      matrix.push(rowArr);
    }

    return {
      headers: headers,
      columns: columns,
      matrix: matrix,
      warnings: warnings,
      crossBook: crossBook,
      rowCount: targetEnd - targetStart + 1,
      previewOnly: previewOnly
    };
  }

  function normCell(v) {
    if (v == null) return "";
    return String(v);
  }

  function normKeyCompare(v) {
    return normCell(v).toLowerCase();
  }

  function evaluateLookupPreview(config, targetSamples, sourceSamples) {
    var cfg = config || {};
    var conditions = cfg.conditions || [];
    var returns = cfg.returns || [];
    var mode = cfg.mode === "simple" ? "simple" : "safe";
    var missingText = cfg.missingText != null ? String(cfg.missingText) : "";
    var notFoundText = cfg.notFoundText != null ? String(cfg.notFoundText) : "未找到";
    var dupPrefix = String(cfg.dupPrefix || "多条待核实");
    var tRows = targetSamples || [];
    var sRows = sourceSamples || [];

    return tRows.map(function (tRow, idx) {
      var keys = conditions.map(function (_, ci) { return normCell(tRow.keys && tRow.keys[ci]); });
      var hasBlank = keys.some(function (k) { return k === ""; });
      if (hasBlank) {
        return {
          rowNum: (Number(cfg.targetStartRow) || 2) + idx,
          keys: keys,
          status: "missing",
          values: returns.map(function () { return missingText; })
        };
      }
      var hits = [];
      sRows.forEach(function (sRow) {
        var sKeys = conditions.map(function (_, ci) { return normCell(sRow.keys && sRow.keys[ci]); });
        var ok = keys.every(function (k, ci) { return normKeyCompare(k) === normKeyCompare(sKeys[ci]); });
        if (ok) hits.push(sRow);
      });
      if (!hits.length) {
        return {
          rowNum: (Number(cfg.targetStartRow) || 2) + idx,
          keys: keys,
          status: "not_found",
          values: returns.map(function () { return notFoundText; })
        };
      }
      if (hits.length > 1 && mode === "safe") {
        var label = dupPrefix + "(" + hits.length + "条)";
        return {
          rowNum: (Number(cfg.targetStartRow) || 2) + idx,
          keys: keys,
          status: "duplicate",
          values: returns.map(function () { return label; })
        };
      }
      var pick = hits[0];
      return {
        rowNum: (Number(cfg.targetStartRow) || 2) + idx,
        keys: keys,
        status: hits.length > 1 ? "first_hit" : "matched",
        values: returns.map(function (_, ri) { return normCell(pick.returns && pick.returns[ri]); })
      };
    });
  }

  function buildReconcileFormulas(config) {
    var cfg = config || {};
    var a = cfg.tableA || {};
    var b = cfg.tableB || {};
    var keyPairs = cfg.keyPairs || [];
    var compPairs = cfg.compPairs || [];
    if (!keyPairs.length) throw new Error("请至少配置 1 对身份字段（用来认出同一条记录）。");

    var aStart = Number(a.startRow) || 2, aEnd = Number(a.endRow) || aStart;
    var bStart = Number(b.startRow) || 2, bEnd = Number(b.endRow) || bStart;
    if (aStart < 1 || aEnd < aStart || aEnd > MAX_ROW) throw new Error("表 A 起止行范围无效。");
    if (bStart < 1 || bEnd < bStart || bEnd > MAX_ROW) throw new Error("表 B 起止行范围无效。");

    var usedA = Object.create(null), usedB = Object.create(null);
    keyPairs.forEach(function (pair, idx) {
      var ca = Number(pair.colA), cb = Number(pair.colB);
      if (!(ca >= 1) || !(cb >= 1)) throw new Error("第 " + (idx + 1) + " 对身份字段未选齐两表的列。");
      if (usedA[ca]) throw new Error("表 A 身份字段重复选择了 " + colName(ca) + " 列。");
      if (usedB[cb]) throw new Error("表 B 身份字段重复选择了 " + colName(cb) + " 列。");
      usedA[ca] = true;
      usedB[cb] = true;
    });
    compPairs.forEach(function (pair, idx) {
      var ca = Number(pair.colA), cb = Number(pair.colB);
      if (!(ca >= 1) || !(cb >= 1)) throw new Error("第 " + (idx + 1) + " 对比较字段未选齐两表的列。");
      if (usedA[ca]) throw new Error("表 A 比较字段与已有列重复（" + colName(ca) + " 列）。");
      if (usedB[cb]) throw new Error("表 B 比较字段与已有列重复（" + colName(cb) + " 列）。");
      usedA[ca] = true;
      usedB[cb] = true;
    });

    var rangeMode = cfg.rangeMode === "whole" ? "whole" : cfg.rangeMode === "extend" ? "extend" : "locked";
    var extendRows = Number(cfg.extendRows) > 0 ? Math.floor(Number(cfg.extendRows)) : 500;
    var includeBValues = !!(cfg.includeBValues && compPairs.length);
    var includeSummary = !!cfg.includeSummary;
    var crossBook = isCrossBook(a.book, b.book);
    var isSameSheet = sameSheet(a.book, a.sheet, b.book, b.sheet);

    var L = cfg.labels || {};
    var txtMissing = excelString(L.missing || "缺项");
    var txtDupSelf = String(L.dupSelf || "本表重复");
    var txtDupOther = String(L.dupOther || "对方重复");
    var txtOnlyA = excelString(L.onlyA || "仅A表");
    var txtOnlyB = excelString(L.onlyB || "仅B表");
    var txtEqual = excelString(L.equal || "一致");
    var txtDiff = excelString(L.diff || "有差异");
    var txtMatched = excelString(L.matched || "已匹配");

    var outColA = Number(a.outStartCol) || (Math.max.apply(null, Object.keys(usedA).map(Number)) + 1);
    var outColB = Number(b.outStartCol) || (Math.max.apply(null, Object.keys(usedB).map(Number)) + 1);

    var warnings = [];
    if (crossBook && rangeMode === "whole") {
      warnings.push("跨工作簿双向核对不建议使用整列引用，关闭对方工作簿时容易卡顿，建议改用锁定范围或预留扩展行。");
    } else if (rangeMode === "whole") {
      warnings.push(keyPairs.length > 1 ?
        "多字段整列引用可能导致大表重算变慢，且 COUNTIFS 对 18 位身份证/前导零有近似风险；建议使用锁定范围或预留扩展行。" :
        "整列引用使用 COUNTIF，如含 18 位身份证号或通配符建议使用锁定范围或预留扩展行。");
    }
    if (crossBook) {
      warnings.push("检测到表 A 与表 B 位于不同工作簿，已采用 SUMPRODUCT 文本安全公式，关闭对方工作簿后仍可保持计算。");
    }

    var selfKeyRangesA = keyPairs.map(function (p) {
      return buildRangeRef({ book: a.book, sheet: a.sheet, col: p.colA, startRow: aStart, endRow: aEnd },
        { rangeMode: rangeMode, extendRows: extendRows, crossBook: false, sameSheet: true });
    });
    var otherKeyRangesFromA = keyPairs.map(function (p) {
      return buildRangeRef({ book: b.book, sheet: b.sheet, col: p.colB, startRow: bStart, endRow: bEnd },
        { rangeMode: rangeMode, extendRows: extendRows, crossBook: crossBook, sameSheet: isSameSheet });
    });
    var otherCompRangesFromA = compPairs.map(function (p) {
      return buildRangeRef({ book: b.book, sheet: b.sheet, col: p.colB, startRow: bStart, endRow: bEnd },
        { rangeMode: rangeMode, extendRows: extendRows, crossBook: crossBook, sameSheet: isSameSheet });
    });
    var singleCompCellsFromA = (rangeMode === "locked" && bStart === bEnd) ? compPairs.map(function (p) {
      return buildSingleCellRef({ book: b.book, sheet: b.sheet, col: p.colB, startRow: bStart },
        { crossBook: crossBook, sameSheet: isSameSheet });
    }) : null;

    var selfKeyRangesB = keyPairs.map(function (p) {
      return buildRangeRef({ book: b.book, sheet: b.sheet, col: p.colB, startRow: bStart, endRow: bEnd },
        { rangeMode: rangeMode, extendRows: extendRows, crossBook: false, sameSheet: true });
    });
    var otherKeyRangesFromB = keyPairs.map(function (p) {
      return buildRangeRef({ book: a.book, sheet: a.sheet, col: p.colA, startRow: aStart, endRow: aEnd },
        { rangeMode: rangeMode, extendRows: extendRows, crossBook: crossBook, sameSheet: isSameSheet });
    });

    var headersA = ["核对状态"];
    if (compPairs.length) headersA.push("差异说明");
    if (includeBValues) {
      compPairs.forEach(function (p, idx) {
        headersA.push("B表-" + (p.headerA || p.headerB || ("字段" + (idx + 1))));
      });
    }

    function rowFormulasA(r) {
      var cellsA = keyPairs.map(function (p) { return colName(p.colA) + r; });
      var blankA = blankTestExpr(cellsA);
      var cntSelfA = countExpr(cellsA, selfKeyRangesA, false, rangeMode);
      var cntOtherB = countExpr(cellsA, otherKeyRangesFromA, crossBook, rangeMode);
      var dupSelfLit = excelString(txtDupSelf + "(") + "&" + cntSelfA + "&" + excelString("条)");
      var dupOtherLit = excelString(txtDupOther + "(") + "&" + cntOtherB + "&" + excelString("条)");

      var bValFormulas = [];
      // 注意：INDEX(...) 本身返回单元格引用，在 &"" 和 ="" 判断下天然区分空单元格与数字 0，
      // 无需套冗余的 IF(INDEX(...)="","",INDEX(...))，可把多字段差异公式长度压缩约 55%。
      var bValExprs = compPairs.map(function (_, idx) {
        var raw = rawLookupExpr(cellsA, otherKeyRangesFromA, otherCompRangesFromA[idx], rangeMode,
          singleCompCellsFromA ? singleCompCellsFromA[idx] : "");
        if (includeBValues) {
          var bCol = colName(outColA + 2 + idx);
          bValFormulas.push("=IF(OR(" + blankA + "," + cntSelfA + ">1," + cntOtherB + "<>1),\"\"," + blankSafeExpr(raw) + ")");
          return bCol + r;
        }
        return raw;
      });

      var matchedOutcome = txtEqual;
      if (compPairs.length) {
        var eqParts = compPairs.map(function (p, idx) {
          var ca = colName(p.colA) + r;
          return "((" + ca + "&\"\")=(" + bValExprs[idx] + "&\"\"))";
        });
        var allEq = eqParts.length === 1 ? eqParts[0] : "AND(" + eqParts.join(",") + ")";
        matchedOutcome = "IF(" + allEq + "," + txtEqual + "," + txtDiff + ")";
      }

      var statusFormula = "=IF(" + blankA + "," + txtMissing +
        ",IF(" + cntSelfA + ">1," + dupSelfLit +
        ",IF(" + cntOtherB + "=0," + txtOnlyA +
        ",IF(" + cntOtherB + ">1," + dupOtherLit + "," + matchedOutcome + "))))";

      var out = [statusFormula];
      if (compPairs.length) {
        var statusCell = colName(outColA) + r;
        var diffParts = compPairs.map(function (p, idx) {
          var ca = colName(p.colA) + r;
          var vb = bValExprs[idx];
          var label = p.headerA || p.headerB || ("字段" + (idx + 1));
          return "IF((" + ca + "&\"\")=(" + vb + "&\"\"),\"\"," +
            excelString("；" + label + ":") + "&IF(" + ca + "=\"\",\"(空)\"," + ca + ")&\"→\"&IF(" + vb + "=\"\",\"(空)\"," + vb + "))";
        });
        var diffFormula = "=IF(" + statusCell + "<>" + txtDiff + ",\"\",MID(" + diffParts.join("&") + ",2,32767))";
        out.push(diffFormula);
      }
      if (includeBValues) {
        bValFormulas.forEach(function (bf) { out.push(bf); });
      }
      return out;
    }

    function rowFormulasB(r) {
      var cellsB = keyPairs.map(function (p) { return colName(p.colB) + r; });
      var blankB = blankTestExpr(cellsB);
      var cntSelfB = countExpr(cellsB, selfKeyRangesB, false, rangeMode);
      var cntOtherA = countExpr(cellsB, otherKeyRangesFromB, crossBook, rangeMode);
      var dupSelfLit = excelString(txtDupSelf + "(") + "&" + cntSelfB + "&" + excelString("条)");
      var dupOtherLit = excelString(txtDupOther + "(") + "&" + cntOtherA + "&" + excelString("条)");
      return ["=IF(" + blankB + "," + txtMissing +
        ",IF(" + cntSelfB + ">1," + dupSelfLit +
        ",IF(" + cntOtherA + "=0," + txtOnlyB +
        ",IF(" + cntOtherA + ">1," + dupOtherLit + "," + txtMatched + "))))"];
    }

    var previewOnly = !!cfg.previewOnly;
    var matrixA = [], matrixB = [], r;
    var aLoopEnd = previewOnly ? aStart : aEnd;
    var bLoopEnd = previewOnly ? bStart : bEnd;
    for (r = aStart; r <= aLoopEnd; r++) matrixA.push(rowFormulasA(r));
    for (r = bStart; r <= bLoopEnd; r++) matrixB.push(rowFormulasB(r));

    var summary = null;
    if (includeSummary) {
      var statusRangeA = buildRangeRef({ book: a.book, sheet: a.sheet, col: outColA, startRow: aStart, endRow: aEnd },
        { rangeMode: "locked", crossBook: false, sameSheet: true });
      var statusRangeB = buildRangeRef({ book: b.book, sheet: b.sheet, col: outColB, startRow: bStart, endRow: bEnd },
        { rangeMode: "locked", crossBook: crossBook, sameSheet: isSameSheet });
      function countEq(rng, text) {
        return "=SUMPRODUCT(((" + rng + "&\"\")=" + excelString(text) + ")*1)";
      }
      function countPrefix(rng, prefix) {
        var tag = prefix + "(";
        return "=SUMPRODUCT((LEFT(" + rng + "," + tag.length + ")=" + excelString(tag) + ")*1)";
      }
      summary = {
        startCol: Number(cfg.summaryStartCol) || (outColA + headersA.length + 1),
        startRow: Math.max(1, aStart - 1),
        matrix: [
          ["核对统计", escapeFormulaHeader((a.sheet || "表A") + "（基准）"), escapeFormulaHeader((b.sheet || "表B") + "（对照）")],
          ["数据行数", "=ROWS(" + statusRangeA + ")", "=ROWS(" + statusRangeB + ")"],
          ["一致 / 已匹配", countEq(statusRangeA, L.equal || "一致"), countEq(statusRangeB, L.matched || "已匹配")],
          ["有差异", countEq(statusRangeA, L.diff || "有差异"), "—"],
          ["仅单侧存在", countEq(statusRangeA, L.onlyA || "仅A表"), countEq(statusRangeB, L.onlyB || "仅B表")],
          ["本表重复", countPrefix(statusRangeA, txtDupSelf), countPrefix(statusRangeB, txtDupSelf)],
          ["对方重复", countPrefix(statusRangeA, txtDupOther), countPrefix(statusRangeB, txtDupOther)],
          ["身份缺项", countEq(statusRangeA, L.missing || "缺项"), countEq(statusRangeB, L.missing || "缺项")]
        ]
      };
    }

    return {
      tableA: {
        outStartCol: outColA,
        headers: headersA,
        sampleFormulas: matrixA[0] || [],
        matrix: matrixA,
        rowCount: aEnd - aStart + 1
      },
      tableB: {
        outStartCol: outColB,
        headers: ["核对状态"],
        sampleFormulas: matrixB[0] || [],
        matrix: matrixB,
        rowCount: bEnd - bStart + 1
      },
      summary: summary,
      warnings: warnings,
      crossBook: crossBook,
      previewOnly: previewOnly
    };
  }

  function evaluateReconcilePreview(config, samplesA, samplesB) {
    var cfg = config || {};
    var keyPairs = cfg.keyPairs || [];
    var compPairs = cfg.compPairs || [];
    var L = cfg.labels || {};
    var txtMissing = L.missing || "缺项";
    var txtDupSelf = L.dupSelf || "本表重复";
    var txtDupOther = L.dupOther || "对方重复";
    var txtOnlyA = L.onlyA || "仅A表";
    var txtOnlyB = L.onlyB || "仅B表";
    var txtEqual = L.equal || "一致";
    var txtDiff = L.diff || "有差异";
    var txtMatched = L.matched || "已匹配";

    var rowsA = samplesA || [], rowsB = samplesB || [];
    function keyOf(row) {
      var arr = keyPairs.map(function (_, i) { return normCell(row.keys && row.keys[i]); });
      if (arr.some(function (s) { return s === ""; })) return null;
      return JSON.stringify(arr.map(normKeyCompare));
    }
    var countA = Object.create(null), countB = Object.create(null), mapB = Object.create(null);
    rowsA.forEach(function (row) {
      var k = keyOf(row);
      if (k !== null) countA[k] = (countA[k] || 0) + 1;
    });
    rowsB.forEach(function (row) {
      var k = keyOf(row);
      if (k !== null) {
        countB[k] = (countB[k] || 0) + 1;
        if (!mapB[k]) mapB[k] = row;
      }
    });

    var startA = Number(cfg.tableA && cfg.tableA.startRow) || 2;
    var startB = Number(cfg.tableB && cfg.tableB.startRow) || 2;

    var previewA = rowsA.map(function (row, idx) {
      var k = keyOf(row);
      var keyTexts = keyPairs.map(function (_, i) { return normCell(row.keys && row.keys[i]); });
      if (k === null) return { rowNum: startA + idx, keys: keyTexts, status: txtMissing, diff: "", kind: "missing" };
      if (countA[k] > 1) return { rowNum: startA + idx, keys: keyTexts, status: txtDupSelf + "(" + countA[k] + "条)", diff: "", kind: "dup" };
      if (!countB[k]) return { rowNum: startA + idx, keys: keyTexts, status: txtOnlyA, diff: "", kind: "only" };
      if (countB[k] > 1) return { rowNum: startA + idx, keys: keyTexts, status: txtDupOther + "(" + countB[k] + "条)", diff: "", kind: "dup" };
      var other = mapB[k], diffs = [];
      compPairs.forEach(function (p, ci) {
        var va = normCell(row.comps && row.comps[ci]);
        var vb = normCell(other.comps && other.comps[ci]);
        if (normKeyCompare(va) !== normKeyCompare(vb)) {
          diffs.push((p.headerA || p.headerB || ("字段" + (ci + 1))) + ":" + (va || "(空)") + "→" + (vb || "(空)"));
        }
      });
      if (diffs.length) return { rowNum: startA + idx, keys: keyTexts, status: txtDiff, diff: diffs.join("；"), kind: "diff" };
      return { rowNum: startA + idx, keys: keyTexts, status: txtEqual, diff: "", kind: "ok" };
    });

    var previewB = rowsB.map(function (row, idx) {
      var k = keyOf(row);
      var keyTexts = keyPairs.map(function (_, i) { return normCell(row.keys && row.keys[i]); });
      if (k === null) return { rowNum: startB + idx, keys: keyTexts, status: txtMissing, kind: "missing" };
      if (countB[k] > 1) return { rowNum: startB + idx, keys: keyTexts, status: txtDupSelf + "(" + countB[k] + "条)", kind: "dup" };
      if (!countA[k]) return { rowNum: startB + idx, keys: keyTexts, status: txtOnlyB, kind: "only" };
      if (countA[k] > 1) return { rowNum: startB + idx, keys: keyTexts, status: txtDupOther + "(" + countA[k] + "条)", kind: "dup" };
      return { rowNum: startB + idx, keys: keyTexts, status: txtMatched, kind: "ok" };
    });

    return { previewA: previewA, previewB: previewB };
  }

  root.TableFormula = {
    MAX_ROW: MAX_ROW,
    MAX_COL: MAX_COL,
    colName: colName,
    colIndex: colIndex,
    excelString: excelString,
    escapeFormulaHeader: escapeFormulaHeader,
    quoteSheet: quoteSheet,
    parseCellAddress: parseCellAddress,
    parseRangeAddress: parseRangeAddress,
    buildRangeRef: buildRangeRef,
    buildLookupFormulas: buildLookupFormulas,
    evaluateLookupPreview: evaluateLookupPreview,
    buildReconcileFormulas: buildReconcileFormulas,
    evaluateReconcilePreview: evaluateReconcilePreview
  };
})(typeof window !== "undefined" ? window : this);
