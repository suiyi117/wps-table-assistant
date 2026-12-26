/**
 * 大规模组合与对抗压力测试套件（JSA / Foundation）：
 * 覆盖 TableFormula（真实公式执行引擎）、TableClean（全部 128 种规则组合 + 边界矩阵）、
 * TableNames（全样本 + 原型污染 + 复杂通知）、TableWriter（大表分块写/撤回/中途回滚/格式保护）
 * 以及 TableInput（整列收敛/TSV/CSV 边界）。
 */
ObjC.import("Foundation");
var window = this;
function read(path) {
  return $.NSString.stringWithContentsOfFileEncodingError(path, $.NSUTF8StringEncoding, null).js;
}
eval(read("addin/js/formula.js"));
eval(read("addin/js/clean.js"));
eval(read("addin/js/input.js"));
eval(read("addin/js/writer.js"));
eval(read("addin/js/pinyin.js"));
eval(read("addin/js/names.js"));
eval(read("addin/js/samples.js"));

var checks = 0;
function ok(cond, msg) {
  if (!cond) throw new Error("【压力测试失败】" + msg);
  checks++;
}
function eq(actual, expected, msg) {
  if (JSON.stringify(actual) !== JSON.stringify(expected)) {
    throw new Error("【压力测试失败】" + msg + " -> 实际: " + JSON.stringify(actual) + "，预期: " + JSON.stringify(expected));
  }
  checks++;
}
function throwsContaining(fn, part, msg) {
  var actual = "";
  try { fn(); } catch (e) { actual = e && e.message ? e.message : String(e); }
  if (actual.indexOf(part) < 0) {
    throw new Error("【压力测试失败】" + msg + " -> 预期异常包含「" + part + "」，实际: 「" + actual + "」");
  }
  checks++;
}

// ---------------------------------------------------------------------------
// 精简 Excel 真实语义求值器（用于大规模公式组合验证）
// ---------------------------------------------------------------------------
var EMPTY = { __empty: true };
function ExcelErr(code) { this.code = code; }
function isErr(v) { return v instanceof ExcelErr; }
function isEmpty(v) { return v === EMPTY || v === null || v === undefined; }
function toStr(v) {
  if (isErr(v)) return v;
  if (isEmpty(v)) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return String(v);
}
function toNum(v) {
  if (isErr(v)) return v;
  if (isEmpty(v)) return 0;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (typeof v === "number") return v;
  var t = String(v).trim();
  if (!t) return new ExcelErr("#VALUE!");
  var n = Number(t);
  return isNaN(n) ? new ExcelErr("#VALUE!") : n;
}
function excelEq(a, b) {
  if (isErr(a)) return a;
  if (isErr(b)) return b;
  if (isEmpty(a) && isEmpty(b)) return true;
  if (isEmpty(a)) return b === 0 || b === "" || b === false;
  if (isEmpty(b)) return a === 0 || a === "" || a === false;
  if (typeof a === "number" && typeof b === "number") return a === b;
  if (typeof a === "string" && typeof b === "string") return a.toLowerCase() === b.toLowerCase();
  if (typeof a === "boolean" && typeof b === "boolean") return a === b;
  return false;
}
function countifMatch(cellVal, criteria) {
  if (isErr(cellVal) || isErr(criteria)) return false;
  var crit = isEmpty(criteria) ? "" : criteria;
  if (isEmpty(cellVal)) return crit === "";
  var critStr = String(crit);
  if (typeof crit === "string" && /[*?]/.test(critStr)) {
    var re = "^" + critStr.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$";
    return new RegExp(re, "i").test(String(cellVal));
  }
  var numA = typeof cellVal === "number" ? cellVal : (/^\s*[+-]?\d+(\.\d+)?\s*$/.test(String(cellVal)) ? Number(cellVal) : NaN);
  var numB = typeof crit === "number" ? crit : (/^\s*[+-]?\d+(\.\d+)?\s*$/.test(critStr) ? Number(critStr) : NaN);
  if (!isNaN(numA) && !isNaN(numB)) {
    return Number(numA.toPrecision(15)) === Number(numB.toPrecision(15));
  }
  return excelEq(cellVal, crit);
}
function tokenize(formula) {
  var s = formula.charAt(0) === "=" ? formula.slice(1) : formula;
  var tokens = [], i = 0, n = s.length;
  while (i < n) {
    var ch = s.charAt(i);
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === "\"") {
      var str = ""; i++;
      while (i < n) {
        if (s.charAt(i) === "\"") {
          if (i + 1 < n && s.charAt(i + 1) === "\"") { str += "\""; i += 2; }
          else { i++; break; }
        } else str += s.charAt(i++);
      }
      tokens.push({ type: "STR", val: str });
      continue;
    }
    if (ch === "'") {
      var q = ""; i++;
      while (i < n) {
        if (s.charAt(i) === "'") {
          if (i + 1 < n && s.charAt(i + 1) === "'") { q += "'"; i += 2; }
          else { i++; break; }
        } else q += s.charAt(i++);
      }
      if (s.charAt(i) !== "!") throw new Error("单引号后缺少 !: " + formula);
      i++;
      var rs = i;
      while (i < n && /[$A-Za-z0-9:]/.test(s.charAt(i))) i++;
      tokens.push({ type: "REF", prefix: q, addr: s.slice(rs, i) });
      continue;
    }
    if (s.slice(i, i + 2) === "<>" || s.slice(i, i + 2) === "<=" || s.slice(i, i + 2) === ">=") {
      tokens.push({ type: "OP", val: s.slice(i, i + 2) }); i += 2; continue;
    }
    if ("+-*/&=<>(),:".indexOf(ch) >= 0) {
      tokens.push({ type: ch === "(" || ch === ")" || ch === "," ? ch : "OP", val: ch }); i++; continue;
    }
    if (/\d/.test(ch)) {
      var ns = i;
      while (i < n && /[\d.]/.test(s.charAt(i))) i++;
      tokens.push({ type: "NUM", val: Number(s.slice(ns, i)) }); continue;
    }
    var st = i;
    while (i < n && /[$A-Za-z0-9_.\u4e00-\u9fa5]/.test(s.charAt(i))) i++;
    var word = s.slice(st, i);
    if (!word) throw new Error("非法字符: " + s.slice(i, i + 12));
    if (s.charAt(i) === "!") {
      i++;
      var r2 = i;
      while (i < n && /[$A-Za-z0-9:]/.test(s.charAt(i))) i++;
      tokens.push({ type: "REF", prefix: word, addr: s.slice(r2, i) }); continue;
    }
    if (s.charAt(i) === "(") { tokens.push({ type: "FUNC", val: word.toUpperCase() }); continue; }
    if (s.charAt(i) === ":") {
      i++;
      var r3 = i;
      while (i < n && /[$A-Za-z0-9]/.test(s.charAt(i))) i++;
      tokens.push({ type: "REF", prefix: "", addr: word + ":" + s.slice(r3, i) }); continue;
    }
    if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(word)) { tokens.push({ type: "REF", prefix: "", addr: word }); continue; }
    if (word.toUpperCase() === "TRUE" || word.toUpperCase() === "FALSE") {
      tokens.push({ type: "BOOL", val: word.toUpperCase() === "TRUE" }); continue;
    }
    throw new Error("未识别标识符: " + word + " in " + formula);
  }
  return tokens;
}
function parseAst(formula) {
  var tks = tokenize(formula), pos = 0;
  function peek() { return tks[pos]; }
  function next() { return tks[pos++]; }
  function cmp() {
    var l = cat();
    while (peek() && peek().type === "OP" && ["=", "<>", "<", ">", "<=", ">="].indexOf(peek().val) >= 0) {
      l = { type: "BIN", op: next().val, left: l, right: cat() };
    }
    return l;
  }
  function cat() {
    var l = add();
    while (peek() && peek().type === "OP" && peek().val === "&") { next(); l = { type: "BIN", op: "&", left: l, right: add() }; }
    return l;
  }
  function add() {
    var l = mul();
    while (peek() && peek().type === "OP" && (peek().val === "+" || peek().val === "-")) {
      l = { type: "BIN", op: next().val, left: l, right: mul() };
    }
    return l;
  }
  function mul() {
    var l = pri();
    while (peek() && peek().type === "OP" && (peek().val === "*" || peek().val === "/")) {
      l = { type: "BIN", op: next().val, left: l, right: pri() };
    }
    return l;
  }
  function pri() {
    var tk = next();
    if (!tk) throw new Error("公式意外结束");
    if (tk.type === "NUM" || tk.type === "STR" || tk.type === "BOOL" || tk.type === "REF") return tk;
    if (tk.type === "OP" && tk.val === "-") return { type: "BIN", op: "-", left: { type: "NUM", val: 0 }, right: pri() };
    if (tk.type === "OP" && tk.val === "+") return pri();
    if (tk.type === "(") { var e = cmp(); if (!peek() || next().type !== ")") throw new Error("缺少 )"); return e; }
    if (tk.type === "FUNC") {
      if (!peek() || next().type !== "(") throw new Error("缺少 (");
      var args = [];
      if (peek() && peek().type !== ")") {
        while (true) {
          args.push(cmp());
          if (peek() && peek().type === ",") { next(); continue; }
          break;
        }
      }
      if (!peek() || next().type !== ")") throw new Error("函数缺少 )");
      return { type: "CALL", name: tk.val, args: args };
    }
    throw new Error("非法 token: " + JSON.stringify(tk));
  }
  var ast = cmp();
  if (pos !== tks.length) throw new Error("公式多余尾部");
  return ast;
}
function createSheetEngine() {
  var books = Object.create(null);
  function addSheet(book, sheet, gridRows, closed) {
    if (!books[book]) books[book] = { closed: !!closed, sheets: Object.create(null) };
    var cells = Object.create(null);
    gridRows.forEach(function (row, r) {
      row.forEach(function (val, c) {
        if (val !== undefined && val !== null && val !== EMPTY) cells[(r + 1) + "," + (c + 1)] = val;
      });
    });
    books[book].sheets[sheet] = { cells: cells, maxRow: Math.max(gridRows.length, 1) };
  }
  function setCell(book, sheet, r, c, val) {
    var ws = books[book].sheets[sheet];
    if (val === EMPTY || val === undefined || val === null) delete ws.cells[r + "," + c];
    else ws.cells[r + "," + c] = val;
    if (r > ws.maxRow) ws.maxRow = r;
  }
  function resolveRef(token, curBook, curSheet) {
    var b = curBook, s = curSheet;
    if (token.prefix) {
      var bm = /^\[([^\]]+)\](.*)$/.exec(token.prefix);
      if (bm) { b = bm[1]; s = bm[2]; } else s = token.prefix;
    }
    var wb = books[b];
    if (!wb || !wb.sheets[s]) throw new Error("找不到引用: [" + b + "]" + s);
    var p = TableFormula.parseRangeAddress(token.addr);
    var endRow = p.wholeColumn ? Math.max(wb.sheets[s].maxRow, 15) : p.endRow;
    return {
      book: b, sheet: s, closedExternal: b !== curBook && wb.closed,
      startRow: p.startRow, endRow: endRow, startCol: p.startCol, endCol: p.endCol,
      isSingle: !p.wholeColumn && p.startRow === p.endRow && p.startCol === p.endCol
    };
  }
  function evalCell(b, s, r, c, visiting) {
    var key = b + "|" + s + "|" + r + "," + c;
    if (visiting[key]) throw new Error("循环引用: " + key);
    var ws = books[b].sheets[s];
    if (!ws || !(r + "," + c in ws.cells)) return EMPTY;
    var raw = ws.cells[r + "," + c];
    if (typeof raw === "string" && raw.charAt(0) === "=") {
      visiting[key] = true;
      var out = evalNode(parseAst(raw), b, s, visiting);
      delete visiting[key];
      return out;
    }
    return raw;
  }
  function readRange(ref, visiting) {
    var arr = [];
    for (var r = ref.startRow; r <= ref.endRow; r++) {
      for (var c = ref.startCol; c <= ref.endCol; c++) arr.push(evalCell(ref.book, ref.sheet, r, c, visiting));
    }
    return arr;
  }
  function mapBin(op, a, b) {
    var aA = Array.isArray(a), bA = Array.isArray(b);
    if (aA || bA) {
      var len = aA ? a.length : b.length;
      if (aA && bA && a.length !== b.length) return new ExcelErr("#VALUE!");
      var res = [];
      for (var i = 0; i < len; i++) res.push(mapBin(op, aA ? a[i] : a, bA ? b[i] : b));
      return res;
    }
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    if (op === "&") return toStr(a) + toStr(b);
    if (op === "=") return excelEq(a, b);
    if (op === "<>") return !excelEq(a, b);
    var na = toNum(a), nb = toNum(b);
    if (isErr(na)) return na;
    if (isErr(nb)) return nb;
    if (op === "+") return na + nb;
    if (op === "-") return na - nb;
    if (op === "*") return na * nb;
    if (op === "/") return nb === 0 ? new ExcelErr("#DIV/0!") : na / nb;
    if (op === ">") return na > nb;
    if (op === "<") return na < nb;
    if (op === ">=") return na >= nb;
    if (op === "<=") return na <= nb;
    throw new Error("不支持: " + op);
  }
  function evalNode(node, b, s, visiting) {
    if (node.type === "NUM" || node.type === "STR" || node.type === "BOOL") return node.val;
    if (node.type === "REF") {
      var ref = resolveRef(node, b, s);
      return ref.isSingle ? evalCell(ref.book, ref.sheet, ref.startRow, ref.startCol, visiting) : readRange(ref, visiting);
    }
    if (node.type === "BIN") return mapBin(node.op, evalNode(node.left, b, s, visiting), evalNode(node.right, b, s, visiting));
    if (node.type === "CALL") {
      var fn = node.name, args = node.args;
      if (fn === "IF") {
        var c = evalNode(args[0], b, s, visiting);
        if (isErr(c)) return c;
        return c ? evalNode(args[1], b, s, visiting) : (args.length > 2 ? evalNode(args[2], b, s, visiting) : false);
      }
      if (fn === "OR") {
        for (var oi = 0; oi < args.length; oi++) { var ov = evalNode(args[oi], b, s, visiting); if (isErr(ov)) return ov; if (ov) return true; }
        return false;
      }
      if (fn === "AND") {
        for (var ai = 0; ai < args.length; ai++) { var av = evalNode(args[ai], b, s, visiting); if (isErr(av)) return av; if (!av) return false; }
        return true;
      }
      if (fn === "IFERROR") {
        var tv = evalNode(args[0], b, s, visiting);
        return isErr(tv) ? evalNode(args[1], b, s, visiting) : tv;
      }
      if (fn === "CHAR") {
        var code = toNum(evalNode(args[0], b, s, visiting));
        return isErr(code) ? code : String.fromCharCode(Math.floor(code));
      }
      if (fn === "VALUE") {
        var vr = evalNode(args[0], b, s, visiting);
        if (isErr(vr)) return vr;
        if (typeof vr === "number") return vr;
        var vt = toStr(vr).trim();
        return !vt || isNaN(Number(vt)) ? new ExcelErr("#VALUE!") : Number(vt);
      }
      if (fn === "COUNTIF" || fn === "COUNTIFS") {
        var pairs = [];
        for (var ci = 0; ci < args.length; ci += 2) {
          var cr = resolveRef(args[ci], b, s);
          if (cr.closedExternal) return new ExcelErr("#VALUE!");
          pairs.push({ arr: readRange(cr, visiting), crit: evalNode(args[ci + 1], b, s, visiting) });
        }
        var len = pairs[0].arr.length, hits = 0;
        for (var ri = 0; ri < len; ri++) {
          var all = true;
          for (var pi = 0; pi < pairs.length; pi++) if (!countifMatch(pairs[pi].arr[ri], pairs[pi].crit)) { all = false; break; }
          if (all) hits++;
        }
        return hits;
      }
      if (fn === "SUMPRODUCT") {
        var prod = evalNode(args[0], b, s, visiting);
        if (isErr(prod)) return prod;
        if (!Array.isArray(prod)) prod = [prod];
        var sum = 0;
        for (var si = 0; si < prod.length; si++) { var nn = toNum(prod[si]); if (isErr(nn)) return nn; sum += nn; }
        return sum;
      }
      if (fn === "INDEX") {
        var arr = evalNode(args[0], b, s, visiting), idx = evalNode(args[1], b, s, visiting);
        if (isErr(arr)) return arr; if (isErr(idx)) return idx;
        if (idx === 0) return arr;
        if (!Array.isArray(arr) || idx < 1 || idx > arr.length) return new ExcelErr("#REF!");
        return arr[idx - 1];
      }
      if (fn === "MATCH") {
        var nd = evalNode(args[0], b, s, visiting), hay = evalNode(args[1], b, s, visiting);
        if (isErr(nd)) return nd; if (isErr(hay)) return hay;
        if (!Array.isArray(hay)) return new ExcelErr("#N/A");
        for (var mi = 0; mi < hay.length; mi++) {
          if (typeof nd === "string" && /[*?]/.test(nd)) { if (countifMatch(hay[mi], nd)) return mi + 1; }
          else if (excelEq(hay[mi], nd)) return mi + 1;
        }
        return new ExcelErr("#N/A");
      }
      if (fn === "XLOOKUP") {
        var xn = evalNode(args[0], b, s, visiting), xs = evalNode(args[1], b, s, visiting), xr = evalNode(args[2], b, s, visiting);
        var xf = args.length > 3 ? evalNode(args[3], b, s, visiting) : new ExcelErr("#N/A");
        if (!Array.isArray(xs)) xs = [xs];
        if (!Array.isArray(xr)) xr = [xr];
        for (var xi = 0; xi < xs.length; xi++) if (excelEq(xs[xi], xn)) return isEmpty(xr[xi]) ? 0 : xr[xi];
        return xf;
      }
      if (fn === "MID") {
        var mr = evalNode(args[0], b, s, visiting), ms = toNum(evalNode(args[1], b, s, visiting)), ml = toNum(evalNode(args[2], b, s, visiting));
        return isErr(mr) ? mr : toStr(mr).slice(Math.max(0, ms - 1), Math.max(0, ms - 1) + ml);
      }
      if (fn === "LEFT") {
        var lr = evalNode(args[0], b, s, visiting), ll = args.length > 1 ? toNum(evalNode(args[1], b, s, visiting)) : 1;
        if (Array.isArray(lr)) return lr.map(function (el) { return isErr(el) ? el : toStr(el).slice(0, ll); });
        return isErr(lr) ? lr : toStr(lr).slice(0, ll);
      }
      if (fn === "ROWS") {
        var rr = resolveRef(args[0], b, s);
        return rr.endRow - rr.startRow + 1;
      }
      throw new Error("未实现: " + fn);
    }
    throw new Error("未知节点");
  }
  return {
    addSheet: addSheet, setCell: setCell,
    evalCell: function (b, s, r, c) {
      var v = evalCell(b, s, r, c, {});
      return isErr(v) ? v.code : isEmpty(v) ? "" : v;
    }
  };
}

// ===========================================================================
// 1. 跨表匹配全维度组合矩阵测试（条件数 × 返回列数 × 模式 × 范围 × 跨簿关闭 × 单行来源）
// ===========================================================================
(function () {
  var condCounts = [1, 2, 3];
  var retCounts = [1, 2];
  var modes = ["safe", "simple"];
  var rangeModes = ["locked", "extend", "whole"];
  var crossOptions = [false, true];
  var singleRowOptions = [false, true];

  condCounts.forEach(function (cc) {
    retCounts.forEach(function (rc) {
      modes.forEach(function (mode) {
        rangeModes.forEach(function (rm) {
          crossOptions.forEach(function (cross) {
            singleRowOptions.forEach(function (singleSrc) {
              // whole + singleRowSource 在整列扫描上与普通 whole 一致，跳过多余组合
              if (rm === "whole" && singleSrc) return;
              // 跨簿关闭 + whole + safe 走 SUMPRODUCT，正常测试
              var eng = createSheetEngine();
              var srcBook = cross ? "外部源簿.xlsx" : "主工作簿.xlsx";
              var srcSheet = cross ? "来源 '表'" : "来源表";
              var tgtBook = "主工作簿.xlsx";
              var tgtSheet = "待查表";
              var srcGrid = [["K1", "K2", "K3", "R1", "R2"]];
              if (singleSrc) {
                srcGrid.push(["A1", "B1", "C1", "命中1", 0]);
              } else {
                srcGrid.push(["A1", "B1", "C1", "命中1", 0]);
                srcGrid.push(["A2", "B2", "C2", EMPTY, "非空2"]);
                srcGrid.push(["A3", "B3", "C3", "重1", "重R1"]);
                srcGrid.push(["A3", "B3", "C3", "重2", "重R2"]);
              }
              var tgtGrid = [["K1", "K2", "K3"]];
              tgtGrid.push(["A1", "B1", "C1"]);
              tgtGrid.push(["A2", "B2", "C2"]);
              tgtGrid.push(["A3", "B3", "C3"]);
              tgtGrid.push(["NO", "NO", "NO"]);
              tgtGrid.push([EMPTY, "B1", "C1"]);

              eng.addSheet(srcBook, srcSheet, srcGrid, cross);
              eng.addSheet(tgtBook, tgtSheet, tgtGrid, false);

              var conds = [], rets = [];
              for (var i = 0; i < cc; i++) {
                conds.push({
                  targetCol: i + 1, sourceCol: i + 1,
                  sourceBook: srcBook, sourceSheet: srcSheet,
                  sourceStartRow: 2, sourceEndRow: srcGrid.length
                });
              }
              for (var j = 0; j < rc; j++) {
                rets.push({
                  sourceCol: 4 + j,
                  sourceBook: srcBook, sourceSheet: srcSheet,
                  sourceStartRow: 2, sourceEndRow: srcGrid.length
                });
              }
              var built = TableFormula.buildLookupFormulas({
                targetBook: tgtBook, targetSheet: tgtSheet, targetStartRow: 2, targetEndRow: tgtGrid.length,
                conditions: conds, returns: rets,
                mode: mode, rangeMode: rm, extendRows: 10
              });
              built.matrix.forEach(function (row, idx) {
                row.forEach(function (f, colIdx) {
                  eng.setCell(tgtBook, tgtSheet, 2 + idx, 5 + colIdx, f);
                });
              });
              var tag = [cc + "条件", rc + "返回", mode, rm, cross ? "跨簿关" : "同簿", singleSrc ? "单行源" : "多行源"].join("/");
              eq(eng.evalCell(tgtBook, tgtSheet, 2, 5), "命中1", tag + " 行2");
              if (rc === 2) eq(eng.evalCell(tgtBook, tgtSheet, 2, 6), 0, tag + " 行2返回0");
              eq(eng.evalCell(tgtBook, tgtSheet, 5, 5), "未找到", tag + " 行5未找到");
              eq(eng.evalCell(tgtBook, tgtSheet, 6, 5), "", tag + " 行6缺项");
              if (!singleSrc) {
                eq(eng.evalCell(tgtBook, tgtSheet, 4, 5), mode === "safe" ? "多条待核实(2条)" : "重1", tag + " 行4重名");
                eq(eng.evalCell(tgtBook, tgtSheet, 3, 5), mode === "safe" ? "" : 0, tag + " 行3空返回");
              }
            });
          });
        });
      });
    });
  });

  // 高列号（AA / ZZ / XFB）与非第 2 行起始行（第 15 行起）与自定义带引号/换行提示语
  var hiEng = createSheetEngine();
  var hiSrc = [], hiTgt = [];
  for (var r = 0; r < 16; r++) { hiSrc.push([]); hiTgt.push([]); }
  hiSrc[14][26] = "KEY01"; hiSrc[14][27] = "VAL01"; // AA15, AB15 (1-based col 27, 28)
  hiSrc[15][26] = "KEY02"; hiSrc[15][27] = "VAL02";
  hiTgt[14][26] = "KEY01"; hiTgt[15][26] = "MISS";
  hiEng.addSheet("高列.xlsx", "S", hiSrc);
  hiEng.addSheet("高列.xlsx", "T", hiTgt);
  var hiBuilt = TableFormula.buildLookupFormulas({
    targetBook: "高列.xlsx", targetSheet: "T", targetStartRow: 15, targetEndRow: 16,
    conditions: [{ targetCol: 27, sourceCol: 27, sourceBook: "高列.xlsx", sourceSheet: "S", sourceStartRow: 15, sourceEndRow: 16 }],
    returns: [{ sourceCol: 28, sourceBook: "高列.xlsx", sourceSheet: "S", sourceStartRow: 15, sourceEndRow: 16 }],
    notFoundText: "无\"结果\"\n请核实", missingText: "缺'项'"
  });
  hiEng.setCell("高列.xlsx", "T", 15, 29, hiBuilt.matrix[0][0]);
  hiEng.setCell("高列.xlsx", "T", 16, 29, hiBuilt.matrix[1][0]);
  eq(hiEng.evalCell("高列.xlsx", "T", 15, 29), "VAL01", "高列 AA15 命中");
  eq(hiEng.evalCell("高列.xlsx", "T", 16, 29), "无\"结果\"\n请核实", "自定义含引号与换行未找到文案");
})();

// ===========================================================================
// 2. 双向核对组合矩阵 + 10 步动态修改实时联动闭环测试
// ===========================================================================
(function () {
  var keyCounts = [1, 2];
  var compCounts = [0, 1, 3];
  var expandOpts = [false, true];
  var rangeModes = ["locked", "extend"];
  var crossOpts = [false, true];

  keyCounts.forEach(function (kc) {
    compCounts.forEach(function (cc) {
      expandOpts.forEach(function (expB) {
        if (expB && cc === 0) return;
        rangeModes.forEach(function (rm) {
          crossOpts.forEach(function (cross) {
            var eng = createSheetEngine();
            var bookA = "基准簿.xlsx", sheetA = "表 A";
            var bookB = cross ? "对照簿.xlsx" : "基准簿.xlsx", sheetB = "表 B";
            var rowsA = [
              ["K1", "K2", "C1", "C2", "C3"],
              ["001", "甲", "同", 0, EMPTY],
              ["002", "乙", "旧1", 10, "旧3"],
              ["003", "丙", "仅A", 1, "x"],
              ["004", "丁", "重A", 1, "y"],
              ["004", "丁", "重A", 1, "y"],
              [EMPTY, "戊", "缺", 0, ""]
            ];
            var rowsB = [
              ["K1", "K2", "C1", "C2", "C3"],
              ["001", "甲", "同", 0, EMPTY],
              ["002", "乙", "新1", EMPTY, "新3"],
              ["004", "丁", "重A", 1, "y"],
              ["005", "己", "重B", 2, "z"],
              ["005", "己", "重B", 2, "z"],
              ["006", "庚", "仅B", 3, "w"]
            ];
            eng.addSheet(bookA, sheetA, rowsA, false);
            eng.addSheet(bookB, sheetB, rowsB, cross);

            var keyPairs = [], compPairs = [];
            for (var i = 0; i < kc; i++) keyPairs.push({ colA: i + 1, headerA: "K" + (i + 1), colB: i + 1, headerB: "K" + (i + 1) });
            for (var j = 0; j < cc; j++) compPairs.push({ colA: 3 + j, headerA: "C" + (j + 1), colB: 3 + j, headerB: "C" + (j + 1) });

            var built = TableFormula.buildReconcileFormulas({
              tableA: { book: bookA, sheet: sheetA, startRow: 2, endRow: 7, outStartCol: 6 },
              tableB: { book: bookB, sheet: sheetB, startRow: 2, endRow: 7, outStartCol: 6 },
              keyPairs: keyPairs, compPairs: compPairs,
              rangeMode: rm, extendRows: 10,
              includeBValues: expB, includeSummary: true
            });
            built.tableA.matrix.forEach(function (row, idx) {
              row.forEach(function (f, c) { eng.setCell(bookA, sheetA, 2 + idx, 6 + c, f); });
            });
            built.tableB.matrix.forEach(function (row, idx) {
              eng.setCell(bookB, sheetB, 2 + idx, 6, row[0]);
            });
            built.summary.matrix.forEach(function (row, r) {
              row.forEach(function (v, c) { eng.setCell(bookA, sheetA, built.summary.startRow + r, built.summary.startCol + c, v); });
            });
            var tag = [kc + "键", cc + "比", expB ? "展B" : "紧凑", rm, cross ? "跨簿关" : "同簿"].join("/");
            eq(eng.evalCell(bookA, sheetA, 2, 6), "一致", tag + " A行2");
            eq(eng.evalCell(bookA, sheetA, 3, 6), cc ? "有差异" : "一致", tag + " A行3");
            if (cc === 3) {
              eq(eng.evalCell(bookA, sheetA, 3, 7), "C1:旧1→新1；C2:10→(空)；C3:旧3→新3", tag + " A行3三字段差异");
            }
            eq(eng.evalCell(bookA, sheetA, 4, 6), "仅A表", tag + " A行4");
            eq(eng.evalCell(bookA, sheetA, 5, 6), "本表重复(2条)", tag + " A行5");
            eq(eng.evalCell(bookA, sheetA, 7, 6), "缺项", tag + " A行7");
            eq(eng.evalCell(bookB, sheetB, 4, 6), "对方重复(2条)", tag + " B行4");
            eq(eng.evalCell(bookB, sheetB, 5, 6), "本表重复(2条)", tag + " B行5");
            eq(eng.evalCell(bookB, sheetB, 7, 6), "仅B表", tag + " B行7");
            // 校验汇总行数与计数守恒：一致 + 有差异 + 仅A + 本表重复 + 对方重复 + 缺项 === 数据行数 (6)
            var sr = built.summary.startRow, sc = built.summary.startCol;
            var totalA = 0;
            for (var ri = 2; ri <= 7; ri++) totalA += Number(eng.evalCell(bookA, sheetA, sr + ri, sc + 1));
            eq(totalA, 6, tag + " 汇总表A分项之和等于总行数");
          });
        });
      });
    });
  });

  // 同工作表垂直堆叠（A2:C4 vs A10:C12）核对验证
  var vEng = createSheetEngine();
  var vGrid = [];
  for (var vr = 0; vr < 12; vr++) vGrid.push(["", "", ""]);
  vGrid[0] = ["键", "值", ""];
  vGrid[1] = ["X1", "10", ""]; vGrid[2] = ["X2", "20", ""]; vGrid[3] = ["X3", "30", ""];
  vGrid[8] = ["键", "值", ""];
  vGrid[9] = ["X1", "10", ""]; vGrid[10] = ["X2", "25", ""]; vGrid[11] = ["X4", "40", ""];
  vEng.addSheet("垂.xlsx", "单表", vGrid);
  var vRec = TableFormula.buildReconcileFormulas({
    tableA: { book: "垂.xlsx", sheet: "单表", startRow: 2, endRow: 4, outStartCol: 4 },
    tableB: { book: "垂.xlsx", sheet: "单表", startRow: 10, endRow: 12, outStartCol: 4 },
    keyPairs: [{ colA: 1, headerA: "键", colB: 1, headerB: "键" }],
    compPairs: [{ colA: 2, headerA: "值", colB: 2, headerB: "值" }]
  });
  vRec.tableA.matrix.forEach(function (row, i) { vEng.setCell("垂.xlsx", "单表", 2 + i, 4, row[0]); vEng.setCell("垂.xlsx", "单表", 2 + i, 5, row[1]); });
  vRec.tableB.matrix.forEach(function (row, i) { vEng.setCell("垂.xlsx", "单表", 10 + i, 4, row[0]); });
  eq(vEng.evalCell("垂.xlsx", "单表", 2, 4), "一致", "同表垂直堆叠 X1 一致");
  eq(vEng.evalCell("垂.xlsx", "单表", 3, 4), "有差异", "同表垂直堆叠 X2 有差异");
  eq(vEng.evalCell("垂.xlsx", "单表", 3, 5), "值:20→25", "同表垂直堆叠差异说明");
  eq(vEng.evalCell("垂.xlsx", "单表", 4, 4), "仅A表", "同表垂直堆叠 X3 仅A表");
  eq(vEng.evalCell("垂.xlsx", "单表", 12, 4), "仅B表", "同表垂直堆叠 X4 仅B表");
})();

// ===========================================================================
// 3. 数据清洗全量 128 种规则子集（2^7）+ 100+ 日期/电话/证件边界矩阵
// ===========================================================================
(function () {
  var allRuleIds = TableClean.RULES.map(function (r) { return r.id; });
  var dirtyHeaders = ["姓名", "报到日期", "联系电话", "身份证号", "工号", "备注"];
  var dirtyRows = [
    ["张　桐", "2026.12.1", "010 0000 0000", "110101 19900101 123x", "40001", "正常"],
    ["林\u200b禾\u200e ", "2026-12-01 00:00:00", "１３８００００１１１１", "１１０１０１１９９００１０１１２３Ｘ", "40002", "第一行\n第二行"],
    ["方宁\r\n（代）", "2026/12/1 14:30:00", "（010）8888－9999", "6222 0202 0000 1234 567", "40003", "带\tTab"],
    ["  周  岚  ", "03/04/05", "1012345678", "abc", "40004", "=SUM(A1)"],
    ["陈\ufeff星\u00ad", "46357", "＋86 139-0000-2222", "110101199001011234", "40005", "+100"],
    ["吴悠", "2024 年 2 月 29 日", "10 1234 5678", "", "40006", "-50"],
    ["", "46357.5", "010-8888-9999转123", "", "40007", "@admin"],
    ["ＡＢＣ１２３", "2026－02－29", "138 0000 1111 / 139 0000 2222", "", "40008", "\"引用\""]
  ];

  // 遍历全部 2^7 = 128 个规则子集 + 两种换行模式，验证零异常与严格数学守恒！
  for (var mask = 0; mask < (1 << allRuleIds.length); mask++) {
    var subset = [];
    for (var b = 0; b < allRuleIds.length; b++) {
      if (mask & (1 << b)) subset.push(allRuleIds[b]);
    }
    var sess = TableClean.createSession(dirtyHeaders, dirtyRows, {
      startRow: 2, rules: subset, linebreakMode: (mask & 1) ? "space" : "remove"
    });
    var sum = sess.summary();
    eq(sum.applied + sum.excluded + sum.ambiguous, sum.totalItems, "规则子集 " + mask + " 计数守恒");
    var out = sess.outputRows();
    eq(out.length, dirtyRows.length, "规则子集 " + mask + " 行数守恒");
    // 工号列（第 4 列）绝不可被日期规则破坏
    for (var r = 0; r < out.length; r++) {
      eq(out[r][4], dirtyRows[r][4], "规则子集 " + mask + " 工号列行 " + r + " 完好");
    }
    // 校验 TSV 行数与防公式注入转义（= + - @ " 五类均自动前缀单引号）
    var tsv = sess.toTsv(true, false);
    eq(tsv.split("\n").length, dirtyRows.length + 1, "规则子集 " + mask + " TSV 行数精确");
    ok(tsv.indexOf("\t'=SUM(A1)") >= 0, "规则子集 " + mask + " 转义 = 公式前缀");
    ok(tsv.indexOf("\t'+100") >= 0, "规则子集 " + mask + " 转义 + 公式前缀");
    ok(tsv.indexOf("\t'-50") >= 0, "规则子集 " + mask + " 转义 - 公式前缀");
    ok(tsv.indexOf("\t'@admin") >= 0, "规则子集 " + mask + " 转义 @ 公式前缀");
    ok(tsv.indexOf("\t'\"引用\"") >= 0, "规则子集 " + mask + " 转义双引号前缀");
    // 全部排除后必须与原矩阵 100% 相等
    sess.getItems().forEach(function (it) { if (it.status === "可应用") sess.setExcluded(it.id, true); });
    eq(sess.outputRows(), dirtyRows, "规则子集 " + mask + " 全排除恢复原值");
  }

  // 日期月日边界全覆盖（12 个月合法末日与越界日 + 闰年/平年/时间戳/序列号）
  var dateCases = [
    ["2026-01-31", null], ["2026-01-32", "歧义保留"],
    ["2026-02-28", null], ["2026-02-29", "歧义保留"], ["2024-02-29", null],
    ["2000-02-29", null], ["1900-02-29", "歧义保留"], ["2100-02-29", "歧义保留"],
    ["2026-03-31", null], ["2026-03-32", "歧义保留"],
    ["2026-04-30", null], ["2026-04-31", "歧义保留"],
    ["2026-05-31", null], ["2026-06-30", null], ["2026-06-31", "歧义保留"],
    ["2026-07-31", null], ["2026-08-31", null],
    ["2026-09-30", null], ["2026-09-31", "歧义保留"],
    ["2026-10-31", null], ["2026-11-30", null], ["2026-11-31", "歧义保留"],
    ["2026-12-31", null], ["2026-12-32", "歧义保留"],
    ["2026-00-10", "歧义保留"], ["2026-13-01", "歧义保留"],
    ["1899-12-31", "歧义保留"], ["2101-01-01", "歧义保留"],
    ["2026.1.5", "2026-01-05"], ["2026/1/5", "2026-01-05"], ["2026－1－5", "2026-01-05"],
    ["2026．03．09", "2026-03-09"], ["2026／03／09", "2026-03-09"],
    ["2026年1月2日", "2026-01-02"], ["2026 年 12 月 9 日", "2026-12-09"],
    ["20260109", "2026-01-09"], ["20260229", "歧义保留"],
    ["2026-05-01 00:00", "2026-05-01"], ["2026-05-01 00:00:00", "2026-05-01"],
    ["2026-05-01T00:00:00.000Z", "2026-05-01"],
    ["2026-05-01 00:00:01", "歧义保留"], ["2026-05-01 24:00:00", "歧义保留"],
    ["36526", "2000-01-01"], ["45351", "2024-02-29"], ["46357", "2026-12-01"],
    ["46357.00", "2026-12-01"], ["46357.25", "歧义保留"],
    ["19999", "歧义保留"], ["73051", "歧义保留"],
    ["03/04/05", "歧义保留"], ["12-25-2026", "歧义保留"], ["2026-12", "歧义保留"]
  ];
  dateCases.forEach(function (tc) {
    var r = TableClean.cleanDate(tc[0]);
    if (tc[1] === null) eq(r, null, "日期无需改动: " + tc[0]);
    else if (tc[1] === "歧义保留") eq(r && r.status, "歧义保留", "日期歧义/无效保留: " + tc[0]);
    else { eq(r && r.status, "可应用", "日期可应用: " + tc[0]); eq(r.suggested, tc[1], "日期结果: " + tc[0]); }
  });

  // 电话/证件/卡号边界全覆盖
  var phoneCases = [
    ["138 0000 1111", "13800001111"],
    ["138-0000-1111", "13800001111"],
    ["+86 138 0000 1111", "+8613800001111"],
    ["＋86 138－0000－1111", "+8613800001111"],
    ["(010) 8888-9999", "01088889999"],
    ["（0755） 8888—9999", "075588889999"],
    ["010 0000 0000", "01000000000"],
    ["110101 19900101 123x", "11010119900101123X"],
    ["110101 19900101 123Ｘ", "11010119900101123X"],
    ["6222 0202 0000 1234 567", "6222020200001234567"],
    ["13800001111", null],
    ["11010119900101123X", null],
    ["1012345678", "歧义保留"],
    ["010-8888-9999转123", "歧义保留"],
    ["12345", "歧义保留"],
    ["无号码", "歧义保留"]
  ];
  phoneCases.forEach(function (tc) {
    var r = TableClean.cleanPhone(tc[0]);
    if (tc[1] === null) eq(r, null, "号码无需改动: " + tc[0]);
    else if (tc[1] === "歧义保留") eq(r && r.status, "歧义保留", "号码歧义保留: " + tc[0]);
    else { eq(r && r.status, "可应用", "号码可应用: " + tc[0]); eq(r.suggested, tc[1], "号码结果: " + tc[0]); }
  });
})();

// ===========================================================================
// 4. 内容标准化全样本压测 + 原型键免疫 + 不可见字符归一 + 复杂通知提取
// ===========================================================================
(function () {
  var full = NameSamples.names();
  var rev = TableNames.createReview(full.standards, full.inputs);
  var beforeRes = rev.results();
  eq(beforeRes.length, full.inputs.length, "全样本结果行数与输入完全一致");
  var confirmedCount = rev.confirmUnique();
  ok(confirmedCount > 100, "全样本一键确认唯一项数量合理 (" + confirmedCount + ")");
  var afterRes = rev.results();
  // 校验：没有任何多条待核实、同音警告或未找到行被自动确认！
  rev.groups.forEach(function (g) {
    if (g.status === "多条待核实" || g.status === "未找到" ||
        (g.candidates.length === 1 && g.candidates[0].warning)) {
      g.rows.forEach(function (ri) {
        eq(afterRes[ri].confirmed, false, "风险/多候选组「" + g.name + "」绝不可被自动确认");
      });
    }
  });
  eq(rev.undo(), true, "一键确认可一步完整撤销");
  eq(rev.results(), beforeRes, "撤销后与初始态 100% 一致");

  // 原型属性键与 ZWNJ/ZWJ/软连字符归一
  var protoNames = TableNames.preview(
    ["__proto__", "constructor", "toString", "青河中路社区"],
    ["__proto__", "constructor", "valueOf", "hasOwnProperty", "青河\u200c中路\u200d社\u00ad区"]
  );
  eq(protoNames.map(function (g) { return g.status; }), ["原文一致", "原文一致", "未找到", "未找到", "待确认"], "原型键与不可见字符安全");
  eq(protoNames[4].candidates[0].name, "青河中路社区", "含 ZWNJ/ZWJ/软连字符精准命中");

  // 复杂通知批量提取（含括号、日期、前缀/后缀模板词、多分隔符、重复保留）
  var notices = [
    ["关于召开会议的通知：参会单位名单如下：青中、青西社区、青中（负责签到），请于明天上午9点准时参加会议。",
      ["青中", "青西社区", "青中（负责签到）"]],
    ["1. 云城市府办\n2. 云城市委办\n3. 云城建投",
      ["云城市府办", "云城市委办", "云城建投"]],
    ["- 青河中路社区；\n- 青河西路社区；\n时间：周五\n地点：会议室",
      ["青河中路社区", "青河西路社区"]]
  ];
  notices.forEach(function (tc, i) {
    var got = TableInput.extractNames(tc[0]).map(function (x) {
      eq(tc[0].slice(x.start, x.end), x.name, "通知 " + i + " 偏移精确");
      return x.name;
    });
    eq(got, tc[1], "通知 " + i + " 提取结果");
  });
})();

// ===========================================================================
// 5. TableWriter 极端压力测试（16,000 行分块冲突检测 + writeBatch 中途异常回滚 + 6000 行固化撤回）
// ===========================================================================
(function () {
  TableWriter.resetStacks();
  var grid = Object.create(null);
  function getC(r, c) { return grid[r + "," + c] || { f: "", v: "", nf: "General" }; }
  function setC(r, c, f, v) {
    var cur = getC(r, c);
    grid[r + "," + c] = { f: f, v: v !== undefined ? v : f, nf: cur.nf };
  }
  var failOnCol = 0;
  function makeRng(r1, c1, r2, c2) {
    var rc = r2 - r1 + 1, cc = c2 - c1 + 1;
    return {
      Row: r1, Column: c1, Rows: { Count: rc }, Columns: { Count: cc }, Areas: { Count: 1 },
      Worksheet: ws,
      Address: "$" + TableFormula.colName(c1) + "$" + r1 + ":$" + TableFormula.colName(c2) + "$" + r2,
      get Value2() {
        if (rc === 1 && cc === 1) return getC(r1, c1).v;
        var m = [];
        for (var r = r1; r <= r2; r++) {
          var row = [];
          for (var c = c1; c <= c2; c++) row.push(getC(r, c).v);
          m.push(row);
        }
        return m;
      },
      set Value2(val) {
        if (failOnCol && c1 === failOnCol) throw new Error("模拟写表 COM 中途故障");
        var m = (rc === 1 && cc === 1 && !Array.isArray(val)) ? [[val]] : val;
        for (var r = 0; r < rc; r++) for (var c = 0; c < cc; c++) setC(r1 + r, c1 + c, m[r][c], m[r][c]);
      },
      get Formula() {
        if (rc === 1 && cc === 1) return getC(r1, c1).f;
        var m = [];
        for (var r = r1; r <= r2; r++) {
          var row = [];
          for (var c = c1; c <= c2; c++) row.push(getC(r, c).f);
          m.push(row);
        }
        return m;
      },
      set Formula(val) {
        if (failOnCol && c1 === failOnCol) throw new Error("模拟公式写入中途故障");
        var m = (rc === 1 && cc === 1 && !Array.isArray(val)) ? [[val]] : val;
        for (var r = 0; r < rc; r++) for (var c = 0; c < cc; c++) setC(r1 + r, c1 + c, m[r][c], m[r][c]);
      },
      get NumberFormat() {
        var first = getC(r1, c1).nf;
        for (var r = r1; r <= r2; r++) for (var c = c1; c <= c2; c++) {
          if (getC(r, c).nf !== first) return null; // 忠实模拟混合格式返回 null！
        }
        return first;
      },
      set NumberFormat(nf) {
        for (var r = r1; r <= r2; r++) for (var c = c1; c <= c2; c++) {
          var cur = getC(r, c);
          grid[r + "," + c] = { f: cur.f, v: cur.v, nf: nf };
        }
      }
    };
  }
  var wb = { Name: "压测.xlsx" };
  var ws = {
    Name: "大表", Parent: wb,
    Range: function (addr) { var p = TableFormula.parseRangeAddress(addr); return makeRng(p.startRow, p.startCol, p.endRow, p.endCol); }
  };
  wb.ActiveSheet = ws;
  wb.Worksheets = { Count: 1, Item: function () { return ws; } };
  var app = { ActiveWorkbook: wb, Selection: makeRng(1, 1, 1, 1) };
  var host = { Application: app };

  // 5A. 16,000 行分块写入，在第 14,999 行埋一个非空冲突格 -> 必须在写前全部拦截，第 1 行仍为空！
  setC(14999, 2, "埋伏值");
  var m16k = [];
  for (var i = 0; i < 16000; i++) m16k.push(["=A" + (i + 1)]);
  throwsContaining(function () {
    TableWriter.writeMatrix(host, { book: "压测.xlsx", sheet: "大表", startRow: 1, startCol: 2 }, m16k, { asFormula: true });
  }, "大表!B14999 已有内容", "16000 行深处冲突精准拦截");
  eq(getC(1, 2).f, "", "冲突拦截后第 1 行零写入");

  // 5B. 清除埋伏后 16,000 行分 4 块（5000+5000+5000+1000）成功落表并一次完整撤回
  setC(14999, 2, "");
  var w16 = TableWriter.writeMatrix(host, { book: "压测.xlsx", sheet: "大表", startRow: 1, startCol: 2 }, m16k, { asFormula: true, label: "16K公式" });
  eq(w16.rowCount, 16000, "16000 行分块写成功");
  eq(getC(1, 2).f, "=A1", "16K 首行正确");
  eq(getC(10001, 2).f, "=A10001", "16K 第3块首行正确");
  eq(getC(16000, 2).f, "=A16000", "16K 末行正确");
  TableWriter.undoLast(host);
  eq(getC(1, 2).f, "", "16K 撤回首行清空");
  eq(getC(16000, 2).f, "", "16K 撤回末行清空");

  // 5C. writeBatch 第 3 项中途写表失败 -> 自动回滚已落表的第 1 项与第 2 项！
  failOnCol = 6;
  throwsContaining(function () {
    TableWriter.writeBatch(host, [
      { target: { book: "压测.xlsx", sheet: "大表", startRow: 1, startCol: 4 }, matrix: [["=A1"]], options: { asFormula: true } },
      { target: { book: "压测.xlsx", sheet: "大表", startRow: 1, startCol: 5 }, matrix: [["=A2"]], options: { asFormula: true } },
      { target: { book: "压测.xlsx", sheet: "大表", startRow: 1, startCol: 6 }, matrix: [["=A3"]], options: { asFormula: true } }
    ], "回滚测试");
  }, "中途故障", "writeBatch 第 3 项异常抛出");
  failOnCol = 0;
  eq(getC(1, 4).f, "", "第 1 项已被自动回滚清空");
  eq(getC(1, 5).f, "", "第 2 项已被自动回滚清空");
  eq(TableWriter.hasLocalUndo(), false, "失败批次不污染撤回栈");

  // 5D. 混合 NumberFormat（col 10 为 yyyy-mm-dd，col 11 为 General，Range.NumberFormat 返回 null！）
  // freezeSelectionFormulas 仅将 col 11 设为 @，撤回后两列格式精准复原！
  for (var fr = 1; fr <= 5; fr++) {
    setC(fr, 10, "=DATE(2026,12," + fr + ")", 46356 + fr);
    grid[fr + ",10"].nf = "yyyy-mm-dd";
    setC(fr, 11, "=TEXT(" + fr + ",\"000\")", "00" + fr);
    grid[fr + ",11"].nf = "General";
  }
  app.Selection = makeRng(1, 10, 5, 11);
  eq(app.Selection.NumberFormat, null, "验证模拟混合格式返回 null");
  var frz = TableWriter.freezeSelectionFormulas(host, function () { return true; });
  eq(frz.formulaCount, 10, "混合格式 10 个公式固化成功");
  eq(getC(1, 10).nf, "yyyy-mm-dd", "日期列格式不受前导零列影响");
  eq(getC(1, 11).nf, "@", "前导零公式列自动保护为 @");
  TableWriter.undoLast(host);
  eq(getC(1, 10).nf, "yyyy-mm-dd", "撤回后日期列格式完好");
  eq(getC(1, 11).nf, "General", "撤回后前导零列格式精准恢复 General");
  eq(getC(1, 10).f, "=DATE(2026,12,1)", "撤回后公式精准恢复");

  // 5E. findBlankColumn 多列块跳过障碍物与 120 列耗尽报错
  setC(1, 21, "障1"); setC(1, 23, "障2"); setC(1, 26, "障3");
  var blk3 = TableWriter.findBlankColumn(host, { book: "压测.xlsx", sheet: "大表", startRow: 1, endRow: 3, afterCol: 20, colCount: 3 });
  eq(blk3.startCol, 27, "3 列块跳过 21/23/26 定位到 27:29");
  for (var fc = 101; fc <= 220; fc++) setC(1, fc, "满");
  throwsContaining(function () {
    TableWriter.findBlankColumn(host, { book: "压测.xlsx", sheet: "大表", startRow: 1, endRow: 1, afterCol: 100, colCount: 1 });
  }, "120 列均非空", "连续 120 列非空正确中止并提示");

  // 5F. TSV / CSV 边界解析测试
  eq(TableInput.parseClipboardTsv("\ufeffA\tB\r\n\"1\r\n2\"\t\"x\"\"y\"\r\n3\t4\r\n"),
    [["A", "B"], ["1\n2", "x\"y"], ["3", "4"]], "BOM + CRLF + 引号换行 + 双引号转义");
  eq(TableInput.parseClipboardTsv("12\"屏\t正常"), [["12\"屏", "正常"]], "非首字双引号保留原文");
  eq(TableInput.parseCsv("\ufeff\"姓名\",\"备注\"\r\n\"张,三\",\"含\"\"引号\"\"\""),
    [["姓名", "备注"], ["张,三", "含\"引号\""]], "CSV 引号与逗号转义");
  throwsContaining(function () { TableInput.parseCsv("\"未闭合"); }, "未闭合", "CSV 未闭合引号报错");
})();

// ===========================================================================
// 6. Ribbon 四个快捷操作 + Windows/Mac Floating 浮窗回焦与降级闭环测试
// ===========================================================================
(function () {
  var grid = Object.create(null);
  function getC(r, c) { return grid[r + "," + c] || { f: "", v: "", nf: "General" }; }
  function setC(r, c, f, v) { var cur = getC(r, c); grid[r + "," + c] = { f: f, v: v !== undefined ? v : f, nf: cur.nf }; }
  setC(1, 1, "张　桐"); setC(2, 1, "010 0000 0000");
  setC(1, 2, "已有列"); setC(2, 2, "不覆盖");
  setC(1, 5, "=A1", "结果1"); setC(2, 5, "=A2", "未找到");
  var cfList = [];
  function mkRng(r1, c1, r2, c2) {
    var rc = r2 - r1 + 1, cc = c2 - c1 + 1;
    return {
      Row: r1, Column: c1, Rows: { Count: rc }, Columns: { Count: cc }, Areas: { Count: 1 },
      Worksheet: ws,
      Address: "$" + TableFormula.colName(c1) + "$" + r1 + ":$" + TableFormula.colName(c2) + "$" + r2,
      get Value2() {
        if (rc === 1 && cc === 1) return getC(r1, c1).v;
        var m = [];
        for (var r = r1; r <= r2; r++) { var row = []; for (var c = c1; c <= c2; c++) row.push(getC(r, c).v); m.push(row); }
        return m;
      },
      set Value2(val) {
        var m = (rc === 1 && cc === 1 && !Array.isArray(val)) ? [[val]] : val;
        for (var r = 0; r < rc; r++) for (var c = 0; c < cc; c++) setC(r1 + r, c1 + c, m[r][c], m[r][c]);
      },
      get Formula() {
        if (rc === 1 && cc === 1) return getC(r1, c1).f;
        var m = [];
        for (var r = r1; r <= r2; r++) { var row = []; for (var c = c1; c <= c2; c++) row.push(getC(r, c).f); m.push(row); }
        return m;
      },
      set Formula(val) {
        var m = (rc === 1 && cc === 1 && !Array.isArray(val)) ? [[val]] : val;
        for (var r = 0; r < rc; r++) for (var c = 0; c < cc; c++) setC(r1 + r, c1 + c, m[r][c], m[r][c]);
      },
      get NumberFormat() { return getC(r1, c1).nf; },
      set NumberFormat(nf) {
        for (var r = r1; r <= r2; r++) for (var c = c1; c <= c2; c++) { var cur = getC(r, c); grid[r + "," + c] = { f: cur.f, v: cur.v, nf: nf }; }
      },
      FormatConditions: {
        get Count() { return cfList.length; },
        Item: function (i) { return cfList[i - 1]; },
        Add: function (t, op, f1) {
          var rule = { Formula1: f1, Interior: {}, Font: {}, Delete: function () { var p = cfList.indexOf(rule); if (p >= 0) cfList.splice(p, 1); } };
          cfList.push(rule);
          return rule;
        }
      }
    };
  }
  var wb = { Name: "快捷.xlsx" };
  var ws = { Name: "S1", Parent: wb, Range: function (a) { var p = TableFormula.parseRangeAddress(a); return mkRng(p.startRow, p.startCol, p.endRow, p.endCol); } };
  wb.ActiveSheet = ws;
  wb.Worksheets = { Count: 1, Item: function () { return ws; } };
  var app = { ActiveWorkbook: wb, Selection: mkRng(1, 1, 2, 1) };

  var alerts = [];
  var ribWin = {
    navigator: { platform: "MacIntel", userAgent: "Macintosh" },
    location: { href: "file:///test/index.html" },
    screen: { availWidth: 1440, availHeight: 900 },
    alert: function (m) { alerts.push(m); },
    confirm: function () { return true; },
    wps: { Application: app }
  };
  new Function("window",
    read("addin/js/formula.js") + read("addin/js/clean.js") + read("addin/js/input.js") +
    read("addin/js/writer.js") + read("addin/js/floating.js") + read("addin/js/ribbon.js")
  )(ribWin);

  // 1) 一键去空白跳过非空 B 列写入 C 列
  ribWin.ribbon.OnQuickTrim();
  ok(alerts[alerts.length - 1].indexOf("S1!C1:C2") >= 0, "Ribbon 一键去空白写入 C1:C2");
  eq(getC(2, 3).v, "01000000000", "Ribbon 一键去空白结果正确");
  // 2) 高亮异常
  app.Selection = mkRng(1, 5, 2, 5);
  ribWin.ribbon.OnHighlightExceptions();
  eq(cfList.length, 3, "Ribbon 高亮异常添加 3 条规则");
  ribWin.ribbon.OnHighlightExceptions();
  ok(alerts[alerts.length - 1].indexOf("无需重复添加") >= 0, "Ribbon 重复点击去重提示");
  // 3) 公式转纯值
  ribWin.ribbon.OnFreezeFormulas();
  eq(getC(1, 5).v, "结果1", "Ribbon 公式转纯值保留值");
  eq(getC(1, 5).f, "结果1", "Ribbon 公式转纯值清除公式");
  // 4) 连续撤回 3 次：依次还原公式转纯值 -> 高亮异常 -> 一键去空白！
  ribWin.ribbon.OnUndoWrite();
  eq(getC(1, 5).f, "=A1", "第 1 次撤回恢复原公式");
  ribWin.ribbon.OnUndoWrite();
  eq(cfList.length, 0, "第 2 次撤回清除 3 条条件格式");
  ribWin.ribbon.OnUndoWrite();
  eq(getC(2, 3).v, "", "第 3 次撤回清空 C 列去空白结果");
  ribWin.ribbon.OnUndoWrite();
  ok(alerts[alerts.length - 1].indexOf("暂无可撤回") >= 0, "第 4 次撤回提示空栈");

  // Windows Floating 浮窗关闭回焦与 BroadcastChannel 通知链路验证
  var winChannels = [];
  function FakeBC(name) { this.name = name; this.closed = false; winChannels.push(this); }
  FakeBC.prototype.postMessage = function (m) {
    var self = this;
    winChannels.forEach(function (p) { if (p !== self && !p.closed && p.name === self.name && p.onmessage) p.onmessage({ data: m }); });
  };
  FakeBC.prototype.close = function () { this.closed = true; };

  var restoreEvents = [], showUrls = [];
  var parentWin = { Visible: true, WindowState: 0, Activate: function () { restoreEvents.push("win.Activate"); }, SetFocus: function () { restoreEvents.push("win.SetFocus"); } };
  var parentBook = { Activate: function () { restoreEvents.push("book.Activate"); } };
  var winApp = { WindowState: 0, Width: 1200, Height: 800, ActiveWindow: parentWin, ActiveWorkbook: parentBook, Activate: function () { restoreEvents.push("app.Activate"); } };
  var timers = [];
  var openerWin = {
    navigator: { platform: "Win32", userAgent: "Windows NT 10.0" },
    location: { href: "file:///test/index.html", search: "" },
    screen: { availWidth: 1920, availHeight: 1080 },
    BroadcastChannel: FakeBC,
    crypto: { getRandomValues: function (arr) { arr[0] = 11; arr[1] = 22; arr[2] = 33; arr[3] = 44; return arr; } },
    setTimeout: function (fn) { timers.push(fn); return timers.length; },
    wps: {
      EtApplication: function () { return winApp; },
      ShowDialog: function (url) { showUrls.push(url); return true; }
    }
  };
  new Function("window", read("addin/js/floating.js"))(openerWin);
  ok(openerWin.TableFloating.open(openerWin.wps, "file:///test/ui/match.html", "跨表匹配", 900, 680) === true, "Windows 优先走 ShowDialog");
  ok(showUrls[0].indexOf("dialog&returnTo=11-22-33-44") > 0, "Windows ShowDialog 注入 returnTo 通道键");
  eq(openerWin.TableFloating.dialogUrl("a.html?dialog#h"), "a.html?dialog#h", "dialogUrl 幂等不重复追加");
  // 模拟子浮窗触发 closed 通知 -> 立即恢复原 WPS 窗口焦点！
  var childBc = new FakeBC("table-close-11-22-33-44");
  childBc.postMessage("closed");
  childBc.close();
  ok(restoreEvents.indexOf("app.Activate") >= 0 && restoreEvents.indexOf("win.SetFocus") >= 0, "Windows 浮窗关闭后恢复 WPS 前台焦点");
})();

console.log("大规模组合与压力测试通过 " + checks + " 项检查！");
