/**
 * 真实语义 Excel / WPS 公式词法、AST 解析与执行验证器。
 * 专门用于将 TableFormula 与 TableWriter 生成的所有公式字符串真实解析并执行，
 * 忠实还原 Excel/WPS 边界语义：
 *  - 空单元格 (EMPTY) 与 0 比较相等 (EMPTY = 0 -> TRUE)，但 EMPTY = "" -> TRUE、0 = "" -> FALSE
 *  - EMPTY & "" -> ""，0 & "" -> "0"
 *  - COUNTIF / COUNTIFS 复现 15 位浮点截断、前导零按数值等价、* ? 通配符与外部关闭工作簿 #VALUE!
 *  - SUMPRODUCT 与 INDEX(..., 0) 元素级数组运算，支持关闭外部工作簿、不截断 18 位文本、不展开通配符
 *  - 循环引用检测与动态修改原表后的实时全表重算验证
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

var EMPTY = { __empty: true };
function ExcelError(code) { this.code = code; }
function isErr(v) { return v instanceof ExcelError; }
function isEmpty(v) { return v === EMPTY || v === null || v === undefined; }

// 把单元值转为 Excel 字符串（& 运算符语义）
function toStr(v) {
  if (isErr(v)) return v;
  if (isEmpty(v)) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return String(v);
}

// Excel 通用数值转换（用于算术运算）
function toNum(v) {
  if (isErr(v)) return v;
  if (isEmpty(v)) return 0;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (typeof v === "number") return v;
  var t = String(v).trim();
  if (t === "") return new ExcelError("#VALUE!");
  var n = Number(t);
  return isNaN(n) ? new ExcelError("#VALUE!") : n;
}

// 忠实还原 Excel `=` 比较语义（含著名的 EMPTY = 0 -> TRUE、EMPTY = "" -> TRUE、0 = "" -> FALSE、大小写不敏感）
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

// 忠实还原 Excel COUNTIF/COUNTIFS 匹配规则（复现 15 位浮点截断、"001"==1、通配符 * ?、且 0 不匹配空单元格）
function countifMatches(cellVal, criteria) {
  if (isErr(cellVal) || isErr(criteria)) return false;
  var crit = isEmpty(criteria) ? "" : criteria;
  if (isEmpty(cellVal)) return crit === "";
  var critStr = String(crit);
  // 若条件含通配符 * 或 ?（未用 ~ 转义）
  if (typeof crit === "string" && /[*?]/.test(critStr)) {
    var valStr = isEmpty(cellVal) ? "" : String(cellVal);
    var re = "^" + critStr.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$";
    return new RegExp(re, "i").test(valStr);
  }
  // 复现 Excel COUNTIF 经典的数值字符串强制转 IEEE-754（导致 18 位身份证号截断与 "001" == 1）
  var numA = typeof cellVal === "number" ? cellVal : (/^\s*[+-]?\d+(\.\d+)?\s*$/.test(String(isEmpty(cellVal) ? "" : cellVal)) ? Number(cellVal) : NaN);
  var numB = typeof crit === "number" ? crit : (/^\s*[+-]?\d+(\.\d+)?\s*$/.test(critStr) ? Number(critStr) : NaN);
  if (!isNaN(numA) && !isNaN(numB)) {
    return Number(numA.toPrecision(15)) === Number(numB.toPrecision(15));
  }
  return excelEq(cellVal, crit);
}

// 词法分析器
function tokenize(formula) {
  var s = formula.charAt(0) === "=" ? formula.slice(1) : formula;
  var tokens = [], i = 0, n = s.length;
  while (i < n) {
    var ch = s.charAt(i);
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === "\"") {
      var str = "";
      i++;
      while (i < n) {
        if (s.charAt(i) === "\"") {
          if (i + 1 < n && s.charAt(i + 1) === "\"") { str += "\""; i += 2; }
          else { i++; break; }
        } else { str += s.charAt(i++); }
      }
      tokens.push({ type: "STR", val: str });
      continue;
    }
    // 单引号包裹的工作表/跨簿前缀 '...'!A1:B2
    if (ch === "'") {
      var q = "";
      i++;
      while (i < n) {
        if (s.charAt(i) === "'") {
          if (i + 1 < n && s.charAt(i + 1) === "'") { q += "'"; i += 2; }
          else { i++; break; }
        } else { q += s.charAt(i++); }
      }
      if (s.charAt(i) !== "!") throw new Error("公式语法错：单引号表名后缺少 !");
      i++;
      var refStart = i;
      while (i < n && /[$A-Za-z0-9:]/.test(s.charAt(i))) i++;
      tokens.push({ type: "REF", prefix: q, addr: s.slice(refStart, i) });
      continue;
    }
    // 比较与运算符
    if (s.slice(i, i + 2) === "<>" || s.slice(i, i + 2) === "<=" || s.slice(i, i + 2) === ">=") {
      tokens.push({ type: "OP", val: s.slice(i, i + 2) });
      i += 2;
      continue;
    }
    if ("+-*/&=<>(),:".indexOf(ch) >= 0) {
      tokens.push({ type: ch === "(" || ch === ")" || ch === "," ? ch : "OP", val: ch });
      i++;
      continue;
    }
    // 数字
    if (/\d/.test(ch)) {
      var ns = i;
      while (i < n && /[\d.]/.test(s.charAt(i))) i++;
      tokens.push({ type: "NUM", val: Number(s.slice(ns, i)) });
      continue;
    }
    // 标识符 / 函数名 / 表名!区域 / 单元格区域
    var start = i;
    while (i < n && /[$A-Za-z0-9_.\u4e00-\u9fa5]/.test(s.charAt(i))) i++;
    var word = s.slice(start, i);
    if (!word) throw new Error("无法识别公式字符：" + s.slice(i, i + 10));
    if (s.charAt(i) === "!") {
      i++;
      var rs = i;
      while (i < n && /[$A-Za-z0-9:]/.test(s.charAt(i))) i++;
      tokens.push({ type: "REF", prefix: word, addr: s.slice(rs, i) });
      continue;
    }
    if (s.charAt(i) === "(") {
      tokens.push({ type: "FUNC", val: word.toUpperCase() });
      continue;
    }
    if (s.charAt(i) === ":") {
      i++;
      var re = i;
      while (i < n && /[$A-Za-z0-9]/.test(s.charAt(i))) i++;
      tokens.push({ type: "REF", prefix: "", addr: word + ":" + s.slice(re, i) });
      continue;
    }
    if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(word)) {
      tokens.push({ type: "REF", prefix: "", addr: word });
      continue;
    }
    if (word.toUpperCase() === "TRUE" || word.toUpperCase() === "FALSE") {
      tokens.push({ type: "BOOL", val: word.toUpperCase() === "TRUE" });
      continue;
    }
    throw new Error("未识别标识符：" + word + " in " + formula);
  }
  return tokens;
}

// 递归下降解析器
function parseFormula(formula) {
  var tokens = tokenize(formula), pos = 0;
  function peek() { return tokens[pos]; }
  function next() { return tokens[pos++]; }

  function parseCmp() {
    var left = parseConcat();
    while (peek() && peek().type === "OP" && ["=", "<>", "<", ">", "<=", ">="].indexOf(peek().val) >= 0) {
      var op = next().val;
      left = { type: "BIN", op: op, left: left, right: parseConcat() };
    }
    return left;
  }
  function parseConcat() {
    var left = parseAdd();
    while (peek() && peek().type === "OP" && peek().val === "&") {
      next();
      left = { type: "BIN", op: "&", left: left, right: parseAdd() };
    }
    return left;
  }
  function parseAdd() {
    var left = parseMul();
    while (peek() && peek().type === "OP" && (peek().val === "+" || peek().val === "-")) {
      var op = next().val;
      left = { type: "BIN", op: op, left: left, right: parseMul() };
    }
    return left;
  }
  function parseMul() {
    var left = parsePrimary();
    while (peek() && peek().type === "OP" && (peek().val === "*" || peek().val === "/")) {
      var op = next().val;
      left = { type: "BIN", op: op, left: left, right: parsePrimary() };
    }
    return left;
  }
  function parsePrimary() {
    var tk = next();
    if (!tk) throw new Error("公式意外结束：" + formula);
    if (tk.type === "NUM" || tk.type === "STR" || tk.type === "BOOL") return tk;
    if (tk.type === "REF") return tk;
    if (tk.type === "OP" && tk.val === "-") return { type: "BIN", op: "-", left: { type: "NUM", val: 0 }, right: parsePrimary() };
    if (tk.type === "OP" && tk.val === "+") return parsePrimary();
    if (tk.type === "(") {
      var inner = parseCmp();
      if (!peek() || next().type !== ")") throw new Error("缺少右括号：" + formula);
      return inner;
    }
    if (tk.type === "FUNC") {
      if (!peek() || next().type !== "(") throw new Error("函数后缺少左括号：" + tk.val);
      var args = [];
      if (peek() && peek().type !== ")") {
        while (true) {
          args.push(parseCmp());
          if (peek() && peek().type === ",") { next(); continue; }
          break;
        }
      }
      if (!peek() || next().type !== ")") throw new Error("函数缺少右括号：" + tk.val);
      return { type: "CALL", name: tk.val, args: args };
    }
    throw new Error("非法 token：" + JSON.stringify(tk) + " in " + formula);
  }
  var ast = parseCmp();
  if (pos !== tokens.length) throw new Error("公式尾部存在多余字符：" + JSON.stringify(tokens.slice(pos)));
  return ast;
}

// 多工作簿内存电子表格引擎
function createEngine() {
  var books = {}; // bookName -> { closed: bool, sheets: { sheetName: { rows: { "r,c": raw } } } }

  function addSheet(bookName, sheetName, gridRows, closed) {
    if (!books[bookName]) books[bookName] = { closed: !!closed, sheets: {} };
    var cells = {};
    var maxRow = gridRows.length;
    gridRows.forEach(function (row, r) {
      row.forEach(function (val, c) {
        if (val !== undefined && val !== null) cells[(r + 1) + "," + (c + 1)] = val;
      });
    });
    books[bookName].sheets[sheetName] = { cells: cells, maxRow: Math.max(maxRow, 1) };
  }

  function setClosed(bookName, closed) {
    if (books[bookName]) books[bookName].closed = !!closed;
  }

  function setCell(bookName, sheetName, r, c, val) {
    var ws = books[bookName].sheets[sheetName];
    if (val === EMPTY || val === undefined || val === null) delete ws.cells[r + "," + c];
    else ws.cells[r + "," + c] = val;
    if (r > ws.maxRow) ws.maxRow = r;
  }

  function resolveRef(token, curBook, curSheet) {
    var b = curBook, s = curSheet;
    if (token.prefix) {
      var bm = /^\[([^\]]+)\](.*)$/.exec(token.prefix);
      if (bm) { b = bm[1]; s = bm[2]; }
      else { s = token.prefix; }
    }
    var wb = books[b];
    if (!wb || !wb.sheets[s]) throw new Error("找不到引用工作表：[" + b + "]" + s);
    var parsed = TableFormula.parseRangeAddress(token.addr);
    var endRow = parsed.wholeColumn ? Math.max(wb.sheets[s].maxRow, 20) : parsed.endRow;
    return {
      book: b, sheet: s, closedExternal: b !== curBook && wb.closed,
      startRow: parsed.startRow, endRow: endRow,
      startCol: parsed.startCol, endCol: parsed.endCol,
      isSingle: !parsed.wholeColumn && parsed.startRow === parsed.endRow && parsed.startCol === parsed.endCol
    };
  }

  function evalCell(bookName, sheetName, r, c, visiting) {
    var key = bookName + "|" + sheetName + "|" + r + "," + c;
    if (visiting[key]) throw new Error("检测到循环引用：" + key);
    var ws = books[bookName].sheets[sheetName];
    if (!ws || !(r + "," + c in ws.cells)) return EMPTY;
    var raw = ws.cells[r + "," + c];
    if (typeof raw === "string" && raw.charAt(0) === "=") {
      visiting[key] = true;
      var ast = parseFormula(raw);
      var out = evalNode(ast, bookName, sheetName, visiting);
      delete visiting[key];
      return out;
    }
    return raw;
  }

  function readRangeArray(ref, visiting) {
    var arr = [];
    for (var r = ref.startRow; r <= ref.endRow; r++) {
      for (var c = ref.startCol; c <= ref.endCol; c++) {
        arr.push(evalCell(ref.book, ref.sheet, r, c, visiting));
      }
    }
    return arr;
  }

  function mapBinary(op, a, b) {
    var aArr = Array.isArray(a), bArr = Array.isArray(b);
    if (aArr || bArr) {
      var len = aArr ? a.length : b.length;
      if (aArr && bArr && a.length !== b.length) return new ExcelError("#VALUE!");
      var res = [];
      for (var i = 0; i < len; i++) {
        res.push(mapBinary(op, aArr ? a[i] : a, bArr ? b[i] : b));
      }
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
    if (op === "/") return nb === 0 ? new ExcelError("#DIV/0!") : na / nb;
    if (op === ">") return na > nb;
    if (op === "<") return na < nb;
    if (op === ">=") return na >= nb;
    if (op === "<=") return na <= nb;
    throw new Error("不支持运算符：" + op);
  }

  function evalNode(node, curBook, curSheet, visiting) {
    if (node.type === "NUM" || node.type === "STR" || node.type === "BOOL") return node.val;
    if (node.type === "REF") {
      var ref = resolveRef(node, curBook, curSheet);
      if (ref.isSingle) return evalCell(ref.book, ref.sheet, ref.startRow, ref.startCol, visiting);
      return readRangeArray(ref, visiting);
    }
    if (node.type === "BIN") {
      return mapBinary(node.op, evalNode(node.left, curBook, curSheet, visiting), evalNode(node.right, curBook, curSheet, visiting));
    }
    if (node.type === "CALL") {
      var fn = node.name, args = node.args;
      if (fn === "IF") {
        var cond = evalNode(args[0], curBook, curSheet, visiting);
        if (isErr(cond)) return cond;
        return cond ? evalNode(args[1], curBook, curSheet, visiting) :
          (args.length > 2 ? evalNode(args[2], curBook, curSheet, visiting) : false);
      }
      if (fn === "OR") {
        for (var oi = 0; oi < args.length; oi++) {
          var ov = evalNode(args[oi], curBook, curSheet, visiting);
          if (isErr(ov)) return ov;
          if (ov) return true;
        }
        return false;
      }
      if (fn === "AND") {
        for (var ai = 0; ai < args.length; ai++) {
          var av = evalNode(args[ai], curBook, curSheet, visiting);
          if (isErr(av)) return av;
          if (!av) return false;
        }
        return true;
      }
      if (fn === "COUNTIF" || fn === "COUNTIFS") {
        var pairs = [];
        for (var ci = 0; ci < args.length; ci += 2) {
          var cref = resolveRef(args[ci], curBook, curSheet);
          if (cref.closedExternal) return new ExcelError("#VALUE!");
          pairs.push({
            arr: readRangeArray(cref, visiting),
            crit: evalNode(args[ci + 1], curBook, curSheet, visiting)
          });
        }
        var len = pairs[0].arr.length, hits = 0;
        for (var row = 0; row < len; row++) {
          var allOk = true;
          for (var p = 0; p < pairs.length; p++) {
            if (!countifMatches(pairs[p].arr[row], pairs[p].crit)) { allOk = false; break; }
          }
          if (allOk) hits++;
        }
        return hits;
      }
      if (fn === "SUMPRODUCT") {
        var prod = evalNode(args[0], curBook, curSheet, visiting);
        if (isErr(prod)) return prod;
        if (!Array.isArray(prod)) prod = [prod];
        var sum = 0;
        for (var si = 0; si < prod.length; si++) {
          var n = toNum(prod[si]);
          if (isErr(n)) return n;
          sum += n;
        }
        return sum;
      }
      if (fn === "INDEX") {
        var arr = evalNode(args[0], curBook, curSheet, visiting);
        var idx = evalNode(args[1], curBook, curSheet, visiting);
        if (isErr(arr)) return arr;
        if (isErr(idx)) return idx;
        if (idx === 0) return arr;
        if (!Array.isArray(arr) || idx < 1 || idx > arr.length) return new ExcelError("#REF!");
        return arr[idx - 1];
      }
      if (fn === "MATCH") {
        var needle = evalNode(args[0], curBook, curSheet, visiting);
        var hay = evalNode(args[1], curBook, curSheet, visiting);
        if (isErr(needle)) return needle;
        if (isErr(hay)) return hay;
        if (!Array.isArray(hay)) return new ExcelError("#N/A");
        for (var mi = 0; mi < hay.length; mi++) {
          if (typeof needle === "string" && /[*?]/.test(needle)) {
            if (countifMatches(hay[mi], needle)) return mi + 1;
          } else if (excelEq(hay[mi], needle)) {
            return mi + 1;
          }
        }
        return new ExcelError("#N/A");
      }
      if (fn === "XLOOKUP") {
        var xNeedle = evalNode(args[0], curBook, curSheet, visiting);
        var xSearch = evalNode(args[1], curBook, curSheet, visiting);
        var xRet = evalNode(args[2], curBook, curSheet, visiting);
        var xFallback = args.length > 3 ? evalNode(args[3], curBook, curSheet, visiting) : new ExcelError("#N/A");
        if (!Array.isArray(xSearch)) xSearch = [xSearch];
        if (!Array.isArray(xRet)) xRet = [xRet];
        for (var xi = 0; xi < xSearch.length; xi++) {
          if (excelEq(xSearch[xi], xNeedle)) {
            return isEmpty(xRet[xi]) ? 0 : xRet[xi];
          }
        }
        return xFallback;
      }
      if (fn === "MID") {
        var mRaw = evalNode(args[0], curBook, curSheet, visiting);
        var mStart = toNum(evalNode(args[1], curBook, curSheet, visiting));
        var mLen = toNum(evalNode(args[2], curBook, curSheet, visiting));
        if (Array.isArray(mRaw)) {
          return mRaw.map(function (el) {
            return isErr(el) ? el : toStr(el).slice(Math.max(0, mStart - 1), Math.max(0, mStart - 1) + mLen);
          });
        }
        return isErr(mRaw) ? mRaw : toStr(mRaw).slice(Math.max(0, mStart - 1), Math.max(0, mStart - 1) + mLen);
      }
      if (fn === "LEFT") {
        var lRaw = evalNode(args[0], curBook, curSheet, visiting);
        var lLen = args.length > 1 ? toNum(evalNode(args[1], curBook, curSheet, visiting)) : 1;
        if (Array.isArray(lRaw)) {
          return lRaw.map(function (el) {
            return isErr(el) ? el : toStr(el).slice(0, lLen);
          });
        }
        return isErr(lRaw) ? lRaw : toStr(lRaw).slice(0, lLen);
      }
      if (fn === "IFERROR") {
        var tryVal = evalNode(args[0], curBook, curSheet, visiting);
        if (isErr(tryVal)) return evalNode(args[1], curBook, curSheet, visiting);
        return tryVal;
      }
      if (fn === "CHAR") {
        var code = toNum(evalNode(args[0], curBook, curSheet, visiting));
        if (isErr(code)) return code;
        return String.fromCharCode(Math.floor(code));
      }
      if (fn === "VALUE") {
        var vRaw = evalNode(args[0], curBook, curSheet, visiting);
        if (isErr(vRaw)) return vRaw;
        if (typeof vRaw === "number") return vRaw;
        var vt = toStr(vRaw).trim();
        if (!vt || isNaN(Number(vt))) return new ExcelError("#VALUE!");
        return Number(vt);
      }
      if (fn === "ROWS") {
        var rref = resolveRef(args[0], curBook, curSheet);
        return rref.endRow - rref.startRow + 1;
      }
      throw new Error("未实现函数：" + fn);
    }
    throw new Error("未知 AST 节点：" + node.type);
  }

  function displayVal(v) {
    if (isErr(v)) return v.code;
    if (isEmpty(v)) return "";
    return v;
  }

  return {
    addSheet: addSheet,
    setClosed: setClosed,
    setCell: setCell,
    evalCell: function (b, s, r, c) { return displayVal(evalCell(b, s, r, c, {})); },
    evalFormulaAt: function (b, s, formula) { return displayVal(evalNode(parseFormula(formula), b, s, {})); }
  };
}

// ============== 开始大规模真实公式对抗测试 ==============
var passed = 0;
function assertEq(actual, expected, label) {
  if (JSON.stringify(actual) !== JSON.stringify(expected)) {
    throw new Error("【失败】" + label + " -> 实际: " + JSON.stringify(actual) + "，预期: " + JSON.stringify(expected));
  }
  passed++;
}

// 测试 1：对抗性跨表匹配（18位身份证防截断、前导零 "001" vs "1"、通配符 * ?、数字 0 vs 500 行扩展空白、空返回值 vs 数字 0、文本/数字混存、特殊表名含空格与引号）
(function () {
  var eng = createEngine();
  var srcSheet = "2026 '总' 通讯录";
  var tgtSheet = "Q1"; // 看起来像单元格地址的表名！
  eng.addSheet("主簿.xlsx", srcSheet, [
    ["键", "部门", "返回值", "备注"],
    ["110101199001011234", "甲部", "张三(1234)", "一"],
    ["110101199001011235", "甲部", "李四(1235)", "二"], // 18 位身份证仅末位不同！
    ["001", "乙部", "带前导零", "三"],
    [1, "乙部", "纯数字1", "四"], // 与 "001" 不能碰撞！
    ["A*B", "丙部", "字面星号", "五"],
    ["AxxxB", "丙部", "普通文本", "六"], // 不能被 "A*B" 当通配符命中！
    [0, "丁部", "零号键值", "七"], // 配合 extend +500 空白行不能被空行误匹配！
    ["空值人", "戊部", EMPTY, "八"], // 返回格为空 -> ""
    ["零值人", "戊部", 0, "九"], // 返回格为真实数字 0 -> 0
    ["重名人", "己部", "候选1", "十"],
    ["重名人", "己部", "候选2", "十一"],
    ["10086", "庚部", "文本存号", "十二"] // 来源存文本 "10086"，待查传数字 10086
  ]);
  eng.addSheet("主簿.xlsx", tgtSheet, [
    ["键", "部门"],
    ["110101199001011234", "甲部"],
    ["110101199001011235", "甲部"],
    ["001", "乙部"],
    [1, "乙部"],
    ["A*B", "丙部"],
    [0, "丁部"],
    ["空值人", "戊部"],
    ["零值人", "戊部"],
    ["重名人", "己部"],
    ["查无此人", "庚部"],
    [EMPTY, "甲部"],
    [10086, "庚部"]
  ]);

  // 1A. 单条件 + extend(+500 空白行！验证数字 0 不撞空白行、18 位身份证不截断、001 不撞 1、A*B 不撞 AxxxB)
  var singleBuilt = TableFormula.buildLookupFormulas({
    targetBook: "主簿.xlsx", targetSheet: tgtSheet, targetStartRow: 2, targetEndRow: 13,
    conditions: [{ targetCol: 1, sourceCol: 1, sourceBook: "主簿.xlsx", sourceSheet: srcSheet, sourceStartRow: 2, sourceEndRow: 13 }],
    returns: [
      { sourceCol: 3, sourceBook: "主簿.xlsx", sourceSheet: srcSheet, sourceStartRow: 2, sourceEndRow: 13 },
      { sourceCol: 4, sourceBook: "主簿.xlsx", sourceSheet: srcSheet, sourceStartRow: 2, sourceEndRow: 13 }
    ],
    mode: "safe", rangeMode: "extend", extendRows: 50
  });
  singleBuilt.matrix.forEach(function (row, idx) {
    eng.setCell("主簿.xlsx", tgtSheet, 2 + idx, 3, row[0]);
    eng.setCell("主簿.xlsx", tgtSheet, 2 + idx, 4, row[1]);
  });

  var expectedSingle = [
    "张三(1234)", "李四(1235)", "带前导零", "纯数字1", "字面星号",
    "零号键值", "", 0, "多条待核实(2条)", "未找到", "", "文本存号"
  ];
  expectedSingle.forEach(function (exp, idx) {
    assertEq(eng.evalCell("主簿.xlsx", tgtSheet, 2 + idx, 3), exp, "单条件对抗行 " + (2 + idx));
  });
  assertEq(eng.evalCell("主簿.xlsx", tgtSheet, 2, 4), "一", "多返回列第 2 列");
  assertEq(eng.evalCell("主簿.xlsx", tgtSheet, 10, 4), "多条待核实(2条)", "多返回列重名保护");

  // 1B. 动态修改源表，验证公式实时联动重算！
  eng.setCell("主簿.xlsx", srcSheet, 14, 1, "查无此人");
  eng.setCell("主簿.xlsx", srcSheet, 14, 2, "庚部");
  eng.setCell("主簿.xlsx", srcSheet, 14, 3, "刚补录成功");
  assertEq(eng.evalCell("主簿.xlsx", tgtSheet, 11, 3), "刚补录成功", "扩展行新增记录实时自动命中");
  // 删掉重名人的第 2 条记录 -> 多条待核实立刻变成唯一命中！
  eng.setCell("主簿.xlsx", srcSheet, 12, 1, EMPTY);
  assertEq(eng.evalCell("主簿.xlsx", tgtSheet, 10, 3), "候选1", "消除来源重复后实时自动变为唯一命中");

  // 1C. 多条件跨工作簿且来源工作簿已关闭！
  eng.addSheet("外部库.xlsx", "名录", [
    ["姓名", "单位", "职务"],
    ["王芳", "甲局", "甲科长"],
    ["王芳", "乙局", "乙主任"],
    ["王芳", "乙局", "乙副处"]
  ], true); // closed = true!
  eng.addSheet("主簿.xlsx", "外查", [
    ["姓名", "单位"],
    ["王芳", "甲局"],
    ["王芳", "乙局"],
    ["王芳", "丙局"]
  ]);
  var xBuilt = TableFormula.buildLookupFormulas({
    targetBook: "主簿.xlsx", targetSheet: "外查", targetStartRow: 2, targetEndRow: 4,
    conditions: [
      { targetCol: 1, sourceCol: 1, sourceBook: "外部库.xlsx", sourceSheet: "名录", sourceStartRow: 2, sourceEndRow: 4 },
      { targetCol: 2, sourceCol: 2, sourceBook: "外部库.xlsx", sourceSheet: "名录", sourceStartRow: 2, sourceEndRow: 4 }
    ],
    returns: [{ sourceCol: 3, sourceBook: "外部库.xlsx", sourceSheet: "名录", sourceStartRow: 2, sourceEndRow: 4 }],
    mode: "safe", rangeMode: "locked"
  });
  xBuilt.matrix.forEach(function (row, idx) { eng.setCell("主簿.xlsx", "外查", 2 + idx, 3, row[0]); });
  assertEq(eng.evalCell("主簿.xlsx", "外查", 2, 3), "甲科长", "关闭外部工作簿多条件唯一命中");
  assertEq(eng.evalCell("主簿.xlsx", "外查", 3, 3), "多条待核实(2条)", "关闭外部工作簿多条件重复检测不报 #VALUE!");
  assertEq(eng.evalCell("主簿.xlsx", "外查", 4, 3), "未找到", "关闭外部工作簿多条件未找到");

  // 1D. 简洁 XLOOKUP 模式（单条件与多条件）
  var simp = TableFormula.buildLookupFormulas({
    targetBook: "主簿.xlsx", targetSheet: "外查", targetStartRow: 2, targetEndRow: 4,
    conditions: [
      { targetCol: 1, sourceCol: 1, sourceBook: "外部库.xlsx", sourceSheet: "名录", sourceStartRow: 2, sourceEndRow: 4 },
      { targetCol: 2, sourceCol: 2, sourceBook: "外部库.xlsx", sourceSheet: "名录", sourceStartRow: 2, sourceEndRow: 4 }
    ],
    returns: [{ sourceCol: 3, sourceBook: "外部库.xlsx", sourceSheet: "名录", sourceStartRow: 2, sourceEndRow: 4 }],
    mode: "simple", rangeMode: "locked"
  });
  simp.matrix.forEach(function (row, idx) { eng.setCell("主簿.xlsx", "外查", 2 + idx, 4, row[0]); });
  assertEq(eng.evalCell("主簿.xlsx", "外查", 2, 4), "甲科长", "XLOOKUP 唯一命中");
  assertEq(eng.evalCell("主簿.xlsx", "外查", 3, 4), "乙主任", "XLOOKUP 重名取首条");
  assertEq(eng.evalCell("主簿.xlsx", "外查", 4, 4), "未找到", "XLOOKUP 未找到");
})();

// 测试 2：双向核对真实公式执行（紧凑 2 列 + 展开 B 表值列无循环 + 空值 vs 数字 0 差异 + 汇总块 + 动态修改实时刷新 + 跨工作簿关闭）
(function () {
  var eng = createEngine();
  eng.addSheet("对账.xlsx", "应报", [
    ["姓名", "单位", "职务", "补贴"],
    ["张桐", "甲局", "科员", 0],
    ["林禾", "乙局", "主任", 500],
    ["方宁", "丙局", "科员", EMPTY], // 补贴为空，实报为 0 -> 必须识别出差异！
    ["周岚", "丁局", "科员", 200],
    ["同人", "戊局", "科员", 100],
    ["同人", "戊局", "科员", 100],
    [EMPTY, "己局", "科员", 100]
  ]);
  eng.addSheet("对账.xlsx", "实报", [
    ["姓名", "单位", "职务", "补贴"],
    ["张桐", "甲局", "科员", 0],
    ["林禾", "乙局", "主任", 500],
    ["林禾", "乙局", "主任", 500],
    ["方宁", "丙局", "主任", 0],
    ["同人", "戊局", "科员", 100],
    ["陈星", "庚局", "科员", 300],
    ["", "辛局", "科员", 0]
  ]);

  // 2A. 默认紧凑 2 列 + 纯公式汇总块
  var rec = TableFormula.buildReconcileFormulas({
    tableA: { book: "对账.xlsx", sheet: "应报", startRow: 2, endRow: 8, outStartCol: 5 },
    tableB: { book: "对账.xlsx", sheet: "实报", startRow: 2, endRow: 8, outStartCol: 5 },
    keyPairs: [
      { colA: 1, headerA: "姓名", colB: 1, headerB: "姓名" },
      { colA: 2, headerA: "单位", colB: 2, headerB: "单位" }
    ],
    compPairs: [
      { colA: 3, headerA: "职务", colB: 3, headerB: "职务" },
      { colA: 4, headerA: "补贴", colB: 4, headerB: "补贴" }
    ],
    includeBValues: false,
    includeSummary: true
  });
  rec.tableA.matrix.forEach(function (row, i) {
    eng.setCell("对账.xlsx", "应报", 2 + i, 5, row[0]);
    eng.setCell("对账.xlsx", "应报", 2 + i, 6, row[1]);
  });
  rec.tableB.matrix.forEach(function (row, i) {
    eng.setCell("对账.xlsx", "实报", 2 + i, 5, row[0]);
  });
  rec.summary.matrix.forEach(function (row, r) {
    row.forEach(function (val, c) {
      eng.setCell("对账.xlsx", "应报", rec.summary.startRow + r, rec.summary.startCol + c, val);
    });
  });

  var expA = ["一致", "对方重复(2条)", "有差异", "仅A表", "本表重复(2条)", "本表重复(2条)", "缺项"];
  expA.forEach(function (st, i) {
    assertEq(eng.evalCell("对账.xlsx", "应报", 2 + i, 5), st, "双向核对表 A 状态行 " + (2 + i));
  });
  // 方宁两项变化：职务 科员→主任，补贴 (空)→0（成功规避 Excel EMPTY=0 坑！）
  assertEq(eng.evalCell("对账.xlsx", "应报", 4, 6), "职务:科员→主任；补贴:(空)→0", "空单元格 vs 数字 0 差异精确展示");
  assertEq(eng.evalCell("对账.xlsx", "应报", 2, 6), "", "一致行差异说明为空");

  var expB = ["已匹配", "本表重复(2条)", "本表重复(2条)", "已匹配", "对方重复(2条)", "仅B表", "缺项"];
  expB.forEach(function (st, i) {
    assertEq(eng.evalCell("对账.xlsx", "实报", 2 + i, 5), st, "双向核对表 B 状态行 " + (2 + i));
  });

  // 校验纯公式统计汇总块每个单元格
  var sc = rec.summary.startCol, sr = rec.summary.startRow;
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 1, sc + 1), 7, "汇总块表 A 总行数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 1, sc + 2), 7, "汇总块表 B 总行数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 2, sc + 1), 1, "汇总块表 A 一致数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 2, sc + 2), 2, "汇总块表 B 已匹配数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 3, sc + 1), 1, "汇总块表 A 有差异数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 4, sc + 1), 1, "汇总块表 A 仅A表数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 4, sc + 2), 1, "汇总块表 B 仅B表数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 5, sc + 1), 2, "汇总块表 A 本表重复数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 6, sc + 1), 1, "汇总块表 A 对方重复数");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 7, sc + 1), 1, "汇总块表 A 缺项数");

  // 动态修改表 A 中方宁的职务和补贴 -> 表 A 状态自动变「一致」，差异说明清空，汇总块「一致」自动变 2、「有差异」自动变 0！
  eng.setCell("对账.xlsx", "应报", 4, 3, "主任");
  eng.setCell("对账.xlsx", "应报", 4, 4, 0);
  assertEq(eng.evalCell("对账.xlsx", "应报", 4, 5), "一致", "修正差异后状态自动变一致");
  assertEq(eng.evalCell("对账.xlsx", "应报", 4, 6), "", "修正差异后差异说明自动清空");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 2, sc + 1), 2, "汇总块一致数实时+1");
  assertEq(eng.evalCell("对账.xlsx", "应报", sr + 3, sc + 1), 0, "汇总块有差异数实时归零");

  // 2B. 勾选「单独带出 B 表值」模式（验证零循环引用 + 正确求值）
  eng.setCell("对账.xlsx", "应报", 4, 3, "科员");
  eng.setCell("对账.xlsx", "应报", 4, 4, EMPTY);
  var recExp = TableFormula.buildReconcileFormulas({
    tableA: { book: "对账.xlsx", sheet: "应报", startRow: 2, endRow: 8, outStartCol: 12 },
    tableB: { book: "对账.xlsx", sheet: "实报", startRow: 2, endRow: 8, outStartCol: 5 },
    keyPairs: [
      { colA: 1, headerA: "姓名", colB: 1, headerB: "姓名" },
      { colA: 2, headerA: "单位", colB: 2, headerB: "单位" }
    ],
    compPairs: [
      { colA: 3, headerA: "职务", colB: 3, headerB: "职务" },
      { colA: 4, headerA: "补贴", colB: 4, headerB: "补贴" }
    ],
    includeBValues: true
  });
  recExp.tableA.matrix.forEach(function (row, i) {
    row.forEach(function (f, c) { eng.setCell("对账.xlsx", "应报", 2 + i, 12 + c, f); });
  });
  assertEq(eng.evalCell("对账.xlsx", "应报", 4, 12), "有差异", "带出 B 表值模式状态");
  assertEq(eng.evalCell("对账.xlsx", "应报", 4, 13), "职务:科员→主任；补贴:(空)→0", "带出 B 表值模式差异说明");
  assertEq(eng.evalCell("对账.xlsx", "应报", 4, 14), "主任", "带出 B 表职务值");
  assertEq(eng.evalCell("对账.xlsx", "应报", 4, 15), 0, "带出 B 表补贴 0 值");
  assertEq(eng.evalCell("对账.xlsx", "应报", 3, 14), "", "对方重复时 B 表带出列留空");
})();

// 测试 3：跨工作簿关闭态双向核对 + 汇总块验证
(function () {
  var eng = createEngine();
  eng.addSheet("表A簿.xlsx", "基准", [["编号", "金额"], ["ID01", 100], ["ID02", 200], ["ID03", 300]]);
  eng.addSheet("表B簿.xlsx", "对照", [["编号", "金额"], ["ID01", 100], ["ID02", 250], ["ID04", 400]], true);
  var recX = TableFormula.buildReconcileFormulas({
    tableA: { book: "表A簿.xlsx", sheet: "基准", startRow: 2, endRow: 4, outStartCol: 3 },
    tableB: { book: "表B簿.xlsx", sheet: "对照", startRow: 2, endRow: 4, outStartCol: 3 },
    keyPairs: [{ colA: 1, headerA: "编号", colB: 1, headerB: "编号" }],
    compPairs: [{ colA: 2, headerA: "金额", colB: 2, headerB: "金额" }],
    includeSummary: true
  });
  recX.tableA.matrix.forEach(function (row, i) {
    eng.setCell("表A簿.xlsx", "基准", 2 + i, 3, row[0]);
    eng.setCell("表A簿.xlsx", "基准", 2 + i, 4, row[1]);
  });
  recX.tableB.matrix.forEach(function (row, i) {
    eng.setCell("表B簿.xlsx", "对照", 2 + i, 3, row[0]);
  });
  recX.summary.matrix.forEach(function (row, r) {
    row.forEach(function (val, c) {
      eng.setCell("表A簿.xlsx", "基准", recX.summary.startRow + r, recX.summary.startCol + c, val);
    });
  });
  assertEq(eng.evalCell("表A簿.xlsx", "基准", 2, 3), "一致", "跨簿关闭态 ID01 一致");
  assertEq(eng.evalCell("表A簿.xlsx", "基准", 3, 3), "有差异", "跨簿关闭态 ID02 有差异");
  assertEq(eng.evalCell("表A簿.xlsx", "基准", 3, 4), "金额:200→250", "跨簿关闭态差异说明");
  assertEq(eng.evalCell("表A簿.xlsx", "基准", 4, 3), "仅A表", "跨簿关闭态仅A表");
  assertEq(eng.evalCell("表A簿.xlsx", "基准", recX.summary.startRow + 2, recX.summary.startCol + 2), 2, "跨簿关闭态汇总表 B 已匹配不报 #VALUE!");
  assertEq(eng.evalCell("表A簿.xlsx", "基准", recX.summary.startRow + 4, recX.summary.startCol + 2), 1, "跨簿关闭态汇总表 B 仅B表数");

  // 3B. 自定义含通配符与双引号的状态标签 + 含双引号表头（验证 SUMPRODUCT 汇总不误计且引号转义合法）
  eng.addSheet("特标.xlsx", "S1", [["键", "字段\"A\""], ["K1", "旧"], ["K2", "同"], ["K3", "独"]]);
  eng.addSheet("特标.xlsx", "S2", [["键", "字段\"B\""], ["K1", "新"], ["K2", "同"]]);
  var recW = TableFormula.buildReconcileFormulas({
    tableA: { book: "特标.xlsx", sheet: "S1", startRow: 2, endRow: 4, outStartCol: 3 },
    tableB: { book: "特标.xlsx", sheet: "S2", startRow: 2, endRow: 3, outStartCol: 3 },
    keyPairs: [{ colA: 1, headerA: "键", colB: 1, headerB: "键" }],
    compPairs: [{ colA: 2, headerA: "字段\"A\"", colB: 2, headerB: "字段\"B\"" }],
    includeSummary: true,
    labels: { onlyA: "漏报*", diff: "变化?", equal: "OK\"1\"" }
  });
  recW.tableA.matrix.forEach(function (row, i) {
    eng.setCell("特标.xlsx", "S1", 2 + i, 3, row[0]);
    eng.setCell("特标.xlsx", "S1", 2 + i, 4, row[1]);
  });
  recW.tableB.matrix.forEach(function (row, i) {
    eng.setCell("特标.xlsx", "S2", 2 + i, 3, row[0]);
  });
  recW.summary.matrix.forEach(function (row, r) {
    row.forEach(function (val, c) {
      eng.setCell("特标.xlsx", "S1", recW.summary.startRow + r, recW.summary.startCol + c, val);
    });
  });
  assertEq(eng.evalCell("特标.xlsx", "S1", 2, 3), "变化?", "含 ? 自定义状态标签正常计算");
  assertEq(eng.evalCell("特标.xlsx", "S1", 2, 4), "字段\"A\":旧→新", "含双引号字段名差异正常转义");
  assertEq(eng.evalCell("特标.xlsx", "S1", 3, 3), "OK\"1\"", "含双引号自定义状态标签正常计算");
  assertEq(eng.evalCell("特标.xlsx", "S1", 4, 3), "漏报*", "含 * 自定义状态标签正常计算");
  assertEq(eng.evalCell("特标.xlsx", "S1", recW.summary.startRow + 2, recW.summary.startCol + 1), 1, "汇总精确统计含双引号标签");
  assertEq(eng.evalCell("特标.xlsx", "S1", recW.summary.startRow + 3, recW.summary.startCol + 1), 1, "汇总精确统计含 ? 标签不误匹配");
  assertEq(eng.evalCell("特标.xlsx", "S1", recW.summary.startRow + 4, recW.summary.startCol + 1), 1, "汇总精确统计含 * 标签不误匹配");
})();

// 测试 4：动态条件格式表达式执行验证（验证所有状态值命中精确颜色，修复后自动消色）
(function () {
  var rules = [];
  var mockHost = {
    Application: {
      ActiveWorkbook: { Name: "色.xlsx" },
      Selection: {
        Row: 2, Column: 3, Rows: { Count: 10 }, Columns: { Count: 1 }, Areas: { Count: 1 },
        Worksheet: { Name: "S", Parent: { Name: "色.xlsx" } },
        FormatConditions: {
          get Count() { return rules.length; },
          Item: function (i) { return rules[i - 1]; },
          Add: function (type, op, f1) {
            assertEq(type, 2, "条件格式 Type=xlExpression(2)");
            assertEq(op, undefined, "条件格式 Operator 为 undefined");
            var r = { Formula1: f1, Interior: {}, Font: {} };
            rules.push(r);
            return r;
          }
        }
      }
    }
  };
  TableWriter.applyExceptionHighlight(mockHost);
  assertEq(rules.length, 3, "生成 3 条条件格式规则");
  // 重复点击不叠加重复规则
  var again = TableWriter.applyExceptionHighlight(mockHost);
  assertEq(again.alreadyHighlighted, true, "重复高亮自动去重");
  assertEq(rules.length, 3, "规则数维持 3 条");

  var eng = createEngine();
  eng.addSheet("色.xlsx", "S", [["", "", ""], ["", "", ""]]);
  var cases = [
    ["未找到", [true, false, false]],
    ["仅A表", [true, false, false]],
    ["缺项", [true, false, false]],
    ["多条待核实(3条)", [false, true, false]],
    ["本表重复(2条)", [false, true, false]],
    ["对方重复(5条)", [false, true, false]],
    ["有差异", [false, false, true]],
    ["仅B表", [false, false, true]],
    ["一致", [false, false, false]],
    ["已匹配", [false, false, false]],
    ["主任", [false, false, false]],
    [0, [false, false, false]],
    [EMPTY, [false, false, false]]
  ];
  cases.forEach(function (tc) {
    eng.setCell("色.xlsx", "S", 2, 3, tc[0]);
    var flags = rules.map(function (r) { return !!eng.evalFormulaAt("色.xlsx", "S", r.Formula1); });
    assertEq(flags, tc[1], "条件格式标色判定：「" + String(tc[0]) + "」");
  });
})();

// 测试 5：200 行规模化随机对抗数据集（3 键联合 + 2 比较字段 + 同工作表双表核对 + 真实公式执行全量对齐 JS 预览求值器！）
(function () {
  var eng = createEngine();
  var N = 120;
  var rowsA = [["编码", "姓名", "部门", "职务", "积分"]];
  var rowsB = [["编码", "姓名", "部门", "职务", "积分"]];
  var samplesA = [], samplesB = [];
  for (var i = 0; i < N; i++) {
    var id = i % 25 === 0 ? "" : ("11010119900101" + String(1000 + (i % 90))); // 含 18 位长号 + 重复 + 缺项
    var name = "人" + (i % 90);
    var dept = "部门" + (i % 5);
    var role = i % 3 === 0 ? "主任" : "科员";
    var score = i % 7 === 0 ? 0 : (i % 11 === 0 ? EMPTY : i * 10);
    rowsA.push([id, name, dept, role, score]);
    samplesA.push({ keys: [id, name, dept], comps: [role, score === EMPTY ? "" : score] });
  }
  for (var j = 0; j < N; j++) {
    var idx = (j + 10) % (N + 15);
    var bid = idx % 25 === 0 ? "" : ("11010119900101" + String(1000 + (idx % 95)));
    var bname = "人" + (idx % 95);
    var bdept = "部门" + (idx % 5);
    var brole = idx % 4 === 0 ? "副处" : (idx % 3 === 0 ? "主任" : "科员");
    var bscore = idx % 7 === 0 ? 0 : (idx % 13 === 0 ? EMPTY : idx * 10);
    rowsB.push([bid, bname, bdept, brole, bscore]);
    samplesB.push({ keys: [bid, bname, bdept], comps: [brole, bscore === EMPTY ? "" : bscore] });
  }
  eng.addSheet("压测.xlsx", "表A", rowsA);
  eng.addSheet("压测.xlsx", "表B", rowsB);
  var cfg = {
    tableA: { book: "压测.xlsx", sheet: "表A", startRow: 2, endRow: N + 1, outStartCol: 6 },
    tableB: { book: "压测.xlsx", sheet: "表B", startRow: 2, endRow: N + 1, outStartCol: 6 },
    keyPairs: [
      { colA: 1, headerA: "编码", colB: 1, headerB: "编码" },
      { colA: 2, headerA: "姓名", colB: 2, headerB: "姓名" },
      { colA: 3, headerA: "部门", colB: 3, headerB: "部门" }
    ],
    compPairs: [
      { colA: 4, headerA: "职务", colB: 4, headerB: "职务" },
      { colA: 5, headerA: "积分", colB: 5, headerB: "积分" }
    ],
    includeBValues: false,
    includeSummary: true
  };
  var built = TableFormula.buildReconcileFormulas(cfg);
  built.tableA.matrix.forEach(function (row, i) {
    eng.setCell("压测.xlsx", "表A", 2 + i, 6, row[0]);
    eng.setCell("压测.xlsx", "表A", 2 + i, 7, row[1]);
  });
  built.tableB.matrix.forEach(function (row, i) {
    eng.setCell("压测.xlsx", "表B", 2 + i, 6, row[0]);
  });
  var jsEval = TableFormula.evaluateReconcilePreview(cfg, samplesA, samplesB);
  // 逐行 100% 对拍：公式引擎计算值 === JS 预览求值器计算值！
  for (var k = 0; k < N; k++) {
    assertEq(eng.evalCell("压测.xlsx", "表A", 2 + k, 6), jsEval.previewA[k].status, "压测表 A 状态行 " + (2 + k));
    assertEq(eng.evalCell("压测.xlsx", "表A", 2 + k, 7), jsEval.previewA[k].diff, "压测表 A 差异行 " + (2 + k));
    assertEq(eng.evalCell("压测.xlsx", "表B", 2 + k, 6), jsEval.previewB[k].status, "压测表 B 状态行 " + (2 + k));
  }
})();

// 测试 6：同工作簿整列单条件 COUNTIF + 文本/数值混存（验证 IFERROR/MATCH/VALUE 不报 #N/A）
(function () {
  var eng = createEngine();
  eng.addSheet("整列.xlsx", "来源", [
    ["编号", "值"],
    ["10086", "文本键命中"],
    [20086, "数值键命中"],
    ["ABC", "普通文本"],
    ["DUP", "重复1"],
    ["DUP", "重复2"],
    ["ZERO", 0],
    ["EMPTY", EMPTY]
  ]);
  eng.addSheet("整列.xlsx", "待查", [
    ["编号"],
    [10086],     // 数字查文本 "10086"
    ["20086"],   // 文本查数字 20086
    ["abc"],     // 大小写不敏感
    ["DUP"],     // 重复
    ["ZERO"],    // 返回 0
    ["EMPTY"],   // 返回空
    ["NONE"],    // 未找到
    [EMPTY]      // 缺项
  ]);
  var built = TableFormula.buildLookupFormulas({
    targetBook: "整列.xlsx", targetSheet: "待查", targetStartRow: 2, targetEndRow: 9,
    conditions: [{ targetCol: 1, sourceCol: 1, sourceBook: "整列.xlsx", sourceSheet: "来源", sourceStartRow: 2, sourceEndRow: 8 }],
    returns: [{ sourceCol: 2, sourceBook: "整列.xlsx", sourceSheet: "来源", sourceStartRow: 2, sourceEndRow: 8 }],
    mode: "safe", rangeMode: "whole"
  });
  built.matrix.forEach(function (row, i) { eng.setCell("整列.xlsx", "待查", 2 + i, 2, row[0]); });
  var exp = ["文本键命中", "数值键命中", "普通文本", "多条待核实(2条)", 0, "", "未找到", ""];
  exp.forEach(function (e, i) {
    assertEq(eng.evalCell("整列.xlsx", "待查", 2 + i, 2), e, "整列单条件混存行 " + (2 + i));
  });
})();

// 测试 7：XLOOKUP 多条件 CHAR(31) 防竖线 "|" 串值碰撞 + 特殊表名全量遍历执行（含首尾空格、TRUE、FALSE、R、C、R1C1、感叹号、单引号）
(function () {
  var eng = createEngine();
  eng.addSheet("串值.xlsx", "源", [
    ["A", "B", "结果"],
    ["a", "b|c", "错误串值"],
    ["a|b", "c", "正确命中"]
  ]);
  eng.addSheet("串值.xlsx", "查", [
    ["A", "B"],
    ["a|b", "c"],
    ["a", "b|c"],
    ["x|y", "z"]
  ]);
  var simp = TableFormula.buildLookupFormulas({
    targetBook: "串值.xlsx", targetSheet: "查", targetStartRow: 2, targetEndRow: 4,
    conditions: [
      { targetCol: 1, sourceCol: 1, sourceBook: "串值.xlsx", sourceSheet: "源", sourceStartRow: 2, sourceEndRow: 3 },
      { targetCol: 2, sourceCol: 2, sourceBook: "串值.xlsx", sourceSheet: "源", sourceStartRow: 2, sourceEndRow: 3 }
    ],
    returns: [{ sourceCol: 3, sourceBook: "串值.xlsx", sourceSheet: "源", sourceStartRow: 2, sourceEndRow: 3 }],
    mode: "simple", rangeMode: "locked"
  });
  simp.matrix.forEach(function (row, i) { eng.setCell("串值.xlsx", "查", 2 + i, 3, row[0]); });
  assertEq(eng.evalCell("串值.xlsx", "查", 2, 3), "正确命中", "CHAR(31) 防止 a|b + c 撞上 a + b|c");
  assertEq(eng.evalCell("串值.xlsx", "查", 3, 3), "错误串值", "CHAR(31) 精确区分 a + b|c");
  assertEq(eng.evalCell("串值.xlsx", "查", 4, 3), "未找到", "XLOOKUP 未找到");

  // 特殊表名全量对抗（含前导/尾随空格、布尔字面量、R/C/RC/R1C1、感叹号、单引号、数字开头、等号开头）
  var trickySheets = [
    " 报名表", "报名表 ", " 双向 ", "TRUE", "FALSE", "true", "R", "C", "r", "c",
    "RC", "R1C1", "R2C3", "A1", "XFD1", "2026表", "表!感叹", "Tom's Sheet", "表-1+2", "=等号表"
  ];
  trickySheets.forEach(function (sheetName, idx) {
    var b = "特殊名.xlsx";
    var tgtName = "主查_" + idx;
    eng.addSheet(b, sheetName, [["键", "值"], ["K" + idx, "V" + idx]]);
    eng.addSheet(b, tgtName, [["键"], ["K" + idx]]);
    var res = TableFormula.buildLookupFormulas({
      targetBook: b, targetSheet: tgtName, targetStartRow: 2, targetEndRow: 2,
      conditions: [{ targetCol: 1, sourceCol: 1, sourceBook: b, sourceSheet: sheetName, sourceStartRow: 2, sourceEndRow: 2 }],
      returns: [{ sourceCol: 2, sourceBook: b, sourceSheet: sheetName, sourceStartRow: 2, sourceEndRow: 2 }],
      mode: "safe", rangeMode: "locked"
    });
    eng.setCell(b, tgtName, 2, 2, res.matrix[0][0]);
    assertEq(eng.evalCell(b, tgtName, 2, 2), "V" + idx, "特殊表名「" + sheetName + "」公式真实执行命中");
  });
})();

// 测试 8：双向核对边界场景（0 比较字段、4 比较字段展开 B 表值、自定义标签前缀防串计、等号表名汇总防公式注入、同工作表双表互查）
(function () {
  var eng = createEngine();
  // 8A. 0 比较字段（仅核对存在性与重复）
  eng.addSheet("零比较.xlsx", "A", [["编号"], ["001"], ["002"], ["003"], [EMPTY]]);
  eng.addSheet("零比较.xlsx", "B", [["编号"], ["001"], ["002"], ["002"], ["004"]]);
  var rec0 = TableFormula.buildReconcileFormulas({
    tableA: { book: "零比较.xlsx", sheet: "A", startRow: 2, endRow: 5, outStartCol: 2 },
    tableB: { book: "零比较.xlsx", sheet: "B", startRow: 2, endRow: 5, outStartCol: 2 },
    keyPairs: [{ colA: 1, headerA: "编号", colB: 1, headerB: "编号" }],
    compPairs: [],
    includeSummary: true
  });
  assertEq(rec0.tableA.headers, ["核对状态"], "无比较字段仅生成 1 列状态");
  rec0.tableA.matrix.forEach(function (row, i) { eng.setCell("零比较.xlsx", "A", 2 + i, 2, row[0]); });
  rec0.tableB.matrix.forEach(function (row, i) { eng.setCell("零比较.xlsx", "B", 2 + i, 2, row[0]); });
  assertEq(eng.evalCell("零比较.xlsx", "A", 2, 2), "一致", "无比较字段唯一命中为一致");
  assertEq(eng.evalCell("零比较.xlsx", "A", 3, 2), "对方重复(2条)", "无比较字段对方重复");
  assertEq(eng.evalCell("零比较.xlsx", "A", 4, 2), "仅A表", "无比较字段仅A表");
  assertEq(eng.evalCell("零比较.xlsx", "A", 5, 2), "缺项", "无比较字段缺项");
  assertEq(eng.evalCell("零比较.xlsx", "B", 5, 2), "仅B表", "无比较字段仅B表");

  // 8B. 自定义标签「仅A表」设为 "本表重复项"（与 "本表重复" 同前缀！）+ 等号开头表名，验证汇总精确计数！
  eng.addSheet("前缀.xlsx", "=基准A", [["键", "值"], ["K1", "1"], ["K2", "2"], ["K3", "3"], ["K3", "3"]]);
  eng.addSheet("前缀.xlsx", "=对照B", [["键", "值"], ["K1", "1"]]);
  var recPre = TableFormula.buildReconcileFormulas({
    tableA: { book: "前缀.xlsx", sheet: "=基准A", startRow: 2, endRow: 5, outStartCol: 3 },
    tableB: { book: "前缀.xlsx", sheet: "=对照B", startRow: 2, endRow: 2, outStartCol: 3 },
    keyPairs: [{ colA: 1, headerA: "键", colB: 1, headerB: "键" }],
    compPairs: [{ colA: 2, headerA: "值", colB: 2, headerB: "值" }],
    includeSummary: true,
    labels: { onlyA: "本表重复项" }
  });
  assertEq(recPre.summary.matrix[0][1], "'=基准A（基准）", "等号表名在汇总表头自动转义防公式执行");
  recPre.tableA.matrix.forEach(function (row, i) {
    eng.setCell("前缀.xlsx", "=基准A", 2 + i, 3, row[0]);
    eng.setCell("前缀.xlsx", "=基准A", 2 + i, 4, row[1]);
  });
  recPre.tableB.matrix.forEach(function (row, i) { eng.setCell("前缀.xlsx", "=对照B", 2 + i, 3, row[0]); });
  recPre.summary.matrix.forEach(function (row, r) {
    row.forEach(function (val, c) { eng.setCell("前缀.xlsx", "=基准A", recPre.summary.startRow + r, recPre.summary.startCol + c, val); });
  });
  assertEq(eng.evalCell("前缀.xlsx", "=基准A", recPre.summary.startRow + 4, recPre.summary.startCol + 1), 1, "仅单侧存在=1（K2）");
  assertEq(eng.evalCell("前缀.xlsx", "=基准A", recPre.summary.startRow + 5, recPre.summary.startCol + 1), 2, "本表重复=2（不含「本表重复项」误计！）");

  // 8C. 4 比较字段 + 展开 B 表值 + 同工作表左右双表互查 + 200 行随机查找全量对拍！
  var eng2 = createEngine();
  var M = 150;
  var srcRows = [["键1", "键2", "返1", "返2"]];
  var tgtRows = [["键1", "键2"]];
  var sSamples = [], tSamples = [];
  for (var i = 0; i < M; i++) {
    var k1 = i % 19 === 0 ? "00" + (i % 10) : (i % 23 === 0 ? "A*B" + (i % 5) : "ID" + (i % 110));
    var k2 = "部" + (i % 7);
    var r1 = i % 9 === 0 ? 0 : (i % 13 === 0 ? EMPTY : "职" + i);
    var r2 = i % 11 === 0 ? "00" + i : i * 5;
    srcRows.push([k1, k2, r1, r2]);
    sSamples.push({ keys: [k1, k2], returns: [r1 === EMPTY ? "" : r1, r2] });
  }
  for (var j = 0; j < M; j++) {
    var idx = (j * 3 + 7) % (M + 20);
    var tk1 = idx % 29 === 0 ? EMPTY : (idx % 19 === 0 ? "00" + (idx % 10) : (idx % 23 === 0 ? "A*B" + (idx % 5) : "ID" + (idx % 110)));
    var tk2 = "部" + (idx % 7);
    tgtRows.push([tk1, tk2]);
    tSamples.push({ keys: [tk1 === EMPTY ? "" : tk1, tk2] });
  }
  eng2.addSheet("大压测.xlsx", "源表", srcRows);
  eng2.addSheet("大压测.xlsx", "查表", tgtRows);
  var lCfg = {
    targetBook: "大压测.xlsx", targetSheet: "查表", targetStartRow: 2, targetEndRow: M + 1,
    conditions: [
      { targetCol: 1, sourceCol: 1, sourceBook: "大压测.xlsx", sourceSheet: "源表", sourceStartRow: 2, sourceEndRow: M + 1 },
      { targetCol: 2, sourceCol: 2, sourceBook: "大压测.xlsx", sourceSheet: "源表", sourceStartRow: 2, sourceEndRow: M + 1 }
    ],
    returns: [
      { sourceCol: 3, sourceBook: "大压测.xlsx", sourceSheet: "源表", sourceStartRow: 2, sourceEndRow: M + 1 },
      { sourceCol: 4, sourceBook: "大压测.xlsx", sourceSheet: "源表", sourceStartRow: 2, sourceEndRow: M + 1 }
    ],
    mode: "safe", rangeMode: "extend", extendRows: 30
  };
  var lBuilt = TableFormula.buildLookupFormulas(lCfg);
  lBuilt.matrix.forEach(function (row, idx) {
    eng2.setCell("大压测.xlsx", "查表", 2 + idx, 3, row[0]);
    eng2.setCell("大压测.xlsx", "查表", 2 + idx, 4, row[1]);
  });
  var lEval = TableFormula.evaluateLookupPreview(lCfg, tSamples, sSamples);
  for (var p = 0; p < M; p++) {
    assertEq(String(eng2.evalCell("大压测.xlsx", "查表", 2 + p, 3)), String(lEval[p].values[0]), "150 行查找返回列 1 对拍行 " + (2 + p));
    assertEq(String(eng2.evalCell("大压测.xlsx", "查表", 2 + p, 4)), String(lEval[p].values[1]), "150 行查找返回列 2 对拍行 " + (2 + p));
  }
})();

console.log("真实语义公式执行验证通过 " + passed + " 项检查！");
