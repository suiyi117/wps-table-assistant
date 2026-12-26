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

var count = 0;
function check(value, expected) {
  if (JSON.stringify(value) !== JSON.stringify(expected)) {
    throw new Error(JSON.stringify(value) + " 预期 " + JSON.stringify(expected));
  }
  count++;
}
function expectError(action, part) {
  var message = "";
  try { action(); } catch (e) { message = e.message; }
  if (message.indexOf(part) < 0) {
    throw new Error("预期报错包含「" + part + "」，实际为「" + message + "」");
  }
  count++;
}

// 1. TableFormula 基础工具与引用转义
check(TableFormula.colName(1), "A");
check(TableFormula.colName(26), "Z");
check(TableFormula.colName(27), "AA");
check(TableFormula.colName(702), "ZZ");
check(TableFormula.colName(703), "AAA");
check(TableFormula.colName(16384), "XFD");
check(TableFormula.colIndex("AA"), 27);
check(TableFormula.colIndex("AAA"), 703);
check(TableFormula.colIndex("XFD"), 16384);
expectError(function () { TableFormula.colName(0); }, "正整数");
expectError(function () { TableFormula.colName(16385); }, "16384");
expectError(function () { TableFormula.colIndex("XFE"); }, "超出");
check(TableFormula.quoteSheet("通讯录"), "通讯录!");
check(TableFormula.quoteSheet("2026 名单"), "'2026 名单'!");
check(TableFormula.quoteSheet(" 报名表 "), "' 报名表 '!");
check(TableFormula.quoteSheet("TRUE"), "'TRUE'!");
check(TableFormula.quoteSheet("FALSE"), "'FALSE'!");
check(TableFormula.quoteSheet("R"), "'R'!");
check(TableFormula.quoteSheet("C"), "'C'!");
check(TableFormula.quoteSheet("RC"), "'RC'!");
check(TableFormula.quoteSheet("Q1"), "'Q1'!");
check(TableFormula.quoteSheet("R1C1"), "'R1C1'!");
check(TableFormula.quoteSheet("表!1"), "'表!1'!");
check(TableFormula.quoteSheet("A'B", "总表.xlsx"), "'[总表.xlsx]A''B'!");
check(TableFormula.quoteSheet("Sheet1", "Tom's.xlsx"), "'[Tom''s.xlsx]Sheet1'!");
check(TableFormula.excelString("第一行\n第二行"), "\"第一行\"&CHAR(10)&\"第二行\"");
check(TableFormula.escapeFormulaHeader("=合计"), "'=合计");
check(TableFormula.escapeFormulaHeader("正常表头"), "正常表头");
check(TableFormula.parseCellAddress("通讯录!$E$2"), { book: "", sheet: "通讯录", col: 5, row: 2 });
check(TableFormula.parseCellAddress("' 报名表 '!$A$10"), { book: "", sheet: " 报名表 ", col: 1, row: 10 });
expectError(function () { TableFormula.parseCellAddress("A1048577"); }, "1048576");
expectError(function () { TableFormula.parseRangeAddress("A1:A1048577"); }, "1048576");
check(TableFormula.buildRangeRef({ sheet: "表1", col: 1, startRow: 2, endRow: 1048500 }, { rangeMode: "extend", extendRows: 500 }), "表1!$A$2:$A$1048576");
check(TableFormula.parseRangeAddress("'[总表.xlsx]Sheet 1'!$B$2:$D$20"), {
  book: "总表.xlsx", sheet: "Sheet 1", startCol: 2, endCol: 4, startRow: 2, endRow: 20, wholeColumn: false
});
check(TableFormula.parseRangeAddress("Sheet1!A:C").wholeColumn, true);

// 2. 跨表匹配原生公式（文本安全 SUMPRODUCT、整列 COUNTIF、跨工作簿、简洁单次 XLOOKUP）
(function () {
  var single = TableFormula.buildLookupFormulas({
    targetBook: "工作簿1.xlsx", targetSheet: "报名表", targetStartRow: 2, targetEndRow: 4,
    conditions: [{ targetCol: 1, targetHeader: "姓名", sourceCol: 1, sourceHeader: "姓名",
      sourceBook: "工作簿1.xlsx", sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 50 }],
    returns: [{ sourceCol: 3, sourceHeader: "职务", sourceBook: "工作簿1.xlsx",
      sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 50, outputHeader: "职务" }],
    mode: "safe", rangeMode: "locked"
  });
  check(single.rowCount, 3);
  check(single.crossBook, false);
  var f0 = single.columns[0].sampleFormula;
  check(f0.indexOf("SUMPRODUCT(((通讯录!$A$2:$A$50&\"\")=(A2&\"\"))*1)") > 0, true);
  check(f0.indexOf("MATCH(1,INDEX(((通讯录!$A$2:$A$50&\"\")=(A2&\"\"))*1,0),0)") > 0, true);
  check(f0.indexOf("多条待核实") > 0, true);
  check(single.columns[0].formulas[2].indexOf("A4") > 0, true);

  // 同簿整列模式回退 COUNTIF/COUNTIFS 防止扫描百万行
  var wholeMulti = TableFormula.buildLookupFormulas({
    targetBook: "A.xlsx", targetSheet: "报名表", targetStartRow: 2, targetEndRow: 3,
    conditions: [
      { targetCol: 1, sourceCol: 1, sourceBook: "A.xlsx", sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 20 },
      { targetCol: 2, sourceCol: 2, sourceBook: "A.xlsx", sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 20 }
    ],
    returns: [{ sourceCol: 3, sourceBook: "A.xlsx", sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 20 }],
    mode: "safe", rangeMode: "whole"
  });
  check(wholeMulti.columns[0].sampleFormula.indexOf("COUNTIFS(") > 0, true);
  check(wholeMulti.warnings.length >= 1, true);

  // 多条件扩展行
  var multi = TableFormula.buildLookupFormulas({
    targetBook: "A.xlsx", targetSheet: "报名表", targetStartRow: 2, targetEndRow: 3,
    conditions: [
      { targetCol: 1, targetHeader: "姓名", sourceCol: 1, sourceHeader: "姓名", sourceBook: "A.xlsx", sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 20 },
      { targetCol: 2, targetHeader: "单位", sourceCol: 2, sourceHeader: "单位", sourceBook: "A.xlsx", sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 20 }
    ],
    returns: [
      { sourceCol: 3, sourceHeader: "职务", sourceBook: "A.xlsx", sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 20 },
      { sourceCol: 4, sourceHeader: "电话", sourceBook: "A.xlsx", sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 20 }
    ],
    mode: "safe", rangeMode: "extend", extendRows: 300
  });
  check(multi.columns.length, 2);
  check(multi.columns[0].sampleFormula.indexOf("$A$2:$A$320") > 0, true);
  check(multi.columns[0].sampleFormula.indexOf("MATCH(1,INDEX(") > 0, true);
  check(multi.columns[1].sampleFormula.indexOf("通讯录!$D$2:$D$320") > 0, true);

  // 跨工作簿
  var xbook = TableFormula.buildLookupFormulas({
    targetBook: "报名.xlsx", targetSheet: "Sheet1", targetStartRow: 2, targetEndRow: 2,
    conditions: [{ targetCol: 1, sourceCol: 1, sourceBook: "总库.xlsx", sourceSheet: "名录", sourceStartRow: 2, sourceEndRow: 100 }],
    returns: [{ sourceCol: 2, sourceBook: "总库.xlsx", sourceSheet: "名录", sourceStartRow: 2, sourceEndRow: 100 }],
    mode: "safe", rangeMode: "locked"
  });
  check(xbook.crossBook, true);
  check(xbook.columns[0].sampleFormula.indexOf("SUMPRODUCT(") > 0, true);
  check(xbook.columns[0].sampleFormula.indexOf("'[总库.xlsx]名录'!$A$2:$A$100") > 0, true);

  // 简洁模式仅单次调用 XLOOKUP（不重复调用，多条件用 CHAR(31) 防竖线串值碰撞）
  var simple = TableFormula.buildLookupFormulas({
    targetSheet: "报名表", targetStartRow: 2, targetEndRow: 2,
    conditions: [
      { targetCol: 1, sourceCol: 1, sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 10 },
      { targetCol: 2, sourceCol: 2, sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 10 }
    ],
    returns: [{ sourceCol: 3, sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: 10 }],
    mode: "simple", rangeMode: "whole"
  });
  check(simple.columns[0].sampleFormula.match(/XLOOKUP\(/g).length, 1);
  check(simple.columns[0].sampleFormula.indexOf("XLOOKUP(A2&CHAR(31)&B2") > 0, true);
  check(simple.columns[0].sampleFormula.indexOf("通讯录!$C:$C") > 0, true);
  check(simple.warnings.length >= 2, true); // 简洁模式 + 整列多条件性能警示

  // previewOnly 模式支持 10 万行表毫秒级仅生成首行预览公式
  var hugePreview = TableFormula.buildLookupFormulas({
    targetSheet: "大表", targetStartRow: 2, targetEndRow: 100001,
    conditions: [{ targetCol: 1, sourceCol: 1, sourceSheet: "源", sourceStartRow: 2, sourceEndRow: 100001 }],
    returns: [{ sourceCol: 2, sourceSheet: "源", sourceStartRow: 2, sourceEndRow: 100001 }],
    previewOnly: true
  });
  check(hugePreview.rowCount, 100000);
  check(hugePreview.matrix.length, 1);
  check(hugePreview.previewOnly, true);

  // 错误校验
  expectError(function () {
    TableFormula.buildLookupFormulas({
      targetStartRow: 2, targetEndRow: 3,
      conditions: [
        { targetCol: 1, sourceCol: 1, sourceSheet: "S", sourceStartRow: 2, sourceEndRow: 5 },
        { targetCol: 1, sourceCol: 2, sourceSheet: "S", sourceStartRow: 2, sourceEndRow: 5 }
      ],
      returns: [{ sourceCol: 3, sourceSheet: "S", sourceStartRow: 2, sourceEndRow: 5 }]
    });
  }, "重复选择");
  expectError(function () {
    TableFormula.buildLookupFormulas({
      targetStartRow: 2, targetEndRow: 3,
      conditions: [{ targetCol: 1, sourceCol: 1, sourceSheet: "S", sourceStartRow: 2, sourceEndRow: 5 }],
      returns: [{ sourceCol: 3, sourceSheet: "S", sourceStartRow: 2, sourceEndRow: 6 }]
    });
  }, "起止行不一致");

  // 样本求值预览（唯一、0、重名、未找到、缺项、大小写不敏感）
  var evalRows = TableFormula.evaluateLookupPreview({
    targetStartRow: 2,
    conditions: [{ targetCol: 1 }, { targetCol: 2 }],
    returns: [{ sourceCol: 3 }],
    mode: "safe", notFoundText: "未找到", missingText: ""
  }, [
    { keys: ["张伟", "甲局"] },
    { keys: ["李明", "乙局"] },
    { keys: ["王芳", "乙局"] },
    { keys: ["赵云", "丙局"] },
    { keys: ["", "丁局"] },
    { keys: ["ab01", "戊局"] }
  ], [
    { keys: ["张伟", "甲局"], returns: ["主任"] },
    { keys: ["李明", "乙局"], returns: ["0"] },
    { keys: ["王芳", "乙局"], returns: ["科员"] },
    { keys: ["王芳", "乙局"], returns: ["副科长"] },
    { keys: ["AB01", "戊局"], returns: ["大小写一致"] }
  ]);
  check(evalRows.map(function (r) { return r.values[0]; }), ["主任", "0", "多条待核实(2条)", "未找到", "", "大小写一致"]);
})();

// 3. 双向核对原生公式与预览（紧凑 2 列、无冗余套壳、展开 B 表值无循环、汇总块 SUMPRODUCT）
(function () {
  var rec = TableFormula.buildReconcileFormulas({
    tableA: { book: "核对.xlsx", sheet: "应报", startRow: 2, endRow: 5, outStartCol: 4 },
    tableB: { book: "核对.xlsx", sheet: "实报", startRow: 2, endRow: 6, outStartCol: 4 },
    keyPairs: [{ colA: 1, headerA: "姓名", colB: 1, headerB: "姓名" }, { colA: 2, headerA: "单位", colB: 2, headerB: "单位" }],
    compPairs: [{ colA: 3, headerA: "职务", colB: 3, headerB: "职务" }],
    includeBValues: false,
    includeSummary: true
  });
  check(rec.tableA.headers, ["核对状态", "差异说明"]);
  check(rec.tableB.headers, ["核对状态"]);
  check(rec.tableA.sampleFormulas[0].indexOf("仅A表") > 0, true);
  check(rec.tableA.sampleFormulas[1].indexOf("=IF(D2<>\"有差异\",\"\",MID(") === 0, true);
  check(rec.tableA.sampleFormulas[1].length < 520, true); // 确认压缩后无冗余套壳
  check(rec.summary.matrix[2][1], "=SUMPRODUCT((($D$2:$D$5&\"\")=\"一致\")*1)");

  var recExpanded = TableFormula.buildReconcileFormulas({
    tableA: { sheet: "应报", startRow: 2, endRow: 3, outStartCol: 4 },
    tableB: { sheet: "实报", startRow: 2, endRow: 3, outStartCol: 4 },
    keyPairs: [{ colA: 1, headerA: "姓名", colB: 1, headerB: "姓名" }],
    compPairs: [{ colA: 2, headerA: "职务", colB: 2, headerB: "职务" }],
    includeBValues: true
  });
  check(recExpanded.tableA.headers, ["核对状态", "差异说明", "B表-职务"]);
  check(recExpanded.tableA.sampleFormulas[0].indexOf("F2") > 0, true);
  check(recExpanded.tableA.sampleFormulas[2].indexOf("D2") < 0 && recExpanded.tableA.sampleFormulas[2].indexOf("E2") < 0, true);
})();

// 4. TableClean 深度对抗测试（管道顺序、零点/非零点时间戳、闰年、全角标点、非日期表头防误判、剪贴板多行 TSV）
(function () {
  var rows = [
    ["张　桐", "2026.12.1", "010 0000 0000", "40001"],
    ["林\u200b禾\n部", "2026-12-01 00:00:00", "１３８００００１１１１", "40002"],
    ["方宁", "2026/12/1 14:30:00", "010－8888—9999", "40003"],
    ["周岚", "2024．2．29", "1000000000", "40004"],
    ["陈星", "2026-2-29", "03/04/05", "40005"]
  ];
  var headers = ["姓名", "报到日期", "联系电话", "工号"];
  var diag = TableClean.scan(headers, rows);
  check(diag.dateCols, [1]); // 工号列 40001..40005 不被误判为日期！
  check(diag.phoneCols, [2]);

  var sess = TableClean.createSession(headers, rows, {
    startRow: 2,
    rules: ["invisible", "linebreaks", "halfwidth", "all_spaces", "date_iso", "phone_text"]
  });
  var out = sess.outputRows();
  check(out[0], ["张桐", "2026-12-01", "01000000000", "40001"]);
  check(out[1], ["林禾部", "2026-12-01", "13800001111", "40002"]); // all_spaces + date_iso 不揉碎零点时间戳！
  check(out[2][1], "2026/12/1 14:30:00"); // 含具体时间保留原文不被去空格破坏！
  check(out[2][2], "01088889999"); // 全角破折号与短横一并清理
  check(out[3][1], "2024-02-29"); // 闰年合法且支持全角点
  check(out[3][2], "1000000000"); // 10 位号码不猜补
  check(out[4][1], "2026-2-29"); // 非闰年 2 月 29 日保留原文并报无效

  // 剪贴板带引号单元格内换行解析
  var parsedClip = TableInput.parseClipboardTsv("姓名\t备注\n\"方宁\n（代）\"\t\"带\"\"引号\"\"\"\n周岚\t正常");
  check(parsedClip, [["姓名", "备注"], ["方宁\n（代）", "带\"引号\""], ["周岚", "正常"]]);

  // 排除单条后恢复原值
  var firstItem = sess.getItems()[0];
  sess.toggleExclude(firstItem.id);
  check(sess.outputRows()[0][0], "张　桐");
  sess.setExcluded(firstItem.id, false);
  check(sess.outputRows()[0][0], "张桐");

  // 深度日期、证件号、银行卡、区号括号、不可见字符、换行转空格及多列无日期列防误刷测试
  check(TableClean.cleanDate("2026－12－01").suggested, "2026-12-01");
  check(TableClean.cleanDate("2026 年 3 月 5 日").suggested, "2026-03-05");
  check(TableClean.cleanDate("2026-12-01T00:00:00.000Z").suggested, "2026-12-01");
  check(TableClean.cleanDate("2026-12-01 00:00:01").status, "歧义保留");
  check(TableClean.cleanDate("46357.000").suggested, "2026-12-01");
  check(TableClean.cleanDate("46357.5").status, "歧义保留");
  check(TableClean.cleanDate("2000-02-29"), null); // 世纪闰年合法且已是标准格式
  check(TableClean.cleanDate("1900-02-29").status, "歧义保留"); // 非闰年
  check(TableClean.cleanDate("2026-04-31").status, "歧义保留"); // 4月无31日
  check(TableClean.cleanDate("20261205").suggested, "2026-12-05");
  check(TableClean.cleanPhone("（010）8888－9999").suggested, "01088889999");
  check(TableClean.cleanPhone("(0755) 8888 9999").suggested, "075588889999");
  check(TableClean.cleanPhone("＋86 138 0000 1111").suggested, "+8613800001111");
  check(TableClean.cleanPhone("110101 19900101 123x").suggested, "11010119900101123X");
  check(TableClean.cleanPhone("6222 0202 0000 1234 567").suggested, "6222020200001234567");
  check(TableClean.cleanPhone("10 1234 5678").suggested, "1012345678");
  check(TableClean.cleanPhone("10 1234 5678").reason.indexOf("10 位") >= 0, true);
  check(TableClean.cleanPhone("1012345678").status, "歧义保留");
  check(TableClean.cleanPhone("abc123").status, "歧义保留");

  // 不可见字符（含软连字符/LRM/RLM/WordJoiner）与换行转空格模式
  var lbSess = TableClean.createSession(["备注"], [["Hello\nWorld\tTab\u00ad\u200e\u2060"]], {
    rules: ["invisible", "linebreaks"], linebreakMode: "space"
  });
  check(lbSess.outputRows()[0][0], "Hello World Tab");

  // 多列无日期列时手动勾选 date_iso 不刷屏误报
  var noDateSess = TableClean.createSession(["姓名", "部门"], [["张桐", "甲局"], ["林禾", "乙局"]], {
    rules: ["date_iso", "phone_text"]
  });
  check(noDateSess.noDetectedDateCols, true);
  check(noDateSess.noDetectedPhoneCols, true);
  check(noDateSess.summary().totalItems, 0);

  // 证件号列自动识别与按列 textFormatCols 精确标注
  var idSess = TableClean.createSession(["姓名", "身份证号", "银行卡号"], [
    ["张桐", "110101 19900101 123x", "6222 0202 0000 1234 567"]
  ], { rules: ["phone_text"] });
  check(idSess.outputRows()[0], ["张桐", "11010119900101123X", "6222020200001234567"]);
  check(idSess.textFormatCols, [1, 2]);
  check(idSess.toTsv(true, false).indexOf("姓名\t身份证号\t银行卡号") === 0, true);
})();

// 5. TableInput 扩展（大表不拉全量 + 1xN 扁平数组兼容 + readDirtySelection）
(function () {
  var fullReadCount = 0, sampleReadCount = 0;
  var sheet = {
    Name: "大数据", Parent: { Name: "测试.xlsx" },
    Range: function (addr) {
      check(addr, "A1:B6");
      return { get Value2() { sampleReadCount++; return [["姓名", "单位"], ["张1", "甲"], ["张2", "乙"], ["张3", "丙"], ["张4", "丁"], ["张5", "戊"]]; } };
    }
  };
  var bigHost = { Application: { Selection: {
    Row: 1, Column: 1, Rows: { Count: 50000 }, Columns: { Count: 2 }, Areas: { Count: 1 },
    Address: "$A$1:$B$50000", Worksheet: sheet,
    get Value2() { fullReadCount++; throw new Error("大表拾取不能读取全量行"); }
  } } };
  var ref = TableInput.captureRangeRef(bigHost, { sampleLimit: 6 });
  check(ref.rowCount, 50000);
  check(fullReadCount, 0);
  check(sampleReadCount, 1);

  // 1 行 x 3 列扁平一维数组兼容
  var flatHost = { Application: { Selection: {
    Row: 1, Column: 1, Rows: { Count: 1 }, Columns: { Count: 3 }, Areas: { Count: 1 },
    Address: "$A$1:$C$1", Worksheet: { Name: "单行", Parent: { Name: "测试.xlsx" } },
    Value2: ["甲", "乙\n二", "丙"]
  } } };
  check(TableInput.readDirtySelection(flatHost).rows, [["甲", "乙\n二", "丙"]]);

  // 整列选区（点击 A 列标 1048576 行）自动收敛至 UsedRange 末行
  var wholeColSheet = {
    Name: "整列测试", Parent: { Name: "测试.xlsx" },
    UsedRange: { Row: 1, Rows: { Count: 25 } },
    Range: function (addr) {
      check(addr === "A1:A6" || addr === "A1:A25", true);
      var cnt = addr === "A1:A6" ? 6 : 25;
      var out = [];
      for (var i = 0; i < cnt; i++) out.push(["行" + (i + 1)]);
      return { Value2: out };
    }
  };
  var wholeColHost = { Application: { Selection: {
    Row: 1, Column: 1, Rows: { Count: 1048576 }, Columns: { Count: 1 }, Areas: { Count: 1 },
    Address: "$A:$A", Worksheet: wholeColSheet,
    get Value2() { throw new Error("整列选区不应全量读取 104 万行"); }
  } } };
  var trimmedRef = TableInput.captureRangeRef(wholeColHost, { singleColumn: true, sampleLimit: 6 });
  check(trimmedRef.trimmedWholeColumn, true);
  check(trimmedRef.endRow, 25);
  check(trimmedRef.rowCount, 25);
  check(trimmedRef.address, "A1:A25");
  var trimmedDirty = TableInput.readDirtySelection(wholeColHost, { singleColumn: true });
  check(trimmedDirty.rowCount, 25);

  // 无 UsedRange 的整列选区安全拦截
  var badWholeHost = { Application: { Selection: {
    Row: 1, Column: 1, Rows: { Count: 1048576 }, Columns: { Count: 1 }, Areas: { Count: 1 },
    Address: "$A:$A", Worksheet: { Name: "空", Parent: { Name: "测试.xlsx" } }
  } } };
  expectError(function () { TableInput.captureRangeRef(badWholeHost, { singleColumn: true }); }, "整列选区");
})();

// 6. TableWriter 深度测试（空白列预留避让、自动文本保护、writeBatch 原子校验与单次整批撤回、跨窗撤回防重）
(function () {
  TableWriter.resetStacks();
  var grid = {};
  function getCell(r, c) { return grid[r + "," + c] || { f: "", v: "", nf: "General" }; }
  function setCell(r, c, f, v) {
    var cur = getCell(r, c);
    grid[r + "," + c] = { f: f, v: v !== undefined ? v : f, nf: cur.nf };
  }
  setCell(1, 1, "姓名"); setCell(2, 1, "张　桐"); setCell(3, 1, "010 0000 0000");
  setCell(1, 2, "已有列"); setCell(2, 2, "不可覆盖");

  var cfRules = [];
  function makeRange(r1, c1, r2, c2) {
    var rc = r2 - r1 + 1, cc = c2 - c1 + 1;
    return {
      Row: r1, Column: c1, Rows: { Count: rc }, Columns: { Count: cc }, Areas: { Count: 1 },
      Worksheet: mockSheet,
      Address: "$" + TableFormula.colName(c1) + "$" + r1 + ":$" + TableFormula.colName(c2) + "$" + r2,
      get Value2() {
        if (rc === 1 && cc === 1) return getCell(r1, c1).v;
        var m = [];
        for (var r = r1; r <= r2; r++) {
          var row = [];
          for (var c = c1; c <= c2; c++) row.push(getCell(r, c).v);
          m.push(row);
        }
        return m;
      },
      set Value2(val) {
        var m = (rc === 1 && cc === 1 && !Array.isArray(val)) ? [[val]] : val;
        for (var r = 0; r < rc; r++) for (var c = 0; c < cc; c++) setCell(r1 + r, c1 + c, m[r][c], m[r][c]);
      },
      get Formula() {
        if (rc === 1 && cc === 1) return getCell(r1, c1).f;
        var m = [];
        for (var r = r1; r <= r2; r++) {
          var row = [];
          for (var c = c1; c <= c2; c++) row.push(getCell(r, c).f);
          m.push(row);
        }
        return m;
      },
      set Formula(val) {
        var m = (rc === 1 && cc === 1 && !Array.isArray(val)) ? [[val]] : val;
        for (var r = 0; r < rc; r++) for (var c = 0; c < cc; c++) {
          var f = m[r][c];
          setCell(r1 + r, c1 + c, f, String(f).charAt(0) === "=" ? "计算结果" : f);
        }
      },
      get NumberFormat() { return getCell(r1, c1).nf; },
      set NumberFormat(nf) {
        for (var r = r1; r <= r2; r++) for (var c = c1; c <= c2; c++) {
          var cur = getCell(r, c);
          grid[r + "," + c] = { f: cur.f, v: cur.v, nf: nf };
        }
      },
      FormatConditions: {
        get Count() { return cfRules.length; },
        Item: function (idx) { return cfRules[idx - 1]; },
        Add: function (type, op, formula) {
          check(type, 2);
          check(op, undefined);
          var rule = { Formula1: formula, Interior: {}, Font: {}, Delete: function () {
            var pos = cfRules.indexOf(rule);
            if (pos >= 0) cfRules.splice(pos, 1);
          } };
          cfRules.push(rule);
          return rule;
        }
      }
    };
  }
  var mockBook = { Name: "样例.xlsx" };
  var mockSheet = {
    Name: "表1", Parent: mockBook,
    Range: function (addr) {
      var p = TableFormula.parseRangeAddress(addr);
      return makeRange(p.startRow, p.startCol, p.endRow, p.endCol);
    }
  };
  mockBook.ActiveSheet = mockSheet;
  mockBook.Worksheets = { Count: 1, Item: function () { return mockSheet; } };
  var mockApp = { ActiveWorkbook: mockBook, Selection: makeRange(1, 1, 3, 1) };
  var mockHost = { Application: mockApp };

  // 预留列避让测试：跳过 B（非空）与 C:D（已预留）-> 选中 E
  var blank = TableWriter.findBlankColumn(mockHost, {
    book: "样例.xlsx", sheet: "表1", startRow: 1, endRow: 3, afterCol: 1, colCount: 1,
    reservedCols: [{ startCol: 3, endCol: 4 }]
  });
  check(blank.startCol, 5);

  // 自动文本保护（18 位身份证 & 前导零自动设为 @，纯 JS 负数不误判）
  check(TableWriter.needsTextProtection([["110101199001011234"]]), true);
  check(TableWriter.needsTextProtection([["0012"]]), true);
  check(TableWriter.needsTextProtection([["=1+1"]]), true);
  check(TableWriter.needsTextProtection([["-50"]]), true);
  check(TableWriter.needsTextProtection([[-50, 123456789012, true]]), false);
  check(TableWriter.needsTextProtection([["普通文本", "123"]]), false);

  // 目标区域不可读或返回截断数组时严禁当作空白覆盖！
  var unreadableSheet = {
    Name: "不可读", Parent: { Name: "坏.xlsx" },
    Range: function () { return { Value2: null, Formula: null }; }
  };
  var unreadableBook = { Name: "坏.xlsx", ActiveSheet: unreadableSheet, Worksheets: { Count: 1, Item: function () { return unreadableSheet; } } };
  expectError(function () {
    TableWriter.writeMatrix({ Application: { ActiveWorkbook: unreadableBook } },
      { book: "坏.xlsx", sheet: "不可读", startRow: 1, startCol: 1 }, [["值1"], ["值2"]], {});
  }, "无法读取目标区域");
  var throwSheet = {
    Name: "异常表", Parent: { Name: "坏.xlsx" },
    Range: function () { return { get Value2() { throw new Error("COM Err"); }, get Formula() { throw new Error("COM Err"); } }; }
  };
  var throwBook = { Name: "坏.xlsx", ActiveSheet: throwSheet, Worksheets: { Count: 1, Item: function () { return throwSheet; } } };
  expectError(function () {
    TableWriter.writeMatrix({ Application: { ActiveWorkbook: throwBook } },
      { book: "坏.xlsx", sheet: "异常表", startRow: 1, startCol: 1 }, [["单格"]], {});
  }, "无法读取目标区域");

  // 边界越界拦截
  expectError(function () {
    TableWriter.writeMatrix(mockHost, { book: "样例.xlsx", sheet: "表1", startRow: 1048576, startCol: 3 }, [["A"], ["B"]], {});
  }, "1048576");

  // 多列写入按列精确设 @，不污染普通列格式
  TableWriter.writeMatrix(mockHost, { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 6 }, [
    ["姓名", "身份证号"], ["张桐", "110101199001011234"]
  ], { asFormula: false, label: "按列保护" });
  check(getCell(1, 6).nf, "General");
  check(getCell(1, 7).nf, "@");
  TableWriter.undoLast(mockHost);
  check(getCell(1, 7).v, "");

  // 大规模分块写入（6000 行分两块 5000+1000）与一次撤回
  var bigMatrix = [];
  for (var bi = 0; bi < 6000; bi++) bigMatrix.push(["=A" + (bi + 1)]);
  var bigWrite = TableWriter.writeMatrix(mockHost, { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 9 }, bigMatrix, { asFormula: true, label: "大表分块" });
  check(bigWrite.rowCount, 6000);
  check(getCell(1, 9).f, "=A1");
  check(getCell(5001, 9).f, "=A5001");
  check(getCell(6000, 9).f, "=A6000");
  TableWriter.undoLast(mockHost);
  check(getCell(1, 9).f, "");
  check(getCell(6000, 9).f, "");

  // freezeSelectionFormulas：仅固化公式、保留非公式原值、纯负数不设 @、含前导零列独立设 @、支持撤回
  setCell(10, 1, "=SUM(A1:A2)", -50);
  setCell(10, 2, "=A3", "01000000000");
  setCell(11, 1, "'=原文", "=原文");
  setCell(11, 2, "普通", "普通");
  grid["10,1"].nf = "0.00";
  grid["10,2"].nf = "General";
  mockApp.Selection = makeRange(10, 1, 11, 2);
  var frzCancel = TableWriter.freezeSelectionFormulas(mockHost, function () { return false; });
  check(frzCancel.cancelled, true);
  check(getCell(10, 1).f, "=SUM(A1:A2)");
  var frzOk = TableWriter.freezeSelectionFormulas(mockHost, function () { return true; });
  check(frzOk.formulaCount, 2);
  check(getCell(10, 1).v, -50);
  check(getCell(10, 1).nf, "0.00"); // 负数不污染为 @！
  check(getCell(10, 2).v, "01000000000");
  check(getCell(10, 2).nf, "@"); // 前导零公式列自动保护！
  check(getCell(11, 1).v, "=原文"); // 非公式单元格不写坏成 ''=原文！
  TableWriter.undoLast(mockHost);
  check(getCell(10, 1).f, "=SUM(A1:A2)");
  check(getCell(10, 2).f, "=A3");

  // applyExceptionHighlight：用户事后手动追加第 4 条规则时，撤回仅删插件添加的 3 条！
  cfRules.length = 0;
  mockApp.Selection = makeRange(2, 3, 5, 3);
  var hl = TableWriter.applyExceptionHighlight(mockHost);
  check(hl.addedCount, 3);
  var userRule = { Formula1: "=C2>100", Interior: {}, Font: {}, Delete: function () {
    var p = cfRules.indexOf(userRule);
    if (p >= 0) cfRules.splice(p, 1);
  } };
  cfRules.push(userRule);
  check(cfRules.length, 4);
  TableWriter.undoLast(mockHost);
  check(cfRules.length, 1);
  check(cfRules[0].Formula1, "=C2>100");

  // writeBatch 原子校验：第 2 个目标落到非空 B 列，整个批次阻止且第 1 个目标 C 列保持空白！
  expectError(function () {
    TableWriter.writeBatch(mockHost, [
      { target: { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 3 }, matrix: [["=A1"]], options: { asFormula: true } },
      { target: { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 2 }, matrix: [["=A1"]], options: { asFormula: true } }
    ], "原子校验");
  }, "表1!B1 已有内容");
  check(getCell(1, 3).f, "");

  // writeBatch 同表重叠拦截
  expectError(function () {
    TableWriter.writeBatch(mockHost, [
      { target: { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 3 }, matrix: [["A", "B"]], options: { asFormula: false } },
      { target: { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 4 }, matrix: [["C"]], options: { asFormula: false } }
    ], "重叠校验");
  }, "重叠");

  // writeBatch 成功写入两处，点一次 undoLast 全部还原！
  var bRes = TableWriter.writeBatch(mockHost, [
    { target: { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 3 }, matrix: [["标题"], ["=A2"], ["=A3"]], options: { asFormula: true } },
    { target: { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 5 }, matrix: [["01000000000"], ["110101199001011234"], ["正常"]], options: { asFormula: false } }
  ], "整批写入");
  check(bRes.results.length, 2);
  check(getCell(2, 3).f, "=A2");
  check(getCell(1, 5).nf, "@"); // 含前导零与 18 位号自动保护文本格式！
  var undoMsg = TableWriter.undoLast(mockHost);
  check(undoMsg.indexOf("表1!C1:C3") > 0 && undoMsg.indexOf("表1!E1:E3") > 0, true);
  check(getCell(2, 3).f, "");
  check(getCell(1, 5).v, "");

  // 跨窗口 BroadcastChannel 撤回同步：Hub 撤回后，Sidebar 自动清除本地栈避免二次误撤！
  var channels = [];
  function FakeChannel(name) {
    this.name = name;
    this.closed = false;
    channels.push(this);
  }
  FakeChannel.prototype.postMessage = function (msg) {
    var self = this;
    channels.forEach(function (peer) {
      if (peer !== self && !peer.closed && peer.name === self.name && peer.onmessage) {
        peer.onmessage({ data: JSON.parse(JSON.stringify(msg)) });
      }
    });
  };
  FakeChannel.prototype.close = function () { this.closed = true; };

  var hubWin = { BroadcastChannel: FakeChannel };
  var sideWin = { BroadcastChannel: FakeChannel, setTimeout: function () { return 1; }, clearTimeout: function () {} };
  new Function("window", read("addin/js/formula.js") + read("addin/js/writer.js"))(hubWin);
  new Function("window", read("addin/js/formula.js") + read("addin/js/writer.js"))(sideWin);
  // 模拟脚本先于 window.wps 加载，随后 OnAddinLoad 才注入宿主！
  hubWin.TableWriter.startUndoHub(undefined);
  hubWin.TableWriter.startUndoHub(mockHost);
  var undoChangeLog = [];
  sideWin.TableWriter.onUndoChange(function (has) { undoChangeLog.push(has); });
  sideWin.TableWriter.writeMatrix(mockHost, { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 3 }, [["跨窗写入"]], { label: "侧栏写" });
  check(sideWin.TableWriter.hasLocalUndo(), true);
  check(hubWin.TableWriter.hasLocalUndo(), true);
  // 从顶部功能区（Hub）撤回 -> 侧栏本地栈应同步清空并触发 onUndoChange(false)！
  hubWin.TableWriter.undoLast(mockHost);
  check(getCell(1, 3).v, "");
  check(hubWin.TableWriter.hasLocalUndo(), false);
  check(sideWin.TableWriter.hasLocalUndo(), false);
  check(undoChangeLog, [true, false]);
  // 模拟侧栏关闭后重开（无本地栈）向 Hub 发起远程撤回请求！
  sideWin.TableWriter.writeMatrix(mockHost, { book: "样例.xlsx", sheet: "表1", startRow: 1, startCol: 3 }, [["远程撤回值"]], { label: "远程测试" });
  sideWin.TableWriter.resetStacks();
  var remoteRes = null;
  sideWin.TableWriter.undoLast(mockHost, function (ok, msg) { remoteRes = [ok, msg]; });
  check(remoteRes[0], true);
  check(getCell(1, 3).v, "");

  // 一键去空白：B 列非空时自动跳过并写入 C 列，且带前导零自动保护！
  setCell(1, 2, "保留列"); setCell(2, 2, "不覆盖");
  mockApp.Selection = makeRange(1, 1, 3, 1);
  var qtSkip = TableWriter.quickCleanWhitespace(mockHost);
  check(qtSkip.changed, 2);
  check(qtSkip.address, "表1!C1:C3");
  check(getCell(2, 2).v, "不覆盖");
  check(getCell(3, 3).v, "01000000000");
  check(getCell(3, 3).nf, "@");
  TableWriter.undoLast(mockHost);
  check(getCell(3, 3).v, "");

  // B 列为空时写入紧邻 B 列
  setCell(1, 2, ""); setCell(2, 2, "");
  mockApp.Selection = makeRange(1, 1, 3, 1);
  var qt = TableWriter.quickCleanWhitespace(mockHost);
  check(qt.changed, 2);
  check(qt.address, "表1!B1:B3");
  check(getCell(3, 2).v, "01000000000");
  check(getCell(3, 2).nf, "@");
  TableWriter.undoLast(mockHost);
  check(getCell(3, 2).v, "");

  // 撤回栈上限 20 条验证（连续写 25 次，最多撤回 20 次）
  TableWriter.resetStacks();
  for (var ui = 0; ui < 25; ui++) {
    TableWriter.writeMatrix(mockHost, { book: "样例.xlsx", sheet: "表1", startRow: 30 + ui, startCol: 1 }, [["v" + ui]], {});
  }
  var undone = 0;
  while (TableWriter.hasLocalUndo()) { TableWriter.undoLast(mockHost); undone++; }
  check(undone, 20);
  check(getCell(54, 1).v, ""); // 最新一条已还原
  check(getCell(30, 1).v, "v0"); // 超过 20 条上限的最旧记录已出栈
})();

// 7. 内容标准化既有算法全量回归
eval(read("tools/test_names.js"));

// 8. 通知提取与新功能区（4 分组 10 按钮 + 4 大按钮 + 侧边栏路由 + 浮窗回归）
(function () {
  var text = "参加会议的单位有青中、青西社区、市委办、市府办、建投、城投、云杉建筑公司，请各单位按时参加。";
  function names(value) {
    return TableInput.extractNames(value).map(function (part) {
      check(value.slice(part.start, part.end), part.name);
      return part.name;
    });
  }
  check(names(text), ["青中", "青西社区", "市委办", "市府办", "建投", "城投", "云杉建筑公司"]);

  var ribbonXml = read("addin/ribbon.xml");
  check(/<group id="staNormalize" label="规范整理">/.test(ribbonXml), true);
  check(/<group id="staFormulas" label="公式关联">/.test(ribbonXml), true);
  check(/<group id="staQuick" label="快捷操作">/.test(ribbonXml), true);
  check(/<group id="staHelp" label="帮助">/.test(ribbonXml), true);
  check(ribbonXml.match(/<button id="sta\w+"/g).length, 10);
  check(ribbonXml.match(/size="large"/g).length, 4);
  check(/staMerge|staPanel|staInspect/.test(ribbonXml), false);

  var createdPanes = [], alerts = [], dialogs = [];
  var paneHost = {
    navigator: { platform: "Win32", userAgent: "Windows" },
    location: { href: "file:///test/index.html" },
    screen: { availWidth: 1920, availHeight: 1080 },
    alert: function (msg) { alerts.push(msg); },
    wps: {
      CreateTaskPane: function (url, title) {
        var p = { url: url, title: title, Visible: false, DockPosition: 0 };
        createdPanes.push(p);
        return p;
      },
      ShowDialog: function (url, title, w, h) {
        dialogs.push({ url: url, title: title, w: w, h: h });
        return true;
      }
    }
  };
  new Function("window", read("addin/js/floating.js") + read("addin/js/ribbon.js"))(paneHost);
  check(paneHost.ribbon.OnAddinLoad(), true);
  // 校验全部 10 个功能区图标映射且每个 PNG 文件真实存在于 addin/images/
  var fm = $.NSFileManager.defaultManager;
  ["staNames", "staClean", "staMatch", "staReconcile", "staQuickTrim",
    "staHighlight", "staFreeze", "staUndo", "staGuide", "staVersion"].forEach(function (btnId) {
    var img = paneHost.ribbon.GetImage({ Id: btnId });
    check(img.indexOf("images/") === 0 && img.indexOf(".png") > 0, true);
    check(fm.fileExistsAtPath("addin/" + img), true);
  });
  paneHost.ribbon.OnNames();
  paneHost.ribbon.OnClean();
  check(createdPanes[0].Visible, false); // 切换工具时自动隐藏前一个侧边栏
  check(createdPanes[1].Visible, true);
  paneHost.ribbon.OnMatch();
  paneHost.ribbon.OnReconcile();
  check(createdPanes.map(function (p) { return p.url; }), [
    "file:///test/ui/dock.html#names",
    "file:///test/ui/clean.html",
    "file:///test/ui/match.html",
    "file:///test/ui/reconcile.html"
  ]);
  check(createdPanes.every(function (p) { return p.DockPosition === 2; }), true);
  paneHost.ribbon.OnGuide();
  paneHost.ribbon.OnBoundary();
  check(dialogs.length, 2);
  check(dialogs[0].url.indexOf("panel.html?dialog#guide") > 0, true);
  check(dialogs[1].url.indexOf("panel.html?dialog#boundary") > 0, true);

  // 无 CreateTaskPane 宿主降级为浮窗
  var fallbackDialogs = [];
  var fallbackHost = {
    navigator: { platform: "MacIntel", userAgent: "Macintosh" },
    location: { href: "file:///test/index.html" },
    screen: { availWidth: 1440, availHeight: 900 },
    alert: function () {},
    wps: {
      CreateWebDialog: function (url, title, w, h) {
        var d = { url: url, title: title, w: w, h: h, Visible: false };
        fallbackDialogs.push(d);
        return d;
      }
    }
  };
  new Function("window", read("addin/js/floating.js") + read("addin/js/ribbon.js"))(fallbackHost);
  fallbackHost.ribbon.OnNames();
  fallbackHost.ribbon.OnClean();
  check(fallbackDialogs[0].url.indexOf("dock.html?floating&dialog#names") > 0, true);
  check(fallbackDialogs[1].url.indexOf("clean.html?dialog") > 0, true);
  check(fallbackDialogs.every(function (d) { return d.Visible === true; }), true);
})();

console.log("通过 " + count + " 项检查");
