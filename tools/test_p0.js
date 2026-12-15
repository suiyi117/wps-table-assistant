(function () {
  "use strict";

  // 1. TableInput 新增工具测试
  check(TableInput.asText("=1+1"), "'=1+1");
  check(TableInput.asText(" \u200b-200"), "' \u200b-200");
  check(TableInput.asText("正常文本"), "正常文本");
  check(TableInput.parseCsv("\ufeff姓名,单位,备注\r\n张三,\"青川市,教育局\",\"含\"\"引号\"\"\""),
    [["姓名", "单位", "备注"], ["张三", "青川市,教育局", "含\"引号\""]]);
  expectError(function () { TableInput.parseCsv("姓名,单位\n\"未闭合,甲局"); }, "第 2 行");

  (function () {
    var sheet1 = {
      Name: "甲表",
      UsedRange: { Row: 2, Rows: { Count: 2 }, Columns: { Count: 2 }, Value2: [["姓名", "单位"], ["张桐", "甲局"]] }
    };
    var sheet2 = {
      Name: "单格",
      UsedRange: { Row: 1, Rows: { Count: 1 }, Columns: { Count: 1 }, Value2: "标题" }
    };
    var badSheet = {
      Name: "异常表",
      UsedRange: { Row: 1, Rows: { Count: 1 }, Columns: { Count: 1 }, Value2: [["含\n换行"]] }
    };
    var sheets = [sheet1, sheet2, badSheet];
    var mockHost = {
      Application: {
        ActiveWorkbook: {
          Name: "测试汇总.xlsx",
          Worksheets: { Count: sheets.length, Item: function (i) { return sheets[i - 1]; } }
        },
        Selection: {
          Row: 3, Address: "$A$3:$B$4", Worksheet: { Name: "甲表" },
          Rows: { Count: 2 }, Columns: { Count: 2 }, Areas: { Count: 1 },
          Value2: [["姓名", "单位"], ["张桐", "甲局"]]
        }
      }
    };
    check(TableInput.workbookSheets(mockHost), { book: "测试汇总.xlsx", sheets: ["甲表", "单格", "异常表"] });
    check(TableInput.readSheet(mockHost, "甲表"), {
      book: "测试汇总.xlsx", sheet: "甲表", startRow: 2, rows: [["姓名", "单位"], ["张桐", "甲局"]]
    });
    check(TableInput.readSheet(mockHost, "单格").rows, [["标题"]]);
    expectError(function () { TableInput.readSheet(mockHost, "异常表"); }, "换行");
    expectError(function () { TableInput.readSheet(mockHost, "不存在"); }, "未找到工作表");
    var selTable = TableInput.readSelectionTable(mockHost);
    check(selTable.label, "甲表!A3:B4");
    check(selTable.rows, [["姓名", "单位"], ["张桐", "甲局"]]);
  })();

  // 2. TableMatch.previewMulti 测试（不影响原有 preview）
  (function () {
    var src = [["张三", "甲局", 0, "科员"], ["李四", "乙局", "", "主任"], ["王五", "甲局", "A", "B"], ["王五", "甲局", "C", "D"]];
    var multi = TableMatch.previewMulti([["张三", "甲局"], ["李四", "乙局"], ["王五", "甲局"]], src, []);
    check(multi[0], { status: "唯一匹配", hits: [0], values: [0, "科员"] });
    check(multi[1], { status: "唯一匹配", hits: [1], values: ["", "主任"] });
    check(multi[2], { status: "多条待核实", hits: [2, 3], values: null });
  })();

  // 3. TableMerge 测试（统一模板、调换列序、改名表头、多行标题、重名表头、缺必需列、重复表头、空行与失败表）
  (function () {
    var schema = TableMerge.defaultSchema();
    var dupDetect = TableMerge.detectHeaderAndMapping([["姓名", "姓名", "单位"]], schema);
    check(dupDetect.duplicateHeaders, ["姓名"]);
    check(dupDetect.mapping.c1, -1);

    var multiTitle = TableMerge.detectHeaderAndMapping([
      ["某会议参会回执", "", ""],
      ["姓名", "单位", "职务"],
      ["张桐", "甲局", "科员"]
    ], schema);
    check(multiTitle.headerRow, 2);
    check(multiTitle.autoResolved, true);

    var merged = TableMerge.merge([
      {
        id: "t1", fileName: "甲上报.xlsx", sheetName: "Sheet1", startRow: 1,
        rawRows: [
          ["姓名", "单位", "职务"],
          ["张　桐", "青川教局", "科员"],
          ["", "", ""],
          ["姓名", "单位", "职务"],
          ["", "甲局", "科员"]
        ]
      },
      {
        id: "t2", fileName: "乙上报.xlsx", sheetName: "报名", startRow: 1,
        rawRows: [
          ["职务", "单位", "姓名"],
          ["主任", "甲局", "林禾"]
        ]
      },
      {
        id: "t3", fileName: "丙上报.xlsx", sheetName: "人员", startRow: 1,
        rawRows: [
          ["人员", "部门", "岗位"],
          ["方宁", "乙局", "主任"]
        ]
      },
      {
        id: "t4", fileName: "丁上报.xlsx", sheetName: "损坏", error: "文件无法读取"
      }
    ], schema);

    check(merged.report[0].status, "已纳入");
    check(merged.report[0].includedRows, 2);
    check(merged.report[0].skippedEmpty, 1);
    check(merged.report[0].skippedHeaders, 1);
    check(merged.report[0].pendingRows, 1);
    check(merged.report[1].status, "已纳入");
    check(merged.report[2].status, "缺必需列");
    check(merged.report[2].missingColumns, ["姓名", "单位"]);
    check(merged.report[3].status, "读取失败");
    check(merged.unprocessedCount, 2);
    check(merged.incompleteWarning.indexOf("2 份未处理") >= 0, true);
    check(merged.rows.length, 3);
    check(merged.rows[0].sourceRow, 2);
    check(merged.rows[1].sourceRow, 5);
    check(merged.rows[1].hasMissingRequired, true);
    check(merged.rows[2].values, ["林禾", "甲局", "主任"]);
  })();

  // 4. TableClean 测试（四类字段规则、歧义保留、别名冲突、全称表联动、逐项排除）
  (function () {
    check(TableClean.cleanName("张　桐").suggested, "张桐");
    check(TableClean.cleanDate("2026.12.1").suggested, "2026-12-01");
    check(TableClean.cleanDate("2026年3月5日").suggested, "2026-03-05");
    check(TableClean.cleanDate("20261201").suggested, "2026-12-01");
    check(TableClean.cleanDate("46357").suggested, "2026-12-01");
    check(TableClean.cleanDate("03/04/05").status, "歧义保留");
    check(TableClean.cleanDate("03/04/2026").status, "歧义保留");
    check(TableClean.cleanDate("2026-02-30").status, "歧义保留");
    check(TableClean.cleanPhone("010 0000 0000").suggested, "01000000000");
    check(TableClean.cleanPhone("1012345678").status, "歧义保留");
    check(TableClean.cleanPhone("010-12345678 转 101").status, "歧义保留");

    expectError(function () {
      TableClean.createSession(["单位"], [["市教局"]], {
        rules: { 0: "unit_alias" },
        aliases: [["青川市教育局", "市教局"], ["白榆市教育局", "市教局"]]
      });
    }, "冲突");

    var session = TableClean.createSession(
      ["姓名", "单位", "日期", "电话"],
      [
        ["张　桐", "青川教局", "2026.12.1", "010 0000 0000"],
        ["李明", "云城城投", "03/04/05", "1012345678"],
        ["王芳", "云城市府办", "2026-12-01", "13800000000"]
      ],
      {
        rules: { 0: "name_trim", 1: "unit_alias", 2: "date_iso", 3: "phone_text" },
        aliases: [["青川市教育局", "青川教局"]],
        standards: ["云城城市建设投资集团有限公司", "云城城投发展有限公司", "云城市人民政府办公室"],
        startRow: 2
      }
    );
    var sum = session.summary();
    check(sum.applied, 5);
    check(sum.ambiguous, 3);
    var out = session.outputRows();
    check(out[0], ["张桐", "青川市教育局", "2026-12-01", "01000000000"]);
    check(out[1], ["李明", "云城城投", "03/04/05", "1012345678"]);
    check(out[2], ["王芳", "云城市人民政府办公室", "2026-12-01", "13800000000"]);

    // 排除第一条姓名修改后，恢复原文
    var firstItem = session.getItems()[0];
    session.toggleExclude(firstItem.id);
    check(session.outputRows()[0][0], "张　桐");
    check(session.summary().excluded, 1);
  })();

  // 5. TableReconcile 调动场景（单字段身份：人员编号，比较：单位与职务）与缺项/双侧重复
  (function () {
    var transfer = TableReconcile.reconcile(
      [["E01", "张桐", "甲局", "科员"], ["", "缺号人", "甲局", "科员"], ["E02", "重号甲", "甲局", "科员"], ["E02", "重号乙", "甲局", "科员"]],
      [["E01", "张桐", "乙局", "主任"], ["E02", "重号甲", "甲局", "科员"]],
      {
        expectedKeyCols: [0], actualKeyCols: [0], keyNames: ["人员编号"],
        expectedCompareCols: [2, 3], actualCompareCols: [2, 3], compareNames: ["单位", "职务"],
        expectedStartRow: 2, actualStartRow: 2
      }
    );
    check(transfer.counts.missing, 1);
    check(transfer.counts.changed, 1);
    check(transfer.counts.duplicate, 1);
    var changedRec = transfer.records.filter(function (r) { return r.group === "信息变化"; })[0];
    check(changedRec.changes.length, 2);
    check(changedRec.detail, "单位：甲局 → 乙局；职务：科员 → 主任");
    var dupRec = transfer.records.filter(function (r) { return r.group === "重复复核"; })[0];
    check(dupRec.status, "应报名单重复");
    check(dupRec.expectedEntries.length, 2);
  })();

  // 6. 需求文档「联合验收样例（虚构）」完整端到端回归：表格汇总 -> 数据清洗 -> 双向核对 -> 催报名单复制
  (function () {
    var schema = TableMerge.defaultSchema();
    var merged = TableMerge.merge([
      {
        id: "u1", fileName: "甲单位上报.xlsx", sheetName: "报名表", startRow: 1,
        rawRows: [["姓名", "单位", "职务"], ["张　桐", "青川教局", "科员"]]
      },
      {
        id: "u2", fileName: "乙单位上报.xlsx", sheetName: "Sheet1", startRow: 1,
        rawRows: [["职务", "单位", "姓名"], ["主任", "甲局", "林禾"], ["主任", "甲局", "林禾"]]
      },
      {
        id: "u3", fileName: "丙单位上报.xlsx", sheetName: "参会人员", startRow: 1,
        headerRow: 1,
        mapping: { c1: 0, c2: 1, c3: 2 },
        rawRows: [["人员", "部门", "岗位"], ["方宁", "乙局", "主任"], ["陈星", "丁局", "科员"]]
      }
    ], schema);
    check(merged.unprocessedCount, 0);
    check(merged.rows.length, 5);

    var tableData = merged.toTableData(true);
    // columns: [来源文件, 工作表, 原行号, 姓名, 单位, 职务]
    var cleaned = TableClean.createSession(tableData.headers, tableData.rows, {
      rules: { 3: "name_trim", 4: "unit_alias" },
      aliases: [["青川市教育局", "青川教局"]],
      startRow: 2
    });
    check(cleaned.summary().applied, 2);
    var actualRows = cleaned.outputRows();

    var expectedRows = [
      ["张桐", "青川市教育局", "科员"],
      ["林禾", "甲局", "主任"],
      ["方宁", "乙局", "科员"],
      ["周岚", "丙局", "科员"]
    ];
    var rec = TableReconcile.reconcile(expectedRows, actualRows, {
      expectedKeyCols: [0, 1], actualKeyCols: [3, 4], keyNames: ["姓名", "单位"],
      expectedCompareCols: [2], actualCompareCols: [5], compareNames: ["职务"],
      expectedStartRow: 2, actualStartRow: 2,
      actualTraceCols: { file: 0, sheet: 1, row: 2 }
    });
    check(rec.counts.matched, 1);
    check(rec.counts.duplicate, 1);
    check(rec.counts.changed, 1);
    check(rec.counts.unregistered, 1);
    check(rec.counts.added, 1);

    var byName = {};
    rec.records.forEach(function (r) { byName[r.keys[0]] = r; });
    check(byName["张桐"].status, "已报名");
    check(byName["林禾"].status, "疑似重复报名");
    check(byName["林禾"].actualEntries.length, 2);
    check(byName["方宁"].status, "已报名（有变化）");
    check(byName["方宁"].detail, "职务：科员 → 主任");
    check(byName["周岚"].status, "未报名");
    check(byName["陈星"].status, "新增待确认");

    var remind = rec.records.filter(function (r) { return r.group === "未报名"; });
    var tsv = rec.formatCopy(remind);
    check(tsv.split("\n").length, 2);
    check(tsv.indexOf("周岚\t丙局\t未报名") >= 0, true);
  })();

  // 7. 内存流转 raw=true 不加公式单引号，剪贴板导出默认加单引号保护
  (function () {
    var schema = TableMerge.defaultSchema();
    var m = TableMerge.merge([{
      id: "f1", fileName: "公式测试.xlsx", sheetName: "Sheet1", startRow: 1,
      rawRows: [["姓名", "单位", "职务"], ["张桐", "=测试单位", "-200"]]
    }], schema);
    check(m.toTsv(true).indexOf("\t'=测试单位\t'-200") >= 0, true);
    check(m.toTsv(true, true).indexOf("\t=测试单位\t-200") >= 0, true);
    var cl = TableClean.createSession(["姓名", "单位"], [["张　桐", "=测试单位"]], { rules: { 0: "name_trim" }, startRow: 2 });
    check(cl.toTsv(true).indexOf("张桐\t'=测试单位") >= 0, true);
    check(cl.toTsv(true, true).indexOf("张桐\t=测试单位") >= 0, true);
  })();
})();
