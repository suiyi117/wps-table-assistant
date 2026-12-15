ObjC.import("Foundation");
var window = this;
function read(path) {
  return $.NSString.stringWithContentsOfFileEncodingError(path, $.NSUTF8StringEncoding, null).js;
}
eval(read("addin/js/input.js"));
eval(read("addin/js/match.js"));
eval(read("addin/js/pinyin.js"));
eval(read("addin/js/names.js"));
eval(read("addin/js/merge.js"));
eval(read("addin/js/clean.js"));
eval(read("addin/js/reconcile.js"));

(function () {
  "use strict";

  function benchSize(n) {
    var targetLines = ["姓名\t单位"];
    var sourceLines = ["姓名\t单位\t职务\t职级"];
    var expRows = [], actRows = [], cleanRows = [];
    var i, unit, name, role;
    for (i = 0; i < n; i++) {
      unit = "青川市第" + (i % 50 + 1) + "单位";
      name = "虚构人" + i;
      role = i % 3 === 0 ? "科员" : (i % 3 === 1 ? "副主任" : "主任");
      targetLines.push(name + "\t" + (i % 10 === 0 ? "青川第" + (i % 50 + 1) + "单位" : unit));
      sourceLines.push(name + "\t" + unit + "\t" + role + "\t四级");
      expRows.push([name, unit, role]);
      actRows.push([name, unit, i % 20 === 0 ? "主任" : role]);
      cleanRows.push([
        i % 5 === 0 ? "虚构　人" + i : name,
        i % 10 === 0 ? "青川教局" : unit,
        i % 4 === 0 ? "2026.12.1" : (i % 17 === 0 ? "03/04/05" : "2026-12-01"),
        i % 3 === 0 ? "010 0000 " + String(1000 + (i % 9000)) : "13800001234"
      ]);
    }
    var targetText = targetLines.join("\n");
    var sourceText = sourceLines.join("\n");
    var aliases = [];
    for (i = 1; i <= 50; i++) aliases.push(["青川市第" + i + "单位", "青川第" + i + "单位"]);

    // 1. TableInput parse + project
    var t0 = Date.now();
    var target = TableInput.project(targetText, [0, 1], true, "待查名单");
    var source = TableInput.project(sourceText, [0, 1, 2], true, "来源名单");
    var parseMs = Date.now() - t0;

    // 2. TableMatch preview + filter
    t0 = Date.now();
    var matchRes = TableMatch.preview(target, source, aliases);
    var reviewCount = matchRes.filter(function (r) { return r.hits.length !== 1; }).length;
    var matchMs = Date.now() - t0;

    // 3. TableReconcile + filter
    t0 = Date.now();
    var recRes = TableReconcile.reconcile(expRows, actRows, {
      expectedKeyCols: [0, 1], actualKeyCols: [0, 1], keyNames: ["姓名", "单位"],
      expectedCompareCols: [2], actualCompareCols: [2], compareNames: ["职务"],
      expectedStartRow: 2, actualStartRow: 2
    });
    var changedCount = recRes.records.filter(function (r) { return r.group === "信息变化"; }).length;
    var reconcileMs = Date.now() - t0;

    // 4. TableMerge (10 tables totaling n rows)
    var schema = TableMerge.defaultSchema();
    var tables = [], perTable = Math.floor(n / 10);
    for (var t = 0; t < 10; t++) {
      var rows = [["姓名", "单位", "职务"]];
      for (i = 0; i < perTable; i++) {
        rows.push(["汇总人" + (t * perTable + i), "青川市第" + (i % 20 + 1) + "单位", "科员"]);
      }
      tables.push({ id: "t" + t, fileName: "上报" + (t + 1) + ".xlsx", sheetName: "Sheet1", startRow: 1, rawRows: rows });
    }
    t0 = Date.now();
    var mergeRes = TableMerge.merge(tables, schema);
    var mergeMs = Date.now() - t0;

    // 5. TableClean (4 rules enabled)
    t0 = Date.now();
    var cleanSes = TableClean.createSession(["姓名", "单位", "日期", "电话"], cleanRows, {
      rules: { 0: "name_trim", 1: "unit_alias", 2: "date_iso", 3: "phone_text" },
      aliases: [["青川市教育局", "青川教局"]],
      startRow: 2
    });
    var cleanedOut = cleanSes.outputRows();
    var cleanMs = Date.now() - t0;

    console.log(
      "规模 " + n + " 行 | 解析映射 " + parseMs + "ms | 跨表匹配+筛选 " + matchMs + "ms（待核实 " + reviewCount + "）" +
      " | 双向核对+筛选 " + reconcileMs + "ms（变化 " + changedCount + "）" +
      " | 10表汇总 " + mergeMs + "ms（" + mergeRes.rows.length + " 行）" +
      " | 四规则清洗 " + cleanMs + "ms（输出 " + cleanedOut.length + " 行，变更 " + cleanSes.summary().applied + " 处）"
    );
  }

  benchSize(1000);
  benchSize(10000);
})();
