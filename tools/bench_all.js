ObjC.import("Foundation");
var window = this;
function read(path) {
  return $.NSString.stringWithContentsOfFileEncodingError(path, $.NSUTF8StringEncoding, null).js;
}
eval(read("addin/js/formula.js"));
eval(read("addin/js/clean.js"));

(function () {
  "use strict";

  function benchSize(n) {
    var cleanRows = [];
    for (var i = 0; i < n; i++) {
      cleanRows.push([
        i % 5 === 0 ? "虚构　人" + i : "虚构人" + i,
        i % 4 === 0 ? "2026.12.1" : (i % 17 === 0 ? "03/04/05" : "2026-12-01"),
        i % 3 === 0 ? "010 0000 " + String(1000 + (i % 9000)) : "13800001234"
      ]);
    }

    var t0 = Date.now();
    var lookup = TableFormula.buildLookupFormulas({
      targetSheet: "报名表", targetStartRow: 2, targetEndRow: n + 1,
      conditions: [
        { targetCol: 1, sourceCol: 1, sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: n + 1 },
        { targetCol: 2, sourceCol: 2, sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: n + 1 }
      ],
      returns: [{ sourceCol: 3, sourceSheet: "通讯录", sourceStartRow: 2, sourceEndRow: n + 1 }],
      mode: "safe", rangeMode: "locked"
    });
    var lookupMs = Date.now() - t0;

    t0 = Date.now();
    var rec = TableFormula.buildReconcileFormulas({
      tableA: { sheet: "表A", startRow: 2, endRow: n + 1, outStartCol: 4 },
      tableB: { sheet: "表B", startRow: 2, endRow: n + 1, outStartCol: 4 },
      keyPairs: [{ colA: 1, headerA: "姓名", colB: 1, headerB: "姓名" }, { colA: 2, headerA: "单位", colB: 2, headerB: "单位" }],
      compPairs: [{ colA: 3, headerA: "职务", colB: 3, headerB: "职务" }],
      includeSummary: true
    });
    var recMs = Date.now() - t0;

    t0 = Date.now();
    var diag = TableClean.scan(["姓名", "日期", "电话"], cleanRows);
    var cleanSes = TableClean.createSession(["姓名", "日期", "电话"], cleanRows, {
      startRow: 2, rules: diag.recommended
    });
    var out = cleanSes.outputRows();
    var cleanMs = Date.now() - t0;

    console.log(
      "规模 " + n + " 行 | 跨表匹配公式生成 " + lookupMs + "ms（" + lookup.rowCount + " 行）" +
      " | 双向核对公式生成 " + recMs + "ms（A:" + rec.tableA.rowCount + " / B:" + rec.tableB.rowCount + "）" +
      " | 扫描+管道清洗 " + cleanMs + "ms（输出 " + out.length + " 行，变更 " + cleanSes.summary().applied + " 处）"
    );
  }

  benchSize(1000);
  benchSize(10000);
})();
