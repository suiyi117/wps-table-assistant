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
  // 保留原始行位置，空行也占一个来源序号。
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
  function selection(host, minimum) {
    if (!host) throw new Error("请在 WPS 表格中读取选区，或直接粘贴数据。");
    var app = host.EtApplication ? host.EtApplication() : host.Application;
    var range = app.Selection;
    var width = range && range.Columns && range.Columns.Count;
    if (!width || width < minimum ||
        (range.Areas && range.Areas.Count !== 1)) {
      throw new Error("请连续选中至少 " + minimum + " 列数据。");
    }
    if (range.Rows.Count > 10000) throw new Error("请分批选择，每次最多 10000 行。");
    var rows = range.Value2;
    if (!Array.isArray(rows) || rows.length !== range.Rows.Count) throw new Error("无法读取选区，请复制后粘贴。");
    return rows.map(function (row) {
      if (!Array.isArray(row) || row.length !== width) throw new Error("选区格式有误，请复制后粘贴。");
      return row.map(function (cell) {
        var text = cell == null ? "" : String(cell);
        if (/[\t\r\n]/.test(text)) throw new Error("暂不支持含换行或制表符的单元格。");
        return text;
      }).join("\t");
    }).join("\n");
  }
  root.TableInput = { parse: parse, project: project, selection: selection };
})(typeof window !== "undefined" ? window : this);
