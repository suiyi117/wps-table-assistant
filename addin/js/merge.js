(function (root) {
  "use strict";

  function trimText(value) {
    return String(value == null ? "" : value).trim();
  }

  function escapeCell(value) {
    if (root.TableInput && typeof root.TableInput.asText === "function") {
      return root.TableInput.asText(value);
    }
    var text = value == null ? "" : String(value);
    return /^[\s\u200b]*[=+@"-]/.test(text) ? "'" + text : text;
  }

  function isEmptyRow(row) {
    if (!row || !row.length) return true;
    var i;
    for (i = 0; i < row.length; i++) {
      if (trimText(row[i])) return false;
    }
    return true;
  }

  function defaultSchema() {
    return {
      columns: [
        { id: "c1", name: "姓名", required: true },
        { id: "c2", name: "单位", required: true },
        { id: "c3", name: "职务", required: false }
      ]
    };
  }

  function normalizeSchema(schema) {
    var cols = (schema && schema.columns) || [];
    if (!cols.length) throw new Error("目标总表至少需要一列。");
    var seen = Object.create(null);
    return cols.map(function (col, i) {
      var name = trimText(col.name);
      if (!name) throw new Error("目标总表第 " + (i + 1) + " 列名称不能为空。");
      if (seen[name]) throw new Error("目标总表列名重复：" + name);
      seen[name] = true;
      return { id: col.id || ("c" + (i + 1)), name: name, required: !!col.required };
    });
  }

  function mapTitles(titles, columns) {
    var counts = Object.create(null);
    titles.forEach(function (t) {
      if (t) counts[t] = (counts[t] || 0) + 1;
    });
    var mapping = Object.create(null);
    var duplicateHeaders = [];
    var unmappedColumns = [];
    var missingRequired = [];
    var matchedCount = 0;
    columns.forEach(function (col) {
      var idx = titles.indexOf(col.name);
      if (idx >= 0 && counts[col.name] === 1) {
        mapping[col.id] = idx;
        matchedCount++;
      } else {
        mapping[col.id] = -1;
        unmappedColumns.push(col.name);
        if (col.required) missingRequired.push(col.name);
        if (idx >= 0 && counts[col.name] > 1) duplicateHeaders.push(col.name);
      }
    });
    return {
      mapping: mapping,
      duplicateHeaders: duplicateHeaders,
      unmappedColumns: unmappedColumns,
      missingRequired: missingRequired,
      matchedCount: matchedCount
    };
  }

  function detectHeaderAndMapping(rawRows, schema, preferredHeaderRow) {
    var columns = normalizeSchema(schema);
    var rows = rawRows || [];
    var headerRow = 0;
    var titles = [];
    var result;
    if (preferredHeaderRow === 0) {
      headerRow = 0;
      var maxWidth = rows.length ? rows[0].length : 0;
      var k;
      for (k = 0; k < maxWidth; k++) titles.push("");
      result = mapTitles(titles, columns);
    } else if (typeof preferredHeaderRow === "number" && preferredHeaderRow >= 1 && preferredHeaderRow <= rows.length) {
      headerRow = preferredHeaderRow;
      titles = (rows[headerRow - 1] || []).map(trimText);
      result = mapTitles(titles, columns);
    } else {
      var bestRow = 0, bestScore = -1, bestTitles = [], bestResult = null;
      var nonEmptySeen = 0, firstNonEmpty = 0, i;
      for (i = 0; i < rows.length && nonEmptySeen < 5; i++) {
        if (isEmptyRow(rows[i])) continue;
        nonEmptySeen++;
        if (!firstNonEmpty) firstNonEmpty = i + 1;
        var candidateTitles = rows[i].map(trimText);
        var mapped = mapTitles(candidateTitles, columns);
        if (mapped.matchedCount > bestScore) {
          bestScore = mapped.matchedCount;
          bestRow = i + 1;
          bestTitles = candidateTitles;
          bestResult = mapped;
        }
      }
      if (bestScore > 0) {
        headerRow = bestRow;
        titles = bestTitles;
        result = bestResult;
      } else if (firstNonEmpty) {
        headerRow = firstNonEmpty;
        titles = rows[firstNonEmpty - 1].map(trimText);
        result = mapTitles(titles, columns);
      } else {
        headerRow = 0;
        titles = [];
        result = mapTitles(titles, columns);
      }
    }
    return {
      headerRow: headerRow,
      titles: titles,
      mapping: result.mapping,
      duplicateHeaders: result.duplicateHeaders,
      unmappedColumns: result.unmappedColumns,
      missingRequired: result.missingRequired,
      autoResolved: !result.missingRequired.length && !result.duplicateHeaders.length && !result.unmappedColumns.length
    };
  }

  function isRepeatedHeader(row, headerTitles, mappedIndices) {
    if (!headerTitles || !headerTitles.length || isEmptyRow(row)) return false;
    var checks = 0, matched = 0, i;
    for (i = 0; i < headerTitles.length; i++) {
      if (!headerTitles[i]) continue;
      checks++;
      if (trimText(row[i]) === headerTitles[i]) matched++;
    }
    if (checks >= 2 && matched === checks) return true;
    if (mappedIndices && mappedIndices.length) {
      var mChecks = 0, mMatched = 0;
      for (i = 0; i < mappedIndices.length; i++) {
        var idx = mappedIndices[i];
        if (idx >= 0 && headerTitles[idx]) {
          mChecks++;
          if (trimText(row[idx]) === headerTitles[idx]) mMatched++;
        }
      }
      if (mChecks >= 1 && mMatched === mChecks) return true;
    }
    return false;
  }

  function merge(tables, schema) {
    var columns = normalizeSchema(schema);
    var headers = ["来源文件", "工作表", "原行号"].concat(columns.map(function (c) { return c.name; }));
    var mergedRows = [];
    var report = [];
    var unprocessedCount = 0;

    (tables || []).forEach(function (table, tableIndex) {
      var id = table.id || ("t" + (tableIndex + 1));
      var fileName = trimText(table.fileName) || ("来源表 " + (tableIndex + 1));
      var sheetName = trimText(table.sheetName) || "Sheet1";
      var rawRows = table.rawRows || [];
      var startRow = Number(table.startRow) || 1;
      var item = {
        id: id,
        fileName: fileName,
        sheetName: sheetName,
        status: "已纳入",
        includedRows: 0,
        skippedEmpty: 0,
        skippedHeaders: 0,
        pendingRows: 0,
        missingColumns: [],
        reason: ""
      };

      if (table.error) {
        item.status = "读取失败";
        item.reason = "《" + fileName + "》工作表「" + sheetName + "」读取失败：" + table.error;
        unprocessedCount++;
        report.push(item);
        return;
      }

      if (!rawRows.length) {
        item.status = "读取失败";
        item.reason = "《" + fileName + "》工作表「" + sheetName + "」没有可读取的数据行。";
        unprocessedCount++;
        report.push(item);
        return;
      }

      var detected = detectHeaderAndMapping(rawRows, { columns: columns },
        table.headerRow === 0 || typeof table.headerRow === "number" ? table.headerRow : null);
      var headerRow = table.headerRow === 0 || typeof table.headerRow === "number" ? table.headerRow : detected.headerRow;
      var mapping = table.mapping || detected.mapping;
      var headerTitles = headerRow > 0 && rawRows[headerRow - 1] ? rawRows[headerRow - 1].map(trimText) : [];
      var maxWidth = 0;
      rawRows.forEach(function (r) { if (r && r.length > maxWidth) maxWidth = r.length; });

      var usedCols = Object.create(null);
      var dupMapped = [];
      var missingReq = [];
      var unmappedOpt = [];
      var mappedIndices = [];

      columns.forEach(function (col) {
        var colIdx = mapping && typeof mapping[col.id] === "number" ? mapping[col.id] : -1;
        if (colIdx < 0 || colIdx >= maxWidth) {
          if (col.required) missingReq.push(col.name);
          else unmappedOpt.push(col.name);
          return;
        }
        if (usedCols[colIdx]) {
          dupMapped.push(usedCols[colIdx] + " 与 " + col.name);
        } else {
          usedCols[colIdx] = col.name;
          mappedIndices.push(colIdx);
        }
      });

      if (dupMapped.length) {
        item.status = "待确认映射";
        item.reason = "《" + fileName + "》工作表「" + sheetName + "」存在重复映射到同一源列：" + dupMapped.join("、") + "，请调整列对应关系。";
        unprocessedCount++;
        report.push(item);
        return;
      }

      if (missingReq.length) {
        item.status = "缺必需列";
        item.missingColumns = missingReq;
        item.reason = "《" + fileName + "》工作表「" + sheetName + "」缺少必需列：" + missingReq.join("、") + "，请确认表头行并指定列对应关系。";
        unprocessedCount++;
        report.push(item);
        return;
      }

      if (unmappedOpt.length && !table.confirmed && !detected.autoResolved) {
        item.status = "待确认映射";
        item.reason = "《" + fileName + "》工作表「" + sheetName + "」可选列未映射：" + unmappedOpt.join("、") + "，请确认是否留空纳入。";
        unprocessedCount++;
        report.push(item);
        return;
      }

      var dataStart = headerRow > 0 ? headerRow : 0;
      var r;
      for (r = dataStart; r < rawRows.length; r++) {
        var row = rawRows[r] || [];
        if (isEmptyRow(row)) {
          item.skippedEmpty++;
          continue;
        }
        if (headerRow > 0 && isRepeatedHeader(row, headerTitles, mappedIndices)) {
          item.skippedHeaders++;
          continue;
        }
        var hasMissingRequired = false;
        var values = columns.map(function (col) {
          var colIdx = mapping && typeof mapping[col.id] === "number" ? mapping[col.id] : -1;
          var val = colIdx >= 0 && colIdx < row.length && row[colIdx] != null ? String(row[colIdx]) : "";
          if (col.required && !trimText(val)) hasMissingRequired = true;
          return val;
        });
        if (hasMissingRequired) item.pendingRows++;
        mergedRows.push({
          fileName: fileName,
          sheetName: sheetName,
          sourceRow: startRow + r,
          values: values,
          hasMissingRequired: hasMissingRequired
        });
        item.includedRows++;
      }

      if (item.pendingRows > 0) {
        item.reason = "已纳入 " + item.includedRows + " 行（含 " + item.pendingRows + " 行必需列为空，请核实）。";
      }
      report.push(item);
    });

    var incompleteWarning = unprocessedCount > 0 ?
      "存在 " + unprocessedCount + " 份未处理的表，当前总表可能不完整，请先核对汇总报告。" : "";

    function toTableData(includeTrace) {
      var trace = includeTrace !== false;
      var outHeaders = trace ? headers.slice() : columns.map(function (c) { return c.name; });
      var outRows = mergedRows.map(function (row) {
        return trace ? [row.fileName, row.sheetName, String(row.sourceRow)].concat(row.values) : row.values.slice();
      });
      return { headers: outHeaders, rows: outRows };
    }

    function toTsv(includeTrace, raw) {
      var data = toTableData(includeTrace);
      var fmt = raw ? function (v) { return v == null ? "" : String(v); } : escapeCell;
      var lines = [data.headers.map(fmt).join("\t")];
      data.rows.forEach(function (row) {
        lines.push(row.map(fmt).join("\t"));
      });
      return lines.join("\n");
    }

    return {
      headers: headers,
      columns: columns,
      rows: mergedRows,
      report: report,
      unprocessedCount: unprocessedCount,
      incompleteWarning: incompleteWarning,
      toTableData: toTableData,
      toTsv: toTsv
    };
  }

  root.TableMerge = {
    defaultSchema: defaultSchema,
    isEmptyRow: isEmptyRow,
    detectHeaderAndMapping: detectHeaderAndMapping,
    merge: merge
  };
})(typeof window !== "undefined" ? window : this);
