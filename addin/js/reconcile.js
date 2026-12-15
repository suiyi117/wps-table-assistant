(function (root) {
  "use strict";

  function compact(value) {
    return String(value == null ? "" : value).replace(/[\s\u200b\ufeff]+/g, "");
  }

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

  function buildAliasMap(rows) {
    var map = Object.create(null);
    (rows || []).forEach(function (row, idx) {
      if (!row || !row.length) return;
      var standard = compact(row[0]);
      var hasAny = false;
      row.forEach(function (v) { if (compact(v)) hasAny = true; });
      if (!hasAny) return;
      if (!standard) throw new Error("单位别名表第 " + (idx + 1) + " 行缺少标准单位名称。");
      row.forEach(function (v) {
        var key = compact(v);
        if (!key) return;
        if (map[key] && map[key] !== standard) {
          throw new Error("别名对应多个单位，请核实：" + key);
        }
        map[key] = standard;
      });
    });
    return map;
  }

  function validateCols(cols, label, allowEmpty) {
    if (!allowEmpty && (!cols || !cols.length)) {
      throw new Error("请至少选择一个" + label + "。");
    }
    var seen = Object.create(null);
    (cols || []).forEach(function (c) {
      if (typeof c !== "number" || c < 0) throw new Error("请先选齐" + label + "。");
      if (seen[c]) throw new Error(label + "不能重复选择同一列。");
      seen[c] = true;
    });
  }

  function traceInfo(row, traceCols, fallbackRow) {
    if (!traceCols) return "第 " + fallbackRow + " 行";
    var parts = [];
    if (typeof traceCols.file === "number" && row[traceCols.file]) parts.push(trimText(row[traceCols.file]));
    if (typeof traceCols.sheet === "number" && row[traceCols.sheet]) parts.push(trimText(row[traceCols.sheet]));
    var rowNum = typeof traceCols.row === "number" && trimText(row[traceCols.row]) ? trimText(row[traceCols.row]) : String(fallbackRow);
    parts.push("第 " + rowNum + " 行");
    return parts.join(" / ");
  }

  function reconcile(expectedRows, actualRows, config) {
    var cfg = config || {};
    var expKeys = cfg.expectedKeyCols || [];
    var actKeys = cfg.actualKeyCols || [];
    var expComps = cfg.expectedCompareCols || [];
    var actComps = cfg.actualCompareCols || [];
    var keyNames = cfg.keyNames || expKeys.map(function (_, i) { return "身份字段" + (i + 1); });
    var compareNames = cfg.compareNames || expComps.map(function (_, i) { return "比较字段" + (i + 1); });

    validateCols(expKeys, "应报名单身份列", false);
    validateCols(actKeys, "实报名单身份列", false);
    if (expKeys.length !== actKeys.length) {
      throw new Error("两侧身份字段数量不一致。");
    }
    validateCols(expComps, "应报名单比较列", true);
    validateCols(actComps, "实报名单比较列", true);
    if (expComps.length !== actComps.length) {
      throw new Error("两侧比较字段数量不一致。");
    }
    expComps.forEach(function (c) {
      if (expKeys.indexOf(c) >= 0) throw new Error("应报名单的身份列与比较列不能选择同一列。");
    });
    actComps.forEach(function (c) {
      if (actKeys.indexOf(c) >= 0) throw new Error("实报名单的身份列与比较列不能选择同一列。");
    });

    var aliasMap = buildAliasMap(cfg.aliases || []);
    var aliasKeyIndex = typeof cfg.aliasKeyIndex === "number" ? cfg.aliasKeyIndex : -1;
    var expStart = Number(cfg.expectedStartRow) || 1;
    var actStart = Number(cfg.actualStartRow) || 1;

    var records = [];
    var expMap = Object.create(null);
    var actMap = Object.create(null);
    var keyOrder = [];
    var seenKey = Object.create(null);

    function extractSide(rows, keyCols, compCols, startRow, sideLabel, traceCols, targetMap) {
      (rows || []).forEach(function (row, idx) {
        if (isEmptyRow(row)) return;
        var displayRow = startRow + idx;
        var rawKeys = keyCols.map(function (c) { return c < row.length && row[c] != null ? String(row[c]) : ""; });
        var rawComps = compCols.map(function (c) { return c < row.length && row[c] != null ? String(row[c]) : ""; });
        var missingFields = [];
        var normKeys = rawKeys.map(function (val, kIdx) {
          var norm = compact(val);
          if (!norm) missingFields.push(keyNames[kIdx]);
          if (norm && kIdx === aliasKeyIndex && aliasMap[norm]) return aliasMap[norm];
          return norm;
        });

        var entry = {
          rowIndex: idx,
          displayRow: displayRow,
          trace: traceInfo(row, traceCols, displayRow),
          keys: rawKeys,
          compares: rawComps
        };

        if (missingFields.length) {
          records.push({
            status: "身份字段缺失",
            group: "身份字段缺失",
            side: sideLabel,
            keys: rawKeys,
            missingFields: missingFields,
            expectedEntries: sideLabel === "应报名单" ? [entry] : [],
            actualEntries: sideLabel === "实报名单" ? [entry] : [],
            changes: [],
            position: sideLabel + " " + entry.trace,
            detail: "缺少：" + missingFields.join("、")
          });
          return;
        }

        var id = JSON.stringify(normKeys);
        if (!seenKey[id]) {
          seenKey[id] = true;
          keyOrder.push(id);
        }
        (targetMap[id] || (targetMap[id] = [])).push(entry);
      });
    }

    extractSide(expectedRows, expKeys, expComps, expStart, "应报名单", cfg.expectedTraceCols, expMap);
    extractSide(actualRows, actKeys, actComps, actStart, "实报名单", cfg.actualTraceCols, actMap);

    keyOrder.forEach(function (id) {
      var expList = expMap[id] || [];
      var actList = actMap[id] || [];
      var sampleKeys = expList.length ? expList[0].keys : actList[0].keys;

      if (expList.length > 1 || actList.length > 1) {
        var dupStatus = expList.length > 1 && actList.length > 1 ? "两侧均重复" :
          expList.length > 1 ? "应报名单重复" : "疑似重复报名";
        var posParts = [];
        if (expList.length) {
          posParts.push("应报：" + expList.map(function (e) { return e.trace; }).join("；"));
        }
        if (actList.length) {
          posParts.push("实报：" + actList.map(function (e) { return e.trace; }).join("；"));
        }
        records.push({
          status: dupStatus,
          group: "重复复核",
          side: "双侧",
          keys: sampleKeys,
          missingFields: [],
          expectedEntries: expList,
          actualEntries: actList,
          changes: [],
          position: posParts.join(" ｜ "),
          detail: "应报 " + expList.length + " 条，实报 " + actList.length + " 条，请人工复核"
        });
        return;
      }

      if (expList.length === 1 && actList.length === 0) {
        records.push({
          status: "未报名",
          group: "未报名",
          side: "应报名单",
          keys: expList[0].keys,
          missingFields: [],
          expectedEntries: expList,
          actualEntries: [],
          changes: [],
          position: "应报：" + expList[0].trace,
          detail: "仅应报名单存在，供催报"
        });
        return;
      }

      if (expList.length === 0 && actList.length === 1) {
        records.push({
          status: "新增待确认",
          group: "新增待确认",
          side: "实报名单",
          keys: actList[0].keys,
          missingFields: [],
          expectedEntries: [],
          actualEntries: actList,
          changes: [],
          position: "实报：" + actList[0].trace,
          detail: "仅实报名单存在，请核实报名范围"
        });
        return;
      }

      var expOne = expList[0], actOne = actList[0];
      var changes = [];
      compareNames.forEach(function (field, i) {
        var oldVal = expOne.compares[i] == null ? "" : String(expOne.compares[i]);
        var newVal = actOne.compares[i] == null ? "" : String(actOne.compares[i]);
        if (trimText(oldVal) !== trimText(newVal)) {
          changes.push({ field: field, oldValue: oldVal, newValue: newVal });
        }
      });

      var changeText = changes.length ? changes.map(function (ch) {
        return ch.field + "：" + (ch.oldValue || "（空）") + " → " + (ch.newValue || "（空）");
      }).join("；") : (compareNames.length ? "无变化" : "已核对一致");

      records.push({
        status: changes.length ? "已报名（有变化）" : "已报名",
        group: changes.length ? "信息变化" : "已报名",
        side: "双侧",
        keys: expOne.keys,
        missingFields: [],
        expectedEntries: expList,
        actualEntries: actList,
        changes: changes,
        position: "应报：" + expOne.trace + " ｜ 实报：" + actOne.trace,
        detail: changeText
      });
    });

    var counts = {
      all: records.length,
      followup: 0,
      unregistered: 0,
      added: 0,
      changed: 0,
      duplicate: 0,
      missing: 0,
      matched: 0
    };
    records.forEach(function (rec) {
      if (rec.group === "未报名") counts.unregistered++;
      else if (rec.group === "新增待确认") counts.added++;
      else if (rec.group === "信息变化") counts.changed++;
      else if (rec.group === "重复复核") counts.duplicate++;
      else if (rec.group === "身份字段缺失") counts.missing++;
      else counts.matched++;
    });
    counts.followup = counts.all - counts.matched;

    var warnings = [];
    if (counts.missing > 0 || counts.duplicate > 0 || (cfg.unprocessedTables && cfg.unprocessedTables > 0)) {
      warnings.push("存在身份缺项、重复记录或未处理上报文件，未报名与新增待确认结论可能不完整，请先复核异常项。");
    }
    if (keyNames.some(function (n) { return /(单位|部门|机构)/.test(n); })) {
      warnings.push("提示：当前将单位纳入身份判断，人员调动会表现为一条未报名和一条新增。如需识别单位变化，请改用人员编号等稳定字段作为身份，将单位放入比较字段。");
    }

    function formatCopy(filtered) {
      var list = filtered || records;
      var header = ["序号"].concat(keyNames, ["状态", "原位置与来源", "详情与变化"]);
      compareNames.forEach(function (name) {
        header.push(name + "（应报）");
        header.push(name + "（实报）");
      });
      var lines = [header.map(escapeCell).join("\t")];
      list.forEach(function (rec, idx) {
        var row = [String(idx + 1)].concat(rec.keys, [rec.status, rec.position, rec.detail]);
        var expOne = rec.expectedEntries.length === 1 ? rec.expectedEntries[0] : null;
        var actOne = rec.actualEntries.length === 1 ? rec.actualEntries[0] : null;
        compareNames.forEach(function (_, ci) {
          var eVal = expOne ? expOne.compares[ci] :
            rec.expectedEntries.length > 1 ? rec.expectedEntries.map(function (e) { return e.compares[ci]; }).join(" / ") : "";
          var aVal = actOne ? actOne.compares[ci] :
            rec.actualEntries.length > 1 ? rec.actualEntries.map(function (e) { return e.compares[ci]; }).join(" / ") : "";
          row.push(eVal, aVal);
        });
        lines.push(row.map(escapeCell).join("\t"));
      });
      return lines.join("\n");
    }

    return {
      records: records,
      counts: counts,
      warnings: warnings,
      keyNames: keyNames,
      compareNames: compareNames,
      formatCopy: formatCopy
    };
  }

  root.TableReconcile = {
    reconcile: reconcile
  };
})(typeof window !== "undefined" ? window : this);
