(function (root) {
  "use strict";

  function pad2(n) {
    return n < 10 ? "0" + n : String(n);
  }

  function compactKey(value) {
    return String(value == null ? "" : value).replace(/[\s\u200b\ufeff]+/g, "");
  }

  function escapeCell(value) {
    if (root.TableInput && typeof root.TableInput.asText === "function") {
      return root.TableInput.asText(value);
    }
    var text = value == null ? "" : String(value);
    return /^[\s\u200b]*[=+@"-]/.test(text) ? "'" + text : text;
  }

  function parseAliases(rows) {
    var map = Object.create(null);
    (rows || []).forEach(function (row, rowIndex) {
      if (!row || !row.length) return;
      var standard = String(row[0] == null ? "" : row[0]).trim();
      var standardKey = compactKey(standard);
      var hasAny = false;
      row.forEach(function (value) {
        if (compactKey(value)) hasAny = true;
      });
      if (!hasAny) return;
      if (!standardKey) {
        throw new Error("单位对照表第 " + (rowIndex + 1) + " 行缺少标准单位全称。");
      }
      row.forEach(function (value) {
        var key = compactKey(value);
        if (!key) return;
        if (map[key] && map[key] !== standard) {
          throw new Error("单位对照表存在冲突：「" + String(value).trim() + "」同时指向「" + map[key] + "」与「" + standard + "」，请修正。");
        }
        map[key] = standard;
      });
    });
    return map;
  }

  function cleanName(value) {
    var raw = value == null ? "" : String(value);
    if (!raw.trim()) return null;
    var cleaned = raw.replace(/[\s\u3000\u200b\ufeff]+/g, "");
    if (cleaned === raw) return null;
    return {
      status: "可应用",
      suggested: cleaned,
      reason: "去除全角/半角及不可见空格"
    };
  }

  function isValidYmd(y, m, d) {
    if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return false;
    var dt = new Date(Date.UTC(y, m - 1, d));
    return dt.getUTCFullYear() === y && (dt.getUTCMonth() + 1) === m && dt.getUTCDate() === d;
  }

  function cleanDate(value) {
    var raw = value == null ? "" : String(value);
    var trimmed = raw.trim();
    if (!trimmed) return null;

    var iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trimmed);
    if (iso) {
      if (!isValidYmd(Number(iso[1]), Number(iso[2]), Number(iso[3]))) {
        return { status: "歧义保留", suggested: raw, reason: "日期数值无效，保留原文" };
      }
      if (trimmed !== raw) {
        return { status: "可应用", suggested: trimmed, reason: "去除首尾空白" };
      }
      return null;
    }

    // 四位年份：YYYY.M.D / YYYY/M/D / YYYY-M-D / YYYY年M月D日
    var ymd = /^(\d{4})[.\-\/年](\d{1,2})[.\-\/月](\d{1,2})日?$/.exec(trimmed);
    if (ymd) {
      var y = Number(ymd[1]), m = Number(ymd[2]), d = Number(ymd[3]);
      if (!isValidYmd(y, m, d)) {
        return { status: "歧义保留", suggested: raw, reason: "日期数值无效，保留原文" };
      }
      return {
        status: "可应用",
        suggested: y + "-" + pad2(m) + "-" + pad2(d),
        reason: "统一为 YYYY-MM-DD"
      };
    }

    // 8 位纯数字 YYYYMMDD
    var compact = /^(\d{4})(\d{2})(\d{2})$/.exec(trimmed);
    if (compact) {
      var cy = Number(compact[1]), cm = Number(compact[2]), cd = Number(compact[3]);
      if (!isValidYmd(cy, cm, cd)) {
        return { status: "歧义保留", suggested: raw, reason: "日期数值无效，保留原文" };
      }
      return {
        status: "可应用",
        suggested: cy + "-" + pad2(cm) + "-" + pad2(cd),
        reason: "8 位日期统一为 YYYY-MM-DD"
      };
    }

    // Excel 序列日期（1900 日期系统）
    if (/^\d{5}$/.test(trimmed)) {
      var serial = Number(trimmed);
      if (serial >= 20000 && serial <= 73050) {
        var ms = Date.UTC(1899, 11, 30) + serial * 86400000;
        var dt = new Date(ms);
        var formatted = dt.getUTCFullYear() + "-" + pad2(dt.getUTCMonth() + 1) + "-" + pad2(dt.getUTCDate());
        return {
          status: "可应用",
          suggested: formatted,
          reason: "Excel 日期序列值换算（请核对原表显示格式）"
        };
      }
    }

    // 两位数年份或月日顺序歧义（如 03/04/05、03/04/2026）
    if (/^\d{1,2}[.\-\/]\d{1,2}[.\-\/]\d{2,4}$/.test(trimmed)) {
      return {
        status: "歧义保留",
        suggested: raw,
        reason: "年份位数或月日顺序存在歧义，保留原文"
      };
    }

    return {
      status: "歧义保留",
      suggested: raw,
      reason: "无法无歧义识别日期格式，保留原文"
    };
  }

  function cleanPhone(value) {
    var raw = value == null ? "" : String(value);
    var trimmed = raw.trim();
    if (!trimmed) return null;
    var stripped = raw.replace(/[\s\u3000\u200b\ufeff]+/g, "");
    if (/^\+?\d+$/.test(stripped)) {
      var digits = stripped.charAt(0) === "+" ? stripped.slice(1) : stripped;
      // 10 位以 10/2x/3..9 开头且不含前导 0，疑似被表格吞掉区号前导零，不猜测补零
      var missingZeroHint = digits.length === 10 && digits.charAt(0) !== "0" && stripped.charAt(0) !== "+";
      if (stripped !== raw) {
        return {
          status: "可应用",
          suggested: stripped,
          reason: missingZeroHint ? "去空格按文本保留（疑似缺前导零，不自动补零）" : "去空格并按文本保留"
        };
      }
      if (missingZeroHint) {
        return {
          status: "歧义保留",
          suggested: raw,
          reason: "疑似缺失前导零，不自动猜测补零，请人工核对"
        };
      }
      return null;
    }
    return {
      status: "歧义保留",
      suggested: raw,
      reason: "含非纯数字字符或多种格式，保留原文"
    };
  }

  function buildNameMap(standards, values) {
    var map = Object.create(null);
    if (!standards || !standards.length || !root.TableNames || typeof root.TableNames.preview !== "function") {
      return map;
    }
    var uniqueInputs = [], seen = Object.create(null);
    values.forEach(function (v) {
      var s = String(v == null ? "" : v);
      if (s.trim() && !seen[s]) {
        seen[s] = true;
        uniqueInputs.push(s);
      }
    });
    if (!uniqueInputs.length) return map;
    var entries = root.TableNames.preview(standards, uniqueInputs);
    entries.forEach(function (entry) {
      map[entry.name] = entry;
    });
    return map;
  }

  function cleanUnit(value, aliasMap, nameMap) {
    var raw = value == null ? "" : String(value);
    var key = compactKey(raw);
    if (!key) return null;
    if (aliasMap && aliasMap[key]) {
      var target = aliasMap[key];
      if (target === raw) return null;
      return {
        status: "可应用",
        suggested: target,
        reason: "按单位对照表统一"
      };
    }
    if (nameMap && nameMap[raw]) {
      var entry = nameMap[raw];
      if (entry.status === "原文一致") return null;
      if (entry.candidates && entry.candidates.length === 1 && !entry.candidates[0].warning) {
        return {
          status: "可应用",
          suggested: entry.candidates[0].name,
          reason: "全称表推荐（" + entry.candidates[0].reason + "）"
        };
      }
      if (entry.candidates && entry.candidates.length > 0) {
        return {
          status: "歧义保留",
          suggested: raw,
          reason: entry.candidates.length > 1 ?
            "全称表有 " + entry.candidates.length + " 个候选，保留原文供人工确认" :
            "全称表仅同音候选（" + entry.candidates[0].name + "），保留原文供核对"
        };
      }
    }
    return null;
  }

  function guessRule(headerName) {
    var name = String(headerName || "").trim();
    if (!name) return "none";
    if (/^(姓名|人员|联系人|参会人)$/.test(name)) return "name_trim";
    if (/^(单位|部门|机构|所属单位|工作单位|单位名称)$/.test(name)) return "unit_alias";
    if (/(日期|时间|出生|填报日|报到日)/.test(name)) return "date_iso";
    if (/(电话|手机|联系方式|座机|固话)/.test(name)) return "phone_text";
    return "none";
  }

  function createSession(headers, rows, options) {
    var opts = options || {};
    var rules = opts.rules || {};
    var startRow = Number(opts.startRow) || 1;
    var aliasMap = parseAliases(opts.aliases || []);
    var standards = (opts.standards || []).filter(function (s) { return String(s || "").trim(); });
    var originalRows = (rows || []).map(function (row) {
      return (row || []).map(function (cell) { return cell == null ? "" : String(cell); });
    });
    var colHeaders = (headers || []).slice();

    // 若存在启用了 unit_alias 的列且提供了标准全称库，预先批量查询
    var unitValues = [];
    var colKeys = Object.keys(rules);
    colKeys.forEach(function (k) {
      var c = Number(k);
      if (rules[k] === "unit_alias") {
        originalRows.forEach(function (row) {
          if (c < row.length) unitValues.push(row[c]);
        });
      }
    });
    var nameMap = standards.length ? buildNameMap(standards, unitValues) : Object.create(null);

    var items = [];
    var itemByCoord = Object.create(null);
    var nextId = 1;

    originalRows.forEach(function (row, r) {
      colKeys.forEach(function (k) {
        var c = Number(k);
        var rule = rules[k];
        if (!rule || rule === "none" || c < 0 || c >= row.length) return;
        var val = row[c];
        var res = null;
        if (rule === "name_trim") res = cleanName(val);
        else if (rule === "unit_alias") res = cleanUnit(val, aliasMap, nameMap);
        else if (rule === "date_iso") res = cleanDate(val);
        else if (rule === "phone_text") res = cleanPhone(val);
        if (!res) return;
        var item = {
          id: "cl" + (nextId++),
          rowIndex: r,
          displayRow: startRow + r,
          colIndex: c,
          colName: colHeaders[c] || ("第 " + (c + 1) + " 列"),
          rule: rule,
          original: val,
          suggested: res.suggested,
          reason: res.reason,
          status: res.status,
          excluded: false
        };
        items.push(item);
        itemByCoord[r + ":" + c] = item;
      });
    });

    function findItem(id) {
      var i;
      for (i = 0; i < items.length; i++) {
        if (items[i].id === id) return items[i];
      }
      return null;
    }

    function setExcluded(id, flag) {
      var item = findItem(id);
      if (!item || item.status !== "可应用") return false;
      item.excluded = !!flag;
      return true;
    }

    function toggleExclude(id) {
      var item = findItem(id);
      if (!item || item.status !== "可应用") return false;
      item.excluded = !item.excluded;
      return true;
    }

    function setColumnExcluded(colIndex, flag) {
      items.forEach(function (item) {
        if (item.colIndex === colIndex && item.status === "可应用") {
          item.excluded = !!flag;
        }
      });
    }

    function summary() {
      var applied = 0, excluded = 0, ambiguous = 0;
      items.forEach(function (item) {
        if (item.status === "歧义保留") ambiguous++;
        else if (item.excluded) excluded++;
        else applied++;
      });
      return {
        totalRows: originalRows.length,
        totalItems: items.length,
        applied: applied,
        excluded: excluded,
        ambiguous: ambiguous
      };
    }

    function outputRows() {
      return originalRows.map(function (row, r) {
        return row.map(function (val, c) {
          var item = itemByCoord[r + ":" + c];
          if (item && item.status === "可应用" && !item.excluded) return item.suggested;
          return val;
        });
      });
    }

    function toTsv(includeHeader, raw) {
      var fmt = raw ? function (v) { return v == null ? "" : String(v); } : escapeCell;
      var lines = [];
      if (includeHeader !== false && colHeaders.length) {
        lines.push(colHeaders.map(fmt).join("\t"));
      }
      outputRows().forEach(function (row) {
        lines.push(row.map(fmt).join("\t"));
      });
      return lines.join("\n");
    }

    return {
      headers: colHeaders,
      originalRows: originalRows,
      getItems: function () { return items; },
      setExcluded: setExcluded,
      toggleExclude: toggleExclude,
      setColumnExcluded: setColumnExcluded,
      summary: summary,
      outputRows: outputRows,
      toTsv: toTsv
    };
  }

  root.TableClean = {
    parseAliases: parseAliases,
    cleanName: cleanName,
    cleanUnit: cleanUnit,
    cleanDate: cleanDate,
    cleanPhone: cleanPhone,
    guessRule: guessRule,
    createSession: createSession
  };
})(typeof window !== "undefined" ? window : this);
