(function (root) {
  "use strict";

  function normalize(text) {
    return text.replace(/[\s\u200b\u200c\u200d\u00ad\u2060]+/g, "").replace(/[！-～]/g, function (ch) {
      return String.fromCharCode(ch.charCodeAt(0) - 65248);
    }).toUpperCase();
  }

  // 按原文分组，保留两列各自的全部行号，便于拆开复核同名记录。
  function group(values) {
    var seen = Object.create(null), groups = [];
    values.forEach(function (value, row) {
      var name = value == null ? "" : String(value);
      if (!seen[name]) {
        seen[name] = { name: name, rows: [] };
        groups.push(seen[name]);
      }
      seen[name].rows.push(row);
    });
    return groups;
  }

  function informative(key) {
    var stem = key.replace(/(股份有限公司|有限责任公司|有限公司|公司|社区|办公室|街道办事处|办事处|中心)+$/, "");
    return stem.length >= 2 && !/^(投资|[省市县区][办局委厅]|建筑工程|建筑|工程|股份|有限责任|有限|街道)$/.test(stem);
  }

  // 仅调整同一组候选的顺序，不把行业惯用简称当作已确认的别名。
  function preference(key, full) {
    if (key === full) return 0;
    if (/办$/.test(key)) {
      if (/委办$/.test(key) && /[省市县区]委(员会)?办公室$/.test(full)) return 1;
      if (/府办$/.test(key) && /政府办公室$/.test(full)) return 1;
      return /办公室$/.test(full) ? 2 : 3;
    }
    if (/投(公司)?$/.test(key) || /投资公司$/.test(key)) {
      if (/投资?(集团)?(股份有限|有限责任|有限)?公司$/.test(full)) return 1;
      return 2;
    }
    return 1;
  }

  // 优先连续片段，其余按顺序逐字找。位置基于规范化文本。
  function match(key, item) {
    var full = item.key, start = full.indexOf(key), pos = -1, positions = [];
    var i, rank, reason;
    if (key === full) {
      rank = 0;
      reason = "规范化一致";
    } else if (start >= 0) {
      rank = 1;
      reason = "连续包含";
    } else {
      rank = 2;
      reason = "按字序简写";
    }
    for (i = 0; i < key.length; i++) {
      pos = start >= 0 ? start + i : full.indexOf(key.charAt(i), pos + 1);
      if (pos < 0) return null;
      positions.push(pos);
    }
    return {
      name: item.name, rows: item.rows, reason: reason, positions: positions,
      priority: preference(key, full), rank: rank, gaps: pos - positions[0] + 1 - key.length, length: full.length
    };
  }

  function compare(a, b) {
    return a.priority - b.priority || a.rank - b.rank || a.gaps - b.gaps || a.length - b.length || a.rows[0] - b.rows[0];
  }

  // 字序匹配要求每个字都出现，遍历最少见的字对应的桶即可。
  function shortlist(index, key) {
    var subset = index[key.charAt(0)], bucket, i;
    for (i = 1; subset && i < key.length; i++) {
      bucket = index[key.charAt(i)];
      if (!bucket || bucket.length < subset.length) subset = bucket;
    }
    return subset || [];
  }

  // 只识别已知词尾，避免把地名中的字隔开，误用机构名中的字补齐。
  function placePrefix(key) {
    var parts = /^(.{2,}?)(市政府办|市府办|市委办|建筑投资公司|城建投|建投|城投|交投|教委|交警队|交警支队)$/.exec(key);
    return parts ? parts[1] : "";
  }

  var alternatives = [
    [/教委$/, "教育局"], [/教委$/, "教育体育局"],
    [/交警队$/, "交通管理大队"], [/交警队$/, "交通警察大队"]
  ];
  // 限于常见词组，一次仅尝试一处，避免任意修改地区名。
  var corrections = [
    [/财正局$/, "财政局"], [/民正局$/, "民政局"], [/正务服务/, "政务服务"],
    [/建没投资/, "建设投资"], [/监度管理/, "监督管理"], [/审披局$/, "审批局"],
    [/政付办$/, "政府办"], [/钟路社区$/, "中路社区"]
  ];

  var sounds = Object.create(null);
  Object.keys(root.TablePinyin || {}).forEach(function (sound) {
    root.TablePinyin[sound].split("").forEach(function (ch) { sounds[ch] = sound; });
  });

  // 地区前两字及显式行政区前缀保持原样。仅允许一处同音替换。
  function phonetic(index, key) {
    var area = /^.{2,5}?[市县区]/.exec(key);
    var keep = area ? area[0].length : 2;
    var prefix = key.slice(0, keep), results = [];
    if (key.length < 5 || key.length - keep < 2) return results;
    shortlist(index, prefix).forEach(function (item) {
      var start = item.key.indexOf(prefix), i, j, from, to, query, hit, best;
      if (start < 0 || item.key.length - start < key.length) return;
      for (i = keep; i < key.length; i++) {
        from = key.charAt(i);
        if (!sounds[from]) continue;
        for (j = start + i; j <= Math.min(start + i + 2, item.key.length - key.length + i); j++) {
          to = item.key.charAt(j);
          if (from === to || sounds[from] !== sounds[to]) continue;
          query = key.slice(0, i) + to + key.slice(i + 1);
          hit = match(query, item);
          if (!hit || hit.gaps > 2 || (best && compare(best, hit) <= 0)) continue;
          hit.reason = "疑似同音字：" + from + " → " + to + "（" + sounds[from] + "）";
          best = hit;
        }
      }
      if (best) {
        best.warning = "同音可能是不同名称，请核对原行后再确认";
        results.push(best);
      }
    });
    return results;
  }

  function suggest(index, key) {
    var candidates = [], seen = Object.create(null), prefix = placePrefix(key);
    var allowPartial = informative(key);
    function collect(query, hint) {
      shortlist(index, query).forEach(function (item) {
        if (seen[item.name] || (!allowPartial && item.key !== key)) return;
        if (prefix && item.key.indexOf(prefix) < 0) return;
        var hit = match(query, item);
        if (!hit) return;
        if (hint) {
          hit.reason = hint + "：" + query;
          hit.priority = 4;
        }
        seen[item.name] = true;
        candidates.push(hit);
      });
    }
    function expand(rules, label) {
      rules.forEach(function (rule) {
        var query = key.replace(rule[0], rule[1]);
        if (query !== key) collect(query, label);
      });
    }
    collect(key);
    if (allowPartial) expand(alternatives, "相关机构待核实");
    if (allowPartial && !candidates.length) expand(corrections, "疑似错字");
    if (allowPartial && !candidates.length) candidates = phonetic(index, key);
    return candidates.sort(compare);
  }

  function preview(standards, inputs) {
    var byChar = Object.create(null), exact = Object.create(null);
    group(standards).forEach(function (item) {
      var i, ch, bucket;
      item.key = normalize(item.name);
      if (!item.key) return;
      exact[item.name] = item;
      // 每个全称在同一桶内只出现一次。
      for (i = 0; i < item.key.length; i++) {
        ch = item.key.charAt(i);
        bucket = byChar[ch] || (byChar[ch] = []);
        if (bucket[bucket.length - 1] !== item) bucket.push(item);
      }
    });
    return group(inputs).map(function (entry) {
      var key = normalize(entry.name), same = exact[entry.name];
      var candidates = [];
      if (same) {
        candidates.push(match(key, same));
        candidates[0].reason = "原文一致";
      } else if (key) {
        candidates = suggest(byChar, key);
      }
      entry.candidates = candidates;
      if (!key) entry.status = "缺少名称";
      else if (same) entry.status = "原文一致";
      else if (!candidates.length) entry.status = "未找到";
      else entry.status = candidates.length === 1 ? "待确认" : "多条待核实";
      return entry;
    });
  }

  // 每个会话只对应一次预览。用分组对象校验来源，避免旧操作落到新名单上。
  function createReview(standards, inputs) {
    var groups = preview(standards, inputs), choices = [], history = [];
    var originals = inputs.map(function (value) { return value == null ? "" : String(value); });
    var standardNames = standards.map(function (value) { return value == null ? "" : String(value); });

    function confirm(entry, candidate, selected) {
      if (groups.indexOf(entry) < 0 || entry.candidates.indexOf(candidate) < 0 ||
          entry.status === "原文一致") throw new Error("请从本次预览的待核实候选中选择全称");
      apply(entry, candidate.name, selected);
    }

    function chooseStandard(entry, row, selected) {
      if (groups.indexOf(entry) < 0 || !normalize(entry.name) || entry.status === "原文一致" ||
          typeof row !== "number" || !normalize(standardNames[row] || "")) {
        throw new Error("请检查待整理名称及所选标准表行号");
      }
      apply(entry, standardNames[row], selected);
    }

    function custom(entry, name, selected) {
      if (groups.indexOf(entry) < 0 || !normalize(entry.name) || entry.status === "原文一致" ||
          typeof name !== "string" || !normalize(name) || /[\t\r\n]/.test(name)) {
        throw new Error("请输入一行非空名称，不含制表符。");
      }
      apply(entry, name, selected);
    }

    function apply(entry, name, selected) {
      // 默认只复用到尚未确认的同组行，改选已确认行须显式指定行号。
      var rows = selected === undefined ? entry.rows.filter(function (row) {
        return choices[row] === undefined;
      }) : selected;
      if (!Array.isArray(rows) || !rows.length) throw new Error("请选择需要确认的行");
      var allowed = Object.create(null);
      entry.rows.forEach(function (row) { allowed[row] = true; });
      var changes = rows.map(function (row) {
        if (typeof row !== "number" || !allowed[row]) throw new Error("请检查所选行是否重复或属于其他简称");
        allowed[row] = false;
        return { row: row, previous: choices[row] };
      });
      changes.forEach(function (change) { choices[change.row] = name; });
      history.push(changes);
    }

    function confirmUnique() {
      var changes = [];
      groups.forEach(function (entry) {
        if (entry.status !== "待确认" || entry.candidates.length !== 1 || entry.candidates[0].warning) return;
        var target = entry.candidates[0].name;
        entry.rows.forEach(function (row) {
          if (choices[row] !== undefined) return;
          changes.push({ row: row, previous: choices[row] });
          choices[row] = target;
        });
      });
      if (changes.length) history.push(changes);
      return changes.length;
    }

    function undo() {
      if (!history.length) return false;
      history.pop().forEach(function (change) { choices[change.row] = change.previous; });
      return true;
    }

    function results() {
      return originals.map(function (name, row) {
        return { original: name, value: choices[row] || name, confirmed: choices[row] !== undefined };
      });
    }

    function clear() {
      groups.length = 0;
      originals = [];
      standardNames = [];
      choices = [];
      history = [];
    }
    return {
      groups: groups, confirm: confirm, chooseStandard: chooseStandard, custom: custom,
      confirmUnique: confirmUnique, results: results, undo: undo, clear: clear
    };
  }

  root.TableNames = { preview: preview, createReview: createReview };
})(typeof window !== "undefined" ? window : this);
