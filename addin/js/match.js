(function (root) {
  "use strict";
  function clean(value) {
    return String(value == null ? "" : value).replace(/[\s\u200b]+/g, "");
  }

  // 每行是一个独立单位，首列为全称。冲突时不能让最后录入的简称覆盖前面的定义。
  function dictionary(rows) {
    var map = Object.create(null);
    rows.forEach(function (row) {
      var standard = clean(row[0]);
      row.forEach(function (value) {
        var key = clean(value);
        if (!key) return;
        if (!standard) throw new Error("别名表缺少标准单位名称");
        if (map[key] && map[key] !== standard) throw new Error("别名对应多个单位，请核实：" + key);
        map[key] = standard;
      });
    });
    return map;
  }

  function previewFields(target, source, aliases, count) {
    if (!(count >= 1 && count % 1 === 0)) throw new Error("请至少选择一个匹配条件。");
    var map = dictionary(aliases || []);
    var index = Object.create(null);
    function key(row) {
      var parts = [];
      for (var i = 0; i < count; i++) {
        var value = clean(row[i]);
        if (!value) return null;
        parts.push(i === 1 && map[value] || value);
      }
      return JSON.stringify(parts);
    }
    source.forEach(function (row, i) {
      var id = key(row);
      if (id) (index[id] || (index[id] = [])).push(i);
    });
    return target.map(function (row) {
      var id = key(row), hits = index[id] || [];
      var match = hits.length === 1 ? source[hits[0]] : null;
      var status;
      if (!id) status = "缺少匹配字段";
      else if (!hits.length) status = "未找到";
      else if (!match) status = "多条待核实";
      else status = count > 1 && clean(row[1]) !== clean(match[1]) ? "别名匹配" : "唯一匹配";
      return { status: status, hits: hits, values: match ? match.slice(count) : null };
    });
  }
  function previewMulti(target, source, aliases) {
    return previewFields(target, source, aliases, 2).map(function (item) {
      if (item.status === "缺少匹配字段") item.status = "缺少姓名或单位";
      return item;
    });
  }
  function preview(target, source, aliases) {
    return previewMulti(target, source, aliases).map(function (item) {
      return { status: item.status, hits: item.hits, value: item.values ? item.values[0] : null };
    });
  }
  root.TableMatch = { preview: preview, previewMulti: previewMulti, previewFields: previewFields };
})(typeof window !== "undefined" ? window : this);
