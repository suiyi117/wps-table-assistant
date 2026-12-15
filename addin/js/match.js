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

  function preview(target, source, aliases) {
    var map = dictionary(aliases);
    var index = Object.create(null);
    function key(row) {
      var person = clean(row[0]), unit = clean(row[1]);
      if (!person || !unit) return null;
      return JSON.stringify([person, map[unit] || unit]);
    }
    source.forEach(function (row, i) {
      var id = key(row);
      if (id) (index[id] || (index[id] = [])).push(i);
    });
    return target.map(function (row) {
      var id = key(row), hits = index[id] || [];
      var match = hits.length === 1 ? source[hits[0]] : null;
      var status;
      if (!id) status = "缺少姓名或单位";
      else if (!hits.length) status = "未找到";
      else if (!match) status = "多条待核实";
      else status = clean(row[1]) === clean(match[1]) ? "唯一匹配" : "别名匹配";
      return { status: status, hits: hits, value: match ? match[2] : null };
    });
  }
  function previewMulti(target, source, aliases) {
    var map = dictionary(aliases);
    var index = Object.create(null);
    function key(row) {
      var person = clean(row[0]), unit = clean(row[1]);
      if (!person || !unit) return null;
      return JSON.stringify([person, map[unit] || unit]);
    }
    source.forEach(function (row, i) {
      var id = key(row);
      if (id) (index[id] || (index[id] = [])).push(i);
    });
    return target.map(function (row) {
      var id = key(row), hits = index[id] || [];
      var match = hits.length === 1 ? source[hits[0]] : null;
      var status;
      if (!id) status = "缺少姓名或单位";
      else if (!hits.length) status = "未找到";
      else if (!match) status = "多条待核实";
      else status = clean(row[1]) === clean(match[1]) ? "唯一匹配" : "别名匹配";
      return { status: status, hits: hits, values: match ? match.slice(2) : null };
    });
  }
  root.TableMatch = { preview: preview, previewMulti: previewMulti };
})(typeof window !== "undefined" ? window : this);
