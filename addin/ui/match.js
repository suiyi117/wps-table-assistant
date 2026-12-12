(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var target = get("target"), source = get("source"), aliases = get("aliases");
  var output = get("body"), message = get("message");
  function reset() {
    get("results").hidden = true;
    output.textContent = message.textContent = message.className = "";
  }
  function report(error) {
    message.className = "error";
    message.textContent = error.message;
  }
  function bindList(id, label, names) {
    var field = get(id), header = get(id + "Header"), previous;
    var selects = names.map(function (_, i) {
      var select = get(id + i);
      select.onchange = reset;
      return select;
    });
    function refresh(force) {
      reset();
      var first = field.value.split(/[\r\n]/, 1)[0].split("\t");
      var width = field.value ? first.length : names.length;
      var titles = header.checked ? first.map(function (s) { return s.trim(); }) : [];
      var schema = JSON.stringify([width, titles]);
      if (!force && previous === schema) return;
      previous = schema;
      selects.forEach(function (select, i) {
        select.options.length = 0;
        select.add(new Option("请选择", "-1"));
        for (var j = 0; j < width; j++) {
          select.add(new Option("第 " + (j + 1) + " 列" + (titles[j] ? " · " + titles[j] : ""), String(j)));
        }
        var col = titles.indexOf(names[i]);
        if (!header.checked) col = i < width ? i : -1;
        else if (titles.lastIndexOf(names[i]) !== col) col = -1;
        select.value = String(col);
      });
    }
    field.oninput = header.onchange = function () { refresh(false); };
    refresh(true);
    return {
      refresh: function () { refresh(true); },
      read: function () {
        var columns = selects.map(function (select) { return Number(select.value); });
        return root.TableInput.project(field.value, columns, header.checked, label);
      }
    };
  }
  var leftList = bindList("target", "待查名单", ["姓名", "单位"]);
  var rightList = bindList("source", "来源名单", ["姓名", "单位", "返回值"]);
  function pick(field, width, list) {
    reset();
    try { field.value = root.TableInput.selection(root.wps, width); list.refresh(); }
    catch (e) { report(e); }
  }
  function preview() {
    reset();
    try {
      var left = leftList.read();
      var right = rightList.read();
      if (!left.length || !right.length) throw new Error("两份名单都需要至少一行数据。");
      var results = root.TableMatch.preview(left, right, root.TableInput.parse(aliases.value));
      var count = 0;
      results.forEach(function (item, i) {
        var tr = output.insertRow(-1);
        if (item.hits.length === 1) count++;
        else tr.className = "warn";
        var rows = item.hits.slice(0, 10).map(function (n) { return n + 1; }).join("、");
        if (item.hits.length > 10) rows += "…共 " + item.hits.length + " 条";
        [left[i][0], left[i][1], item.status, rows, item.value].forEach(function (v) {
          tr.insertCell(-1).textContent = v == null ? "" : v;
        });
      });
      message.textContent = "共 " + left.length + " 条，唯一命中 " + count + " 条，待核实 " + (left.length - count) + " 条。来源序号从首条数据算起，不含表头。";
      get("results").hidden = false;
    } catch (e) { report(e); }
  }
  aliases.oninput = reset;
  get("preview").onclick = preview;
  get("pickTarget").onclick = function () { pick(target, 2, leftList); };
  get("pickSource").onclick = function () { pick(source, 3, rightList); };
  function setHeaders(checked) {
    get("targetHeader").checked = get("sourceHeader").checked = checked;
    leftList.refresh();
    rightList.refresh();
  }
  get("clear").onclick = function () {
    target.value = source.value = aliases.value = "";
    setHeaders(false);
  };
  get("demo").onclick = function () {
    if ((target.value || source.value || aliases.value) && !root.confirm("用虚构示例替换窗口中的数据？")) return;
    target.value = "姓名\t单位\n张伟\t市人社局\n李明\t青川市财政局\n王芳\t市人社局\n赵云\t市教育局";
    source.value = "姓名\t单位\t职务\n张伟\t青川市财政局\t科员\n张伟\t青川市人力资源和社会保障局\t主任\n李明\t青川市财政局\t科长\n王芳\t市人社局\t科员\n王芳\t市人社局\t副科长";
    aliases.value = "青川市人力资源和社会保障局\t市人社局";
    setHeaders(true);
    get("source2").value = "2";
    preview();
  };
})(window);
