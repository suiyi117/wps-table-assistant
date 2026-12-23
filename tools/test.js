ObjC.import("Foundation");
var window = this;
function read(path) {
  return $.NSString.stringWithContentsOfFileEncodingError(path, $.NSUTF8StringEncoding, null).js;
}
eval(read("addin/js/input.js"));
eval(read("addin/js/match.js"));
var count = 0;
function check(value, expected) {
  if (JSON.stringify(value) !== JSON.stringify(expected)) throw new Error(JSON.stringify(value) + " 预期 " + JSON.stringify(expected));
  count++;
}
var rows = [["张三","甲局",0],["张三","乙局","乙"],["王五","甲局","一"],["王五","甲","二"],["","甲","空"]];
var results = TableMatch.preview([["张 三","甲"],["张三","乙局"],["王五","甲局"],["","甲"],["李四","甲"],["张三",""]], rows, [["甲局","甲"]]);
check(results[0], { status:"别名匹配",hits:[0],value:0 });
check(results[1].value, "乙");
check(results[2], { status:"多条待核实",hits:[2,3],value:null });
check(results[3].hits, []);
check(results[4].status, "未找到");
check(results[5].status, "缺少姓名或单位");
var conflict = false;
try { TableMatch.preview([], [], [["甲局","简称"],["乙局","简称"]]); }
catch (e) { conflict = true; }
check(conflict, true);
check(TableInput.parse("张三\t甲\t\r\n",3), [["张三","甲",""]]);
var mock = {Application:{Selection:{Columns:{Count:3},Rows:{Count:5},Value2:rows}}};
check(TableInput.parse(TableInput.selection(mock,3),3)[0], ["张三","甲局","0"]);
function expectError(action, part) {
  var message = "";
  try { action(); } catch (e) { message = e.message; }
  check(message.indexOf(part) >= 0, true);
}
check(TableInput.selection(mock,2).split("\n")[0], "张三\t甲局\t0");
mock.Application.Selection.Address = "$A$2:$C$6";
mock.Application.Selection.Worksheet = { Name: "虚构名单" };
check(TableInput.listColumn(mock, 3).label, "虚构名单!A2:C6");
check(TableInput.listColumn(mock, 3).values.join("\n"), TableInput.selection(mock, 3));
(function () {
  var visits = [], address = "A2:C6";
  var range = mock.Application.Selection;
  range.Address = function () { return address; };
  range.Select = function () { visits.push("原区域"); };
  range.Worksheet.Activate = function () { visits.push("原工作表"); };
  var captured = TableInput.captureSelection(mock, 3, false);
  check(captured.data.label, "虚构名单!A2:C6");
  check(visits, []);
  captured.locate();
  check(visits, ["原工作表", "原区域"]);
  address = "A3:C7";
  expectError(captured.locate, "已变化");
  check(visits.length, 2);
})();
expectError(function () { TableInput.selection(mock,4); }, "至少 4 列");
check(TableInput.project("单位\t编号\t姓名\r\n甲\t01\t张三", [2,0], true, "待查名单"), [["张三","甲"]]);
check(TableInput.project("甲\t张三\t", [1,0,2], false, "来源名单"), [["张三","甲",""]]);
expectError(function () { TableInput.project("甲\t乙", [1,1], false, "名单"); }, "同一列");
expectError(function () { TableInput.project("甲\t乙", [0,-1], false, "名单"); }, "选齐");
expectError(function () { TableInput.project("甲\t乙\n一\t二\n三", [0,1], true, "来源名单"); }, "来源名单第 3 行");
(function () {
  var items = TableMatch.previewFields([["P1"], [""], ["P2"], ["P3"]], [["P1", 1], ["P1", 2], ["", 3], ["P2", 0]], [], 1);
  check(items[0], {status: "多条待核实", hits: [0, 1], values: null});
  check(items[1].status, "缺少匹配字段");
  check(items[2].values, [0]);
  check(items[3].status, "未找到");
  check(TableMatch.previewFields([["P1", "东", "甲"]], [["P1", "东", "乙", 2], ["P1", "东", "甲", 3]], [], 3)[0].hits, [1]);
  function column(start, sheet, values) {
    return TableInput.captureSelection({Application: {Selection: {
      Worksheet: {Name: sheet, Parent: {Name: "示例.xlsx"}}, Row: start, Columns: {Count: 1},
      Rows: {Count: values.length}, Value2: values.map(function (v) { return [v]; })
    }}}, 1, false);
  }
  var base = column(2, "表一", ["P1", "", "P2"]);
  check(TableInput.appendColumn(base, column(2, "表一", [0, "", 2])).data.values, ["P1\t0", "\t", "P2\t2"]);
  expectError(function () { TableInput.appendColumn(base, column(3, "表一", [1, 2, 3])); }, "起止行");
  expectError(function () { TableInput.appendColumn(base, column(2, "表二", [1, 2, 3])); }, "同一工作表");
  check(base.data.values, ["P1", "", "P2"]);
})();
var fields = {};
function Option(text, value) { this.text = text; this.value = value; }
var document = {getElementById:function (id) {return fields[id] || (fields[id] = {value:"",options:[],add:function (option) {this.options.push(option);}});}};
document.getElementById("headings").cells = ["待查序号","姓名","单位","状态","来源序号","提取列"].map(function (s) {return {textContent:s};});
document.getElementById("manual").focus = function () {};
fields.manual.select = function () {};
var cells, candidateButton, candidateCells;
function noop() {}
document.createElement = function () {return {focus:noop, setAttribute:function (name, value) {this[name] = value;}};};
document.getElementById("closeCandidates").focus = noop;
document.getElementById("candidates").scrollIntoView = noop;
document.getElementById("candidateBody").insertRow = function () {
  candidateCells = [];
  return {insertCell:function () { var cell = {}; candidateCells.push(cell); return cell; }};
};
document.getElementById("body").insertRow = function () {
  cells = [];
  return {insertCell:function () { var cell = {appendChild:function (b) {candidateButton = b;}}; cells.push(cell); return cell; }};
};
eval(read("addin/ui/match.js"));
fields.demo.onclick();
check(fields.message.textContent.indexOf("唯一命中 2 条，待核实 2 条") >= 0, true);
function show(mode) {
  fields.filter.value = mode;
  fields.filter.onchange();
}
show("review");
check(fields.shown.textContent, "显示 2 条");
candidateButton.onclick();
check(fields.candidates.hidden, false);
check(fields.pages.hidden, true);
check(candidateCells.map(function (c) {return c.textContent;}), ["5","王芳","市人社局","副科长"]);
fields.copy.onclick();
check(fields.manual.value, "待查序号\t姓名\t单位\t状态\t来源序号\t提取列\n3\t王芳\t市人社局\t多条待核实\t4、5\t\n4\t赵云\t市教育局\t未找到\t\t");
show("缺少匹配字段");
check(fields.candidates.hidden, true);
check(fields.manual.value, "");
check(fields.copy.disabled, true);
check(fields.results.hidden, true);
show("matched");
check(fields.shown.textContent, "显示 2 条");
show("别名匹配");
check(cells[0].textContent, "1");
var copied, delayed;
var navigator = {clipboard:{writeText:function (text) {
  copied = text;
  return {then:function (success) { success(); }};
}}};
fields.copy.onclick();
check(copied.split("\n")[1], "1\t张伟\t市人社局\t别名匹配\t2\t主任");
check(fields.copyStatus.textContent, "已复制 1 条记录及表头。");
navigator.clipboard.writeText = function () {
  return {then:function (success, failure) { delayed = failure; }};
};
fields.copy.onclick();
show("未找到");
delayed();
check(fields.manual.hidden, true);
check(fields.copyStatus.textContent, "");
fields.target.oninput();
check(fields.controls.hidden, true);
check(fields.copy.disabled, true);
check(fields.results.hidden, true);
fields.clear.onclick();
check(fields.aliases.value, "");
check(fields.targetHeader.checked, false);
check(fields.source2.value, "2");
fields.target.value = "甲\t张三";
fields.target.oninput();
fields.target0.value = "1";
fields.target1.value = "0";
fields.sourceHeader.checked = true;
fields.source.value = "单位\t职务\t姓名\t编号\n\n甲\t主任\t张三\t001";
fields.source.oninput();
check(fields.source0.value, "2");
check(fields.source1.value, "0");
check(fields.source2.value, "-1");
fields.preview.onclick();
check(fields.message.className, "error");
fields.source2.value = "1";
fields.source.oninput();
fields.preview.onclick();
check(cells.map(function (cell) {return cell.textContent;}), ["1","张三","甲","唯一匹配","2","主任"]);
fields.source.value = fields.source.value.replace("主任", " =1+1");
fields.source.oninput();
fields.preview.onclick();
navigator.clipboard = null;
fields.copy.onclick();
check(fields.manual.value.split("\t").pop(), "' =1+1");
fields.source2.onchange();
check(fields.results.hidden, true);
fields.source.value = "姓名\t单位\t姓名";
fields.source.oninput();
check(fields.source0.value, "-1");
// 同一浮窗先后读取不同选区，来源列顺序与待查不同。
fields.clear.onclick();
var app = {}, wps = {EtApplication:function () {return app;}};
function selectRows(data) {
  app.Selection = {Columns:{Count:data[0].length}, Rows:{Count:data.length}, Areas:{Count:1}, Value2:data};
}
selectRows([["姓名","单位"],["张三","甲局"],["李四","乙局"]]);
fields.targetHeader.checked = true;
fields.pickTarget.onclick();
selectRows([["提取列","单位","姓名"],[0,"乙局","李四"],["主任","甲局","张三"]]);
fields.sourceHeader.checked = true;
fields.pickSource.onclick();
fields.preview.onclick();
fields.copy.onclick();
check(fields.manual.value.split("\n").slice(1), ["1\t张三\t甲局\t唯一匹配\t2\t主任","2\t李四\t乙局\t唯一匹配\t1\t0"]);
check(fields.target.value.split("\n")[1], "张三\t甲局");
var many = [["提取列","单位","姓名"],["无关","甲局","张四"]];
for (var i = 0; i < 21; i++) many.push([i,"甲","张三"]);
fields.aliases.value = "甲局\t甲";
selectRows(many);
fields.pickSource.onclick();
fields.preview.onclick();
show("多条待核实");
check(cells[4].textContent, "2、3、4、5、6、7、8、9、10、11…共 21 条");
candidateButton.onclick();
check(fields.pageInfo.textContent, "1–20 / 21");
check(fields.previous.disabled, true);
fields.next.onclick();
check(fields.next.disabled, true);
check(candidateCells.map(function (c) {return c.textContent;}), ["22","张三","甲","20"]);
fields.previous.onclick();
check(candidateCells[0].textContent, "21");
fields.closeCandidates.onclick();
check(candidateButton["aria-expanded"], "false");
candidateButton.onclick();
fields.source.oninput();
check(fields.candidates.hidden, true);
check(fields.candidateTitle.textContent, "");
app.Selection.Areas.Count = 2;
expectError(function () {TableInput.selection(wps, 3);}, "连续");
selectRows([["张三","甲局","单元格\n换行"]]);
expectError(function () {TableInput.selection(wps, 3);}, "换行");
var limitRows = [];
while (limitRows.length < 10000) limitRows.push(["张三","甲局"]);
selectRows(limitRows);
check(TableInput.selection(wps, 2).split("\n").length, 10000);
app.Selection.Rows.Count++;
expectError(function () {TableInput.selection(wps, 2);}, "10000");
eval(read("addin/js/pinyin.js"));
eval(read("addin/js/names.js"));
eval(read("tools/test_names.js"));
(function () {
  var range = { Columns: { Count: 1 }, Rows: { Count: 3 }, Row: 6, Address: "$C$6:$C$8",
    Worksheet: { Name: "上报" }, Value2: [["青中"], ["云城建投"], [null]] };
  var host = { Application: { Selection: range } };
  check(TableInput.nameColumn(host), { values: ["青中", "云城建投", ""], start: 6, label: "上报!C6:C8" });
  range.Rows.Count = 1;
  range.Value2 = "远帆公司";
  check(TableInput.nameColumn(host).values, ["远帆公司"]);
  range.Columns.Count = 2;
  expectError(function () { TableInput.nameColumn(host); }, "只选一列");
  var data = TableNames.createReview(["甲局"], ["远帆公司", "远帆公司"]);
  var entry = data.groups[0];
  data.custom(entry, "远帆建设", [0]);
  data.custom(entry, "远帆公司");
  check(data.results().map(function (r) { return r.value; }), ["远帆建设", "远帆公司"]);
  data.undo();
  check(data.results()[1].confirmed, false);
  expectError(function () { data.custom(entry, "甲\n乙"); }, "一行");
  var ribbonXml = read("addin/ribbon.xml");
  check(/<group id="staTools" label="核心工具">/.test(ribbonXml), true);
  check(/<group id="staSuite" label="名单整理">/.test(ribbonXml), true);
  check(/<group id="staHelp" label="帮助">/.test(ribbonXml), true);
  check(/<button id="staNames" label="名称标准化"/.test(ribbonXml), true);
  check(/<button id="staMatch" label="跨表匹配"/.test(ribbonXml), true);
  check(/<button id="staMerge" label="表格汇总"/.test(ribbonXml), true);
  check(/<button id="staClean" label="数据清洗"/.test(ribbonXml), true);
  check(/<button id="staReconcile" label="双向核对"/.test(ribbonXml), true);
  check(/<button id="staPanel" label="工作台"/.test(ribbonXml), true);
  check(/<button id="staInspect" label="检查选区"/.test(ribbonXml), true);
  check(/<button id="staVersion" label="关于 开发版"/.test(ribbonXml), true);
  check(/id="assistantVersion">开发版<\/small>/.test(read("addin/ui/panel.html")), true);
  check(ribbonXml.match(/<button id="sta\w+"/g).length, 9);
  var controls = {}, reads = 0;
  var panelApp = { get Selection() {
    reads++;
    return { Rows: { Count: 5 }, Columns: { Count: 1 }, Areas: { Count: 1 },
      get Value2() { throw new Error("快检不能读取单元格正文"); } };
  } };
  var panelWindow = { location: { hash: "" }, wps: { Application: panelApp } };
  new Function("window", "document", read("addin/js/floating.js") + read("addin/ui/panel.js"))(panelWindow, {
    getElementById: function (id) {
      return controls[id] || (controls[id] = { setAttribute: function () {} });
    }
  });
  panelWindow.location.hash = "#boundary";
  panelWindow.onhashchange();
  check(controls.boundarySection.hidden, false);
  check(controls.tools.hidden, true);
  panelWindow.location.hash = "#guide";
  panelWindow.onhashchange();
  check(controls.guideSection.hidden, false);
  check(reads, 0);
  panelWindow.location.hash = "#inspect";
  panelWindow.onhashchange();
  check(reads, 1);
  check(controls.selectionResult.textContent.indexOf("5 行 × 1 列 · 适合「名称标准化」") >= 0, true);
  check(controls.infoCard.hidden, true);
  var dialogs = [];
  var window = { location: { href: "file:///test/index.html?x" },
    wps: { ShowDialog: function (url) { dialogs.push(url); } } };
  new Function("window", read("addin/js/floating.js") + read("addin/js/ribbon.js"))(window);
  window.ribbon.OnNames();
  window.ribbon.OnMatch();
  check(dialogs, ["file:///test/ui/dock.html?floating&dialog#names", "file:///test/ui/match.html?dialog"]);
  check(window.ribbon.GetImage({ Id: "staNames" }), "images/names.png");
  check(window.ribbon.GetImage({ Id: "staMatch" }), "images/match.png");
  check(window.ribbon.GetImage({ Id: "staMerge" }), "images/merge.png");
  check(window.ribbon.GetImage({ Id: "staClean" }), "images/clean.png");
  check(window.ribbon.GetImage({ Id: "staReconcile" }), "images/reconcile.png");
  check(window.ribbon.GetImage({ Id: "staPanel" }), "images/panel.png");
  check(window.ribbon.GetImage({ Id: "staGuide" }), "images/guide.png");
  check(window.ribbon.GetImage({ Id: "staVersion" }), "images/info.png");
  check(window.ribbon.GetImage({ Id: "staInspect" }), "images/inspect.png");
  check(ribbonXml.match(/size="large"/g).length, 5);
  check(window.ribbon.GetImage({ id: "unknown" }), "");
  window.ribbon.OnPanel();
  window.ribbon.OnGuide();
  window.ribbon.OnBoundary();
  window.ribbon.OnInspect();
  window.ribbon.OnMerge();
  window.ribbon.OnClean();
  window.ribbon.OnReconcile();
  window.ribbon.OnWorkflow();
  check(dialogs.slice(2), [
    "file:///test/ui/panel.html?dialog",
    "file:///test/ui/panel.html?dialog#guide",
    "file:///test/ui/panel.html?dialog#boundary",
    "file:///test/ui/panel.html?dialog#inspect",
    "file:///test/ui/merge.html?dialog",
    "file:///test/ui/clean.html?dialog",
    "file:///test/ui/reconcile.html?dialog",
    "file:///test/ui/workflow.html?dialog"
  ]);
  var createdPanes = [], overlapping = false;
  var paneHost = { navigator: { platform: "MacIntel" }, location: { href: "file:///test/index.html" },
    wps: { CreateTaskPane: function (url, title) {
      if (createdPanes.some(function (other) { return other.Visible; })) overlapping = true;
      var p = { url: url, title: title, Visible: false, DockPosition: 0 };
      createdPanes.push(p);
      return p;
    } } };
  new Function("window", read("addin/js/floating.js") + read("addin/js/ribbon.js"))(paneHost);
  paneHost.ribbon.OnPanel();
  check(createdPanes.length, 1);
  check(createdPanes[0].url, "file:///test/ui/panel.html");
  check(createdPanes[0].Visible, true);
  check(createdPanes[0].DockPosition, 2);
  paneHost.ribbon.OnPanel();
  check(createdPanes.length, 1);
  check(createdPanes[0].Visible, false);
  paneHost.ribbon.OnNames();
  paneHost.ribbon.OnMatch();
  check(createdPanes[1].url, "file:///test/ui/dock.html#names");
  check(createdPanes[2].url, "file:///test/ui/match.html");
  check(createdPanes[1].Visible, true);
  paneHost.ribbon.OnNames();
  check(createdPanes.length, 3);
  check(createdPanes[1].Visible, true);
  check(createdPanes[2].DockPosition, 4);
  check(overlapping, true);
  check(createdPanes.slice(0, 2).every(function (p) { return !("Width" in p); }), true);
  createdPanes[1].Width = 566;
  paneHost.ribbon.OnMatch();
  paneHost.ribbon.OnNames();
  check(createdPanes[1].Width, 566);
  paneHost.ribbon.OnClean();
  check(createdPanes[1].Visible, true);
  check(createdPanes[4], { url: "file:///test/ui/clean.html", title: "数据清洗",
    Visible: true, DockPosition: 4, Width: 1100, Height: 740 });
  var removed = 0, args = [];
  panelWindow.location.href = "file:///test/ui/panel.html#inspect";
  panelApp.CreateTaskPane = function () {
    return { get DockPosition() { return 2; }, set DockPosition(value) {},
      Delete: function () { removed++; } };
  };
  panelWindow.wps.ShowDialog = function () {
    args.push(Array.prototype.slice.call(arguments));
  };
  controls.openMerge.onclick();
  check(removed, 1);
  check(args, [["file:///test/ui/merge.html?dialog", "表格汇总", 1120, 740, false, true]]);
  check(controls.panelNotice.hidden, true);
  check(reads, 1);
  function centered(platform, area, url, width, height) {
    var calls = [], shown = [], deleted = 0;
    var dialog = { Visible: false,
      get Delete() { return function () { deleted++; }; } };
    var host = { EtApplication: function () { return area; },
      CreateWebDialog: function () {
        calls.push(Array.prototype.slice.call(arguments));
        return dialog;
      } };
    var testWindow = { navigator: platform ? { platform: platform } : null };
    new Function("window", read("addin/js/floating.js"))(testWindow);
    testWindow.TableFloating.open(host, url, "名称标准化", width, height);
    return { calls: calls, deleted: deleted, visible: dialog.Visible };
  }
  var mac = centered("MacIntel", { Left: 100, Top: 50, Width: 1200, Height: 800 },
    "file:///test/ui/dock.html?floating#names", 1080, 700);
  check(mac.calls, [["file:///test/ui/dock.html?floating&dialog#names", "名称标准化", 900, 680,
    false, true, 2, "", 0, true, false, -1, -1]]);
  check(mac.visible, true);
  var small = centered("MacIntel", { Left: 0, Top: 0, Width: 800, Height: 600 },
    "file:///test/ui/panel.html#inspect", 440, 420);
  check(small.calls[0], ["file:///test/ui/panel.html?dialog#inspect", "名称标准化", 440, 420,
    false, true, 2, "", 0, true, false, -1, -1]);
  var movedMac = centered("MacIntel", { get Left() { throw new Error("不读取全局位置"); }, Width: 790, Height: 600 },
    "file:///test/ui/match.html", 980, 700);
  check(movedMac.calls[0].slice(2, 4), [758, 540]);
  check(movedMac.calls[0].slice(-2), [-1, -1]);
  var win = centered("Win32", { Left: 0, Top: 0, Width: 1920, Height: 1080 },
    "file:///test/ui/clean.html", 1100, 740);
  check(win.calls[0], ["file:///test/ui/clean.html?dialog", "名称标准化", 900, 680,
    false, true, 2, "", 0, true, false, -1, -1]);
  var offsetWin = centered("Win32", { Left: -1360, Top: 85, Width: 1024, Height: 720 },
    "file:///test/ui/match.html", 980, 700);
  check(offsetWin.calls[0].slice(-2), [-1, -1]);
  (function () {
    var calls = [], timers = {}, sequence = 0, current;
    var opener = { Visible: true, WindowState: -4143, Activate: function () { calls.push("打开时的工作簿"); } };
    var other = { Visible: true, Activate: function () { calls.push("后方窗口"); } };
    var app = { get ActiveWindow() { return current; }, get Selection() { throw new Error("不应读取选区"); } };
    var root = { navigator: { platform: "Win32" },
      setInterval: function (fn) { timers[++sequence] = fn; return sequence; },
      clearInterval: function (id) { delete timers[id]; } };
    var host = { Application: app, CreateWebDialog: function () {
      return { Visible: false };
    } };
    new Function("window", read("addin/js/floating.js"))(root);
    function open() {
      current = opener;
      return root.TableFloating.open(host, "file:///test/ui/match.html", "跨表匹配", 980, 700);
    }
    function tick() { Object.keys(timers).forEach(function (id) { if (timers[id]) timers[id](); }); }
    var first = open();
    first.Visible = undefined;
    tick();
    check(calls, []);
    current = other;
    first.Visible = false;
    tick(); tick();
    check(calls, ["打开时的工作簿"]);
    check(Object.keys(timers).length, 0);
    var hidden = open();
    opener.Visible = false;
    hidden.Visible = false;
    tick();
    opener.Visible = true;
    var minimized = open();
    opener.WindowState = -4140;
    minimized.Visible = false;
    tick();
    opener.WindowState = -4143;
    check(calls.length, 1);
    var older = open(), newer = open();
    older.Visible = false;
    tick();
    check(calls.length, 1);
    Object.defineProperty(newer, "Visible", { get: function () { throw new Error("窗口已释放"); } });
    tick(); tick();
    check(calls.length, 2);
    check(Object.keys(timers).length, 0);
    var released = open();
    root.TableFloating.dispose(released);
    tick(); tick();
    check(calls.length, 3);
    check(Object.keys(timers).length, 0);
    var fallbackUrl, onHide, onUnload, finishClose, order = [];
    var legacyHost = { Application: app, ShowDialog: function (url) { fallbackUrl = url; } };
    root.TableFloating.open(legacyHost, "file:///test/ui/match.html#review-123", "跨表匹配", 980, 700);
    check(fallbackUrl, "file:///test/ui/match.html?dialog#review-123");
    var legacy = { navigator: root.navigator, wps: legacyHost, location: { search: "?dialog" },
      document: { body: { classList: { add: function () {} } }, querySelectorAll: function () { return []; },
        getElementById: function () { return null; }, querySelector: function () { return null; } },
      setTimeout: function (fn) { finishClose = fn; }, close: function () { order.push("关闭"); },
      addEventListener: function (event, callback) {
        if (event === "pagehide") onHide = callback;
        if (event === "beforeunload") onUnload = callback;
      } };
    app.Activate = function () { order.push("WPS 前台"); };
    opener.SetFocus = function () { order.push("工作簿焦点"); };
    new Function("window", read("addin/js/floating.js"))(legacy);
    var signals = [];
    legacy.location.search = "?dialog&returnTo=9-8-7-6";
    legacy.BroadcastChannel = function (name) {
      this.postMessage = function (value) { signals.push([name, value]); };
      this.close = function () {};
    };
    current = other;
    onUnload(); onHide();
    check(signals, [["table-close-9-8-7-6", "closed"]]);
    check(order, ["WPS 前台", "工作簿焦点"]);
    check(calls[3], "打开时的工作簿");
    check(calls.length, 4);
    current = opener;
    order = [];
    new Function("window", read("addin/js/floating.js"))(legacy);
    legacy.TableFloating.closeDialog();
    legacy.TableFloating.closeDialog();
    check(order, ["WPS 前台", "工作簿焦点"]);
    finishClose(); onUnload(); onHide();
    check(signals.length, 2);
    check(order, ["WPS 前台", "工作簿焦点", "关闭"]);
  })();
  check(window.TableFloating.dialogUrl("file:///a.html?dialog#x"), "file:///a.html?dialog#x");
  (function () {
    var args, called = [], after, ports = [], n = 0, children = 0;
    var app = {
      Activate: function () { called.push("WPS"); },
      ActiveWorkbook: { Activate: function () { called.push("表格"); } },
      ActiveWindow: { Visible: true, Activate: function () { called.push("窗口"); } }
    };
    var winRoot = { navigator: { platform: "Win32" },
      crypto: { getRandomValues: function () { return [1, 2, 3, ++n]; } },
      BroadcastChannel: function (name) {
        this.name = name;
        this.close = function () { this.closed = true; };
        ports.push(this);
      },
      setTimeout: function (cb, ms) { check(ms, 150); after = cb; }
    };
    var host = { Application: app,
      CreateWebDialog: function () { children++; return { Visible: false }; },
      ShowDialog: function () { args = Array.prototype.slice.call(arguments); }
    };
    new Function("window", read("addin/js/floating.js"))(winRoot);
    function launch() { return winRoot.TableFloating.open(host, "file:///ui/match.html#review-12", "跨表匹配", 980, 700); }
    check(launch(), true);
    check(children, 0);
    check(args, ["file:///ui/match.html?dialog&returnTo=1-2-3-1#review-12", "跨表匹配", 900, 680,
      false, true, 2, "", 0, true, false, true]);
    // 非关闭消息不能请求激活或安排回焦。
    check(after, undefined);
    check(called, []);
    ports[0].onmessage({ data: "selectionchange" });
    check(after, undefined);
    check(ports[0].name, "table-close-1-2-3-1");
    ports[0].onmessage({ data: "ready" });
    check(called, []);
    ports[0].onmessage({ data: "closed" });
    check(called, ["WPS", "表格", "窗口"]);
    check(ports[0].closed, true);
    after();
    check(called.length, 6);
    launch();
    ports[1].onmessage({ data: "closed" });
    launch();
    after();
    check(called.length, 9);
    launch();
    check(ports[2].closed, true);
    ports[2].onmessage({ data: "closed" });
    check(called.length, 9);
    host.ShowDialog = function () { return false; };
    check(launch().Visible, true);
    check(children, 1);
    check(ports[4].closed, true);
    host.ShowDialog = function () { throw new Error("仅支持旧签名"); };
    check(launch().Visible, true);
    check(children, 2);
  })();
  var hiddenDialog = { get Visible() { return false; }, set Visible(value) {},
    Delete: function () { hiddenDialog.deleted = true; } };
  var fallbackHost = { CreateWebDialog: function () { return hiddenDialog; },
    ShowDialog: function () { fallbackHost.shown = arguments.length; return true; } };
  check(window.TableFloating.open(fallbackHost, "file:///test/ui/merge.html", "表格汇总", 1120, 740), true);
  check(hiddenDialog.deleted, true);
  check(fallbackHost.shown, 6);
  function sizeOrder(platform) {
    var log = [], testWindow = { navigator: { platform: platform } };
    new Function("window", read("addin/js/floating.js"))(testWindow);
    var host = { Application: { CreateTaskPane: function () {
      var position, visible;
      return {
        set DockPosition(value) { position = value; log.push(value); },
        get DockPosition() { return position; },
        set Visible(value) { visible = value; log.push(value); },
        get Visible() { return visible; },
        set Width(value) { log.push(value); },
        set Height(value) { log.push(value); }
      };
    } } };
    testWindow.TableFloating.open(host, "clean.html", "数据清洗", 1100, 740);
    return log;
  }
  check(sizeOrder("MacIntel"), [4, 1100, 740, true]);
  check(sizeOrder("Win32"), [4, true, 900, 680]);
  var events = [], fallback = 0;
  var winHost = { navigator: { platform: "Win32" }, location: paneHost.location, wps: {
    CreateTaskPane: function () {
      if (events.length) throw new Error("无法创建第二个窗格");
      var visible = false;
      return {
        get Visible() { return visible; },
        set Visible(value) { visible = value; events.push(value); },
        set Width(value) { events.push(value); }
      };
    },
    ShowDialog: function () { fallback++; }
  } };
  new Function("window", read("addin/js/floating.js") + read("addin/js/ribbon.js"))(winHost);
  winHost.ribbon.OnNames();
  check(events, [true, 460]);
  winHost.ribbon.OnMatch();
  check(events, [true, 460]);
  check(fallback, 1);
  window.wps.CreateTaskPane = function () { throw new Error("无侧栏"); };
  window.ribbon.OnMatch();
  check(dialogs[dialogs.length - 1], "file:///test/ui/match.html?dialog");
})();
(function () {
  var text = "参加会议的单位有青中、青西社区、市委办、市府办、建投、城投、云杉建筑公司，请各单位按时参加。";
  function names(value) {
    return TableInput.extractNames(value).map(function (part) {
      check(value.slice(part.start, part.end), part.name);
      return part.name;
    });
  }
  check(names(text), ["青中", "青西社区", "市委办", "市府办", "建投", "城投", "云杉建筑公司"]);
  check(names("参会单位如下：\n青中、青中；云杉（东区、西区）公司。\n联系人：甲"), ["青中", "青中", "云杉（东区、西区）公司"]);
  check(names("请各单位按时参加。"), []);
  check(TableInput.isNotice("青中\n\n青中"), false);
  check(TableInput.isNotice("青中、青西社区"), true);
  check(TableInput.isNotice("甲\t乙，丙"), false);
})();
eval(read("addin/js/merge.js"));
eval(read("addin/js/clean.js"));
eval(read("addin/js/reconcile.js"));
eval(read("tools/test_p0.js"));
console.log("通过 " + count + " 项检查");
