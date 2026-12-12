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
expectError(function () { TableInput.selection(mock,4); }, "至少 4 列");
check(TableInput.project("单位\t编号\t姓名\r\n甲\t01\t张三", [2,0], true, "待查名单"), [["张三","甲"]]);
check(TableInput.project("甲\t张三\t", [1,0,2], false, "来源名单"), [["张三","甲",""]]);
expectError(function () { TableInput.project("甲\t乙", [1,1], false, "名单"); }, "同一列");
expectError(function () { TableInput.project("甲\t乙", [0,-1], false, "名单"); }, "选齐");
expectError(function () { TableInput.project("甲\t乙\n一\t二\n三", [0,1], true, "来源名单"); }, "来源名单第 3 行");
var fields = {};
function Option(text, value) { this.text = text; this.value = value; }
var document = {getElementById:function (id) {return fields[id] || (fields[id] = {value:"",options:[],add:function (option) {this.options.push(option);}});}};
var cells;
document.getElementById("body").insertRow = function () {
  cells = [];
  return {insertCell:function () { var cell = {}; cells.push(cell); return cell; }};
};
eval(read("addin/ui/match.js"));
fields.demo.onclick();
check(fields.message.textContent.indexOf("唯一命中 2 条，待核实 2 条") >= 0, true);
fields.target.oninput();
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
check(cells.map(function (cell) {return cell.textContent;}), ["张三","甲","唯一匹配","2","主任"]);
fields.source2.onchange();
check(fields.results.hidden, true);
fields.source.value = "姓名\t单位\t姓名";
fields.source.oninput();
check(fields.source0.value, "-1");
console.log("通过 " + count + " 项检查");
