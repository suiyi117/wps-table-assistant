(function () {
  "use strict";
  var standards = [
    "青河中路社区", "青河西路社区", "云杉建筑工程公司", "青川市人民政府办公室",
    "云杉城市建设投资有限公司", "白松建筑工程公司", "青川市教育局",
    "松柏（东区）有限公司", "云杉建筑工程公司", "", "青川市政府办公室",
    "云杉城投咨询有限公司", "星桥社区服务中心", "星桥社区"
  ];
  // 每种写法只计一次。最后三例分别考查排序干扰、简称替换和错字。
  var cases = [
    ["青中", 0], ["青中社区", 0], ["青西", 1], ["云杉建筑公司", 2],
    ["白松建筑公司", 5], ["青川教育局", 6], ["松柏(东区)有限公司", 7],
    ["市政府办", 10], ["星桥", 13], ["云杉城投", 4], ["青川教委", 6], ["青河钟路社区", 0]
  ];
  var none = ["社区", "公司", "建筑公司", "远帆公司", "中青", "青", "有限公司"];
  var recalled = 0, first = 0, falseHits = 0, misses = [], wrong = [];
  var snapshot = JSON.stringify(standards);
  function names(entry) {
    return entry.candidates.map(function (item) { return item.name; });
  }
  var results = TableNames.preview(standards, cases.map(function (pair) { return pair[0]; }));
  results.forEach(function (entry, i) {
    var index = names(entry).indexOf(standards[cases[i][1]]);
    if (index >= 0) recalled++;
    else misses.push(entry.name);
    if (index === 0) first++;
    if (index > 0) wrong.push(entry.name);
  });
  TableNames.preview(standards, none).forEach(function (entry) {
    if (entry.candidates.length) falseHits++;
  });
  check(misses, []);
  check(wrong, []);
  check(falseHits, 0);
  check(results[0].candidates[0].positions, [0, 2]);
  check(results[3].candidates[0].rows, [2, 8]);
  check(results[6].candidates[0].reason, "规范化一致");
  check(names(results[7]), [standards[10], standards[3]]);
  check(JSON.stringify(standards), snapshot);

  var ambiguous = TableNames.preview(standards.concat(["青山中街社区"]), ["青中", "青中社区"]);
  ambiguous.forEach(function (entry) {
    check(entry.status, "多条待核实");
    check(names(entry), [standards[0], "青山中街社区"]);
  });
  var edge = TableNames.preview(["", "云云杉公司", "星桥社区", "星桥社区服务中心"],
    [null, "星桥社区", "云杉", "云云云", " 星桥社区 ", "__proto__"]);
  check(edge.map(function (entry) { return entry.status; }),
    ["缺少名称", "原文一致", "待确认", "未找到", "多条待核实", "未找到"]);
  check(names(edge[1]), ["星桥社区"]);
  check(names(edge[2]), ["云云杉公司"]);
  check(TableNames.preview([], ["甲乙"])[0].candidates, []);

  var hard = [
    "青岚市政府办公楼管理处", "青岚市人民政府办公室", "青岚市委办公室事务中心",
    "中国共产党青岚市委员会办公室", "青岚建投物业有限公司", "青岚市建设投资集团有限公司",
    "青岚市建筑投资有限公司", "白榆市人民政府办公室", "白榆县财政局"
  ];
  var ranked = TableNames.preview(hard, ["市府办", "市委办", "建投", "建筑投资公司", "县局", "投资公司"]);
  check(names(ranked[0]), [hard[1], hard[7], hard[0]]);
  check(names(ranked[1]), [hard[3], hard[2]]);
  check(names(ranked[2]), [hard[6], hard[5], hard[4]]);
  check(ranked[2].status, "多条待核实");
  check(names(ranked[3]), [hard[6]]);
  check(names(ranked[4]), []);
  check(names(ranked[5]), []);
  check(names(TableNames.preview(["县局"], ["县局"])[0]), ["县局"]);

  var cities = [
    "云西城市建设投资集团有限公司", "云城建设投资集团有限公司", "云城建筑投资公司",
    "中共云城市委员会办公室", "云西市委员会办公室", "云城市人民政府办公室",
    "云城市财政局", "云城市教育局", "云城市教育体育局", "云城市公安局交通管理大队"
  ];
  var cityResults = TableNames.preview(cities, [
    "云城建投", "云西建投", "云城市委办", "云城市府办", "云城市财正局",
    "云城教委", "云城交警队", "云西市财正局", "云西教委", "云西交警队"
  ]);
  check(names(cityResults[0]), [cities[2], cities[1]]);
  check(names(cityResults[1]), [cities[0]]);
  check(names(cityResults[2]), [cities[3]]);
  check(names(cityResults[3]), [cities[5]]);
  check(names(cityResults[4]), [cities[6]]);
  check(cityResults[4].candidates[0].reason, "疑似错字：云城市财政局");
  check(cityResults[4].status, "待确认");
  check(names(cityResults[5]), [cities[7], cities[8]]);
  check(names(cityResults[6]), [cities[9]]);
  check(cityResults.slice(7).map(names), [[], [], []]);
  check(names(TableNames.preview(["青川市财正局", "青川市财政局"], ["青川市财正局"])[0]), ["青川市财正局"]);

  var inputs = [], groups, review, i;
  for (i = 0; i < 120; i++) inputs.push("青中");
  for (i = 0; i < 80; i++) inputs.push("青中社区");
  for (i = 0; i < 200; i++) inputs.push("青河中路社区");
  groups = TableNames.preview(standards, inputs);
  review = groups.filter(function (entry) { return entry.status !== "原文一致"; });
  check(groups.map(function (entry) { return entry.rows.length; }), [120, 80, 200]);
  check(review.map(function (entry) { return entry.status; }), ["待确认", "待确认"]);
  check(review[1].rows[79], 199);
  var bulk = TableNames.createReview(standards, inputs);
  bulk.confirm(bulk.groups[0], bulk.groups[0].candidates[0]);
  bulk.confirm(bulk.groups[1], bulk.groups[1].candidates[0]);
  check(bulk.results().filter(function (row) { return row.confirmed; }).length, 200);
  check(bulk.results().every(function (row) { return row.value === standards[0]; }), true);
  check(bulk.undo(), true);
  check(bulk.results()[199].value, "青中社区");
  check(inputs[0], "青中");

  var sample = ["云城建投", "云西建投", "云城建投", "", "云城建投"];
  var reviewSession = TableNames.createReview(cities, sample);
  var entry = reviewSession.groups[0], firstChoice = entry.candidates[0], secondChoice = entry.candidates[1];
  function values() {
    return reviewSession.results().map(function (row) { return row.value; });
  }
  expectError(function () { reviewSession.confirm(entry, firstChoice, [0, 1]); }, "其他简称");
  expectError(function () { reviewSession.confirm(entry, firstChoice, [0, 0]); }, "重复");
  expectError(function () { reviewSession.confirm(entry, cityResults[0].candidates[0]); }, "本次预览");
  check(values(), sample);
  reviewSession.confirm(entry, secondChoice, [2]);
  reviewSession.confirm(entry, firstChoice);
  check(values(), [cities[2], "云西建投", cities[1], "", cities[2]]);
  reviewSession.confirm(entry, firstChoice, [2]);
  check(values()[2], cities[2]);
  reviewSession.undo();
  check(values()[2], cities[1]);
  reviewSession.undo();
  check(values(), ["云城建投", "云西建投", cities[1], "", "云城建投"]);
  reviewSession.clear();
  check(reviewSession.results(), []);
  check(reviewSession.undo(), false);
  expectError(function () { reviewSession.confirm(entry, firstChoice); }, "本次预览");
  check(TableNames.createReview(cities, sample).results()[2].confirmed, false);

  var longCities = ["松云湾市人民政府办公室", "松云山市人民政府办公室", "中共松云湾市委员会办公室",
    "松云湾建设投资有限公司", "松云山建设投资有限公司", "松云湾建投物业有限公司"];
  check(TableNames.preview(longCities, ["松云湾市府办", "松云湾市委办", "松云湾建投"]).map(names),
    [[longCities[0]], [longCities[2]], [longCities[3], longCities[5]]]);

  var soundCases = TableNames.preview(["白榆市教育局", "白榆市文化旅游局", "白榆市东湖社区", "白榆市东胡社区"],
    ["白榆市教玉局", "白鱼市教育局", "白榆市教玉菊", "白榆市文化路游局", "白榆市文化吕游局",
      "白榆市东狐社区", "白榆市东胡社区"]);
  check(soundCases[0].candidates[0].reason, "疑似同音字：玉 → 育（yu）");
  check(soundCases[0].status, "待确认");
  check(soundCases.slice(1, 4).map(names), [[], [], []]);
  check(names(soundCases[4]), ["白榆市文化旅游局"]);
  check(names(soundCases[5]), ["白榆市东湖社区", "白榆市东胡社区"]);
  check(names(soundCases[6]), ["白榆市东胡社区"]);
  check(soundCases[6].status, "原文一致");

  check(soundCases[0].candidates[0].warning.indexOf("同音") >= 0, true);
  var manual = TableNames.createReview(["白榆市东湖社区", "白榆市甲社区", ""],
    ["白榆市东胡社区", "老街坊", "老街坊", ""]);
  check(manual.results()[0].value, "白榆市东胡社区");
  expectError(function () { manual.chooseStandard(manual.groups[1], 2); }, "标准表行号");
  expectError(function () { manual.chooseStandard(manual.groups[2], 1); }, "标准表行号");
  manual.chooseStandard(manual.groups[1], 1);
  check(manual.results().map(function (row) { return row.value; }),
    ["白榆市东胡社区", "白榆市甲社区", "白榆市甲社区", ""]);
  manual.undo();
  check(manual.results()[2].value, "老街坊");

  var batchStandards = [
    "云城城市建设投资集团有限公司", "云城城投发展有限公司",
    "云城市人民政府办公室", "青河中路社区", "白榆市教育局"
  ];
  var batchInputs = [
    "云城城投", "云城市府办", "青中社区", "青中社区",
    "白榆市教玉局", "远帆公司", "青河中路社区", ""
  ];
  var batch = TableNames.createReview(batchStandards, batchInputs);
  batch.custom(batch.groups[2], "自定义社区", [2]);
  check(batch.confirmUnique(), 2);
  check(batch.confirmUnique(), 0);
  check(batch.results().map(function (row) { return row.value; }), [
    "云城城投", "云城市人民政府办公室", "自定义社区", "青河中路社区",
    "白榆市教玉局", "远帆公司", "青河中路社区", ""
  ]);
  check(batch.results()[0].confirmed, false);
  check(batch.results()[4].confirmed, false);
  check(batch.results()[5].confirmed, false);
  check(batch.results()[6].confirmed, false);
  check(batch.undo(), true);
  check(batch.results().map(function (row) { return row.value; }), [
    "云城城投", "云城市府办", "自定义社区", "青中社区",
    "白榆市教玉局", "远帆公司", "青河中路社区", ""
  ]);

  console.log("虚构样本：候选召回 " + recalled + "/" + cases.length + "，首选命中 " + first + "/" + cases.length +
    "，无对应误荐 " + falseHits + "/" + none.length + "，重复样本需复核 " + review.length + " 组");
})();
