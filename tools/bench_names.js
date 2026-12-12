ObjC.import("Foundation");
var window = this;
eval($.NSString.stringWithContentsOfFileEncodingError("addin/js/pinyin.js", $.NSUTF8StringEncoding, null).js);
eval($.NSString.stringWithContentsOfFileEncodingError("addin/js/names.js", $.NSUTF8StringEncoding, null).js);

(function () {
  "use strict";
  function measure(label, standards, cases, details) {
    var start = Date.now(), first = 0, top3 = 0, found = 0, total = 0, falseHits = 0;
    var counts = [], negative = 0, sum = 0;
    var entries = TableNames.preview(standards, cases.map(function (pair) { return pair[0]; }));
    var elapsed = Date.now() - start;
    if (entries.length !== cases.length) throw new Error("测试简称重复");
    entries.forEach(function (entry, i) {
      var names = entry.candidates.map(function (c) { return c.name; });
      var expected = cases[i][1], index = names.indexOf(expected);
      if (expected) {
        total++;
        if (index === 0) first++;
        if (index >= 0 && index < 3) top3++;
        if (index >= 0) found++;
        sum += names.length;
        counts.push(names.length);
      } else {
        negative++;
        if (names.length) falseHits++;
      }
      if (details) console.log(entry.name + " → " + names.slice(0, 3).join(" / ") +
        "（共" + names.length + "，预期名次 " + (index + 1) + "）");
    });
    counts.sort(function (a, b) { return a - b; });
    console.log(label + " 全称 " + standards.length + "，正例 " + total + "，首位 " + first +
      "，前三 " + top3 + "，召回 " + found + "，误荐 " + (negative ? falseHits + "/" + negative : "未测") +
      "，正例平均候选 " + (sum / total).toFixed(2) + "，最多 " + counts[counts.length - 1] + "，耗时 " + elapsed + "ms");
  }

  // 单一虚构地区，刻意混入办公室下属机构、相似公司和无对应项。
  var local = [
    "青岚市政府办公楼管理处", "青岚市人民政府办公室", "青岚市委办公室事务中心",
    "中国共产党青岚市委员会办公室", "青岚市政协办公室", "青岚市政务服务办公室",
    "青岚市建筑工程投资咨询公司", "青岚市建筑投资有限公司", "青岚建投物业有限公司",
    "青岚市建设投资集团有限公司", "青岚市城市建设投资有限公司", "青岚市交通投资集团有限公司",
    "青岚市文化旅游投资有限公司", "青岚市住房和城乡建设局", "青岚市发展和改革委员会",
    "青岚市卫生健康委员会", "青岚市人力资源和社会保障局", "青岚市教育局",
    "青岚市人民政府办公室信息中心", "青岚市委员会组织部", "青岚市财政局",
    "青岚市城市管理局", "青岚市人大常委会办公室", "青岚市政建设投资有限公司"
  ];
  measure("单地区", local, [
    ["市府办", local[1]], ["市委办", local[3]], ["建筑投资公司", local[7]],
    ["市政府办", local[1]], ["市政协办", local[4]], ["市政务办", local[5]],
    ["城投", local[10]], ["交投", local[11]], ["文旅投", local[12]],
    ["住建局", local[13]], ["发改委", local[14]], ["卫健委", local[15]],
    ["人社局", local[16]], ["市委组织部", local[19]], ["市教委", local[17]],
    ["市城管局", local[21]], ["市人大办", local[22]], ["市财正局", local[20]],
    ["区府办", null], ["县委办", null], ["水投", null], ["国资委", null],
    ["建材公司", null], ["投资公司", null], ["办公室", null], ["市办", null]
  ], true);
  // 无上下文的短称不指定唯一答案。
  var ambiguous = local.concat(["白榆市人民政府办公室", "中共白榆市委办公室", "白榆市建筑投资有限公司"]);
  TableNames.preview(ambiguous, ["建投", "市府办", "市委办", "建筑投资公司"]).forEach(function (entry) {
    console.log(entry.name + "（歧义）" + entry.candidates.length + "项：" +
      entry.candidates.map(function (c) { return c.name; }).join(" / "));
  });

  // 调整排序后补充的不同机构和企业，含换词、字序变化、下属单位和弱线索。
  var extra = [
    "棠原县委办公室印务中心", "中共棠原县委员会办公室", "棠原县政府办公区服务站",
    "棠原县人民政府办公室", "棠原县人民政府外事办公室", "棠原县机构编制委员会办公室",
    "棠原县教育体育局", "棠原县自然资源和规划局", "棠原县农业农村局",
    "棠原县应急管理局", "棠原县退役军人事务局", "棠原县公安局交通管理大队",
    "棠原水投设备有限公司", "棠原水务投资集团有限公司", "棠原产业投资股份有限公司",
    "棠原产投融资担保有限公司", "棠原交通建设投资有限公司", "棠原交通运输局",
    "棠原县人民医院", "棠原县疾病预防控制中心", "棠原县妇女联合会",
    "棠原县残疾人联合会", "棠原县住房公积金管理中心", "棠原县公共资源交易中心",
    "棠原县第一实验小学", "棠原县第一中学", "棠原县民政局", "棠原县人民法院"
  ];
  measure("补充验证", extra, [
    ["县委办", extra[1]], ["县府办", extra[3]], ["外办", extra[4]], ["编办", extra[5]],
    ["教体局", extra[6]], ["自规局", extra[7]], ["农业局", extra[8]], ["应急局", extra[9]],
    ["退役军人局", extra[10]], ["交警队", extra[11]], ["水投", extra[13]],
    ["产投", extra[14]], ["交建投", extra[16]], ["交通局", extra[17]],
    ["县医院", extra[18]], ["疾控中心", extra[19]], ["妇联", extra[20]], ["残联", extra[21]],
    ["公积金中心", extra[22]], ["公资交易中心", extra[23]], ["一实小", extra[24]],
    ["一中", extra[25]], ["县民正局", extra[26]], ["县法院", extra[27]],
    ["市府办", null], ["区委办", null], ["文投", null], ["电投", null],
    ["县局", null], ["县中心", null], ["联通", null], ["国土局", null]
  ], true);

  var challenge = [
    "蓝屿市教育局", "蓝屿市教育体育局", "蓝屿市公安局交通管理大队", "蓝屿市公安局交通警察支队",
    "蓝屿市财政局", "蓝屿市民政局", "蓝屿市政务服务中心", "蓝屿市建设投资集团有限公司",
    "蓝屿市中山路社区", "蓝屿市青河中路社区", "蓝屿市市场监督管理局", "蓝屿市行政审批局",
    "蓝屿市住房和城乡建设局", "蓝屿市人民政府办公室", "蓝屿市发展和改革委员会",
    "蓝屿市农业农村局", "蓝屿市人力资源和社会保障局", "蓝屿市城市管理局"
  ];
  measure("第三轮", challenge, [
    ["蓝屿教委", challenge[0]], ["蓝屿市交警队", challenge[2]], ["蓝屿交警支队", challenge[3]],
    ["蓝屿市财正局", challenge[4]], ["蓝屿市民正局", challenge[5]], ["蓝屿市正务服务中心", challenge[6]],
    ["蓝屿建没投资", challenge[7]], ["蓝屿钟山路社区", challenge[8]], ["蓝屿青河钟路社区", challenge[9]],
    ["蓝屿市场监度管理局", challenge[10]], ["蓝屿行政审披局", challenge[11]], ["蓝屿住建局", challenge[12]],
    ["蓝屿市政付办", challenge[13]], ["蓝屿发改委", challenge[14]], ["蓝屿农委", challenge[15]],
    ["蓝屿劳动局", challenge[16]], ["蓝屿城管执法队", challenge[17]],
    ["白榆市教委", null], ["蓝屿区交警队", null], ["蓝屿市交警队后勤处", null], ["蓝屿县民正局", null],
    ["蓝屿市正路社区", null], ["蓝屿钟路", null], ["蓝屿正务", null], ["蓝屿青河东路社区", null],
    ["蓝屿市西山路社区", null], ["蓝屿市财务局", null], ["蓝屿市交警学校", null], ["蓝屿市委办", null]
  ], true);

  var homophones = [
    "白榆市公共资源交易中心", "白榆市行政服务中心", "白榆市交通运输局", "白榆市卫生健康委员会",
    "白榆市文化旅游局", "白榆市人民医院", "白榆市城市管理局", "白榆市建设投资集团有限公司",
    "白榆市第一实验小学", "白榆市北桥街道办事处", "白榆市东湖社区", "白榆市教育局"
  ];
  measure("词表外同音", homophones, [
    ["白榆公共资原交易中心", homophones[0]], ["白榆市行正服务中心", homophones[1]],
    ["白榆市交通运书局", homophones[2]], ["白榆卫生建康委员会", homophones[3]],
    ["白榆市文化吕游局", homophones[4]], ["白榆市人民医苑", homophones[5]],
    ["白榆市城市管里局", homophones[6]], ["白榆市建社投资集团", homophones[7]],
    ["白榆市第一实燕小学", homophones[8]], ["白榆市北乔街道办事处", homophones[9]],
    ["白榆市东胡社区", homophones[10]], ["白榆市教玉局", homophones[11]],
    ["白鱼市教育局", null], ["白榆县教育局", null], ["白榆市第二实验小学", null],
    ["白榆市西湖社区", null], ["白榆市人民法院", null], ["白榆市文化路游局", null],
    ["白榆市教玉菊", null], ["白榆市东湖医院", null]
  ], true);

  // 此处假设湖、胡等分别代表不同地名，标准表漏掉了一方。
  measure("同音异名风险", ["白榆市东湖社区", "白榆市北桥社区", "白榆市南园社区", "白榆市青山社区"],
    [["白榆市东胡社区", null], ["白榆市北乔社区", null], ["白榆市南源社区", null],
      ["白榆市清山社区", null], ["白榆市青山社区", "白榆市青山社区"]], true);

  // 新地区采用另一组固定模板，测规模及跨地区干扰，不把模板重复视为独立语言样本。
  var standards = [], cases = [];
  var left = "云月星山林竹川江河湖松柏桃杏枫莲兰菊柳杨";
  var right = "东西南北中前后上下新老长平安宁青白金银华明光风雨晴雪泉溪湾谷原岭岩峰田园桥港城村镇海洲滩岛浦渡关门路";
  var forms = [
    ["市人民政府办公室", "市府办"], ["市政府办公室后勤中心", "市政办后勤"],
    ["市委员会办公室", "市委办"], ["市委员会办公室档案处", "市委办档案"],
    ["建设投资有限责任公司", "建投"], ["建投工程监理有限公司", "建投监理"],
    ["建筑投资集团有限公司", "建筑投资公司"], ["城市建设投资集团有限公司", "城投"],
    ["市医疗保障局", "医保局"], ["市市场监督管理局", "市场监管局"]
  ];
  var i;
  for (i = 0; i < 1000; i++) {
    var prefix = left.charAt(Math.floor(i / 50)) + right.charAt(i % 50);
    forms.forEach(function (pair) {
      standards.push(prefix + pair[0]);
      cases.push([prefix + pair[1], prefix + pair[0]]);
    });
    cases.push([prefix + "区委办", null], [prefix + "农投", null]);
  }
  measure("多地区模板", standards, cases, false);
  var typoCases = cases.filter(function (pair) {
    return /市府办$/.test(pair[0]);
  }).map(function (pair) {
    return [pair[0].slice(0, 2) + "市人民政俯办公室", pair[1]];
  });
  measure("千城同音错字", standards, typoCases, false);
  var focus = cases.filter(function (pair) {
    return /^(建投|市委办|市府办|建筑投资公司)$/.test(pair[0].slice(2));
  });
  var cross = 0, affected = 0, count = 0, correct = 0;
  TableNames.preview(standards, focus.map(function (pair) { return pair[0]; })).forEach(function (entry, j) {
    var foreign = entry.candidates.filter(function (item) {
      return item.name.slice(0, 2) !== entry.name.slice(0, 2);
    }).length;
    if (entry.candidates.length && entry.candidates[0].name === focus[j][1]) correct++;
    if (foreign) affected++;
    cross += foreign;
    count += entry.candidates.length;
  });
  console.log("带城市的四类简称 " + focus.length + "，首位 " + correct + "，候选 " + count +
    "，混入外地的查询 " + affected + "，外地候选 " + cross);
})();
