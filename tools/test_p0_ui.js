(function () {
  "use strict";
  var mode = window.__P0_TEST_MODE__;
  var count = 0;
  function get(id) { return document.getElementById(id); }
  function check(ok, msg) {
    if (!ok) throw new Error("第 " + (count + 1) + " 项：" + msg);
    count++;
  }

  function makeMockBook(sheetsData) {
    var sheets = {};
    var book = { Name: "虚构.xlsx", Worksheets: null, ActiveSheet: null };
    Object.keys(sheetsData).forEach(function (name) {
      var grid = {};
      var rows = sheetsData[name];
      rows.forEach(function (row, r) {
        row.forEach(function (val, c) {
          grid[(r + 1) + "," + (c + 1)] = { f: val, v: val, nf: "General" };
        });
      });
      function getCell(r, c) { return grid[r + "," + c] || { f: "", v: "", nf: "General" }; }
      function setCell(r, c, f, v) {
        var cur = getCell(r, c);
        grid[r + "," + c] = { f: f, v: v !== undefined ? v : f, nf: cur.nf };
      }
      var ws = {
        Name: name, Parent: book, _grid: grid, _get: getCell,
        Range: function (addr) {
          var p = TableFormula.parseRangeAddress(addr);
          return makeRange(ws, p.startRow, p.startCol, p.endRow, p.endCol, getCell, setCell);
        }
      };
      sheets[name] = ws;
      if (!book.ActiveSheet) book.ActiveSheet = ws;
    });
    var list = Object.keys(sheets).map(function (k) { return sheets[k]; });
    book.Worksheets = { Count: list.length, Item: function (i) { return list[i - 1]; } };
    return { book: book, sheets: sheets };
  }

  function makeRange(ws, r1, c1, r2, c2, getCell, setCell) {
    var rc = r2 - r1 + 1, cc = c2 - c1 + 1;
    return {
      Row: r1, Column: c1, Rows: { Count: rc }, Columns: { Count: cc }, Areas: { Count: 1 },
      Worksheet: ws,
      Address: "$" + TableFormula.colName(c1) + "$" + r1 + ":$" + TableFormula.colName(c2) + "$" + r2,
      get Value2() {
        if (rc === 1 && cc === 1) return getCell(r1, c1).v;
        var m = [];
        for (var r = r1; r <= r2; r++) {
          var row = [];
          for (var c = c1; c <= c2; c++) row.push(getCell(r, c).v);
          m.push(row);
        }
        return m;
      },
      set Value2(val) {
        var m = (rc === 1 && cc === 1 && !Array.isArray(val)) ? [[val]] : val;
        for (var r = 0; r < rc; r++) for (var c = 0; c < cc; c++) setCell(r1 + r, c1 + c, m[r][c], m[r][c]);
      },
      get Formula() {
        if (rc === 1 && cc === 1) return getCell(r1, c1).f;
        var m = [];
        for (var r = r1; r <= r2; r++) {
          var row = [];
          for (var c = c1; c <= c2; c++) row.push(getCell(r, c).f);
          m.push(row);
        }
        return m;
      },
      set Formula(val) {
        var m = (rc === 1 && cc === 1 && !Array.isArray(val)) ? [[val]] : val;
        for (var r = 0; r < rc; r++) for (var c = 0; c < cc; c++) setCell(r1 + r, c1 + c, m[r][c], m[r][c]);
      },
      get NumberFormat() { return getCell(r1, c1).nf; },
      set NumberFormat(nf) {
        for (var r = r1; r <= r2; r++) for (var c = c1; c <= c2; c++) {
          var cur = getCell(r, c);
          ws._grid[r + "," + c] = { f: cur.f, v: cur.v, nf: nf };
        }
      }
    };
  }

  try {
    Object.defineProperty(navigator, "clipboard", { value: null, configurable: true });

    if (mode === "clean") {
      check(get("scanBtn").hidden === true, "浏览器模式隐藏 WPS 扫描按钮");
      check(get("pasteDetails").open === true, "浏览器模式展开粘贴区");
      get("demo").click();
      check(!get("rulesCard").hidden, "载入示例后显示扫描诊断与规则");
      check(!get("diffCard").hidden, "载入示例后显示差异预览");
      check(get("diagStrip").children.length >= 4, "检出至少 4 类格式问题");
      check(get("diffSummary").textContent.indexOf("歧义保留 2 处") >= 0, "保留 2 处歧义");
      var firstToggle = get("diffBody").querySelector("button.link");
      check(!!firstToggle && firstToggle.textContent === "排除", "可单行排除建议");
      firstToggle.click();
      check(get("dfExcluded").textContent.indexOf("1") >= 0, "排除计数更新");
      get("dfAmbiguous").click();
      check(get("diffBody").rows.length === 2, "筛选歧义项显示 2 行");
      get("dfAll").click();
      get("copyBtn").click();
      check(!get("manual").hidden && get("manual").value.indexOf("2026-12-01") >= 0, "复制清洗结果进入手动框");
      check(get("manual").value.indexOf("03/04/05") >= 0, "歧义日期保留原文");
      get("clear").click();
      check(get("rulesCard").hidden && get("diffCard").hidden, "清空后隐藏规则与预览");
      // 粘贴带双引号换行与零点时间戳的剪贴板 TSV
      get("rawInput").value = "姓名\t报到日期\t联系电话\n\"方宁\n（代）\"\t2026-12-01 00:00:00\t010－8888 9999";
      get("rawInput").oninput();
      check(get("diffSummary").textContent.indexOf("将应用 3 处改动") >= 0, "剪贴板多行单元格、零点时间戳与全角横杠同时洗净");
      // 切换换行处理方式为「转为单个空格」（同时去掉 all_spaces 保留单空格效果）
      var allSpaceCb = get("ruleList").querySelectorAll("input[type='checkbox']")[3];
      if (allSpaceCb && allSpaceCb.checked) { allSpaceCb.checked = false; allSpaceCb.onchange(); }
      var lbSel = get("linebreakModeSelect");
      check(!!lbSel, "勾选清除换行后展示换行处理方式下拉框");
      lbSel.value = "space";
      lbSel.onchange();
      get("copyBtn").click();
      check(get("manual").value.indexOf("方宁 （代）\t2026-12-01\t01088889999") >= 0, "换行转空格与日期电话管道清洗结果精确");
      // 身份证号、银行卡号与区号括号电话
      get("rawInput").value = "姓名\t身份证号\t座机\n张桐\t110101 19900101 123x\t（010）8888－9999";
      get("rawInput").oninput();
      get("copyBtn").click();
      check(get("manual").value.indexOf("11010119900101123X\t01088889999") >= 0, "身份证号末位小写 x 转 X 且区号括号座机清洗精确");
      // 多列无日期列时手动勾 date_iso 不刷屏误报
      get("rawInput").value = "姓名\t部门\n张桐\t甲局";
      get("rawInput").oninput();
      var dateCb = get("ruleList").querySelectorAll("input[type='checkbox']")[5];
      dateCb.checked = true;
      dateCb.onchange();
      check(get("diffSummary").textContent.indexOf("未检出日期列") >= 0, "多列无日期列提示明确且不刷屏歧义项");
      // XSS 注入防护验证（所有用户输入仅走 textContent）
      get("rawInput").value = "姓名\n<img src=x onerror=window.__xss=1>　测试";
      get("rawInput").oninput();
      check(!window.__xss && !get("diffBody").querySelector("img"), "数据清洗差异预览免疫 HTML/XSS 注入");
    } else if (mode === "clean-wps") {
      var mockC = makeMockBook({
        "清洗表": [
          ["姓名", "联系电话", "已有列"],
          ["张　桐", "010 0000 0000", "保留"],
          ["林\n禾", "１３８００００１１１１", "保留"]
        ]
      });
      var appC = { ActiveWorkbook: mockC.book, Selection: mockC.sheets["清洗表"].Range("A1:B3") };
      window.__MOCK_WPS_APP__ = appC;
      get("scanBtn").click();
      check(!get("rulesCard").hidden, "WPS 扫描选区成功");
      check(get("targetAddr").textContent.indexOf("D1:E3") >= 0, "自动跳过非空 C 列定位 D:E 空白列");
      get("writeBtn").click();
      check(mockC.sheets["清洗表"]._get(2, 4).v === "张桐", "D2 写入清洗后姓名");
      check(mockC.sheets["清洗表"]._get(2, 5).v === "01000000000", "E2 写入清洗后电话");
      check(mockC.sheets["清洗表"]._get(2, 4).nf === "General", "姓名列保持常规格式不被误改 @");
      check(mockC.sheets["清洗表"]._get(2, 5).nf === "@", "电话列精确设为文本格式 @");
      check(get("targetAddr").textContent.indexOf("F1:G3") >= 0, "写入后自动刷新下一个空白列目标");
      check(!get("undoBtn").hidden, "写入后显示撤回按钮");
      get("undoBtn").click();
      check(mockC.sheets["清洗表"]._get(2, 4).v === "", "撤回后 D2 恢复为空");
    } else if (mode === "match") {
      check(get("writeBtn").hidden === true, "浏览器模式隐藏写入按钮");
      get("demo").click();
      check(!get("previewCard").hidden, "载入示例立即生成公式预览");
      var codeSafe = get("formulaCode").textContent;
      check(codeSafe.indexOf("SUMPRODUCT(") > 0, "多条件默认安全公式含文本安全 SUMPRODUCT");
      check(codeSafe.indexOf("多条待核实") > 0, "默认安全公式含重名防错");
      get("rangeMode").value = "whole";
      get("rangeMode").onchange();
      check(get("formulaCode").textContent.indexOf("COUNTIFS(") > 0, "整列模式自动回退 COUNTIFS 防百万行卡顿");
      get("rangeMode").value = "locked";
      get("rangeMode").onchange();
      check(get("previewBody").rows.length === 4, "预览 4 行示例结果");
      check(get("previewBody").textContent.indexOf("主任") >= 0, "张伟唯一命中主任");
      check(get("previewBody").textContent.indexOf("多条待核实(2条)") >= 0, "王芳标出多条待核实");
      check(get("previewBody").textContent.indexOf("未找到") >= 0, "赵云标出未找到");
      get("formulaMode").value = "simple";
      get("formulaMode").onchange();
      check(get("formulaCode").textContent.indexOf("XLOOKUP(") > 0, "简洁模式切换为 XLOOKUP");
      check(!get("warnCard").hidden, "简洁模式展示提醒");
      get("formulaMode").value = "safe";
      get("rangeMode").value = "extend";
      get("rangeMode").onchange();
      check(get("formulaCode").textContent.indexOf("$A$2:$A$506") > 0, "预留 500 行生效");
      get("copyFirst").click();
      check(get("manual").value.indexOf("=IF(") === 0, "复制首行公式");
      get("copyAllBtn").click();
      check(get("manual").value.split("\n").length === 5, "复制含表头整列 5 行公式");
      get("clear").click();
      check(get("previewCard").hidden, "清空后隐藏预览");
      // 浏览器模式：切到逐列拾取并手动填写地址生成公式，非法地址立刻让旧预览失效
      get("modeCol").click();
      var condInputs = get("condList").querySelectorAll("input[type='text']");
      var retInputs = get("retList").querySelectorAll("input[type='text']");
      check(condInputs.length === 2, "浏览器逐列模式显示可手填地址框");
      condInputs[0].value = "报名表!A2:A10"; condInputs[0].onchange();
      condInputs[1].value = "通讯录!A2:A50"; condInputs[1].onchange();
      retInputs[0].value = "通讯录!C2:C50"; retInputs[0].onchange();
      check(!get("previewCard").hidden && get("formulaCode").textContent.indexOf("通讯录!$C$2:$C$50") > 0, "手填地址实时生成完整公式");
      condInputs[0].value = "非法地址!!!"; condInputs[0].onchange();
      check(get("previewCard").hidden && get("copyAllBtn").disabled, "输入非法地址后立即让旧预览失效");
    } else if (mode === "match-wps") {
      var mockM = makeMockBook({
        "报名表": [["姓名", "单位"], ["张伟", "甲局"], ["王芳", "乙局"]],
        "通讯录": [["姓名", "单位", "职务"], ["张伟", "甲局", "主任"], ["王芳", "乙局", "科员"], ["王芳", "乙局", "副科长"]]
      });
      var appM = { ActiveWorkbook: mockM.book, Selection: mockM.sheets["报名表"].Range("A1:B3") };
      window.__MOCK_WPS_APP__ = appM;
      get("modeTable").click();
      get("pickTargetTable").click();
      appM.Selection = mockM.sheets["通讯录"].Range("A1:C4");
      get("pickSourceTable").click();
      check(!get("previewCard").hidden, "WPS 拾取两张整表自动映射并生成公式");
      // 实时切换「首行表头」勾选，确认起止行立刻同步变化（无需重新拾取）
      get("targetHeader").checked = false; get("targetHeader").onchange();
      check(get("previewBody").rows.length === 3 && get("formulaCode").textContent.indexOf("A1") > 0, "取消待查表首行表头后立即从第 1 行起算");
      get("targetHeader").checked = true; get("targetHeader").onchange();
      check(get("previewBody").rows.length === 2 && get("formulaCode").textContent.indexOf("A2") > 0, "恢复待查表首行表头后立即回到第 2 行");
      check(get("targetOutAddr").textContent.indexOf("报名表!C1:C3") >= 0, "自动定位右侧空白列 C1:C3");
      get("writeBtn").click();
      check(mockM.sheets["报名表"]._get(1, 3).f === "职务", "首行写入列标题");
      check(mockM.sheets["报名表"]._get(2, 3).f.indexOf("=IF(") === 0, "数据行写入原生公式");
      check(get("targetOutAddr").textContent.indexOf("报名表!D1:D3") >= 0, "写入后自动更新下一目标空白列 D1:D3");
      // 测试改选起点：切到通讯录点改选起点应拦截跨表；切回报名表选 F3 应自动对齐 F1:F3！
      appM.Selection = mockM.sheets["通讯录"].Range("E2:E2");
      get("pickTargetOut").click();
      check(!get("errorCard").hidden && get("errorCard").textContent.indexOf("待查工作表") >= 0, "改选跨表起点被拦截");
      appM.Selection = mockM.sheets["报名表"].Range("F3:F3");
      get("pickTargetOut").click();
      check(get("targetOutAddr").textContent.indexOf("报名表!F1:F3") >= 0, "改选 F3 自动对齐数据行 F1:F3 防错行");
      get("undoBtn").click();
      check(mockM.sheets["报名表"]._get(2, 3).f === "", "撤回后 C2 公式清空");
      // 测试：大来源表抽样提示 + 整列点击自动收敛 + 等号开头表头写入转义
      var bigSrcRows = [["姓名", "=职务"]];
      for (var bi = 1; bi <= 20; bi++) bigSrcRows.push(["人" + bi, "岗" + bi]);
      var mockBig = makeMockBook({ "大源": bigSrcRows, "查大": [["姓名"], ["人15"]] });
      mockBig.sheets["大源"].UsedRange = { Row: 1, Rows: { Count: 21 } };
      var wholeSrcSel = {
        Row: 1, Column: 1, Rows: { Count: 1048576 }, Columns: { Count: 2 }, Areas: { Count: 1 },
        Address: "$A:$B", Worksheet: mockBig.sheets["大源"],
        get Value2() { throw new Error("不应全量读取百万行"); }
      };
      appM.ActiveWorkbook = mockBig.book;
      appM.Selection = mockBig.sheets["查大"].Range("A1:A2");
      get("clear").click();
      get("modeTable").click();
      get("pickTargetTable").click();
      appM.Selection = wholeSrcSel;
      get("pickSourceTable").click();
      check(get("sourceTableMeta").textContent.indexOf("20 行数据") >= 0, "整列点击自动收敛至 UsedRange 20 行数据");
      check(!get("warnCard").hidden && get("warnCard").textContent.indexOf("本地预览仅抽样") >= 0, "大来源表显示抽样范围免责提示");
      get("writeBtn").click();
      check(mockBig.sheets["查大"]._get(1, 2).f === "'=职务", "等号开头列标题写入时自动加前导单引号防公式错误");
    } else if (mode === "reconcile") {
      check(get("writeBothBtn").hidden === true, "浏览器模式隐藏写入双表按钮");
      get("demo").click();
      check(!get("previewCard").hidden, "载入示例显示双表预览");
      check(get("formulaTabs").children.length === 2, "默认生成核对状态与差异说明 2 列");
      check(get("formulaCode").textContent.indexOf("仅A表") > 0, "表 A 状态公式含仅A表");
      check(get("previewBody").textContent.indexOf("职务:科员→主任") >= 0, "表 A 预览显示差异说明");
      check(get("previewBody").textContent.indexOf("对方重复(2条)") >= 0, "表 A 预览标出对方重复");
      get("tabPrevB").click();
      check(get("formulaCode").textContent.indexOf("仅B表") > 0, "表 B 状态公式含仅B表");
      check(get("previewBody").textContent.indexOf("本表重复(2条)") >= 0, "表 B 预览标出本表重复");
      get("tabPrevSum").click();
      check(get("formulaArea").hidden === true, "汇总块隐藏单列公式框");
      check(get("previewBody").textContent.indexOf("=SUMPRODUCT(") >= 0, "汇总块含安全 SUMPRODUCT 公式");
      get("tabPrevA").click();
      get("includeBValues").checked = true;
      get("includeBValues").onchange();
      check(get("formulaTabs").children.length === 3, "勾选后多出 B表-职务 列");
      get("copyCurrentBtn").click();
      check(get("manual").value.split("\n").length === 5, "复制表 A 完整公式含表头");
      get("clear").click();
      check(get("previewCard").hidden, "清空后隐藏预览");
      // 浏览器模式：切到逐列拾取并手动填写两表地址生成双表公式，非法地址立即让旧预览失效
      get("modeCol").click();
      var keyInputs = get("keyList").querySelectorAll("input[type='text']");
      check(keyInputs.length === 2, "双向核对浏览器逐列模式显示可手填地址框");
      keyInputs[0].value = "表A!A2:A20"; keyInputs[0].onchange();
      keyInputs[1].value = "表B!A2:A30"; keyInputs[1].onchange();
      check(!get("previewCard").hidden && get("formulaCode").textContent.indexOf("表B!$A$2:$A$30") > 0, "双向核对手填地址实时生成完整公式");
      keyInputs[1].value = "坏地址"; keyInputs[1].onchange();
      check(get("previewCard").hidden && get("copyCurrentBtn").disabled, "双向核对非法地址立即让旧预览失效");
    } else if (mode === "reconcile-wps") {
      var mockR = makeMockBook({
        "表A": [["姓名", "职务"], ["张桐", "科员"], ["周岚", "科员"]],
        "表B": [["姓名", "职务"], ["张桐", "主任"], ["陈星", "科员"]]
      });
      var appR = { ActiveWorkbook: mockR.book, Selection: mockR.sheets["表A"].Range("A1:B3") };
      window.__MOCK_WPS_APP__ = appR;
      get("pickTableA").click();
      appR.Selection = mockR.sheets["表B"].Range("A1:B3");
      get("pickTableB").click();
      // 测试分表单独写入表 A 与撤回
      get("writeABtn").click();
      check(mockR.sheets["表A"]._get(1, 3).f === "核对状态" && mockR.sheets["表B"]._get(1, 3).f === "", "仅写表 A 不触碰表 B");
      get("undoBtn").click();
      check(mockR.sheets["表A"]._get(1, 3).f === "", "仅写表 A 撤回成功");
      // 实时切换表 A 首行表头开关
      get("aHeader").checked = false; get("aHeader").onchange();
      check(get("formulaCode").textContent.indexOf("A1") > 0, "取消表 A 首行表头后立即从第 1 行起算");
      get("aHeader").checked = true; get("aHeader").onchange();
      get("includeSummary").checked = true;
      get("includeSummary").onchange();
      check(!get("previewCard").hidden, "WPS 拾取表 A 与表 B 自动配对并生成双表公式");
      get("writeBothBtn").click();
      check(mockR.sheets["表A"]._get(1, 3).f === "核对状态", "表 A C1 写入核对状态标题");
      check(mockR.sheets["表A"]._get(1, 4).f === "差异说明", "表 A D1 写入差异说明标题");
      check(mockR.sheets["表B"]._get(1, 3).f === "核对状态", "表 B C1 写入核对状态标题");
      check(mockR.sheets["表A"]._get(1, 6).f === "核对统计", "表 A F1 写入纯公式汇总块");
      // 一次点击撤回即可还原表 A、表 B 与汇总块全部写入！
      get("undoBtn").click();
      check(mockR.sheets["表A"]._get(1, 6).f === "" && mockR.sheets["表A"]._get(1, 3).f === "" && mockR.sheets["表B"]._get(1, 3).f === "", "单次撤回整批还原表 A、表 B 与汇总块");
      // 同工作表紧邻表 A (A1:B3) 与表 B (D1:E3) 测试：验证自动避让绝不冲突！
      var mockSame = makeMockBook({
        "同表": [
          ["姓名", "职务", "", "姓名", "职务"],
          ["张桐", "科员", "", "张桐", "主任"],
          ["周岚", "科员", "", "陈星", "科员"]
        ]
      });
      var appS = { ActiveWorkbook: mockSame.book, Selection: mockSame.sheets["同表"].Range("A1:B3") };
      window.__MOCK_WPS_APP__ = appS;
      get("clear").click();
      get("pickTableA").click();
      appS.Selection = mockSame.sheets["同表"].Range("D1:E3");
      get("pickTableB").click();
      check(get("outAddrA").textContent.indexOf("同表!F1:G3") >= 0, "同表紧邻时表 A 自动跳过 C-E 选 F:G");
      check(get("outAddrB").textContent.indexOf("同表!H1:H3") >= 0, "同表紧邻时表 B 自动避让表 A 选 H");
      get("writeBothBtn").click();
      check(mockSame.sheets["同表"]._get(1, 6).f === "核对状态" && mockSame.sheets["同表"]._get(1, 8).f === "核对状态", "同表双写零冲突");
      get("undoBtn").click();
      check(mockSame.sheets["同表"]._get(1, 6).f === "" && mockSame.sheets["同表"]._get(1, 8).f === "", "同表双写一键全部撤回");
    } else if (mode === "dock-wps") {
      var mockD = makeMockBook({
        "标准表": [["标准清单"], ["青河中路社区"], ["云城市教育局"]],
        "上报": [["单位简称", "保留列"], ["青中社区", "不可覆盖"], ["云城教局", "不可覆盖"]]
      });
      var appD = { ActiveWorkbook: mockD.book, Selection: mockD.sheets["标准表"].Range("A1:A3") };
      window.__MOCK_WPS_APP__ = appD;
      get("firstHeader").checked = true; get("firstHeader").onchange();
      get("pickFirst").click();
      appD.Selection = mockD.sheets["上报"].Range("A1:A3");
      get("secondHeader").checked = true; get("secondHeader").onchange();
      get("pickSecond").click();
      get("launch").click();
      get("unique").click();
      check(!get("writeBlank").hidden, "WPS 内容标准化核对后显示写入空白列按钮");
      get("writeBlank").click();
      // 跳过非空 B 列，自动写入 C1:C3（含表头「单位简称（标准）」）
      check(mockD.sheets["上报"]._get(1, 3).v === "单位简称（标准）", "首行写入带标准后缀的列标题");
      check(mockD.sheets["上报"]._get(2, 3).v === "青河中路社区", "C2 写入标准结果");
      check(mockD.sheets["上报"]._get(3, 3).v === "云城市教育局", "C3 写入标准结果");
      check(!get("undoWrite").hidden, "写入后显示撤回写入按钮");
      get("undoWrite").click();
      check(mockD.sheets["上报"]._get(2, 3).v === "", "撤回后 C2 恢复为空");
      // 勾选首行表头后粘贴单行通知应显示「识别到一段通知文字」而非「0 行」
      get("clear").click();
      get("secondHeader").checked = true; get("secondHeader").onchange();
      get("second").value = "参会单位有青中、青河中路社区，请按时参加。";
      get("second").oninput();
      check(get("secondInfo").textContent === "识别到一段通知文字", "勾选首行表头粘贴通知不误报 0 行");
    } else if (mode === "panel") {
      check(!!get("openNames") && !!get("openClean") && !!get("openMatch") && !!get("openReconcile"), "4 个主工具入口完整");
      check(!get("openMerge") && !get("openWorkflow") && !get("inspectSelection"), "已彻底移除表格汇总、全流程与检查选区");
      var softTag = document.querySelector("#openClean .softTag");
      check(!!softTag && getComputedStyle(softTag).color !== "rgb(233, 215, 180)", "白底卡片标签对比度清晰可读");
      get("tabBoundary").click();
      check(!get("boundarySection").hidden && get("guideSection").hidden, "安全边界标签可切换");
    }

    document.title = "P0_TEST 通过 " + count + " 项";
  } catch (e) {
    document.title = "P0_TEST 失败 " + e.message;
  }
})();
