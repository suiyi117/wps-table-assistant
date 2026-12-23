(function () {
  "use strict";
  var count = 0;
  function check(actual, expected, label) {
    if (JSON.stringify(actual) !== JSON.stringify(expected)) {
      throw new Error((label || "断言失败") + ": " + JSON.stringify(actual) + " 预期 " + JSON.stringify(expected));
    }
    count++;
  }
  function get(doc, id) { return doc.getElementById(id); }
  function done(ok, message) {
    document.title = (ok ? "P0_TEST 通过 " + count + " 项" : "P0_TEST 失败 " + message);
  }

  function runMergeTest() {
    var doc = document;
    // 禁用系统剪贴板以验证手动回退
    try { Object.defineProperty(navigator, "clipboard", { value: null, configurable: true }); } catch (ignore) {}
    // 模拟 WPS 多工作表只读导入
    var sheets = [
      { Name: "模拟表一", UsedRange: { Row: 1, Rows: { Count: 2 }, Columns: { Count: 3 }, Value2: [["姓名", "单位", "职务"], ["陈岚", "甲局", "科员"]] } }
    ];
    window.wps = {
      Application: {
        ActiveWorkbook: { Name: "模拟汇总.xlsx", Worksheets: { Count: 1, Item: function (i) { return sheets[i - 1]; } } }
      }
    };
    check(!!doc.querySelector(".tablesEmpty"), true, "未导入表格时显示空状态引导");
    get(doc, "demo").click();
    check(get(doc, "incompleteBanner").hidden, false, "丙单位缺必需列时应显示不完整提示");
    check(get(doc, "mergedBody").rows.length, 3, "未映射丙单位前先纳入甲乙 3 行");
    // 为丙单位（第 3 张表）手动指定列映射
    var cards = doc.querySelectorAll(".tableItem");
    check(cards.length, 3, "共导入 3 份示例表");
    var c3Selects = cards[2].querySelectorAll("select[data-col-id]");
    c3Selects[0].value = "0"; c3Selects[0].onchange();
    c3Selects[1].value = "1"; c3Selects[1].onchange();
    c3Selects[2].value = "2"; c3Selects[2].onchange();
    get(doc, "preview").click();
    check(get(doc, "incompleteBanner").hidden, true, "三表齐全后不完整提示隐藏");
    check(get(doc, "mergedBody").rows.length, 5, "合并后共 5 行");
    check(get(doc, "mergedBody").rows[0].cells[0].textContent, "甲单位上报.xlsx", "保留来源文件");
    check(get(doc, "mergedBody").rows[3].cells[3].textContent, "方宁", "丙单位方宁纳入");
    get(doc, "copyWithTrace").click();
    check(get(doc, "manual").hidden, false, "无剪贴板时展示手动复制框");
    check(get(doc, "manual").value.split("\n").length, 6, "复制含表头+5行");
    // 验证仅含必需列（缺可选列职务）的表：先标「待确认」，点「确认留空纳入」后纳入
    get(doc, "pasteFile").value = "丁单位.xlsx";
    get(doc, "pasteSheet").value = "简表";
    get(doc, "pasteText").value = "姓名\t单位\n孙悦\t戊局";
    get(doc, "addPasted").click();
    var optBtn = doc.querySelector(".confirmOptional");
    check(!!optBtn, true, "缺可选列时提供确认留空纳入按钮");
    optBtn.click();
    get(doc, "preview").click();
    check(get(doc, "mergedBody").rows.length, 6, "确认留空后纳入第 6 行");
    var toggle = doc.querySelector(".tableItem .tableToggle");
    check(toggle.textContent, "收起详情", "表格卡片提供收起详情");
    toggle.click();
    check(doc.querySelector(".tableItem .tableToggle").textContent, "展开详情", "收起后按钮切换为展开");
    doc.querySelector(".tableItem .tableToggle").click();
    check(doc.querySelector(".tableItem .tableToggle").textContent, "收起详情", "展开后按钮恢复");
    var drop = new Event("drop", { bubbles: true, cancelable: true });
    Object.defineProperty(drop, "dataTransfer", { value: { files: [], getData: function () { return "姓名\t单位\n测试\t甲局"; } } });
    get(doc, "importCard").dispatchEvent(drop);
    check(get(doc, "pasteText").value, "姓名\t单位\n测试\t甲局", "拖入纯文字填入粘贴框");
    done(true);
  }

  function runCleanTest() {
    var doc = document;
    try { Object.defineProperty(navigator, "clipboard", { value: null, configurable: true }); } catch (ignore) {}
    get(doc, "demo").click();
    check(get(doc, "resultSection").hidden, false, "清洗示例预览可见");
    check(get(doc, "cleanBody").rows[0].cells[0].textContent, "张桐", "姓名去全角空格");
    check(get(doc, "cleanBody").rows[0].cells[1].textContent, "青川市教育局", "单位按对照表统一");
    check(get(doc, "cleanBody").rows[0].cells[2].textContent, "2026-12-01", "日期统一 YYYY-MM-DD");
    check(get(doc, "cleanBody").rows[0].cells[3].textContent, "01000000000", "电话去空格保文本");
    check(get(doc, "cleanBody").rows[1].cells[1].textContent, "云城市人民政府办公室", "全称表推荐唯一常规候选");
    check(get(doc, "cleanBody").rows[1].cells[2].textContent, "03/04/05", "歧义日期保留原文");
    check(get(doc, "cleanBody").rows[1].cells[3].textContent, "1012345678", "疑似缺前导零电话不猜测补零");
    // 排除第一条姓名清洗
    var excludeBtn = doc.querySelector("#diffBody button[data-item-id]");
    excludeBtn.click();
    check(get(doc, "cleanBody").rows[0].cells[0].textContent, "张　桐", "排除后恢复原文");
    get(doc, "copyClean").click();
    check(get(doc, "manual").value.indexOf("张　桐\t青川市教育局") >= 0, true, "复制仅应用未排除建议");
    get(doc, "rawInput").value = "姓名\t单位\n张　桐\t青川教局";
    get(doc, "rawInput").oninput();
    get(doc, "aliases").value = "青川市教育局\t青川教局";
    get(doc, "aliases").oninput();
    check(get(doc, "resultSection").hidden, true, "修改输入后隐藏旧清洗结果");
    doc.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true, bubbles: true, cancelable: true }));
    check(get(doc, "resultSection").hidden, false, "Ctrl+Enter 触发清洗预览");
    // 冲突别名拦截
    get(doc, "aliases").value = "青川市教育局\t青川教局\n白榆市教育局\t青川教局";
    get(doc, "aliases").oninput();
    get(doc, "preview").click();
    check(get(doc, "message").className, "error", "冲突对照表报错");
    done(true);
  }

  function runReconcileTest() {
    var doc = document;
    try { Object.defineProperty(navigator, "clipboard", { value: null, configurable: true }); } catch (ignore) {}
    get(doc, "demoRoster").click();
    check(doc.querySelectorAll(".pairHeaderRow").length, 2, "身份与比较字段均显示列映射表头");
    check(doc.querySelector(".pairHeaderRow").textContent.indexOf("应报名单列") >= 0, true, "映射表头标注应报列");
    check(get(doc, "resBody").rows.length, 6, "报名核对示例共 6 项");
    get(doc, "fUnreg").click();
    check(get(doc, "resBody").rows.length, 1, "筛选未报名仅周岚 1 条");
    get(doc, "copy").click();
    check(get(doc, "manual").value.split("\n").length, 2, "催报复制仅含表头与周岚");
    check(get(doc, "manual").value.indexOf("周岚") >= 0, true, "催报内容含周岚");
    get(doc, "fDup").click();
    var expandBtn = doc.querySelector("#resBody button.candidateLink");
    expandBtn.click();
    check(get(doc, "dupDetail").hidden, false, "展开重复来源明细");
    check(get(doc, "dupBody").rows.length, 3, "应报1条+实报2条共3条来源");
    // 填写别名时自动选中「单位」身份列
    get(doc, "aliases").value = "青川市教育局\t青川教局";
    get(doc, "aliases").oninput();
    check(get(doc, "aliasKeySelect").value, "1", "输入别名自动关联单位身份列");
    // 调动示例
    window.confirm = function () { return true; };
    get(doc, "demoTransfer").click();
    check(get(doc, "resBody").rows[0].cells[2].textContent, "已报名（有变化）", "按人员编号识别调动变化");
    check(get(doc, "resBody").rows[0].cells[4].textContent, "单位：甲局 → 乙局；职务：科员 → 主任", "展示单位与职务变化");
    // 1000 行分页但复制输出全部
    var expLines = ["人员编号\t姓名\t单位\t职务"], actLines = ["人员编号\t姓名\t单位\t职务"];
    for (var i = 1; i <= 1000; i++) {
      expLines.push("ID" + i + "\t人" + i + "\t甲局\t科员");
      actLines.push("ID" + i + "\t人" + i + "\t甲局\t科员");
    }
    get(doc, "expInput").value = expLines.join("\n");
    get(doc, "actInput").value = actLines.join("\n");
    get(doc, "expInput").oninput();
    get(doc, "preview").click();
    check(get(doc, "resPages").hidden, false, "1000 行启用分页");
    check(get(doc, "resBody").rows.length, 100, "每页显示 100 行");
    get(doc, "copy").click();
    check(get(doc, "manual").value.split("\n").length, 1001, "复制输出全部 1000 行及表头");
    get(doc, "fUnreg").click();
    check(get(doc, "resBody").rows.length, 1, "无结果筛选显示占位行");
    check(get(doc, "resBody").rows[0].textContent.indexOf("没有记录") >= 0, true, "无结果提示明确");
    done(true);
  }

  function runMatchEnhancementTest() {
    var doc = document;
    try { Object.defineProperty(navigator, "clipboard", { value: null, configurable: true }); } catch (ignore) {}
    function pasteColumn(index, values) {
      doc.querySelectorAll("#columnSetup button[aria-label$='粘贴']")[index].click();
      get(doc, "columnText").value = values;
      get(doc, "applyColumn").click();
    }
    check(get(doc, "columnSetup").hidden, false, "默认逐列");
    check(get(doc, "pairedColumns").children.length, 1, "初始只有一个条件");
    pasteColumn(0, "姓名\n林禾\n方宁\n周岚\n陈星\n王芳");
    pasteColumn(1, "联系人\n林禾\n方宁\n方宁\n陈星");
    pasteColumn(2, "联系电话\n001\n002\n003\n=1+1");
    get(doc, "preview").click();
    check(get(doc, "setup").hidden, true, "同一窗口进入结果");
    check(get(doc, "copyReturns").textContent, "复制联系电话", "直接显示返回列名");
    get(doc, "copyReturns").click();
    check(get(doc, "manual").value, "001\n\n\n'=1+1\n", "重复、未找到和末行留空并保护公式");
    get(doc, "qfReview").click();
    check(get(doc, "copyReturns").disabled, true, "筛选时禁用整列复制");
    get(doc, "copy").click();
    check(get(doc, "manual").value.split("\n").length, 4, "完整结果复制三条待核实及表头");
    get(doc, "backSetup").click();
    check(get(doc, "manual").value, "", "返回设置释放旧复制文本");
    get(doc, "newPair").click();
    pasteColumn(2, "单位\n甲\n乙\n丙\n丁\n戊");
    pasteColumn(3, "部门\n甲\n乙\n丙\n丁");
    get(doc, "newReturn").click();
    pasteColumn(5, "职务\n主任\n主管\n助理\n科员");
    get(doc, "preview").click();
    get(doc, "copyReturns").click();
    check(get(doc, "manual").value, "001\t主任\n002\t主管\n\t\n'=1+1\t科员\n\t", "多条件与多列按配置顺序复制");
    get(doc, "backSetup").click();
    get(doc, "clear").click();
    check(doc.querySelectorAll(".mapCell.filled").length, 0, "清空已读列");
    get(doc, "demo").click();
    check(get(doc, "resultCount").textContent, "共 4 条，匹配成功 2 条，待核实 2 条", "逐列示例与别名");
    check(get(doc, "headings").cells[3].textContent, "职务", "返回列优先展示");
    doc.querySelector(".candidateLink").click();
    check(get(doc, "candidateBody").rows.length, 2, "示例查看两条候选");
    get(doc, "copyReturns").click();
    check(get(doc, "manual").value, "主任\n科长\n\n", "示例保留两个尾部空值");
    get(doc, "backSetup").click();
    get(doc, "clear").click();
    get(doc, "tableMode").click();
    get(doc, "targetHeader").checked = true;
    get(doc, "sourceHeader").checked = true;
    get(doc, "target").value = "姓名\t单位\n张伟\t甲局\n王芳\t乙局";
    get(doc, "source").value = "姓名\t单位\t职务\t级别\n张伟\t甲局\t0\t副处\n王芳\t乙局\t科员\t四级\n王芳\t乙局\t主任\t三级";
    get(doc, "target").oninput();
    get(doc, "source").oninput();
    get(doc, "source2").value = "2";
    get(doc, "addExtraCol").click();
    var extraSel = doc.querySelector("#extraCols select");
    extraSel.value = "3";
    extraSel.onchange();
    get(doc, "preview").click();
    check(get(doc, "headings").cells.length, 7, "追加 1 个提取列后表头为 7 列");
    check(get(doc, "body").rows[0].cells[5].textContent, "0", "保留数字 0");
    check(get(doc, "body").rows[0].cells[6].textContent, "副处", "返回第二提取列");
    check(get(doc, "body").rows[1].cells[6].textContent, "", "多条待核实时额外提取列留空");
    get(doc, "clear").click();
    get(doc, "targetHeader").checked = get(doc, "sourceHeader").checked = true;
    get(doc, "target").value = "商品编码\nP1\nP2";
    get(doc, "source").value = "货号\t库存\nP1\t3\nP1\t4\nP2\t0";
    get(doc, "target").oninput();
    get(doc, "source").oninput();
    get(doc, "preview").click();
    check(get(doc, "headings").cells[1].textContent, "商品编码", "显示待查表头");
    check(get(doc, "headings").cells.length, 5, "单条件复制宽度");
    doc.querySelector(".candidateLink").click();
    check(get(doc, "candidateHead").cells[1].textContent, "货号", "来源实际表头");
    check(get(doc, "candidateBody").rows.length, 2, "保留两个仓库候选");
    get(doc, "copy").click();
    check(get(doc, "manual").value.split("\n")[2], "2\tP2\t唯一匹配\t3\t0", "单条件复制");
    get(doc, "addKey").click();
    check(get(doc, "results").hidden, true, "增加条件隐藏旧结果");
    get(doc, "target").value = "商品编码\t仓库\t批次\nP1\t东仓\t甲";
    get(doc, "source").value = "货号\t仓库\t批次\t库存\nP1\t东仓\t甲\t3\nP1\t东仓\t乙\t4";
    get(doc, "target").oninput();
    get(doc, "source").oninput();
    get(doc, "addKey").click();
    doc.querySelectorAll("#tablePairs select")[4].value = "2";
    doc.querySelectorAll("#tablePairs select")[5].value = "2";
    get(doc, "source2").value = "3";
    get(doc, "preview").click();
    check(get(doc, "body").rows[0].cells[6].textContent, "3", "三条件联合查询");
    get(doc, "removeKey").click();
    get(doc, "preview").click();
    check(get(doc, "body").rows[0].cells[3].textContent, "多条待核实", "移除第三条件保留其余映射");
    // 300 行大名单分页 + 全量复制
    get(doc, "clear").click();
    var tLines = ["姓名\t单位"], sLines = ["姓名\t单位\t提取列"];
    for (var i = 1; i <= 300; i++) {
      tLines.push("人" + i + "\t甲局");
      sLines.push("人" + i + "\t甲局\t值" + i);
    }
    get(doc, "targetHeader").checked = true;
    get(doc, "sourceHeader").checked = true;
    get(doc, "target").value = tLines.join("\n");
    get(doc, "source").value = sLines.join("\n");
    get(doc, "target").oninput();
    get(doc, "source").oninput();
    get(doc, "preview").click();
    check(get(doc, "resultPages").hidden, false, "300 行启用分页");
    check(get(doc, "body").rows.length, 200, "首屏渲染 200 行");
    get(doc, "copy").click();
    check(get(doc, "manual").value.split("\n").length, 301, "复制输出全部 300 行及表头");
    done(true);
  }

  function runWorkflowTest() {
    var doc = document;
    var fMerge = get(doc, "frameMerge");
    var fClean = get(doc, "frameClean");
    var fRec = get(doc, "frameReconcile");
    var loaded = 0;
    function waitReady() {
      loaded++;
      if (loaded < 3) return;
      setTimeout(function () {
        try {
          get(doc, "loadJointDemo").click();
          setTimeout(function () {
            try {
              var mDoc = fMerge.contentDocument;
              check(mDoc.body.classList.contains("workflow-child"), true, "流程内子页面隐藏重复标题栏");
              var cards = mDoc.querySelectorAll(".tableItem");
              check(cards.length, 3, "工作流步骤1载入3张表");
              var sels = cards[2].querySelectorAll("select[data-col-id]");
              sels[0].value = "0"; sels[0].onchange();
              sels[1].value = "1"; sels[1].onchange();
              sels[2].value = "2"; sels[2].onchange();
              get(mDoc, "preview").click();
              check(get(mDoc, "mergedBody").rows.length, 5, "步骤1合并5行");
              get(mDoc, "toClean").click();
              setTimeout(function () {
                try {
                  check(fClean.hidden, false, "自动切到步骤2数据清洗");
                  var cDoc = fClean.contentDocument;
                  check(get(cDoc, "cleanBody").rows[0].cells[3].textContent, "张桐", "步骤2清洗张桐空格");
                  check(get(cDoc, "cleanBody").rows[0].cells[4].textContent, "青川市教育局", "步骤2清洗单位对照");
                  get(cDoc, "toReconcile").click();
                  setTimeout(function () {
                    try {
                      check(fRec.hidden, false, "自动切到步骤3双向核对");
                      var rDoc = fRec.contentDocument;
                      try { Object.defineProperty(fRec.contentWindow.navigator, "clipboard", { value: null, configurable: true }); } catch (ignore) {}
                      check(get(rDoc, "resBody").rows.length, 5, "步骤3输出5条人员结论");
                      get(rDoc, "fUnreg").click();
                      check(get(rDoc, "resBody").rows.length, 1, "催报筛选仅周岚1条");
                      get(rDoc, "copy").click();
                      var copied = get(rDoc, "manual").value.split("\n");
                      check(copied.length, 2, "催报复制仅表头+周岚");
                      check(copied[1].indexOf("周岚") >= 0, true, "复制内容为周岚");
                      done(true);
                    } catch (e) { done(false, e.message); }
                  }, 150);
                } catch (e) { done(false, e.message); }
              }, 150);
            } catch (e) { done(false, e.message); }
          }, 150);
        } catch (e) { done(false, e.message); }
      }, 150);
    }
    [fMerge, fClean, fRec].forEach(function (f) {
      if (f.contentDocument && f.contentDocument.readyState === "complete") waitReady();
      else f.addEventListener("load", waitReady);
    });
  }

  window.addEventListener("load", function () {
    try {
      var mode = window.__P0_TEST_MODE__;
      if (mode === "merge") runMergeTest();
      else if (mode === "clean") runCleanTest();
      else if (mode === "reconcile") runReconcileTest();
      else if (mode === "match") runMatchEnhancementTest();
      else if (mode === "workflow") runWorkflowTest();
      else done(false, "未知测试模式 " + mode);
    } catch (e) {
      done(false, e.message || String(e));
    }
  });
})();
