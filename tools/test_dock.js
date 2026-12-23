(function (root) {
  "use strict";
  var dock = !!document.getElementById("launch"), names = /names/.test(location.href);
  var round = 0, frame, count = 0, floating = /[?&]floating(&|$)/.test(location.search);
  var dialog = /[?&]dialog(&|$)/.test(location.search);
  function get(id) { return document.getElementById(id); }
  function click(id) { get(id).click(); }
  function check(ok, label) {
    if (!ok) throw new Error(label);
    count++;
  }
  function fail(message) {
    if (dock) console.log("DOCK_TEST 失败 " + message);
    else root.parent.postMessage("失败 " + message, "*");
  }
  root.onerror = function (message) { fail(message); };
  Object.defineProperty(navigator, "clipboard", { value: null });
  function fill(id, value) {
    get(id).value = value;
    get(id).oninput();
  }
  function until(test, action) {
    var n = 0;
    function poll() {
      if (test()) action();
      else if (++n > 2700) fail("超时 " + round + " " + get(dock ? "status" : "transferStatus").textContent);
      else root.setTimeout(poll, 2);
    }
    poll();
  }
  function review() {
    if (names) {
      if (round === 1) {
        check(get("rows").rows[0].cells[0].textContent === "12", "保留原行");
        check(get("rows").rows[0].classList.contains("focusRow"), "定位当前行");
        get("rows").rows[0].querySelector("button").click();
        get("rows").rows[1].querySelectorAll("button")[1].click();
      } else if (round === 2) {
        check(get("rows").querySelectorAll("strong").length === 2, "恢复独立确认");
        check(get("undo").disabled, "不跨窗口撤销");
      } else {
        check(!get("extraction").hidden, "通知提取");
        fill("draft", "青中\n远帆公司");
        click("useDraft");
      }
      click("preview");
    } else {
      if (round === 1) {
        ["sourceHeader", "targetHeader"].forEach(click);
        get("source2").value = "2";
        get("source2").onchange();
        click("addKey");
        document.querySelectorAll("#targetKeys select")[2].value = "2";
        document.querySelectorAll("#sourceKeys select")[2].value = "3";
        click("addExtraCol");
        document.querySelector("#extraCols select").value = "4";
        fill("aliases", "青川市教育局\t教局");
        click("preview");
        check(get("filter").value === "review", "跨表匹配优先待核实");
      }
      check(document.querySelectorAll("#targetKeys select")[2].value === "2" &&
        document.querySelectorAll("#sourceKeys select")[2].value === "3", "恢复第三个匹配条件");
      check(document.querySelector("#extraCols select").value === "4", "恢复追加提取列");
      check(get("filter").value === "review", "恢复筛选");
      check(get("body").rows.length === 1, "当前可见行");
      check(get("aliases").value.indexOf("教局") >= 0, "恢复别名");
      check(get("sourceHeader").checked && get("source2").value === "2", "恢复映射");
    }
    check(!get("deliver").disabled, "允许送回");
    root.parent.postMessage(count, "*");
    click("deliver");
  }
  if (!dock) {
    root.close = function () {};
    round = Number(root.name);
    if (location.hash.indexOf("#embedded-") === 0) {
      root.onmessage = function (event) {
        if (event.source === root.parent && event.data.testRound) round = event.data.testRound;
      };
    }
    root.addEventListener("load", function () {
      until(function () { return round && !get("deliver").hidden; }, review);
    });
    return;
  }
  var visits = [], reads = 0;
  root.wps = {
    Application: { Selection: { Row: 12, Address: "$A$12:$A$14", Columns: { Count: 1 },
      Rows: { Count: 3 },
      Worksheet: { Name: "虚构单位", Activate: function () { visits.push("sheet"); } },
      Select: function () { visits.push("range"); },
      get Value2() { reads++; return [["青中"], ["青中"], [""]]; } } },
    ShowDialog: function (url) {
      check(/#review-[0-9-]+$/.test(url), "随机通道");
      if (frame) frame.remove();
      frame = document.createElement("iframe");
      frame.name = String(++round);
      frame.src = url;
      document.body.appendChild(frame);
      return true;
    }
  };
  root.onmessage = function (e) {
    if (e.data && e.data.review && floating) {
      e.source.postMessage({ testRound: ++round }, "*");
    } else if (typeof e.data === "number") count += e.data;
    else if (typeof e.data === "string") fail(e.data);
  };
  function delivered() {
    until(function () { return !get("prepare").disabled && !get("delivery").hidden; }, function () {
      check(get("manual").hidden, "送回不自动复制");
      click("copy");
      var value = get("manual").value;
      if (names) {
        check(value === (round === 3 ? "青中\n远帆公司" : "青河中路社区\n青山中街社区\n"), "同名、通知和末尾空行");
      } else {
        check(value.split("\n").length === 2 && value.indexOf("2\t方宁") > 0 &&
          value.split("\n")[0] === "待查序号\t姓名\t单位\t编号\t状态\t来源序号\t职务\t组别", "含表头的筛选结果");
      }
      if (round === 1) {
        click("resume");
        delivered();
        return;
      }
      if (round === 3) {
        click("edit");
        fill("first", get("first").value);
        check(get("delivery").hidden && get("manual").value === "" &&
          get("launch").textContent !== "继续核对", "编辑使旧结果失效");
      } else {
        click("next");
        check(get("manual").value === "" && get("delivery").hidden, "下一批清空旧结果");
        check(!!get(names ? "first" : "second").value && !get(names ? "second" : "first").value, "保留基准数据");
      }
      if (names && round === 2) {
        fill("second", "参会单位有青中、远帆公司，请按时参加。");
        click("launch");
        delivered();
        return;
      }
      fill(names ? "second" : "first", names ? "虚构" : "方宁\t甲局");
      if (floating) {
        click("launch");
        if (names) click("resume");
        check(!get("workspace").hidden, "独立浮窗内核对");
        click("leaveReview");
        check(get("workspace").hidden && !get("prepare").disabled, "关闭内嵌核对");
        if (dialog) {
          check(document.body.classList.contains("dialog"), "浮窗对话框样式");
          var close = document.querySelector("footer .dialogClose"), closed = false;
          root.close = function () { closed = true; };
          check(!!close, "浮窗关闭按钮");
          close.click();
          check(closed, "浮窗关闭");
        }
        click("clear");
        console.log("DOCK_TEST 通过 " + count + " 项独立浮窗检查");
        return;
      }
      var cancelled = false;
      root.wps.ShowDialog = function (url) {
        var port = new root.BroadcastChannel("table-review-" + url.split("#review-")[1]);
        port.onmessage = function (event) {
          if (event.data.type === "input") {
            click("cancel");
            port.postMessage({ type: "return", value: { text: "失效结果" } });
          } else if (event.data.type === "cancel") {
            port.close();
            cancelled = true;
          }
        };
        port.postMessage({ type: "ready" });
        return true;
      };
      click("launch");
      if (names) click("resume");
      until(function () { return cancelled; }, finish);
    });
  }
  function finish() {
    check(!get("prepare").disabled && get("delivery").hidden === !names &&
      !get("summary").textContent.includes("失效结果"), "取消后解锁并忽略过期回传");
    root.wps.ShowDialog = function () { return false; };
    click(names ? "resume" : "launch");
    check(!get("prepare").disabled && get("status").textContent.indexOf("独立浮窗") >= 0, "失败降级");
    var pane, deleted = 0;
    root.wps.CreateTaskPane = function () {
      pane = { Delete: function () { deleted++; } };
      return pane;
    };
    click(names ? "resume" : "launch");
    check(pane.Visible && pane.DockPosition === 4 && get("prepare").disabled, "核对窗格浮动");
    pane.Visible = false;
    until(function () { return !get("prepare").disabled; }, function () {
      check(deleted === 1 && get("status").textContent.indexOf("已关闭") >= 0, "关闭窗格后解锁");
      click(names ? "resume" : "launch");
      click("cancel");
      check(deleted === 2 && !pane.Visible && !get("prepare").disabled, "取消销毁本次窗格");
      clearAndFinish();
    });
  }
  function clearAndFinish() {
    click("clear");
    check(!get("first").value && !get("second").value, "清空");
    console.log("DOCK_TEST 通过 " + count + " 项侧栏检查");
  }
  function crossWindow() {
    var app = root.wps.Application, initial = app.Selection, otherReads = 0;
    var first = { Caption: "甲表", Visible: true, Activate: function () {
      app.ActiveWindow = first;
      app.Selection = initial;
    } };
    var second = { Caption: "乙表", Visible: true, Activate: function () {
      app.ActiveWindow = second;
      app.Selection = { Columns: { Count: names ? 1 : 3 }, Row: 18, Rows: { Count: 1 },
        Address: "A18", Worksheet: { Name: "乙单位" },
        get Value2() { otherReads++; return names ? "青中社区" : [["林禾", "甲局", "主任"]]; } };
    } };
    var windows = [first, second, { Caption: "隐藏窗口", Visible: false }];
    app.ActiveWindow = first;
    app.Windows = { Count: 3, Item: function (n) { return windows[n - 1]; } };
    fill("first", "保留本栏");
    var list = get("windowSecond");
    check(list.tagName === "SELECT" && list.clientWidth > 0, "来源窗口在列头直接可选");
    list.onpointerdown();
    check(list.options.length === 3 && !otherReads && !reads, "仅列出可见窗口标题");
    list.value = "1";
    list.onchange();
    check(app.ActiveWindow === second && !otherReads && !reads, "切到目标窗口但不自动读取");
    click("pickSecond");
    check(get("second").value === (names ? "青中社区" : "林禾\t甲局\t主任"), "从另一窗口取数");
    check(otherReads === 1 && reads === 0 && app.ActiveWindow === second, "不切回原窗口");
    check(get("first").value === "保留本栏" && get("secondInfo").textContent.indexOf("乙表") >= 0, "保留另一栏及来源");
    first.Activate();
    windows.reverse();
    click("refreshSecond");
    click("pickSecond");
    check(otherReads === 2 && app.ActiveWindow === second && !reads, "切换焦点和顺序后仍读固定来源");
    if (names) {
      click("launch");
      click("edit");
      check(list.classList.contains("pinned"), "返回输入保留固定窗口");
      click("launch");
      click("next");
      check(!get("second").value && list.classList.contains("pinned"), "下一批保留固定窗口");
      click("pickSecond");
      check(otherReads === 3, "下一批从原固定来源读取");
    }
    click("swap");
    check(get("windowFirst").classList.contains("pinned") && !list.value, "交换两栏连同固定窗口");
    click("swap");
    first.Activate();
    second.Caption = "已改名";
    click("pickSecond");
    check(!reads && otherReads === (names ? 3 : 2) && get("status").textContent.indexOf("失败") >= 0, "失效窗口不能误读");
    click("refreshSecond");
    check(list.value === "stale", "刷新保留失效标识");
    list.value = "";
    list.onchange();
    check(!list.classList.contains("pinned"), "解除固定");
    delete app.Windows;
    click("refreshSecond");
    check(list.options.length === 1, "隔离窗口粘贴回退");
    click("pasteSecond");
    get("windowText").value = names ? "甲\t乙" : "甲";
    click("windowApply");
    check(!get("windowBox").hidden, "粘贴列数校验");
    get("windowText").value = names ? "新名称" : "方宁\t乙局\t科员";
    click("windowApply");
    check(get("windowBox").hidden && get("first").value === "保留本栏" &&
      get("second").value.indexOf(names ? "新名称" : "方宁") === 0, "跨窗粘贴仅替换目标栏");
    click("clear");
  }
  root.addEventListener("load", function () {
    check(reads === 0 && visits.length === 0, "启动不读取");
    check(get("standalone").hidden === floating, "浮窗入口不递归");
    get("examples").value = "list";
    get("examples").onchange();
    check(!!get("first").value && !!get("second").value && !reads, "虚构示例不读取选区");
    var main = document.querySelector("main");
    main.style.maxWidth = "460px";
    for (var i = 0; i < 5; i++) {
      get("split").onkeydown({ key: "ArrowLeft", preventDefault: function () {} });
    }
    check(get("first").getBoundingClientRect().top === get("second").getBoundingClientRect().top,
      "拖窄后两栏首行对齐");
    check(get("pickFirst").scrollWidth <= get("pickFirst").clientWidth &&
      get("pickFirst").offsetHeight === get("pickSecond").offsetHeight, "窄栏读取按钮不折行或溢出");
    get("split").ondblclick();
    main.style.maxWidth = "320px";
    main.style.height = "460px";
    check(get("secondInfo").getBoundingClientRect().bottom <= get("launch").getBoundingClientRect().top &&
      get("content").scrollWidth <= get("content").clientWidth, "短侧栏信息与主操作不重叠");
    main.style.maxWidth = main.style.height = "";
    click("clearFirst");
    check(get("clearFirst").hidden && !get("clearSecond").hidden, "只在有数据的栏显示清空");
    check(!get("first").value && !!get("second").value, "单独清空一栏");
    click("clear");
    crossWindow();
    if (names) {
      click("pickFirst");
      check(reads === 1 && get("pickSecond").classList.contains("suggested"), "主动采用选区并引导下一列");
      click("guide");
      check(!get("pickSecond").classList.contains("suggested"), "关闭连续引导");
      click("guide");
      click("swap");
      check(get("second").value === "青中\n青中\n" && !get("secondLocate").hidden, "交换保留选区");
      click("secondLocate");
      check(visits.join(",") === "sheet,range" && reads === 1, "定位不重读");
      get("second").ondrop({ preventDefault: function () {}, dataTransfer: {
        getData: function (key) { return key === "text/plain" ? "远帆公司" : ""; }
      } });
      check(get("second").value === "青中\n青中\n远帆公司" && get("secondLocate").hidden, "文字追加与取消定位");
      click("secondExpand");
      check(!get("first").clientWidth && get("second").clientWidth > 0, "展开编辑");
      click("secondExpand");
      var dropped = get("second").value;
      get("second").ondrop({ preventDefault: function () {}, dataTransfer: { files: [{}] } });
      check(get("second").value === dropped, "拖入文件不改原文");
      click("clear");
      fill("first", "青河中路社区\n青山中街社区\n云城市教育局");
      fill("second", new Array(946).join("青中\n"));
      get("second").scrollTop = 90;
      check(get("second").scrollTop > 0 && !get("first").scrollTop, "两列独立滚动");
      get("split").onkeydown({ key: "ArrowRight", preventDefault: function () {} });
      check(get("first").clientWidth > get("second").clientWidth, "调整列宽");
      get("split").ondblclick();
      click("launch");
      var grid = get("grid");
      check(grid.scrollHeight > grid.clientHeight && get("copy").getBoundingClientRect().bottom <= root.innerHeight,
        "长名单只滚动核对表");
      grid.scrollTop = grid.scrollHeight;
      grid.onscroll();
      check(document.querySelectorAll(".compare").length === 200, "滚动加载下一段");
      click("next");
      fill("second", "云城教局\n青中\n远帆公司");
      click("launch");
      check(round === 0 && !get("delivery").hidden, "普通名单不弹窗");
      click("priorityReview");
      check(document.querySelector(".original small").textContent === "2", "异常优先保留行号");
      click("copy");
      check(get("manual").hidden && document.querySelector(".original small").textContent === "1", "恢复原序才允许复制");
      click("unique");
      check(document.querySelectorAll(".confirmed").length === 1, "确认唯一项");
      click("undo");
      check(!document.querySelector(".confirmed"), "撤销唯一项");
      document.querySelector(".candidate").click();
      get("options").querySelector("button").click();
      click("todo");
      check(document.querySelectorAll(".compare").length === 2, "按行过滤");
      click("copy");
      check(get("manual").hidden && document.querySelectorAll(".compare").length === 3, "先返回全部");
      click("copy");
      check(get("manual").value === "云城市教育局\n青中\n远帆公司", "未选保留原文");
      click("next");
      if (get("priority").checked) click("priority");
      click("pickSecond");
    } else {
      var range = root.wps.Application.Selection;
      range.Worksheet.Parent = { Name: "虚构名单.xlsx" };
      click("pickFirst");
      range.Row = 13;
      click("appendFirst");
      check(get("first").value === "青中\n青中\n", "错行拒绝追加");
      range.Row = 12;
      range.Address = "C12:C14";
      click("appendFirst");
      check(get("first").value === "青中\t青中\n青中\t青中\n\t", "追加不连续列并保留末行");
      click("priority");
      fill("first", "姓名\t单位\t编号\n林禾\t教局\t01\n方宁\t甲局\t02");
      fill("second", "单位\t姓名\t职务\t人员编号\t组别\n青川市教育局\t林禾\t主任\t01\t一组");
    }
    var first = get("first").getBoundingClientRect(), second = get("second").getBoundingClientRect();
    check(first.width > 0 && first.right <= second.left + 1 && first.top === second.top, "左右并排");
    click("launch");
    if (names) {
      document.querySelector(".candidate").click();
      get("options").lastChild.click();
    }
    check(get("prepare").disabled, "核对时锁定输入");
    delivered();
  });
})(window);
