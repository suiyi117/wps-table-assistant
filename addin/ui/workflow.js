(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  var frames = {
    merge: get("frameMerge"),
    clean: get("frameClean"),
    reconcile: get("frameReconcile")
  };
  var tabs = {
    merge: get("stepMerge"),
    clean: get("stepClean"),
    reconcile: get("stepReconcile")
  };
  var ready = { merge: false, clean: false, reconcile: false };
  var pending = { merge: [], clean: [], reconcile: [] };
  var handedOff = { clean: false, reconcile: false };
  var currentStep = "merge";

  function showStep(step) {
    currentStep = step;
    ["merge", "clean", "reconcile"].forEach(function (key) {
      frames[key].hidden = key !== step;
      tabs[key].setAttribute("aria-selected", String(key === step));
      tabs[key].setAttribute("tabindex", key === step ? "0" : "-1");
    });
  }

  function deliver(step, payload) {
    if (ready[step] && frames[step].contentWindow) {
      frames[step].contentWindow.postMessage({ type: "workflow-load", payload: payload }, "*");
    } else {
      pending[step].push(payload);
    }
  }

  function setStale(text) {
    var box = get("staleNotice");
    box.hidden = !text;
    box.textContent = text;
  }

  ["merge", "clean", "reconcile"].forEach(function (step, index) {
    tabs[step].onclick = function () { showStep(step); };
    tabs[step].onkeydown = function (event) {
      if (event.key !== "ArrowLeft" && event.key !== "ArrowRight") return;
      event.preventDefault();
      var order = ["merge", "clean", "reconcile"];
      var next = order[(index + (event.key === "ArrowRight" ? 1 : order.length - 1)) % order.length];
      showStep(next);
      tabs[next].focus();
    };
  });

  root.addEventListener("message", function (event) {
    var data = event.data || {};
    if (data.type === "workflow-ready" && data.step && frames[data.step]) {
      ready[data.step] = true;
      while (pending[data.step].length) {
        deliver(data.step, pending[data.step].shift());
      }
      return;
    }
    if (data.type === "workflow-handoff" && data.target) {
      var targetStep = data.target.indexOf("clean") >= 0 ? "clean" :
        data.target.indexOf("reconcile") >= 0 ? "reconcile" : "merge";
      handedOff[targetStep] = true;
      setStale("");
      deliver(targetStep, data.payload);
      showStep(targetStep);
      return;
    }
    if (data.type === "workflow-dirty") {
      if (data.step === "merge" && (handedOff.clean || handedOff.reconcile)) {
        setStale("步骤 1「表格汇总」的上游配置或数据已变更，请重新预览并送往下一步，以免使用旧结果。");
      } else if (data.step === "clean" && handedOff.reconcile) {
        setStale("步骤 2「数据清洗」的数据或规则已变更，请重新预览并送往双向核对。");
      }
    }
  });

  get("loadJointDemo").onclick = function () {
    handedOff.clean = false;
    handedOff.reconcile = false;
    setStale("");
    deliver("merge", { demo: "joint" });
    deliver("clean", { aliases: "青川市教育局\t青川教局", standards: "青川市教育局" });
    deliver("reconcile", {
      expectedTsv: "姓名\t单位\t职务\n张桐\t青川市教育局\t科员\n林禾\t甲局\t主任\n方宁\t乙局\t科员\n周岚\t丙局\t科员",
      expectedHeader: true
    });
    showStep("merge");
  };

  get("clearAll").onclick = function () {
    if (!root.confirm("清空三个步骤的全部输入与结果？此操作不可撤销。")) return;
    handedOff.clean = false;
    handedOff.reconcile = false;
    setStale("");
    deliver("merge", { clear: true });
    deliver("clean", { clear: true });
    deliver("reconcile", { clear: true });
    showStep("merge");
  };
})(window);
