(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  function channel(key) { return new root.BroadcastChannel("table-review-" + key); }
  function launch(open, snapshot, finish, frame) {
    var key = Array.prototype.join.call(root.crypto.getRandomValues(new Uint32Array(4)), "-");
    var port = frame ? null : channel(key), sent = false, closed = false;
    var pane, watch;
    function stop(result, message) {
      if (closed) return;
      closed = true;
      snapshot = null;
      if (watch) root.clearInterval(watch);
      if (pane) root.TableFloating.dispose(pane);
      root.clearTimeout(timer);
      if (frame) root.removeEventListener("message", connect);
      if (port) port.close();
      finish(result, message);
    }
    var timer = root.setTimeout(function () {
      stop(null, frame ? "未能载入核对页面，请重试。" : "未连接到核对窗口，请重试或改用独立浮窗。");
    }, 8000);
    function connect(event) {
      if (closed || port || event.source !== frame.contentWindow || !event.data ||
          event.data.review !== key || !event.ports.length) return;
      port = event.ports[0];
      port.onmessage = handle;
    }
    function handle(event) {
      var data = event.data;
      if (closed) return;
      if (data.type === "ready" && !sent) {
        sent = true;
        root.clearTimeout(timer);
        port.postMessage({ type: "input", value: snapshot });
        snapshot = null;
      } else if (data.type === "return" && sent) {
        port.postMessage({ type: "accepted" });
        stop(data.value, "");
      } else if (data.type === "closed") {
        stop(null, "窗口已关闭，未送回的修改已放弃。");
      }
    }
    if (frame) root.addEventListener("message", connect);
    else port.onmessage = handle;
    try {
      var opened = open((frame ? "#embedded-" : "#review-") + key);
      if (opened === false) throw new Error();
      if (!frame && opened && typeof opened === "object") {
        // 点原生窗格的关闭按钮可能只隐藏页面，收回本次会话并解锁侧栏。
        pane = opened;
        watch = root.setInterval(function () {
          try { if (pane.Visible !== false) return; } catch (ignore) {}
          stop(null, "窗口已关闭，未送回的修改已放弃。");
        }, 500);
      }
    } catch (e) { stop(null, "无法打开核对窗口，请用独立浮窗。"); }
    return function () {
      if (closed) return;
      if (port) port.postMessage({ type: "cancel" });
      stop(null, "已取消本次核对。");
    };
  }

  function receive(load, collect) {
    var match = /^#(review|embedded)-([0-9-]+)$/.exec(root.location.hash);
    if (!match) return;
    var port, loaded = false, timer, deliver = get("deliver"), status = get("transferStatus");
    function inform(text) {
      status.textContent = text;
      status.hidden = !text;
    }
    function finish(message) {
      root.clearTimeout(timer);
      port.close();
      get("clear").click();
      document.querySelector("main").hidden = true;
      document.onkeydown = null;
      inform(message);
      status.className = "finished";
      if (match[1] !== "embedded") root.TableFloating.closeDialog();
    }
    function disconnected() {
      root.clearTimeout(timer);
      if (port) port.close();
      deliver.hidden = true;
      inform(loaded ? "未收到侧栏确认，请检查侧栏或在此复制结果。" :
        "未连接侧栏。可独立读取或粘贴，或关闭后重试。");
    }
    try {
      if (match[1] === "embedded") {
        var pair = new root.MessageChannel();
        port = pair.port1;
        root.parent.postMessage({ review: match[2] }, "*", [pair.port2]);
        deliver.textContent = "完成核对";
      } else port = channel(match[2]);
    }
    catch (e) { disconnected(); return; }
    inform("正在连接工作区…");
    timer = root.setTimeout(disconnected, 8000);
    port.onmessage = function (event) {
      var data = event.data;
      if (data.type === "input" && !loaded) {
        loaded = true;
        root.clearTimeout(timer);
        inform("");
        document.querySelector(".divider").hidden = true;
        load(data.value);
        deliver.hidden = false;
      } else if (data.type === "accepted") {
        finish("已送回侧栏，可以关闭此窗口。");
      } else if (data.type === "cancel") {
        finish("核对已取消，可以关闭此窗口。");
      }
    };
    deliver.onclick = function () {
      var value = collect();
      if (!value) return;
      deliver.disabled = true;
      if (match[1] !== "embedded") root.TableFloating.beforeClose();
      port.postMessage({ type: "return", value: value });
      timer = root.setTimeout(disconnected, 5000);
    };
    root.addEventListener("pagehide", function () {
      try { port.postMessage({ type: "closed" }); } catch (ignore) {}
      port.close();
    });
    port.postMessage({ type: "ready" });
  }
  function asText(value) {
    var text = value == null ? "" : String(value);
    return /^[\s\u200b]*[=+@"-]/.test(text) ? "'" + text : text;
  }
  function nameText(results) {
    return results.map(function (row) {
      return asText(row.value);
    }).join("\n");
  }
  function isWorkflowChild() {
    return root.parent && root.parent !== root && root.location.search.indexOf("workflow") >= 0;
  }
  function sendHandoff(targetPage, payload, host, onStatus) {
    if (isWorkflowChild()) {
      root.parent.postMessage({ type: "workflow-handoff", target: targetPage, payload: payload }, "*");
      if (onStatus) onStatus("已送至下一步。", true);
      return;
    }
    var key = Array.prototype.join.call(root.crypto.getRandomValues(new Uint32Array(4)), "-");
    var bus, done = false, timer;
    function finish(msg, ok) {
      if (done) return;
      done = true;
      root.clearTimeout(timer);
      if (bus) { try { bus.close(); } catch (ignore) {} }
      if (onStatus) onStatus(msg, ok);
    }
    try {
      bus = new root.BroadcastChannel("table-handoff-" + key);
    } catch (e) {
      finish("当前环境不支持跨窗口直传，请先点击复制再粘贴到下一工具。", false);
      return;
    }
    timer = root.setTimeout(function () {
      finish("未连接到目标页面，请先点击复制再粘贴到下一工具。", false);
    }, 8000);
    bus.onmessage = function (event) {
      var data = event.data || {};
      if (data.type === "ready") {
        bus.postMessage({ type: "payload", value: payload });
      } else if (data.type === "received") {
        finish("已通过本地内存传递到下一工具。", true);
      }
    };
    var url = root.location.href.split(/[?#]/)[0].replace(/[^/]*$/, targetPage + "#handoff-" + key);
    try {
      if (host) {
        if (!root.TableFloating.open(host, url, targetPage === "clean.html" ? "数据清洗" : "双向名单核对", 1120, 760)) throw new Error();
      } else if (!root.open(url, "_blank")) {
        throw new Error();
      }
    } catch (e) {
      finish("未能自动打开目标窗口，请先复制结果后手动打开下一工具粘贴。", false);
    }
  }
  function receiveHandoff(stepName, onPayload) {
    if (isWorkflowChild()) {
      root.addEventListener("message", function (event) {
        if (event.source !== root.parent || !event.data) return;
        if (event.data.type === "workflow-load") {
          onPayload(event.data.payload);
        }
      });
      root.parent.postMessage({ type: "workflow-ready", step: stepName }, "*");
      return;
    }
    var match = /^#handoff-([0-9-]+)$/.exec(root.location.hash || "");
    if (!match) return;
    var bus, timer;
    try {
      bus = new root.BroadcastChannel("table-handoff-" + match[1]);
    } catch (e) { return; }
    timer = root.setTimeout(function () {
      try { bus.close(); } catch (ignore) {}
    }, 8000);
    bus.onmessage = function (event) {
      var data = event.data || {};
      if (data.type === "payload") {
        root.clearTimeout(timer);
        bus.postMessage({ type: "received" });
        try { bus.close(); } catch (ignore) {}
        onPayload(data.value);
      }
    };
    bus.postMessage({ type: "ready" });
  }
  function notifyUpstreamChanged(stepName) {
    if (isWorkflowChild()) {
      root.parent.postMessage({ type: "workflow-dirty", step: stepName }, "*");
    }
  }
  if (root.document && root.document.body && isWorkflowChild()) {
    root.document.body.classList.add("workflow-child");
  }
  root.TableBridge = {
    asText: asText, nameText: nameText, launch: launch, receive: receive,
    sendHandoff: sendHandoff, receiveHandoff: receiveHandoff,
    notifyUpstreamChanged: notifyUpstreamChanged
  };
})(window);
