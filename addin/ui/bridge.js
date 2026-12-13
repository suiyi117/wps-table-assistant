(function (root) {
  "use strict";
  function get(id) { return document.getElementById(id); }
  function channel(key) { return new root.BroadcastChannel("table-review-" + key); }
  function launch(open, snapshot, finish, frame) {
    var key = Array.prototype.join.call(root.crypto.getRandomValues(new Uint32Array(4)), "-");
    var port = frame ? null : channel(key), sent = false, closed = false;
    function stop(result, message) {
      if (closed) return;
      closed = true;
      snapshot = null;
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
      if (open((frame ? "#embedded-" : "#review-") + key) === false) throw new Error();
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
      if (match[1] !== "embedded") root.close();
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
      port.postMessage({ type: "return", value: value });
      timer = root.setTimeout(disconnected, 5000);
    };
    root.addEventListener("pagehide", function () {
      try { port.postMessage({ type: "closed" }); } catch (ignore) {}
      port.close();
    });
    port.postMessage({ type: "ready" });
  }
  function nameText(results) {
    return results.map(function (row) {
      return /^[\s\u200b]*[=+@"-]/.test(row.value) ? "'" + row.value : row.value;
    }).join("\n");
  }
  root.TableBridge = { nameText: nameText, launch: launch, receive: receive };
})(window);
