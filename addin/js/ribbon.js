(function (root) {
  root.ribbon = {
    OnAddinLoad: function () { return true; },
    OnMatch: function () {
      var url = location.href.split(/[?#]/)[0].replace(/[^/]*$/, "ui/match.html");
      try {
        if (root.wps.ShowDialog(url, "智能匹配", 940, 680, false, true) === false) {
          throw new Error("WPS 未打开窗口");
        }
      } catch (e) { alert("无法打开智能匹配窗口，请检查 WPS 加载项环境。"); }
    }
  };
})(window);
