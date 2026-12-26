"""在独立临时 Chrome 配置中执行四大重构侧栏页面的浏览器与模拟 WPS 宿主端到端回归测试。"""
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CHROME = os.environ.get("CHROME", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")


def run_case(base, page_name, mode, with_wps=False):
    page = base / "ui" / page_name
    html = (ROOT / "addin/ui" / page_name).read_text(encoding="utf-8")
    wps_stub = (
        '<script>window.wps = { EtApplication: function () { return window.__MOCK_WPS_APP__; } };</script>'
        if with_wps else ""
    )
    inject = f'<script>window.__P0_TEST_MODE__ = "{mode}";</script><script src="test_p0_ui.js"></script></body>'
    html = html.replace("<body>", "<body>" + wps_stub).replace("</body>", inject)
    page.write_text(html, encoding="utf-8")

    cmd = [
        CHROME, "--headless", "--no-first-run", "--disable-background-networking",
        "--allow-file-access-from-files", "--window-size=460,780", "--log-level=3",
        "--user-data-dir=" + str(base / ("profile-" + mode)),
        "--dump-dom", page.as_uri()
    ]
    out = subprocess.check_output(cmd, timeout=30, encoding="utf-8")
    title = out.partition("<title>")[2].partition("</title>")[0]
    if not title.startswith("P0_TEST 通过 "):
        raise SystemExit(f"{mode} 页面检查失败：{title or '未返回结果'}")
    print(mode, title, flush=True)


def main():
    with tempfile.TemporaryDirectory() as folder:
        base = Path(folder)
        for part in ("ui", "js"):
            shutil.copytree(ROOT / "addin" / part, base / part)
        shutil.copyfile(ROOT / "tools/test_p0_ui.js", base / "ui/test_p0_ui.js")

        run_case(base, "clean.html", "clean", False)
        run_case(base, "clean.html", "clean-wps", True)
        run_case(base, "match.html", "match", False)
        run_case(base, "match.html", "match-wps", True)
        run_case(base, "reconcile.html", "reconcile", False)
        run_case(base, "reconcile.html", "reconcile-wps", True)
        run_case(base, "dock.html", "dock-wps", True)
        run_case(base, "panel.html", "panel", False)


if __name__ == "__main__":
    main()
