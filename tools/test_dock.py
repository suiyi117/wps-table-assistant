"""在临时 Chrome 配置内，用两个本地页面模拟 WPS 侧栏与核对浮窗。"""
import os
import shutil
import time
import subprocess
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CHROME = os.environ.get("CHROME", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")


def main():
    with tempfile.TemporaryDirectory() as folder:
        base = Path(folder)
        for part in ("ui", "js"):
            shutil.copytree(ROOT / "addin" / part, base / part)
        for name in ("dock", "panel", "merge", "clean", "reconcile", "match", "names"):
            page = base / ("ui/" + name + ".html")
            page.write_text(page.read_text().replace("<body>", "<body><script>window.wps = {};</script>"))
        for name in ("floating", "sidebar"):
            page = base / ("ui/" + name + ".html")
            shutil.copyfile(ROOT / ("tools/test_" + name + ".html"), page)
            html = subprocess.check_output([
                CHROME, "--headless", "--no-first-run", "--disable-background-networking",
                "--allow-file-access-from-files", "--log-level=3", "--virtual-time-budget=4000", "--dump-dom",
                "--user-data-dir=" + str(base / ("profile-" + name)), page.as_uri()
            ], text=True, timeout=30)
            title = html.partition("<title>")[2].partition("</title>")[0]
            if not title.startswith(name.upper() + "_TEST 通过"):
                raise SystemExit("窗口布局检查失败 " + title)
            print(title, flush=True)
        for name in ("names", "match"):
            shutil.copyfile(ROOT / ("addin/ui/" + name + ".html"), base / ("ui/" + name + ".html"))
        shutil.copyfile(ROOT / "addin/ui/dock.html", base / "ui/dock.html")
        dock_page = base / "ui/dock.html"
        dock_page.write_text(dock_page.read_text(encoding="utf-8").replace(
            "<body>", "<body><script>window.wps = window.wps || {};</script>"), encoding="utf-8")
        shutil.copyfile(ROOT / "tools/test_dock.js", base / "ui/test.js")
        for name in ("dock", "names", "match"):
            page = base / ("ui/" + name + ".html")
            body = page.read_text(encoding="utf-8")
            page.write_text(body.replace('<script src="../js/input.js">',
                                         '<script src="test.js"></script><script src="../js/input.js">'),
                            encoding="utf-8")
        for tool in ("names", "match", "floating-names", "floating-match"):
            uri = (base / "ui/dock.html").as_uri() + ("?floating&dialog" if "-" in tool else "") + "#" + tool.split("-")[-1]
            # 跨页面通道需要真实事件循环，虚拟时间会在另一个页面启动前跳过握手期限。
            log = base / (tool + ".log")
            with log.open("w") as output, subprocess.Popen([
                CHROME, "--headless", "--no-first-run", "--disable-background-networking",
                "--enable-logging=stderr", "--user-data-dir=" + str(base / ("profile-" + tool)), uri
            ], stderr=output, stdout=output) as browser:
                try:
                    deadline = time.monotonic() + 25
                    while time.monotonic() < deadline:
                        lines = log.read_text(encoding="utf-8", errors="replace").splitlines()
                        result = next((line.split("DOCK_TEST ", 1)[1].split('"')[0]
                                       for line in lines if "DOCK_TEST " in line), "")
                        if result or browser.poll() is not None:
                            break
                        time.sleep(0.1)
                    if not result.startswith("通过"):
                        raise SystemExit(tool + " 侧栏检查失败 " + (result or "浏览器未返回结果"))
                    print(tool, result)
                finally:
                    if browser.poll() is None:
                        browser.terminate()
                        try:
                            browser.wait(timeout=5)
                        except subprocess.TimeoutExpired:
                            browser.kill()


if __name__ == "__main__":
    main()
