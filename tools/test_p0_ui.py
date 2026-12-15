"""在独立临时 Chrome 配置中执行 P0 新页面及全流程串联回归测试。"""
import os
import shutil
import subprocess
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CHROME = os.environ.get("CHROME", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")


def run_case(base, page_name, mode, use_poll=False):
    page = base / "ui" / page_name
    html = page.read_text(encoding="utf-8")
    inject = f'<script>window.__P0_TEST_MODE__ = "{mode}";</script><script src="test_p0_ui.js"></script></body>'
    page.write_text(html.replace("</body>", inject), encoding="utf-8")

    cmd = [
        CHROME, "--headless", "--no-first-run", "--disable-background-networking",
        "--allow-file-access-from-files", "--window-size=1200,820", "--log-level=3",
        "--user-data-dir=" + str(base / ("profile-" + mode)),
    ]
    if not use_poll:
        out = subprocess.check_output(cmd + ["--dump-dom", page.as_uri()], timeout=30, encoding="utf-8")
        title = out.partition("<title>")[2].partition("</title>")[0]
    else:
        # workflow 含多 iframe 异步消息，给虚拟时间预算等待完成
        out = subprocess.check_output(cmd + ["--virtual-time-budget=3000", "--dump-dom", page.as_uri()],
                                      timeout=30, encoding="utf-8")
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

        run_case(base, "merge.html", "merge")
        run_case(base, "clean.html", "clean")
        run_case(base, "reconcile.html", "reconcile")
        run_case(base, "match.html", "match")
        # 还原被注入的子页面，确保 workflow.html 的 iframe 干净加载
        for name in ("merge.html", "clean.html", "reconcile.html"):
            shutil.copyfile(ROOT / "addin/ui" / name, base / "ui" / name)
        run_case(base, "workflow.html", "workflow", use_poll=True)


if __name__ == "__main__":
    main()
