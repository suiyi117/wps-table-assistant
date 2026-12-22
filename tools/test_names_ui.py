"""在独立的临时 Chrome 配置中执行页面回归，不接触实际剪贴板。"""
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CHROME = os.environ.get("CHROME", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")


def main():
    with tempfile.TemporaryDirectory() as folder:
        base = Path(folder)
        page = base / "addin/ui/names.html"
        for module in ("ui/names.html", "js/floating.js", "ui/dialog.css", "ui/bridge.js", "ui/base.css", "ui/names.css", "ui/names.js",
                       "js/names.js", "js/pinyin.js", "js/samples.js", "js/input.js"):
            dest = base / "addin" / module
            dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(ROOT / "addin" / module, dest)
        shutil.copyfile(ROOT / "tools/test_names_ui.js", page.with_name("test.js"))
        page.write_text(page.read_text(encoding="utf-8").replace(
            "</body>", '<script src="test.js"></script></body>'), encoding="utf-8")
        options = ["--window-size=1000,780", "--log-level=3"]
        if os.environ.get("NAMES_SCREENSHOT"):
            options.append("--screenshot=" + os.environ["NAMES_SCREENSHOT"])
        html = subprocess.check_output([
            CHROME, *options, "--headless", "--no-first-run", "--disable-background-networking",
            "--user-data-dir=" + str(base / "profile"), "--dump-dom", page.as_uri()
        ], timeout=30, encoding="utf-8")
        title = html.partition("<title>")[2].partition("</title>")[0]
        if not title.startswith("通过 "):
            raise SystemExit("页面检查未通过 " + title)
        print(title)


if __name__ == "__main__":
    main()
