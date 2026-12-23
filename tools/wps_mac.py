"""临时登记本仓库的 ET 加载项。仅处理已存在的 jsplugins.xml。"""
import argparse
import shutil
import tempfile
from pathlib import Path
from xml.etree import ElementTree as ET

BASE = Path.home() / "Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons"
SOURCE = Path(__file__).resolve().parents[1] / "addin"
NAME = "wpstableassistant"
VERSION = "0.2.0"
FOLDER = NAME + "_" + VERSION
FILES = ("index.html", "ribbon.xml", "js/input.js", "js/match.js", "js/ribbon.js", "js/floating.js",
         "js/names.js", "js/pinyin.js", "js/samples.js", "js/merge.js", "js/clean.js", "js/reconcile.js",
         "ui/match.css", "ui/match.html", "ui/match-columns.js", "ui/match.js",
         "ui/names.html", "ui/names.js", "ui/names.css",
         "ui/merge.html", "ui/merge.js", "ui/merge.css",
         "ui/clean.html", "ui/clean.js", "ui/clean.css",
         "ui/reconcile.html", "ui/reconcile.js", "ui/reconcile.css",
         "ui/workflow.html", "ui/workflow.js", "ui/workflow.css",
         "ui/bridge.js", "ui/dialog.css", "ui/dock.html", "ui/dock.js", "ui/dock.css", "ui/base.css",
         "ui/panel.html", "ui/panel.css", "ui/panel.js",
         "images/names.png", "images/match.png", "images/merge.png", "images/clean.png", "images/reconcile.png",
         "images/panel.png", "images/guide.png", "images/inspect.png", "images/info.png")


def register(original):
    root = ET.fromstring(original)
    if root.tag != "jsplugins" or any(n.get("name") == NAME for n in root):
        raise ValueError("登记文件结构异常或表格助手已登记")
    entry = (f'  <jsplugin name="{NAME}" type="et" version="{VERSION}" '
             f'url="http://127.0.0.1:9/{FOLDER}.7z"/>\n').encode()
    before, end, after = original.rpartition(b"</jsplugins>")
    if not end:
        raise ValueError("需要带结束标签的 UTF-8 jsplugins.xml")
    result = before + entry + end + after
    if len(ET.fromstring(result)) != len(root) + 1:
        raise ValueError("无法追加登记")
    return result


def replace(path, expected, new):
    with tempfile.TemporaryDirectory(dir=path.parent) as tmp:
        stage = Path(tmp) / "registry"
        stage.write_bytes(new)
        shutil.copymode(path, stage)
        if path.read_bytes() != expected:
            raise ValueError("登记文件已变化，停止覆盖")
        stage.replace(path)


def run(action, base=BASE):
    xml = base / "jsplugins.xml"
    backup = base / ("." + FOLDER + ".backup")
    dest = base / FOLDER
    if any(p.is_symlink() for p in (xml, backup, dest)):
        raise ValueError("目标是符号链接，停止操作")
    current = xml.read_bytes()
    if action == "install":
        new = register(current)
        if dest.exists() or backup.exists():
            raise ValueError("已存在安装目录或备份，请先检查")
        with tempfile.TemporaryDirectory(dir=base) as tmp:
            staged = Path(tmp) / FOLDER
            for name in FILES:
                (staged / name).parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(SOURCE / name, staged / name)
            backup.mkdir(mode=0o700)
            try:
                (backup / xml.name).write_bytes(current)
                staged.rename(dest)
                try:
                    replace(xml, current, new)
                except Exception:
                    dest.rename(staged)
                    raise
            except Exception:
                if not dest.exists():
                    (backup / xml.name).unlink(missing_ok=True)
                    backup.rmdir()
                raise
        print("已登记，原配置备份在", backup)
    elif action == "restore":
        original = (backup / xml.name).read_bytes()
        if current != register(original):
            raise ValueError("登记文件有其他变化，保留备份，请人工核对")
        if (backup / FOLDER).exists():
            raise ValueError("备份目录已包含测试副本，请人工核对")
        replace(xml, current, original)
        if dest.exists():
            dest.rename(backup / FOLDER)
        archive = Path(tempfile.mkdtemp(prefix=".wps-table-restored-", dir=base))
        backup.rename(archive / "backup")
        print("已恢复原登记，备份和测试副本保存在", archive)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=("install", "restore"))
    try:
        run(parser.parse_args().action)
    except (OSError, ValueError, ET.ParseError) as exc:
        parser.exit(1, str(exc) + "\n")
