#!/bin/zsh
# 打双端离线包：
#   dist/offline/wpstableassistant_<版本>/ 与 dist/offline/jsplugins.xml
#   dist/release/wpstableassistant-<版本>-mac.zip
#   dist/release/wpstableassistant-<版本>-windows.zip
# 用法：
#   tools/build_offline.sh 0.4.0
set -eu
ROOT=${0:A:h:h}
VERSION=${1:?用法：tools/build_offline.sh 版本号}
DIST="$ROOT/dist"
if ! [[ "$VERSION" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]]; then
  print -u2 "版本号格式应为 主版本.次版本.修订号，例如 0.4.0"
  exit 1
fi

xmllint --noout "$ROOT/addin/ribbon.xml"
REQUIRED=(
  index.html ribbon.xml
  js/input.js js/match.js js/names.js js/pinyin.js js/ribbon.js js/floating.js js/samples.js
  js/merge.js js/clean.js js/reconcile.js
  ui/bridge.js ui/dialog.css ui/dock.html ui/dock.js ui/dock.css ui/base.css ui/match.css ui/match-columns.js ui/match.html ui/match.js
  ui/names.css ui/names.html ui/names.js
  ui/merge.css ui/merge.html ui/merge.js
  ui/clean.css ui/clean.html ui/clean.js
  ui/reconcile.css ui/reconcile.html ui/reconcile.js
  ui/workflow.css ui/workflow.html ui/workflow.js
  ui/panel.css ui/panel.html ui/panel.js
  images/names.png images/match.png images/merge.png images/clean.png images/reconcile.png
  images/panel.png images/guide.png images/inspect.png images/info.png
)
for rel in $REQUIRED; do
  [[ -f "$ROOT/addin/$rel" ]] || { print -u2 "缺少前端文件：addin/$rel"; exit 1; }
done

OUT="$DIST/offline"
PKG="$OUT/wpstableassistant_$VERSION"
mkdir -p "$OUT" "$DIST/release"
rsync -a --delete --exclude ".*" "$ROOT/addin/" "$PKG/"

# 仅替换离线副本，源码预览和临时登记保持“开发版”。
python3 -I - "$PKG" "$VERSION" <<'PY'
from pathlib import Path
import sys

package = Path(sys.argv[1])
for name, marker in (("ribbon.xml", 'id="staVersion" label="关于 开发版"'),
                     ("ui/panel.html", 'id="assistantVersion">开发版<')):
    path = package / name
    source = path.read_text(encoding="utf-8")
    if source.count(marker) != 1:
        sys.exit(f"{name} 缺少唯一的版本标记，请检查版本显示位置")
    path.write_text(source.replace(marker, marker.replace("开发版", "v" + sys.argv[2])), encoding="utf-8")
PY
xmllint --noout "$PKG/ribbon.xml"

cat > "$OUT/jsplugins.xml" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<jsplugins>
  <jsplugin name="wpstableassistant" type="et" url="http://127.0.0.1:9/wpstableassistant_$VERSION.7z" version="$VERSION"/>
</jsplugins>
EOF

# 打 zip：文件名标记为 UTF-8，Windows 资源管理器解压中文文件名才不乱码
make_zip() {
  python3 -I - "$1" <<'PY'
import os, sys, zipfile
src = sys.argv[1]
base = os.path.dirname(src)
with zipfile.ZipFile(src + ".zip", "w", zipfile.ZIP_DEFLATED) as z:
    for d, dirs, files in os.walk(src):
        dirs[:] = sorted(x for x in dirs if not x.startswith("."))
        z.write(d, os.path.relpath(d, base))
        for f in sorted(files):
            if not f.startswith("."):
                z.write(os.path.join(d, f), os.path.relpath(os.path.join(d, f), base))
PY
}

MAC="$DIST/release/wpstableassistant-$VERSION-mac"
rm -rf "$MAC" "$MAC.zip"
mkdir -p "$MAC"
cp -R "$PKG" "$MAC/"
cp "$ROOT"/tools/installer/*-mac.command "$MAC/"
chmod +x "$MAC"/*.command
perl -0pe 's/【Windows】.*?(?=【)//s' "$ROOT/tools/installer/安装说明.txt" > "$MAC/安装说明.txt"
make_zip "$MAC"

WIN="$DIST/release/wpstableassistant-$VERSION-windows"
rm -rf "$WIN" "$WIN.zip"
mkdir -p "$WIN"
cp -R "$PKG" "$WIN/"
cp "$ROOT"/tools/installer/{install-windows.bat,install-windows.ps1,uninstall-windows.bat} "$WIN/"
perl -0pe 's/【Mac】.*?(?=【)//s; s/\r?\n/\r\n/g' "$ROOT/tools/installer/安装说明.txt" > "$WIN/安装说明.txt"
make_zip "$WIN"

echo "已生成离线包："
echo "  $MAC.zip"
echo "  $WIN.zip"
shasum -a 256 "$MAC.zip" "$WIN.zip"
