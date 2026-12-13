#!/bin/zsh
# 打双端离线包：
#   dist/offline/wpstableassistant_<版本>/ 与 dist/offline/jsplugins.xml
#   dist/release/wpstableassistant-<版本>-mac.zip
#   dist/release/wpstableassistant-<版本>-windows.zip
# 用法：
#   tools/build_offline.sh 0.3.5
set -eu
ROOT=${0:A:h:h}
VERSION=${1:?用法：tools/build_offline.sh 版本号}
DIST="$ROOT/dist"

xmllint --noout "$ROOT/addin/ribbon.xml"
REQUIRED=(
  index.html ribbon.xml
  js/input.js js/match.js js/names.js js/pinyin.js js/ribbon.js js/samples.js
  ui/bridge.js ui/dock.html ui/dock.js ui/dock.css ui/base.css ui/match.css ui/match.html ui/match.js
  ui/names.css ui/names.html ui/names.js
  ui/panel.css ui/panel.html ui/panel.js
  images/names.png images/match.png images/panel.png images/guide.png images/shield.png
)
for rel in $REQUIRED; do
  [[ -f "$ROOT/addin/$rel" ]] || { print -u2 "缺少前端文件：addin/$rel"; exit 1; }
done

OUT="$DIST/offline"
PKG="$OUT/wpstableassistant_$VERSION"
mkdir -p "$OUT" "$DIST/release"
rsync -a --delete --exclude ".*" "$ROOT/addin/" "$PKG/"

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
