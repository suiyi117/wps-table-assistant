#!/bin/zsh
# 表格助手 —— Mac 版 WPS 表格（ET）安装脚本
# 用法：双击运行（卸载请双击 uninstall-mac.command）。
# 如果双击后提示“无法打开”或“无法验证开发者”：按住 Control 点按本文件（或右键）→ 打开 → 打开；
# 仍不行时打开「终端」，输入 zsh 和一个空格，把本文件拖进窗口，按回车。
#
# 做的事：退出 WPS → 把 wpstableassistant_<版本> 目录放进 WPS 的 jsaddons 目录 → 在 jsplugins.xml 中登记（type="et"）→ 重新打开 WPS。
# 只改动名为 wpstableassistant 的条目，其他加载项原样保留；改动前把登记文件备份到 jsaddons/.wpstableassistant-backup/。
set -u
HERE=${0:A:h}
NAME=wpstableassistant
WPS_ID=com.kingsoft.wpsoffice.mac
MODE=install
[[ ${1:-} == --uninstall ]] && MODE=uninstall

pause() { [[ -t 0 ]] && { print; read -sk1 "?按任意键关闭窗口……"; print; }; return 0; }
fail() { print -r -- "✗ $*"; pause; exit 1; }
ok() { print -r -- "✓ $*"; }
warn() { print -r -- "! $*"; }

# 改登记文件：删除名为 wpstableassistant 的所有条目；给了版本号时再登记离线条目（type="et"）。用系统自带的 JavaScript，不依赖 Python
registry() { # 文件 [版本]
  osascript -l JavaScript - "$1" "$NAME" "${2:-}" <<'EOF'
ObjC.import("Foundation");
function run(argv) {
  var path = argv[0], name = argv[1], version = argv[2];
  var fm = $.NSFileManager.defaultManager;
  var text = fm.fileExistsAtPath(path)
    ? ObjC.unwrap($.NSString.stringWithContentsOfFileEncodingError(path, $.NSUTF8StringEncoding, null))
    : '<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n</jsplugins>\n';
  if (text === undefined || text === null) throw new Error("读不了 " + path);
  if (text.indexOf("</jsplugins>") < 0) throw new Error(path + " 的格式不认识，没有修改");
  var re = new RegExp('[ \\t]*<jsplugin(online)?\\b[^>]*\\bname="' + name + '"[^>]*?(/>|>[\\s\\S]*?</jsplugin(online)?>)[ \\t]*\\r?\\n?', "g");
  text = text.replace(re, "");
  if (version) {
    var entry = '  <jsplugin name="' + name + '" type="et" version="' + version +
      '" url="http://127.0.0.1:9/' + name + '_' + version + '.7z"/>\n';
    text = text.replace("</jsplugins>", entry + "</jsplugins>");
  }
  if (!$(text).writeToFileAtomicallyEncodingError(path, true, $.NSUTF8StringEncoding, null) &&
      !$(text).writeToFileAtomicallyEncodingError(path, false, $.NSUTF8StringEncoding, null)) throw new Error("写不了 " + path);
  return "ok";
}
EOF
}

if [[ $MODE == install ]]; then
  pkgs=("$HERE"/${NAME}_*(N/))
  (( ${#pkgs} == 1 )) || fail "安装包不完整：应当和本脚本放在一起的 ${NAME}_<版本> 文件夹找不到（或有多个）。"
  PKG=${pkgs[1]}
  VERSION=${PKG:t}
  VERSION=${VERSION#${NAME}_}
fi

print "== 表格助手：$([[ $MODE == install ]] && print 安装 || print 卸载)"

# ---------- 找到 WPS 的加载项目录 ----------
CONTAINER=~/Library/Containers/$WPS_ID/Data/.kingsoft/wps
if [[ -n ${STA_JSADDONS:-} ]]; then
  JS=$STA_JSADDONS                  # 测试用：指定目录
elif [[ -d ~/Library/Containers/$WPS_ID ]]; then
  JS=$CONTAINER/jsaddons           # App Store 版及官网版（沙盒）
elif [[ -d ~/.kingsoft/wps ]]; then
  JS=~/.kingsoft/wps/jsaddons
else
  fail "没有找到 WPS 的数据目录。请先安装 WPS，打开一次后再运行本脚本。"
fi

# WPS 的数据目录受 macOS 保护，第一次访问时系统会询问
if [[ -z ${STA_JSADDONS:-} && $JS == $CONTAINER/* ]]; then
  print "检查 WPS 数据目录的访问权限（如果弹出“访问其他 App 的数据”，请点“允许”）……"
  granted=0
  for i in {1..60}; do
    if ls "$CONTAINER" >/dev/null 2>&1; then granted=1; break; fi
    sleep 1
  done
  (( granted )) || fail "「终端」不能访问 WPS 的数据目录。请打开 系统设置 → 隐私与安全性 → App 管理，允许「终端」，然后重新运行。"
fi

# ---------- 提前提示已有版本（直接覆盖升级，无需先卸载） ----------
OLD_VERSION=""
if [[ -d $JS ]]; then
  old_pkgs=("$JS"/${NAME}_*(N/))
  (( ${#old_pkgs} )) && OLD_VERSION=${${old_pkgs[1]:t}#${NAME}_}
fi
if [[ $MODE == install && -n $OLD_VERSION ]]; then
  if [[ $OLD_VERSION == $VERSION ]]; then
    print "检测到已安装 $VERSION，将直接覆盖重新安装（无需先卸载）。"
  else
    print "检测到已安装 $OLD_VERSION，将直接覆盖升级到 $VERSION（无需先卸载）。"
  fi
fi

# ---------- 询问并退出 WPS ----------
if [[ -z ${STA_JSADDONS:-} ]] && pgrep -x wpsoffice >/dev/null; then
  if [[ -t 0 ]]; then
    warn "检测到 WPS 正在运行，需要先关闭 WPS 才能继续（有未保存的表格会提示保存）。"
    print -n "是否现在自动关闭 WPS 并继续？[Y/n] "
    read -r ans
    if [[ $ans == [nN]* ]]; then
      print "已取消。请保存工作簿并退出 WPS 后再运行本脚本。"
      pause
      exit 0
    fi
  fi
  print "正在关闭 WPS……"
  osascript -e "tell application id \"$WPS_ID\" to quit" >/dev/null 2>&1
  wait_limit=60
  [[ -t 0 ]] && wait_limit=20
  for i in {1..$wait_limit}; do pgrep -x wpsoffice >/dev/null || break; sleep 1; done
  while pgrep -x wpsoffice >/dev/null; do
    if [[ ! -t 0 ]]; then
      fail "WPS 没有退出。请手动退出 WPS 后重新运行。"
    fi
    warn "WPS 还没有完全退出（可能正在等待保存工作簿，或后台仍有残留进程）。"
    print "  直接按回车：重新检查（若未保存请先在 WPS 中保存）"
    print "  输入 F 再按回车：强制结束 WPS（未保存的工作簿会丢失）"
    print "  输入 N 再按回车：取消并退出"
    read -r ans
    if [[ $ans == [nN]* ]]; then
      print "已取消。请保存工作簿并退出 WPS 后再运行本脚本。"
      pause
      exit 0
    elif [[ $ans == [fF]* ]]; then
      killall -9 wpsoffice >/dev/null 2>&1
      sleep 2
    else
      osascript -e "tell application id \"$WPS_ID\" to quit" >/dev/null 2>&1
      for i in {1..10}; do pgrep -x wpsoffice >/dev/null || break; sleep 1; done
    fi
  done
  ok "已关闭 WPS"
fi

# ---------- 备份登记文件 ----------
mkdir -p "$JS" || fail "无法创建 $JS"
BACKUP=$JS/.wpstableassistant-backup/$(date +%Y%m%d-%H%M%S)
mkdir -p "$BACKUP"
for f in jsplugins.xml publish.xml; do [[ -f $JS/$f ]] && cp -p "$JS/$f" "$BACKUP/"; done

# ---------- 安装 / 卸载 ----------
[[ -n $JS && -d $JS ]] || fail "加载项目录不可用：$JS"
old_pkgs=("$JS"/${NAME}_*(N/))
(( ${#old_pkgs} )) && [[ -z $OLD_VERSION ]] && OLD_VERSION=${${old_pkgs[1]:t}#${NAME}_}
for d in $old_pkgs; do
  [[ ${d:h} == $JS && ${d:t} == ${NAME}_* ]] && rm -rf -- "$d"
done
if [[ $MODE == install ]]; then
  cp -R "$PKG" "$JS/" || fail "复制加载项文件失败"
  registry "$JS/jsplugins.xml" "$VERSION" >/dev/null || fail "登记加载项失败（原文件已备份在 $BACKUP）"
  [[ -f $JS/publish.xml ]] && { registry "$JS/publish.xml" >/dev/null || fail "修改 publish.xml 失败（原文件已备份在 $BACKUP）"; }
  [[ -f $JS/${NAME}_$VERSION/ribbon.xml ]] || fail "安装后检查失败：找不到加载项文件"
  if [[ -z $OLD_VERSION ]]; then ok "已安装 $VERSION"
  elif [[ $OLD_VERSION == $VERSION ]]; then ok "已重新安装 $VERSION"
  else ok "已从 $OLD_VERSION 升级到 $VERSION"; fi
  print "  位置：$JS"
else
  [[ -f $JS/jsplugins.xml ]] && { registry "$JS/jsplugins.xml" >/dev/null || fail "修改 jsplugins.xml 失败"; }
  [[ -f $JS/publish.xml ]] && { registry "$JS/publish.xml" >/dev/null || fail "修改 publish.xml 失败"; }
  ok "已卸载表格助手。"
fi
print "  登记文件的备份：$BACKUP"

if [[ -z ${STA_JSADDONS:-} && $MODE == install ]]; then
  open -b $WPS_ID && ok "已打开 WPS，打开任意 WPS 表格后可在顶部看到“表格助手”选项卡"
fi
pause
exit 0
