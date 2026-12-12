# 表格助手 —— Windows 版 WPS 表格（ET）安装脚本
# 用法：双击 install-windows.bat（卸载请双击 uninstall-windows.bat）。
#
# 离线安装方式（不需要后台程序）：把 wpstableassistant_<版本> 复制到 jsaddons，
# 并在 publish.xml 中登记 <jsplugin name="wpstableassistant" type="et" url="wpstableassistant_<版本>" version enable="enable_dev" install="null" customDomain=""/>。
# 只改动名为 wpstableassistant 的条目，其他加载项原样保留；改动前把登记文件备份到 jsaddons\.wpstableassistant-backup\。
#
# 兼容性：
# - 仅使用 PowerShell 2.0 语法（Windows 7 及以上兼容）。
# - 本文件须保存为带 BOM 的 UTF-8 + CRLF，避免 Windows PowerShell 5.1 中文乱码。
# 测试用环境变量：STA_JSADDONS 指定 jsaddons 目录，STA_APPDIR 指定本地版本记录目录。
param([switch]$Uninstall)
$ErrorActionPreference = 'Stop'
$Name = 'wpstableassistant'
if ($env:STA_HERE) { $Here = $env:STA_HERE.TrimEnd('\') }
else { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$Utf8 = New-Object System.Text.UTF8Encoding($false)
$Test = [bool]$env:STA_JSADDONS

function Ok($msg) { Write-Host "√ $msg" -ForegroundColor Green }
function Warn($msg) { Write-Host "! $msg" -ForegroundColor Yellow }
function Fail($msg) { Write-Host "× $msg" -ForegroundColor Red; exit 1 }
function SubDirs($path, $like) {
  @(Get-ChildItem -LiteralPath $path -ErrorAction SilentlyContinue | Where-Object { $_.PSIsContainer -and $_.Name -like $like })
}

# 改登记文件：删除名为 wpstableassistant 的所有条目；给了 $Entry 时再加上它
function Edit-Registry([string]$Path, [string]$Entry) {
  if (Test-Path -LiteralPath $Path) { $text = [IO.File]::ReadAllText($Path, $Utf8) }
  else { $text = "<?xml version=`"1.0`" encoding=`"UTF-8`"?>`r`n<jsplugins>`r`n</jsplugins>`r`n" }
  if ($text.IndexOf('</jsplugins>') -lt 0) { throw "$Path 的格式不认识，没有修改" }
  $pattern = '[ \t]*<jsplugin(online)?\b[^>]*\bname="' + $Name + '"[^>]*?(/>|>[\s\S]*?</jsplugin(online)?>)[ \t]*\r?\n?'
  $text = [regex]::Replace($text, $pattern, '')
  if ($Entry) {
    $idx = $text.IndexOf('</jsplugins>')
    $text = $text.Substring(0, $idx) + "  $Entry`r`n" + $text.Substring($idx)
  }
  [IO.File]::WriteAllText($Path, $text, $Utf8)
}

# 查找 et.exe 或 wps.exe 路径（用于原本开着 WPS 时，安装完成后自动重新打开）
function Find-WpsExe {
  foreach ($k in 'HKCU:\Software\Kingsoft\Office\6.0\Common', 'HKLM:\SOFTWARE\Kingsoft\Office\6.0\Common', 'HKLM:\SOFTWARE\WOW6432Node\Kingsoft\Office\6.0\Common') {
    if (-not (Test-Path $k)) { continue }
    $root = (Get-ItemProperty $k).InstallRoot
    if (-not $root) { continue }
    foreach ($rel in 'office6\et.exe', 'office6\wps.exe') {
      $exe = Join-Path $root $rel
      if (Test-Path -LiteralPath $exe) { return $exe }
    }
  }
  return ''
}

if ($Uninstall) { Write-Host '== 表格助手：卸载' } else { Write-Host '== 表格助手：安装' }

# ---------- 安装包 ----------
if (-not $Uninstall) {
  $pkgs = @(SubDirs $Here "${Name}_*")
  if ($pkgs.Count -ne 1) { Fail "安装包不完整：应当和本脚本放在一起的 ${Name}_<版本> 文件夹找不到（或有多个）。请先把压缩包完整解压（不要直接在压缩包里双击）。" }
  $Pkg = $pkgs[0]
  $Version = $Pkg.Name.Substring($Name.Length + 1)
}

# ---------- WPS 的加载项目录、本地记录目录 ----------
if ($Test) { $JS = $env:STA_JSADDONS }
else {
  $wpsData = Join-Path $env:APPDATA 'kingsoft\wps'
  if (-not (Test-Path -LiteralPath $wpsData)) { Fail '没有找到 WPS 的数据目录。请先安装 WPS，打开一次后再运行本脚本。' }
  $JS = Join-Path $wpsData 'jsaddons'
}
if ($env:STA_APPDIR) { $App = $env:STA_APPDIR } else { $App = Join-Path $env:LOCALAPPDATA $Name }

# ---------- 提前检测已有版本 ----------
$OldVersion = ''
$verFile = Join-Path $App 'version.txt'
if (Test-Path -LiteralPath $verFile) { $OldVersion = ([IO.File]::ReadAllText($verFile)).Trim() }
$legacyInit = @(SubDirs $JS "${Name}_*")
if (-not $OldVersion -and $legacyInit.Count) { $OldVersion = $legacyInit[0].Name.Substring($Name.Length + 1) }
if (-not $Uninstall -and $OldVersion) {
  if ($OldVersion -eq $Version) {
    Write-Host "检测到已安装 $Version，将直接覆盖重新安装（无需先卸载）。"
  } else {
    Write-Host "检测到已安装 $OldVersion，将直接覆盖升级到 $Version（无需先卸载）。"
  }
}

# ---------- 询问并关闭 WPS ----------
$WpsProcs = 'wps', 'et', 'wpp', 'wpspdf', 'wpsoffice'
$WpsWasRunning = $false
$WpsClosedByScript = $false
if (-not $Test) {
  while (($procs = @(Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue)).Count) {
    $withWin = @($procs | Where-Object { $_.MainWindowHandle -ne 0 })
    $names = (@($procs | ForEach-Object { $_.ProcessName + '.exe' } | Sort-Object -Unique)) -join '、'
    if ($withWin.Count) {
      $WpsWasRunning = $true
      Warn "检测到 WPS 正在运行（$names），需要先关闭 WPS 才能继续。"
      Write-Host '  直接按回车 或 输入 Y：自动关闭 WPS（有未保存的工作簿会先提示保存）'
      Write-Host '  输入 F 再按回车：强制结束 WPS（未保存的工作簿会丢失）'
      Write-Host '  输入 N 再按回车：取消并退出'
      $ans = Read-Host
      if ($ans -match '^\s*[nN]') {
        Write-Host '已取消。请保存工作簿并关闭 WPS 后再运行本脚本。'
        exit 0
      } elseif ($ans -match '^\s*[fF]') {
        for ($try = 0; $try -lt 5; $try++) {
          Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
          Start-Sleep -Seconds 1
          if (-not @(Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue).Count) { break }
        }
        $WpsClosedByScript = $true
      } else {
        Write-Host '正在请求关闭 WPS 窗口（如有未保存工作簿，请在弹出的窗口中保存）……'
        foreach ($p in $withWin) { try { [void]$p.CloseMainWindow() } catch { } }
        for ($w = 0; $w -lt 15; $w++) {
          Start-Sleep -Seconds 1
          $leftWin = @(Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })
          if (-not $leftWin.Count) { break }
        }
        $leftWin = @(Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })
        if (-not $leftWin.Count) {
          for ($try = 0; $try -lt 5; $try++) {
            $bg = @(Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 })
            if (-not $bg.Count) { break }
            $bg | Stop-Process -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 1
          }
          $WpsClosedByScript = $true
        } else {
          Warn 'WPS 窗口还没有全部关闭（可能正在等待保存工作簿，或点了取消）。'
        }
      }
    } else {
      Warn "WPS 窗口已关闭，但仍在后台运行（$names），需要先结束后台进程才能继续。"
      Write-Host '  直接按回车 或 输入 Y：自动结束后台进程；输入 N：取消并退出'
      $ans = Read-Host
      if ($ans -match '^\s*[nN]') { Write-Host '已取消。'; exit 0 }
      for ($try = 0; $try -lt 5; $try++) {
        Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 1
        if (-not @(Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue).Count) { break }
      }
      $WpsClosedByScript = $true
    }
  }
  if ($WpsClosedByScript) { Ok '已关闭 WPS' }
}

# ---------- 备份登记文件 ----------
New-Item -ItemType Directory -Force -Path $JS | Out-Null
$Backup = Join-Path $JS ('.wpstableassistant-backup\' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Force -Path $Backup | Out-Null
foreach ($f in 'jsplugins.xml', 'publish.xml') {
  $p = Join-Path $JS $f
  if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination $Backup }
}

# ---------- 安装 / 卸载 ----------
try {
  $legacy = @(SubDirs $JS "${Name}_*")
  if (-not $OldVersion -and $legacy.Count) { $OldVersion = $legacy[0].Name.Substring($Name.Length + 1) }
  foreach ($d in $legacy) { Remove-Item -LiteralPath $d.FullName -Recurse -Force }
  $plugins = Join-Path $JS 'jsplugins.xml'
  if (Test-Path -LiteralPath $plugins) { Edit-Registry $plugins '' }
  $publish = Join-Path $JS 'publish.xml'
  if (Test-Path -LiteralPath $publish) { Edit-Registry $publish '' }

  if ($Uninstall) {
    if (Test-Path -LiteralPath $App) { Remove-Item -LiteralPath $App -Recurse -Force -ErrorAction SilentlyContinue }
    Ok '已卸载表格助手。'
  } else {
    $dest = Join-Path $JS "${Name}_$Version"
    Copy-Item -LiteralPath $Pkg.FullName -Destination $dest -Recurse
    if (-not (Test-Path -LiteralPath (Join-Path $dest 'ribbon.xml'))) { throw '安装后检查失败：找不到加载项文件' }
    Edit-Registry $publish "<jsplugin name=`"$Name`" type=`"et`" url=`"${Name}_$Version`" version=`"$Version`" enable=`"enable_dev`" install=`"null`" customDomain=`"`"/>"
    New-Item -ItemType Directory -Force -Path $App | Out-Null
    [IO.File]::WriteAllText($verFile, $Version, $Utf8)
    if (-not $OldVersion) { Ok "已安装 $Version（离线方式，不需要后台程序）" }
    elseif ($OldVersion -eq $Version) { Ok "已重新安装 $Version（离线方式，不需要后台程序）" }
    else { Ok "已从 $OldVersion 升级到 $Version（离线方式，不需要后台程序）" }
    Write-Host "  位置：$dest"
  }
} catch {
  Fail ("$($_.Exception.Message)（登记文件已备份在 $Backup）")
}
Write-Host "  登记文件的备份：$Backup"

# 改完登记后再清理一次无窗口 WPS 后台进程，避免重新打开时沿用旧进程
if (-not $Test) {
  for ($try = 0; $try -lt 5; $try++) {
    $bg = @(Get-Process -Name $WpsProcs -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 })
    if (-not $bg.Count) { break }
    $bg | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
  }
}

if (-not $Uninstall) {
  Write-Host ''
  $reopened = $false
  if (-not $Test -and $WpsWasRunning) {
    $wpsExe = Find-WpsExe
    if ($wpsExe) {
      try {
        Start-Process -FilePath $wpsExe
        $reopened = $true
        Ok '已重新打开 WPS，打开任意表格后可在顶部看到“表格助手”选项卡'
      } catch { }
    }
  }
  if (-not $reopened) {
    Ok '打开 WPS 表格，任意打开一份表格后可在顶部看到“表格助手”选项卡'
  }
}
