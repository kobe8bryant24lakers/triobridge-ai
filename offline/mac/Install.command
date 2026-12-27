#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")"
# From the app itself (update.sh). It is still open, and opens again when this is done.
update=0; [ "${1:-}" != --update ] || update=1
apps="$HOME/Applications"
services="$HOME/Library/Services"
mkdir -p "$apps" "$services"
app="$apps/TrioBridge AI.app"
provider="$services/TrioBridge AI.service"
verify_bundle() {
  [ ! -e "$1" ] || [ "$(/usr/libexec/PlistBuddy -c 'Print CFBundleIdentifier' "$1/Contents/Info.plist")" = "$2" ]
}
verify_bundle "$app" ai.triobridge.workbench
verify_bundle "$provider" ai.triobridge.workbench.service
if [ ! -f TrioBridge.tar.xz ]; then
  echo '请先完整解压安装包，再双击其中的 Install.command。'; exit 1
fi
if [ "$update" = 0 ] && /usr/bin/pgrep -x 'TrioBridge AI' >/dev/null; then
  echo '请先关闭三桥 AI 工作台，再重新双击安装。'; exit 1
fi
stage=$(/usr/bin/mktemp -d "$apps/.triobridge-install.XXXXXX")
trap '/bin/rm -rf "$stage"' EXIT
echo '正在解压…'
if ! /usr/bin/tar -xJf TrioBridge.tar.xz -C "$stage"; then
  echo '安装包已损坏或不完整，请重新下载。'; exit 1
fi
# Without its suffix, macOS doesn't take the copy for an app of its own.
mv "$stage/TrioBridge AI.app" "$stage/app"
mv "$stage/TrioBridge AI.service" "$stage/service"
verify_bundle "$stage/app" ai.triobridge.workbench
verify_bundle "$stage/service" ai.triobridge.workbench.service
/usr/bin/codesign --verify --deep --strict "$stage/app"
/usr/bin/codesign --verify --strict "$stage/service"
moved_app=0; moved_service=0; installed_app=0; installed_service=0
rollback() {
  [ "$installed_service" = 0 ] || /bin/rm -rf "$provider"
  [ "$installed_app" = 0 ] || /bin/rm -rf "$app"
  [ "$moved_app" = 0 ] || mv "$stage/old-app" "$app"
  [ "$moved_service" = 0 ] || mv "$stage/old-service" "$provider"
}
trap 'rollback' ERR
# The entry's helper stays open between uses: the menu would keep reaching the old one.
/usr/bin/pkill -f '/TrioBridge AI.service/Contents/MacOS/TrioBridgeService$' || true
if [ -e "$app" ]; then mv "$app" "$stage/old-app"; moved_app=1; fi
if [ -e "$provider" ]; then mv "$provider" "$stage/old-service"; moved_service=1; fi
mv "$stage/app" "$app"; installed_app=1
mv "$stage/service" "$provider"; installed_service=1
lsregister='/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister'
"$lsregister" -f "$app"
"$lsregister" -f "$provider"
/System/Library/CoreServices/pbs -update
trap - ERR
if [ "$update" = 1 ]; then echo '独立窗口已更新。'; exit 0; fi
echo '安装完成。在 Word、Excel 或 PowerPoint 的应用菜单中选择“服务 → 打开三桥 AI”。'
echo '安装包未经 Apple 公证。首次使用时，如果 macOS 拦截服务入口或工作台，请打开“系统设置 → 隐私与安全性”，点“仍要打开”，再从服务菜单重试。'
echo '也可以直接打开“应用程序”文件夹（个人目录下）中的 TrioBridge AI，再选择正在使用的 Office 应用。'
echo '如需 Office 内嵌窗格，请另行运行 Enable-Embedded-Taskpane.command；该入口需要本机 HTTPS 证书和联网加载微软 Office.js。'
