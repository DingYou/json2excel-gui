#!/bin/bash
set -euo pipefail

fail() { printf '错误：%s\n' "$*" >&2; exit 1; }

[[ $# -eq 2 || ( $# -eq 3 && $3 == --mcp-smoke ) ]] ||
  fail '用法：bash scripts/verify-macos-dmg.sh <DMG 路径> <macOS Rust target> [--mcp-smoke]'
case "$2" in
  aarch64-apple-darwin) arch=arm64; node_arch=arm64 ;;
  x86_64-apple-darwin) arch=x86_64; node_arch=x64 ;;
  *) fail "不支持目标 ${2}。" ;;
esac
dmg=$1
[[ $dmg = /* ]] || dmg="$PWD/$dmg"
[[ -f $dmg ]] || fail "未找到 DMG：${dmg}"

mount_point=$(mktemp -d "${TMPDIR:-/tmp}/json2excel-dmg.XXXXXX")
cleanup() {
  local status=$?
  trap '' HUP INT TERM
  # Removing an empty directory also handles attach failures before mounting.
  if [[ -d $mount_point ]] && ! rmdir "$mount_point" 2>/dev/null; then
    hdiutil detach "$mount_point" || hdiutil detach "$mount_point" -force ||
      fail "无法卸载 DMG：${mount_point}"
    if [[ -d $mount_point ]]; then
      rmdir "$mount_point" || exit 1
    fi
  fi
  exit "$status"
}
trap cleanup EXIT
trap 'exit 129' HUP
trap 'exit 130' INT
trap 'exit 143' TERM

hdiutil attach -readonly -nobrowse -noautoopen -mountpoint "$mount_point" "$dmg"

shopt -s nullglob
apps=("$mount_point"/*.app)
[[ ${#apps[@]} -eq 1 ]] || fail 'DMG 根目录须包含一个 .app。'
app=${apps[0]}
[[ -d $app && ! -L $app ]] || fail 'DMG 中的 .app 须为应用目录。'

codesign --verify --deep --strict --verbose=2 "$app"
signature=$(codesign -d --verbose=4 "$app" 2>&1)
grep -qx 'Signature=adhoc' <<< "$signature" || fail '应用须使用 ad hoc 签名。'
[[ $signature != *linker-signed* && -f $app/Contents/_CodeSignature/CodeResources ]] ||
  fail '应用缺少完整的 bundle 资源签名。'

executable=$(plutil -extract CFBundleExecutable raw -o - "$app/Contents/Info.plist")
[[ -n $executable && $executable != */* && -f $app/Contents/MacOS/$executable ]] ||
  fail '应用缺少有效的主可执行文件。'
actual_arch=$(lipo -archs "$app/Contents/MacOS/$executable")
[[ $actual_arch == "$arch" ]] || fail "应用架构为 ${actual_arch}，预期 ${arch}。"
mcp="$app/Contents/MacOS/json2excel-mcp"
[[ -f $mcp && -x $mcp && ! -L $mcp ]] || fail '应用缺少可执行的 json2excel-mcp。'
actual_mcp_arch=$(lipo -archs "$mcp")
[[ $actual_mcp_arch == "$arch" ]] || fail "MCP 架构为 ${actual_mcp_arch}，预期 ${arch}。"
if [[ ${3:-} == --mcp-smoke ]]; then
  node "$(dirname "${BASH_SOURCE[0]}")/verify-mcp-binary.cjs" "$mcp" "$node_arch"
fi
