#!/bin/bash
# 妙笔 Keynib · Mac 一键安装
# 用法：在"终端"中运行
#   curl -fsSL https://hqgu.github.io/keynib/install-mac.sh | bash
# 卸载：
#   curl -fsSL https://hqgu.github.io/keynib/install-mac.sh | bash -s -- --uninstall
#
# 做的事：把加载项清单（几 KB 的 XML）放进 PowerPoint / Word / Excel 各自的加载项文件夹。
# 不需要管理员权限，不安装任何程序。面板本身是托管在 GitHub Pages 上的网页。

set -u
# 注意：变量后紧跟中文时必须写成 ${var}。macOS 自带的 bash 3.2 在 UTF-8 下会把全角字符当作变量名的一部分（set -u 时直接报错退出）
MANIFEST_URL="https://hqgu.github.io/keynib/manifest.xml"
FILE="keynib.manifest.xml"
APPS=("Powerpoint" "Word" "Excel")
NAMES=("PowerPoint" "Word" "Excel")

if [[ "${1:-}" == "--uninstall" ]]; then
  for app in "${APPS[@]}"; do
    rm -f "$HOME/Library/Containers/com.microsoft.$app/Data/Documents/wef/$FILE" 2>/dev/null
  done
  echo "已卸载妙笔 Keynib。请完全退出（⌘Q）并重新打开 Office。"
  echo "Keynib uninstalled. Quit (⌘Q) and reopen Office."
  exit 0
fi

TMP="$(mktemp)"
if ! curl -fsSL "$MANIFEST_URL" -o "$TMP"; then
  echo "下载清单失败，请检查网络后重试。/ Failed to download the manifest."
  exit 1
fi

ok=()
fail=()
for i in "${!APPS[@]}"; do
  app="${APPS[$i]}"
  container="$HOME/Library/Containers/com.microsoft.$app"
  if [[ ! -d "$container" ]]; then
    continue # 没装这个程序（或从未打开过）
  fi
  dir="$container/Data/Documents/wef"
  # chmod 644：mktemp 建的临时文件是 600，复制时会带过去；与 Office 自带清单保持一致
  if mkdir -p "$dir" 2>/dev/null && cp "$TMP" "$dir/$FILE" 2>/dev/null && chmod 644 "$dir/$FILE" 2>/dev/null; then
    ok+=("${NAMES[$i]}")
  else
    fail+=("${NAMES[$i]}|$dir")
  fi
done

if ((${#ok[@]})); then
  echo "✓ 已安装到：${ok[*]}"
  echo "  请完全退出（⌘Q）并重新打开这些程序，在「开始」选项卡点击「妙笔助手」。"
  echo "  Installed. Quit (⌘Q) and reopen Office, then click Keynib on the Home tab."
fi

if ((${#fail[@]})); then
  echo ""
  echo "⚠ macOS 隐私保护拦住了写入（终端无权访问这些程序的数据文件夹）。两种办法任选其一："
  echo "  macOS privacy protection blocked access. Choose one:"
  echo ""
  echo "  【办法一·最省事】给「终端」开通「完全磁盘访问权限」，退出终端（⌘Q）重开后再运行一次本命令，全部自动安装。"
  echo "  [Option 1] Grant Terminal Full Disk Access, quit (⌘Q) and reopen Terminal, then run this command again."
  echo "  （已为你打开设置页面 / Settings page opened）"
  open "x-apple.systempreferences:com.apple.preference.security?Privacy_AllFiles" 2>/dev/null
  echo ""
  echo "  【办法二·手动拖入，约 30 秒】/ [Option 2] Drag the file in manually:"
  # 放在系统临时目录（"下载""桌面"等可能同样受隐私保护，终端无权写入）
  DRAG_DIR="$(mktemp -d)"
  cp "$TMP" "${DRAG_DIR}/${FILE}" && chmod 644 "${DRAG_DIR}/${FILE}"
  open -R "${DRAG_DIR}/${FILE}"
  for item in "${fail[@]}"; do
    name="${item%%|*}"
    dir="${item#*|}"
    echo "  - ${name}：把弹出的 Finder 窗口里的 ${FILE} 按住 ⌥（Option）拖进 ${name} 的文件夹"
    echo "    ${name}: Option-drag ${FILE} into the ${name} folder that just opened"
    open "$dir" 2>/dev/null || echo "    （无法自动打开，请在 Finder 按 ⇧⌘G 前往：${dir}）"
  done
  echo "  拖完后完全退出（⌘Q）并重新打开这些程序。/ Then quit (⌘Q) and reopen them."
fi
rm -f "$TMP"

if ((${#ok[@]} == 0 && ${#fail[@]} == 0)); then
  echo "没有找到 PowerPoint / Word / Excel。请先安装并至少打开一次 Microsoft Office。"
  echo "No Office apps found. Install Microsoft Office and open it once first."
fi
