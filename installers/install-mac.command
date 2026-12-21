#!/bin/bash
set -e

WEF_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
TARGET="$WEF_DIR/word-live-translate.xml"
MANIFEST_URL="https://star-cr.github.io/word-live-translate-addin/manifest.xml"

echo "=========================================="
echo "  Word 实时双语同步翻译插件 - macOS 安装"
echo "=========================================="
echo ""

mkdir -p "$WEF_DIR"

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
if [ -f "$SCRIPT_DIR/../manifest.xml" ]; then
  cp "$SCRIPT_DIR/../manifest.xml" "$TARGET"
  echo "✓ 已从本地复制 manifest.xml"
elif [ -f "$SCRIPT_DIR/manifest.xml" ]; then
  cp "$SCRIPT_DIR/manifest.xml" "$TARGET"
  echo "✓ 已从当前目录复制 manifest.xml"
else
  echo "正在下载最新 manifest.xml ..."
  curl -fsSL "$MANIFEST_URL" -o "$TARGET"
  echo "✓ 下载完成"
fi

echo ""
echo "安装成功！文件已写入："
echo "  $TARGET"
echo ""
echo "接下来请："
echo "  1. 完全退出并重新打开 Microsoft Word；"
echo "  2. 新建文档后，在顶部「开始」选项卡右侧即可看到「实时翻译」按钮"
echo "     （如果未直接显示，请点「插入」->「加载项」->「我的加载项」->「实时双语同步翻译」）。"
echo ""
read -n 1 -s -r -p "按任意键关闭此窗口..."
echo ""
