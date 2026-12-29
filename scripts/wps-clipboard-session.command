#!/bin/bash
set -eu
cd "$(dirname "$0")"
printf '%s\n' 'AgentBuff Office · WPS 图文转换' \
  '启动后 10 分钟内，在 WPS 复制图文后直接切到所选浏览器，再按 ⌘V 或右键粘贴。' \
  '对这个浏览器的所有标签页生效。会替换剪贴板中的 HTML，可能影响 WPS 私有格式。' \
  '不上传内容，不安装后台服务。按 Control+C 提前结束。' \
  '' '1. Chrome    2. Edge    3. Safari    4. Firefox'
read -r -p '选择浏览器并回车，直接回车退出  ' choice || exit 0
case "$choice" in
  1) browser=chrome ;;
  2) browser=edge ;;
  3) browser=safari ;;
  4) browser=firefox ;;
  *) exit 0 ;;
esac
exec /usr/bin/swift ./wps-clipboard.swift --session "$browser"
