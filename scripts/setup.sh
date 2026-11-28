#!/usr/bin/env bash
set -euo pipefail
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
echo "依赖安装将通过 pip 联网安装 python-docx 与 PyMuPDF。请确保用户已在 WorkBuddy 对话中明确授权。"
read -r -p "已获得用户明确授权并继续安装？(y/N) " answer
case "$answer" in
  y|Y) python3 "$SCRIPT_DIR/thesis_assistant.py" setup --yes ;;
  *) echo "已取消，未安装任何依赖。"; exit 4 ;;
esac
