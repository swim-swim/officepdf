#!/bin/bash
# ダブルクリックで OfficePDF を起動（Mac）
cd "$(dirname "$0")"
if command -v python3 >/dev/null 2>&1; then
  python3 officepdf.py "$@"
else
  echo "Python 3 が見つかりません。https://www.python.org/ からインストールしてください。"
  read -n 1 -s -r -p "何かキーを押すと閉じます"
fi
