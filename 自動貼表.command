#!/bin/zsh -l
# 雙擊執行：選資料夾 → 自動貼表。需要 Node.js（https://nodejs.org），第一次會自動安裝讀寫 Excel 的套件
cd "${0:A:h}" || exit 1
export PATH="$PATH:/opt/homebrew/bin:/usr/local/bin"
if ! command -v node >/dev/null; then echo "找不到 Node.js，請先到 https://nodejs.org 安裝"; exit 1; fi
if [[ ! -d node_modules/exceljs || ! -d node_modules/xlsx ]]; then
  echo "第一次使用，安裝套件中（需要網路）…"
  npm ci --no-audit --no-fund || { echo "套件安裝失敗，請確認網路後再試"; exit 1; }
fi
node auto-paste.js "$@"
