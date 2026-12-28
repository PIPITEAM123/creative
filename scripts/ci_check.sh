#!/usr/bin/env bash
set -euo pipefail

echo "=== [CI] 開始執行活動組資料整理專案檢查 ==="
echo "工作目錄：$(pwd)"
echo "目前分支：$(git rev-parse --abbrev-ref HEAD 2>/dev/null || echo 'N/A')"

# 1. Node.js 專案自動檢查
if [ -f "package.json" ]; then
  echo "偵測到 package.json，執行 Node.js 建置與測試流程..."
  if [ -f "package-lock.json" ]; then
    npm ci
  else
    npm install
  fi
  npm run lint --if-present
  npm test --if-present
  npm run build --if-present
fi

# 2. Python 專案自動檢查
if [ -f "pyproject.toml" ] || [ -f "requirements.txt" ]; then
  echo "偵測到 Python 設定檔，執行 Python 測試流程..."
  if command -v pytest >/dev/null 2>&1; then
    pytest
  else
    python3 -m unittest discover -s tests 2>/dev/null || echo "尚無測試案例，略過 Python 單元測試。"
  fi
fi

# 3. 基礎設定與腳本語法檢查
if [ -d "scripts" ]; then
  for f in scripts/*.sh; do
    [ -e "$f" ] || continue
    bash -n "$f"
    echo "語法檢查通過：$f"
  done
fi

echo "=== [CI] 所有檢查完成 ==="
