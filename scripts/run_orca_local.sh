#!/usr/bin/env bash
set -euo pipefail

export PATH="/opt/homebrew/bin:/usr/local/bin:$HOME/.local/bin:$PATH"
PROJECT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
WORKTREE_NAME="local-ci-$(date +%Y%m%d-%H%M%S)"
WT_ID=""

if [ -n "${ORCA_CLI_COMMAND:-}" ]; then
  ORCA="$ORCA_CLI_COMMAND"
elif command -v orca >/dev/null 2>&1; then
  ORCA="$(command -v orca)"
else
  echo "找不到 orca CLI。請先開啟 Orca 桌面版並到 Settings -> General -> Orca CLI 完成註冊。"
  exit 1
fi

if ! command -v jq >/dev/null 2>&1; then
  echo "找不到 jq，請先執行：brew install jq"
  exit 1
fi

cleanup() {
  if [ -n "$WT_ID" ]; then
    echo "清理暫存 worktree ($WT_ID)..."
    "$ORCA" worktree rm --worktree "id:${WT_ID}" --force --json >/dev/null 2>&1 || true
  fi
}
trap cleanup EXIT

echo "1. 檢查 Orca runtime 狀態..."
"$ORCA" status --json >/dev/null

echo "2. 確認專案已加入 Orca：$PROJECT_DIR"
"$ORCA" repo add --path "$PROJECT_DIR" >/dev/null 2>&1 || true
REPO_ID=$("$ORCA" repo list --json | jq -r --arg p "$PROJECT_DIR" '
  (.result // .)[]? | select(.path == $p) | .id
' | head -n 1)

if [ -z "$REPO_ID" ] || [ "$REPO_ID" = "null" ]; then
  echo "無法取得 Orca repo ID，請先在 Orca 桌面版加入此資料夾，或確認已建立第一個 git commit。"
  exit 1
fi

echo "3. 建立隔離 worktree：$WORKTREE_NAME"
WT_JSON=$("$ORCA" worktree create --repo "id:${REPO_ID}" --name "$WORKTREE_NAME" --json)
WT_ID=$(echo "$WT_JSON" | jq -r '.result.id // .id')

echo "4. 在 Orca worktree 終端執行 scripts/ci_check.sh..."
"$ORCA" terminal create --worktree "id:${WT_ID}" --command "bash scripts/ci_check.sh" --json >/dev/null
"$ORCA" terminal wait --for tui-idle --timeout-ms 180000 --json >/dev/null
"$ORCA" terminal read --json

echo "本機 Orca CI 流程執行完成。"
