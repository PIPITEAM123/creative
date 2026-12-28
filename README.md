# 活動組資料整理 — Orca + GitLab CI/CD

本專案已配置適用於 **macOS 本機 Self-Hosted GitLab Runner** 的 Orca ADE CI/CD 流程。

## 檔案結構

- `.gitlab-ci.yml`：GitLab CI pipeline（`verify` 與 `test` 階段，自動建立與清理隔離 Orca worktree，MR pipeline 會自動綁定 `--gitlab-mr`）
- `scripts/ci_check.sh`：CI 實際執行的檢查腳本（自動偵測 Node.js / Python 專案並檢查 shell 腳本語法）
- `scripts/run_orca_local.sh`：本機終端機直接模擬整個 Orca CI 流程的驗證腳本

## 本機啟用步驟（MacBook Pro）

1. **確認 Orca CLI 與 jq 已就緒**：
   - 開啟 Orca 桌面應用程式，進入 **Settings → General → Orca CLI** 完成註冊。
   - 在終端機執行驗證：
     ```bash
     command -v orca && orca status --json
     brew install jq
     ```

2. **建立第一個 Git Commit（Orca 建立 worktree 前需要至少一個 commit）**：
   ```bash
   cd ~/Desktop/活動組資料整理
   git add .
   git commit -m "chore: init Orca GitLab CI/CD setup"
   ```

3. **本機先試跑一次 Orca CI 流程**：
   ```bash
   ./scripts/run_orca_local.sh
   ```

4. **註冊本機 GitLab Runner（macOS Shell Executor）**：
   ```bash
   brew install gitlab-runner
   gitlab-runner register
   # 註冊時 Executor 選擇 shell，Tags 填入：orca,macos
   brew services start gitlab-runner
   ```

5. **推送到 GitLab 觸發 Pipeline**：
   ```bash
   git remote add origin <您的 GitLab 專案 URL>
   git push -u origin main
   ```
