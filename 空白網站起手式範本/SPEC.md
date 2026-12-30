# 空白網站開發與工程驗收規範（Starter Spec v1.0）

這份規範適用於所有靜態網站、工具型 Web App 與離線單檔 PWA 專案，目標是從第一天就維持可維護、安全、深淺色一致且可自動驗收的工程品質。

## 1. 標準專案目錄
```text
project-root/
├── SPEC.md                          # 本專案規格與驗收規範
├── src/
│   ├── index.template.html          # 語意化 HTML5 骨架（禁止重複 ID）
│   ├── styles.css                   # 語意化 Design Token + 3 階斷點 + 列印樣式
│   └── app.js                       # 事件委派、escJs、5 秒復原、儲存遷移、選配雲端同步
├── data/                            # 純資料檔（JSON / CSV），與 UI 程式碼分離
├── dist/                            # 建置後的發佈檔（GitHub Pages 部署目標）
├── build.py                         # 精簡組裝腳本（不寫前端程式碼字串）
├── qa_check.py                      # 自動化靜態＋Node.js 執行期煙霧測試閘門
└── .github/workflows/
    └── deploy-pages.yml             # 推送自動跑 QA 閘門，全綠才部署
```

## 2. 五大層面硬性標準（上線前必過）

### HTML 層
- 必備語意地標：`<header>`、`<nav>`、`<main>`（必要時加 `<aside>`、`<footer>`）。
- 全頁 **0 重複 `id`**：重複元件（下拉選單、工具列、卡片）一律用 `class`＋`ev.currentTarget.closest(...)`。
- 所有純圖示按鈕必加 `aria-label`；圖片優先採外部壓縮 WebP。

### CSS 層
- 全面使用語意化 Token（`--bg`、`--card`、`--surface-soft`、`--text`、`--muted`、`--border`、`--primary`、`--warn-*`、`--info-*`、`--ok-fg`、`--danger-fg`）。
- 集中管理 `z-index` 分層變數（`--z-sticky`、`--z-dropdown`、`--z-drawer`、`--z-modal`、`--z-toast`）。
- 統一三階 RWD 斷點：`<= 720px`（手機）、`721–1024px`（平板）、`>= 1025px`（桌機）。
- `!important` 嚴格限制僅用於 `@media print`、`prefers-reduced-motion`、`.hidden` 與唯讀保護。

### JavaScript 層
- 優先採用事件委派（`data-action` / `data-id`）；凡單引號內插字串一律使用 `escJs()`，禁止用 HTML-only `esc()`。
- 禁止在 JS 內聯 `style="..."` 硬寫 Hex 色碼，改用 `var(--...)` 確保深色模式正常。
- 所有刪除／清空操作皆接上 **5 秒復原（Undo）Toast**。
- 統一由 `schemaVersion`＋`runStorageMigration()` 清理過期 `localStorage` 鍵，且新增儲存鍵必須同步納入 `buildBackupPayload()` 與還原邏輯。

### UI / UX 層
- 手機端（`<= 720px`）可點擊元件最小高度 `40px–44px`，次要篩選收進抽屜避免壓縮首屏。
- 列表與彈窗加上 `overscroll-behavior: contain`，焦點環採 `:focus-visible`。
- 離線專案須明確提醒跨裝置不同步限制，或啟用內建 Supabase 零後端雲端同步（金鑰僅存本機）。

### Python 建置與 CI 層
- `build.py` 只做組裝與資料驗證，嚴禁把上千行 HTML／CSS／JS 寫進 Python 字串。
- GitHub Actions 部署前必跑 `python3 qa_check.py dist/index.html`，檢查 0 重複 ID、0 不安全轉義、0 外洩個資、Node.js 語法與執行期開機測試。
