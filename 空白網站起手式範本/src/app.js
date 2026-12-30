(() => {
  "use strict";

  const STORAGE_KEY = "app_starter_items_v1";
  const SCHEMA_KEY = "app_starter_schema_ver";
  const SCHEMA_VER = 1;
  const THEME_KEY = "app_starter_theme";

  let items = [];
  let _toastTimer = null;
  let _toastUndoFn = null;

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"})[c]);
  }

  function escJs(s) {
    return String(s == null ? "" : s)
      .replace(/\\/g, "\\\\")
      .replace(/'/g, "\\'")
      .replace(/\r/g, "\\r")
      .replace(/\n/g, "\\n")
      .replace(/\u2028/g, "\\u2028")
      .replace(/\u2029/g, "\\u2029")
      .replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"})[c]);
  }

  function safeGet(k) {
    try { return localStorage.getItem(k); } catch (e) { console.warn("Storage read error:", e); return null; }
  }

  function safeSet(k, v) {
    try {
      localStorage.setItem(k, v);
      return true;
    } catch (e) {
      console.warn("Storage write error:", e);
      showToast("本機儲存空間不足，請立即匯出 JSON 備份！");
      return false;
    }
  }

  function runStorageMigration() {
    const cur = parseInt(safeGet(SCHEMA_KEY) || "0", 10) || 0;
    if (cur < SCHEMA_VER) {
      // Add legacy key pruning here on future schema upgrades
      safeSet(SCHEMA_KEY, String(SCHEMA_VER));
    }
  }

  function showToast(msg, undoFn) {
    const el = document.getElementById("toast");
    if (!el) return;
    if (_toastTimer) clearTimeout(_toastTimer);
    _toastUndoFn = typeof undoFn === "function" ? undoFn : null;
    if (_toastUndoFn) {
      el.innerHTML = `<span>${esc(msg)}</span><button type="button" class="toast-undo-btn" data-action="toast-undo">復原 (5s)</button>`;
    } else {
      el.textContent = msg;
    }
    el.classList.add("show");
    _toastTimer = setTimeout(() => {
      el.classList.remove("show");
      _toastUndoFn = null;
    }, _toastUndoFn ? 5200 : 2400);
  }

  function buildBackupPayload() {
    return {
      schemaVersion: SCHEMA_VER,
      exportedAt: new Date().toISOString(),
      items
    };
  }

  function saveState() {
    safeSet(STORAGE_KEY, JSON.stringify(items));
  }

  function loadState() {
    try {
      const raw = safeGet(STORAGE_KEY);
      const parsed = raw ? JSON.parse(raw) : null;
      items = Array.isArray(parsed) ? parsed : [
        { id: "item_1", title: "範例項目（已套用事件委派與 5 秒復原）", updatedAt: new Date().toISOString() }
      ];
    } catch (e) {
      console.warn("Failed to load state:", e);
      items = [];
    }
  }

  function render() {
    const listEl = document.getElementById("itemList");
    if (!listEl) return;
    if (!items.length) {
      listEl.innerHTML = `<div class="item-row"><span>目前尚無資料，點擊右上角「＋ 新增項目」開始。</span></div>`;
      return;
    }
    listEl.innerHTML = items.map(it => `
      <div class="item-row">
        <span>${esc(it.title)}</span>
        <button type="button" class="btn btn-danger" data-action="delete-item" data-id="${esc(it.id)}" aria-label="刪除項目">刪除</button>
      </div>
    `).join("");
  }

  // Centralized Event Delegation (Zero inline onclick handlers)
  document.addEventListener("click", (ev) => {
    const btn = ev.target && ev.target.closest ? ev.target.closest("[data-action]") : null;
    if (!btn) return;
    const action = btn.dataset.action;

    if (action === "toggle-theme") {
      const isDark = document.body.getAttribute("data-theme") === "dark";
      document.body.setAttribute("data-theme", isDark ? "light" : "dark");
      safeSet(THEME_KEY, isDark ? "light" : "dark");
      return;
    }
    if (action === "add-demo-item") {
      items.unshift({ id: "item_" + Date.now(), title: `新項目 #${items.length + 1}`, updatedAt: new Date().toISOString() });
      saveState();
      render();
      showToast("已新增項目");
      return;
    }
    if (action === "delete-item") {
      const id = btn.dataset.id;
      const idx = items.findIndex(x => x.id === id);
      if (idx < 0) return;
      const removed = items[idx];
      items.splice(idx, 1);
      saveState();
      render();
      showToast(`已刪除「${removed.title}」`, () => {
        items.splice(Math.min(idx, items.length), 0, removed);
        saveState();
        render();
        showToast("已復原項目");
      });
      return;
    }
    if (action === "toast-undo" && _toastUndoFn) {
      const fn = _toastUndoFn;
      _toastUndoFn = null;
      document.getElementById("toast")?.classList.remove("show");
      fn();
      return;
    }
    if (action === "export-backup") {
      const blob = new Blob([JSON.stringify(buildBackupPayload(), null, 2)], { type: "application/json;charset=utf-8" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = `backup_${new Date().toISOString().slice(0, 10)}.json`;
      a.click();
      showToast("已匯出完整 JSON 備份");
    }
  });

  // Boot
  if (safeGet(THEME_KEY) === "dark") document.body.setAttribute("data-theme", "dark");
  loadState();
  render();
  runStorageMigration();

  // Expose minimal hooks for QA smoke test
  window.__APP_QA__ = { esc, escJs, buildBackupPayload, runStorageMigration };
})();
