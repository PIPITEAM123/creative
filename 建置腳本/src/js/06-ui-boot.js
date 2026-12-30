function toggleSidebarCollapse(forceState) {
  const next = typeof forceState === "boolean" ? forceState : !document.body.classList.contains("sidebar-collapsed");
  document.body.classList.toggle("sidebar-collapsed", next);
  safeSet("activity_sidebar_collapsed", next ? "1" : "0");
}

function toggleDarkMode(forceState) {
  const isDark = typeof forceState === "boolean" ? forceState : document.body.dataset.theme !== "dark";
  document.body.dataset.theme = isDark ? "dark" : "light";
  safeSet("activity_dark_mode", isDark ? "1" : "0");
  const metaTheme = document.getElementById("metaThemeColor");
  if (metaTheme) metaTheme.setAttribute("content", isDark ? "#0B1120" : "#1E6B68");
  const btn = document.getElementById("btnToggleDark");
  if (btn) {
    btn.innerHTML = isDark
      ? `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M4.93 19.07l1.41-1.41M17.66 6.34l1.41-1.41"/></svg> 明亮模式`
      : `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg> 深色`;
  }
}

function parseEventDateForCountdown(ev) {
  if (!ev) return null;
  const yr = parseInt(ev.year, 10) || new Date().getFullYear();
  const m = parseInt(ev.month, 10);
  const dStr = String(ev.dateText || ev.date || "");
  const iso = dStr.match(/(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) return new Date(parseInt(iso[1], 10), parseInt(iso[2], 10) - 1, parseInt(iso[3], 10));
  const md = dStr.match(/(\d{1,2})[/.-](\d{1,2})/);
  if (md) return new Date(yr, parseInt(md[1], 10) - 1, parseInt(md[2], 10));
  if (m >= 1 && m <= 12) return new Date(yr, m - 1, 15);
  return null;
}

function renderCountdownAlertBar() {
  const host = document.getElementById("countdownAlertHost");
  if (!host) return;
  if (_countdownDismissed) { host.innerHTML = ""; return; }

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const candidates = [];

  if (typeof calendarEvents !== "undefined" && Array.isArray(calendarEvents)) {
    calendarEvents.forEach(ev => {
      const dt = parseEventDateForCountdown(ev);
      if (!dt) return;
      const diff = Math.round((dt.getTime() - today.getTime()) / 86400000);
      if (diff >= 0 && diff <= 14) {
        candidates.push({ title: ev.title || "即將到來活動", diff, dateLabel: `${dt.getFullYear()}/${dt.getMonth()+1}/${dt.getDate()}` });
      }
    });
  }
  const activeProj = typeof getActiveProject === "function" ? getActiveProject() : null;
  if (activeProj && activeProj.archiveDate) {
    const dt = parseEventDateForCountdown({ date: activeProj.archiveDate });
    if (dt) {
      const diff = Math.round((dt.getTime() - today.getTime()) / 86400000);
      if (diff >= 0 && diff <= 14 && !candidates.some(c => c.title === activeProj.name)) {
        candidates.push({ title: activeProj.name, diff, dateLabel: activeProj.archiveDate });
      }
    }
  }
  candidates.sort((a, b) => a.diff - b.diff);
  if (!candidates.length) { host.innerHTML = ""; return; }

  const nextEv = candidates[0];
  const items = (activeProj && activeProj.items) ? activeProj.items.filter(x => x.status !== "淘汰") : [];
  const noHost = items.filter(x => !(x.host || "").trim()).length;
  const needReview = items.filter(x => x.status === "發想" || x.status === "退修" || !x.status).length;
  const tripItems = (typeof propTrip !== "undefined" && Array.isArray(propTrip.items)) ? propTrip.items : [];
  const tripNotPicked = tripItems.filter(x => !x.picked).length;
  const unsaved = parseInt(safeGet("activity_edits_since_backup") || "0", 10) || 0;

  host.innerHTML = `
    <div class="cd-alert-bar">
      <div class="cd-alert-top">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <span class="cd-badge">${nextEv.diff === 0 ? "就是今天！" : "倒數 " + nextEv.diff + " 天"}</span>
          <strong style="font-size:14px;">活動防漏儀表板：${esc(nextEv.title)}（${esc(nextEv.dateLabel)}）</strong>
        </div>
        <button type="button" class="reset-btn" style="padding:3px 9px;font-size:11.5px;" onclick="_countdownDismissed=true;renderCountdownAlertBar();">暫時隱藏</button>
      </div>
      <div class="cd-metrics">
        <button type="button" class="cd-chip ${noHost === 0 ? "ok" : ""}" onclick="switchHub('outdoor');switchTab('plan');">
          ${noHost === 0 ? "✓ 關主已全數到位" : "尚未配關主：" + noHost + " 關"}
        </button>
        <button type="button" class="cd-chip ${needReview === 0 ? "ok" : ""}" onclick="switchHub('outdoor');switchTab('plan');openFastReviewModal(0);">
          ${needReview === 0 ? "✓ 關卡全數定案" : "待審／退修：" + needReview + " 關"}
        </button>
        <button type="button" class="cd-chip ${tripNotPicked === 0 && tripItems.length > 0 ? "ok" : ""}" onclick="openPackingCheckModal();">
          ${tripItems.length === 0 ? "尚未建立出庫清單" : (tripNotPicked === 0 ? "✓ 出庫全數已領取" : "待領出庫道具：" + tripNotPicked + " 項")}
        </button>
        <button type="button" class="cd-chip ${unsaved < 5 ? "ok" : ""}" onclick="openSyncModal();">
          ${unsaved === 0 ? "✓ 已完成備份" : "未備份異動：" + unsaved + " 次"}
        </button>
      </div>
    </div>
  `;
}

// Keyboard shortcut '[' to toggle sidebar focus mode (ignored when typing in inputs/canvas)
if (typeof document !== "undefined" && document.addEventListener) {
  document.addEventListener("keydown", e => {
    if (e.key === "[" && !e.metaKey && !e.ctrlKey && !e.altKey) {
      const t = e.target;
      const typing = t && (t.tagName === "INPUT" || t.tagName === "TEXTAREA" || t.tagName === "SELECT" || t.isContentEditable);
      if (!typing) { e.preventDefault(); toggleSidebarCollapse(); }
    }
  });
}

// Restore saved Dark Mode & Sidebar Focus state + render 14-day countdown bar on boot
(() => {
  if (safeGet("activity_dark_mode") === "1") toggleDarkMode(true);
  if (safeGet("activity_sidebar_collapsed") === "1") toggleSidebarCollapse(true);
  renderCountdownAlertBar();
})();

/* === v34: Escape Room 5-Min Reset & 3-Tier Hints + Budget/Reimbursement + 1-Click Event Handbook === */
const ESCAPE_OPS_KEY = "activity_escape_ops_v1";
const PROJECT_BUDGETS_KEY = "activity_project_budgets_v1";

let escapeOpsData = (() => {
  try { const r = safeGet(ESCAPE_OPS_KEY); if (r) return JSON.parse(r) || {}; } catch (e) { console.warn("[activity-db]", e); }
  return {};
})();
let projectBudgets = (() => {
  try { const r = safeGet(PROJECT_BUDGETS_KEY); if (r) return JSON.parse(r) || {}; } catch (e) { console.warn("[activity-db]", e); }
  return {};
})();

function saveEscapeOpsData() {
  safeSet(ESCAPE_OPS_KEY, JSON.stringify(escapeOpsData));
  if (typeof markWorkspaceEdited === "function") markWorkspaceEdited();
}
function saveProjectBudgets() {
  safeSet(PROJECT_BUDGETS_KEY, JSON.stringify(projectBudgets));
  if (typeof markWorkspaceEdited === "function") markWorkspaceEdited();
}

/* --- 1. 密室逃脫「5 分鐘場復歸位清單＋三段式提示卡」 --- */
let _escOpsTab = "reset"; // reset | hints

function ensureEscapeOps(projId) {
  if (!escapeOpsData[projId]) {
    escapeOpsData[projId] = {
      resets: [
        { id: "er_r1", item: "大門四位數密碼鎖", setting: "歸零 0000（正解 0610）", location: "主入口鐵盒扣環", done: false },
        { id: "er_r2", item: "紫外光手電筒＋電池", setting: "確認開關關閉、電量充足", location: "書桌第二層抽屜左側", done: false },
        { id: "er_r3", item: "關鍵日記殘頁（3 張）", setting: "按頁碼夾回信封封口", location: "書架第三排聖經內頁", done: false }
      ],
      hints: [
        { id: "er_h1", puzzle: "第一關：書桌四碼密碼鎖", t1: "注意書桌上的日曆與牆上海報有沒有共同圈起來的日期。", t2: "把日記裡提到的月份與日期排成四位數字。", t3: "密碼是 0610，直接輸入即可開鎖。" },
        { id: "er_h2", puzzle: "第二關：隱藏螢光暗號", t1: "房間裡有些空白處在一般燈光下看不出來喔。", t2: "試著關掉主燈，用抽屜裡找到的手電筒照牆面。", t3: "用紫光燈照時鐘正下方，會出現英文字母 OPEN。" }
      ]
    };
    saveEscapeOpsData();
  }
  return escapeOpsData[projId];
}

function openEscapeOpsModal() {
  const proj = getActiveProject();
  const key = proj ? proj.id : "escape_default";
  ensureEscapeOps(key);
  renderEscapeOpsModal();
  document.getElementById("syncModal").classList.add("open");
}

function renderEscapeOpsModal() {
  const body = document.getElementById("syncModalBody");
  if (!body) return;
  const proj = getActiveProject();
  const key = proj ? proj.id : "escape_default";
  const data = ensureEscapeOps(key);
  const doneCnt = data.resets.filter(x => x.done).length;

  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>密室逃脫：5 分鐘場復歸位 ＆ 三段式提示卡</h2>
        <div style="font-size:12.5px;color:var(--muted);margin-top:2px;">專案：${esc(proj ? proj.name : "密室逃脫")}｜換場可快速重置勾選，方便下一組關主接手。</div>
      </div>
      <button type="button" class="close-btn" onclick="closeModal('syncModal')">✕</button>
    </div>

    <div class="v34-tabs">
      <button type="button" class="v34-tab ${_escOpsTab === "reset" ? "active" : ""}" onclick="_escOpsTab='reset';renderEscapeOpsModal();">5 分鐘場復歸位（${doneCnt}/${data.resets.length}）</button>
      <button type="button" class="v34-tab ${_escOpsTab === "hints" ? "active" : ""}" onclick="_escOpsTab='hints';renderEscapeOpsModal();">關主三段式提示卡（${data.hints.length} 題）</button>
    </div>

    ${_escOpsTab === "reset" ? `
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
        <span style="font-size:12.5px;font-weight:800;color:${doneCnt === data.resets.length && data.resets.length ? "#166534" : "#475569"};">
          ${doneCnt === data.resets.length && data.resets.length ? "✓ 全數道具與鎖頭已歸位，可迎接下一組！" : `尚餘 ${data.resets.length - doneCnt} 項待歸位`}
        </span>
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          <button type="button" class="reset-btn" onclick="resetAllEscapeChecks()">全部重置（迎接下一組）</button>
          <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 12px;font-size:12.5px;" onclick="addEscapeResetRow()">＋ 新增場復項目</button>
        </div>
      </div>
      <div style="max-height:52vh;overflow-y:auto;padding-right:4px;">
        <div style="display:grid;grid-template-columns:36px 1.2fr 1fr 1.2fr 32px;gap:7px;font-size:11.5px;font-weight:800;color:var(--muted);padding:0 10px 6px;">
          <span>歸位</span><span>道具／鎖頭名稱</span><span>初始密碼／狀態</span><span>正確藏放位置</span><span></span>
        </div>
        ${data.resets.map(r => `
          <div class="esc-reset-row ${r.done ? "done" : ""}">
            <input type="checkbox" style="width:18px;height:18px;cursor:pointer;accent-color:var(--primary);" ${r.done ? "checked" : ""} onchange="toggleEscapeReset('${escJs(r.id)}')" />
            <input type="text" value="${esc(r.item)}" placeholder="道具或鎖頭名稱" onchange="updateEscapeResetField('${escJs(r.id)}','item',this.value)" />
            <input type="text" value="${esc(r.setting)}" placeholder="歸零密碼／狀態" onchange="updateEscapeResetField('${escJs(r.id)}','setting',this.value)" />
            <input type="text" value="${esc(r.location)}" placeholder="藏放位置" onchange="updateEscapeResetField('${escJs(r.id)}','location',this.value)" />
            <button type="button" class="reset-btn" style="padding:4px 6px;color:var(--danger-fg);" onclick="deleteEscapeResetRow('${escJs(r.id)}')">✕</button>
          </div>
        `).join("")}
      </div>
    ` : `
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
        <span style="font-size:12px;color:var(--muted);">直給答案預設模糊防劇透，點擊即可顯示；直接輸入文字自動存檔。</span>
        <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 12px;font-size:12.5px;" onclick="addEscapeHintCard()">＋ 新增謎題提示卡</button>
      </div>
      <div style="max-height:52vh;overflow-y:auto;padding-right:4px;">
        ${data.hints.map(h => `
          <div class="hint-card">
            <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">
              <input type="text" style="flex:1;font-weight:800;font-size:14px;padding:5px 8px;border-radius:8px;border:1px solid #CBD5E1;" value="${esc(h.puzzle)}" onchange="updateEscapeHintField('${escJs(h.id)}','puzzle',this.value)" />
              <button type="button" class="reset-btn" style="color:var(--danger-fg);" onclick="deleteEscapeHintCard('${escJs(h.id)}')">刪除</button>
            </div>
            <div class="hint-tiers">
              <div class="hint-tier t1">
                <label>① 輕提示（方向引導）</label>
                <textarea onchange="updateEscapeHintField('${escJs(h.id)}','t1',this.value)">${esc(h.t1)}</textarea>
              </div>
              <div class="hint-tier t2">
                <label>② 中提示（關鍵線索）</label>
                <textarea onchange="updateEscapeHintField('${escJs(h.id)}','t2',this.value)">${esc(h.t2)}</textarea>
              </div>
              <div class="hint-tier t3">
                <label>③ 直給答案（點擊解除模糊）</label>
                <textarea class="spoiler-blur" onclick="this.classList.add('revealed')" onchange="updateEscapeHintField('${escJs(h.id)}','t3',this.value)">${esc(h.t3)}</textarea>
              </div>
            </div>
          </div>
        `).join("")}
      </div>
    `}
  `;
}

function toggleEscapeReset(id) {
  const key = getActiveProject() ? getActiveProject().id : "escape_default";
  const r = ensureEscapeOps(key).resets.find(x => x.id === id);
  if (!r) return;
  r.done = !r.done;
  saveEscapeOpsData();
  renderEscapeOpsModal();
}
function resetAllEscapeChecks() {
  const key = getActiveProject() ? getActiveProject().id : "escape_default";
  ensureEscapeOps(key).resets.forEach(r => { r.done = false; });
  saveEscapeOpsData();
  renderEscapeOpsModal();
  showToast("已全部重置場復勾選，準備迎接下一組！");
}
function addEscapeResetRow() {
  const key = getActiveProject() ? getActiveProject().id : "escape_default";
  ensureEscapeOps(key).resets.push({ id: "er_r_" + Date.now(), item: "", setting: "", location: "", done: false });
  saveEscapeOpsData();
  renderEscapeOpsModal();
}
function updateEscapeResetField(id, f, v) {
  const key = getActiveProject() ? getActiveProject().id : "escape_default";
  const r = ensureEscapeOps(key).resets.find(x => x.id === id);
  if (r) { r[f] = v; saveEscapeOpsData(); }
}
function deleteEscapeResetRow(id) {
  const key = getActiveProject() ? getActiveProject().id : "escape_default";
  const d = ensureEscapeOps(key);
  const idx = d.resets.findIndex(x => x.id === id);
  if (idx === -1) return;
  const rem = d.resets.splice(idx, 1)[0];
  saveEscapeOpsData();
  renderEscapeOpsModal();
  showToast("已刪除場復項目", () => { d.resets.splice(idx, 0, rem); saveEscapeOpsData(); renderEscapeOpsModal(); });
}
function addEscapeHintCard() {
  const key = getActiveProject() ? getActiveProject().id : "escape_default";
  ensureEscapeOps(key).hints.push({ id: "er_h_" + Date.now(), puzzle: "新謎題關卡", t1: "", t2: "", t3: "" });
  saveEscapeOpsData();
  renderEscapeOpsModal();
}
function updateEscapeHintField(id, f, v) {
  const key = getActiveProject() ? getActiveProject().id : "escape_default";
  const h = ensureEscapeOps(key).hints.find(x => x.id === id);
  if (h) { h[f] = v; saveEscapeOpsData(); }
}
function deleteEscapeHintCard(id) {
  const key = getActiveProject() ? getActiveProject().id : "escape_default";
  const d = ensureEscapeOps(key);
  const idx = d.hints.findIndex(x => x.id === id);
  if (idx === -1) return;
  const rem = d.hints.splice(idx, 1)[0];
  saveEscapeOpsData();
  renderEscapeOpsModal();
  showToast("已刪除提示卡", () => { d.hints.splice(idx, 0, rem); saveEscapeOpsData(); renderEscapeOpsModal(); });
}

/* --- 2. 輕量「預算與墊款報帳表」（教會核銷最後一哩路） --- */
function ensureProjectBudget(projId) {
  if (!projectBudgets[projId]) {
    projectBudgets[projId] = {
      cap: 15000,
      items: [
        { id: "bg_1", name: "水球／一次性耗材", cat: "消耗品", est: 1200, actual: 0, payer: "", hasReceipt: false, reimbursed: false },
        { id: "bg_2", name: "關主名牌與大圖輸出", cat: "印刷美宣", est: 1500, actual: 0, payer: "", hasReceipt: false, reimbursed: false }
      ]
    };
    saveProjectBudgets();
  }
  return projectBudgets[projId];
}

function openBudgetModal() {
  const proj = getActiveProject();
  const key = proj ? proj.id : "budget_default";
  ensureProjectBudget(key);
  renderBudgetModal();
  document.getElementById("syncModal").classList.add("open");
}

function computeBudgetSummary(b) {
  const cap = Number(b.cap) || 0;
  const estTotal = (b.items || []).reduce((s, x) => s + (Number(x.est) || 0), 0);
  const actTotal = (b.items || []).reduce((s, x) => s + (Number(x.actual) || 0), 0);
  const remain = cap - actTotal;
  const byPayer = {};
  (b.items || []).forEach(x => {
    const amt = Number(x.actual) || 0;
    const p = (x.payer || "").trim();
    if (amt > 0 && p && !x.reimbursed) {
      byPayer[p] = (byPayer[p] || 0) + amt;
    }
  });
  return { cap, estTotal, actTotal, remain, byPayer };
}

function renderBudgetModal() {
  const body = document.getElementById("syncModalBody");
  if (!body) return;
  const proj = getActiveProject();
  const key = proj ? proj.id : "budget_default";
  const b = ensureProjectBudget(key);
  const s = computeBudgetSummary(b);
  const payers = Object.entries(s.byPayer);

  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>預算與墊款報帳表（教會核銷用）</h2>
        <div style="font-size:12.5px;color:var(--muted);margin-top:2px;">專案：${esc(proj ? proj.name : "活動經費")}｜自動統計預算餘額與每位同工待請款金額，匯出 CSV 交給財務！</div>
      </div>
      <button type="button" class="close-btn" onclick="closeModal('syncModal')">✕</button>
    </div>

    <div class="budget-kpis">
      <div class="budget-kpi">
        <small>核定總預算（可修改）</small>
        <input type="number" style="width:100%;font-size:16px;font-weight:800;padding:3px 6px;border-radius:7px;border:1px solid #CBD5E1;margin-top:2px;" value="${s.cap}" onchange="updateBudgetCap(this.value)" />
      </div>
      <div class="budget-kpi"><small>預估總花費</small><strong>$${s.estTotal.toLocaleString()}</strong></div>
      <div class="budget-kpi"><small>實際已支出</small><strong>$${s.actTotal.toLocaleString()}</strong></div>
      <div class="budget-kpi ${s.remain < 0 ? "over" : ""}"><small>${s.remain < 0 ? "已超支金額" : "剩餘可用預算"}</small><strong>$${s.remain.toLocaleString()}</strong></div>
    </div>

    <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px;">
      <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 13px;font-size:12.5px;" onclick="addBudgetRow()">＋ 新增支出項目</button>
      <div style="display:flex;gap:6px;flex-wrap:wrap;">
        <button type="button" class="reset-btn" onclick="copyBudgetReimburseText()">複製請款明細（貼 LINE）</button>
        <button type="button" class="reset-btn" onclick="exportBudgetCSV()">匯出財務核銷 CSV</button>
      </div>
    </div>

    <div style="max-height:42vh;overflow-y:auto;">
      <table class="budget-tbl">
        <thead>
          <tr>
            <th style="min-width:140px;">支出項目</th>
            <th style="width:86px;">類別</th>
            <th style="width:82px;">預估 ($)</th>
            <th style="width:82px;">實支 ($)</th>
            <th style="width:92px;">墊款同工</th>
            <th style="width:54px;text-align:center;">收據/統編</th>
            <th style="width:54px;text-align:center;">已核銷</th>
            <th style="width:32px;"></th>
          </tr>
        </thead>
        <tbody>
          ${b.items.map(r => `
            <tr>
              <td><input type="text" value="${esc(r.name)}" placeholder="項目名稱" onchange="updateBudgetField('${escJs(r.id)}','name',this.value)" /></td>
              <td><input type="text" value="${esc(r.cat)}" placeholder="類別" onchange="updateBudgetField('${escJs(r.id)}','cat',this.value)" /></td>
              <td><input type="number" value="${r.est || 0}" onchange="updateBudgetField('${escJs(r.id)}','est',Number(this.value)||0,true)" /></td>
              <td><input type="number" value="${r.actual || 0}" onchange="updateBudgetField('${escJs(r.id)}','actual',Number(this.value)||0,true)" /></td>
              <td><input type="text" value="${esc(r.payer || "")}" placeholder="例：阿拍" onchange="updateBudgetField('${escJs(r.id)}','payer',this.value,true)" /></td>
              <td style="text-align:center;"><input type="checkbox" ${r.hasReceipt ? "checked" : ""} onchange="updateBudgetField('${escJs(r.id)}','hasReceipt',this.checked)" /></td>
              <td style="text-align:center;"><input type="checkbox" ${r.reimbursed ? "checked" : ""} onchange="updateBudgetField('${escJs(r.id)}','reimbursed',this.checked,true)" /></td>
              <td><button type="button" class="reset-btn" style="padding:3px 6px;color:var(--danger-fg);" onclick="deleteBudgetRow('${escJs(r.id)}')">✕</button></td>
            </tr>
          `).join("")}
        </tbody>
      </table>
    </div>

    <div class="reimburse-box">
      <strong>待請款／墊款同工彙總（未勾選「已核銷」者）：</strong>
      <div style="margin-top:5px;display:flex;flex-wrap:wrap;gap:8px;">
        ${payers.length ? payers.map(([p, amt]) => `<span style="padding:4px 10px;border-radius:999px;background:var(--card);border:1px solid #93C5FD;font-weight:800;color:var(--info-fg);">${esc(p)}：$${amt.toLocaleString()}</span>`).join("") : `<span style="color:var(--muted);">目前無尚未核銷之同工墊款。</span>`}
      </div>
    </div>
  `;
}

function updateBudgetCap(v) {
  const key = getActiveProject() ? getActiveProject().id : "budget_default";
  ensureProjectBudget(key).cap = Number(v) || 0;
  saveProjectBudgets();
  renderBudgetModal();
}
function addBudgetRow() {
  const key = getActiveProject() ? getActiveProject().id : "budget_default";
  ensureProjectBudget(key).items.push({ id: "bg_" + Date.now(), name: "", cat: "道具", est: 0, actual: 0, payer: "", hasReceipt: false, reimbursed: false });
  saveProjectBudgets();
  renderBudgetModal();
}
function updateBudgetField(id, f, v, rerender) {
  const key = getActiveProject() ? getActiveProject().id : "budget_default";
  const r = ensureProjectBudget(key).items.find(x => x.id === id);
  if (!r) return;
  r[f] = v;
  saveProjectBudgets();
  if (rerender) renderBudgetModal();
}
function deleteBudgetRow(id) {
  const key = getActiveProject() ? getActiveProject().id : "budget_default";
  const b = ensureProjectBudget(key);
  const idx = b.items.findIndex(x => x.id === id);
  if (idx === -1) return;
  const rem = b.items.splice(idx, 1)[0];
  saveProjectBudgets();
  renderBudgetModal();
  showToast("已刪除支出項目", () => { b.items.splice(idx, 0, rem); saveProjectBudgets(); renderBudgetModal(); });
}
function copyBudgetReimburseText() {
  const proj = getActiveProject();
  const key = proj ? proj.id : "budget_default";
  const b = ensureProjectBudget(key);
  const s = computeBudgetSummary(b);
  const lines = [
    `【${proj ? proj.name : "活動"} 預算與墊款請款明細】`,
    `核定預算：$${s.cap.toLocaleString()}｜實際支出：$${s.actTotal.toLocaleString()}｜剩餘：$${s.remain.toLocaleString()}`
  ];
  const payers = Object.entries(s.byPayer);
  if (payers.length) {
    lines.push("\n待核銷墊款同工：");
    payers.forEach(([p, amt]) => lines.push(`・${p}：$${amt.toLocaleString()}`));
  }
  lines.push("\n支出細項：");
  b.items.forEach(r => {
    lines.push(`・${r.name || "未命名"}｜實支 $${(Number(r.actual)||0).toLocaleString()}｜墊款：${r.payer || "無"}｜${r.hasReceipt ? "有收據" : "缺收據"}｜${r.reimbursed ? "已核銷" : "未核銷"}`);
  });
  copyText(lines.join("\n"), "已複製請款明細（可直接貼給財務／群組）！");
}
function exportBudgetCSV() {
  const proj = getActiveProject();
  const key = proj ? proj.id : "budget_default";
  const b = ensureProjectBudget(key);
  const escCsv = v => '"' + String(v == null ? "" : v).replace(/"/g, '""') + '"';
  const rows = [["項目", "類別", "預估金額", "實支金額", "墊款同工", "有收據/統編", "已核銷"].map(escCsv).join(",")];
  b.items.forEach(r => {
    rows.push([r.name, r.cat, r.est, r.actual, r.payer, r.hasReceipt ? "是" : "否", r.reimbursed ? "是" : "否"].map(escCsv).join(","));
  });
  downloadBlob("\uFEFF" + rows.join("\n"), `${(proj ? proj.name : "活動")}_財務核銷報帳表.csv`, "text/csv;charset=utf-8");
  showToast("已匯出財務核銷 CSV！");
}

/* --- 3. 「產出單場完整活動手冊」（行前會／新人交接工具） --- */
function buildEventHandbookInnerHtml(proj) {
  const b = ensureProjectBudget(proj ? proj.id : "budget_default");
  const bs = computeBudgetSummary(b);
  const et = (proj && proj.eventType) || "carnival";

  // Helper to render ops checklist for any hub
  const renderOpsSection = (opsKey, title) => {
    const groups = (typeof getOpsGroups === "function" ? getOpsGroups(opsKey) : (OPS_SETS[opsKey] || []));
    if (!groups || !groups.length) return "";
    return `
      <h3>${title}</h3>
      <table>
        <thead><tr><th style="width:18%;">階段</th><th style="width:14%;">時點</th><th>檢查項目</th><th style="width:8%;text-align:center;">確認</th></tr></thead>
        <tbody>
          ${groups.map(g => (g.items || []).map((it, idx) => `
            <tr>
              ${idx === 0 ? `<td rowspan="${g.items.length}"><b>${esc(g.group)}</b></td>` : ""}
              <td>${esc(it.time || "")}</td>
              <td>${esc(it.text || "")}</td>
              <td style="text-align:center;">□</td>
            </tr>
          `).join("")).join("")}
        </tbody>
      </table>
    `;
  };

  // === MODE A: BIG DAY NATIVE HANDBOOK ===
  if (et === "bigday" && proj && proj.bdDoc) {
    const bd = proj.bdDoc;
    const acts = (bd.activities || []).filter(a => (a.label || "").trim() || (a.content || "").trim());
    const bdBudgets = (bd.budget || []).filter(r => (r.item || "").trim() || Number(r.totalCost) > 0);
    const bdBudgetSum = bdBudgets.reduce((s, r) => s + (Number(r.totalCost) || 0), 0);
    const mainQs = (bd.mainQs || []).filter(q => String(q || "").trim());
    const backupQs = (bd.backupQs || []).filter(q => String(q || "").trim());

    return `
      <div style="border-bottom:2px solid #D95D39;padding-bottom:10px;margin-bottom:14px;">
        <div style="font-size:12px;color:var(--muted);font-weight:700;">Change Life Church｜BIG DAY 完整活動企劃與節目手冊</div>
        <h2 style="margin:4px 0 6px;font-size:21px;color:var(--ink);">${esc(proj.name || "BIG DAY 活動手冊")}</h2>
        <div style="font-size:13px;color:var(--text);line-height:1.65;">
          BD 日期：<b>${esc(bd.date || proj.archiveDate || "待定")}</b> ｜ 負責組別：<b>${esc(bd.team || "活動組")}</b> ｜ 活動總召：<b>${esc(proj.lead || "待指派")}</b><br>
          活動氛圍：${esc(bd.vibe || "—")} ｜ 企劃預算合計：<b>$${bdBudgetSum.toLocaleString()}</b>${bs.actTotal ? `（墊款報帳實支 $${bs.actTotal.toLocaleString()}）` : ""}
        </div>
        ${bd.goal ? `<div style="margin-top:8px;padding:8px 11px;background:#FFF7ED;border-left:3px solid #D95D39;border-radius:6px;font-size:13px;color:#7C2D12;"><b>活動目標：</b>${esc(bd.goal)}</div>` : ""}
        ${bd.flow ? `<div style="margin-top:6px;font-size:12.5px;color:var(--muted);"><b>流程總覽：</b>${esc(bd.flow)}</div>` : ""}
      </div>

      <h3>一、活動段落與節目 Rundown（共 ${acts.length} 段）</h3>
      ${acts.length ? acts.map((a, idx) => `
        <div style="border:1px solid #CBD5E1;border-radius:10px;padding:10px 12px;margin-bottom:9px;break-inside:avoid;">
          <div style="font-weight:800;font-size:14px;color:var(--warn-fg);margin-bottom:4px;">${idx + 1}. ${esc(a.label || "活動段落")}</div>
          <div style="white-space:pre-line;font-size:13px;color:#1E293B;">${esc(a.content || "（尚未填寫內容）")}</div>
        </div>
      `).join("") : `<p style="color:var(--muted);">尚未填寫 BIG DAY 活動段落。</p>`}

      ${(bd.hostRule || bd.demoQ || mainQs.length || backupQs.length || bd.postAward) ? `
        <h3>二、主持人規則與現場題庫</h3>
        ${bd.hostRule ? `<div style="padding:9px 12px;background:var(--surface-soft);border:1px solid #CBD5E1;border-radius:8px;white-space:pre-line;font-size:12.5px;margin-bottom:8px;"><b>主持規則：</b>
${esc(bd.hostRule)}</div>` : ""}
        ${bd.demoQ ? `<div style="margin-bottom:8px;font-size:13px;"><b>示範題：</b>${esc(bd.demoQ)}</div>` : ""}
        ${mainQs.length ? `
          <table>
            <thead><tr><th style="width:12%;">題號</th><th>正式題目內容</th></tr></thead>
            <tbody>${mainQs.map((q, i) => `<tr><td><b>正式 #${i + 1}</b></td><td style="white-space:pre-line;">${esc(q)}</td></tr>`).join("")}</tbody>
          </table>
        ` : ""}
        ${backupQs.length ? `
          <table>
            <thead><tr><th style="width:12%;">預備</th><th>預備題目內容</th></tr></thead>
            <tbody>${backupQs.map((q, i) => `<tr><td>預備 #${i + 1}</td><td style="white-space:pre-line;">${esc(q)}</td></tr>`).join("")}</tbody>
          </table>
        ` : ""}
        ${bd.postAward ? `<div style="margin-top:6px;padding:8px 11px;background:var(--info-bg);border-radius:8px;font-size:12.5px;color:#312E81;"><b>頒獎後收尾銜接：</b>${esc(bd.postAward)}</div>` : ""}
      ` : ""}

      <h3>三、預算與三區分派數量表（企劃合計 $${bdBudgetSum.toLocaleString()}）</h3>
      ${bdBudgets.length ? `
        <table>
          <thead><tr><th>品項</th><th>總金額</th><th>總數</th><th>江翠</th><th>新莊</th><th>林口</th><th>備註</th></tr></thead>
          <tbody>
            ${bdBudgets.map(r => `
              <tr>
                <td><b>${esc(r.item || "")}</b></td>
                <td>$${(Number(r.totalCost) || 0).toLocaleString()}</td>
                <td>${esc(r.totalQty || "")}</td>
                <td>${esc(r.jzc || "")}</td>
                <td>${esc(r.xz || "")}</td>
                <td>${esc(r.lk || "")}</td>
                <td>${esc(r.note || "")}</td>
              </tr>
            `).join("")}
            <tr style="background:var(--surface-soft);font-weight:800;">
              <td>合計</td><td>$${bdBudgetSum.toLocaleString()}</td><td colspan="5"></td>
            </tr>
          </tbody>
        </table>
      ` : `<p style="color:var(--muted);">尚未填寫品項預算。</p>`}

      ${(b.items && b.items.length) ? `
        <h3>四、墊款報帳核銷明細（實支 $${bs.actTotal.toLocaleString()}）</h3>
        <table>
          <thead><tr><th>項目</th><th>墊款人</th><th>預估</th><th>實支</th><th>核銷狀態</th></tr></thead>
          <tbody>
            ${b.items.map(it => `<tr><td>${esc(it.item || "")}</td><td>${esc(it.payer || "")}</td><td>$${(Number(it.est)||0).toLocaleString()}</td><td>$${(Number(it.act)||0).toLocaleString()}</td><td>${esc(it.status || "")}</td></tr>`).join("")}
          </tbody>
        </table>
      ` : ""}

      ${bd.questionsToRaise ? `
        <h3>待確認事項與交接備註</h3>
        <div style="padding:10px 12px;background:#FEF2F2;border:1px solid #FECACA;border-radius:8px;white-space:pre-line;font-size:13px;color:#991B1B;">${esc(bd.questionsToRaise)}</div>
      ` : ""}

      ${renderOpsSection("bigday", "舞台場控 Checklist")}
    `;
  }

  // === MODE B: ESCAPE ROOM NATIVE HANDBOOK ===
  if (et === "escape" && proj) {
    const sheets = Array.isArray(proj.escSheets) ? proj.escSheets : [];
    const eOps = (typeof ensureEscapeOps === "function" ? ensureEscapeOps(proj.id) : null);
    return `
      <div style="border-bottom:2px solid #4F46E5;padding-bottom:10px;margin-bottom:14px;">
        <div style="font-size:12px;color:var(--muted);font-weight:700;">Change Life Church｜密室逃脫完整工作與場復手冊</div>
        <h2 style="margin:4px 0 6px;font-size:21px;color:var(--ink);">${esc(proj.name || "密室逃脫手冊")}</h2>
        <div style="font-size:13px;color:var(--text);">
          日期：${esc(proj.archiveDate || proj.eventDate || "待定")} ｜ 主題：${esc(proj.theme || "—")} ｜ 場地：${esc(proj.venue || "—")} ｜ 總召：${esc(proj.lead || "活動組")} ｜ 預算實支：$${bs.actTotal.toLocaleString()}
        </div>
      </div>

      ${(eOps && ((eOps.resetItems && eOps.resetItems.length) || (eOps.hints && eOps.hints.length))) ? `
        <h3>一、5 分鐘場復歸位與三段式提示卡</h3>
        ${eOps.resetItems && eOps.resetItems.length ? `
          <table>
            <thead><tr><th>歸位項目</th><th>正確位置／密碼設定</th><th>確認</th></tr></thead>
            <tbody>${eOps.resetItems.map(r => `<tr><td><b>${esc(r.item || "")}</b></td><td>${esc(r.pos || "")}</td><td>□</td></tr>`).join("")}</tbody>
          </table>
        ` : ""}
        ${eOps.hints && eOps.hints.length ? `
          <table>
            <thead><tr><th>謎題</th><th>一段提示（輕推）</th><th>二段提示（指路）</th><th>三段提示（直給）</th></tr></thead>
            <tbody>${eOps.hints.map(h => `<tr><td><b>${esc(h.puzzle || "")}</b></td><td>${esc(h.h1 || "")}</td><td>${esc(h.h2 || "")}</td><td>${esc(h.h3 || "")}</td></tr>`).join("")}</tbody>
          </table>
        ` : ""}
      ` : ""}

      <h3>密室企劃工作表總覽（共 ${sheets.length} 張分頁）</h3>
      ${sheets.map((sh, sIdx) => {
        const nonEmptyRows = (sh.rows || []).filter(r => r.some(c => String(c || "").trim()));
        if (!nonEmptyRows.length) return "";
        return `
          <div style="margin-bottom:14px;break-inside:avoid;">
            <div style="font-weight:800;font-size:14px;color:#3730A3;margin:10px 0 4px;">${sIdx + 1}. ${esc(sh.name)}（${nonEmptyRows.length} 列）</div>
            ${sh.note ? `<div style="font-size:12px;color:#4338CA;background:var(--info-bg);padding:6px 10px;border-radius:6px;margin-bottom:6px;">${esc(sh.note)}</div>` : ""}
            <table>
              <thead><tr>${sh.cols.map(c => `<th>${esc(c)}</th>`).join("")}</tr></thead>
              <tbody>${nonEmptyRows.map(r => `<tr>${sh.cols.map((_, ci) => `<td style="white-space:pre-line;">${esc(r[ci] || "")}</td>`).join("")}</tr>`).join("")}</tbody>
            </table>
          </div>
        `;
      }).join("")}

      ${renderOpsSection("escape", "密室場復 Checklist")}
    `;
  }

  // === MODE C: OUTDOOR / CARNIVAL / HOORAY HANDBOOK ===
  const items = (proj && proj.items || []).filter(x => x.status !== "淘汰");
  const rot = computeRotationSchedule();
  const packList = (typeof packingLists !== "undefined" && proj && Array.isArray(packingLists[proj.id])) ? packingLists[proj.id] : [];

  return `
    <div style="border-bottom:2px solid #1E6B68;padding-bottom:10px;margin-bottom:14px;">
      <div style="font-size:12px;color:var(--muted);font-weight:700;">Change Life Church｜活動組行前交接手冊</div>
      <h2 style="margin:4px 0 6px;font-size:21px;color:var(--ink);">${esc(proj ? proj.name : "活動手冊")}</h2>
      <div style="font-size:13px;color:var(--text);">
        日期：${esc((proj && (proj.archiveDate || proj.date)) || "待定")} ｜ 總召／負責人：${esc((proj && proj.lead) || "活動組")} ｜ 核定預算：$${bs.cap.toLocaleString()}（目前實支 $${bs.actTotal.toLocaleString()}）
      </div>
    </div>

    <h3>一、關卡總覽與關主配置（共 ${items.length} 關）</h3>
    ${items.length ? `
      <table>
        <thead><tr><th>點位</th><th>關卡名稱</th><th>關主</th><th>位置</th><th>時長／人力</th><th>改動重點與道具</th></tr></thead>
        <tbody>
          ${items.map((it, idx) => `
            <tr>
              <td>${esc(it.station || ("#" + (idx+1)))}</td>
              <td><b>${esc(it.name)}</b><br><span style="font-size:11px;color:var(--muted);">${esc(it.roleTitle || "")}</span></td>
              <td>${esc(it.host || "待指派")}</td>
              <td>${esc(it.location || "")}</td>
              <td>${esc(it.duration || "")}分 / ${esc(it.staff || "")}人</td>
              <td>${esc(it.twist || "")}${it.props ? `<br><span style="color:var(--info-fg);">道具：${esc(it.props)}</span>` : ""}</td>
            </tr>
          `).join("")}
        </tbody>
      </table>
    ` : `<p style="color:var(--muted);">本專案目前尚無定案關卡清單。</p>`}

    <h3>二、輪站不撞關排程表（${rot.teams.length} 隊 × ${rot.stations.length} 關）</h3>
    <table>
      <thead><tr><th>輪次／時段</th>${rot.teams.map(t => `<th>${esc(t)}</th>`).join("")}</tr></thead>
      <tbody>
        ${rot.slots.map(s => s.type === "break"
          ? `<tr style="background:#FEF3C7;"><td><b>${esc(s.time)}</b></td><td colspan="${rot.teams.length}"><b>${esc(s.label)}</b></td></tr>`
          : `<tr><td><b>R${s.roundNo}</b> (${esc(s.time)})</td>${s.assignments.map(a => `<td>${esc(a)}</td>`).join("")}</tr>`
        ).join("")}
      </tbody>
    </table>

    <h3>三、出車裝箱 ⇄ 撤場清點清單（共 ${packList.length} 項）</h3>
    ${packList.length ? `
      <table>
        <thead><tr><th>箱號</th><th>裝備／道具名稱</th><th>來源關卡</th><th>出發上車</th><th>撤場歸還</th></tr></thead>
        <tbody>
          ${packList.map(p => `<tr><td>${esc(p.boxNo || "")}</td><td>${esc(p.name)}</td><td>${esc(p.source || "")}</td><td>${p.outChecked ? "✓" : "□"}</td><td>${p.inChecked ? "✓" : "□"}</td></tr>`).join("")}
        </tbody>
      </table>
    ` : `<p style="color:var(--muted);">尚未建立裝箱清點項目，可至「出車裝箱⇄撤場清點」匯入。</p>`}

    <h3>四、各關執行步驟與交接注意事項</h3>
    ${items.map((it, idx) => {
      const mg = it.sourceId ? GAMES.find(g => g.id === it.sourceId) : null;
      const retro = (mg && getGameRetro(mg)) || it.retro;
      return `
        <div style="border:1px solid #CBD5E1;border-radius:10px;padding:10px 12px;margin-bottom:9px;break-inside:avoid;">
          <div style="font-weight:800;font-size:14px;color:var(--ink);">${idx+1}. ${esc(it.name)}（關主：${esc(it.host || "待指派")}｜位置：${esc(it.location || "待定")}）</div>
          ${it.rules ? `<div style="margin-top:4px;white-space:pre-line;font-size:12.5px;">${esc(it.rules)}</div>` : ""}
          ${it.rpgScript ? `<div style="margin-top:4px;font-size:12.5px;color:#4338CA;"><b>開場／台詞：</b>${esc(it.rpgScript)}</div>` : ""}
          ${retro ? `<div style="margin-top:4px;font-size:12px;color:var(--warn-fg);"><b>歷屆防雷交接（★${retro.score || "-"}/5）：</b>${esc((retro.tags||[]).join("、"))} ${esc(retro.note || "")}</div>` : ""}
        </div>
      `;
    }).join("")}

    ${renderOpsSection("carnival", "五、公園場控 Checklist")}
  `;
}

function openEventHandbookModal() {
  const body = document.getElementById("syncModalBody");
  if (!body) return;
  const proj = getActiveProject();
  const inner = buildEventHandbookInnerHtml(proj);
  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>單場完整活動手冊（行前會／新人交接）</h2>
        <div style="font-size:12.5px;color:var(--muted);margin-top:2px;">${proj && proj.eventType === "bigday" ? "已自動整合本場 BIG DAY 節目段落、主持規則＆題庫、分區預算與舞台場控清單！" : (proj && proj.eventType === "escape" ? "已自動整合本屆密室所有工作表、5 分鐘場復與三段式提示卡！" : "已自動整合本屆關卡、關主名單、輪站不撞關排程、裝箱道具表與歷屆防雷心得！")}</div>
      </div>
      <button type="button" class="close-btn" onclick="closeModal('syncModal')">✕</button>
    </div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
      <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:7px 14px;font-size:13px;" onclick="printEventHandbook()">開啟 A4 列印 ／ 存成 PDF</button>
      <button type="button" class="reset-btn" onclick="downloadEventHandbookHTML()">下載獨立 HTML 手冊（傳給新同工）</button>
    </div>
    <div class="hb-preview" id="eventHandbookPreview">${inner}</div>
  `;
  document.getElementById("syncModal").classList.add("open");
}

function buildStandaloneHandbookDoc(proj) {
  const inner = buildEventHandbookInnerHtml(proj);
  return `<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0"><title>${esc(proj ? proj.name : "活動手冊")}｜活動組手冊</title><style>body{font-family:-apple-system,BlinkMacSystemFont,"Noto Sans TC",sans-serif;max-width:860px;margin:0 auto;padding:24px;color:#0F172A;line-height:1.65;}h3{margin:18px 0 8px;padding-bottom:4px;border-bottom:1.5px solid #CBD5E1;color:#1E6B68;}table{width:100%;border-collapse:collapse;margin:8px 0 14px;font-size:13px;}th,td{border:1px solid #CBD5E1;padding:7px 9px;text-align:left;vertical-align:top;}th{background:#F1F5F9;}@media print{body{padding:0;}}</style></head><body>${inner}</body></html>`;
}

function downloadEventHandbookHTML() {
  const proj = getActiveProject();
  const doc = buildStandaloneHandbookDoc(proj);
  downloadBlob(doc, `${(proj ? proj.name : "活動")}_完整活動手冊.html`, "text/html;charset=utf-8");
  showToast("已下載獨立活動手冊 HTML，可直接傳到 LINE 給新同工！");
}

function printEventHandbook() {
  const proj = getActiveProject();
  const doc = buildStandaloneHandbookDoc(proj);
  if (typeof window !== "undefined" && window.open) {
    const w = window.open("", "_blank");
    if (w && w.document) {
      w.document.open();
      w.document.write(doc);
      w.document.close();
      w.focus();
      setTimeout(() => { try { w.print(); } catch (e) { console.warn("[activity-db]", e); } }, 250);
      return;
    }
  }
  if (typeof window !== "undefined" && window.print) window.print();
}

/* === v35: Grouped Toolbar Dropdown Controller === */
function toggleToolbarMoreMenu(ev) {
  if (ev && ev.stopPropagation) ev.stopPropagation();
  const target = (ev && ev.currentTarget && ev.currentTarget.closest) ? ev.currentTarget.closest(".tb-more-wrap") : document.querySelector(".tb-more-wrap");
  const willOpen = target ? !target.classList.contains("open") : false;
  closeToolbarMoreMenu();
  if (target && willOpen) target.classList.add("open");
}
function closeToolbarMoreMenu() {
  if (typeof document === "undefined" || !document.querySelectorAll) return;
  document.querySelectorAll(".tb-more-wrap.open").forEach(w => w.classList.remove("open"));
}
if (typeof document !== "undefined" && document.addEventListener) {
  document.addEventListener("click", e => {
    document.querySelectorAll(".tb-more-wrap.open").forEach(w => {
      if (!w.contains || !w.contains(e.target)) w.classList.remove("open");
    });
  });
}

/* === v36 Hotfix: Missing Project/Escape Field Handlers === */
function updateProjField(field, val) {
  const proj = getActiveProject();
  if (!proj) return;
  proj[field] = val;
  saveProjects();
}
function updateEscapeExtra(field, val) {
  const proj = getActiveProject();
  if (!proj) return;
  if (!proj.escapeExtras || typeof proj.escapeExtras !== "object") proj.escapeExtras = {};
  proj.escapeExtras[field] = val;
  saveProjects();
}

/* === Final Boot (runs after all v1-v36 modules initialized) === */
try {
  const sc = safeGet("activity_custom_games"); if (sc) { const p = JSON.parse(sc); if (Array.isArray(p)) customGames = p; }
  const so = safeGet("activity_game_overrides"); if (so) { const p = JSON.parse(so); if (p && typeof p === "object") gameOverrides = p; }
  const sp = safeGet("activity_projects_v10");
  if (sp) { const p = JSON.parse(sp); if (Array.isArray(p) && p.length) projects = p; }
  if (!projects.length) {
    projects = defaultProjects();
    // Migrate user-created projects or edited outdoor projects from v9 / v3
    const prevKeys = ["activity_projects_v9", "activity_projects_v3"];
    const defaultIds = new Set(projects.map(x => x.id));
    prevKeys.forEach(k => {
      const oldSp = safeGet(k);
      if (!oldSp) return;
      
      try {
        const oldArr = JSON.parse(oldSp);
        if (Array.isArray(oldArr)) {
          oldArr.forEach(op => {
            if (!op || !op.id) return;
            if (!defaultIds.has(op.id)) {
              if (!projects.some(x => x.id === op.id)) projects.unshift(op);
            } else if ((op.eventType === "carnival" || op.eventType === "hooray") && (op.items || []).length > 0) {
              const idx = projects.findIndex(x => x.id === op.id);
              if (idx >= 0) projects[idx] = Object.assign({}, projects[idx], op);
            }
          });
        }
      } catch (e) { console.warn("[activity-db]", e); }
    });
  }
  const sap = safeGet("activity_active_project_v10"); if (sap) activeProjectId = sap;
  const sops = safeGet("activity_ops_checked_v3"); if (sops) { const p = JSON.parse(sops); if (p && typeof p === "object") opsChecked = p; }
  const ss = safeGet("activity_game_sort");
  if (ss && SORT_HINTS[ss]) {
    currentSort = ss;
    document.getElementById("sortSelect").value = currentSort;
    document.getElementById("sortHint").textContent = SORT_HINTS[currentSort];
  }
  // v39 one-time migration: clean legacy raw Excel headers on 2025 破譯 while preserving custom sheets
  if (safeGet("v39_clean2025_done") !== "1") {
    const p25 = projects.find(x => x.id === "proj_escape_2025");
    if (p25 && Array.isArray(p25.escSheets)) {
      const customAdded = p25.escSheets.filter(s => !String(s.id || "").startsWith("s25_"));
      const rawStep = p25.escSheets.find(s => s.id === "s25_2");
      if (rawStep && rawStep.cols && rawStep.cols[0] === "欄1") {
        p25.escSheets = JSON.parse(JSON.stringify(ESCAPE_2025_SHEETS)).concat(customAdded);
        safeSet("activity_projects_v10", JSON.stringify(projects));
      }
    }
    safeSet("v39_clean2025_done", "1");
  }
  // v41 one-time migration: clean legacy raw Excel headers on 2024 Willson while preserving custom sheets
  if (safeGet("v41_clean2024_done") !== "1") {
    const p24 = projects.find(x => x.id === "proj_escape_2024");
    if (p24 && Array.isArray(p24.escSheets)) {
      const customAdded = p24.escSheets.filter(s => !String(s.id || "").startsWith("s24_"));
      const rawStep = p24.escSheets.find(s => s.id === "s24_1");
      if (rawStep && rawStep.cols && rawStep.cols[0] === "欄1") {
        p24.escSheets = JSON.parse(JSON.stringify(ESCAPE_2024_SHEETS)).concat(customAdded);
        safeSet("activity_projects_v10", JSON.stringify(projects));
      }
    }
    safeSet("v41_clean2024_done", "1");
  }
  runBootMigrations();
  applyReadOnlyUI(false);
  const savedHub = safeGet("activity_active_hub");
  if (savedHub && HUB_META[savedHub]) activeHub = savedHub; else activeHub = "outdoor";
  loadTeamRoster();
  switchHub(activeHub);
  applyAccessSessionFromUrl();
  initEmojiIconObserver();
  initModalFocusTrap();
  updateBackupReminderUI();
  runStorageMigration();
  const bootSkel = document.getElementById("bootSkeleton");
  if (bootSkel && typeof bootSkel.remove === "function") bootSkel.remove();
  const syncOfflinePill = () => {
    const pill = document.getElementById("offlineStatusPill");
    if (!pill) return;
    const isOff = typeof navigator !== "undefined" && navigator.onLine === false;
    pill.hidden = !isOff;
  };
  syncOfflinePill();
  if (typeof window !== "undefined" && typeof window.addEventListener === "function") {
    window.addEventListener("online", () => {
      syncOfflinePill();
      const cfg = loadCloudSyncCfg();
      if (cfg.url && cfg.anonKey) {
        showToast("🌐 網路已恢復連線，正在檢查雲端是否有隊友更新...");
        if (typeof checkCloudUpdateBadge === "function") checkCloudUpdateBadge();
      } else {
        showToast("🌐 網路已恢復連線");
      }
    });
    window.addEventListener("offline", () => {
      syncOfflinePill();
      showToast("📡 目前已切換至離線模式，所有編輯將安全保存在本機瀏覽器");
    });
  }
  if (typeof setTimeout === 'function') {
    setTimeout(() => { if (typeof ensureExternalArchivesLoaded === 'function') ensureExternalArchivesLoaded(); }, 600);
    setTimeout(() => { if (typeof checkCloudUpdateBadge === 'function') checkCloudUpdateBadge(); }, 900);
  }
} catch (err) {
  document.body.innerHTML = `<div style="padding:24px;font-family:sans-serif;"><h2>載入發生錯誤</h2><pre>${err}</pre></div>`;
}
