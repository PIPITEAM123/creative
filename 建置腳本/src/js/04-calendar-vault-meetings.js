// --- Ops Checklist (3 Modes) ---
function switchOpsSet(k) { activeOpsSet = k; renderOpsChecklist(); }
function toggleOpsItem(id) { opsChecked[id] = !opsChecked[id]; safeSet("activity_ops_checked_v3", JSON.stringify(opsChecked)); renderOpsChecklist(); }
async function resetOpsChecklist() { if (!await uiConfirm("確定清空勾選？")) return; opsChecked = {}; safeSet("activity_ops_checked_v3", "{}"); renderOpsChecklist(); if (activeOutdoorStage === "ops") renderPlanView(); }
const CUSTOM_OPS_KEY = "activity_custom_ops_v1";
let customOpsSets = (() => {
  try {
    const raw = safeGet(CUSTOM_OPS_KEY);
    if (raw) {
      const p = JSON.parse(raw);
      if (p && typeof p === "object") return p;
    }
  } catch (e) { console.warn("[activity-db]", e); }
  return null;
})();

function getActiveOpsData(setKey) {
  if (!customOpsSets || typeof customOpsSets !== "object") {
    customOpsSets = JSON.parse(JSON.stringify(OPS_SETS));
  }
  if (!customOpsSets[setKey]) {
    customOpsSets[setKey] = JSON.parse(JSON.stringify(OPS_SETS[setKey] || OPS_SETS.carnival));
  }
  return customOpsSets[setKey];
}

function saveCustomOpsSets() {
  safeSet(CUSTOM_OPS_KEY, JSON.stringify(customOpsSets));
  if (typeof markWorkspaceEdited === "function") markWorkspaceEdited();
}

async function addOpsGroup() {
  const title = await uiPrompt("請輸入新場控環節的名稱（例如：四、雨備應變與撤離、五、福音車接駁點名）：", "");
  if (!title || !title.trim()) return;
  const cur = getActiveOpsData(activeOpsSet);
  cur.groups.push({ group: title.trim(), items: [] });
  saveCustomOpsSets();
  renderOpsChecklist();
  showToast(`已新增場控環節「${title.trim()}」！`);
}

async function renameOpsGroup(gIdx) {
  const cur = getActiveOpsData(activeOpsSet);
  const grp = cur.groups[gIdx];
  if (!grp) return;
  const next = await uiPrompt("修改環節名稱：", grp.group);
  if (!next || !next.trim()) return;
  grp.group = next.trim();
  saveCustomOpsSets();
  renderOpsChecklist();
}

function deleteOpsGroup(gIdx) {
  const cur = getActiveOpsData(activeOpsSet);
  if (!cur.groups[gIdx]) return;
  const removed = cur.groups.splice(gIdx, 1)[0];
  saveCustomOpsSets();
  renderOpsChecklist();
  showToast(`已刪除環節「${removed.group}」`, () => {
    cur.groups.splice(Math.min(gIdx, cur.groups.length), 0, removed);
    saveCustomOpsSets();
    renderOpsChecklist();
    showToast("已復原場控環節！");
  });
}

async function addOpsItem(gIdx) {
  const cur = getActiveOpsData(activeOpsSet);
  const grp = cur.groups[gIdx];
  if (!grp) return;
  const text = await uiPrompt(`在「${grp.group}」新增檢查項目內容：`, "");
  if (!text || !text.trim()) return;
  const time = await uiPrompt("時間標籤（例如：進場、T-60分、進行中、結束後）：", "進行中") || "場控";
  grp.items.push({ id: "ops_c_" + Date.now() + "_" + Math.floor(Math.random()*999), time: time.trim() || "場控", text: text.trim() });
  saveCustomOpsSets();
  renderOpsChecklist();
  showToast("已新增場控檢核項目！");
}

function deleteOpsItem(gIdx, itemId) {
  const cur = getActiveOpsData(activeOpsSet);
  const grp = cur.groups[gIdx];
  if (!grp) return;
  const idx = grp.items.findIndex(x => x.id === itemId);
  if (idx === -1) return;
  const removed = grp.items.splice(idx, 1)[0];
  saveCustomOpsSets();
  renderOpsChecklist();
  showToast("已移除檢核項目", () => {
    grp.items.splice(Math.min(idx, grp.items.length), 0, removed);
    saveCustomOpsSets();
    renderOpsChecklist();
    showToast("已復原檢核項目！");
  });
}

async function restoreDefaultOpsSet() {
  if (!await uiConfirm("確定恢復此活動的預設場控環節範本？（自訂項目將還原）")) return;
  if (!customOpsSets) customOpsSets = {};
  customOpsSets[activeOpsSet] = JSON.parse(JSON.stringify(OPS_SETS[activeOpsSet] || OPS_SETS.carnival));
  saveCustomOpsSets();
  renderOpsChecklist();
  showToast("已恢復預設場控範本！");
}

function renderOpsChecklist() {
  const cur = getActiveOpsData(activeOpsSet);
  const allItems = cur.groups.flatMap(g => g.items || []);
  const doneCount = allItems.filter(it => opsChecked[it.id]).length;
  const pct = allItems.length ? Math.round((doneCount / allItems.length) * 100) : 0;
  document.getElementById("opsContainer").innerHTML = `
    <div class="pillar-strip">
      <button type="button" class="pillar-btn ${activeOpsSet==="carnival"?"active":""}" onclick="switchOpsSet('carnival')">音樂公園嘉年華 / HOORAY</button>
      <button type="button" class="pillar-btn ${activeOpsSet==="bigday"?"active":""}" onclick="switchOpsSet('bigday')">BIG DAY 教會舞台</button>
      <button type="button" class="pillar-btn ${activeOpsSet==="escape"?"active":""}" onclick="switchOpsSet('escape')">密室逃脫場復</button>
    </div>
    <div class="ops-card">
      <h3><span>${esc(cur.title)}</span><span style="font-size:13px;color:var(--primary-mid);">${doneCount} / ${allItems.length}（${pct}%）</span></h3>
      <div class="ops-progress"><div class="ops-progress-fill" style="width:${pct}%"></div></div>
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-top:8px;">
        <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 13px;font-size:12.5px;" onclick="addOpsGroup()">＋ 新增場控環節</button>
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          <button type="button" class="reset-btn" onclick="resetOpsChecklist()">重設勾選</button>
          <button type="button" class="reset-btn" onclick="restoreDefaultOpsSet()">恢復預設範本</button>
        </div>
      </div>
    </div>
    ${cur.groups.map((grp, gIdx) => `
      <div class="ops-card">
        <div class="ops-group-head">
          <h3>${esc(grp.group)}</h3>
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;" onclick="addOpsItem(${gIdx})">＋ 新增項目</button>
            <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;" onclick="renameOpsGroup(${gIdx})">改名</button>
            <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;color:var(--danger-fg);" onclick="deleteOpsGroup(${gIdx})">刪除環節</button>
          </div>
        </div>
        ${(grp.items || []).length ? grp.items.map(it => `
          <div class="ops-item-row">
            <label class="chk-item ${opsChecked[it.id] ? "done" : ""}">
              <input type="checkbox" ${opsChecked[it.id] ? "checked" : ""} onchange="toggleOpsItem('${escJs(it.id)}')" />
              <span><span class="chk-time">${esc(it.time)}</span>${esc(it.text)}</span>
            </label>
            <button type="button" class="ops-del-btn" title="刪除此項" onclick="deleteOpsItem(${gIdx},'${escJs(it.id)}')">✕</button>
          </div>
        `).join("") : `<div style="font-size:12.5px;color:var(--muted);padding:6px 2px;">尚無檢查項目，點右上角「＋ 新增項目」即可加入。</div>`}
      </div>
    `).join("")}
  `;
}

function openModal(id) { const el = document.getElementById(id); if (el) el.classList.add("open"); }
function closeModal(id) { const el = document.getElementById(id); if (el) el.classList.remove("open"); }

// =========================================================================
// v12: SMART INSTANT INDEX & SIMILAR GAMES ENGINE + INDEPENDENT PROP VAULT
// =========================================================================

const SMART_SYNONYMS = [
  ["水", "水球", "濕身", "海綿", "水槍", "臉盆", "潑水", "玩水", "水桶", "水杯"],
  ["球", "乒乓球", "排球", "籃球", "躲避球", "氣球", "投擲", "丟", "彈跳", "投籃", "保齡球", "九宮格"],
  ["接力", "折返", "跑", "競速", "傳遞", "速度", "衝刺", "體能", "賽跑"],
  ["猜", "比手畫腳", "傳話", "默契", "動作", "搶答", "聯想", "心理", "表達", "表演", "情境"],
  ["解謎", "密碼", "摩斯", "推理", "偵探", "線索", "密室", "破譯", "凱撒", "邏輯", "案610", "林正義", "Willson", "宅"],
  ["蒙眼", "盲", "聽聲", "引導", "信任", "方向", "眼罩"],
  ["平衡", "運送", "筷子", "湯匙", "紙杯", "疊杯", "堆疊", "穩"],
  ["九宮格", "連線", "賓果", "圈叉", "井字", "對戰"],
  ["攻防", "搶奪", "拔河", "踩氣球", "撕名牌", "PK", "對抗", "搶", "防守", "攻擊"],
  ["破冰", "暖場", "淘汰賽", "舞台", "全場", "主持", "聖誕", "BIG DAY", "撒糖", "抽獎"],
  ["記憶", "翻牌", "背誦", "順序", "反應", "節奏", "拍手", "口令"]
];

function expandQueryConcepts(rawQ) {
  const q = (rawQ || "").trim().toLowerCase();
  if (!q) return [];
  const terms = q.split(/\s+/).filter(Boolean);
  const expanded = new Set(terms);
  SMART_SYNONYMS.forEach(group => {
    const lowerGroup = group.map(x => x.toLowerCase());
    if (terms.some(t => lowerGroup.some(w => w.includes(t) || t.includes(w)))) {
      lowerGroup.forEach(w => expanded.add(w));
    }
  });
  return Array.from(expanded);
}

function getGameSearchBlob(g) {
  return [
    g.id, g.name, g.aliases, g.category, g.mode, g.venue, g.format,
    g.summary, g.rules, g.script, g.notes, g.props,
    (g.mechanics || []).join(" "), (g.history || []).join(" "), g.hostTitle
  ].join(" ").toLowerCase();
}

function extractBigrams(str) {
  const clean = (str || "").replace(/[^\u4e00-\u9fa5a-zA-Z0-9]/g, "").toLowerCase();
  const s = new Set();
  for (let i = 0; i < clean.length - 1; i++) s.add(clean.slice(i, i + 2));
  return s;
}

function computeGameSimilarity(a, b) {
  if (!a || !b || a.id === b.id) return { score: 0, reasons: [] };
  let score = 0;
  const reasons = [];
  const aMechs = new Set(a.mechanics || []);
  const sharedMechs = (b.mechanics || []).filter(m => aMechs.has(m));
  if (sharedMechs.length) {
    score += sharedMechs.length * 32;
    reasons.push("同機制：" + sharedMechs.slice(0, 2).join("・"));
  }
  if (a.category && a.category === b.category) {
    score += 22;
    reasons.push("同類型：" + a.category);
  }
  if (a.water && b.water) {
    score += 18;
    reasons.push("同為玩水關卡");
  }
  if (a.mode && a.mode === b.mode) {
    score += 8;
  }
  if (getHubOfGame(a) === getHubOfGame(b)) {
    score += 10;
  }
  const bgA = extractBigrams((a.name || "") + (a.summary || "") + (a.format || ""));
  const bgB = extractBigrams((b.name || "") + (b.summary || "") + (b.format || ""));
  let overlap = 0;
  bgA.forEach(tok => { if (bgB.has(tok)) overlap++; });
  if (overlap > 0) {
    score += Math.min(28, overlap * 5);
    if (!reasons.length) reasons.push("玩法敘述高度相近");
  }
  return { score, reasons: reasons.slice(0, 2) };
}

function getSimilarGames(game, limit = 4) {
  return GAMES
    .filter(x => x.id !== game.id)
    .map(x => {
      const res = computeGameSimilarity(game, x);
      return { game: x, score: res.score, reasons: res.reasons };
    })
    .filter(x => x.score >= 22)
    .sort((a, b) => b.score - a.score)
    .slice(0, limit);
}

function renderSimilarGamesHtml(g) {
  const sims = getSimilarGames(g, 4);
  if (!sims.length) return "";
  return `
    <div class="sim-box">
      <div class="sim-box-title">✨ 智能推薦：這 ${sims.length} 款類似遊戲也可搭配或替代</div>
      <div class="sim-grid">
        ${sims.map(s => `
          <button type="button" class="sim-card" onclick="openDetail('${escJs(s.game.id)}')">
            <div class="sim-card-name">${esc(s.game.id)} ${esc(s.game.name)}</div>
            <div class="sim-card-why">${esc(s.reasons.join(" ｜ ") || s.game.category)}</div>
            <div class="sim-card-meta">${esc(s.game.mode || "")} ・ ${s.game.water ? "💧用水" : "無水"} ・ ${esc(s.game.prep || "")}</div>
          </button>
        `).join("")}
      </div>
    </div>`;
}

function highlightMatch(text, rawQ) {
  const safe = esc(text || "");
  const q = (rawQ || "").trim();
  if (!q) return safe;
  const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  try {
    return safe.replace(new RegExp(`(${escaped})`, "gi"), "<mark>$1</mark>");
  } catch (e) {
    return safe;
  }
}

function runSmartIndexQuery(rawQ) {
  const q = (rawQ || "").trim();
  if (!q) return { exact: [], similar: [] };
  const qLow = q.toLowerCase();
  const terms = qLow.split(/\s+/).filter(Boolean);
  const concepts = expandQueryConcepts(q);

  const scoredExact = [];
  GAMES.forEach(g => {
    const blob = getGameSearchBlob(g);
    let score = 0;
    const nameLow = (g.name || "").toLowerCase();
    const aliasLow = (g.aliases || "").toLowerCase();
    const mechLow = (g.mechanics || []).join(" ").toLowerCase();
    if (nameLow.includes(qLow)) score += 90;
    if (aliasLow.includes(qLow)) score += 60;
    if (mechLow.includes(qLow)) score += 50;
    if (terms.every(t => blob.includes(t))) score += 40;
    else if (terms.some(t => blob.includes(t))) score += 15;
    if (score >= 40) {
      scoredExact.push({ game: g, score });
    }
  });
  scoredExact.sort((a, b) => b.score - a.score);
  const exact = scoredExact.slice(0, 6);
  const exactIds = new Set(exact.map(x => x.game.id));

  // Build Similar Games recommendations from top exact hits + expanded synonym concepts
  const simMap = new Map();
  exact.slice(0, 3).forEach((hit, idx) => {
    const weight = idx === 0 ? 1.0 : 0.7;
    getSimilarGames(hit.game, 8).forEach(s => {
      if (exactIds.has(s.game.id)) return;
      const prev = simMap.get(s.game.id);
      const added = Math.round(s.score * weight);
      const reason = s.reasons[0] || `類似「${hit.game.name}」`;
      if (!prev || added > prev.score) {
        simMap.set(s.game.id, { game: s.game, score: added, reason });
      }
    });
  });

  // Also add concept/synonym matches that weren't exact hits
  GAMES.forEach(g => {
    if (exactIds.has(g.id)) return;
    const blob = getGameSearchBlob(g);
    const matchedConcepts = concepts.filter(c => c !== qLow && blob.includes(c));
    if (matchedConcepts.length) {
      const score = 20 + Math.min(45, matchedConcepts.length * 14);
      const prev = simMap.get(g.id);
      const reason = `關聯概念：${matchedConcepts.slice(0, 2).join("・")}`;
      if (!prev || score > prev.score) {
        simMap.set(g.id, { game: g, score, reason });
      }
    }
  });

  const similar = Array.from(simMap.values())
    .sort((a, b) => b.score - a.score)
    .slice(0, 5);

  return { exact, similar };
}

let smartKbdIdx = -1;
let smartItemsCache = [];

function hubMiniTag(g) {
  const h = getHubOfGame(g);
  if (h === "bigday") return "🎤 BIG DAY";
  if (h === "escape") return "🔐 密室";
  return "🌳 嘉年華/HOORAY";
}

function searchAllSevenHubsExtra(rawQ) {
  const q = (rawQ || "").trim().toLowerCase();
  if (!q) return { props: [], archives: [], calendar: [], meetings: [] };
  const terms = q.split(/\s+/).filter(Boolean);
  const hit = blob => {
    const low = String(blob || "").toLowerCase();
    return terms.every(t => low.includes(t));
  };

  // 4. 道具倉庫 (156+)
  const props = [];
  if (typeof propVault !== "undefined" && Array.isArray(propVault)) {
    for (let i = 0; i < propVault.length && props.length < 8; i++) {
      const p = propVault[i];
      if (!p) continue;
      if (hit([p.name, p.category, p.location, p.usedIn, p.notes].join(" "))) {
        props.push(p);
      }
    }
  }

  // 5. 歷屆檔案庫 (16+ events & items)
  const archives = [];
  if (typeof getAllArchivedEvents === "function") {
    const allEvs = getAllArchivedEvents() || [];
    for (let i = 0; i < allEvs.length && archives.length < 6; i++) {
      const ev = allEvs[i];
      if (!ev) continue;
      const itemNames = (ev.items || []).map(it => [it.themeTitle, it.name, it.gameName, it.rules, it.props].join(" ")).join(" ");
      if (hit([ev.name, ev.year, ev.category, ev.theme, ev.notes, itemNames].join(" "))) {
        const matchedItem = (ev.items || []).find(it => hit([it.themeTitle, it.name, it.gameName, it.rules, it.props].join(" ")));
        archives.push({ ev, matchedItem });
      }
    }
  }

  // 6. 年度行事曆
  const calendar = [];
  if (typeof calendarEvents !== "undefined" && Array.isArray(calendarEvents)) {
    for (let i = 0; i < calendarEvents.length && calendar.length < 5; i++) {
      const ce = calendarEvents[i];
      if (!ce) continue;
      if (hit([ce.title, ce.month, ce.date, ce.category, ce.owner, ce.notes].join(" "))) {
        calendar.push(ce);
      }
    }
  }

  // 7. 會議記錄庫
  const meetings = [];
  if (typeof meetingArchive !== "undefined" && Array.isArray(meetingArchive)) {
    for (let i = 0; i < meetingArchive.length && meetings.length < 5; i++) {
      const mt = meetingArchive[i];
      if (!mt) continue;
      const secText = (mt.sections || []).map(s => (s.title || "") + " " + (s.body || "")).join(" ");
      if (hit([mt.title, mt.date, mt.category, mt.theme, mt.summary, mt.body, secText].join(" "))) {
        meetings.push(mt);
      }
    }
  }

  return { props, archives, calendar, meetings };
}

function buildSmartResultsHtml(rawQ, targetMode) {
  const q = (rawQ || "").trim();
  smartItemsCache = [];
  smartKbdIdx = -1;
  if (!q) {
    if (targetMode === "spotlight") {
      const hotTags = ["水球", "比手畫腳", "接力", "指壓板", "水桶", "偵探", "聖誕", "金鴿獎", "大白箱", "會議"];
      return `
        <div style="padding:10px 6px;">
          <div style="font-size:12px;font-weight:700;color:var(--muted);margin-bottom:8px;">🔥 跨 7 館全站搜尋（遊戲母庫・道具倉庫・歷屆檔案・行事曆・會議記錄）：</div>
          <div style="display:flex;flex-wrap:wrap;gap:6px;">
            ${hotTags.map(t => `<button type="button" class="chip" onclick="fillSpotlight('${t}')">${t}</button>`).join("")}
          </div>
        </div>`;
    }
    return "";
  }
  const { exact, similar } = runSmartIndexQuery(q);
  const extra = searchAllSevenHubsExtra(q);
  const totalHits = exact.length + similar.length + extra.props.length + extra.archives.length + extra.calendar.length + extra.meetings.length;
  if (!totalHits) {
    return `<div style="padding:18px;text-align:center;color:var(--muted);font-size:13px;">全站 7 館找不到與「${esc(q)}」相關的資料，換個關鍵字試試！</div>`;
  }

  let html = "";
  if (exact.length) {
    html += `<div class="smart-sec-title"><span>🎯 遊戲母庫命中（${exact.length}）</span><span>嘉年華 / BIG DAY / 密室</span></div>`;
    exact.forEach(item => {
      const idx = smartItemsCache.length;
      smartItemsCache.push({ type: "game", id: item.game.id });
      const g = item.game;
      html += `
        <div class="smart-item" data-sidx="${idx}" onclick="selectSmartEntry(${idx})">
          <div class="smart-item-main">
            <div class="smart-item-name">
              <span class="smart-badge">${hubMiniTag(g)}</span>
              <span>${highlightMatch(g.id + " " + g.name, q)}</span>
            </div>
            <div class="smart-item-sub">${highlightMatch((g.summary || g.rules || "").slice(0, 72), q)}</div>
          </div>
          <span class="smart-badge">${esc(g.category || "")}</span>
        </div>`;
    });
  }
  if (extra.props.length) {
    html += `<div class="smart-sec-title"><span>🧰 道具倉庫（${extra.props.length}）</span><span>點擊前往定位</span></div>`;
    extra.props.forEach(p => {
      const idx = smartItemsCache.length;
      smartItemsCache.push({ type: "prop", query: p.name || q });
      html += `
        <div class="smart-item" data-sidx="${idx}" onclick="selectSmartEntry(${idx})">
          <div class="smart-item-main">
            <div class="smart-item-name">
              <span class="smart-badge">🧰 道具倉庫</span>
              <span>${highlightMatch(p.name, q)}</span>
            </div>
            <div class="smart-item-sub">${highlightMatch(`${p.location || "未指定箱號"}｜數量：${p.qty || "1"}${p.unit || ""}`, q)}</div>
          </div>
          <span class="smart-badge">${esc(p.category || "")}</span>
        </div>`;
    });
  }
  if (extra.archives.length) {
    html += `<div class="smart-sec-title"><span>🗂️ 歷屆檔案庫（${extra.archives.length}）</span><span>點擊查看該屆</span></div>`;
    extra.archives.forEach(({ ev, matchedItem }) => {
      const idx = smartItemsCache.length;
      smartItemsCache.push({ type: "archive", id: ev.id });
      const sub = matchedItem ? `內含關卡：${matchedItem.themeTitle || matchedItem.name || matchedItem.gameName || ""}` : `${ev.category || ""}・共 ${(ev.items || []).length} 筆`;
      html += `
        <div class="smart-item" data-sidx="${idx}" onclick="selectSmartEntry(${idx})">
          <div class="smart-item-main">
            <div class="smart-item-name">
              <span class="smart-badge">🗂️ 歷屆檔案</span>
              <span>${highlightMatch(ev.name || "", q)}</span>
            </div>
            <div class="smart-item-sub">${highlightMatch(sub.slice(0, 72), q)}</div>
          </div>
          <span class="smart-badge">${esc(ev.category || "")}</span>
        </div>`;
    });
  }
  if (extra.meetings.length) {
    html += `<div class="smart-sec-title"><span>📝 會議記錄庫（${extra.meetings.length}）</span><span>點擊閱讀紀錄</span></div>`;
    extra.meetings.forEach(mt => {
      const idx = smartItemsCache.length;
      smartItemsCache.push({ type: "meeting", id: mt.id });
      html += `
        <div class="smart-item" data-sidx="${idx}" onclick="selectSmartEntry(${idx})">
          <div class="smart-item-main">
            <div class="smart-item-name">
              <span class="smart-badge">📝 會議記錄</span>
              <span>${highlightMatch(mt.title || "", q)}</span>
            </div>
            <div class="smart-item-sub">${esc(mt.date || "")} ${esc(mt.theme || "")}</div>
          </div>
          <span class="smart-badge">${esc(mt.category || "")}</span>
        </div>`;
    });
  }
  if (extra.calendar.length) {
    html += `<div class="smart-sec-title"><span>📅 年度行事曆（${extra.calendar.length}）</span><span>點擊前往行事曆</span></div>`;
    extra.calendar.forEach(ce => {
      const idx = smartItemsCache.length;
      smartItemsCache.push({ type: "calendar", query: ce.title || q });
      html += `
        <div class="smart-item" data-sidx="${idx}" onclick="selectSmartEntry(${idx})">
          <div class="smart-item-main">
            <div class="smart-item-name">
              <span class="smart-badge">📅 行事曆</span>
              <span>${highlightMatch(ce.title || "", q)}</span>
            </div>
            <div class="smart-item-sub">${esc(ce.date || (ce.month ? ce.month + "月" : ""))} ${esc(ce.owner || "")}</div>
          </div>
          <span class="smart-badge">${esc(ce.category || "")}</span>
        </div>`;
    });
  }
  if (similar.length) {
    html += `<div class="smart-sec-title sim-title"><span>✨ 類似遊戲推薦（關聯 ${similar.length} 款）</span><span>依機制・玩法・語意推算</span></div>`;
    similar.forEach(item => {
      const idx = smartItemsCache.length;
      smartItemsCache.push({ type: "game", id: item.game.id });
      const g = item.game;
      html += `
        <div class="smart-item" data-sidx="${idx}" onclick="selectSmartEntry(${idx})">
          <div class="smart-item-main">
            <div class="smart-item-name">
              <span class="smart-badge">${hubMiniTag(g)}</span>
              <span>${esc(g.id + " " + g.name)}</span>
            </div>
            <div class="smart-item-sub">${esc((g.summary || "").slice(0, 68))}</div>
          </div>
          <span class="smart-badge sim-why">${esc(item.reason)}</span>
        </div>`;
    });
  }
  html += `<div class="smart-footer"><span>↑↓ 切換 ・ Enter 開啟 ・ Esc 關閉</span><span>跨 7 館：嘉年華 / BIG DAY / 密室 / 歷屆 / 道具 / 行事曆 / 會議</span></div>`;
  return html;
}

function onSmartSearchInput() {
  renderGames();
  const inp = document.getElementById("searchInput");
  const dd = document.getElementById("smartDropdown");
  if (!inp || !dd) return;
  const q = inp.value.trim();
  if (!q) {
    dd.classList.remove("open");
    dd.innerHTML = "";
    return;
  }
  dd.innerHTML = buildSmartResultsHtml(q, "inline");
  dd.classList.add("open");
}

function closeSmartDropdown() {
  const dd = document.getElementById("smartDropdown");
  if (dd) { dd.classList.remove("open"); dd.innerHTML = ""; }
  smartKbdIdx = -1;
}

function onSmartKeydown(e) {
  const dd = document.getElementById("smartDropdown");
  if (!dd || !dd.classList.contains("open")) return;
  if (e.key === "Escape") { closeSmartDropdown(); return; }
  if (!smartItemsCache.length) return;
  if (e.key === "ArrowDown") {
    e.preventDefault();
    smartKbdIdx = (smartKbdIdx + 1) % smartItemsCache.length;
    highlightSmartKbd(dd);
  } else if (e.key === "ArrowUp") {
    e.preventDefault();
    smartKbdIdx = (smartKbdIdx - 1 + smartItemsCache.length) % smartItemsCache.length;
    highlightSmartKbd(dd);
  } else if (e.key === "Enter" && smartKbdIdx >= 0) {
    e.preventDefault();
    selectSmartEntry(smartKbdIdx);
  }
}

function highlightSmartKbd(container) {
  container.querySelectorAll(".smart-item").forEach((el, i) => {
    el.classList.toggle("kbd-active", i === smartKbdIdx);
    if (i === smartKbdIdx && el.scrollIntoView) el.scrollIntoView({ block: "nearest" });
  });
}

function selectSmartGame(id) {
  closeSmartDropdown();
  closeModal("spotlightModal");
  openDetail(id);
}

function selectSmartEntry(idx) {
  const entry = smartItemsCache[idx];
  if (!entry) return;
  closeSmartDropdown();
  closeModal("spotlightModal");
  if (typeof entry === "string") { openDetail(entry); return; }
  if (entry.type === "game") {
    openDetail(entry.id);
  } else if (entry.type === "prop") {
    vaultSubTab = "inventory";
    vaultZoneGroup = "all";
    vaultLocFilter = "";
    vaultCatFilter = "";
    vaultStatusFilter = "";
    vaultSearch = entry.query || "";
    switchHub("props");
    renderPropVault();
  } else if (entry.type === "archive") {
    arcSelectedId = entry.id;
    switchHub("archives");
    renderArchivesHub();
  } else if (entry.type === "meeting") {
    activeArchiveMeetingId = entry.id;
    switchHub("meetings");
    if (typeof renderMeetingsArchive === "function") renderMeetingsArchive();
  } else if (entry.type === "calendar") {
    calSearch = entry.query || "";
    switchHub("calendar");
    if (typeof renderAnnualCalendar === "function") renderAnnualCalendar();
  }
}

function openSpotlight() {
  const body = document.getElementById("spotlightModalBody");
  if (!body) return;
  body.innerHTML = `
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
      <div style="font-size:15px;font-weight:800;color:var(--ink);">全站搜尋</div>
      <button class="close-btn" onclick="closeModal('spotlightModal')">×</button>
    </div>
    <input class="spotlight-inp" id="spotlightInput" type="search" autocomplete="off" placeholder="跨 7 館搜尋（例：水球、指壓板、大白箱、金鴿獎、偵探、會議）..." oninput="renderSpotlightResults()" onkeydown="onSpotlightKeydown(event)" />
    <div class="spotlight-results" id="spotlightResults">${buildSmartResultsHtml("", "spotlight")}</div>
  `;
  document.getElementById("spotlightModal").classList.add("open");
  setTimeout(() => { const el = document.getElementById("spotlightInput"); if (el) el.focus(); }, 30);
}

function fillSpotlight(kw) {
  const el = document.getElementById("spotlightInput");
  if (el) { el.value = kw; el.focus(); renderSpotlightResults(); }
}

function renderSpotlightResults() {
  const inp = document.getElementById("spotlightInput");
  const box = document.getElementById("spotlightResults");
  if (!inp || !box) return;
  box.innerHTML = buildSmartResultsHtml(inp.value, "spotlight");
}

function onSpotlightKeydown(e) {
  const box = document.getElementById("spotlightResults");
  if (!box) return;
  if (e.key === "Escape") { closeModal("spotlightModal"); return; }
  if (!smartItemsCache.length) return;
  if (e.key === "ArrowDown") {
    e.preventDefault();
    smartKbdIdx = (smartKbdIdx + 1) % smartItemsCache.length;
    highlightSmartKbd(box);
  } else if (e.key === "ArrowUp") {
    e.preventDefault();
    smartKbdIdx = (smartKbdIdx - 1 + smartItemsCache.length) % smartItemsCache.length;
    highlightSmartKbd(box);
  } else if (e.key === "Enter" && smartKbdIdx >= 0) {
    e.preventDefault();
    selectSmartEntry(smartKbdIdx);
  }
}

document.addEventListener("keydown", e => {
  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
    e.preventDefault();
    openSpotlight();
  }
});
document.addEventListener("click", e => {
  const wrap = document.getElementById("searchWrap");
  if (wrap && !wrap.contains(e.target)) closeSmartDropdown();
});

// =========================================================================
// INDEPENDENT PROP VAULT (獨立道具倉庫：不收錄丟棄圖卡，支援後續盤點匯入)
// =========================================================================
const PROP_VAULT_KEY = "activity_prop_vault_v1";
const PROP_CATS = ["水類與容器", "球類與體育", "裝扮與頭飾", "繩索與障礙", "計時與聲光", "場佈與工具", "消耗品與文具", "桌遊與趣味道具"];
const PROP_STATUSES = ["常備可用", "需補貨", "損壞待修", "外借中"];

let propVault = [];

/* === v50: TEAM ROSTER IMPORT & ACCESS PERMISSIONS MANAGER === */
const ALL_HUB_KEYS = ["outdoor", "bigday", "escape", "archives", "props", "calendar", "meetings"];
const HUB_SHORT_LABELS = {
  outdoor: "嘉年華／HOORAY",
  bigday: "BIG DAY",
  escape: "密室逃脫",
  archives: "歷屆檔案庫",
  props: "道具倉庫",
  calendar: "年度行事曆",
  meetings: "會議記錄庫"
};
const ROLE_LABELS = {
  admin: "管理員（完全編輯＋權限管理）",
  edit: "可編輯（授權分館內編輯）",
  view: "僅瀏覽（唯讀鎖定・可查可印）"
};
const DEFAULT_TEAM_ROSTER = [
  { id: "tm_1", name: "阿拍", group: "活動組核心", role: "admin", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "總召／管理員" },
  { id: "tm_2", name: "苡瑄", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_3", name: "若晴", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_4", name: "元仔", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_5", name: "廣哥", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_6", name: "阿邱", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_7", name: "舒舒", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_8", name: "翊宏", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_9", name: "姵瑱", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_10", name: "佳霖", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" },
  { id: "tm_11", name: "絮安", group: "活動組核心", role: "edit", enabled: true, hubs: [...ALL_HUB_KEYS], contact: "", note: "" }
];
let teamRoster = JSON.parse(JSON.stringify(DEFAULT_TEAM_ROSTER));
let rosterModalTab = "perms";
let rosterSearchQuery = "";
let rosterSiteBaseUrl = "";
let activeAccessSession = null;

function loadTeamRoster() {
  try {
    const raw = safeGet("activity_team_roster_v1");
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length) {
        teamRoster = parsed.map((m, idx) => ({
          id: m.id || ("tm_" + Date.now() + "_" + idx),
          name: String(m.name || "").trim(),
          group: String(m.group || "").trim(),
          role: ["admin", "edit", "view"].includes(m.role) ? m.role : "edit",
          enabled: m.enabled !== false,
          hubs: Array.isArray(m.hubs) && m.hubs.length ? m.hubs.filter(h => ALL_HUB_KEYS.includes(h)) : [...ALL_HUB_KEYS],
          contact: String(m.contact || "").trim(),
          note: String(m.note || "").trim()
        })).filter(m => m.name);
      }
    }
    const savedUrl = safeGet("activity_roster_site_url_v1");
    if (savedUrl) {
      rosterSiteBaseUrl = savedUrl;
    } else if (typeof location !== "undefined" && /^https?:/.test(location.protocol)) {
      rosterSiteBaseUrl = location.origin + location.pathname;
    } else {
      rosterSiteBaseUrl = "https://a0952388847-spec.github.io/creative/";
    }
  } catch (e) { console.warn("[activity-db]", e); }
  syncTeamRosterUI();
}

function saveTeamRoster() {
  safeSet("activity_team_roster_v1", JSON.stringify(teamRoster));
  syncTeamRosterUI();
}

function getActiveRosterNames() {
  return teamRoster.filter(m => m.enabled !== false && m.name).map(m => m.name);
}

function syncTeamRosterUI() {
  const dl = document.getElementById("teamRosterDatalist");
  if (dl) {
    dl.innerHTML = getActiveRosterNames().map(n => `<option value="${esc(n)}"></option>`).join("");
  }
}

function parseRoleToken(tok) {
  const s = String(tok || "").trim().toLowerCase();
  if (!s) return "edit";
  if (s.includes("管理") || s === "admin" || s.includes("總召")) return "admin";
  if (s.includes("僅瀏覽") || s.includes("唯讀") || s === "view" || s === "readonly" || s.includes("檢視")) return "view";
  return "edit";
}

function parseCsvLineSimple(line) {
  const out = [];
  let cur = "", inQ = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQ && line[i + 1] === '"') { cur += '"'; i++; }
      else inQ = !inQ;
    } else if (ch === "," && !inQ) {
      out.push(cur.trim()); cur = "";
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

function parseRosterTextToRecords(text) {
  const clean = String(text || "").replace(/^\uFEFF/, "").trim();
  if (!clean) return [];
  const rawLines = clean.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  if (!rawLines.length) return [];

  if (rawLines.length === 1 && !rawLines[0].includes("\t") && /[、，,]/.test(rawLines[0])) {
    return rawLines[0].split(/[、，,]+/).map(n => n.trim()).filter(Boolean).map(name => ({
      name, group: "活動組", role: "edit", contact: "", note: ""
    }));
  }

  const usesTab = rawLines.some(l => l.includes("\t"));
  const splitRow = l => usesTab ? l.split("\t").map(x => x.trim()) : (l.includes(",") ? parseCsvLineSimple(l) : [l]);
  const rows = rawLines.map(splitRow);

  let nameIdx = 0, groupIdx = 1, roleIdx = 2, contactIdx = 3, noteIdx = 4;
  let startRow = 0;
  const firstJoined = rows[0].join("|").toLowerCase();
  if (/(姓名|名字|同工|name|成員)/.test(firstJoined)) {
    startRow = 1;
    nameIdx = rows[0].findIndex(h => /(姓名|名字|同工|name|成員)/i.test(h));
    if (nameIdx < 0) nameIdx = 0;
    groupIdx = rows[0].findIndex(h => /(組別|小隊|分區|部門|group|team)/i.test(h));
    roleIdx = rows[0].findIndex(h => /(權限|角色|職稱|分工|role|perm)/i.test(h));
    contactIdx = rows[0].findIndex(h => /(聯絡|電話|手機|line|email|contact)/i.test(h));
    noteIdx = rows[0].findIndex(h => /(備註|說明|note)/i.test(h));
  }

  const parsed = [];
  for (let i = startRow; i < rows.length; i++) {
    const cols = rows[i];
    const rawName = (cols[nameIdx] || "").trim();
    if (!rawName) continue;
    if (cols.length === 1 && rawName.includes("、")) {
      rawName.split("、").map(x => x.trim()).filter(Boolean).forEach(n => {
        parsed.push({ name: n, group: "活動組", role: "edit", contact: "", note: "" });
      });
      continue;
    }
    parsed.push({
      name: rawName,
      group: groupIdx >= 0 ? (cols[groupIdx] || "").trim() : "",
      role: roleIdx >= 0 ? parseRoleToken(cols[roleIdx]) : "edit",
      contact: contactIdx >= 0 ? (cols[contactIdx] || "").trim() : "",
      note: noteIdx >= 0 ? (cols[noteIdx] || "").trim() : ""
    });
  }
  return parsed;
}

function mergeImportedRosterRecords(records, defaultRole) {
  let added = 0, updated = 0;
  records.forEach((r, idx) => {
    const name = String(r.name || "").trim();
    if (!name) return;
    const existing = teamRoster.find(m => m.name === name);
    if (existing) {
      if (r.group) existing.group = r.group;
      if (r.contact) existing.contact = r.contact;
      if (r.note) existing.note = r.note;
      if (r.role) existing.role = r.role;
      updated++;
    } else {
      teamRoster.push({
        id: "tm_" + Date.now() + "_" + idx + "_" + Math.floor(Math.random() * 1000),
        name,
        group: r.group || "活動組",
        role: r.role || defaultRole || "edit",
        enabled: true,
        hubs: [...ALL_HUB_KEYS],
        contact: r.contact || "",
        note: r.note || ""
      });
      added++;
    }
  });
  saveTeamRoster();
  return { added, updated };
}

function importRosterFile(ev) {
  const file = ev.target.files && ev.target.files[0];
  if (!file) return;
  const defRole = document.getElementById("rosterImportDefaultRole")?.value || "edit";
  const reader = new FileReader();
  reader.onload = () => {
    const recs = parseRosterTextToRecords(reader.result);
    if (!recs.length) {
      showToast("檔案中找不到可辨識的人員名單，請確認格式！");
      return;
    }
    const res = mergeImportedRosterRecords(recs, defRole);
    rosterModalTab = "perms";
    renderRosterModal();
    showToast(`已匯入 ${res.added} 位新人員${res.updated ? `、更新 ${res.updated} 位` : ""}！`);
  };
  reader.readAsText(file, "utf-8");
  ev.target.value = "";
}

function importRosterFromPaste() {
  const ta = document.getElementById("rosterPasteInput");
  const defRole = document.getElementById("rosterImportDefaultRole")?.value || "edit";
  if (!ta || !ta.value.trim()) {
    showToast("請先貼上要匯入的人員名單！");
    return;
  }
  const recs = parseRosterTextToRecords(ta.value);
  if (!recs.length) {
    showToast("無法辨識名單格式，請每行輸入一位姓名或以頓號分隔！");
    return;
  }
  const res = mergeImportedRosterRecords(recs, defRole);
  ta.value = "";
  rosterModalTab = "perms";
  renderRosterModal();
  showToast(`已批次匯入 ${res.added} 位新人員${res.updated ? `、更新 ${res.updated} 位` : ""}！`);
}

function addSingleRosterMember() {
  const nameEl = document.getElementById("rosterAddName");
  const grpEl = document.getElementById("rosterAddGroup");
  const roleEl = document.getElementById("rosterAddRole");
  const noteEl = document.getElementById("rosterAddNote");
  const name = (nameEl?.value || "").trim();
  if (!name) {
    showToast("請輸入同工姓名！");
    return;
  }
  if (teamRoster.some(m => m.name === name)) {
    showToast(`名單中已經有「${name}」了！`);
    return;
  }
  teamRoster.push({
    id: "tm_" + Date.now(),
    name,
    group: (grpEl?.value || "").trim() || "活動組",
    role: roleEl?.value || "edit",
    enabled: true,
    hubs: [...ALL_HUB_KEYS],
    contact: "",
    note: (noteEl?.value || "").trim()
  });
  saveTeamRoster();
  rosterModalTab = "perms";
  renderRosterModal();
  showToast(`已加入「${name}」並開通權限！`);
}

function updateRosterSiteUrl(val) {
  rosterSiteBaseUrl = String(val || "").trim();
  safeSet("activity_roster_site_url_v1", rosterSiteBaseUrl);
}

function toggleMemberEnabled(id) {
  const m = teamRoster.find(x => x.id === id);
  if (!m) return;
  m.enabled = !m.enabled;
  saveTeamRoster();
  renderRosterModal();
  showToast(m.enabled ? `已開通「${m.name}」的加入權限` : `已暫時停用「${m.name}」的權限`);
}

function setMemberRole(id, role) {
  const m = teamRoster.find(x => x.id === id);
  if (!m) return;
  m.role = role;
  saveTeamRoster();
  renderRosterModal();
  showToast(`已將「${m.name}」權限調整為：${ROLE_LABELS[role] || role}`);
}

function toggleMemberHub(id, hubKey) {
  const m = teamRoster.find(x => x.id === id);
  if (!m) return;
  if (!Array.isArray(m.hubs)) m.hubs = [...ALL_HUB_KEYS];
  if (m.hubs.includes(hubKey)) {
    if (m.hubs.length <= 1) {
      showToast("至少需保留 1 個可存取分館！");
      return;
    }
    m.hubs = m.hubs.filter(h => h !== hubKey);
  } else {
    m.hubs.push(hubKey);
  }
  saveTeamRoster();
  renderRosterModal();
}

function deleteRosterMember(id) {
  const idx = teamRoster.findIndex(x => x.id === id);
  if (idx < 0) return;
  const removed = teamRoster[idx];
  teamRoster.splice(idx, 1);
  saveTeamRoster();
  renderRosterModal();
  showToast(`已從名單移除「${removed.name}」`, () => {
    teamRoster.splice(Math.min(idx, teamRoster.length), 0, removed);
    saveTeamRoster();
    renderRosterModal();
    showToast(`已復原「${removed.name}」`);
  });
}

function bulkSetRosterPermission(action) {
  teamRoster.forEach(m => {
    if (action === "enable_all") m.enabled = true;
    else if (action === "view_all" && m.role !== "admin") m.role = "view";
    else if (action === "edit_all" && m.role !== "admin") m.role = "edit";
  });
  saveTeamRoster();
  renderRosterModal();
  showToast(action === "enable_all" ? "已全部開通加入權限！" : (action === "view_all" ? "已將非管理員全部設為「僅瀏覽」！" : "已將非管理員全部設為「可編輯」！"));
}

function buildMemberInviteUrl(m) {
  let base = (rosterSiteBaseUrl || "").trim();
  if (!base && typeof location !== "undefined" && /^https?:/.test(location.protocol)) {
    base = location.origin + location.pathname;
  }
  if (!base) base = "https://a0952388847-spec.github.io/creative/";
  const sep = base.includes("?") ? "&" : "?";
  const hubsParam = (m.hubs && m.hubs.length && m.hubs.length < ALL_HUB_KEYS.length)
    ? `&hubs=${encodeURIComponent(m.hubs.join(","))}`
    : "";
  return `${base}${sep}member=${encodeURIComponent(m.name)}&role=${encodeURIComponent(m.role || "view")}${hubsParam}`;
}

function copyMemberInviteLink(id) {
  const m = teamRoster.find(x => x.id === id);
  if (!m) return;
  if (!m.enabled) {
    showToast(`「${m.name}」目前為停用狀態，請先點「已停用」開通權限！`);
    return;
  }
  const url = buildMemberInviteUrl(m);
  const roleShort = m.role === "admin" ? "管理員" : (m.role === "edit" ? "可編輯" : "僅瀏覽");
  copyText(url, `已複製「${m.name}（${roleShort}）」的專屬加入連結！`);
}

function downloadRosterTemplateCSV() {
  const rows = [
    ["姓名", "組別", "權限", "聯絡方式", "備註"],
    ["王小明", "嘉年華組", "可編輯", "", "負責關主協調"],
    ["陳小華", "BIG DAY組", "僅瀏覽", "", "新加入同工"]
  ].map(r => r.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(","));
  downloadBlob("\uFEFF" + rows.join("\n"), "活動組人員名單_匯入範本.csv", "text/csv;charset=utf-8");
  showToast("已下載人員名單 CSV 匯入範本！");
}

function exportRosterCSV() {
  const roleZh = r => r === "admin" ? "管理員" : (r === "view" ? "僅瀏覽" : "可編輯");
  const rows = [["姓名", "組別", "權限", "狀態", "開放分館", "聯絡方式", "備註"]]
    .concat(teamRoster.map(m => [
      m.name,
      m.group || "",
      roleZh(m.role),
      m.enabled ? "已開通" : "停用",
      (m.hubs || ALL_HUB_KEYS).map(h => HUB_SHORT_LABELS[h] || h).join("／"),
      m.contact || "",
      m.note || ""
    ]))
    .map(r => r.map(v => '"' + String(v || "").replace(/"/g, '""') + '"').join(","));
  const stamp = new Date().toISOString().slice(0, 10);
  downloadBlob("\uFEFF" + rows.join("\n"), `活動組人員名單與權限_${stamp}.csv`, "text/csv;charset=utf-8");
  showToast(`已匯出人員名單 CSV（共 ${teamRoster.length} 人）！`);
}

function runBootMigrations() {
  // v65-v97 unconditional boot migrations (runs even when opened via ?member= links)
  if (safeGet("activity_outdoor_3cat_v2") !== "1" && Array.isArray(projects)) {
    let changed = false;
    projects.forEach(p => {
      if (p.venue === "營地大草地／會堂" || p.venue === "營地大草地 / 會堂") { p.venue = "營地大草地"; changed = true; }
      if (p.id === "proj_hooray" && (p.name === "HOORAY 營會（嘉年華/RPG）" || p.name.includes("HOORAY 營會"))) {
        p.name = "HOORAY";
        if (p.archiveDate === "2027-07-10") p.archiveDate = "";
        if (p.eventDate === "2027/07/10") p.eventDate = "";
        if (p.eventTag === "2027HOORAY") p.eventTag = "";
        changed = true;
      }
      if (p.id === "proj_carnival" && p.name === "音樂公園嘉年華") {
        p.eventType = "spring_carnival";
        p.name = "春日嘉年華";
        if (p.archiveDate === "2027-04-18") p.archiveDate = "";
        if (p.eventDate === "2027/04/18") p.eventDate = "";
        if (p.eventTag === "2027春") p.eventTag = "";
        changed = true;
      }
    });
    if (!projects.some(p => p.id === "proj_autumn_carnival")) {
      projects.splice(2, 0, {
        id: "proj_autumn_carnival",
        eventType: "autumn_carnival",
        name: "秋日嘉年華",
        archiveDate: "",
        eventDate: "",
        theme: "尚未命名主題",
        eventTag: "",
        venue: "音樂公園",
        items: []
      });
      changed = true;
    }
    safeSet("activity_outdoor_3cat_v2", "1");
    if (changed) safeSet("activity_projects_v10", JSON.stringify(projects));
  }
  if (safeGet("activity_archives_hub_v1") !== "1" && Array.isArray(projects)) {
    const beforeLen = projects.length;
    projects = projects.filter(p => !(p.id && String(p.id).startsWith("proj_arc_")));
    if (activeProjectId && String(activeProjectId).startsWith("proj_arc_")) {
      const firstOut = projects.find(p => getHubOfEventType(p.eventType) === "outdoor");
      if (firstOut) activeProjectId = firstOut.id;
      safeSet("activity_active_project_v10", activeProjectId);
    }
    if (projects.length !== beforeLen) {
      safeSet("activity_projects_v10", JSON.stringify(projects));
    }
    if (Array.isArray(teamRoster)) {
      let rosterChanged = false;
      teamRoster.forEach(m => {
        if (Array.isArray(m.hubs) && m.hubs.length >= 6 && !m.hubs.includes("archives")) {
          m.hubs.push("archives");
          rosterChanged = true;
        }
      });
      if (rosterChanged) safeSet("activity_team_roster_v1", JSON.stringify(teamRoster));
    }
    safeSet("activity_archives_hub_v1", "1");
  }
  if (safeGet("activity_outdoor_3fixed_v1") !== "1" && Array.isArray(projects)) {
    const fixedDefs = [
      { id: "proj_hooray", eventType: "hooray", name: "HOORAY", venue: "營地大草地" },
      { id: "proj_spring_carnival", eventType: "spring_carnival", name: "春日嘉年華", venue: "音樂公園" },
      { id: "proj_autumn_carnival", eventType: "autumn_carnival", name: "秋日嘉年華", venue: "音樂公園" }
    ];
    const outdoorExisting = projects.filter(p => getHubOfEventType(p.eventType) === "outdoor");
    const nonOutdoor = projects.filter(p => getHubOfEventType(p.eventType) !== "outdoor");
    const nextOutdoor = fixedDefs.map(def => {
      const exact = outdoorExisting.find(p => p.id === def.id);
      if (exact && Array.isArray(exact.items) && exact.items.length > 0) {
        return { ...exact, eventType: def.eventType, venue: exact.venue || def.venue };
      }
      const candidates = outdoorExisting.filter(p => {
        if (def.eventType === "hooray") return p.eventType === "hooray" || (p.name || "").toUpperCase().includes("HOORAY");
        if (def.eventType === "spring_carnival") return p.eventType === "spring_carnival" || (p.name || "").includes("春日");
        return p.eventType === "autumn_carnival" || (p.name || "").includes("秋日") || p.eventType === "carnival";
      }).sort((a, b) => ((b.items || []).length) - ((a.items || []).length));
      const best = candidates[0];
      if (best && Array.isArray(best.items) && best.items.length > 0) {
        return {
          ...best,
          id: def.id,
          eventType: def.eventType,
          name: def.name,
          venue: best.venue || def.venue
        };
      }
      return exact ? { ...exact, eventType: def.eventType, name: def.name, venue: exact.venue || def.venue }
        : { id: def.id, eventType: def.eventType, name: def.name, archiveDate: "", eventDate: "", theme: "尚未命名主題", eventTag: "", venue: def.venue, items: [] };
    });
    projects = [...nextOutdoor, ...nonOutdoor];
    if (!projects.some(p => p.id === activeProjectId)) {
      activeProjectId = "proj_hooray";
      safeSet("activity_active_project_v10", activeProjectId);
    }
    safeSet("activity_projects_v10", JSON.stringify(projects));
    safeSet("activity_outdoor_3fixed_v1", "1");
  }
  if (safeGet("activity_bd_esc_fixed_slots_v1") !== "1" && Array.isArray(projects)) {
    const defList = defaultProjects();
    const defBdMain = defList.find(p => p.id === "proj_bigday_20261226");
    const defBdPigeon = defList.find(p => p.id === "proj_bigday_2024_pigeon");
    const defEscMain = defList.find(p => p.id === "proj_escape_main");
    const keptBdIds = new Set(["proj_bigday_20261226", "proj_bigday_2024_pigeon"]);
    const extraBd = projects.filter(p => p.eventType === "bigday" && !keptBdIds.has(p.id));
    if (extraBd.length) {
      const custArc = loadCustomArchives();
      extraBd.forEach(p => {
        const arcId = "proj_arc_migrated_" + p.id;
        if (custArc.some(x => x.id === arcId)) return;
        const yrMatch = String(p.eventDate || p.archiveDate || p.name || "").match(/(20\d{2})/);
        const yr = yrMatch ? yrMatch[1] : "歷屆";
        const doc = p.bdDoc || {};
        const bdList = (Array.isArray(doc.activities) && doc.activities.length) ? doc.activities : (Array.isArray(doc.sections) ? doc.sections : []);
        const items = bdList.map((sec, idx) => ({
          uid: `mig_bd_${p.id}_${idx}`,
          spot: String(idx + 1),
          themeTitle: sec.label || `段落 ${idx + 1}`,
          sourceName: sec.label || `段落 ${idx + 1}`,
          mode: "節目橋段",
          ideaOwner: p.lead || doc.team || "",
          briefRule: String(sec.content || sec.body || "").slice(0, 120),
          steps: String(sec.content || sec.body || ""),
          props: "",
          notes: idx === 0 && (doc.flow || doc.flowSummary) ? `流程：${doc.flow || doc.flowSummary}` : "",
          water: false
        }));
        custArc.push({
          id: arcId,
          eventType: "bigday",
          name: `${yr !== "歷屆" && !String(p.name || "").includes(yr) ? yr + " " : ""}${p.name || "BIG DAY"}`,
          archiveDate: p.archiveDate || p.eventDate || (yr !== "歷屆" ? `${yr}-01-01` : ""),
          eventDate: p.eventDate || yr,
          theme: p.theme || p.name || "",
          eventTag: yr,
          venue: p.venue || "教會主會堂",
          sourceFile: `${p.name || "BIG DAY"} 企劃原檔`,
          driveUrl: p.driveUrl || "",
          isCustomArchive: true,
          items
        });
      });
      saveCustomArchives(custArc);
    }
    const curBdMain = projects.find(p => p.id === "proj_bigday_20261226") || defBdMain;
    const curBdPigeon = projects.find(p => p.id === "proj_bigday_2024_pigeon") || defBdPigeon;
    const curEsc = projects.find(p => p.id === "proj_escape_main") || projects.find(p => p.id === "proj_escape_2025") || defEscMain;
    const fixedEsc = curEsc ? { ...curEsc, id: "proj_escape_main", eventType: "escape" } : defEscMain;
    const outdoorOnly = projects.filter(p => p.eventType !== "bigday" && p.eventType !== "escape");
    projects = [...outdoorOnly, curBdMain, curBdPigeon, fixedEsc].filter(Boolean);
    if (!projects.some(p => p.id === activeProjectId)) {
      activeProjectId = projects[0] ? projects[0].id : "proj_hooray";
    }
    saveProjects();
    safeSet("activity_bd_esc_fixed_slots_v1", "1");
  }
  if (safeGet("activity_outdoor_cleanup_v1") !== "1" && Array.isArray(projects)) {
    let cleaned = false;
    projects.forEach(p => {
      if (p.venue && /[/／]\s*會堂/.test(p.venue)) {
        p.venue = p.venue.replace(/\s*[/／]\s*會堂/g, "").trim() || "營地大草地";
        cleaned = true;
      }
      if (p.id === "proj_hooray" && (p.name === "HOORAY 營會（嘉年華/RPG）" || p.name === "HOORAY 營會 (嘉年華/RPG)")) {
        p.name = "";
        cleaned = true;
      }
      if (p.id === "proj_spring_carnival" && p.name === "音樂公園嘉年華") {
        p.name = "";
        cleaned = true;
      }
    });
    if (cleaned) safeSet("activity_projects_v10", JSON.stringify(projects));
    safeSet("activity_outdoor_cleanup_v1", "1");
  }
  if (safeGet("activity_vault_dacang_v3") !== "1" && Array.isArray(propVault)) {
    // 保留使用者自行新增或非預設大倉的道具，將舊版 150 項預設大倉無痛升級為最新 156 項（含大白箱 J~L、IKEA袋子與精準數量）
    const customProps = propVault.filter(v => !(String(v.id || "").startsWith("PV") && String(v.notes || "").includes("學青活動組大倉物資")));
    const merged = JSON.parse(JSON.stringify(DEFAULT_PROP_VAULT_ITEMS));
    const existingKeys = new Set(merged.map(v => (v.name || "") + "||" + (v.location || "")));
    customProps.forEach(cp => {
      const k = (cp.name || "") + "||" + (cp.location || "");
      if (!existingKeys.has(k)) {
        merged.unshift(cp);
        existingKeys.add(k);
      }
    });
    propVault = merged;
    safeSet("activity_vault_dacang_v2", "1");
    safeSet("activity_vault_dacang_v3", "1");
    safeSet(PROP_VAULT_KEY, JSON.stringify(propVault));
  }
  if (safeGet("activity_bigday_2cat_v1") !== "1" && Array.isArray(projects)) {
    const removeBdIds = new Set(["proj_bigday_0907_insideout", "proj_bigday_1216_xmas_star"]);
    projects = projects.filter(p => !removeBdIds.has(p.id));
    projects.forEach(p => {
      if (p.id === "proj_bigday_20261226") {
        p.name = "BIG DAY";
        if (p.archiveDate === "2026-12-26") p.archiveDate = "";
      }
      if (p.id === "proj_bigday_2024_pigeon") {
        p.name = "金鴿獎";
        if (p.archiveDate === "2024-05-18") p.archiveDate = "";
      }
    });
    if (removeBdIds.has(activeProjectId)) activeProjectId = "proj_bigday_20261226";
    safeSet("activity_bigday_2cat_v1", "1");
    safeSet("activity_projects_v10", JSON.stringify(projects));
    safeSet("activity_active_project_v10", activeProjectId);
  }
}

function applyAccessSession(session) {
  activeAccessSession = session;
  const banner = document.getElementById("accessSessionBanner");
  const txt = document.getElementById("accessSessionText");
  const exitBtn = document.getElementById("btnExitPreview");

  if (!session) {
    if (banner) banner.classList.remove("show");
    if (exitBtn) exitBtn.style.display = "none";
    document.querySelectorAll(".hub-pill, .mbn-btn[data-mbn]").forEach(el => { el.style.display = ""; });
    applyReadOnlyUI(false);
    return;
  }

  const allowedHubs = Array.isArray(session.hubs) && session.hubs.length
    ? session.hubs.filter(h => ALL_HUB_KEYS.includes(h))
    : [...ALL_HUB_KEYS];
  const roleText = session.role === "admin" ? "管理員" : (session.role === "edit" ? "可編輯" : "僅瀏覽（唯讀鎖定）");
  if (txt) {
    txt.textContent = `${session.isPreview ? "【預覽視角】" : ""}歡迎，${session.name}｜目前權限：${roleText}｜開放分館：${allowedHubs.length === ALL_HUB_KEYS.length ? `全部 ${ALL_HUB_KEYS.length} 館` : allowedHubs.map(h => HUB_SHORT_LABELS[h]).join("、")}`;
  }
  if (banner) banner.classList.add("show");
  if (exitBtn) exitBtn.style.display = session.isPreview ? "inline-flex" : "none";

  document.querySelectorAll(".hub-pill[data-hub]").forEach(el => {
    const h = el.getAttribute("data-hub");
    el.style.display = allowedHubs.includes(h) ? "" : "none";
  });
  document.querySelectorAll(".mbn-btn[data-mbn]").forEach(el => {
    const h = el.getAttribute("data-mbn");
    if (h === "search") return;
    el.style.display = allowedHubs.includes(h) ? "" : "none";
  });
  if (!allowedHubs.includes(activeHub) && allowedHubs[0]) {
    switchHub(allowedHubs[0]);
  }

  if (session.role === "view") {
    applyReadOnlyUI(true);
  } else if (session.role === "edit") {
    applyReadOnlyUI(false);
  } else {
    applyReadOnlyUI(false);
  }
}

function previewAsMember(id) {
  const m = teamRoster.find(x => x.id === id);
  if (!m) return;
  closeModal("rosterModal");
  applyAccessSession({ name: m.name, role: m.role, hubs: m.hubs, isPreview: true });
  showToast(`已切換為「${m.name}」的視角預覽（可隨時按上方按鈕切回管理員）`);
}

function exitMemberPreview() {
  applyAccessSession(null);
  showToast("已切回管理員完整視角！");
}

function applyAccessSessionFromUrl() {
  try {
    if (typeof location === "undefined" || !location.search) return;
    const params = new URLSearchParams(location.search);
    const memberName = (params.get("member") || "").trim();
    if (!memberName) return;
    const roleParam = (params.get("role") || "view").trim().toLowerCase();
    const role = ["admin", "edit", "view"].includes(roleParam) ? roleParam : "view";
    const hubsParam = (params.get("hubs") || "").trim();
    const hubs = hubsParam ? hubsParam.split(",").map(s => s.trim()).filter(h => ALL_HUB_KEYS.includes(h)) : [...ALL_HUB_KEYS];
    applyAccessSession({ name: memberName, role, hubs, isPreview: false });
  } catch (e) { console.warn("[activity-db]", e); }
}

function openRosterModal(tab) {
  if (tab) rosterModalTab = tab;
  renderRosterModal();
  document.getElementById("rosterModal").classList.add("open");
}

function setRosterModalTab(tab) {
  rosterModalTab = tab;
  renderRosterModal();
}

function setRosterSearch(q) {
  rosterSearchQuery = q;
  renderRosterModal();
}

function renderRosterModal() {
  const body = document.getElementById("rosterModalBody");
  if (!body) return;
  const enabledCount = teamRoster.filter(m => m.enabled).length;
  const q = rosterSearchQuery.trim().toLowerCase();
  const filtered = teamRoster.filter(m => !q || (m.name + " " + m.group + " " + m.note).toLowerCase().includes(q));

  body.innerHTML = `
    <div class="modal-header">
      <h2>活動組人員名單與權限管理（${enabledCount} / ${teamRoster.length} 人已開通）</h2>
      <button class="close-btn" onclick="closeModal('rosterModal')">×</button>
    </div>

    <div class="roster-tabs">
      <button type="button" class="roster-tab-btn ${rosterModalTab === "perms" ? "active" : ""}" onclick="setRosterModalTab('perms')">權限開通與專屬連結（${teamRoster.length}）</button>
      <button type="button" class="roster-tab-btn ${rosterModalTab === "import" ? "active" : ""}" onclick="setRosterModalTab('import')">匯入／新增人員名單</button>
    </div>

    ${rosterModalTab === "import" ? `
      <div class="roster-panel-box">
        <div style="font-size:13.5px;font-weight:800;color:var(--ink);margin-bottom:8px;">1. 匯入檔案（CSV／TXT 名單）</div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:8px;">
          <label class="btn btn-primary" style="cursor:pointer;display:inline-flex;align-items:center;gap:6px;">
            選擇 CSV / TXT 檔案匯入
            <input type="file" accept=".csv,.txt,text/csv,text/plain" style="display:none;" onchange="importRosterFile(event)" />
          </label>
          <button type="button" class="reset-btn" onclick="downloadRosterTemplateCSV()">下載 CSV 範例範本</button>
          <button type="button" class="reset-btn" onclick="exportRosterCSV()">匯出目前名單 CSV</button>
        </div>
        <div style="font-size:12px;color:var(--muted);">支援 Excel 另存 CSV（欄位可含：姓名、組別、權限、聯絡方式、備註）或純文字每行一人，重複姓名會自動合併不重覆。</div>
      </div>

      <div class="roster-panel-box">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px;">
          <div style="font-size:13.5px;font-weight:800;color:var(--ink);">2. 直接貼上名單批次匯入（支援 LINE 群組／試算表複製貼上）</div>
          <label style="font-size:12px;font-weight:700;color:var(--muted);display:flex;align-items:center;gap:6px;">
            預設權限：
            <select id="rosterImportDefaultRole" class="roster-role-sel">
              <option value="edit">可編輯</option>
              <option value="view">僅瀏覽（唯讀）</option>
              <option value="admin">管理員</option>
            </select>
          </label>
        </div>
        <textarea id="rosterPasteInput" class="roster-paste-area" placeholder="範例 A（每行一人）：&#10;王小明&#10;陳小華&#10;&#10;範例 B（頓號分隔）：王小明、陳小華、林小美&#10;範例 C（含組別與權限）：王小明, BIG DAY組, 僅瀏覽, 新同工"></textarea>
        <div style="display:flex;justify-content:flex-end;margin-top:8px;">
          <button type="button" class="btn btn-primary" onclick="importRosterFromPaste()">批次匯入並切換至權限開通</button>
        </div>
      </div>

      <div class="roster-panel-box">
        <div style="font-size:13.5px;font-weight:800;color:var(--ink);margin-bottom:8px;">3. 單筆快速新增</div>
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:8px;margin-bottom:8px;">
          <input type="text" id="rosterAddName" class="ma-search" placeholder="姓名（必填）" />
          <input type="text" id="rosterAddGroup" class="ma-search" placeholder="組別／小隊（選填）" />
          <select id="rosterAddRole" class="roster-role-sel" style="height:38px;">
            <option value="edit">可編輯</option>
            <option value="view">僅瀏覽（唯讀）</option>
            <option value="admin">管理員</option>
          </select>
          <input type="text" id="rosterAddNote" class="ma-search" placeholder="備註（選填）" />
        </div>
        <div style="display:flex;justify-content:flex-end;">
          <button type="button" class="btn btn-outline" onclick="addSingleRosterMember()">＋ 加入名單</button>
        </div>
      </div>
    ` : `
      <div class="roster-panel-box" style="padding:10px 12px;">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
          <span style="font-size:12px;font-weight:800;color:var(--ink);white-space:nowrap;">線上分享網址：</span>
          <input type="url" class="ma-search" style="flex:1;min-width:220px;padding:6px 10px;font-size:12.5px;" value="${esc(rosterSiteBaseUrl)}" placeholder="https://你的網站.netlify.app/" onchange="updateRosterSiteUrl(this.value)" />
        </div>
        <div style="font-size:11.5px;color:var(--muted);">
          幫每位同工設定「權限等級」與「開放分館」後，點「複製專屬連結」傳到 LINE，對方打開就會自動套用對應權限（例如「僅瀏覽」會自動鎖定防誤改、未勾選的分館會自動隱藏）。
        </div>
      </div>

      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
        <input type="search" class="ma-search" style="flex:1;min-width:180px;padding:7px 11px;" placeholder="搜尋人員姓名、組別..." value="${esc(rosterSearchQuery)}" oninput="setRosterSearch(this.value)" />
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          <button type="button" class="reset-btn" style="font-size:12px;" onclick="bulkSetRosterPermission('enable_all')">全部開通</button>
          <button type="button" class="reset-btn" style="font-size:12px;" onclick="bulkSetRosterPermission('view_all')">全設僅瀏覽</button>
          <button type="button" class="reset-btn" style="font-size:12px;" onclick="exportRosterCSV()">匯出名單 CSV</button>
        </div>
      </div>

      <div class="roster-card-list">
        ${filtered.length ? filtered.map(m => `
          <div class="roster-card ${m.enabled ? "" : "disabled"}">
            <div class="roster-card-top">
              <div class="roster-name-wrap">
                <button type="button" class="roster-enable-btn ${m.enabled ? "on" : "off"}" onclick="toggleMemberEnabled('${escJs(m.id)}')">${m.enabled ? "✓ 已開通" : "已停用"}</button>
                <span class="roster-name">${esc(m.name)}</span>
                ${m.group ? `<span class="roster-group-tag">${esc(m.group)}</span>` : ""}
                ${m.note ? `<span style="font-size:11.5px;color:var(--muted);">${esc(m.note)}</span>` : ""}
              </div>
              <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
                <select class="roster-role-sel" onchange="setMemberRole('${escJs(m.id)}', this.value)">
                  <option value="admin" ${m.role === "admin" ? "selected" : ""}>管理員</option>
                  <option value="edit" ${m.role === "edit" ? "selected" : ""}>可編輯</option>
                  <option value="view" ${m.role === "view" ? "selected" : ""}>僅瀏覽</option>
                </select>
                <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;" onclick="previewAsMember('${escJs(m.id)}')">預覽視角</button>
                <button type="button" class="btn btn-primary" style="padding:5px 10px;font-size:12px;" onclick="copyMemberInviteLink('${escJs(m.id)}')">複製專屬連結</button>
                <button type="button" class="reset-btn" style="padding:4px 8px;font-size:12px;color:var(--danger-fg);" onclick="deleteRosterMember('${escJs(m.id)}')">移除</button>
              </div>
            </div>
            <div class="roster-hub-row">
              <span style="font-size:11.5px;font-weight:700;color:var(--muted);margin-right:2px;">開放分館：</span>
              ${ALL_HUB_KEYS.map(hk => {
                const on = (m.hubs || ALL_HUB_KEYS).includes(hk);
                return `<button type="button" class="roster-hub-chip ${on ? "on" : ""}" onclick="toggleMemberHub('${escJs(m.id)}','${hk}')">${HUB_SHORT_LABELS[hk]}</button>`;
              }).join("")}
            </div>
          </div>
        `).join("") : `<div style="text-align:center;padding:24px;color:var(--muted);">找不到符合條件的人員，可切換到「匯入／新增人員名單」加入同工。</div>`}
      </div>
    `}
  `;
}

try {
  const savedVault = safeGet(PROP_VAULT_KEY);
  if (savedVault) {
    const parsed = JSON.parse(savedVault);
    if (Array.isArray(parsed) && parsed.length > 0) propVault = parsed;
  }
} catch (e) { propVault = []; }
if ((!Array.isArray(propVault) || propVault.length === 0) && typeof DEFAULT_PROP_VAULT_ITEMS !== "undefined" && Array.isArray(DEFAULT_PROP_VAULT_ITEMS)) {
  propVault = JSON.parse(JSON.stringify(DEFAULT_PROP_VAULT_ITEMS));
  safeSet(PROP_VAULT_KEY, JSON.stringify(propVault));
}
if (safeGet("activity_vault_dacang_v5") !== "1" && Array.isArray(propVault) && typeof DEFAULT_PROP_VAULT_ITEMS !== "undefined" && Array.isArray(DEFAULT_PROP_VAULT_ITEMS)) {
  const customProps = propVault.filter(v => !(String(v.id || "").startsWith("PV") && String(v.notes || "").includes("學青活動組大倉物資")));
  const merged = JSON.parse(JSON.stringify(DEFAULT_PROP_VAULT_ITEMS));
  const existingKeys = new Set(merged.map(v => (v.name || "") + "||" + (v.location || "")));
  customProps.forEach(cp => {
    const k = (cp.name || "") + "||" + (cp.location || "");
    if (!existingKeys.has(k)) {
      merged.unshift(cp);
      existingKeys.add(k);
    }
  });
  propVault = merged;
  safeSet("activity_vault_dacang_v2", "1");
  safeSet("activity_vault_dacang_v3", "1");
  safeSet("activity_vault_dacang_v5", "1");
  safeSet(PROP_VAULT_KEY, JSON.stringify(propVault));
}
function normalizePropStatus(st) {
  const s = String(st || "").trim();
  if (s.includes("補貨")) return "需補貨";
  if (s.includes("損壞") || s.includes("待修")) return "損壞待修";
  if (s.includes("外借")) return "外借中";
  return "常備可用";
}
function propStatusCssClass(st) {
  const n = normalizePropStatus(st);
  if (n === "需補貨") return "st-warn";
  if (n === "損壞待修") return "st-bad";
  if (n === "外借中") return "st-loan";
  return "st-ok";
}
if (Array.isArray(propVault)) {
  let _stChanged = false;
  propVault.forEach(v => {
    if (!v) return;
    const norm = normalizePropStatus(v.status);
    if (v.status !== norm) { v.status = norm; _stChanged = true; }
  });
  if (_stChanged) safeSet(PROP_VAULT_KEY, JSON.stringify(propVault));
}

const PROP_TRIP_KEY = "activity_prop_trip_v1";
let propTrip = { eventName: "", mode: "pick", returnFilter: "all", items: [] };
try {
  const _savedTrip = safeGet(PROP_TRIP_KEY);
  if (_savedTrip) {
    const _parsedTrip = JSON.parse(_savedTrip);
    if (_parsedTrip && Array.isArray(_parsedTrip.items)) {
      propTrip = { eventName: "", mode: "pick", returnFilter: "all", ..._parsedTrip };
    }
  }
} catch (e) { propTrip = { eventName: "", mode: "pick", returnFilter: "all", items: [] }; }

const VAULT_ICON_BOX = `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" style="flex:0 0 auto;vertical-align:-2px;"><path d="M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z"/><path d="m3.3 7 8.7 5 8.7-5"/><path d="M12 22V12"/></svg>`;
const VAULT_ICON_TRUCK = `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" style="flex:0 0 auto;vertical-align:-2px;"><path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/><path d="M15 18H9"/><path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/><circle cx="17" cy="18" r="2"/><circle cx="7" cy="18" r="2"/></svg>`;
const VAULT_ICON_TRUCK_LG = `<svg width="38" height="38" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" style="color:var(--primary);"><path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/><path d="M15 18H9"/><path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/><circle cx="17" cy="18" r="2"/><circle cx="7" cy="18" r="2"/></svg>`;

let vaultSubTab = "inventory";
let vaultSearch = "";
let vaultZoneGroup = "all";
let vaultCatFilter = "";
let vaultLocFilter = "";
let vaultStatusFilter = "";

const VAULT_ZONE_GROUPS = [
  { key: "all", label: "全部", match: () => true },
  { key: "common", label: "大倉常用", match: p => (p.location || "").includes("常用") },
  { key: "water", label: "容器與水類", match: p => /(A\.容器|F\.水相關)/.test(p.location || "") },
  { key: "costume", label: "裝扮與加油棒", match: p => /(B\.裝扮|J\.加油棒|K\.加油棒)/.test(p.location || "") },
  { key: "sports", label: "體育與護具", match: p => /(體育|指壓板|巧拼|護具)/.test(p.location || "") },
  { key: "general", label: "一般道具", match: p => (p.location || "").includes("D.一般道具") },
  { key: "market", label: "市集與桌遊", match: p => /(L\.夢想市集|IKEA袋子)/.test(p.location || "") }
];

function savePropVault() {
  safeSet(PROP_VAULT_KEY, JSON.stringify(propVault));
  if (activeHub === "props") {
    const statsEl = document.getElementById("headerStats");
    if (statsEl) statsEl.textContent = `獨立道具庫 ${propVault.length} 項`;
  }
}

function addVaultPropRow(item) {
  propVault.unshift({
    id: "P" + String(Date.now()).slice(-6) + Math.floor(Math.random() * 10),
    name: (item && item.name) || "",
    category: (item && item.category) || "桌遊與趣味道具",
    qty: (item && item.qty) || "1",
    unit: (item && item.unit) || "個",
    location: (item && item.location) || "",
    status: (item && item.status) || "常備可用",
    usedIn: (item && item.usedIn) || "",
    notes: (item && item.notes) || ""
  });
  savePropVault();
  renderPropVault();
  showToast("已新增一筆常備道具列");
}

function updateVaultProp(idx, field, val) {
  if (!propVault[idx]) return;
  propVault[idx][field] = val;
  savePropVault();
}

async function deleteVaultProp(idx) {
  if (!propVault[idx]) return;
  const removed = propVault[idx];
  const nm = removed.name || "此項目";
  if (!await uiConfirm(`確定要刪除「${nm}」嗎？`)) return;
  propVault.splice(idx, 1);
  savePropVault();
  renderPropVault();
  showToast(`已刪除道具「${nm}」`, () => {
    propVault.splice(Math.min(idx, propVault.length), 0, removed);
    savePropVault();
    renderPropVault();
    showToast(`已復原道具「${nm}」`);
  });
}

function downloadPropTemplate() {
  const csv = "\uFEFF道具名稱,分類,數量,單位,存放位置,狀態,適用活動,備註\n" +
    "大臉盆,水類與容器,6,個,教會B1倉庫A架,常備可用,嘉年華/HOORAY,無破損\n" +
    "乒乓球,球類與投擲,100,顆,活動組器材箱2號,常備可用,嘉年華/夜市小遊戲,常備耗材\n" +
    "大聲公(音量放大器),計時與聲光,2,支,音控室櫃子,常備可用,嘉年華/密室逃脫,需備電池\n";
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "活動組常備道具盤點範本.csv";
  a.click();
  showToast("已下載標準盤點範本 CSV！");
}

function exportVaultCsv() {
  if (!propVault.length) { showToast("目前道具庫尚無資料可匯出"); return; }
  const q = v => '"' + String(v || "").replace(/"/g, '""') + '"';
  const rows = [["道具名稱","分類","數量","單位","存放位置","狀態","適用活動","備註"].map(q).join(",")];
  propVault.forEach(p => {
    rows.push([p.name, p.category, p.qty, p.unit, p.location, p.status, p.usedIn, p.notes].map(q).join(","));
  });
  const blob = new Blob(["\uFEFF" + rows.join("\n")], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "活動組獨立道具倉庫清單.csv";
  a.click();
  showToast(`已匯出 ${propVault.length} 項道具清單！`);
}

function savePropTrip() {
  safeSet(PROP_TRIP_KEY, JSON.stringify(propTrip));
}

function isVaultItemInTrip(vaultItem) {
  if (!vaultItem) return false;
  return propTrip.items.some(t =>
    (t.vaultId && vaultItem.id && t.vaultId === vaultItem.id) ||
    ((t.name || "").trim() === (vaultItem.name || "").trim() && (t.location || "").trim() === (vaultItem.location || "").trim())
  );
}

function toggleVaultItemToTrip(origIdx) {
  const item = propVault[origIdx];
  if (!item) return;
  const existIdx = propTrip.items.findIndex(t =>
    (t.vaultId && item.id && t.vaultId === item.id) ||
    ((t.name || "").trim() === (item.name || "").trim() && (t.location || "").trim() === (item.location || "").trim())
  );
  if (existIdx >= 0) {
    propTrip.items.splice(existIdx, 1);
    savePropTrip();
    renderPropVault();
    showToast(`已從本次出庫區移除「${item.name}」`);
    return;
  }
  propTrip.items.push({
    id: "tr_" + Date.now() + "_" + Math.floor(Math.random() * 1000),
    vaultId: item.id || "",
    name: item.name || "",
    location: (item.location || "").trim() || "未指定箱號",
    category: item.category || "其他",
    vaultQty: item.qty || "1",
    takeQty: item.qty || "1",
    unit: item.unit || "個",
    picked: false,
    returnStatus: "pending",
    note: ""
  });
  savePropTrip();
  renderPropVault();
  showToast(`已拉入本次出庫區：${item.name}（${item.location || "未指定箱號"}）`);
}

function pullProjectPropsToTrip(targetProjId) {
  const proj = (targetProjId && Array.isArray(projects) ? projects.find(p => p.id === targetProjId) : null)
    || (Array.isArray(projects) && activeProjectId ? projects.find(p => p.id === activeProjectId) : null)
    || (typeof getActiveProject === "function" ? getActiveProject() : null);
  if (!proj) {
    showToast("目前沒有選中的活動專案可比對");
    return;
  }
  const rawNames = new Set();
  const addTokens = (raw) => {
    if (!raw) return;
    if (typeof parsePropsList === "function") {
      parsePropsList(raw).forEach(n => { if (n) rawNames.add(n); });
    } else {
      String(raw).split(/[,，、\n\/]+/).map(s => s.trim()).filter(Boolean).forEach(n => rawNames.add(n));
    }
  };
  // 1. Outdoor / general project items
  if (Array.isArray(proj.items)) {
    proj.items.forEach(it => addTokens(it.props || it.equipment || ""));
  }
  // 2. Escape Room workbook propsList & borrowItems
  if (proj.eventType === "escape" && typeof ensureEscWb === "function") {
    const wb = ensureEscWb(proj);
    (wb.propsList || []).forEach(r => {
      ["clue", "s1", "s2", "s3", "s4", "s5", "s6"].forEach(k => addTokens(r[k]));
    });
    (wb.borrowItems || []).forEach(r => addTokens(r.item));
  }
  // 3. BIG DAY budget items & doc props
  if (proj.eventType === "bigday" && proj.bdDoc) {
    (proj.bdDoc.budget || []).forEach(b => addTokens(b.item));
  }
  if (!rawNames.size) {
    showToast(`專案「${proj.name || ""}」目前尚無關卡道具或物資清單可比對`);
    return;
  }
  let added = 0;
  rawNames.forEach(propName => {
    const matched = typeof matchPropInVault === "function" ? matchPropInVault(propName) : null;
    if (matched && !isVaultItemInTrip(matched)) {
      propTrip.items.push({
        id: "tr_" + Date.now() + "_" + Math.floor(Math.random() * 10000) + added,
        vaultId: matched.id || "",
        name: matched.name || propName,
        location: (matched.location || "").trim() || "未指定箱號",
        category: matched.category || "其他",
        vaultQty: matched.qty || "1",
        takeQty: matched.qty || "1",
        unit: matched.unit || "個",
        picked: false,
        returnStatus: "pending",
        note: `專案「${proj.name || ""}」需求`
      });
      added++;
    }
  });
  if (!propTrip.eventName && proj.name) propTrip.eventName = proj.name;
  savePropTrip();
  renderPropVault();
  if (added > 0) showToast(`已從「${proj.name}」比對帶入 ${added} 項大倉道具`);
  else showToast(`「${proj.name}」沒有新增的大倉對應道具（可能都已在本次分區內）`);
}

function addCustomTripItem() {
  const nameInp = document.getElementById("tripCustomName");
  const locInp = document.getElementById("tripCustomLoc");
  const qtyInp = document.getElementById("tripCustomQty");
  const name = (nameInp ? nameInp.value : "").trim();
  if (!name) { showToast("請先輸入道具名稱"); return; }
  const loc = (locInp ? locInp.value : "").trim() || "臨時追加／自備";
  const qty = (qtyInp ? qtyInp.value : "").trim() || "1";
  propTrip.items.unshift({
    id: "tr_" + Date.now() + "_" + Math.floor(Math.random() * 1000),
    vaultId: "",
    name,
    location: loc,
    category: "其他",
    vaultQty: "",
    takeQty: qty,
    unit: "個",
    picked: false,
    returnStatus: "pending",
    note: "臨時追加"
  });
  savePropTrip();
  renderPropVault();
  showToast(`已追加「${name}」至本次出庫區`);
}

function updateTripItemField(tripId, field, val) {
  const t = propTrip.items.find(x => x.id === tripId);
  if (!t) return;
  t[field] = val;
  savePropTrip();
}

function toggleTripPicked(tripId) {
  const t = propTrip.items.find(x => x.id === tripId);
  if (!t) return;
  t.picked = !t.picked;
  savePropTrip();
  renderPropVault();
}

function setTripReturnStatus(tripId, status) {
  const t = propTrip.items.find(x => x.id === tripId);
  if (!t) return;
  t.returnStatus = t.returnStatus === status ? "pending" : status;
  if (t.vaultId && (t.returnStatus === "consumed" || t.returnStatus === "damaged")) {
    const v = propVault.find(x => x.id === t.vaultId);
    if (v) {
      v.status = t.returnStatus === "consumed" ? "需補貨" : "損壞待修";
      savePropVault();
    }
  } else if (t.vaultId && t.returnStatus === "returned") {
    const v = propVault.find(x => x.id === t.vaultId);
    if (v && v.status === "外借中") {
      v.status = "常備可用";
      savePropVault();
    }
  }
  savePropTrip();
  renderPropVault();
}

function removeTripItem(tripId) {
  const idx = propTrip.items.findIndex(x => x.id === tripId);
  if (idx < 0) return;
  const removed = propTrip.items[idx];
  propTrip.items.splice(idx, 1);
  savePropTrip();
  renderPropVault();
  showToast(`已從出庫區移除「${removed.name || "項目"}」`, () => {
    propTrip.items.splice(Math.min(idx, propTrip.items.length), 0, removed);
    savePropTrip();
    renderPropVault();
    showToast(`已復原「${removed.name || "項目"}」至出庫區`);
  });
}

function markBoxAllReturned(locName) {
  let cnt = 0;
  propTrip.items.forEach(t => {
    if (((t.location || "").trim() || "未指定箱號") === locName && t.returnStatus === "pending") {
      t.returnStatus = "returned";
      cnt++;
    }
  });
  savePropTrip();
  renderPropVault();
  if (cnt > 0) showToast(`「${locName}」已全部標記歸還（${cnt} 項）`);
}

function copyTripUnreturnedText() {
  const pending = propTrip.items.filter(t => t.returnStatus === "pending");
  const abnormal = propTrip.items.filter(t => t.returnStatus === "consumed" || t.returnStatus === "damaged");
  if (!pending.length && !abnormal.length) {
    showToast("目前全部道具皆已歸還原箱，無異常項目！");
    return;
  }
  const title = propTrip.eventName ? `【${propTrip.eventName} 道具歸還追蹤】` : "【本次活動道具歸還追蹤】";
  const lines = [title];
  if (pending.length) {
    lines.push("", `尚未歸還（${pending.length} 項）：`);
    const byLoc = {};
    pending.forEach(t => {
      const k = (t.location || "").trim() || "未指定箱號";
      (byLoc[k] = byLoc[k] || []).push(`${t.name} × ${t.takeQty}${t.unit || ""}${t.note ? `（${t.note}）` : ""}`);
    });
    Object.keys(byLoc).forEach(loc => {
      lines.push(`▸ ${loc}：${byLoc[loc].join("、")}`);
    });
  }
  if (abnormal.length) {
    lines.push("", `需補貨／待修（${abnormal.length} 項）：`);
    abnormal.forEach(t => {
      const tag = t.returnStatus === "consumed" ? "消耗用完（需補貨）" : "損壞待修";
      lines.push(`▸ [${tag}] ${t.name}（原位：${t.location}）`);
    });
  }
  const text = lines.join("\n");
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(() => showToast("已複製未歸還與異常清單，可直接貼到群組！"));
  } else {
    showToast("請手動複製清單內容");
  }
}

async function clearPropTripZone() {
  if (!propTrip.items.length) return;
  const pendingCnt = propTrip.items.filter(t => t.returnStatus === "pending").length;
  const msg = pendingCnt > 0
    ? `目前還有 ${pendingCnt} 項尚未標記歸還，確定要結案並清空本次活動出庫區嗎？（大倉母庫資料不會受影響）`
    : `全部道具已點收完成！確定要結案清空本次活動出庫區，準備下一場活動嗎？`;
  if (!await uiConfirm(msg)) return;
  const snapshot = JSON.parse(JSON.stringify(propTrip));
  propTrip = { eventName: "", mode: "pick", returnFilter: "all", items: [] };
  savePropTrip();
  renderPropVault();
  showToast(`已清空本次出庫區（${snapshot.items.length} 項）`, () => {
    propTrip = snapshot;
    savePropTrip();
    renderPropVault();
    showToast(`已復原出庫區（${snapshot.items.length} 項）`);
  });
}

function openPropImportModal() {
  const body = document.getElementById("propImportModalBody");
  if (!body) return;
  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>📥 匯入道具盤點資料</h2>
        <div style="font-size:12px;color:var(--muted);">支援標準 8 欄清冊，也支援「大倉分箱欄式表」（像學青活動組-大倉物資管理 Excel 直接整張複製貼上）</div>
      </div>
      <button class="close-btn" onclick="closeModal('propImportModal')">×</button>
    </div>
    <div style="background:var(--surface-2,#F8FAFC);border:1px solid var(--border);border-radius:12px;padding:12px;margin-bottom:12px;font-size:12.5px;color:var(--text);">
      <div style="display:flex;gap:12px;flex-wrap:wrap;align-items:center;margin-bottom:8px;">
        <label style="display:inline-flex;align-items:center;gap:5px;cursor:pointer;font-weight:700;">
          <input type="radio" name="propImportFormat" value="auto" checked onchange="previewPropImport()" /> 自動辨識格式
        </label>
        <label style="display:inline-flex;align-items:center;gap:5px;cursor:pointer;">
          <input type="radio" name="propImportFormat" value="rows" onchange="previewPropImport()" /> 標準 8 欄清冊（每列一項）
        </label>
        <label style="display:inline-flex;align-items:center;gap:5px;cursor:pointer;">
          <input type="radio" name="propImportFormat" value="columns" onchange="previewPropImport()" /> 大倉欄式分箱表（每欄一箱）
        </label>
      </div>
      <div style="display:flex;gap:12px;flex-wrap:wrap;align-items:center;margin-bottom:10px;padding-top:8px;border-top:1px dashed var(--border);">
        <span style="font-weight:700;color:var(--muted);">重複處理：</span>
        <label style="display:inline-flex;align-items:center;gap:5px;cursor:pointer;">
          <input type="radio" name="propImportMode" value="merge" checked onchange="previewPropImport()" /> 合併去重（同品名＋同位置更新，其餘新增）
        </label>
        <label style="display:inline-flex;align-items:center;gap:5px;cursor:pointer;color:var(--danger-fg,#b91c1c);">
          <input type="radio" name="propImportMode" value="replace" onchange="previewPropImport()" /> 完全覆蓋目前道具庫
        </label>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button type="button" class="reset-btn" onclick="downloadPropTemplate()">📄 下載 8 欄盤點範本 (.csv)</button>
        <button type="button" class="reset-btn" style="background:var(--primary-light);color:var(--primary);" onclick="const inp=document.getElementById('propCsvFileInput');if(inp){inp.value='';inp.click();}">📂 選擇 CSV／TSV 檔案匯入</button>
        <input id="propCsvFileInput" type="file" accept=".csv,.tsv,.txt" style="position:fixed;left:-9999px;width:1px;height:1px;opacity:0;" onchange="handlePropFileUpload(event)" />
        <button type="button" class="reset-btn" onclick="resetVaultToDefaultDacang()">🔄 同步內建大倉 156 項</button>
      </div>
    </div>
    <div class="form-field">
      <label>直接貼上 Excel / Google Sheets 儲存格內容：</label>
      <textarea id="propPasteArea" style="min-height:150px;font-family:ui-monospace,monospace;font-size:12.5px;" placeholder="標準列式範例（Tab 或逗號分隔）：&#10;大臉盆&#9;水類與容器&#9;6&#9;個&#9;大白箱｜A.容器&#9;常備可用&#9;嘉年華&#9;無破損&#10;&#10;或直接全選複製「學青活動組-大倉物資管理.xlsx」的【活動道具分類】整張表貼進來！" oninput="previewPropImport()"></textarea>
    </div>
    <div id="propImportPreview" style="font-size:12.5px;color:var(--muted);margin:6px 0 4px;min-height:20px;"></div>
    <div class="card-actions" style="margin-top:12px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('propImportModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="importPropsFromPaste()">✅ 確認匯入道具庫</button>
    </div>
  `;
  document.getElementById("propImportModal").classList.add("open");
}

function splitPropRow(line, sep) {
  if (sep === "\t") return line.split("\t").map(c => c.trim());
  return line.split(/,(?=(?:(?:[^"]*"){2})*[^"]*$)/).map(c => c.trim().replace(/^"|"$/g, "").replace(/""/g, '"'));
}

function parsePropNameQty(raw) {
  const s = String(raw || "").trim();
  const mBoard = s.match(/^(.+?)-([大小])(\d+)$/);
  if (mBoard) return { name: `${mBoard[1]}（${mBoard[2]}）`, qty: mBoard[3], unit: "片", extraNote: "" };
  const mStar = s.match(/^(.+?)[\*×](\d+|[nN])$/);
  if (mStar) {
    const q = mStar[2];
    if (q.toLowerCase() === "n") return { name: mStar[1].trim(), qty: "多數", unit: "個", extraNote: "原表標記 *n" };
    return { name: mStar[1].trim(), qty: q, unit: "個", extraNote: "" };
  }
  return { name: s, qty: "1", unit: "個", extraNote: "" };
}

function inferPropCategoryByBin(binName, itemName) {
  const b = String(binName || "");
  const n = String(itemName || "");
  if (/(水桶|水槍|水管|水球|臉盆|水瓢|勺子|量杯|噴水|噴嘴|雨衣|泳圈|泳池|菜瓜布|抹布|鋼杯|鋼盆|篩子|塑膠杯|杯架|軟瓶|小容器|酒精瓶|平底鍋)/.test(n)) return "水類與容器";
  if (/(搶答鈴|哨子|計分板|計步器|紅白旗|充氣樂器)/.test(n)) return "計時與聲光";
  if (/(帽|面具|馬臉|鵝頭|頭套|學士服|墨鏡|圍裙|領結|拳擊手套|護目面罩|防疫面罩|染髮噴霧|救生衣|號碼衣|值星背帶|加油棒)/.test(n)) return "裝扮與頭飾";
  if (/(指壓板|巧拼|護具|繩|緞帶|封鎖線|角錐|鐵鍊|魔鬼氈|搶尾巴)/.test(n)) return "繩索與障礙";
  if (!/吹塵球/.test(n) && /(球|拍|呼拉圈|飛盤|沙包|手足球門|套圈圈|釣竿)/.test(n)) return "球類與體育";
  if (/(野餐墊|餐檯布|白板|展示架|海報套|打氣筒|充氣機|吹塵球|道具鏟子|曬衣夾|布)/.test(n)) return "場佈與工具";
  if (/(文具|麥克筆|塑膠袋|夾鏈袋|紙杯|紙碗|紙盤|餐具|手套|口罩|氣球|拉砲|貼紙|竹筷|橡皮筋|紙鈔|玩具鈔|L夾|資料夾|墨汁|宣紙|點數卡|涼感噴霧|海綿|泡泡|羽毛)/.test(n)) return "消耗品與文具";
  if (/(容器|水相關)/.test(b)) return "水類與容器";
  if (/(裝扮)/.test(b)) return "裝扮與頭飾";
  if (/(體育)/.test(b)) return "球類與體育";
  return "桌遊與趣味道具";
}

function parsePropLines(rawText, formatMode = "auto") {
  const rawLines = (rawText || "").replace(/^\uFEFF/, "").split(/\r?\n/).filter(l => l.trim() !== "");
  if (!rawLines.length) return [];
  const sep = rawLines[0].includes("\t") ? "\t" : ",";
  const matrix = rawLines.map(l => splitPropRow(l, sep));

  let useColumns = formatMode === "columns";
  if (formatMode === "auto") {
    const headBlob = matrix.slice(0, 2).flat().join(" ");
    const hasBinHeader = /(大白箱|IKEA袋子|[A-L]\.[\u4e00-\u9fa5])/.test(headBlob);
    const isStdHeader = /^(道具名稱|品名|name)$/i.test(matrix[0][0] || "");
    if (hasBinHeader && !isStdHeader) useColumns = true;
  }

  const added = [];
  if (useColumns) {
    let headerRowIdx = 0;
    const r0Blob = (matrix[0] || []).join(" ");
    let topZoneRow = null;
    if (/大白箱|IKEA袋子/.test(r0Blob) && matrix.length >= 2 && /[A-L]\.|常用/.test((matrix[1] || []).join(" "))) {
      topZoneRow = matrix[0];
      headerRowIdx = 1;
    }
    const headers = matrix[headerRowIdx] || [];
    const colCount = Math.max(headers.length, topZoneRow ? topZoneRow.length : 0);
    for (let c = 0; c < colCount; c++) {
      const h = (headers[c] || "").trim();
      const topH = topZoneRow ? (topZoneRow[c] || "").trim() : "";
      const binName = h || topH;
      if (!binName) continue;
      let loc = binName;
      if (binName === "常用") loc = "大倉｜常用";
      else if (binName === "IKEA袋子" || topH === "IKEA袋子") loc = "IKEA袋子";
      else if (!binName.includes("｜")) loc = `大白箱｜${binName}`;
      for (let r = headerRowIdx + 1; r < matrix.length; r++) {
        const cell = (matrix[r][c] || "").trim();
        if (!cell) continue;
        const parsed = parsePropNameQty(cell);
        added.push({
          id: "P" + String(Date.now()).slice(-5) + "_" + c + "_" + r,
          name: parsed.name,
          category: inferPropCategoryByBin(binName, parsed.name),
          qty: parsed.qty,
          unit: parsed.unit,
          location: loc,
          status: "常備可用",
          usedIn: "",
          notes: parsed.extraNote ? `${parsed.extraNote}；大倉物資匯入` : "大倉物資匯入"
        });
      }
    }
    return added;
  }

  matrix.forEach((cols, idx) => {
    if (idx === 0 && /^(道具名稱|品名|name)$/i.test(cols[0] || "")) return;
    if (!cols[0]) return;
    const parsedName = (!cols[2] && /[\*×]|-[大小]\d+$/.test(cols[0])) ? parsePropNameQty(cols[0]) : { name: cols[0], qty: cols[2] || "1", unit: cols[3] || "個", extraNote: "" };
    added.push({
      id: "P" + String(Date.now()).slice(-5) + idx,
      name: parsedName.name,
      category: PROP_CATS.includes(cols[1]) ? cols[1] : inferPropCategoryByBin(cols[4] || "", parsedName.name),
      qty: cols[2] || parsedName.qty || "1",
      unit: cols[3] || parsedName.unit || "個",
      location: cols[4] || "",
      status: normalizePropStatus(cols[5]),
      usedIn: cols[6] || "",
      notes: cols[7] || parsedName.extraNote || ""
    });
  });
  return added;
}

function getSelectedPropImportOpts() {
  const fmtEl = document.querySelector('input[name="propImportFormat"]:checked');
  const modeEl = document.querySelector('input[name="propImportMode"]:checked');
  return {
    format: fmtEl ? fmtEl.value : "auto",
    mode: modeEl ? modeEl.value : "merge"
  };
}

function applyParsedPropsToVault(parsed, mode) {
  if (mode === "replace") {
    propVault = parsed;
    return { added: parsed.length, updated: 0 };
  }
  const keyOf = p => `${(p.name || "").trim().toLowerCase()}||${(p.location || "").trim().toLowerCase()}`;
  const indexMap = new Map();
  propVault.forEach((p, idx) => indexMap.set(keyOf(p), idx));
  let added = 0, updated = 0;
  const toPrepend = [];
  parsed.forEach(item => {
    const k = keyOf(item);
    if (indexMap.has(k)) {
      const idx = indexMap.get(k);
      propVault[idx] = { ...propVault[idx], ...item, id: propVault[idx].id };
      updated++;
    } else {
      toPrepend.push(item);
      added++;
    }
  });
  if (toPrepend.length) propVault = toPrepend.concat(propVault);
  return { added, updated };
}

function previewPropImport() {
  const ta = document.getElementById("propPasteArea");
  const prev = document.getElementById("propImportPreview");
  if (!ta || !prev) return;
  const raw = ta.value || "";
  if (!raw.trim()) { prev.textContent = ""; return; }
  const { format, mode } = getSelectedPropImportOpts();
  const parsed = parsePropLines(raw, format);
  if (!parsed.length) {
    prev.innerHTML = `<span style="color:var(--danger-fg,#b91c1c);">⚠️ 尚未偵測到有效道具，請確認格式或切換上方「標準 8 欄／大倉欄式」選項</span>`;
    return;
  }
  if (mode === "replace") {
    prev.innerHTML = `<span style="color:var(--primary);font-weight:700;">預覽：偵測到 ${parsed.length} 項道具（將覆蓋目前 ${propVault.length} 項）</span>`;
    return;
  }
  const existingKeys = new Set(propVault.map(p => `${(p.name || "").trim().toLowerCase()}||${(p.location || "").trim().toLowerCase()}`));
  let addCnt = 0, updCnt = 0;
  parsed.forEach(item => {
    const k = `${(item.name || "").trim().toLowerCase()}||${(item.location || "").trim().toLowerCase()}`;
    if (existingKeys.has(k)) updCnt++; else addCnt++;
  });
  prev.innerHTML = `<span style="color:var(--primary);font-weight:700;">預覽：偵測到 ${parsed.length} 項道具（預計新增 ${addCnt} 項、更新 ${updCnt} 項）</span>`;
}

async function resetVaultToDefaultDacang() {
  if (!await uiConfirm(`確定要同步為內建大倉清冊（${DEFAULT_PROP_VAULT_ITEMS.length} 項，含大白箱 A–L 與 IKEA 袋子）嗎？同品名同位置會更新為大倉最新版本，你自行新增的其他道具會保留。`)) return;
  const res = applyParsedPropsToVault(JSON.parse(JSON.stringify(DEFAULT_PROP_VAULT_ITEMS)), "merge");
  savePropVault();
  closeModal("propImportModal");
  renderPropVault();
  showToast(`已同步大倉清冊：新增 ${res.added} 項、更新 ${res.updated} 項`);
}

async function importPropsFromPaste() {
  const ta = document.getElementById("propPasteArea");
  if (!ta) return;
  const { format, mode } = getSelectedPropImportOpts();
  const parsed = parsePropLines(ta.value, format);
  if (!parsed.length) { showToast("未偵測到有效道具列，請確認格式"); return; }
  if (mode === "replace" && !await uiConfirm(`確定要用這 ${parsed.length} 項完全覆蓋目前道具庫（${propVault.length} 項）嗎？`)) return;
  const res = applyParsedPropsToVault(parsed, mode);
  savePropVault();
  closeModal("propImportModal");
  renderPropVault();
  showToast(mode === "replace" ? `已覆蓋匯入 ${res.added} 項道具！` : `匯入完成：新增 ${res.added} 項、更新 ${res.updated} 項！`);
}

function handlePropFileUpload(e) {
  const file = e.target.files && e.target.files[0];
  if (!file) return;
  const { format, mode } = getSelectedPropImportOpts();
  const reader = new FileReader();
  reader.onload = async ev => {
    const parsed = parsePropLines(String(ev.target.result || ""), format);
    if (!parsed.length) { showToast("檔案中無有效道具資料"); return; }
    if (mode === "replace" && !await uiConfirm(`確定要用 ${file.name}（${parsed.length} 項）覆蓋目前道具庫嗎？`)) return;
    const res = applyParsedPropsToVault(parsed, mode);
    savePropVault();
    closeModal("propImportModal");
    renderPropVault();
    showToast(mode === "replace" ? `已從 ${file.name} 覆蓋匯入 ${res.added} 項！` : `已從 ${file.name} 新增 ${res.added} 項、更新 ${res.updated} 項！`);
  };
  reader.readAsText(file, "utf-8");
  e.target.value = "";
}

function renderPropTripZoneHtml(locOptions) {
  const items = propTrip.items || [];
  const pickedCnt = items.filter(t => t.picked).length;
  const returnedCnt = items.filter(t => t.returnStatus === "returned").length;
  const pendingCnt = items.filter(t => t.returnStatus === "pending").length;
  const abnormalCnt = items.filter(t => t.returnStatus === "consumed" || t.returnStatus === "damaged").length;
  const mode = propTrip.mode === "return" ? "return" : "pick";
  const rFilter = propTrip.returnFilter || "all";

  const visibleItems = items.filter(t => {
    if (mode !== "return") return true;
    if (rFilter === "pending") return t.returnStatus === "pending";
    if (rFilter === "abnormal") return t.returnStatus === "consumed" || t.returnStatus === "damaged";
    return true;
  });

  const grouped = new Map();
  visibleItems.forEach(t => {
    const loc = (t.location || "").trim() || "未指定箱號";
    if (!grouped.has(loc)) grouped.set(loc, []);
    grouped.get(loc).push(t);
  });
  const groupKeys = Array.from(grouped.keys());

  return `
    <div class="trip-head-card">
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
        <input type="text" class="search-input" style="flex:1;min-width:200px;padding:8px 12px;font-size:13.5px;" placeholder="輸入本次活動名稱（例：2026 秋日嘉年華）..." value="${esc(propTrip.eventName || "")}" oninput="propTrip.eventName=this.value;savePropTrip()" />
        <select id="tripSourceProjSel" class="sort-select" style="min-width:138px;flex:0 0 auto;" title="選擇要帶入道具的活動專案">
          ${(Array.isArray(projects) ? projects.filter(p => !p.isArchived) : []).map(p => `<option value="${esc(p.id)}" ${p.id === activeProjectId ? "selected" : ""}>${esc(p.name || p.id)}</option>`).join("")}
        </select>
        <button type="button" class="btn btn-outline" onclick="pullProjectPropsToTrip(document.getElementById('tripSourceProjSel')?.value)">帶入此專案道具</button>
        <button type="button" class="btn btn-outline" onclick="copyTripUnreturnedText()">📋 複製未歸還／異常名單</button>
        <button type="button" class="reset-btn" style="color:var(--danger-fg,#b91c1c);" onclick="clearPropTripZone()">結案清空本次分區</button>
      </div>

      <div class="trip-mode-bar">
        <button type="button" class="trip-mode-btn ${mode === "pick" ? "active" : ""}" onclick="propTrip.mode='pick';savePropTrip();renderPropVault();">${VAULT_ICON_TRUCK} 領料出車模式（已打包 ${pickedCnt}/${items.length}）</button>
        <button type="button" class="trip-mode-btn ${mode === "return" ? "active" : ""}" onclick="propTrip.mode='return';savePropTrip();renderPropVault();">${VAULT_ICON_BOX} 照原箱號歸還模式（已歸還 ${returnedCnt}/${items.length}）</button>
        ${mode === "return" ? `
          <div style="display:flex;gap:6px;flex-wrap:wrap;margin-left:auto;">
            <button type="button" class="reset-btn" style="${rFilter === "all" ? "background:var(--primary-light);color:var(--primary);font-weight:700;" : ""}" onclick="propTrip.returnFilter='all';savePropTrip();renderPropVault();">全部（${items.length}）</button>
            <button type="button" class="reset-btn" style="${rFilter === "pending" ? "background:#FEE2E2;color:#B91C1C;font-weight:700;" : ""}" onclick="propTrip.returnFilter='pending';savePropTrip();renderPropVault();">尚未歸還（${pendingCnt}）</button>
            <button type="button" class="reset-btn" style="${rFilter === "abnormal" ? "background:#FEF3C7;color:#B45309;font-weight:700;" : ""}" onclick="propTrip.returnFilter='abnormal';savePropTrip();renderPropVault();">需補貨／待修（${abnormalCnt}）</button>
          </div>
        ` : ""}
      </div>

      <div style="display:flex;gap:7px;flex-wrap:wrap;align-items:center;padding-top:8px;border-top:1px dashed var(--border);">
        <select id="tripCustomLoc" class="sort-select" style="min-width:155px;flex:0 0 auto;">
          ${locOptions.map(l => `<option value="${esc(l)}">${esc(l)}</option>`).join("")}
          <option value="臨時追加／自備">臨時追加／自備</option>
        </select>
        <input id="tripCustomName" type="text" class="search-input" style="flex:1;min-width:160px;padding:7px 10px;font-size:13px;" placeholder="臨時追加不在清冊上的道具（按 Enter 新增）..." onkeydown="if(event.key==='Enter'){event.preventDefault();addCustomTripItem();}" />
        <input id="tripCustomQty" type="text" inputmode="numeric" class="search-input" style="width:72px;flex:0 0 auto;padding:7px 9px;font-size:13px;" value="1" placeholder="數量" />
        <button type="button" class="btn btn-primary" style="padding:7px 14px;font-size:13px;" onclick="addCustomTripItem()">＋ 追加項目</button>
      </div>
    </div>

    ${items.length === 0 ? `
      <div class="vault-empty">
        <div class="vault-empty-icon">${VAULT_ICON_TRUCK_LG}</div>
        <h3>本次活動出庫區目前是空的</h3>
        <p>可切換回「大倉總庫存」點選各道具左側的「＋ 拉入本次」，或點上方「從目前專案帶入比對道具」自動整理出本次要帶的器材；活動結束後切到「照原箱號歸還模式」，就會依大白箱與收納分類逐項比對歸還。</p>
        <div class="vault-empty-actions">
          <button type="button" class="btn btn-primary" onclick="vaultSubTab='inventory';renderPropVault();">回到大倉總庫存挑選道具</button>
          <button type="button" class="btn btn-outline" onclick="pullProjectPropsToTrip(document.getElementById('tripSourceProjSel')?.value)">從選定專案帶入比對道具</button>
        </div>
      </div>
    ` : groupKeys.length === 0 ? `
      <div class="vault-empty">
        <h3>此篩選條件下沒有項目</h3>
        <p>目前沒有符合條件的道具，點上方「全部」可檢視完整歸還清單。</p>
      </div>
    ` : groupKeys.map(loc => {
      const boxItems = grouped.get(loc);
      const boxDoneCnt = mode === "return"
        ? boxItems.filter(t => t.returnStatus !== "pending").length
        : boxItems.filter(t => t.picked).length;
      const allBoxDone = boxItems.length > 0 && boxDoneCnt === boxItems.length;
      return `
        <div class="trip-box-card">
          <div class="trip-box-head ${allBoxDone ? "box-done" : ""}">
            <span>${esc(loc)}（${mode === "return" ? `已點收 ${boxDoneCnt}/${boxItems.length}` : `已打包 ${boxDoneCnt}/${boxItems.length}`}）</span>
            ${mode === "return" && !allBoxDone ? `<button type="button" class="reset-btn" style="font-size:12px;" onclick="markBoxAllReturned('${esc(loc).replace(/'/g, "\\'")}')">✓ 整箱標記已歸還</button>` : ""}
          </div>
          <div>
            ${boxItems.map(t => {
              const rowCls = mode === "return" ? `st-${t.returnStatus}` : (t.picked ? "st-returned" : "");
              return `
                <div class="trip-item-row ${rowCls}">
                  ${mode === "pick" ? `
                    <input type="checkbox" class="trip-pick-chk" ${t.picked ? "checked" : ""} onchange="toggleTripPicked('${escJs(t.id)}')" />
                  ` : ""}
                  <div style="flex:1;min-width:160px;">
                    <div style="font-weight:800;font-size:14px;color:var(--text);">${esc(t.name)}</div>
                    <div style="font-size:12px;color:var(--muted);margin-top:2px;">
                      原位：${esc(t.location)}${t.vaultQty ? `｜大倉現有 ${esc(t.vaultQty)} ${esc(t.unit || "")}` : ""}
                    </div>
                  </div>
                  <div style="display:flex;align-items:center;gap:6px;">
                    <span style="font-size:12px;color:var(--muted);">本次</span>
                    <input type="text" inputmode="numeric" class="vault-inp" style="width:62px;text-align:center;" value="${esc(t.takeQty)}" oninput="updateTripItemField('${escJs(t.id)}','takeQty',this.value)" />
                    <input type="text" class="vault-inp" style="width:120px;" value="${esc(t.note || "")}" placeholder="備註（哪一關借用）" oninput="updateTripItemField('${escJs(t.id)}','note',this.value)" />
                  </div>
                  ${mode === "return" ? `
                    <div class="trip-status-group">
                      <button type="button" class="trip-status-btn ${t.returnStatus === "returned" ? "on-returned" : ""}" onclick="setTripReturnStatus('${escJs(t.id)}','returned')">${t.returnStatus === "returned" ? "✓ 已歸還原箱" : "已歸還"}</button>
                      <button type="button" class="trip-status-btn ${t.returnStatus === "consumed" ? "on-consumed" : ""}" onclick="setTripReturnStatus('${escJs(t.id)}','consumed')">消耗用完</button>
                      <button type="button" class="trip-status-btn ${t.returnStatus === "damaged" ? "on-damaged" : ""}" onclick="setTripReturnStatus('${escJs(t.id)}','damaged')">損壞待修</button>
                    </div>
                  ` : `
                    <button type="button" class="reset-btn" style="padding:4px 8px;color:var(--danger-fg);" onclick="removeTripItem('${escJs(t.id)}')" title="移出本次分區">✕</button>
                  `}
                </div>
              `;
            }).join("")}
          </div>
        </div>
      `;
    }).join("")}
  `;
}

function renderPropVault() {
  const el = document.getElementById("propVaultContainer");
  if (!el) return;
  const totalItems = propVault.length;
  const readyCount = propVault.filter(p => normalizePropStatus(p.status) === "常備可用").length;
  const needAction = propVault.filter(p => {
    const n = normalizePropStatus(p.status);
    return n === "需補貨" || n === "損壞待修";
  }).length;
  const tripCount = (propTrip.items || []).length;
  const tripPending = (propTrip.items || []).filter(t => t.returnStatus === "pending").length;
  const locOptions = Array.from(new Set(propVault.map(p => (p.location || "").trim()).filter(Boolean)));

  const activeZoneDef = VAULT_ZONE_GROUPS.find(z => z.key === vaultZoneGroup) || VAULT_ZONE_GROUPS[0];
  const filtered = propVault.map((p, origIdx) => ({ p, origIdx })).filter(({ p }) => {
    if (vaultZoneGroup !== "all" && !activeZoneDef.match(p)) return false;
    if (vaultCatFilter && p.category !== vaultCatFilter) return false;
    if (vaultLocFilter && (p.location || "").trim() !== vaultLocFilter) return false;
    if (vaultStatusFilter && normalizePropStatus(p.status) !== vaultStatusFilter) return false;
    if (vaultSearch) {
      const q = vaultSearch.toLowerCase();
      const blob = [p.name, p.category, p.location, p.usedIn, p.notes].join(" ").toLowerCase();
      if (!blob.includes(q)) return false;
    }
    return true;
  });

  el.innerHTML = `
    <div class="vault-hero">
      <div>
        <h2>🧰 活動組大倉道具倉庫（常備實體器材）</h2>
        <p>已完整收錄「學青活動組-大倉物資管理」全部 14 區（大倉常用、大白箱 A–L、IKEA 袋子）。出活動前可把本次需要的道具拉入獨立分區，撤場時依原箱號逐項比對歸還。</p>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="btn btn-primary" onclick="openPropImportModal()">📥 匯入道具（Excel／CSV）</button>
        <button class="btn btn-outline" onclick="downloadPropTemplate()">📄 下載盤點範本</button>
      </div>
    </div>

    <details style="margin:0 0 14px;background:var(--surface-2,#F8FAFC);border:1px solid var(--border);border-radius:12px;padding:10px 14px;font-size:13px;line-height:1.6;">
      <summary style="cursor:pointer;font-weight:700;color:var(--primary);">📋 大倉道具管理原則（外借規範＆購買評估｜借用洽若晴或苡瑄）</summary>
      <div style="margin-top:8px;display:grid;gap:8px;color:var(--text);">
        <div><strong>【道具外借原則】</strong>活動組道具屬於教會資產，恕不外借。僅供「教會活動」使用（例如小組餐會可借，借去公司或學校不可），如需借用請先告知若晴或苡瑄。</div>
        <div><strong>【購買道具原則】</strong>1. 價格與實用性（是否常用、耐用，或目前沒有／需取代的道具）　2. 可收納性。若想購買價格較高或較獨特的道具，請先提報給若晴或苡瑄。</div>
      </div>
    </details>

    <div class="vault-kpis">
      <div class="vault-kpi"><div class="vault-kpi-label">大倉品項數</div><div class="vault-kpi-val">${totalItems}</div></div>
      <div class="vault-kpi"><div class="vault-kpi-label"><span class="v-dot v-dot-ok"></span>常備可用</div><div class="vault-kpi-val">${readyCount}</div></div>
      <div class="vault-kpi"><div class="vault-kpi-label"><span class="v-dot v-dot-warn"></span>待補貨／待修</div><div class="vault-kpi-val">${needAction}</div></div>
      <div class="vault-kpi" style="cursor:pointer;" onclick="vaultSubTab='trip';renderPropVault();"><div class="vault-kpi-label"><span class="v-dot v-dot-loan"></span>本次活動出庫區</div><div class="vault-kpi-val">${tripCount}${tripPending ? ` <span style="font-size:12px;color:var(--muted);">(${tripPending}未歸)</span>` : ""}</div></div>
    </div>

    <div class="vault-subtabs">
      <button type="button" class="vault-subtab ${vaultSubTab === "inventory" ? "active" : ""}" onclick="vaultSubTab='inventory';renderPropVault();">
        ${VAULT_ICON_BOX} 大倉總庫存 <span class="v-badge">${totalItems}</span>
      </button>
      <button type="button" class="vault-subtab ${vaultSubTab === "trip" ? "active" : ""}" onclick="vaultSubTab='trip';renderPropVault();">
        ${VAULT_ICON_TRUCK} 本次活動出庫／歸還區 <span class="v-badge">${tripCount}</span>
      </button>
    </div>

    ${vaultSubTab === "trip" ? renderPropTripZoneHtml(locOptions) : `
      <div style="display:flex;gap:6px;flex-wrap:wrap;margin:0 0 12px;">
        ${VAULT_ZONE_GROUPS.map(z => {
          const cnt = z.key === "all" ? propVault.length : propVault.filter(z.match).length;
          const isAct = vaultZoneGroup === z.key;
          return `<button type="button" class="reset-btn" style="border-radius:999px;padding:6px 12px;font-size:12.5px;${isAct ? "background:var(--primary);color:#fff;border-color:var(--primary);font-weight:700;" : ""}" onclick="vaultZoneGroup='${z.key}';vaultLocFilter='';renderPropVault();">${z.label}（${cnt}）</button>`;
        }).join("")}
      </div>
      <div class="vault-toolbar">
        <input id="vaultSearchInput" class="search-input" style="padding:8px 12px;font-size:13.5px;min-width:190px;" type="search" placeholder="搜尋道具名稱、箱號、備註..." value="${esc(vaultSearch)}" oninput="vaultSearch=this.value;_debouncedVaultRender()" />
        <select class="sort-select" style="min-width:150px;flex:0 0 auto;" onchange="vaultLocFilter=this.value;renderPropVault()">
          <option value="">全部箱號／位置（${locOptions.length}）</option>
          ${locOptions.map(loc => `<option value="${esc(loc)}" ${vaultLocFilter === loc ? "selected" : ""}>${esc(loc)}</option>`).join("")}
        </select>
        <select class="sort-select" style="min-width:130px;flex:0 0 auto;" onchange="vaultCatFilter=this.value;renderPropVault()">
          <option value="">全部分類</option>
          ${PROP_CATS.map(c => `<option value="${c}" ${vaultCatFilter === c ? "selected" : ""}>${c}</option>`).join("")}
        </select>
        <select class="sort-select" style="min-width:130px;flex:0 0 auto;" onchange="vaultStatusFilter=this.value;renderPropVault()">
          <option value="">全部狀態</option>
          ${PROP_STATUSES.map(s => `<option value="${s}" ${vaultStatusFilter === s ? "selected" : ""}>${s}</option>`).join("")}
        </select>
        <button class="btn btn-primary" style="padding:8px 14px;font-size:13px;" onclick="addVaultPropRow()">＋ 新增單筆</button>
        <button class="btn btn-outline" style="padding:8px 14px;font-size:13px;" onclick="exportVaultCsv()">📤 匯出 CSV</button>
      </div>

      ${totalItems === 0 ? `
        <div class="vault-empty">
          <div class="vault-empty-icon">📦</div>
          <h3>道具倉庫已就緒，等待盤點資料匯入</h3>
          <p>可直接貼上 Excel 表格、上傳 CSV，或匯入內建的大倉 156 項清冊。</p>
          <div class="vault-empty-actions">
            <button class="btn btn-primary" onclick="openPropImportModal()">📥 貼上 Excel ／ 匯入 CSV</button>
            <button class="btn btn-outline" onclick="resetVaultToDefaultDacang()">🔄 載入內建大倉 156 項</button>
            <button class="btn btn-outline" onclick="addVaultPropRow()">＋ 手動新增一筆</button>
          </div>
        </div>
      ` : `
        <div style="font-size:12.5px;color:var(--muted);margin:0 0 8px;">目前顯示 <strong>${filtered.length}</strong> / ${totalItems} 項道具${vaultLocFilter ? `（位置：${esc(vaultLocFilter)}）` : ""}</div>
        <div class="vault-table-wrap">
          <table class="vault-table">
            <thead>
              <tr>
                <th style="width:96px;">本次出庫</th>
                <th style="width:170px;">道具名稱</th>
                <th style="width:126px;">分類</th>
                <th style="width:72px;">數量</th>
                <th style="width:58px;">單位</th>
                <th style="width:150px;">存放位置</th>
                <th style="width:128px;">狀態</th>
                <th style="width:120px;">適用活動</th>
                <th>備註</th>
                <th style="width:42px;"></th>
              </tr>
            </thead>
            <tbody>
              ${filtered.length ? filtered.map(({ p, origIdx }) => {
                const inTrip = isVaultItemInTrip(p);
                const curSt = normalizePropStatus(p.status);
                const stCls = propStatusCssClass(curSt);
                return `
                <tr>
                  <td><button type="button" class="vault-pull-btn ${inTrip ? "pulled" : ""}" onclick="toggleVaultItemToTrip(${origIdx})">${inTrip ? "✓ 已拉入" : "＋ 拉入本次"}</button></td>
                  <td><input class="vault-inp" style="font-weight:700;" value="${esc(p.name)}" placeholder="輸入品名..." oninput="updateVaultProp(${origIdx},'name',this.value)" /></td>
                  <td>
                    <select class="vault-inp" onchange="updateVaultProp(${origIdx},'category',this.value)">
                      ${PROP_CATS.map(c => `<option ${p.category === c ? "selected" : ""}>${c}</option>`).join("")}
                    </select>
                  </td>
                  <td><input class="vault-inp" type="text" inputmode="numeric" value="${esc(p.qty)}" oninput="updateVaultProp(${origIdx},'qty',this.value)" /></td>
                  <td><input class="vault-inp" value="${esc(p.unit)}" placeholder="個" oninput="updateVaultProp(${origIdx},'unit',this.value)" /></td>
                  <td><input class="vault-inp" value="${esc(p.location)}" placeholder="例：大白箱｜A.容器" oninput="updateVaultProp(${origIdx},'location',this.value)" /></td>
                  <td>
                    <select class="vault-inp vault-status-sel ${stCls}" onchange="updateVaultProp(${origIdx},'status',this.value);this.className='vault-inp vault-status-sel '+propStatusCssClass(this.value);">
                      ${PROP_STATUSES.map(s => `<option value="${s}" ${curSt === s ? "selected" : ""}>${s}</option>`).join("")}
                    </select>
                  </td>
                  <td><input class="vault-inp" value="${esc(p.usedIn)}" placeholder="嘉年華/密室..." oninput="updateVaultProp(${origIdx},'usedIn',this.value)" /></td>
                  <td><input class="vault-inp" value="${esc(p.notes)}" placeholder="備註..." oninput="updateVaultProp(${origIdx},'notes',this.value)" /></td>
                  <td><button type="button" class="reset-btn" style="padding:4px 8px;color:var(--danger-fg);" onclick="deleteVaultProp(${origIdx})" title="刪除">✕</button></td>
                </tr>
              `;
              }).join("") : `<tr><td colspan="10" style="text-align:center;padding:24px;color:var(--muted);">沒有符合篩選條件的道具</td></tr>`}
            </tbody>
          </table>
        </div>
      `}
    `}
  `;
}

// === v14: CARD DENSITY TOGGLE & TABLE MICRO-SKELETON ===
let cardDensity = "detail";
function setCardDensity(mode) {
  cardDensity = mode === "compact" ? "compact" : "detail";
  safeSet("activity_card_density", cardDensity);
  document.body.classList.toggle("compact-cards", cardDensity === "compact");
  const dBtn = document.getElementById("densDetailBtn");
  const cBtn = document.getElementById("densCompactBtn");
  if (dBtn) dBtn.classList.toggle("active", cardDensity === "detail");
  if (cBtn) cBtn.classList.toggle("active", cardDensity === "compact");
}

function buildTableSkeletonHtml(rows = 6) {
  let out = '<div class="skel-table-wrap">';
  for (let i = 0; i < rows; i++) {
    out += '<div class="skel-tr"><div class="skel-td"></div><div class="skel-td"></div><div class="skel-td"></div><div class="skel-td"></div></div>';
  }
  return out + '</div>';
}

function flashPlanSkeleton(renderFn) {
  const el = document.getElementById("planContainer");
  if (!el || typeof window.requestAnimationFrame !== "function") {
    renderFn();
    return;
  }
  el.innerHTML = buildTableSkeletonHtml(7);
  setTimeout(renderFn, 80);
}

// =========================================================================
// v15: TWO-STAGE OUTDOOR WORKFLOW (發想審核 → 定案關主) + MEETING NOTES
// =========================================================================
const DEFAULT_HFY_MEETING = {"id": "mtg_0503_hfy", "title": "2. 0503 HFY大地遊戲會議記錄", "date": "05/03", "nextMeeting": "下次開會 6/22", "formUrl": "https://pse.is/7mra69", "theme": "【待定】（感謝琪提案）", "sections": [{"key": "opening", "title": "🎬 開場設定", "body": "背景：史蒂夫意外掉入終界祭壇來到終界，但因為身上資源和武器有限，所以無法打敗終界龍回到主世界過幸福快樂的日子。\n開場角色：史蒂芬"}, {"key": "architecture", "title": "🗺️ 遊戲架構", "body": "*最後結算由最多終界之眼隊伍獲勝，若有平手的狀況，再以寶石數量多者獲勝\n皇冠：由大對抗獲得\n綠寶石、素材：由小遊戲獲得（可在商店使用）\n\n架構：\n• 遊戲類型分為：大對抗(20分鐘以內)／15闖關遊戲(5-10分)\n• 所有小隊分成五大村莊（雪地村莊-白，叢林村莊-綠，平原村莊-藍，莽原村莊-紅，沙漠村莊-黃），一大隊會拿到五張卡牌角色\n• 大對抗輸了要回重生點領取HP（魔鬼氈），還要再喊「 ＸＸ村莊 ，重生！」\n• 不可重複玩闖關遊戲\n\n其他：\n• 商店賣寶劍、合成終界之眼的材料、關卡道具、補給站（裝水）\n• 小隊關卡道具需自己主動告知關主（沒講視同放棄權力）"}, {"key": "flow_win", "title": "⏱️ 流程＆獲勝規則", "body": "【流程】\n1. 會場開場（10min）講解規則，出發！\n2. 開始跑關賺寶石和素材\n3. 按照時間進行大對抗：2:45、3:15、3:45、4:15、4:45\n\n【獲勝規則】\n• 大對抗：第一名3個終界之眼、第二名2個終界之眼、第三名1個終界之眼，第四、五名2個綠寶石（大對抗不加成）*輸的四個隊伍都要回重生點*\n• 闖關遊戲：贏5綠寶石、輸2綠寶石"}, {"key": "location_map", "title": "📍 地點・大對抗・地圖", "body": "【地點】\n• 重生點*1、商店*1（在旁邊）\n• 大對抗*2\n• 闖關遊戲*15\n\n【大對抗】相同遊戲有兩個地方同時進行\n1. （待補）\n\n【地圖】\n• 地點位置\n• 終界之眼直接貼在上面\n• 小隊道具使用自己主動告知關主（沒講視同放棄權力）"}, {"key": "shop_merchant", "title": "🛒 商店・流浪商人・小隊長訓練", "body": "【商店】\n• 福音鞋：福音車接送，15金幣\n• 護心鏡：不用到重生點即可重生，6金幣（關主不收HP，記得收護心鏡，可以給別隊）\n• 皇冠：99金幣，限量5個\n• 一番賞：\n\n【流浪商人】不定時開啟直播，販賣商品特價但有限\n\n【小隊長訓練】\n• 遊戲架構、大隊分組\n• 提醒有大對抗時間"}, {"key": "homework_props", "title": "📌 回家作業＆道具清單", "body": "【回家作業】\n1. 一組想2個雙隊遊戲、1個單隊遊戲。\n2. 搶麥賽、隨機舞蹈曲目\n3. welcome遊戲，大隊遊戲\n4. 小隊賓果單（小隊任務）*3\n5. 小隊破冰遊戲建議\n\n【道具】\n• 地圖\n• 名片紙鈔（1元、2元、5元）\n• 皇冠貼紙70張\n• 福音鞋購票證明\n• 護心鏡\n• HP值\n• 角色BONUS卡\n• 球衣（大對抗）"}]};

const REVIEW_STATUS_OPTS = ["📝 發想中", "⏳ 待審核", "✅ 審核通過", "❌ 淘汰保留"];
const HOST_COUNT_OPTS = ["1位", "2位", "3位"];
const YES_NO_OPTS = ["無", "有"];

const OUTDOOR_STAGE_SCHEMAS = {
  // Stage 1: 事前關卡發想＆提案審核表（參考歷屆 2024 秋日嘉年華＆HOORAY）
  ideation_carnival: [
    { key: "spot", label: "編號#", type: "text", w: 62, sticky: true, ph: "1" },
    { key: "themeTitle", label: "關卡名稱", type: "text", w: 175, ph: "例：【跨欄】跨我厲害" },
    { key: "owner", label: "負責同工(發想)", type: "text", w: 112, ph: "例：若晴、翊宏" },
    { key: "mode", label: "性質(單/雙隊)", type: "select", opts: ["單隊", "雙隊", "單/雙隊", "三隊PK"], w: 108 },
    { key: "stationScale", label: "關卡規模", type: "select", opts: ["一般關", "大關卡", "全體大對抗"], w: 96 },
    { key: "hostTitle", label: "主題項目/關主名", type: "text", w: 132, ph: "例：跨欄、排球" },
    { key: "water", label: "是否用水", type: "check", w: 66 },
    { key: "summary", label: "簡易規則", type: "textarea", w: 220, ph: "一句話說明核心玩法..." },
    { key: "rules", label: "遊戲規則（詳細）", type: "textarea", w: 265, ph: "完整流程、勝負條件、備註..." },
    { key: "duration", label: "闖關時間", type: "text", w: 86, ph: "5分鐘" },
    { key: "props", label: "預估道具", type: "textarea", w: 195, ph: "小白板、白板筆、題目..." },
    { key: "parkZone", label: "地點需求", type: "text", w: 135, ph: "例：草地、盡量無風地" },
    { key: "reviewStatus", label: "審核狀態", type: "select", opts: REVIEW_STATUS_OPTS, w: 122 },
    { key: "notes", label: "備註／審核意見", type: "textarea", w: 185, ph: "採購連結、調整建議..." }
  ],
  ideation_hooray: [
    { key: "spot", label: "編號#", type: "text", w: 62, sticky: true, ph: "1" },
    { key: "themeTitle", label: "關卡名稱", type: "text", w: 175, ph: "例：雪球大戰、塔菲緹的心臟" },
    { key: "owner", label: "負責同工(發想)", type: "text", w: 112, ph: "例：琪琪、宜家" },
    { key: "mode", label: "性質(單/雙隊)", type: "select", opts: ["單隊", "雙隊", "單/雙隊", "大對抗"], w: 108 },
    { key: "stationScale", label: "關卡規模", type: "select", opts: ["一般關", "大關卡", "全體大對抗"], w: 96 },
    { key: "hostTitle", label: "陣營／NPC角色", type: "text", w: 140, ph: "例：冰雪奇緣安娜" },
    { key: "water", label: "是否用水", type: "check", w: 66 },
    { key: "summary", label: "簡易規則", type: "textarea", w: 215, ph: "簡述玩法..." },
    { key: "rules", label: "遊戲規則（詳細）", type: "textarea", w: 260, ph: "完整規則、題型、計分..." },
    { key: "duration", label: "闖關時間", type: "text", w: 86, ph: "8分鐘" },
    { key: "props", label: "預估道具", type: "textarea", w: 195, ph: "湯匙*8、巧拼*12..." },
    { key: "parkZone", label: "地點需求", type: "text", w: 130, ph: "例：草地、硬地" },
    { key: "reviewStatus", label: "審核狀態", type: "select", opts: REVIEW_STATUS_OPTS, w: 122 },
    { key: "notes", label: "備註／審核意見", type: "textarea", w: 180, ph: "審核建議..." }
  ],
  // Stage 2: 審核通過後正式定案・關主＆後勤執行總表
  approved_carnival: [
    { key: "spot", label: "點位#", type: "text", w: 62, sticky: true, ph: "1" },
    { key: "themeTitle", label: "定案關卡名稱", type: "text", w: 175, ph: "關卡名稱" },
    { key: "owner", label: "負責同工", type: "text", w: 96, ph: "發想窗口" },
    { key: "mode", label: "性質", type: "select", opts: ["單隊", "雙隊", "單/雙隊", "三隊PK"], w: 94 },
    { key: "stationScale", label: "關卡規模", type: "select", opts: ["一般關", "大關卡", "全體大對抗"], w: 96 },
    { key: "hostCount", label: "關主數量", type: "select", opts: HOST_COUNT_OPTS, w: 82 },
    { key: "host", label: "關主1", type: "text", w: 92, ph: "姓名" },
    { key: "cohost", label: "關主2", type: "text", w: 92, ph: "姓名" },
    { key: "host3", label: "關主3", type: "text", w: 92, ph: "姓名" },
    { key: "secSupport", label: "安總協助", type: "select", opts: YES_NO_OPTS, w: 80 },
    { key: "decoSupport", label: "場佈/輸出", type: "select", opts: YES_NO_OPTS, w: 86 },
    { key: "scoring", label: "計分／獎勵方式", type: "text", w: 160, ph: "例：三戰兩勝、金牌/銀牌" },
    { key: "props", label: "定案道具＆採購", type: "textarea", w: 215, ph: "道具清單、輸出尺寸..." },
    { key: "parkZone", label: "定案場地位置", type: "text", w: 140, ph: "例：帆船、風雨操場、紅色牆" },
    { key: "notes", label: "執行備註", type: "textarea", w: 185, ph: "場佈細節、注意事項..." }
  ],
  approved_hooray: [
    { key: "spot", label: "點位#", type: "text", w: 62, sticky: true, ph: "1" },
    { key: "themeTitle", label: "定案關卡名稱", type: "text", w: 175, ph: "關卡名稱" },
    { key: "owner", label: "負責同工", type: "text", w: 96, ph: "發想窗口" },
    { key: "hostTitle", label: "NPC角色／關主名", type: "text", w: 132, ph: "例：史蒂芬、安娜" },
    { key: "stationScale", label: "關卡規模", type: "select", opts: ["一般關", "大關卡", "全體大對抗"], w: 96 },
    { key: "hostCount", label: "關主數量", type: "select", opts: HOST_COUNT_OPTS, w: 82 },
    { key: "host", label: "關主1", type: "text", w: 92, ph: "姓名" },
    { key: "cohost", label: "關主2", type: "text", w: 92, ph: "姓名" },
    { key: "host3", label: "關主3", type: "text", w: 92, ph: "姓名" },
    { key: "secSupport", label: "安總協助", type: "select", opts: YES_NO_OPTS, w: 80 },
    { key: "decoSupport", label: "場佈/輸出", type: "select", opts: YES_NO_OPTS, w: 86 },
    { key: "scoring", label: "通關獎勵／計分", type: "text", w: 165, ph: "例：贏5綠寶石/輸2綠寶石" },
    { key: "script", label: "🎭 RPG／開場台詞", type: "textarea", w: 235, ph: "NPC 開場劇情台詞..." },
    { key: "props", label: "定案道具＆採購", type: "textarea", w: 205, ph: "道具清單..." },
    { key: "parkZone", label: "定案場地位置", type: "text", w: 135, ph: "場地位置" },
    { key: "notes", label: "執行備註", type: "textarea", w: 175, ph: "注意事項..." }
  ]
};

let activeOutdoorStage = "ideation"; // "ideation" | "approved" | "meetings"
let activeMeetingIdx = 0;

function isItemApproved(x) {
  return x && (x.reviewStatus === "✅ 審核通過" || (x.riskChecked && x.reviewStatus !== "❌ 淘汰保留"));
}

function ensureProjectMeetings(proj) {
  if (!Array.isArray(proj.meetings)) {
    proj.meetings = proj.eventType === "hooray" ? [JSON.parse(JSON.stringify(DEFAULT_HFY_MEETING))] : [];
  }
  return proj.meetings;
}

function setOutdoorStage(stage) {
  activeOutdoorStage = stage;
  flashPlanSkeleton(() => renderPlanView());
}

function selectMeeting(idx) {
  activeMeetingIdx = idx;
  renderPlanView();
}

function addNewMeetingRecord() {
  const proj = getActiveProject();
  const list = ensureProjectMeetings(proj);
  const today = new Date();
  const mmdd = String(today.getMonth() + 1).padStart(2, "0") + "/" + String(today.getDate()).padStart(2, "0");
  list.push({
    id: "mtg_" + Date.now(),
    title: `${list.length + 1}. ${mmdd.replace("/","")} ${proj.eventType === "hooray" ? "HOORAY" : "嘉年華"}會議記錄`,
    date: mmdd,
    nextMeeting: "",
    formUrl: "",
    theme: proj.theme || "",
    sections: [
      { key: "opening", title: "🎬 開場設定", body: "" },
      { key: "architecture", title: "🗺️ 遊戲架構", body: "" },
      { key: "flow_win", title: "⏱️ 流程＆獲勝規則", body: "" },
      { key: "location_map", title: "📍 地點・大對抗・地圖", body: "" },
      { key: "shop_merchant", title: "🛒 商店・特殊機制・小隊長訓練", body: "" },
      { key: "homework_props", title: "📌 回家作業＆道具清單", body: "" }
    ]
  });
  activeMeetingIdx = list.length - 1;
  syncMeetingToArchive(proj, list[activeMeetingIdx]);
  saveProjects();
  renderPlanView();
  showToast("已新增會議記錄並同步存入「會議記錄庫」！");
}

function updateMeetingField(field, val) {
  const proj = getActiveProject();
  const list = ensureProjectMeetings(proj);
  const m = list[activeMeetingIdx];
  if (!m) return;
  m[field] = val;
  syncMeetingToArchive(proj, m);
  saveProjects();
}

async function deleteActiveMeeting() {
  const proj = getActiveProject();
  const list = ensureProjectMeetings(proj);
  const m = list[activeMeetingIdx];
  if (!m) return;
  if (!await uiConfirm(`確定刪除「${m.title}」？`)) return;
  list.splice(activeMeetingIdx, 1);
  activeMeetingIdx = Math.max(0, activeMeetingIdx - 1);
  saveProjects();
  renderPlanView();
  showToast("已刪除會議記錄");
}

function copyActiveMeetingText() {
  const proj = getActiveProject();
  const list = ensureProjectMeetings(proj);
  const m = list[activeMeetingIdx];
  if (!m) return;
  const lines = [
    `【${m.title}】`,
    m.nextMeeting ? `下次開會：${m.nextMeeting}` : "",
    m.formUrl ? `表單連結：${m.formUrl}` : "",
    m.theme ? `主題：${m.theme}` : "",
    ""
  ].filter((x, i) => i === 4 || x);
  if (m.richHtml) {
    lines.push(richHtmlToPlainText(m.richHtml));
  } else {
    (m.sections || []).forEach(s => {
      lines.push(`# ${s.title}`);
      lines.push(s.body || "（尚無內容）");
      lines.push("");
    });
  }
  copyText(lines.join("\n"), "已複製整篇會議記錄（可直接貼到 LINE 群組）！");
}

function renderMeetingsPane(proj) {
  const list = ensureProjectMeetings(proj);
  if (activeMeetingIdx >= list.length) activeMeetingIdx = Math.max(0, list.length - 1);
  const m = list[activeMeetingIdx];
  return `
    <div class="mtg-shell">
      <div class="mtg-top">
        <div class="mtg-tabs">
          ${list.map((item, i) => `<button type="button" class="mtg-tab ${i === activeMeetingIdx ? "active" : ""}" onclick="selectMeeting(${i})">📝 ${esc(item.title || ("會議 #" + (i+1)))}</button>`).join("")}
          <button type="button" class="mtg-tab" style="background:var(--primary-light);color:var(--primary);border-color:var(--primary);" onclick="addNewMeetingRecord()">＋ 新增會議記錄</button>
        </div>
        ${m ? `
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            ${m.formUrl ? `<a class="reset-btn" style="text-decoration:none;color:var(--primary);background:var(--primary-light);" href="${esc(safeHref(m.formUrl))}" target="_blank" rel="noopener noreferrer">🔗 開啟表單連結</a>` : ""}
            <button type="button" class="reset-btn" onclick="copyActiveMeetingText()">📋 複製整篇紀錄</button>
            <button type="button" class="reset-btn" style="color:var(--danger-fg);" onclick="deleteActiveMeeting()">刪除</button>
          </div>
        ` : ""}
      </div>
      ${!m ? `
        <div style="text-align:center;padding:34px 16px;color:var(--muted);">
          <div style="font-size:32px;margin-bottom:6px;">📝</div>
          <div style="font-weight:700;color:var(--ink);margin-bottom:6px;">本活動目前尚無會議記錄</div>
          <div style="font-size:13px;margin-bottom:14px;">可記錄主題發想、開場架構、大對抗時間、商店道具與回家作業分工。</div>
          <button type="button" class="btn btn-primary" onclick="addNewMeetingRecord()">＋ 建立第一篇會議記錄</button>
        </div>
      ` : `
        <div class="mtg-meta-grid">
          <div class="mtg-field"><label>會議標題</label><input type="text" value="${esc(m.title || "")}" oninput="updateMeetingField('title',this.value)" /></div>
          <div class="mtg-field"><label>下次開會時間</label><input type="text" value="${esc(m.nextMeeting || "")}" placeholder="例：下次開會 6/22" oninput="updateMeetingField('nextMeeting',this.value)" /></div>
          <div class="mtg-field"><label>主題</label><input type="text" value="${esc(m.theme || "")}" placeholder="例：終界大冒險" oninput="updateMeetingField('theme',this.value)" /></div>
          <div class="mtg-field"><label>表單／相關連結</label><input type="text" value="${esc(m.formUrl || "")}" placeholder="https://..." oninput="updateMeetingField('formUrl',this.value)" /></div>
        </div>
        ${buildRichMeetingEditorHtml("projMtgEditor", getMeetingRichHtml(m), "project", m.id)}
        ${buildParkingLotHtml("project", m.id, m.parkingLot || [], "projMtgEditor")}
      `}
    </div>
  `;
}

// =========================================================================
// v16: ANNUAL CALENDAR & EVENT OWNERS (年度行事曆與各活動負責人)
// =========================================================================
const CAL_STORAGE_KEY = "activity_annual_calendar_v2";
const CAL_TYPES = [
  { key: "carnival", label: "春秋日嘉年華", hub: "outdoor" },
  { key: "hooray",   label: "HOORAY 營會", hub: "outdoor" },
  { key: "bigday",   label: "BIG DAY",     hub: "bigday" },
  { key: "escape",   label: "密室逃脫",     hub: "escape" },
  { key: "meeting",  label: "籌備會議／訓練", hub: "meetings" }
];
const CAL_STATUSES = ["📝 規劃中", "⏳ 籌備中", "🔥 倒數衝刺", "✅ 已完成"];

const DEFAULT_CAL_EVENTS = [
  { id: "cal_2405_pigeon", year: "2024", month: 5, date: "05/18", type: "bigday", title: "2024 金鴿獎（Hooray 造勢）", lead: "苡瑄 Sherry", coLead: "廣哥（特派員）", programLead: "元仔、絮安（主持）", opsLead: "影音／轉播新莊", venue: "教會主會堂", status: "✅ 已完成", notes: "頒發2023三大獎並號召報名 Hooray" },
  { id: "cal_2409_school", year: "2024", month: 9, date: "09/07", type: "bigday", title: "開學 BIG DAY【腦筋急轉彎】", lead: "若晴、苡瑄", coLead: "森博哥（導播機）", programLead: "四組劇本智囊團", opsLead: "小編團隊／影音組", venue: "教會主會堂", status: "✅ 已完成", notes: "穿制服日・現場情境＋情緒影片戲劇" },
  { id: "cal_2412_star", year: "2024", month: 12, date: "12/16", type: "bigday", title: "聖誕 BIG DAY（六芒星合照任務）", lead: "苡瑄 Sherry", coLead: "若晴、元仔", programLead: "江翠(元/晴/廣)・新莊(瑄/霖/蒲)", opsLead: "姵瑱(糖果)・舒舒(服裝)", venue: "江翠／新莊主會堂", status: "✅ 已完成", notes: "10分鐘三張合照任務＋KRISPY donut抽獎" },
  { id: "cal_2612_bd", year: "2026", month: 12, date: "12/26", type: "bigday", title: "聖誕 BIG DAY", lead: "阿拍小分隊", coLead: "姵瑱（IG文案）", programLead: "阿拍小分隊", opsLead: "招待／聖誕帥哥", venue: "教會主會堂", status: "✅ 已完成", notes: "會前情境動作淘汰賽＋抽零食＋撒棉花糖（預算 $11,770）" },
  { id: "cal_2703_mtg", year: "2027", month: 3, date: "03/14", type: "meeting", title: "春日嘉年華關卡發想審核會", lead: "待指派", coLead: "", programLead: "各關卡發想同工", opsLead: "", venue: "教會", status: "📝 規劃中", notes: "第一階段提案審核，通過後指派關主" },
  { id: "cal_2704_sp", year: "2027", month: 4, date: "04/17", type: "carnival", title: "2027 春日嘉年華", lead: "待指派", coLead: "", programLead: "活動組", opsLead: "安總／場佈", venue: "音樂公園", status: "📝 規劃中", notes: "音樂公園戶外大地闖關" },
  { id: "cal_2706_esc", year: "2027", month: 6, date: "06/12–13", type: "escape", title: "2027 密室逃脫", lead: "待指派", coLead: "", programLead: "劇本＆謎題組", opsLead: "場佈＆場控組", venue: "教會教室", status: "📝 規劃中", notes: "含密室主支線與市集／夜市小遊戲" },
  { id: "cal_2707_hr", year: "2027", month: 7, date: "07/10", type: "hooray", title: "2027 HOORAY 營會大地遊戲", lead: "待指派", coLead: "", programLead: "活動組", opsLead: "安總／場佈", venue: "音樂公園／教會", status: "📝 規劃中", notes: "嘉年華／RPG 形式，含大對抗與商店機制" },
  { id: "cal_2710_au", year: "2027", month: 10, date: "10/16", type: "carnival", title: "2027 秋日嘉年華", lead: "待指派", coLead: "", programLead: "活動組", opsLead: "安總／場佈", venue: "音樂公園", status: "📝 規劃中", notes: "音樂公園秋季主題闖關" },
  { id: "cal_2712_bd", year: "2027", month: 12, date: "12/25", type: "bigday", title: "2027 聖誕 BIG DAY", lead: "待指派", coLead: "", programLead: "主持與小遊戲組", opsLead: "音控／招待", venue: "教會主會堂", status: "📝 規劃中", notes: "聖誕聚會會前遊戲與會後互動" }
];

let calendarEvents = [];
try {
  const savedCal = safeGet(CAL_STORAGE_KEY);
  calendarEvents = savedCal ? JSON.parse(savedCal) : JSON.parse(JSON.stringify(DEFAULT_CAL_EVENTS));
} catch (e) {
  calendarEvents = JSON.parse(JSON.stringify(DEFAULT_CAL_EVENTS));
}
let calYear = String(new Date().getFullYear());
let calViewMode = "grid"; // "grid" | "table"
let calTypeFilter = "";
let calSearch = "";

function saveCalendar() {
  safeSet(CAL_STORAGE_KEY, JSON.stringify(calendarEvents));
  if (activeHub === "calendar") {
    const statsEl = document.getElementById("headerStats");
    if (statsEl) statsEl.textContent = `${calYear} 年度共 ${calendarEvents.filter(e => String(e.year) === String(calYear)).length} 場活動`;
  }
}

function addCalendarEvent(presetMonth) {
  const m = presetMonth || (new Date().getMonth() + 1);
  calendarEvents.push({
    id: "cal_" + Date.now() + "_" + Math.floor(Math.random() * 100),
    year: calYear,
    month: Number(m),
    date: String(m).padStart(2, "0") + "/01",
    type: "carnival",
    title: "新活動排程",
    lead: "",
    coLead: "",
    programLead: "",
    opsLead: "",
    venue: "音樂公園／教會",
    status: "📝 規劃中",
    notes: ""
  });
  calViewMode = "table";
  saveCalendar();
  renderAnnualCalendar();
  showToast(`已於 ${calYear} 年 ${m} 月新增活動列，可直接填寫活動負責人！`);
}

function updateCalEvent(id, field, val) {
  const ev = calendarEvents.find(x => x.id === id);
  if (!ev) return;
  ev[field] = field === "month" ? Number(val) : val;
  saveCalendar();
}

async function deleteCalEvent(id) {
  const idx = calendarEvents.findIndex(x => x.id === id);
  if (idx < 0) return;
  const removed = calendarEvents[idx];
  const title = removed.title || "此活動";
  if (!await uiConfirm(`確定刪除「${title}」？`)) return;
  calendarEvents.splice(idx, 1);
  saveCalendar();
  renderAnnualCalendar();
  showToast(`已刪除行事曆「${title}」`, () => {
    calendarEvents.splice(Math.min(idx, calendarEvents.length), 0, removed);
    saveCalendar();
    renderAnnualCalendar();
    showToast(`已復原「${title}」`);
  });
}

function jumpCalToHub(typeKey) {
  const meta = CAL_TYPES.find(t => t.key === typeKey);
  if (!meta) return;
  switchHub(meta.hub);
  if (meta.hub === "outdoor") switchTab("plan");
}

function exportCalendarCsv() {
  const list = calendarEvents.filter(e => String(e.year) === String(calYear)).sort((a, b) => a.month - b.month);
  if (!list.length) { showToast("本年度尚無活動可匯出"); return; }
  const q = v => '"' + String(v || "").replace(/"/g, '""') + '"';
  const rows = [["年度","月份","日期","活動類型","活動名稱","總召／活動負責人","副召／協辦","關卡／節目窗口","道具／場控窗口","地點","狀態","備註"].map(q).join(",")];
  list.forEach(e => {
    const tLabel = (CAL_TYPES.find(t => t.key === e.type) || {}).label || e.type;
    rows.push([e.year, e.month + "月", e.date, tLabel, e.title, e.lead, e.coLead, e.programLead, e.opsLead, e.venue, e.status, e.notes].map(q).join(","));
  });
  const blob = new Blob(["\uFEFF" + rows.join("\n")], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `活動組_${calYear}年度行事曆與負責人總表.csv`;
  a.click();
  showToast(`已匯出 ${calYear} 年度行事曆 CSV！`);
}

function renderAnnualCalendar() {
  const el = document.getElementById("calendarContainer");
  if (!el) return;
  const yearList = calendarEvents.filter(e => String(e.year) === String(calYear));
  const filtered = yearList.filter(e => {
    if (calTypeFilter && e.type !== calTypeFilter) return false;
    if (calSearch) {
      const q = calSearch.toLowerCase();
      const hay = [e.title, e.lead, e.coLead, e.programLead, e.opsLead, e.venue, e.notes, e.date].join(" ").toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  }).sort((a, b) => (a.month - b.month) || String(a.date).localeCompare(String(b.date)));

  const assignedLeads = yearList.filter(e => e.lead && e.lead !== "待指派").length;
  const inPrep = yearList.filter(e => (e.status || "").includes("籌備") || (e.status || "").includes("倒數")).length;
  const doneCnt = yearList.filter(e => (e.status || "").includes("完成")).length;

  const gridHtml = `
    <div class="cal-months-grid">
      ${Array.from({ length: 12 }, (_, idx) => {
        const m = idx + 1;
        const mEvents = filtered.filter(e => Number(e.month) === m);
        return `
          <div class="cal-month-card ${mEvents.length ? "has-ev" : ""}">
            <div class="cal-month-head">
              <div class="cal-month-name">${m} 月 ${mEvents.length ? `<span class="smart-badge">${mEvents.length}</span>` : ""}</div>
              <button type="button" class="cal-month-add" onclick="addCalendarEvent(${m})">＋ 新增</button>
            </div>
            ${mEvents.length ? mEvents.map(ev => {
              const tMeta = CAL_TYPES.find(t => t.key === ev.type) || CAL_TYPES[0];
              return `
                <div class="cal-ev-chip t-${esc(ev.type)}" onclick="calViewMode='table';calSearch='${escJs(ev.title)}';renderAnnualCalendar();" title="點擊於總表編輯此活動與負責人">
                  <div class="cal-ev-title">
                    <span>${esc(ev.title)}</span>
                    <span style="font-size:11px;color:var(--muted);white-space:nowrap;">${esc(ev.date || "")}</span>
                  </div>
                  <div class="cal-ev-meta">
                    <span><strong>👤 負責：${esc(ev.lead || "待指派")}</strong></span>
                    <span>${esc(ev.status || "")}</span>
                  </div>
                  <div class="cal-ev-meta" style="margin-top:4px;align-items:center;">
                    <span>${ev.venue ? `📍 ${esc(ev.venue)}` : ""}</span>
                    <button type="button" class="cal-ev-jump" onclick="event.stopPropagation();jumpCalToHub('${escJs(ev.type)}')" title="直接前往對應分館">↗ 前往${esc(tMeta.label)}</button>
                  </div>
                </div>
              `;
            }).join("") : `<div class="cal-empty-m">本月尚無排程</div>`}
          </div>
        `;
      }).join("")}
    </div>
  `;

  const tableHtml = `
    <div class="vault-table-wrap">
      <table class="vault-table" style="min-width:1080px;">
        <thead>
          <tr>
            <th style="width:68px;">月份</th>
            <th style="width:86px;">日期</th>
            <th style="width:138px;">活動類型</th>
            <th style="width:175px;">活動名稱</th>
            <th style="width:125px;">👤 總召／負責人</th>
            <th style="width:120px;">🤝 副召／協辦</th>
            <th style="width:125px;">關卡／節目窗口</th>
            <th style="width:120px;">道具／場控窗口</th>
            <th style="width:110px;">地點</th>
            <th style="width:118px;">狀態</th>
            <th>備註</th>
            <th style="width:86px;">操作</th>
          </tr>
        </thead>
        <tbody>
          ${filtered.length ? filtered.map(ev => `
            <tr>
              <td>
                <select class="vault-inp" onchange="updateCalEvent('${escJs(ev.id)}','month',this.value);renderAnnualCalendar();">
                  ${Array.from({length:12}, (_,i) => `<option value="${i+1}" ${Number(ev.month)===(i+1)?"selected":""}>${i+1}月</option>`).join("")}
                </select>
              </td>
              <td><input class="vault-inp" value="${esc(ev.date || "")}" placeholder="04/17" oninput="updateCalEvent('${escJs(ev.id)}','date',this.value)" /></td>
              <td>
                <select class="vault-inp" onchange="updateCalEvent('${escJs(ev.id)}','type',this.value)">
                  ${CAL_TYPES.map(t => `<option value="${t.key}" ${ev.type===t.key?"selected":""}>${t.label}</option>`).join("")}
                </select>
              </td>
              <td><input class="vault-inp" style="font-weight:700;" value="${esc(ev.title || "")}" placeholder="活動名稱..." oninput="updateCalEvent('${escJs(ev.id)}','title',this.value)" /></td>
              <td><input class="vault-inp" style="font-weight:700;color:var(--primary);" value="${esc(ev.lead || "")}" placeholder="主要負責人..." oninput="updateCalEvent('${escJs(ev.id)}','lead',this.value)" /></td>
              <td><input class="vault-inp" value="${esc(ev.coLead || "")}" placeholder="副召/協辦..." oninput="updateCalEvent('${escJs(ev.id)}','coLead',this.value)" /></td>
              <td><input class="vault-inp" value="${esc(ev.programLead || "")}" placeholder="關卡/節目..." oninput="updateCalEvent('${escJs(ev.id)}','programLead',this.value)" /></td>
              <td><input class="vault-inp" value="${esc(ev.opsLead || "")}" placeholder="道具/場控..." oninput="updateCalEvent('${escJs(ev.id)}','opsLead',this.value)" /></td>
              <td><input class="vault-inp" value="${esc(ev.venue || "")}" placeholder="地點..." oninput="updateCalEvent('${escJs(ev.id)}','venue',this.value)" /></td>
              <td>
                <select class="vault-inp" onchange="updateCalEvent('${escJs(ev.id)}','status',this.value)">
                  ${CAL_STATUSES.map(s => `<option ${ev.status===s?"selected":""}>${s}</option>`).join("")}
                </select>
              </td>
              <td><input class="vault-inp" value="${esc(ev.notes || "")}" placeholder="備註..." oninput="updateCalEvent('${escJs(ev.id)}','notes',this.value)" /></td>
              <td style="white-space:nowrap;">
                <button type="button" class="reset-btn" style="padding:4px 7px;color:var(--primary);" onclick="jumpCalToHub('${escJs(ev.type)}')" title="前往對應活動館">↗</button>
                <button type="button" class="reset-btn" style="padding:4px 7px;color:var(--danger-fg);" onclick="deleteCalEvent('${escJs(ev.id)}')" title="刪除">✕</button>
              </td>
            </tr>
          `).join("") : `<tr><td colspan="12" style="text-align:center;padding:24px;color:var(--muted);">本年度尚無符合條件的活動排程</td></tr>`}
        </tbody>
      </table>
    </div>
  `;

  el.innerHTML = `
    <div class="cal-hero">
      <div>
        <h2>📅 活動組 ${esc(calYear)} 年度行事曆＆各活動負責人總覽</h2>
        <p>統一掌握全年春秋日嘉年華、HOORAY、BIG DAY、密室逃脫與籌備會議時程，清楚記錄每場活動總召、副召、關卡／節目與道具場控窗口。</p>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
        <select class="sort-select" style="min-width:105px;flex:0 0 auto;background:var(--card);" onchange="calYear=this.value;renderAnnualCalendar()">
          ${(() => {
            const nowY = new Date().getFullYear();
            const ySet = new Set([String(calYear)]);
            for (let y = nowY - 2; y <= nowY + 3; y++) ySet.add(String(y));
            calendarEvents.forEach(e => { if (e.year) ySet.add(String(e.year)); });
            return Array.from(ySet).sort().map(y => `<option value="${y}" ${String(calYear)===y?"selected":""}>${y} 年${y===String(nowY)?"（今年）":""}</option>`).join("");
          })()}
        </select>
        <button type="button" class="btn btn-primary" style="flex:0 0 auto;white-space:nowrap;" onclick="addCalendarEvent()">＋ 新增年度活動</button>
        <button type="button" class="btn btn-outline" style="flex:0 0 auto;white-space:nowrap;" onclick="exportCalendarCsv()">📤 匯出年度 CSV</button>
      </div>
    </div>

    <div class="vault-kpis">
      <div class="vault-kpi"><div class="vault-kpi-label">${esc(calYear)} 年度活動數</div><div class="vault-kpi-val">${yearList.length}</div></div>
      <div class="vault-kpi"><div class="vault-kpi-label">👤 已指派總召／負責人</div><div class="vault-kpi-val">${assignedLeads}/${yearList.length}</div></div>
      <div class="vault-kpi"><div class="vault-kpi-label">⏳ 籌備／倒數中</div><div class="vault-kpi-val">${inPrep}</div></div>
      <div class="vault-kpi"><div class="vault-kpi-label">✅ 已完成</div><div class="vault-kpi-val">${doneCnt}</div></div>
    </div>

    <div class="vault-toolbar">
      <div class="density-toggle">
        <button type="button" class="density-btn ${calViewMode==="grid"?"active":""}" onclick="calViewMode='grid';renderAnnualCalendar()">🗓️ 1–12 月總覽</button>
        <button type="button" class="density-btn ${calViewMode==="table"?"active":""}" onclick="calViewMode='table';renderAnnualCalendar()">📊 活動＆負責人總表</button>
      </div>
      <input id="calSearchInput" class="search-input" style="padding:8px 12px;font-size:13.5px;min-width:190px;" type="search" placeholder="搜尋活動名稱、總召、窗口、地點..." value="${esc(calSearch)}" oninput="calSearch=this.value;_debouncedCalRender()" />
      <select class="sort-select" style="min-width:145px;flex:0 0 auto;" onchange="calTypeFilter=this.value;renderAnnualCalendar()">
        <option value="">全部活動類型</option>
        ${CAL_TYPES.map(t => `<option value="${t.key}" ${calTypeFilter===t.key?"selected":""}>${t.label}</option>`).join("")}
      </select>
      ${calSearch ? `<button type="button" class="reset-btn" onclick="calSearch='';renderAnnualCalendar()">清除搜尋</button>` : ""}
    </div>

    ${calViewMode === "grid" ? gridHtml : tableHtml}
  `;
}

