// --- Project Management ---
function switchProject(pid) {
  activeProjectId = pid;
  saveProjects();
  updateCartBar();
  renderGames();
  renderPlanView();
}

function deriveTagFromDate(isoDate) {
  if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return "";
  const [y, m] = isoDate.split("-");
  const mn = parseInt(m, 10);
  const season = mn >= 3 && mn <= 5 ? "春" : (mn >= 6 && mn <= 8 ? "夏" : (mn >= 9 && mn <= 11 ? "秋" : "冬"));
  return `${y}/${m}（${season}）`;
}

function formatArchiveDate(isoDate) {
  if (!isoDate) return "";
  return String(isoDate).replace(/-/g, "/");
}

function formatProjectOptionLabel(p, prefix) {
  const name = (p.name || "未命名專案").trim();
  const et = p.eventType || "hooray";
  const isOutdoor = et !== "bigday" && et !== "escape";
  if (isOutdoor) {
    return name;
  }
  const datePart = p.archiveDate ? `[${formatArchiveDate(p.archiveDate)}] ` : "";
  return `${prefix}${datePart}${name}`;
}

function syncTagFromModalDate(isoDate) {
  const tagEl = document.getElementById("npTag");
  if (!tagEl) return;
  if (!tagEl.dataset.userEdited || !tagEl.value.trim()) {
    tagEl.value = deriveTagFromDate(isoDate);
  }
}

function updateProjTitle(val) {
  const proj = getActiveProject();
  if (!proj) return;
  proj.name = val;
  saveProjects();
  const sel = document.querySelector(".proj-select");
  if (sel) {
    const opt = sel.querySelector(`option[value="${proj.id}"]`);
    if (opt) {
      const et = proj.eventType || "carnival";
      const prefix = et === "bigday" ? "" : (et === "escape" ? "" : `${(EVENT_TYPES[et]||EVENT_TYPES.carnival).short}｜`);
      const suffix = (et !== "bigday" && et !== "escape") ? `（${(proj.items||[]).length}）` : "";
      opt.textContent = formatProjectOptionLabel(proj, prefix) + suffix;
    }
  }
}

function updateProjArchiveDate(val) {
  const proj = getActiveProject();
  if (!proj) return;
  proj.archiveDate = val || "";
  if (val) {
    proj.eventDate = formatArchiveDate(val);
    if (proj.eventType === "bigday" && proj.bdDoc && (!proj.bdDoc.date || /^\d{4}\/\d{2}\/\d{2}$/.test(proj.bdDoc.date.trim()))) {
      proj.bdDoc.date = formatArchiveDate(val);
    }
  }
  saveProjects();
  renderPlanView();
  showToast(val ? `已將歸檔日期調整為 ${formatArchiveDate(val)}（已依日期重新排序）` : "已清除歸檔日期");
}

function openNewProjectModal() {
  const todayIso = new Date().toISOString().slice(0, 10);
  const defTag = deriveTagFromDate(todayIso);
  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header"><h2>＋ 建立新活動專案</h2><button class="close-btn" onclick="closeModal('projModal')">×</button></div>
    <form onsubmit="createProject(event)">
      <div class="form-field">
        <label>選擇活動類型模板 <span class="req">*</span></label>
        <select id="npType" onchange="const v=EVENT_TYPES[this.value];document.getElementById('npVenue').value=v.venueDef;">
          ${(HUB_META[activeHub] || HUB_META.outdoor).eventTypes.map(k => `<option value="${k}">${EVENT_TYPES[k].label}（${EVENT_TYPES[k].venueDef}）</option>`).join("")}
        </select>
      </div>
      <div class="form-field">
        <label>專案標題（自由輸入） <span class="req">*</span></label>
        <input id="npName" type="text" placeholder="例：聖誕 Big Day 企劃、開學 BIG DAY 腦筋急轉彎、音樂公園春日嘉年華..." required />
      </div>
      <div class="form-grid">
        <div class="form-field">
          <label>📅 歸檔日期（選填，可自由調整）</label>
          <input id="npDate" type="date" value="${activeHub === "outdoor" ? "" : todayIso}" onchange="syncTagFromModalDate(this.value)" />
        </div>
        <div class="form-field">
          <label>年份／屆別（自行輸入）</label>
          <input id="npTag" type="text" value="${activeHub === "outdoor" ? "" : esc(defTag)}" placeholder="例：2026、2027" oninput="this.dataset.userEdited='1'" />
        </div>
        <div class="form-field"><label>👤 活動總召／負責人</label><input id="npLead" type="text" placeholder="輸入負責人姓名..." /></div>
        <div class="form-field"><label>主題名稱</label><input id="npTheme" type="text" placeholder="例：動物方城市、腦筋急轉彎、星際密室" /></div>
        <div class="form-field"><label>主要場地</label><input id="npVenue" type="text" value="${esc(EVENT_TYPES[(HUB_META[activeHub]||HUB_META.outdoor).eventTypes[0]].venueDef)}" /></div>
        ${activeHub === "escape" ? `
          <div class="form-field"><label>密室活頁簿模板</label>
            <select id="npEscTpl">
              <option value="universal" selected>通用公版（推薦・6 張核心表：故事規則／關卡內容／現場流程／場復清單／道具分工／班表復盤，可自由增刪分頁與欄位）</option>
              <option value="2025">2025 破譯模板（16 分頁：諜報破譯型參考）</option>
              <option value="2024">2024 模板（14 分頁：步驟／場復／背景／台詞／道具分工／IG／日記／班表／下次會更好）</option>
              <option value="2023">2023 模板（6 分頁・偵探推理案：企劃原稿／嫌疑犯殺機／案情過程／嫌疑人資料／道具證物總表／對話時間軸）</option>
              <option value="2019">2019 模板（6 分頁：線索步驟邏輯／主角檔案／道具場佈／班表／誇誇群／打卡牌）</option>
            </select>
          </div>
        ` : (activeHub === "bigday" ? `` : `<div class="form-field"><label>預設空白列數（像 Excel 直接開填）</label><input id="npRows" type="number" min="0" max="30" value="3" /></div>`)}
      </div>
      <div class="form-field" style="margin-top:8px;">
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-weight:600;color:var(--ink);">
          <input id="npSyncCal" type="checkbox" checked style="width:16px;height:16px;accent-color:var(--primary);" />
          <span>📅 同步將此活動加入「年度行事曆」（依上方歸檔日期自動歸類）</span>
        </label>
      </div>
      <div class="card-actions" style="margin-top:12px;">
        <button type="button" class="btn btn-outline" onclick="closeModal('projModal')">取消</button>
        <button type="submit" class="btn btn-primary">建立並切換</button>
      </div>
    </form>
  `;
  document.getElementById("projModal").classList.add("open");
}

function createProject(ev) {
  ev.preventDefault();
  const name = document.getElementById("npName").value.trim();
  if (!name) return;
  const npEt = document.getElementById("npType").value;
  const archiveDate = document.getElementById("npDate")?.value || "";
  const lead = document.getElementById("npLead")?.value.trim() || "";
  const formattedDate = formatArchiveDate(archiveDate);
  const p = {
    id: "proj_" + Date.now(),
    eventType: npEt,
    name,
    archiveDate,
    eventDate: formattedDate,
    lead,
    eventTag: document.getElementById("npTag").value.trim() || deriveTagFromDate(archiveDate) || name,
    theme: document.getElementById("npTheme").value.trim() || "未命名主題",
    venue: document.getElementById("npVenue").value.trim() || "",
    items: []
  };
  if (npEt === "bigday") {
    p.bdDoc = makeBlankBigDayDoc();
    p.bdDoc.date = formattedDate || p.eventTag || "";
    if (lead) p.bdDoc.team = lead;
  } else if (npEt === "escape") {
    const tpl = document.getElementById("npEscTpl")?.value || "universal";
    if (tpl === "universal") {
      p.escSheets = JSON.parse(JSON.stringify(ESCAPE_UNIVERSAL_SHEETS)).map((s, idx) => ({
        ...s,
        id: "gs_" + Date.now() + "_" + idx
      }));
      p.driveUrl = "";
      activeGenericSheetIdx = 0;
    } else if (tpl === "2025" || tpl === "2024" || tpl === "2023") {
      const srcSheets = tpl === "2025" ? ESCAPE_2025_SHEETS : (tpl === "2024" ? ESCAPE_2024_SHEETS : ESCAPE_2023_SHEETS);
      p.escSheets = srcSheets.map((s, idx) => ({
        id: "gs_" + Date.now() + "_" + idx,
        name: s.name,
        note: s.note || "",
        cols: s.cols.slice(),
        rows: [s.cols.map(() => ""), s.cols.map(() => ""), s.cols.map(() => "")]
      }));
      p.driveUrl = "";
      activeGenericSheetIdx = 0;
    } else {
      p.escWb = makeBlankEscapeWorkbook();
    }
  }
  const initRows = Math.max(0, Math.min(30, parseInt(document.getElementById("npRows")?.value, 10) || 0));
  for (let i = 0; i < initRows; i++) {
    p.items.push(makeBlankPlanItem(p, i + 1));
  }
  projects.push(p);
  activeProjectId = p.id;
  const syncCal = document.getElementById("npSyncCal")?.checked;
  if (syncCal && archiveDate && /^\d{4}-\d{2}-\d{2}$/.test(archiveDate) && typeof calendarEvents !== "undefined") {
    const [yy, mm, dd] = archiveDate.split("-");
    calendarEvents.push({
      id: "cal_" + Date.now(),
      year: yy,
      month: parseInt(mm, 10),
      date: `${mm}/${dd}`,
      type: npEt,
      title: name,
      lead: lead || "",
      coLead: "",
      programLead: "",
      opsLead: "",
      venue: p.venue || "",
      status: "📝 規劃中",
      notes: p.theme && p.theme !== "未命名主題" ? `主題：${p.theme}` : ""
    });
    if (typeof saveCalendar === "function") saveCalendar();
  }
  saveProjects(); updateCartBar(); renderGames(); renderPlanView(); closeModal("projModal");
  showToast(`已建立並切換至「${name}」${formattedDate ? `（歸檔：${formattedDate}）` : ""}`);
}

async function duplicateActiveProject() {
  const cur = getActiveProject();
  const newName = await uiPrompt("輸入複製後的專案名稱（例如改成雨備版）：", cur.name + " (副本)");
  if (!newName || !newName.trim()) return;
  const copy = JSON.parse(JSON.stringify(cur));
  copy.id = "proj_" + Date.now(); copy.name = newName.trim();
  projects.push(copy); activeProjectId = copy.id;
  saveProjects(); updateCartBar(); renderPlanView();
  showToast(`已複製出「${copy.name}」！`);
}

async function deleteActiveProject() {
  if (projects.length <= 1) { showToast("至少需保留一個活動專案"); return; }
  const cur = getActiveProject();
  if (!await uiConfirm(`確定要刪除專案「${cur.name}」嗎？`)) return;
  projects = projects.filter(p => p.id !== cur.id);
  activeProjectId = projects[0].id;
  saveProjects(); updateCartBar(); renderGames(); renderPlanView();
}

let planViewMode = (typeof window !== "undefined" && window.innerWidth <= 720) ? "card" : "sheet"; // "sheet" | "card"
let planSearch = "";
let planStatusFilter = "all"; // "all" | "pending" | "done"

const OUTDOOR_CATS = ["技巧與精準", "體能與速度", "動腦與記憶", "團隊協作", "攻防與對抗", "反應與節奏", "搞笑與表達"];
const BIGDAY_CATS = ["破冰互動", "舞台競賽", "全場預測/投票", "主持串場梗", "見證/轉場橋段", "抽獎/頒獎"];
const ESCAPE_CATS = ["密碼鎖推理", "空間探索/藏匿", "文字/圖像解謎", "物理機關/操作", "NPC劇情互動", "團隊合作機關"];
const CAT_OPTS = OUTDOOR_CATS;
const MODE_OPTS = ["雙隊PK", "單隊闖關", "單雙隊皆可", "三隊PK"];
const BRANCH_OPTS = ["主線", "支線A", "支線B", "支線C", "隱藏支線", "彩蛋"];
const HUB_META = {
  outdoor: { label: "🌳 嘉年華／HOORAY", title: "嘉年華／HOORAY 活動資料庫", idPrefix: "G", eventTypes: ["hooray", "spring_carnival", "autumn_carnival"], cats: OUTDOOR_CATS, opsSet: "carnival", addBtn: "＋ 新增大地關卡", tabGames: "📚 資料母庫", tabPlan: "🎯 嘉年華/HOORAY企劃", tabOps: "📋 公園場控" },
  bigday:  { label: "BIG DAY",       title: "BIG DAY 主持＆小遊戲資料庫", idPrefix: "BD", eventTypes: ["bigday"], cats: BIGDAY_CATS, opsSet: "bigday", addBtn: "＋ 新增BIG DAY節目", tabGames: "📚 BIG DAY 母庫", tabPlan: "🎯 節目Rundown表", tabOps: "📋 舞台場控" },
  escape:  { label: "密室逃脫",       title: "密室逃脫 主支線＆機關資料庫", idPrefix: "ER", eventTypes: ["escape"], cats: ESCAPE_CATS, opsSet: "escape", addBtn: "＋ 新增密室謎題", tabGames: "📚 密室謎題庫", tabPlan: "🎯 密室主支線表", tabOps: "📋 密室場復" },
  props:   { label: "🧰 道具倉庫",       title: "活動組獨立道具倉庫", idPrefix: "P", eventTypes: [], cats: [], opsSet: "carnival", addBtn: "＋ 新增常備道具", tabGames: "🧰 常備道具清單", tabPlan: "📥 批次匯入", tabOps: "📋 盤點說明" },
  calendar:{ label: "📅 年度行事曆",     title: "活動組年度行事曆＆各活動負責人", idPrefix: "CAL", eventTypes: [], cats: [], opsSet: "carnival", addBtn: "＋ 新增年度活動", tabGames: "🗓️ 1–12月總覽", tabPlan: "📊 負責人總表", tabOps: "📋 排程說明" },
  meetings:{ label: "📝 會議記錄庫",     title: "活動組跨活動會議記錄資料庫", idPrefix: "MTG", eventTypes: [], cats: [], opsSet: "carnival", addBtn: "＋ 新增會議記錄", tabGames: "📝 歷次會議", tabPlan: "🔍 全文搜尋", tabOps: "📋 存檔說明" },
  archives:{ label: "歷屆檔案庫",       title: "歷屆活動檔案庫（2017–2026）", idPrefix: "ARC", eventTypes: [], cats: [], opsSet: "carnival", addBtn: "＋ 匯入／補充歷屆", tabGames: "歷屆總覽", tabPlan: "關卡瀏覽", tabOps: "匯出備份" }
};
let activeHub = "outdoor";
let hubCatFilter = "";
function getHubOfEventType(et) {
  if (et === "bigday") return "bigday";
  if (et === "escape") return "escape";
  return "outdoor";
}
function getHubOfGame(g) {
  if (g.hub) return g.hub;
  const evs = g.eventTypes || [];
  if (evs.length === 1 && evs[0] === "bigday") return "bigday";
  if (evs.length === 1 && evs[0] === "escape") return "escape";
  return "outdoor";
}
function getHubGames(hub) {
  const h = hub || activeHub;
  return GAMES.filter(g => getHubOfGame(g) === h);
}
function getHubProjects(hub) {
  const h = hub || activeHub;
  return projects
    .filter(p => getHubOfEventType(p.eventType) === h)
    .slice()
    .sort((a, b) => (b.archiveDate || "").localeCompare(a.archiveDate || ""));
}

const SHEET_SCHEMAS = {
  carnival: [
    { key: "spot", label: "點位#", type: "text", w: 66, sticky: true, ph: "1" },
    { key: "themeTitle", label: "當屆主題關名", type: "text", w: 175, ph: "輸入關卡名稱..." },
    { key: "hostTitle", label: "關主名詞／角色", type: "text", w: 135, ph: "例：馴獸師" },
    { key: "parkZone", label: "音樂公園分區", type: "text", w: 135, ph: "例：大草皮A區" },
    { key: "category", label: "遊戲類型", type: "select", opts: CAT_OPTS, w: 112 },
    { key: "mode", label: "賽制", type: "select", opts: MODE_OPTS, w: 105 },
    { key: "water", label: "用水", type: "check", w: 58 },
    { key: "props", label: "所需道具清單", type: "textarea", w: 220, ph: "臉盆x2、海綿x4..." },
    { key: "rules", label: "執行步驟／規則", type: "textarea", w: 240, ph: "簡述玩法與過關條件..." },
    { key: "host", label: "主關主", type: "text", w: 96, ph: "姓名" },
    { key: "cohost", label: "配搭關主", type: "text", w: 96, ph: "姓名" },
    { key: "propOwner", label: "道具負責", type: "text", w: 96, ph: "姓名" },
    { key: "notes", label: "避雷筆記", type: "textarea", w: 185, ph: "安全、動線提醒..." },
    { key: "riskChecked", label: "審核✓", type: "check", w: 62 }
  ],
  hooray: [
    { key: "spot", label: "點位#", type: "text", w: 66, sticky: true, ph: "1" },
    { key: "themeTitle", label: "關卡／RPG據點名", type: "text", w: 175, ph: "輸入據點名稱..." },
    { key: "hostTitle", label: "關主／NPC稱號", type: "text", w: 135, ph: "例：城門守衛" },
    { key: "parkZone", label: "場地／區域", type: "text", w: 130, ph: "例：音樂公園草皮" },
    { key: "category", label: "類型", type: "select", opts: CAT_OPTS, w: 110 },
    { key: "mode", label: "賽制", type: "select", opts: MODE_OPTS, w: 105 },
    { key: "water", label: "用水", type: "check", w: 58 },
    { key: "script", label: "🎭 RPG／開場台詞", type: "textarea", w: 230, ph: "NPC 開場劇情台詞..." },
    { key: "props", label: "所需道具清單", type: "textarea", w: 215, ph: "道具與數量..." },
    { key: "rules", label: "執行步驟／規則", type: "textarea", w: 230, ph: "闖關條件與流程..." },
    { key: "host", label: "主關主", type: "text", w: 96, ph: "姓名" },
    { key: "cohost", label: "配搭關主", type: "text", w: 96, ph: "姓名" },
    { key: "propOwner", label: "道具負責", type: "text", w: 96, ph: "姓名" },
    { key: "notes", label: "避雷筆記", type: "textarea", w: 180, ph: "注意事項..." },
    { key: "riskChecked", label: "審核✓", type: "check", w: 62 }
  ],
  bigday: [
    { key: "spot", label: "段次#", type: "text", w: 62, sticky: true, ph: "1" },
    { key: "bdSection", label: "流程區塊", type: "select", opts: ["會前活動", "會後-歡迎新朋友", "會後-公佈得獎", "會後-撒糖", "聚會中段", "其他"], w: 138 },
    { key: "themeTitle", label: "節目／活動名稱", type: "text", w: 185, ph: "例：聖誕情境題動作對比" },
    { key: "category", label: "節目類型", type: "select", opts: BIGDAY_CATS, w: 118 },
    { key: "rules", label: "主持人規則／玩法說明", type: "textarea", w: 245, ph: "規則、淘汰條件、計時..." },
    { key: "script", label: "🎤 題庫／示範題／串場台詞", type: "textarea", w: 270, ph: "示範題、正式題庫、主持稿..." },
    { key: "avCue", label: "預備題／執行細節", type: "textarea", w: 230, ph: "預備題、頒獎收尾、音控..." },
    { key: "host", label: "負責同工", type: "text", w: 110, ph: "阿拍小分隊" },
    { key: "props", label: "所需道具／獎品", type: "textarea", w: 160, ph: "電影票、嗶嗶槌、棉花糖..." },
    { key: "notes", label: "備註／文案窗口", type: "textarea", w: 155, ph: "IG文案、注意事項..." },
    { key: "riskChecked", label: "確認✓", type: "check", w: 62 }
  ],
  escape: [
    { key: "spot", label: "編號#", type: "text", w: 60, sticky: true, ph: "1" },
    { key: "escapeBranch", label: "主／支線", type: "select", opts: BRANCH_OPTS, w: 96 },
    { key: "themeTitle", label: "線索／謎題名稱", type: "text", w: 175, ph: "例：第一次約會地點" },
    { key: "category", label: "解謎類型", type: "select", opts: ESCAPE_CATS, w: 118 },
    { key: "host", label: "負責人", type: "text", w: 86, ph: "姓名" },
    { key: "hostTitle", label: "信上線索", type: "text", w: 145, ph: "例：秘境、偶像劇" },
    { key: "rules", label: "解謎步驟邏輯（步驟1→N）", type: "textarea", w: 275, ph: "步驟1→步驟2→..." },
    { key: "escapeAnswer", label: "🔑 正確答案／容錯", type: "text", w: 155, ph: "例：石底煤礦" },
    { key: "props", label: "道具清單（步驟對應）", type: "textarea", w: 225, ph: "bingo圖、出遊照*12..." },
    { key: "propOwner", label: "道具組／認領", type: "text", w: 120, ph: "負責人名單" },
    { key: "resetSteps", label: "🔄 場復歸位步驟", type: "textarea", w: 215, ph: "歸位、補耗材、鎖定..." },
    { key: "docLinks", label: "📂 原始檔／資料連結", type: "text", w: 170, ph: "Google 試算表網址..." },
    { key: "riskChecked", label: "確認✓", type: "check", w: 62 }
  ]
};

function makeBlankPlanItem(proj, seqNum) {
  const et = proj.eventType || "carnival";
  const evMeta = EVENT_TYPES[et] || EVENT_TYPES.carnival;
  return {
    uid: "rx_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6),
    sourceId: "",
    sourceName: "",
    isOriginal: true,
    cooldownLabel: "✨ 原創",
    spot: String(seqNum),
    bdSection: et === "bigday" ? "會前活動" : "",
    themeTitle: "",
    hostTitle: "",
    parkZone: proj.venue || evMeta.venueDef,
    timeSlot: "",
    avCue: "",
    escapeBranch: et === "escape" ? "主線" : "",
    escapeAnswer: "",
    resetSteps: "",
    docLinks: "",
    changeSummary: "",
    riskChecked: false,
    reviewStatus: "📝 發想中",
    owner: "",
    hostCount: "2位",
    host3: "",
    secSupport: "無",
    decoSupport: "無",
    scoring: "",
    category: et === "escape" ? ESCAPE_CATS[0] : (et === "bigday" ? BIGDAY_CATS[0] : OUTDOOR_CATS[0]),
    mode: et === "bigday" || et === "escape" ? "單隊闖關" : "雙隊PK",
    water: false,
    venue: proj.venue || evMeta.venueDef,
    duration: et === "bigday" ? "10分鐘" : "5分鐘",
    format: "計時/闖關",
    hosts: "2",
    prep: "🟢 低",
    summary: "",
    rules: "",
    notes: "",
    props: "",
    propTags: [],
    craft: "無",
    host: "",
    cohost: "",
    propOwner: "",
    script: "",
    videoUrl: "",
    supports: []
  };
}

function setPlanViewMode(mode) {
  planViewMode = mode;
  document.body.classList.toggle("wide-sheet", mode === "sheet");
  renderPlanView();
}

function addBlankRows(count) {
  const proj = getActiveProject();
  if (!proj.items) proj.items = [];
  const base = proj.items.length;
  for (let i = 0; i < count; i++) {
    proj.items.push(makeBlankPlanItem(proj, base + i + 1));
  }
  saveProjects();
  updateCartBar();
  renderPlanView();
  showToast(`已新增 ${count} 列固定格式空白列`);
  // Focus first new row title cell
  setTimeout(() => {
    const inp = document.querySelector(`[data-row="${base}"][data-col="1"]`);
    if (inp) inp.focus();
  }, 30);
}

function updatePlanCell(uid, key, val) {
  const proj = getActiveProject();
  const item = (proj.items || []).find(x => x.uid === uid);
  if (!item) return;
  item[key] = val;
  if (key === "props") {
    item.propTags = extractPropTagsFromText(val);
  }
  saveProjects();
  updateCartBar();
  updateSheetLiveStats();
}

function extractPropTagsFromText(txt) {
  const s = String(txt || "");
  const known = ["圖板/字卡","臉盆/水桶","搞笑道具","杯子","球類","題庫","桌子","膠帶","水","繩子","氣球","湯匙/筷子","吸管","海綿","乒乓球","眼罩","哨子","呼拉圈","水槍","寶特瓶","巧拼/地墊"];
  return known.filter(k => k.split("/").some(tok => s.includes(tok)));
}

let propsAggScope = "all";

function classifyModeBucket(modeRaw, scaleRaw) {
  const s = String(modeRaw || "").trim();
  const sc = String(scaleRaw || "").trim();
  if (sc === "全體大對抗" || s.includes("大對抗") || s.includes("三隊") || s.includes("四隊") || s.includes("多隊")) return "multi";
  if (s.includes("單/雙") || s.includes("單雙") || s.includes("皆可")) return "flex";
  if (s.includes("雙隊") || s.includes("PK") || s.includes("pk") || s.includes("對抗")) return "double";
  if (s.includes("單隊") || s.includes("闖關")) return "single";
  return "flex";
}

function getItemScale(x) {
  const sc = String(x.stationScale || "").trim();
  if (sc === "大關卡" || sc === "全體大對抗" || sc === "一般關") return sc;
  const m = String(x.mode || "");
  if (m.includes("大對抗")) return "全體大對抗";
  return "一般關";
}

function buildPlanRatioDashboardHtml(items) {
  const total = items.length;
  if (!total) return "";
  const mCnt = { single: 0, double: 0, flex: 0, multi: 0 };
  items.forEach(x => { mCnt[classifyModeBucket(x.mode, x.stationScale)]++; });
  const mMeta = [
    { k: "single", label: "單隊闖關", color: "#0F766E" },
    { k: "double", label: "雙隊PK", color: "#D97706" },
    { k: "flex", label: "單雙皆可", color: "#64748B" },
    { k: "multi", label: "多隊／大對抗", color: "#DC2626" }
  ];
  const mBar = mMeta.filter(m => mCnt[m.k] > 0).map(m =>
    `<div style="width:${(mCnt[m.k]/total*100).toFixed(1)}%;background:${m.color}" title="${m.label} ${mCnt[m.k]} 關"></div>`
  ).join("");
  const mLeg = mMeta.filter(m => mCnt[m.k] > 0).map(m =>
    `<span><i class="ratio-dot" style="background:${m.color}"></i>${m.label} ${mCnt[m.k]} (${Math.round(mCnt[m.k]/total*100)}%)</span>`
  ).join("");
  const mWarn = (mCnt.double / total >= 0.6 && mCnt.flex === 0) ? `<span class="ratio-warn">雙隊比例偏高</span>` : "";

  const wYes = items.filter(x => !!x.water).length;
  const wNo = total - wYes;
  const wPct = Math.round((wYes / total) * 100);
  const wBar = (wYes ? `<div style="width:${(wYes/total*100).toFixed(1)}%;background:#0284C7" title="玩水關 ${wYes}"></div>` : "") +
               (wNo ? `<div style="width:${(wNo/total*100).toFixed(1)}%;background:#94A3B8" title="無水關 ${wNo}"></div>` : "");
  const wLeg = `<span><i class="ratio-dot" style="background:#0284C7"></i>玩水 ${wYes} (${wPct}%)</span><span><i class="ratio-dot" style="background:#94A3B8"></i>無水 ${wNo} (${100-wPct}%)</span>`;
  const wWarn = wPct >= 40 ? `<span class="ratio-warn">玩水偏高・留意雨備</span>` : "";

  const sCnt = { "一般關": 0, "大關卡": 0, "全體大對抗": 0 };
  items.forEach(x => { sCnt[getItemScale(x)]++; });
  const sMeta = [
    { k: "一般關", label: "一般關", color: "#14532D" },
    { k: "大關卡", label: "大關卡", color: "#B45309" },
    { k: "全體大對抗", label: "全體大對抗", color: "#B91C1C" }
  ];
  const sBar = sMeta.filter(s => sCnt[s.k] > 0).map(s =>
    `<div style="width:${(sCnt[s.k]/total*100).toFixed(1)}%;background:${s.color}" title="${s.label} ${sCnt[s.k]} 關"></div>`
  ).join("");
  const sLeg = sMeta.filter(s => sCnt[s.k] > 0).map(s =>
    `<span><i class="ratio-dot" style="background:${s.color}"></i>${s.label} ${sCnt[s.k]}</span>`
  ).join("");
  const bigTotal = sCnt["大關卡"] + sCnt["全體大對抗"];
  const sWarn = bigTotal > 0 ? `<span class="ratio-warn" style="background:#DCFCE7;color:var(--ok-fg);">含 ${bigTotal} 個大關</span>` : "";

  return `
    <div class="ratio-grid" id="planRatioGrid">
      <div class="ratio-card">
        <div class="ratio-head"><span>單雙隊比例</span>${mWarn}</div>
        <div class="ratio-bar">${mBar}</div>
        <div class="ratio-legend">${mLeg}</div>
      </div>
      <div class="ratio-card">
        <div class="ratio-head"><span>玩水比例</span>${wWarn}</div>
        <div class="ratio-bar">${wBar}</div>
        <div class="ratio-legend">${wLeg}</div>
      </div>
      <div class="ratio-card">
        <div class="ratio-head"><span>關卡規模（一般／大關卡）</span>${sWarn}</div>
        <div class="ratio-bar">${sBar}</div>
        <div class="ratio-legend">${sLeg}</div>
      </div>
    </div>
  `;
}

function aggregateProjectProps(items) {
  const map = new Map();
  const splitRe = /[、，,;；\n]+/;
  const qtyRe = /^(.+?)\s*[*×xX＊]\s*(\d+(?:\.\d+)?)\s*(.*)$/;
  (items || []).forEach((it, idx) => {
    const rawProps = String(it.props || "").trim();
    if (!rawProps || rawProps === "無") return;
    const stationLabel = String(it.themeTitle || it.name || `第${idx+1}關`).trim();
    rawProps.split(splitRe).map(t => t.trim()).filter(Boolean).forEach(tok => {
      if (tok === "無" || tok === "-") return;
      let name = tok, qty = 0, unit = "", rawQty = false;
      const m = tok.match(qtyRe);
      if (m) {
        name = m[1].trim();
        qty = parseFloat(m[2]) || 0;
        unit = (m[3] || "").trim();
        rawQty = true;
      } else {
        const m2 = tok.match(/^([^\d]+?)(\d+)\s*(個|支|條|張|副|顆|組|瓶|盒|包|把|根|份|桶|杯|碗|盆|套|面)?$/);
        if (m2 && m2[1].trim().length >= 1) {
          name = m2[1].trim();
          qty = parseFloat(m2[2]) || 0;
          unit = m2[3] || "";
          rawQty = true;
        }
      }
      const key = name.toLowerCase();
      if (!map.has(key)) {
        map.set(key, { name, totalQty: 0, hasQty: false, unit, countMentions: 0, stations: new Set() });
      }
      const entry = map.get(key);
      entry.countMentions++;
      if (rawQty) {
        entry.totalQty += qty;
        entry.hasQty = true;
        if (!entry.unit && unit) entry.unit = unit;
      }
      entry.stations.add(stationLabel);
    });
  });
  return Array.from(map.values())
    .map(e => ({ ...e, stationsList: Array.from(e.stations) }))
    .sort((a, b) => (b.stationsList.length - a.stationsList.length) || (b.totalQty - a.totalQty) || a.name.localeCompare(b.name, "zh-Hant"));
}

function setPropsAggScope(scope) {
  propsAggScope = scope;
  const el = document.getElementById("propsAggPanelWrap");
  if (el) {
    const proj = getActiveProject();
    el.innerHTML = buildPropsAggInnerHtml(proj);
    const d = document.getElementById("propsAggDetails");
    if (d) d.open = true;
  }
}

function buildPropsAggInnerHtml(proj) {
  const allItems = proj.items || [];
  const targetItems = propsAggScope === "approved" ? allItems.filter(isItemApproved) : allItems;
  const agg = aggregateProjectProps(targetItems);
  const approvedCnt = allItems.filter(isItemApproved).length;
  return `
    <details class="props-agg-box" id="propsAggDetails">
      <summary>
        <span>本屆全部道具彙整清單（${propsAggScope === "approved" ? `已定案 ${approvedCnt} 關` : `全部 ${allItems.length} 關`}｜共 ${agg.length} 項道具）</span>
        <span style="font-size:11.5px;color:var(--primary);font-weight:700;">點此展開明細與匯出</span>
      </summary>
      <div class="props-agg-body">
        <div class="props-agg-toolbar">
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            <button type="button" class="reset-btn" style="font-size:12px;${propsAggScope==="all"?"background:var(--primary);color:#fff;":""}" onclick="setPropsAggScope('all')">全部列數 (${allItems.length})</button>
            <button type="button" class="reset-btn" style="font-size:12px;${propsAggScope==="approved"?"background:var(--primary);color:#fff;":""}" onclick="setPropsAggScope('approved')">只看已定案 (${approvedCnt})</button>
          </div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            <button type="button" class="reset-btn" style="font-size:12px;" onclick="copyAggregatedPropsText()">複製採購清單（貼 LINE）</button>
            <button type="button" class="reset-btn" style="font-size:12px;" onclick="exportAggregatedPropsCSV()">匯出道具 CSV</button>
            <button type="button" class="btn btn-outline" style="padding:4px 10px;font-size:12px;" onclick="openPropCompareModal()">比對道具倉庫</button>
          </div>
        </div>
        ${agg.length ? `
          <div class="props-agg-grid">
            ${agg.map(p => {
              const qtyLabel = p.hasQty ? `×${Number.isInteger(p.totalQty) ? p.totalQty : p.totalQty.toFixed(1)}${p.unit || ""}` : `共 ${p.stationsList.length} 關需用`;
              return `
                <div class="props-agg-chip">
                  <div class="props-agg-chip-top">
                    <span>${esc(p.name)}</span>
                    <span class="props-agg-qty">${esc(qtyLabel)}</span>
                  </div>
                  <div class="props-agg-from" title="${esc(p.stationsList.join("、"))}">${esc(p.stationsList.join("、"))}</div>
                </div>
              `;
            }).join("")}
          </div>
        ` : `<div style="font-size:12.5px;color:var(--muted);padding:10px 0;">目前尚未填寫道具內容（在表格「預估道具／定案道具」欄輸入後會自動彙整至此）。</div>`}
      </div>
    </details>
  `;
}

function copyAggregatedPropsText() {
  const proj = getActiveProject();
  const targetItems = propsAggScope === "approved" ? (proj.items || []).filter(isItemApproved) : (proj.items || []);
  const agg = aggregateProjectProps(targetItems);
  if (!agg.length) { showToast("目前沒有可複製的道具明細！"); return; }
  const lines = [`【${proj.name || "活動"} 道具彙整清單（${propsAggScope === "approved" ? "已定案" : "全部列數"}・共 ${agg.length} 項）】`];
  agg.forEach(p => {
    const qtyLabel = p.hasQty ? `×${Number.isInteger(p.totalQty) ? p.totalQty : p.totalQty.toFixed(1)}${p.unit || ""}` : `(${p.stationsList.length}關)`;
    lines.push(`・${p.name} ${qtyLabel} — ${p.stationsList.join("、")}`);
  });
  copyText(lines.join("\n"), `已複製 ${agg.length} 項道具彙整清單（可直接貼到 LINE）！`);
}

function exportAggregatedPropsCSV() {
  const proj = getActiveProject();
  const targetItems = propsAggScope === "approved" ? (proj.items || []).filter(isItemApproved) : (proj.items || []);
  const agg = aggregateProjectProps(targetItems);
  if (!agg.length) { showToast("目前沒有可匯出的道具明細！"); return; }
  const escCsv = v => '"' + String(v || "").replace(/"/g, '""') + '"';
  const rows = [["道具名稱", "彙整數量", "單位", "需用關數", "對應關卡"].map(escCsv).join(",")]
    .concat(agg.map(p => [p.name, p.hasQty ? p.totalQty : "", p.unit || "", p.stationsList.length, p.stationsList.join("、")].map(escCsv).join(",")));
  const stamp = new Date().toISOString().slice(0, 10);
  downloadBlob("\uFEFF" + rows.join("\n"), `道具彙整清單_${(proj.name || "活動").replace(/[\\/:*?"<>|\s]+/g, "_").slice(0, 25)}_${stamp}.csv`, "text/csv;charset=utf-8");
  showToast(`已匯出道具彙整 CSV（共 ${agg.length} 項）！`);
}

function updateSheetLiveStats() {
  const proj = getActiveProject();
  const items = proj.items || [];
  const waterCnt = items.filter(x => x.water).length;
  const riskDone = items.filter(x => x.riskChecked).length;
  const el = document.getElementById("sheetFooterStats");
  if (el) {
    el.innerHTML = `共 <strong>${items.length}</strong> 列 ｜ 已審核確認 <strong>${riskDone}/${items.length}</strong> ｜ 涉水 <strong>${waterCnt}</strong> 關`;
  }
  const mEl = document.getElementById("projMetaRisk");
  if (mEl) mEl.textContent = `${riskDone}/${items.length}`;
  const wEl = document.getElementById("projMetaWater");
  if (wEl) wEl.textContent = `${waterCnt} 關`;
  const rg = document.getElementById("planRatioWrap");
  if (rg) rg.innerHTML = buildPlanRatioDashboardHtml(items);
  const pw = document.getElementById("propsAggPanelWrap");
  if (pw) {
    const wasOpen = document.getElementById("propsAggDetails")?.open;
    pw.innerHTML = buildPropsAggInnerHtml(proj);
    if (wasOpen) { const d = document.getElementById("propsAggDetails"); if (d) d.open = true; }
  }
}

/* === v54: AUTO-COMPRESSED IMAGE ATTACHMENTS (OUTDOOR / BIG DAY / ESCAPE) === */
function compressImageFileToDataUrl(file, maxDim = 640, quality = 0.68) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("read failed"));
    reader.onload = ev => {
      const img = new Image();
      img.onerror = () => reject(new Error("decode failed"));
      img.onload = () => {
        let w = img.naturalWidth || img.width;
        let h = img.naturalHeight || img.height;
        if (w > maxDim || h > maxDim) {
          if (w >= h) { h = Math.round(h * (maxDim / w)); w = maxDim; }
          else { w = Math.round(w * (maxDim / h)); h = maxDim; }
        }
        const canvas = document.createElement("canvas");
        canvas.width = w; canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.fillStyle = "#FFFFFF";
        ctx.fillRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        const dataUrl = canvas.toDataURL("image/jpeg", quality);
        const kb = Math.max(1, Math.round((dataUrl.length * 0.75) / 1024));
        resolve({ dataUrl, kb, w, h });
      };
      img.src = ev.target.result;
    };
    reader.readAsDataURL(file);
  });
}

function openImgLightbox(src) {
  const bd = document.getElementById("imgLightboxBackdrop");
  const el = document.getElementById("imgLightboxEl");
  if (!bd || !el || !src) return;
  el.src = src;
  bd.classList.add("open");
}

function closeImgLightbox() {
  const bd = document.getElementById("imgLightboxBackdrop");
  if (bd) bd.classList.remove("open");
}

document.addEventListener("keydown", function(e) {
  if (e.key === "Escape") closeImgLightbox();
});

function getAttachmentListRef(scope, idOrIdx, create) {
  const proj = getActiveProject();
  if (!proj) return null;
  if (scope === "item") {
    const it = (proj.items || []).find(x => x.uid === idOrIdx);
    if (!it) return null;
    if (!Array.isArray(it.noteImages)) { if (!create) return []; it.noteImages = []; }
    return it.noteImages;
  }
  if (scope === "bigday") {
    const d = ensureBdDoc(proj);
    if (!Array.isArray(d.images)) { if (!create) return []; d.images = []; }
    return d.images;
  }
  if (scope === "escape_sheet") {
    const sh = (proj.escSheets || [])[Number(idOrIdx)];
    if (!sh) return null;
    if (!Array.isArray(sh.images)) { if (!create) return []; sh.images = []; }
    return sh.images;
  }
  if (scope === "escape_wb") {
    const w = ensureEscWb(proj);
    if (!Array.isArray(w.images)) { if (!create) return []; w.images = []; }
    return w.images;
  }
  return null;
}

async function addCompressedImagesToTarget(files, scope, idOrIdx, rerenderFastRev) {
  if (!files || !files.length) return;
  const arr = getAttachmentListRef(scope, idOrIdx, true);
  if (!arr) return;
  let added = 0, totalKb = 0;
  for (const file of files) {
    if (!file || !String(file.type || "").startsWith("image/")) continue;
    try {
      const res = await compressImageFileToDataUrl(file, 640, 0.68);
      arr.push({ id: "img_" + Date.now() + "_" + Math.floor(Math.random() * 10000), dataUrl: res.dataUrl, kb: res.kb });
      added++; totalKb += res.kb;
    } catch (e) { console.warn("[activity-db]", e); }
  }
  if (added) {
    saveProjects();
    if (rerenderFastRev && document.getElementById("projModal")?.classList.contains("open")) {
      renderFastReviewBody();
    }
    renderPlanView();
    showToast(`已自動壓縮並插入 ${added} 張圖片（約 ${totalKb} KB）！`);
  }
}

function onAttachFileInput(ev, scope, idOrIdx, rerenderFastRev) {
  const files = ev.target.files ? Array.from(ev.target.files) : [];
  addCompressedImagesToTarget(files, scope, idOrIdx, rerenderFastRev);
  ev.target.value = "";
}

function onAttachPasteEvent(ev, scope, idOrIdx, rerenderFastRev) {
  const items = (ev.clipboardData && ev.clipboardData.items) || [];
  const imgFiles = [];
  for (let i = 0; i < items.length; i++) {
    if (items[i].type && items[i].type.startsWith("image/")) {
      const f = items[i].getAsFile();
      if (f) imgFiles.push(f);
    }
  }
  if (imgFiles.length) {
    ev.preventDefault();
    addCompressedImagesToTarget(imgFiles, scope, idOrIdx, rerenderFastRev);
  }
}

function removeAttachedImage(scope, idOrIdx, imgId, rerenderFastRev) {
  const arr = getAttachmentListRef(scope, idOrIdx, false);
  if (!arr) return;
  const idx = arr.findIndex(x => x.id === imgId);
  if (idx < 0) return;
  arr.splice(idx, 1);
  saveProjects();
  if (rerenderFastRev && document.getElementById("projModal")?.classList.contains("open")) {
    renderFastReviewBody();
  }
  renderPlanView();
  showToast("已移除附圖");
}

function buildInlineNoteImagesHtml(item) {
  const imgs = Array.isArray(item.noteImages) ? item.noteImages : [];
  const uid = esc(item.uid);
  return `
    <div class="cell-img-bar">
      <label class="cell-img-add" title="上傳或於上方備註格直接 Cmd+V 貼上截圖（會自動壓縮）">
        ＋圖
        <input type="file" accept="image/*" multiple style="display:none;" onchange="onAttachFileInput(event,'item','${uid}',false)" />
      </label>
      ${imgs.map(im => `
        <span class="att-thumb-wrap" title="點擊放大（約 ${im.kb || "?"} KB）">
          <img src="${im.dataUrl}" alt="備註附圖" onclick="openImgLightbox(this.src)" />
          <button type="button" class="att-thumb-del" title="刪除" onclick="event.stopPropagation();removeAttachedImage('item','${uid}','${escJs(im.id)}',false)">×</button>
        </span>
      `).join("")}
    </div>
  `;
}

function buildHubAttachmentStripHtml(scope, idOrIdx, titleLabel) {
  const imgs = getAttachmentListRef(scope, idOrIdx, false) || [];
  const refArg = esc(String(idOrIdx));
  return `
    <div class="hub-att-strip" tabindex="0" onpaste="onAttachPasteEvent(event,'${scope}','${refArg}',false)">
      <div class="hub-att-head">
        <span>${esc(titleLabel)}（共 ${imgs.length} 張・自動壓縮）</span>
        <label class="cell-img-add hub-att-upload-btn" style="padding:4px 10px;font-size:12px;">
          ＋ 插入／貼上圖片
          <input type="file" accept="image/*" multiple style="display:none;" onchange="onAttachFileInput(event,'${scope}','${refArg}',false)" />
        </label>
      </div>
      <div class="hub-att-list">
        ${imgs.length ? imgs.map(im => `
          <span class="att-thumb-wrap lg" title="點擊放大（約 ${im.kb || "?"} KB）">
            <img src="${im.dataUrl}" alt="參考附圖" onclick="openImgLightbox(this.src)" />
            <button type="button" class="att-thumb-del" title="刪除" onclick="event.stopPropagation();removeAttachedImage('${scope}','${refArg}','${escJs(im.id)}',false)">×</button>
          </span>
        `).join("") : `<span style="font-size:12px;color:var(--muted);">尚無附圖，可點右上角上傳，或點一下這塊虛線區域直接按 Cmd+V 貼上截圖。</span>`}
      </div>
    </div>
  `;
}

let _draggedPlanUid = "";

function armPlanRowDrag(handleEl, uid) {
  if (document.body.classList.contains("readonly-mode")) return;
  const tr = handleEl && handleEl.closest("tr");
  if (!tr) return;
  tr.setAttribute("draggable", "true");
  _draggedPlanUid = uid;
}

function disarmPlanRowDrag(tr) {
  if (tr) tr.removeAttribute("draggable");
}

function onPlanRowDragStart(e, uid) {
  if (document.body.classList.contains("readonly-mode")) { e.preventDefault(); return; }
  _draggedPlanUid = uid;
  e.dataTransfer.effectAllowed = "move";
  try { e.dataTransfer.setData("text/plain", uid); } catch (_) { console.warn("[activity-db]", _); }
  const tr = e.currentTarget;
  setTimeout(() => { if (tr) tr.classList.add("row-dragging"); }, 0);
}

function onPlanRowDragOver(e, targetUid) {
  if (!_draggedPlanUid || _draggedPlanUid === targetUid) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = "move";
  const tr = e.currentTarget;
  const rect = tr.getBoundingClientRect();
  const isTop = (e.clientY - rect.top) < (rect.height / 2);
  tr.classList.toggle("drag-over-top", isTop);
  tr.classList.toggle("drag-over-bottom", !isTop);
}

function onPlanRowDragLeave(e) {
  const tr = e.currentTarget;
  if (tr) tr.classList.remove("drag-over-top", "drag-over-bottom");
}

function onPlanRowDrop(e, targetUid) {
  e.preventDefault();
  const tr = e.currentTarget;
  const rect = tr.getBoundingClientRect();
  const insertBefore = (e.clientY - rect.top) < (rect.height / 2);
  if (tr) tr.classList.remove("drag-over-top", "drag-over-bottom");
  const fromUid = _draggedPlanUid || (e.dataTransfer && e.dataTransfer.getData("text/plain"));
  _draggedPlanUid = "";
  if (!fromUid || fromUid === targetUid) return;

  const proj = getActiveProject();
  const items = proj.items || [];
  const fromIdx = items.findIndex(x => x.uid === fromUid);
  if (fromIdx < 0) return;
  const [moved] = items.splice(fromIdx, 1);
  let toIdx = items.findIndex(x => x.uid === targetUid);
  if (toIdx < 0) { items.push(moved); }
  else { items.splice(insertBefore ? toIdx : toIdx + 1, 0, moved); }
  items.forEach((it, i) => { it.spot = String(i + 1); });
  saveProjects();
  renderPlanView();
  showToast("已調整關卡順序並自動重編 1.." + items.length + "！");
}

function onPlanRowDragEnd(e) {
  _draggedPlanUid = "";
  const tr = e.currentTarget;
  if (tr) {
    tr.classList.remove("row-dragging", "drag-over-top", "drag-over-bottom");
    tr.removeAttribute("draggable");
  }
  document.querySelectorAll("tr.drag-over-top, tr.drag-over-bottom, tr.row-dragging").forEach(el => {
    el.classList.remove("drag-over-top", "drag-over-bottom", "row-dragging");
  });
}

function movePlanRow(uid, dir) {
  pushPlanUndo("移動順序");
  const proj = getActiveProject();
  const idx = (proj.items || []).findIndex(x => x.uid === uid);
  if (idx < 0) return;
  const target = idx + dir;
  if (target < 0 || target >= proj.items.length) return;
  const tmp = proj.items[idx];
  proj.items[idx] = proj.items[target];
  proj.items[target] = tmp;
  proj.items.forEach((it, i) => { it.spot = String(i + 1); });
  saveProjects();
  renderPlanView();
}

function dupPlanRow(uid) {
  pushPlanUndo("複製關卡");
  const proj = getActiveProject();
  const idx = (proj.items || []).findIndex(x => x.uid === uid);
  if (idx < 0) return;
  const clone = JSON.parse(JSON.stringify(proj.items[idx]));
  clone.uid = "rx_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6);
  clone.spot = String(proj.items.length + 1);
  if (clone.themeTitle) clone.themeTitle += " (副本)";
  proj.items.splice(idx + 1, 0, clone);
  proj.items.forEach((it, i) => { it.spot = String(i + 1); });
  saveProjects();
  updateCartBar();
  renderPlanView();
  showToast("已複製該列於下方");
}

// === v57 MORE ACTIONS POPOVER MENU ===
let _rowActBtn = null;
function ensureRowActionsPopover() {
  let el = document.getElementById("rowActionsPopover");
  if (!el) {
    el = document.createElement("div");
    el.id = "rowActionsPopover";
    el.className = "row-act-popover";
    el.setAttribute("role", "menu");
    document.body.appendChild(el);
    document.addEventListener("click", (ev) => {
      if (!el.classList.contains("open")) return;
      if (el.contains(ev.target) || (_rowActBtn && _rowActBtn.contains(ev.target))) return;
      closeRowActionsMenu();
    });
    document.addEventListener("keydown", (ev) => {
      if (ev.key === "Escape" && el.classList.contains("open")) closeRowActionsMenu();
    });
    window.addEventListener("scroll", () => { if (el.classList.contains("open")) closeRowActionsMenu(); }, true);
    window.addEventListener("resize", () => { if (el.classList.contains("open")) closeRowActionsMenu(); });
  }
  return el;
}

function closeRowActionsMenu() {
  const el = document.getElementById("rowActionsPopover");
  if (el) el.classList.remove("open");
  if (_rowActBtn) {
    _rowActBtn.setAttribute("aria-expanded", "false");
    _rowActBtn = null;
  }
}

function toggleRowActionsMenu(ev, btn, uid) {
  ev.stopPropagation();
  const el = ensureRowActionsPopover();
  const wasSame = (_rowActBtn === btn && el.classList.contains("open"));
  closeRowActionsMenu();
  if (wasSame) return;

  const safeUid = esc(uid);
  el.innerHTML = `
    <button type="button" class="row-act-item edit-only" role="menuitem" onclick="closeRowActionsMenu();openRowMasterPicker('${safeUid}')">
      <svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
      從母庫帶入到此列
    </button>
    <button type="button" class="row-act-item edit-only" role="menuitem" onclick="closeRowActionsMenu();dupPlanRow('${safeUid}')">
      <svg viewBox="0 0 24 24"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>
      複製此列
    </button>
    <button type="button" class="row-act-item" role="menuitem" onclick="closeRowActionsMenu();copyRemixHostLine('${safeUid}')">
      <svg viewBox="0 0 24 24"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg>
      複製 LINE 關主單
    </button>
    <button type="button" class="row-act-item edit-only" role="menuitem" onclick="closeRowActionsMenu();writeBackToMaster('${safeUid}')">
      <svg viewBox="0 0 24 24"><line x1="12" y1="19" x2="12" y2="5"/><polyline points="5 12 12 5 19 12"/></svg>
      寫入／回寫母庫
    </button>
    <div class="row-act-sep edit-only"></div>
    <button type="button" class="row-act-item danger edit-only" role="menuitem" onclick="closeRowActionsMenu();removeRemixItem('${safeUid}')">
      <svg viewBox="0 0 24 24"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/></svg>
      刪除此列
    </button>
  `;
  el.classList.add("open");
  btn.setAttribute("aria-expanded", "true");
  _rowActBtn = btn;

  const rect = btn.getBoundingClientRect();
  const popW = el.offsetWidth || 184;
  const popH = el.offsetHeight || 200;
  let left = rect.right + 6;
  if (left + popW > window.innerWidth - 8) left = Math.max(8, rect.left - popW - 6);
  let top = rect.top - 4;
  if (top + popH > window.innerHeight - 10) top = Math.max(10, window.innerHeight - popH - 10);
  el.style.left = left + "px";
  el.style.top = top + "px";
}

function onSheetKeyDown(e, rowIdx, colIdx, isTa) {
  if (e.key === "Enter" && (!isTa || e.ctrlKey || e.metaKey)) {
    e.preventDefault();
    const next = document.querySelector(`[data-row="${rowIdx + 1}"][data-col="${colIdx}"]`);
    if (next) { next.focus(); }
    else {
      addBlankRows(1);
      setTimeout(() => {
        const created = document.querySelector(`[data-row="${rowIdx + 1}"][data-col="${colIdx}"]`);
        if (created) created.focus();
      }, 40);
    }
  } else if (!isTa && (e.key === "ArrowDown" || e.key === "ArrowUp")) {
    const step = e.key === "ArrowDown" ? 1 : -1;
    const target = document.querySelector(`[data-row="${rowIdx + step}"][data-col="${colIdx}"]`);
    if (target) { e.preventDefault(); target.focus(); }
  }
}

function getActiveSheetSchema(proj) {
  const p = proj || getActiveProject();
  const et = (p && p.eventType) || "carnival";
  if (typeof OUTDOOR_STAGE_SCHEMAS !== "undefined" && getHubOfEventType(et) === "outdoor") {
    const isHooray = et === "hooray";
    const stageKey = (activeOutdoorStage === "approved" ? "approved_" : "ideation_") + (isHooray ? "hooray" : "carnival");
    if (OUTDOOR_STAGE_SCHEMAS[stageKey]) return OUTDOOR_STAGE_SCHEMAS[stageKey];
  }
  return SHEET_SCHEMAS[et] || SHEET_SCHEMAS.carnival;
}

function getItemCellText(x, c) {
  if (!x || !c) return "";
  if (c.type === "check") return x[c.key] ? "✓" : "";
  if (c.key === "rules") return String(x.rules || x.steps || "");
  if (c.key === "summary") return String(x.summary || x.briefRule || "");
  if (c.key === "owner") return String(x.owner || x.ideaOwner || "");
  return String(x[c.key] == null ? "" : x[c.key]);
}

function encodeTsvCell(v) {
  const s = String(v == null ? "" : v);
  if (/[\t\r\n"]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
  return s;
}

function parseQuotedTSV(raw) {
  const rows = [];
  let row = [], cur = "", inQ = false;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i], nxt = raw[i + 1];
    if (inQ) {
      if (ch === '"' && nxt === '"') { cur += '"'; i++; }
      else if (ch === '"') inQ = false;
      else cur += ch;
    } else {
      if (ch === '"' && cur === "") inQ = true;
      else if (ch === '\t') { row.push(cur); cur = ""; }
      else if (ch === '\r' || ch === '\n') {
        if (ch === '\r' && nxt === '\n') i++;
        row.push(cur);
        if (row.some(c => c.trim() !== "")) rows.push(row);
        row = []; cur = "";
      } else cur += ch;
    }
  }
  if (cur.length || row.length) {
    row.push(cur);
    if (row.some(c => c.trim() !== "")) rows.push(row);
  }
  return rows;
}

function copyTableTSV() {
  const proj = getActiveProject();
  const schema = getActiveSheetSchema(proj);
  const items = (getHubOfEventType(proj.eventType) === "outdoor" && activeOutdoorStage === "approved")
    ? (proj.items || []).filter(isItemApproved)
    : (proj.items || []);
  const header = schema.map(c => encodeTsvCell(c.label)).join("\t");
  const lines = [header];
  items.forEach(x => {
    lines.push(schema.map(c => encodeTsvCell(getItemCellText(x, c))).join("\t"));
  });
  copyText(lines.join("\r\n"));
  const stageLabel = getHubOfEventType(proj.eventType) === "outdoor"
    ? (activeOutdoorStage === "approved" ? "定案關主與執行表" : "關卡發想＆審核表")
    : "目前表格";
  showToast(`已複製「${stageLabel}」共 ${items.length} 列（保留儲存格換行，可直接 Cmd+V 貼入 Excel／Google 試算表）`);
}

function exportProjectMultiSheetExcel() {
  const proj = getActiveProject();
  if (!proj) return;
  const et = proj.eventType || "carnival";
  const isHooray = et === "hooray";
  const s1Schema = (typeof OUTDOOR_STAGE_SCHEMAS !== "undefined" && OUTDOOR_STAGE_SCHEMAS[isHooray ? "ideation_hooray" : "ideation_carnival"])
    || SHEET_SCHEMAS[et] || SHEET_SCHEMAS.carnival;
  const s2Schema = (typeof OUTDOOR_STAGE_SCHEMAS !== "undefined" && OUTDOOR_STAGE_SCHEMAS[isHooray ? "approved_hooray" : "approved_carnival"])
    || s1Schema;

  const escXml = v => String(v == null ? "" : v)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/'/g, "&apos;")
    .replace(/\r?\n/g, "&#10;");

  const buildSheetXml = (sheetName, headers, rows, widths) => {
    const safeName = String(sheetName || "Sheet").replace(/[\\/:?*\[\]]/g, "_").slice(0, 31);
    const colsXml = (widths || headers.map(() => 110))
      .map(w => `<Column ss:AutoFitWidth="0" ss:Width="${w}"/>`).join("");
    const headXml = `<Row ss:Height="24">${headers.map(h => `<Cell ss:StyleID="hdr"><Data ss:Type="String">${escXml(h)}</Data></Cell>`).join("")}</Row>`;
    const bodyXml = rows.map(r => `<Row>${r.map(val => `<Cell ss:StyleID="cell"><Data ss:Type="String">${escXml(val)}</Data></Cell>`).join("")}</Row>`).join("");
    return `<Worksheet ss:Name="${escXml(safeName)}"><Table>${colsXml}${headXml}${bodyXml}</Table></Worksheet>`;
  };

  const allItems = proj.items || [];
  const approvedItems = allItems.filter(isItemApproved);
  const s2Items = approvedItems.length ? approvedItems : allItems;

  // Sheet 1: Stage 1 Ideation & Review
  const s1Rows = allItems.map(x => s1Schema.map(c => getItemCellText(x, c)));
  const s1Widths = s1Schema.map(c => Math.max(60, Math.min(240, Math.round((c.w || 120) * 0.85))));

  // Sheet 2: Stage 2 Approved & Execution
  const s2Rows = s2Items.map(x => s2Schema.map(c => getItemCellText(x, c)));
  const s2Widths = s2Schema.map(c => Math.max(60, Math.min(240, Math.round((c.w || 120) * 0.85))));

  // Sheet 3: Aggregated Props + Warehouse Match
  const propMap = new Map();
  allItems.forEach(x => {
    const parsed = typeof parsePropsList === "function" ? parsePropsList(x.props) : [];
    parsed.forEach(pn => {
      if (!propMap.has(pn)) propMap.set(pn, []);
      propMap.get(pn).push(`#${x.spot || "?"} ${x.themeTitle || x.sourceName || ""}`.trim());
    });
  });
  const s3Headers = ["道具名稱", "使用關數", "使用關卡清單", "大倉比對狀態", "大倉箱號／位置", "大倉庫存"];
  const s3Rows = Array.from(propMap.entries()).map(([pn, usedBy]) => {
    const m = typeof matchPropInVault === "function" ? matchPropInVault(pn) : null;
    return [pn, String(usedBy.length), usedBy.join("、"), m ? "大倉已有" : "需另備／採購", m ? (m.location || "") : "", m ? String(m.qty || "") : ""];
  });
  const s3Widths = [150, 70, 240, 100, 130, 80];

  // Sheet 4: Project Meeting Notes
  const mtgs = (typeof meetingArchive !== "undefined" && Array.isArray(meetingArchive))
    ? meetingArchive.filter(m => m.projectId === proj.id || (m.projectName && m.projectName === proj.name))
    : [];
  const s4Headers = ["日期", "會議標題", "與會人員", "會議重點／決議", "待辦事項"];
  const s4Rows = mtgs.map(m => [
    m.date || "",
    m.title || "",
    m.attendees || "",
    String(m.content || m.summary || "").replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim(),
    Array.isArray(m.actions) ? m.actions.map(a => `${a.done ? "[完成]" : "[待辦]"} ${a.text || ""}${a.owner ? `(${a.owner})` : ""}`).join("\n") : ""
  ]);
  const s4Widths = [90, 160, 130, 260, 200];

  const wbXml = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="hdr">
   <Font ss:FontName="PingFang TC" ss:Size="11" ss:Bold="1" ss:Color="#FFFFFF"/>
   <Interior ss:Color="#0F766E" ss:Pattern="Solid"/>
   <Alignment ss:Horizontal="Center" ss:Vertical="Center" ss:WrapText="1"/>
   <Borders>
    <Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#CBD5E1"/>
    <Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#CBD5E1"/>
   </Borders>
  </Style>
  <Style ss:ID="cell">
   <Font ss:FontName="PingFang TC" ss:Size="10"/>
   <Alignment ss:Vertical="Top" ss:WrapText="1"/>
   <Borders>
    <Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#E2E8F0"/>
    <Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#E2E8F0"/>
   </Borders>
  </Style>
 </Styles>
 ${buildSheetXml("1_關卡發想審核", s1Schema.map(c => c.label), s1Rows, s1Widths)}
 ${buildSheetXml("2_定案關主執行", s2Schema.map(c => c.label), s2Rows, s2Widths)}
 ${buildSheetXml("3_道具彙整清單", s3Headers, s3Rows, s3Widths)}
 ${buildSheetXml("4_會議記錄", s4Headers, s4Rows, s4Widths)}
</Workbook>`;

  const safeTitle = String(proj.name || "活動總檔案").replace(/[\\/:*?"<>|\s]+/g, "_").slice(0, 32);
  const stamp = new Date().toISOString().slice(0, 10);
  downloadBlob(wbXml, `${safeTitle}_完整活動總檔_${stamp}.xls`, "application/vnd.ms-excel;charset=utf-8");
  showToast(`已匯出多分頁 Excel 總檔（含發想審核、定案執行、道具彙整、會議記錄 4 個工作表）`);
}

function openTsvPasteModal() {
  const proj = getActiveProject();
  const et = proj.eventType || "carnival";
  const schema = getActiveSheetSchema(proj);
  const colNames = schema.map((c, i) => `${i+1}.${c.label}`).join(" ｜ ");
  const stageText = getHubOfEventType(et) === "outdoor"
    ? (activeOutdoorStage === "approved" ? "② 定案關主與執行" : "① 關卡發想＆審核")
    : (EVENT_TYPES[et] ? EVENT_TYPES[et].short : "目前表格");
  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <h2>從 Excel / Google 試算表貼上多列</h2>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    <div style="font-size:12.5px;color:var(--muted);margin-bottom:8px;line-height:1.5;">
      請從 Excel 或 Google 試算表複製多列資料後貼在下方，系統會依照「<strong>${esc(stageText)}</strong>」目前畫面的 ${schema.length} 個欄位順序解析（支援儲存格內換行，第一列若是標題會自動略過）：
    </div>
    <div style="font-size:11.5px;background:var(--surface-soft);border:1px solid var(--border);border-radius:8px;padding:8px;margin-bottom:10px;color:#1B4332;line-height:1.5;">
      <strong>欄位順序：</strong>${esc(colNames)}
    </div>
    <textarea id="tsvPasteArea" style="width:100%;min-height:170px;border:1px solid var(--border);border-radius:10px;padding:10px;font-family:monospace;font-size:12.5px;" placeholder="在這裡按 Cmd+V / Ctrl+V 貼上從 Excel 複製的多列內容..."></textarea>
    <div class="card-actions" style="margin-top:10px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('projModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="applyTsvPaste()">匯入進目前表格</button>
    </div>
  `;
  document.getElementById("projModal").classList.add("open");
  setTimeout(() => document.getElementById("tsvPasteArea")?.focus(), 50);
}

function applyTsvPaste() {
  const raw = document.getElementById("tsvPasteArea")?.value || "";
  if (!raw.trim()) { showToast("請先貼上內容"); return; }
  const proj = getActiveProject();
  const schema = getActiveSheetSchema(proj);
  const rows = parseQuotedTSV(raw);
  let added = 0;
  rows.forEach((cols, rIdx) => {
    if (cols.every(c => !c.trim())) return;
    if (rIdx === 0 && (cols[0].includes(schema[0].label.slice(0,2)) || (cols[1] && cols[1].includes(schema[1].label.slice(0,2))))) {
      return;
    }
    const item = makeBlankPlanItem(proj, (proj.items || []).length + 1);
    schema.forEach((colDef, cIdx) => {
      if (cIdx >= cols.length) return;
      const val = (cols[cIdx] || "").trim();
      if (!val) return;
      if (colDef.type === "check") {
        item[colDef.key] = /^(✓|v|y|yes|true|1|是|用水|💧|已確認)$/i.test(val);
      } else {
        item[colDef.key] = val;
      }
    });
    if (item.props) item.propTags = extractPropTagsFromText(item.props);
    proj.items.push(item);
    added++;
  });
  saveProjects();
  updateCartBar();
  renderPlanView();
  closeModal("projModal");
  showToast(`成功從剪貼簿匯入 ${added} 列資料！`);
}

let pickerTargetUid = null;
function openRowMasterPicker(uid) {
  pickerTargetUid = uid;
  const proj = getActiveProject();
  const et = proj.eventType || "carnival";
  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <h2>🔍 從母庫快速帶入到這一列</h2>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    <input id="pickerSearch" class="search-input" style="width:100%;margin-bottom:8px;" placeholder="輸入關鍵字（關名、道具、類型、編號）快速篩選..." oninput="_debouncedPickerRender()" />
    <div id="pickerList" style="max-height:55vh;overflow:auto;border:1px solid var(--border);border-radius:10px;"></div>
  `;
  document.getElementById("projModal").classList.add("open");
  renderPickerList();
  setTimeout(() => document.getElementById("pickerSearch")?.focus(), 40);
}

function renderPickerList() {
  const q = (document.getElementById("pickerSearch")?.value || "").trim().toLowerCase();
  const proj = getActiveProject();
  const et = proj.eventType || "carnival";
  const matched = getHubGames(activeHub).filter(g => {
    if (!q) return true;
    const hay = `${g.id} ${g.name} ${g.aliases||""} ${g.category} ${g.props} ${g.summary} ${g.escapeBranch||""}`.toLowerCase();
    return hay.includes(q);
  }).slice(0, 40);
  const el = document.getElementById("pickerList");
  if (!el) return;
  el.innerHTML = matched.length ? matched.map(g => {
    const cd = getCooldown(g.history);
    return `
      <div class="picker-item" onclick="fillRowFromMaster('${escJs(g.id)}')">
        <div>
          <div style="font-weight:700;font-size:13.5px;color:var(--text);">${esc(g.id)} ${esc(g.name)}</div>
          <div style="font-size:11.5px;color:var(--muted);">${esc(g.category)}・${esc(g.mode)}・${cd.label}・道具：${esc((g.props||"").slice(0,38))}</div>
        </div>
        <button class="btn btn-primary" style="flex:0 0 auto;white-space:nowrap;padding:5px 10px;">套用</button>
      </div>`;
  }).join("") : `<div class="empty-state">找不到符合條件的母庫項目</div>`;
}

function fillRowFromMaster(gameId) {
  const proj = getActiveProject();
  const item = (proj.items || []).find(x => x.uid === pickerTargetUid);
  const g = GAMES.find(x => x.id === gameId);
  if (!item || !g) return;
  const cd = getCooldown(g.history);
  item.sourceId = g.id;
  item.sourceName = g.name;
  item.isOriginal = false;
  item.cooldownLabel = cd.label;
  item.themeTitle = g.name;
  item.hostTitle = g.hostTitle || item.hostTitle;
  item.category = g.category;
  item.mode = g.mode;
  item.water = g.water;
  item.duration = g.duration;
  item.prep = g.prep;
  item.summary = g.summary;
  item.rules = g.rules;
  item.notes = g.notes;
  item.props = g.props;
  item.propTags = [...(g.propTags || [])];
  item.craft = g.craft || "無";
  item.script = g.script || item.script;
  item.videoUrl = g.videoUrl || item.videoUrl;
  item.escapeAnswer = g.escapeAnswer || item.escapeAnswer;
  item.resetSteps = g.resetSteps || item.resetSteps;
  item.docLinks = g.docLinks || item.docLinks;
  saveProjects();
  updateCartBar();
  renderPlanView();
  closeModal("projModal");
  showToast(`已從母庫帶入「${g.name}」至該列！`);
}

let activeEscapeTab = "clues"; // clues | profile | props | schedule | praise | cards

// --- Native BIG DAY Document Editor Helpers ---
function ensureBdDoc(proj) {
  if (!proj.bdDoc) proj.bdDoc = makeBlankBigDayDoc();
  const d = proj.bdDoc;
  if (!Array.isArray(d.activities)) {
    if (Array.isArray(d.sections) && d.sections.length) {
      d.activities = d.sections.map((s, idx) => ({ id: "act_" + idx, label: s.label || "", content: s.body || "" }));
    } else {
      d.activities = [];
    }
  }
  if (d.flow === undefined) d.flow = d.flowSummary || "";
  if (d.questionsToRaise === undefined) d.questionsToRaise = d.questionsNote || "";
  if (!Array.isArray(d.mainQs)) d.mainQs = Array.isArray(d.questions) ? d.questions.slice() : [];
  if (!Array.isArray(d.backupQs)) d.backupQs = [];
  if (d.postAward === undefined) d.postAward = d.afterAward || "";
  if (!Array.isArray(d.budget)) d.budget = [];
  d.budget = d.budget.map((r, idx) => ({
    id: r.id || ("bg_" + idx),
    item: r.item || "",
    totalCost: r.totalCost !== undefined ? r.totalCost : (parseFloat(String(r.total || 0).replace(/[^0-9.-]/g, "")) || 0),
    totalQty: r.totalQty !== undefined ? r.totalQty : (r.qty || ""),
    jzc: r.jzc || "",
    xz: r.xz || "",
    lk: r.lk || "",
    note: r.note || ""
  }));
  return d;
}
function bdSet(key, val) { const d = ensureBdDoc(getActiveProject()); d[key] = val; saveProjects(); }
function bdActSet(id, key, val) {
  const d = ensureBdDoc(getActiveProject());
  const a = (d.activities || []).find(x => x.id === id);
  if (a) { a[key] = val; saveProjects(); }
}
function bdActAdd() {
  const d = ensureBdDoc(getActiveProject());
  d.activities.push({ id: "act_" + Date.now(), label: "新活動段落", content: "" });
  saveProjects(); renderPlanView();
}
function bdActDel(id) {
  const d = ensureBdDoc(getActiveProject());
  d.activities = d.activities.filter(x => x.id !== id);
  saveProjects(); renderPlanView();
}
function bdBudgetAdd() {
  const d = ensureBdDoc(getActiveProject());
  d.budget.push({ id: "bg_" + Date.now(), item: "", totalCost: 0, totalQty: "", jzc: "", xz: "", lk: "", note: "" });
  saveProjects(); renderPlanView();
}
function bdBudgetSet(id, key, val) {
  const d = ensureBdDoc(getActiveProject());
  const r = d.budget.find(x => x.id === id);
  if (!r) return;
  r[key] = key === "totalCost" ? (parseFloat(String(val).replace(/[^0-9.-]/g, "")) || 0) : val;
  saveProjects();
  const sum = d.budget.reduce((s, x) => s + (Number(x.totalCost) || 0), 0);
  const el = document.getElementById("bdBudgetTotalVal");
  if (el) el.textContent = "$" + sum.toLocaleString();
}
function bdBudgetDel(id) {
  const d = ensureBdDoc(getActiveProject());
  d.budget = d.budget.filter(x => x.id !== id);
  saveProjects(); renderPlanView();
}
function bdQSet(listKey, idx, val) {
  const d = ensureBdDoc(getActiveProject());
  d[listKey][idx] = val;
  saveProjects();
}
function bdQAdd(listKey) {
  const d = ensureBdDoc(getActiveProject());
  d[listKey].push("");
  saveProjects(); renderPlanView();
}
function bdQDel(listKey, idx) {
  const d = ensureBdDoc(getActiveProject());
  d[listKey].splice(idx, 1);
  saveProjects(); renderPlanView();
}
function copyBigDayDocText() {
  const proj = getActiveProject();
  const d = ensureBdDoc(proj);
  const sum = (d.budget || []).reduce((s, x) => s + (Number(x.totalCost) || 0), 0);
  const lines = [
    `【${proj.name}】`,
    `• 負責組別：${d.team}`,
    `• BD日期：${d.date}`,
    `• 活動目標：${d.goal}`,
    `• 氛圍：${d.vibe}`,
    `• 活動內容：`,
    ...(d.activities || []).map(a => `  - ${a.label}：${a.content}`),
    `• 聚會流程：${d.flow}`,
    `• 預算（合計 $${sum.toLocaleString()}）：`,
    ...(d.budget || []).map(r => `  - ${r.item}｜$${Number(r.totalCost||0).toLocaleString()}｜總數:${r.totalQty}｜江子翠:${r.jzc}｜新莊:${r.xz}｜林口:${r.lk}｜${r.note}`),
    d.questionsToRaise ? `\n• 想提出的問題：\n${d.questionsToRaise}` : "",
    `\n• 題庫：`,
    d.hostRule,
    d.demoQ,
    ...(d.mainQs || []).map((q, i) => `${i + 1}. ${q}`),
    `\n【預備五題】`,
    ...(d.backupQs || []).map((q, i) => `${i + 1}. ${q}`),
    `\n【頒獎完】\n• ${d.postAward}`
  ].filter(Boolean);
  copyText(lines.join("\n"));
  showToast("已複製完整 BIG DAY 企劃書（可直接貼回 Google 文件或 LINE）");
}
function copyBudgetTSV() {
  const d = ensureBdDoc(getActiveProject());
  const rows = d.budget || [];
  const lines = ["品項\t總金額\t總數量\t江子翠\t新莊\t林口\t剩餘 / 備註"];
  let sum = 0;
  rows.forEach(r => {
    const c = Number(r.totalCost) || 0; sum += c;
    lines.push([r.item, "$" + c.toLocaleString(), r.totalQty, r.jzc, r.xz, r.lk, r.note].join("\t"));
  });
  lines.push(["預算", "$" + sum.toLocaleString(), "-", "-", "-", "-", ""].join("\t"));
  copyText(lines.join("\n"));
  showToast("已複製預算表（直接 Cmd+V 貼回 Google 文件／Excel）");
}

function openArchiveCurrentBigDayModal() {
  const proj = getActiveProject();
  if (!proj) return;
  const d = ensureBdDoc(proj);
  const yrMatch = String(d.date || proj.eventDate || proj.archiveDate || "").match(/(20\d{2})/);
  const yr = yrMatch ? yrMatch[1] : String(new Date().getFullYear());
  const defaultTitle = proj.name && !proj.name.includes(yr) ? `${yr} ${proj.name}` : (proj.name || `${yr} BIG DAY`);
  const body = document.getElementById("detailModalBody");
  if (!body) return;
  body.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;">
      <h2 style="margin:0;font-size:18px;">封存至歷屆檔案庫</h2>
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')" style="padding:4px 10px;">✕</button>
    </div>
    <p style="font-size:13px;color:var(--muted);margin:0 0 12px;line-height:1.55;">
      將目前「<strong>${esc(proj.name || "BIG DAY")}</strong>」的完整企劃內容快照存進「歷屆檔案庫」，方便日後查閱。
    </p>
    <div style="display:grid;grid-template-columns:1fr 110px;gap:10px;margin-bottom:10px;">
      <div class="form-field"><label>封存檔案名稱</label><input id="arcBdName" type="text" value="${esc(defaultTitle)}" /></div>
      <div class="form-field"><label>年份</label><input id="arcBdYear" type="text" value="${esc(yr)}" /></div>
    </div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px;">
      <div class="form-field"><label>場地</label><input id="arcBdVenue" type="text" value="${esc(proj.venue || "教會主會堂")}" /></div>
      <div class="form-field"><label>原檔來源連結（選填）</label><input id="arcBdDriveUrl" type="url" value="${esc(proj.driveUrl || "")}" placeholder="https://docs.google.com/..." /></div>
    </div>
    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="confirmArchiveCurrentBigDay()">確認封存</button>
    </div>
  `;
  openModal("detailModal");
}
function confirmArchiveCurrentBigDay() {
  const proj = getActiveProject();
  if (!proj) return;
  const d = ensureBdDoc(proj);
  const name = (document.getElementById("arcBdName")?.value || "").trim() || proj.name || "BIG DAY";
  const yr = (document.getElementById("arcBdYear")?.value || "").trim() || String(new Date().getFullYear());
  const venue = (document.getElementById("arcBdVenue")?.value || "").trim() || proj.venue || "教會主會堂";
  const driveUrl = (document.getElementById("arcBdDriveUrl")?.value || "").trim();
  const items = [];
  const srcList = (Array.isArray(d.activities) && d.activities.length) ? d.activities : (Array.isArray(d.sections) ? d.sections : []);
  srcList.forEach((sec, idx) => {
    const bodyText = sec.content || sec.body || "";
    items.push({
      uid: `arc_bd_${Date.now()}_${idx}`,
      spot: String(idx + 1),
      themeTitle: sec.label || `段落 ${idx + 1}`,
      sourceName: sec.label || `段落 ${idx + 1}`,
      mode: "節目橋段",
      ideaOwner: d.team || proj.lead || "",
      briefRule: bodyText.slice(0, 120),
      steps: bodyText,
      props: "",
      notes: idx === 0 && (d.flow || d.flowSummary) ? `流程：${d.flow || d.flowSummary}` : "",
      water: false
    });
  });
  if (Array.isArray(d.questions) && d.questions.length) {
    items.push({
      uid: `arc_bd_${Date.now()}_q`,
      spot: String(items.length + 1),
      themeTitle: "互動題庫與頒獎名單",
      sourceName: "互動題庫與頒獎名單",
      mode: "題庫名單",
      briefRule: d.questions.slice(0, 3).join("\n"),
      steps: d.questions.join("\n"),
      props: "",
      notes: d.hostRule || "",
      water: false
    });
  }
  const snapshot = {
    id: "proj_arc_custom_" + Date.now(),
    eventType: "bigday",
    name,
    archiveDate: `${yr}-01-01`,
    eventDate: d.date || yr,
    theme: proj.theme || name,
    eventTag: yr,
    venue,
    sourceFile: "BIG DAY 工作區封存",
    driveUrl,
    isCustomArchive: true,
    items
  };
  const list = loadCustomArchives();
  list.unshift(snapshot);
  saveCustomArchives(list);
  closeModal("detailModal");
  showToast(`已將「${name}」封存至歷屆檔案庫（共 ${items.length} 筆）`);
}

function renderNativeBigDayView(proj) {
  const d = ensureBdDoc(proj);
  const sum = (d.budget || []).reduce((s, x) => s + (Number(x.totalCost) || 0), 0);
  const bdProjs = getHubProjects("bigday");
  const isPigeon = proj.id === "proj_bigday_2024_pigeon" || String(proj.name || "").includes("金鴿獎");
  document.body.classList.remove("wide-sheet");
  document.getElementById("planContainer").innerHTML = `
    <div class="proj-bar">
      <div class="proj-row" style="justify-content:space-between;flex-wrap:wrap;gap:8px;">
        <div class="out-slot-tabs" role="tablist" aria-label="BIG DAY 固定活動工作區">
          ${bdProjs.map(p => {
            const lbl = p.id === "proj_bigday_2024_pigeon" ? "金鴿獎" : (p.id === "proj_bigday_20261226" ? "BIG DAY" : (p.name || "BIG DAY"));
            return `<button type="button" role="tab" aria-selected="${p.id === proj.id ? "true" : "false"}" class="out-slot-btn ${p.id === proj.id ? "active" : ""}" onclick="switchProject('${escJs(p.id)}')">${esc(lbl)}</button>`;
          }).join("")}
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <button type="button" class="reset-btn arc-write-only" style="background:var(--primary);color:#fff;border-color:var(--primary);" onclick="openArchiveCurrentBigDayModal()">封存至歷屆檔案庫</button>
          <button type="button" class="reset-btn" onclick="copyBigDayDocText()">複製給 Google 文件</button>
          <div class="tb-more-wrap">
            <button type="button" class="reset-btn" onclick="toggleToolbarMoreMenu(event)">更多工具 ▾</button>
            <div class="tb-more-menu" role="menu">
              <div class="tb-more-group">經費與手冊匯出</div>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openBudgetModal();"><span>預算與墊款報帳</span><small>教會財務</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openEventHandbookModal();"><span>產出完整活動手冊</span><small>A4／HTML</small></button>
            </div>
          </div>
        </div>
      </div>
      <div class="proj-fields-grid">
        <div class="pf-item" style="grid-column:span 2;"><label>當屆活動名稱</label><input type="text" value="${esc(proj.name || "")}" placeholder="${isPigeon ? "例：2026 金鴿獎頒獎典禮" : "例：2026 聖誕 BIG DAY"}" oninput="updateProjTitle(this.value);const t=document.querySelector('.doc-title-inp');if(t)t.value=this.value;" /></div>
        <div class="pf-item"><label>活動日期</label><input type="text" value="${esc(d.date || proj.eventDate || proj.archiveDate || "")}" placeholder="例：2026/12/26" oninput="bdSet('date',this.value);updateProjField('eventDate',this.value)" /></div>
        <div class="pf-item"><label>負責組別／總召</label><input type="text" value="${esc(d.team || proj.lead || "")}" placeholder="例：阿拍小分隊" oninput="bdSet('team',this.value);updateProjField('lead',this.value)" /></div>
        <div class="pf-item" style="grid-column:span 2;"><label>活動場地</label><input type="text" value="${esc(proj.venue || "教會主會堂")}" placeholder="例：教會主會堂（江子翠／新莊／林口）" oninput="updateProjField('venue',this.value)" /></div>
      </div>
    </div>

    <div class="doc-sheet">
      <div class="doc-title-row">
        <input class="doc-title-inp" type="text" value="${esc(proj.name)}" oninput="updateProjTitle(this.value);" />
      </div>

      <ul class="doc-meta-list">
        <li><div class="doc-meta-row"><strong>活動目標：</strong><input class="doc-inline-inp" value="${esc(d.goal)}" placeholder="輸入本次 BIG DAY 目標..." oninput="bdSet('goal',this.value)" /></div></li>
        <li><div class="doc-meta-row"><strong>氛圍：</strong><input class="doc-inline-inp" value="${esc(d.vibe)}" placeholder="例：歡樂" oninput="bdSet('vibe',this.value)" /></div></li>
      </ul>

      <div class="doc-sec-head">
        <span>• 活動內容</span>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:4px 10px;font-size:12px;" onclick="bdActAdd()">＋ 新增活動段落</button>
      </div>
      ${(d.activities || []).map(a => `
        <div class="doc-act-item">
          <div class="doc-act-top">
            <input class="doc-act-label" value="${esc(a.label)}" placeholder="例：會前活動" oninput="bdActSet('${escJs(a.id)}','label',this.value)" />
            <span style="flex:1;"></span>
            <button class="btn btn-outline" style="flex:0 0 auto;padding:3px 9px;font-size:11.5px;margin-right:6px;" title="將此段活動收入 BIG DAY 母庫（需再次確認）" onclick="openConfirmBigDayToMaster('${escJs(a.id)}')">⬆️ 收入母庫</button>
            <button class="row-op-btn del" title="刪除此段落" onclick="bdActDel('${escJs(a.id)}')">✕</button>
          </div>
          <textarea class="doc-act-body" placeholder="輸入此段活動說明與執行方式..." oninput="bdActSet('${escJs(a.id)}','content',this.value)">${esc(a.content)}</textarea>
        </div>
      `).join("")}

      <div class="doc-sec-head"><span>• 聚會流程</span></div>
      <input class="doc-inline-inp" style="width:100%;" value="${esc(d.flow)}" placeholder="例：會前活動" oninput="bdSet('flow',this.value)" />

      <div class="doc-sec-head" style="margin-top:18px;">
        <span>• 預算</span>
        <div style="display:flex;gap:6px;">
          <button class="btn btn-outline" style="flex:0 0 auto;padding:4px 10px;font-size:12px;" onclick="bdBudgetAdd()">＋ 新增品項</button>
          <button class="btn btn-outline" style="flex:0 0 auto;padding:4px 10px;font-size:12px;" onclick="copyBudgetTSV()">📄 複製預算表</button>
        </div>
      </div>
      <div class="sheet-wrap" style="max-height:none;">
        <table class="excel-tbl">
          <thead>
            <tr>
              <th style="width:40px;text-align:center;">刪</th>
              <th style="min-width:130px;">品項</th>
              <th style="min-width:100px;">總金額</th>
              <th style="min-width:85px;">總數量</th>
              <th style="min-width:85px;">江子翠</th>
              <th style="min-width:85px;">新莊</th>
              <th style="min-width:85px;">林口</th>
              <th style="min-width:155px;">剩餘 / 備註</th>
            </tr>
          </thead>
          <tbody>
            ${(d.budget || []).map(r => `
              <tr>
                <td style="text-align:center;"><button class="row-op-btn del" onclick="bdBudgetDel('${escJs(r.id)}')">✕</button></td>
                <td><input class="cell-inp" value="${esc(r.item)}" oninput="bdBudgetSet('${escJs(r.id)}','item',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.totalCost ? '$'+Number(r.totalCost).toLocaleString() : '')}" oninput="bdBudgetSet('${escJs(r.id)}','totalCost',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.totalQty)}" oninput="bdBudgetSet('${escJs(r.id)}','totalQty',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.jzc)}" oninput="bdBudgetSet('${escJs(r.id)}','jzc',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.xz)}" oninput="bdBudgetSet('${escJs(r.id)}','xz',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.lk)}" oninput="bdBudgetSet('${escJs(r.id)}','lk',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.note)}" oninput="bdBudgetSet('${escJs(r.id)}','note',this.value)" /></td>
              </tr>
            `).join("")}
            <tr style="background:var(--surface-soft);font-weight:800;">
              <td></td>
              <td style="padding:8px 10px;">預算</td>
              <td style="padding:8px 10px;color:var(--warn-fg);" id="bdBudgetTotalVal">$${sum.toLocaleString()}</td>
              <td style="padding:8px 10px;color:var(--muted);">-</td>
              <td style="padding:8px 10px;color:var(--muted);">-</td>
              <td style="padding:8px 10px;color:var(--muted);">-</td>
              <td style="padding:8px 10px;color:var(--muted);">-</td>
              <td></td>
            </tr>
          </tbody>
        </table>
      </div>

      <div class="doc-sec-head"><span>• 想提出的問題</span></div>
      <textarea class="doc-act-body" style="min-height:46px;" placeholder="記錄企劃討論時想提出的問題..." oninput="bdSet('questionsToRaise',this.value)">${esc(d.questionsToRaise)}</textarea>

      <div class="doc-sec-head">
        <span>• 題庫</span>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:4px 10px;font-size:12px;" onclick="bdQAdd('mainQs')">＋ 新增一題</button>
      </div>
      <textarea class="doc-act-body" style="min-height:54px;margin-bottom:8px;background:#FAFCFB;font-weight:600;" placeholder="主持人規則..." oninput="bdSet('hostRule',this.value)">${esc(d.hostRule)}</textarea>
      <div class="doc-q-row" style="margin-bottom:10px;">
        <span class="doc-q-num" style="min-width:48px;color:var(--info-fg);">示範</span>
        <input class="doc-inline-inp" value="${esc(d.demoQ)}" oninput="bdSet('demoQ',this.value)" />
      </div>
      ${(d.mainQs || []).map((q, i) => `
        <div class="doc-q-row">
          <span class="doc-q-num">${i + 1}.</span>
          <input class="doc-inline-inp" value="${esc(q)}" oninput="bdQSet('mainQs',${i},this.value)" />
          <button class="row-op-btn del" title="刪除此題" onclick="bdQDel('mainQs',${i})">✕</button>
        </div>
      `).join("")}

      <div class="doc-sec-head" style="margin-top:16px;">
        <span class="doc-hl-cyan">預備五題</span>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:4px 10px;font-size:12px;" onclick="bdQAdd('backupQs')">＋ 新增預備題</button>
      </div>
      ${(d.backupQs || []).map((q, i) => `
        <div class="doc-q-row">
          <span class="doc-q-num">${i + 1}.</span>
          <input class="doc-inline-inp" value="${esc(q)}" oninput="bdQSet('backupQs',${i},this.value)" />
          <button class="row-op-btn del" title="刪除" onclick="bdQDel('backupQs',${i})">✕</button>
        </div>
      `).join("")}

      <div class="doc-sec-head" style="margin-top:16px;">
        <span class="doc-hl-yellow">頒獎完</span>
      </div>
      <input class="doc-inline-inp" style="width:100%;" value="${esc(d.postAward)}" oninput="bdSet('postAward',this.value)" />
      ${buildHubAttachmentStripHtml('bigday', 'bd', 'BIG DAY 企劃附圖（舞台／道具／流程參考）')}
    </div>
  `;
}

// --- Native Escape Room 6-Tab Workbook Editor Helpers ---
function ensureEscWb(proj) {
  if (!proj.escWb) proj.escWb = makeBlankEscapeWorkbook();
  return proj.escWb;
}
function switchEscapeTab(t) { activeEscapeTab = t; renderPlanView(); }
function escSetField(key, val) { const w = ensureEscWb(getActiveProject()); w[key] = val; saveProjects(); }
function escRowSet(arrKey, id, key, val) {
  const w = ensureEscWb(getActiveProject());
  const r = (w[arrKey] || []).find(x => x.id === id);
  if (r) { r[key] = val; saveProjects(); }
}
function escRowAdd(arrKey, tpl) {
  const w = ensureEscWb(getActiveProject());
  if (!w[arrKey]) w[arrKey] = [];
  w[arrKey].push(Object.assign({ id: arrKey + "_" + Date.now() }, tpl));
  saveProjects(); renderPlanView();
}
function escRowDel(arrKey, id) {
  const w = ensureEscWb(getActiveProject());
  w[arrKey] = (w[arrKey] || []).filter(x => x.id !== id);
  saveProjects(); renderPlanView();
}
function quoteExcelTsvCell(v) {
  const s = String(v == null ? "" : v).replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  if (/[\t\n"]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
  return s;
}
function exportEscapeMultiSheetExcel() {
  const proj = getActiveProject();
  if (!proj) return;
  const escXml = v => String(v == null ? "" : v)
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/'/g, "&apos;")
    .replace(/\r?\n/g, "&#10;");
  const usedNames = new Set();
  const makeSheetName = (raw, idx) => {
    let base = String(raw || `分頁${idx + 1}`).replace(/[\\/:?*\[\]]/g, "_").trim() || `分頁${idx + 1}`;
    base = base.slice(0, 31);
    let cand = base, n = 2;
    while (usedNames.has(cand.toLowerCase())) {
      const suf = `_${n++}`;
      cand = base.slice(0, 31 - suf.length) + suf;
    }
    usedNames.add(cand.toLowerCase());
    return cand;
  };
  const buildSheetXml = (sheetName, idx, headers, rows) => {
    const safeName = makeSheetName(sheetName, idx);
    const colCount = Math.max(headers.length, ...(rows.map(r => r.length)), 1);
    const colsXml = Array.from({ length: colCount }, () => `<Column ss:AutoFitWidth="0" ss:Width="140"/>`).join("");
    const headXml = headers.length
      ? `<Row ss:Height="24">${headers.map(h => `<Cell ss:StyleID="hdr"><Data ss:Type="String">${escXml(h)}</Data></Cell>`).join("")}</Row>`
      : "";
    const bodyXml = rows.map(r => `<Row>${r.map(val => `<Cell ss:StyleID="cell"><Data ss:Type="String">${escXml(val)}</Data></Cell>`).join("")}</Row>`).join("");
    return `<Worksheet ss:Name="${escXml(safeName)}"><Table>${colsXml}${headXml}${bodyXml}</Table></Worksheet>`;
  };
  const worksheets = [];
  if (Array.isArray(proj.escSheets) && proj.escSheets.length) {
    proj.escSheets.forEach((sh, idx) => {
      const headers = Array.isArray(sh.cols) ? sh.cols : [];
      const rows = (sh.rows || []).map(r => headers.map((_, ci) => (r && r[ci] != null) ? r[ci] : ""));
      worksheets.push(buildSheetXml(sh.name || `工作表${idx + 1}`, idx, headers, rows));
    });
  } else {
    const w = ensureEscWb(proj);
    worksheets.push(buildSheetXml("線索與步驟", 0, ["負責人","線索","步驟一","步驟二","步驟三","步驟四","步驟五","步驟六","步驟七","步驟八","信上線索","備註"],
      (w.clues || []).map(r => [r.owner,r.clue,r.s1,r.s2,r.s3,r.s4,r.s5,r.s6,r.s7,r.s8,r.letterClue,r.note])));
    worksheets.push(buildSheetXml("主角檔案與正解", 1, ["欄位／題目","內容／答案","備註1","備註2"], [
      ...(w.profile || []).map(r => [r.k, r.v, "", ""]),
      ["--- 正確答案 ---", "", "", ""],
      ...(w.answers || []).map(r => [r.q, r.a, r.n1, r.n2])
    ]));
    worksheets.push(buildSheetXml("道具清單", 2, ["負責人","線索","角色職責","步驟一","步驟二","步驟三","步驟四","步驟五","步驟六","總清單"],
      (w.propsList || []).map(r => [r.owner,r.clue,r.role,r.s1,r.s2,r.s3,r.s4,r.s5,r.s6,r.total])));
    worksheets.push(buildSheetXml("場次排班", 3, ["時段","場外招待（教會）","場外招待（上海）","宅男","場控","人數","備註"], [
      [w.day1Label || "Day 1", "", "", "", "", "", ""],
      ...(w.day1Rows || []).map(r => [r.time,r.hostA,r.hostB,r.npc,r.ctrl,r.pax,r.note]),
      [w.day2Label || "Day 2", "", "", "", "", "", ""],
      ...(w.day2Rows || []).map(r => [r.time,r.hostA,r.hostB,r.npc,r.ctrl,r.pax,r.note])
    ]));
    worksheets.push(buildSheetXml("誇獎語錄", 4, ["類型","男","女"], (w.praise || []).map(r => [r.type, r.male, r.female])));
    worksheets.push(buildSheetXml("拍照手舉牌", 5, ["成功","失敗"], (w.photoCards || []).map(r => [r.win, r.lose])));
  }
  const xml = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="Default" ss:Name="Normal"><Alignment ss:Vertical="Top" ss:WrapText="1"/><Font ss:FontName="PingFang TC" ss:Size="10"/></Style>
  <Style ss:ID="hdr"><Alignment ss:Vertical="Center" ss:WrapText="1"/><Font ss:FontName="PingFang TC" ss:Size="10" ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#4338CA" ss:Pattern="Solid"/></Style>
  <Style ss:ID="cell"><Alignment ss:Vertical="Top" ss:WrapText="1"/><Font ss:FontName="PingFang TC" ss:Size="10"/></Style>
 </Styles>
 ${worksheets.join("\n ")}
</Workbook>`;
  const blob = new Blob(["\uFEFF" + xml], { type: "application/vnd.ms-excel;charset=utf-8;" });
  const a = document.createElement("a");
  const safeFile = String(proj.name || "密室逃脫總檔").replace(/[\\/:*?"<>|]/g, "_");
  a.href = URL.createObjectURL(blob);
  a.download = `${safeFile}.xls`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1500);
  showToast(`已匯出「${safeFile}.xls」（完整 ${worksheets.length} 個工作表）`);
}
function copyEscapeTabTSV() {
  const w = ensureEscWb(getActiveProject());
  const clean = quoteExcelTsvCell;
  let lines = [];
  if (activeEscapeTab === "clues") {
    lines.push(["負責人","線索","步驟一","步驟二","步驟三","步驟四","步驟五","步驟六","步驟七","步驟八","信上線索","備註"].join("\t"));
    (w.clues||[]).forEach(r => lines.push([r.owner,r.clue,r.s1,r.s2,r.s3,r.s4,r.s5,r.s6,r.s7,r.s8,r.letterClue,r.note].map(clean).join("\t")));
  } else if (activeEscapeTab === "profile") {
    lines.push("欄位\t內容");
    (w.profile||[]).forEach(r => lines.push([r.k, r.v].map(clean).join("\t")));
    lines.push("", "正確答案\t答案\t備註1\t備註2");
    (w.answers||[]).forEach(r => lines.push([r.q, r.a, r.n1, r.n2].map(clean).join("\t")));
  } else if (activeEscapeTab === "props") {
    lines.push(["負責人","線索","角色職責","步驟一","步驟二","步驟三","步驟四","步驟五","步驟六","總清單"].join("\t"));
    (w.propsList||[]).forEach(r => lines.push([r.owner,r.clue,r.role,r.s1,r.s2,r.s3,r.s4,r.s5,r.s6,r.total].map(clean).join("\t")));
  } else if (activeEscapeTab === "schedule") {
    lines.push([w.day1Label,"場外招待（教會）","場外招待（上海）/接電話","宅男","場控","人數","備註"].join("\t"));
    (w.day1Rows||[]).forEach(r => lines.push([r.time,r.hostA,r.hostB,r.npc,r.ctrl,r.pax,r.note].map(clean).join("\t")));
    lines.push("", [w.day2Label,"場外招待（教會）","場外招待（上海）/接電話","宅男","場控","人數","備註"].join("\t"));
    (w.day2Rows||[]).forEach(r => lines.push([r.time,r.hostA,r.hostB,r.npc,r.ctrl,r.pax,r.note].map(clean).join("\t")));
  } else if (activeEscapeTab === "praise") {
    lines.push("類型\t男\t女");
    (w.praise||[]).forEach(r => lines.push([r.type, r.male, r.female].map(clean).join("\t")));
  } else if (activeEscapeTab === "cards") {
    lines.push("成功\t失敗");
    (w.photoCards||[]).forEach(r => lines.push([r.win, r.lose].map(clean).join("\t")));
  }
  copyText(lines.join("\n"));
  showToast("已複製目前分頁表格（可直接貼回 Google 試算表／Excel）");
}

let activeGenericSheetIdx = 0;
let gsFilterQuery = "";

function switchGenericSheet(idx) {
  activeGenericSheetIdx = idx;
  gsFilterQuery = "";
  flashPlanSkeleton(() => renderPlanView());
}
function onGsFilterInput(val) {
  gsFilterQuery = val || "";
  const q = gsFilterQuery.trim().toLowerCase();
  const tbody = document.getElementById("gsSheetTbody");
  const stat = document.getElementById("gsFilterStat");
  if (!tbody) return;
  let shown = 0, total = 0;
  tbody.querySelectorAll("tr[data-gs-row]").forEach(tr => {
    total++;
    const txt = (tr.dataset.gsSearch || "").toLowerCase();
    const ok = !q || txt.includes(q);
    tr.style.display = ok ? "" : "none";
    if (ok) shown++;
  });
  if (stat) stat.textContent = q ? `顯示 ${shown} / ${total} 列` : `共 ${total} 列`;
}
function gsCellSet(sIdx, rIdx, cIdx, val) {
  const proj = getActiveProject();
  if (!proj.escSheets || !proj.escSheets[sIdx]) return;
  proj.escSheets[sIdx].rows[rIdx][cIdx] = val;
  saveProjects();
}
function gsRowAdd(sIdx) {
  const proj = getActiveProject();
  const sh = proj.escSheets && proj.escSheets[sIdx];
  if (!sh) return;
  sh.rows.push(sh.cols.map(() => ""));
  saveProjects();
  renderPlanView();
  showToast("已於「" + sh.name + "」新增 1 列");
}
function gsRowDel(sIdx, rIdx) {
  const proj = getActiveProject();
  const sh = proj.escSheets && proj.escSheets[sIdx];
  if (!sh) return;
  sh.rows.splice(rIdx, 1);
  saveProjects();
  renderPlanView();
}
const ESCAPE_SHEET_BLOCKS = [
  {
    key: "cipher", title: "密碼／線索對照表", desc: "適用解謎破譯型（摩斯密碼、代號、解謎規則對照）",
    name: "密碼／線索代號", note: "可在此放本屆專屬的密碼表、符號對照或初始密碼規則。",
    cols: ["類別", "密碼／符號", "名稱", "代號", "說明"],
    rows: [["文本", "", "", "", ""], ["解密方式", "", "", "", ""]]
  },
  {
    key: "roles", title: "角色／嫌疑人＆演員表", desc: "適用偵探推理、劇本殺或需要真人 NPC 的密室",
    name: "角色與演員表", note: "",
    cols: ["角色／姓名", "身分定位", "演員／負責", "背景與關鍵線索", "服裝／道具"],
    rows: [["", "", "", "", ""], ["", "", "", "", ""]]
  },
  {
    key: "docs", title: "文件／日記／筆記本文案庫", desc: "適用劇情探索型（信件、日記、報導、筆記本頁次）",
    name: "文件與筆記本文案", note: "",
    cols: ["編號／日期", "文件類型", "完整文案內容", "對應關卡", "完成狀態"],
    rows: [["1", "", "", "", ""], ["2", "", "", "", ""]]
  },
  {
    key: "market", title: "市集小遊戲＆打卡牌", desc: "有搭配周邊市集攤位、拍照打卡牌時加掛",
    name: "市集小遊戲＆打卡牌", note: "",
    cols: ["編號", "遊戲／打卡牌名稱", "規則與玩法", "獎勵／價位", "所需道具", "備註"],
    rows: [["1", "", "", "", "", ""], ["2", "", "", "", "", ""]]
  }
];

function openGsAddSheetModal() {
  const proj = getActiveProject();
  if (!proj) return;
  const cards = ESCAPE_SHEET_BLOCKS.map(b => `
    <div style="border:1.5px solid var(--border);border-radius:12px;padding:12px 14px;background:var(--card);display:flex;align-items:center;justify-content:space-between;gap:12px;">
      <div>
        <div style="font-weight:800;font-size:14px;color:var(--ink);">${esc(b.title)}</div>
        <div style="font-size:12px;color:var(--muted);margin-top:2px;">${esc(b.desc)}</div>
        <div style="font-size:11px;color:var(--primary);margin-top:4px;">預設欄位：${esc(b.cols.join(" ／ "))}</div>
      </div>
      <button type="button" class="btn btn-primary" style="flex:0 0 auto;white-space:nowrap;padding:7px 14px;font-size:12.5px;" onclick="gsAddPresetBlock('${b.key}')">＋ 套用</button>
    </div>
  `).join("");
  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header"><h2>＋ 新增密室工作表分頁</h2><button type="button" class="close-btn" onclick="closeModal('projModal')">×</button></div>
    <p style="font-size:13px;color:var(--muted);margin:0 0 12px;">依今年密室主題自由加掛積木分頁，或直接建立空白自訂表（新增後都可隨時改名、增刪欄位或刪除分頁）。</p>
    <div style="display:grid;gap:8px;margin-bottom:16px;">${cards}</div>
    <div style="border-top:1px solid var(--border);padding-top:14px;">
      <div style="font-weight:800;font-size:13.5px;color:var(--ink);margin-bottom:8px;">或建立「完全自訂」空白表格</div>
      <form onsubmit="gsAddCustomSheetSubmit(event)" style="display:grid;gap:8px;">
        <div class="form-field"><label>分頁名稱 <span class="req">*</span></label><input id="gsNewName" required placeholder="例如：B-2.支線道具、D-4.音效清單" /></div>
        <div class="form-field"><label>欄位名稱（用逗號分隔）</label><input id="gsNewCols" value="編號, 項目, 內容, 負責人, 備註" /></div>
        <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:4px;">
          <button type="button" class="btn btn-outline" style="flex:0 0 auto;" onclick="closeModal('projModal')">取消</button>
          <button type="submit" class="btn btn-primary" style="flex:0 0 auto;">＋ 建立空白分頁</button>
        </div>
      </form>
    </div>
  `;
  openModal("projModal");
}
function gsAddPresetBlock(key) {
  const proj = getActiveProject();
  const blk = ESCAPE_SHEET_BLOCKS.find(b => b.key === key);
  if (!proj || !blk) return;
  if (!proj.escSheets) proj.escSheets = [];
  proj.escSheets.push({
    id: "gs_" + Date.now(),
    name: blk.name,
    note: blk.note || "",
    cols: blk.cols.slice(),
    rows: blk.rows.map(r => r.slice())
  });
  activeGenericSheetIdx = proj.escSheets.length - 1;
  saveProjects();
  closeModal("projModal");
  renderPlanView();
  showToast("已加入主題積木分頁「" + blk.name + "」");
}
function gsAddCustomSheetSubmit(ev) {
  ev.preventDefault();
  const proj = getActiveProject();
  const name = (document.getElementById("gsNewName")?.value || "").trim();
  const colsStr = (document.getElementById("gsNewCols")?.value || "").trim();
  if (!proj || !name) return;
  const cols = colsStr ? colsStr.split(/[,，、]/).map(x => x.trim()).filter(Boolean) : ["項目", "內容", "備註"];
  if (!cols.length) cols.push("項目", "內容");
  if (!proj.escSheets) proj.escSheets = [];
  proj.escSheets.push({ id: "gs_" + Date.now(), name, note: "", cols, rows: [cols.map(() => ""), cols.map(() => "")] });
  activeGenericSheetIdx = proj.escSheets.length - 1;
  saveProjects();
  closeModal("projModal");
  renderPlanView();
  showToast("已新增分頁「" + name + "」");
}

async function gsRenameSheet(sIdx) {
  const proj = getActiveProject();
  const sh = proj && proj.escSheets && proj.escSheets[sIdx];
  if (!sh) return;
  const next = await uiPrompt("修改分頁名稱：", sh.name);
  if (next === null || !next.trim()) return;
  sh.name = next.trim();
  saveProjects();
  renderPlanView();
  showToast("已將分頁改名為「" + sh.name + "」");
}
function gsMoveSheet(sIdx, delta) {
  const proj = getActiveProject();
  if (!proj || !proj.escSheets) return;
  const target = sIdx + delta;
  if (target < 0 || target >= proj.escSheets.length) return;
  const [moved] = proj.escSheets.splice(sIdx, 1);
  proj.escSheets.splice(target, 0, moved);
  activeGenericSheetIdx = target;
  saveProjects();
  renderPlanView();
}
async function gsDeleteSheet(sIdx) {
  const proj = getActiveProject();
  if (!proj || !proj.escSheets || !proj.escSheets[sIdx]) return;
  if (proj.escSheets.length <= 1) {
    showToast("至少需要保留 1 個工作表分頁（可直接改名或修改欄位）");
    return;
  }
  const sh = proj.escSheets[sIdx];
  if (!await uiConfirm("確定要刪除分頁「" + sh.name + "」（共 " + (sh.rows || []).length + " 列）嗎？\\n刪除後 5 秒內可點右下角「復原」。")) return;
  const snapshot = JSON.parse(JSON.stringify(sh));
  const prevIdx = sIdx;
  proj.escSheets.splice(sIdx, 1);
  activeGenericSheetIdx = Math.max(0, Math.min(activeGenericSheetIdx, proj.escSheets.length - 1));
  saveProjects();
  renderPlanView();
  showToast("已刪除分頁「" + snapshot.name + "」", () => {
    proj.escSheets.splice(prevIdx, 0, snapshot);
    activeGenericSheetIdx = prevIdx;
    saveProjects();
    renderPlanView();
  });
}
async function gsEditNote(sIdx) {
  const proj = getActiveProject();
  const sh = proj && proj.escSheets && proj.escSheets[sIdx];
  if (!sh) return;
  const next = await uiPrompt("編輯此分頁上方的提示說明條（留空即隱藏）：", sh.note || "");
  if (next === null) return;
  sh.note = next.trim();
  saveProjects();
  renderPlanView();
  showToast(sh.note ? "已更新分頁說明條" : "已移除分頁說明條");
}
async function gsColAdd(sIdx) {
  const proj = getActiveProject();
  const sh = proj && proj.escSheets && proj.escSheets[sIdx];
  if (!sh) return;
  const name = await uiPrompt("輸入新欄位名稱（例如：提示等級、地點、完成）：");
  if (name === null || !name.trim()) return;
  sh.cols.push(name.trim());
  (sh.rows || []).forEach(r => r.push(""));
  saveProjects();
  renderPlanView();
  showToast("已新增欄位「" + name.trim() + "」");
}
async function gsColRename(sIdx, cIdx) {
  const proj = getActiveProject();
  const sh = proj && proj.escSheets && proj.escSheets[sIdx];
  if (!sh || cIdx < 0 || cIdx >= sh.cols.length) return;
  const next = await uiPrompt("修改欄位名稱：", sh.cols[cIdx]);
  if (next === null || !next.trim()) return;
  sh.cols[cIdx] = next.trim();
  saveProjects();
  renderPlanView();
  showToast("已將欄位改名為「" + next.trim() + "」");
}
async function gsColDel(sIdx, cIdx) {
  const proj = getActiveProject();
  const sh = proj && proj.escSheets && proj.escSheets[sIdx];
  if (!sh || sh.cols.length <= 1) {
    showToast("至少需要保留 1 個欄位");
    return;
  }
  const colName = sh.cols[cIdx];
  if (!await uiConfirm("確定要刪除欄位「" + colName + "」嗎？（5 秒內可復原）")) return;
  const oldCol = sh.cols[cIdx];
  const oldVals = (sh.rows || []).map(r => r[cIdx]);
  sh.cols.splice(cIdx, 1);
  (sh.rows || []).forEach(r => r.splice(cIdx, 1));
  saveProjects();
  renderPlanView();
  showToast("已刪除欄位「" + oldCol + "」", () => {
    sh.cols.splice(cIdx, 0, oldCol);
    (sh.rows || []).forEach((r, ri) => r.splice(cIdx, 0, oldVals[ri] || ""));
    saveProjects();
    renderPlanView();
  });
}
function copyGenericSheetTSV() {
  const proj = getActiveProject();
  const sh = proj.escSheets && proj.escSheets[activeGenericSheetIdx];
  if (!sh) return;
  const clean = quoteExcelTsvCell;
  const lines = [sh.cols.map(clean).join("\t")];
  (sh.rows || []).forEach(r => lines.push(sh.cols.map((_, ci) => clean(r[ci] || "")).join("\t")));
  copyText(lines.join("\n"));
  showToast("已複製「" + sh.name + "」分頁（可直接 Cmd+V 貼回 Google 試算表／Excel）");
}

function openArchiveCurrentEscapeModal() {
  const proj = getActiveProject();
  if (!proj) return;
  const yrMatch = String(proj.eventDate || proj.archiveDate || proj.name || "").match(/(20\d{2})/);
  const yr = yrMatch ? yrMatch[1] : String(new Date().getFullYear());
  const defaultTitle = proj.name && !proj.name.includes(yr) ? `${yr} ${proj.name}` : (proj.name || `${yr} 密室逃脫`);
  const body = document.getElementById("detailModalBody");
  if (!body) return;
  body.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;">
      <h2 style="margin:0;font-size:18px;">封存至歷屆檔案庫</h2>
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')" style="padding:4px 10px;">✕</button>
    </div>
    <p style="font-size:13px;color:var(--muted);margin:0 0 12px;line-height:1.55;">
      將目前「<strong>${esc(proj.name || "密室逃脫")}</strong>」完整快照存進「歷屆檔案庫」，方便未來查閱與交接。
    </p>
    <div style="display:grid;grid-template-columns:1fr 110px;gap:10px;margin-bottom:10px;">
      <div class="form-field"><label>封存檔案名稱</label><input id="arcEscName" type="text" value="${esc(defaultTitle)}" /></div>
      <div class="form-field"><label>年份</label><input id="arcEscYear" type="text" value="${esc(yr)}" /></div>
    </div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px;">
      <div class="form-field"><label>場地</label><input id="arcEscVenue" type="text" value="${esc(proj.venue || "教會教室")}" /></div>
      <div class="form-field"><label>原檔來源連結（選填）</label><input id="arcEscDriveUrl" type="url" value="${esc(proj.driveUrl || "")}" placeholder="https://docs.google.com/..." /></div>
    </div>
    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="confirmArchiveCurrentEscape()">確認封存</button>
    </div>
  `;
  openModal("detailModal");
}
function confirmArchiveCurrentEscape() {
  const proj = getActiveProject();
  if (!proj) return;
  const name = (document.getElementById("arcEscName")?.value || "").trim() || proj.name || "密室逃脫";
  const yr = (document.getElementById("arcEscYear")?.value || "").trim() || String(new Date().getFullYear());
  const venue = (document.getElementById("arcEscVenue")?.value || "").trim() || proj.venue || "教會教室";
  const driveUrl = (document.getElementById("arcEscDriveUrl")?.value || "").trim() || proj.driveUrl || "";
  const items = [];
  if (Array.isArray(proj.escSheets) && proj.escSheets.length) {
    proj.escSheets.forEach((sh, idx) => {
      const cols = Array.isArray(sh.cols) ? sh.cols : [];
      const rows = Array.isArray(sh.rows) ? sh.rows : [];
      const previewLines = rows.slice(0, 12).map(r =>
        cols.length
          ? cols.map((c, ci) => r[ci] ? `${c}：${r[ci]}` : "").filter(Boolean).join("｜")
          : (Array.isArray(r) ? r.filter(Boolean).join("｜") : String(r || ""))
      ).filter(Boolean);
      items.push({
        uid: `arc_esc_${Date.now()}_${idx}`,
        spot: String(idx + 1),
        themeTitle: sh.name || `分頁 ${idx + 1}`,
        sourceName: sh.name || `分頁 ${idx + 1}`,
        mode: "密室分頁",
        briefRule: previewLines.slice(0, 3).join("\n"),
        steps: previewLines.join("\n"),
        props: "",
        notes: `原始工作表共 ${rows.length} 列`,
        water: false
      });
    });
  }
  const snapshot = {
    id: "proj_arc_custom_" + Date.now(),
    eventType: "escape",
    name,
    archiveDate: `${yr}-01-01`,
    eventDate: proj.eventDate || yr,
    theme: proj.theme || name,
    eventTag: yr,
    venue,
    sourceFile: "密室逃脫工作區封存",
    driveUrl,
    isCustomArchive: true,
    items
  };
  const list = loadCustomArchives();
  list.unshift(snapshot);
  saveCustomArchives(list);
  closeModal("detailModal");
  showToast(`已將「${name}」封存至歷屆檔案庫（共 ${items.length} 筆）`);
}
function renderGenericEscapeSheetsView(proj) {
  const sheets = proj.escSheets || [];
  if (activeGenericSheetIdx >= sheets.length) activeGenericSheetIdx = 0;
  const sh = sheets[activeGenericSheetIdx] || { name: "工作表", cols: ["欄位1"], rows: [] };
  document.body.classList.add("wide-sheet");

  document.getElementById("planContainer").innerHTML = `
    <div class="proj-bar">
      <div class="proj-row" style="justify-content:space-between;flex-wrap:wrap;gap:8px;">
        <div class="out-slot-tabs" role="tablist" aria-label="密室逃脫固定活動工作區">
          <button type="button" role="tab" aria-selected="true" class="out-slot-btn active">密室逃脫</button>
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <button type="button" class="reset-btn arc-write-only" style="background:var(--primary);color:#fff;border-color:var(--primary);" onclick="openArchiveCurrentEscapeModal()">封存至歷屆檔案庫</button>
          <button type="button" class="reset-btn" onclick="exportEscapeMultiSheetExcel()">匯出完整 Excel 總檔</button>
          <button type="button" class="reset-btn" onclick="copyGenericSheetTSV()">複製目前分頁給 Excel</button>
          <div class="tb-more-wrap">
            <button type="button" class="reset-btn" onclick="toggleToolbarMoreMenu(event)">更多工具 ▾</button>
            <div class="tb-more-menu" role="menu">
              <div class="tb-more-group">現場執行與經費</div>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openEscapeOpsModal();"><span>5分鐘場復＋三段提示卡</span><small>場控工具</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openBudgetModal();"><span>預算與墊款報帳</span><small>教會財務</small></button>
              ${proj.driveUrl ? `<div class="tb-more-div"></div><a class="tb-more-item" style="text-decoration:none;color:inherit;" href="${esc(safeHref(proj.driveUrl))}" target="_blank" rel="noopener noreferrer" onclick="closeToolbarMoreMenu();"><span>開啟原檔來源</span><small>雲端 ↗</small></a>` : ""}
            </div>
          </div>
        </div>
      </div>
      <div class="proj-fields-grid">
        <div class="pf-item" style="grid-column:span 2;"><label>當屆活動名稱</label><input type="text" value="${esc(proj.name || "")}" placeholder="例：2026 密室逃脫（古堡之謎）" oninput="updateProjTitle(this.value)" /></div>
        <div class="pf-item"><label>活動日期</label><input type="date" value="${esc(proj.archiveDate || "")}" onchange="updateProjArchiveDate(this.value)" /></div>
        <div class="pf-item"><label>密室總召／負責人</label><input type="text" value="${esc(proj.lead || "")}" placeholder="輸入本屆負責人姓名..." oninput="updateProjField('lead',this.value)" /></div>
        <div class="pf-item"><label>副召／場佈道具窗口</label><input type="text" value="${esc(proj.coLead || "")}" placeholder="輸入窗口姓名..." oninput="updateProjField('coLead',this.value)" /></div>
      </div>
    </div>

    <div class="wb-tabs">
      ${sheets.map((s, idx) => `<button type="button" class="wb-tab ${idx === activeGenericSheetIdx ? "active" : ""}" onclick="switchGenericSheet(${idx})">${idx + 1}. ${esc(s.name)}</button>`).join("")}
      <button type="button" class="wb-tab" style="background:#FFF8EB;color:var(--warn-fg);border-color:var(--warn-border);" onclick="openGsAddSheetModal()">＋ 新增分頁（積木）</button>
    </div>
    <div class="wb-body">
      <div class="wb-sub-title" style="margin-top:0;flex-wrap:wrap;gap:10px;">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <span style="white-space:nowrap;">工作表：<strong>${esc(sh.name)}</strong>（共 ${(sh.rows || []).length} 列 × ${sh.cols.length} 欄）</span>
          <div style="display:inline-flex;align-items:center;gap:5px;flex-wrap:wrap;">
            <button type="button" class="reset-btn" style="font-size:11.5px;padding:4px 9px;white-space:nowrap;display:inline-flex;align-items:center;gap:4px;" onclick="gsRenameSheet(${activeGenericSheetIdx})" title="重新命名此分頁">✎ 改名</button>
            <button type="button" class="reset-btn" style="font-size:11.5px;padding:4px 8px;white-space:nowrap;" onclick="gsMoveSheet(${activeGenericSheetIdx},-1)" ${activeGenericSheetIdx <= 0 ? "disabled" : ""} title="分頁往左移">←</button>
            <button type="button" class="reset-btn" style="font-size:11.5px;padding:4px 8px;white-space:nowrap;" onclick="gsMoveSheet(${activeGenericSheetIdx},1)" ${activeGenericSheetIdx >= sheets.length - 1 ? "disabled" : ""} title="分頁往右移">→</button>
            <button type="button" class="reset-btn" style="font-size:11.5px;padding:4px 9px;white-space:nowrap;display:inline-flex;align-items:center;gap:4px;color:var(--danger-fg);border-color:#FECACA;background:#FEF2F2;" onclick="gsDeleteSheet(${activeGenericSheetIdx})" title="刪除此分頁（支援5秒復原）">🗑️ 刪分頁</button>
          </div>
        </div>
        <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;">
          <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:5px 10px;font-size:12px;white-space:nowrap;" onclick="gsEditNote(${activeGenericSheetIdx})">📌 ${sh.note ? "編修說明條" : "＋ 說明條"}</button>
          <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:5px 10px;font-size:12px;white-space:nowrap;" onclick="gsColAdd(${activeGenericSheetIdx})">＋ 新增一欄</button>
          <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:5px 10px;font-size:12px;white-space:nowrap;" onclick="openConfirmEscapeToMaster('generic',${activeGenericSheetIdx})">⬆️ 收入密室母庫</button>
          <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:5px 11px;font-size:12px;white-space:nowrap;" onclick="gsRowAdd(${activeGenericSheetIdx})">＋ 新增一列</button>
        </div>
      </div>
      ${sh.note ? `<div style="margin:0 0 10px;padding:9px 13px;background:var(--info-bg);border:1px solid #C7D2FE;border-left:4px solid #4F46E5;border-radius:10px;font-size:12.5px;color:#312E81;display:flex;align-items:flex-start;justify-content:space-between;gap:10px;line-height:1.55;"><span>${esc(sh.note)}</span><button type="button" class="reset-btn" style="flex-shrink:0;font-size:11px;padding:2px 8px;background:var(--card);" onclick="gsEditNote(${activeGenericSheetIdx})">編輯</button></div>` : ""}
      <div style="display:flex;align-items:center;gap:8px;margin:0 0 8px;flex-wrap:wrap;">
        <input type="text" class="sheet-search" style="max-width:300px;flex:1 1 200px;" value="${esc(gsFilterQuery)}" placeholder="篩選本表關鍵字（道具、負責人、內容…）" oninput="onGsFilterInput(this.value)" />
        <span id="gsFilterStat" style="font-size:12px;color:var(--muted);font-weight:600;">共 ${(sh.rows || []).length} 列</span>
        ${gsFilterQuery ? `<button type="button" class="reset-btn" style="font-size:11.5px;padding:3px 9px;" onclick="gsFilterQuery='';renderPlanView();">清除篩選</button>` : ""}
      </div>
      <div class="sheet-wrap" style="max-height:70vh;">
        <table class="excel-tbl">
          <thead>
            <tr>
              <th class="sticky-c0" style="width:42px;text-align:center;">刪</th>
              ${sh.cols.map((c, ci) => `<th class="${ci === 0 ? "sticky-c1" : ""}" style="min-width:${ci === 0 ? 110 : 170}px;">
                <div style="display:flex;align-items:center;justify-content:space-between;gap:6px;">
                  <span style="cursor:pointer;flex:1;line-height:1.35;" onclick="gsColRename(${activeGenericSheetIdx},${ci})" title="點擊重新命名此欄">${esc(c)} <span style="opacity:.55;font-size:10px;font-weight:400;">✎</span></span>
                  ${sh.cols.length > 1 ? `<button type="button" onclick="event.stopPropagation();gsColDel(${activeGenericSheetIdx},${ci})" title="刪除此欄" style="background:rgba(255,255,255,.16);color:#fff;border:none;border-radius:4px;width:18px;height:18px;line-height:16px;font-size:11px;cursor:pointer;flex-shrink:0;padding:0;">×</button>` : ""}
                </div>
              </th>`).join("")}
            </tr>
          </thead>
          <tbody id="gsSheetTbody">
            ${(sh.rows || []).length ? sh.rows.map((r, rIdx) => `
              <tr data-gs-row="${rIdx}" data-gs-search="${esc((r || []).join(' ').toLowerCase())}" style="${gsFilterQuery.trim() && !(r || []).join(' ').toLowerCase().includes(gsFilterQuery.trim().toLowerCase()) ? 'display:none;' : ''}">
                <td class="sticky-c0" style="text-align:center;"><button type="button" class="row-op-btn del" onclick="gsRowDel(${activeGenericSheetIdx},${rIdx})">✕</button></td>
                ${sh.cols.map((_, cIdx) => {
                  const v = r[cIdx] || "";
                  const isLong = v.length > 26 || v.includes("\n");
                  const isUrl = /^https?:\/\//.test(v.trim());
                  if (isUrl) {
                    return `<td class="${cIdx === 0 ? "sticky-c1" : ""}"><div style="display:flex;align-items:center;gap:4px;padding:3px 6px;"><a href="${esc(safeHref(v.trim()))}" target="_blank" rel="noopener noreferrer" class="reset-btn" style="text-decoration:none;color:var(--primary);white-space:nowrap;padding:3px 7px;">🔗 開啟</a><input class="cell-inp" value="${esc(v)}" oninput="gsCellSet(${activeGenericSheetIdx},${rIdx},${cIdx},this.value)" /></div></td>`;
                  }
                  return `<td class="${cIdx === 0 ? "sticky-c1" : ""}">${isLong
                    ? `<textarea class="cell-ta" style="min-height:${Math.min(180, Math.max(54, Math.ceil(v.length / 24) * 20))}px;" oninput="gsCellSet(${activeGenericSheetIdx},${rIdx},${cIdx},this.value)">${esc(v)}</textarea>`
                    : `<input class="cell-inp" value="${esc(v)}" oninput="gsCellSet(${activeGenericSheetIdx},${rIdx},${cIdx},this.value)" />`
                  }</td>`;
                }).join("")}
              </tr>
            `).join("") : `<tr><td colspan="${sh.cols.length + 1}" style="padding:20px;text-align:center;color:var(--muted);">目前沒有資料列，點右上角「＋ 新增一列」開始填寫。</td></tr>`}
          </tbody>
        </table>
      </div>
      ${buildHubAttachmentStripHtml('escape_sheet', String(activeGenericSheetIdx), '本分頁附圖（機關／場佈／密碼參考圖）')}
    </div>
  `;
}

function renderNativeEscapeView(proj) {
  if (Array.isArray(proj.escSheets)) { renderGenericEscapeSheetsView(proj); return; }
  const w = ensureEscWb(proj);
  document.body.classList.add("wide-sheet");
  const tabs = [
    { k: "clues",    label: "1. 線索步驟邏輯" },
    { k: "profile",  label: "2. 宅宅檔案＆正確答案" },
    { k: "props",    label: "3. 道具、場佈清單" },
    { k: "schedule", label: "4. 密室逃脫班表" },
    { k: "praise",   label: "5. 誇誇群" },
    { k: "cards",    label: "6. 打卡牌內容" }
  ];

  let bodyHtml = "";
  if (activeEscapeTab === "clues") {
    bodyHtml = `
      <div class="wb-sub-title" style="margin-top:0;">
        <span>線索步驟邏輯（原表欄位：負責人 → 線索 → 步驟一～八 → 信上線索）</span>
        <button class="btn btn-primary" style="flex:0 0 auto;padding:5px 11px;font-size:12px;" onclick="escRowAdd('clues',{owner:'',clue:'',s1:'',s2:'',s3:'',s4:'',s5:'',s6:'',s7:'',s8:'',letterClue:'',note:''})">＋ 新增線索列</button>
      </div>
      <div class="sheet-wrap" style="max-height:70vh;">
        <table class="excel-tbl">
          <thead><tr>
            <th class="sticky-c0" style="width:42px;">刪</th>
            <th class="sticky-c1" style="min-width:84px;">負責人</th>
            <th style="min-width:140px;">線索</th>
            <th style="min-width:190px;">步驟一</th>
            <th style="min-width:190px;">步驟二</th>
            <th style="min-width:190px;">步驟三</th>
            <th style="min-width:190px;">步驟四</th>
            <th style="min-width:190px;">步驟五</th>
            <th style="min-width:190px;">步驟六</th>
            <th style="min-width:180px;">步驟七</th>
            <th style="min-width:180px;">步驟八</th>
            <th style="min-width:150px;">信上線索</th>
            <th style="min-width:150px;">備註</th>
          </tr></thead>
          <tbody>
            ${(w.clues||[]).map(r => `<tr>
              <td class="sticky-c0" style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('clues','${escJs(r.id)}')">✕</button></td>
              <td class="sticky-c1"><input class="cell-inp" value="${esc(r.owner)}" oninput="escRowSet('clues','${escJs(r.id)}','owner',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.clue)}" oninput="escRowSet('clues','${escJs(r.id)}','clue',this.value)" /></td>
              ${["s1","s2","s3","s4","s5","s6","s7","s8","letterClue","note"].map(k => `<td><textarea class="cell-ta" oninput="escRowSet('clues','${escJs(r.id)}','${k}',this.value)">${esc(r[k]||"")}</textarea></td>`).join("")}
            </tr>`).join("")}
          </tbody>
        </table>
      </div>`;
  } else if (activeEscapeTab === "profile") {
    bodyHtml = `
      <div class="wb-sub-title" style="margin-top:0;">
        <span>主角檔案（故事基本設定）</span>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:4px 10px;font-size:12px;" onclick="escRowAdd('profile',{k:'',v:''})">＋ 新增欄位</button>
      </div>
      <div class="sheet-wrap" style="max-height:none;max-width:640px;">
        <table class="excel-tbl">
          <thead><tr><th style="width:42px;">刪</th><th style="width:180px;">項目</th><th>內容</th></tr></thead>
          <tbody>
            ${(w.profile||[]).map(r => `<tr>
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('profile','${escJs(r.id)}')">✕</button></td>
              <td><input class="cell-inp" value="${esc(r.k)}" oninput="escRowSet('profile','${escJs(r.id)}','k',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.v)}" oninput="escRowSet('profile','${escJs(r.id)}','v',this.value)" /></td>
            </tr>`).join("")}
          </tbody>
        </table>
      </div>
      <div class="wb-sub-title" style="margin-top:18px;">
        <span>🔑 正確答案</span>
        <button class="btn btn-primary" style="flex:0 0 auto;padding:5px 11px;font-size:12px;" onclick="escRowAdd('answers',{q:'',a:'',n1:'',n2:''})">＋ 新增答案列</button>
      </div>
      <div class="sheet-wrap" style="max-height:none;max-width:860px;">
        <table class="excel-tbl">
          <thead><tr><th style="width:42px;">刪</th><th style="min-width:180px;">線索題目</th><th style="min-width:180px;">正確答案</th><th style="min-width:140px;">容錯／備註1</th><th style="min-width:140px;">備註2</th></tr></thead>
          <tbody>
            ${(w.answers||[]).map(r => `<tr>
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('answers','${escJs(r.id)}')">✕</button></td>
              <td><input class="cell-inp" value="${esc(r.q)}" oninput="escRowSet('answers','${escJs(r.id)}','q',this.value)" /></td>
              <td><input class="cell-inp" style="font-weight:700;color:var(--primary);" value="${esc(r.a)}" oninput="escRowSet('answers','${escJs(r.id)}','a',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.n1)}" oninput="escRowSet('answers','${escJs(r.id)}','n1',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.n2)}" oninput="escRowSet('answers','${escJs(r.id)}','n2',this.value)" /></td>
            </tr>`).join("")}
          </tbody>
        </table>
      </div>`;
  } else if (activeEscapeTab === "props") {
    bodyHtml = `
      <div class="wb-sub-title" style="margin-top:0;">
        <span>場佈負責人：<input class="doc-inline-inp" style="width:140px;min-width:100px;display:inline-block;" value="${esc(w.decorLead)}" oninput="escSetField('decorLead',this.value)" /></span>
        <button class="btn btn-primary" style="flex:0 0 auto;padding:5px 11px;font-size:12px;" onclick="escRowAdd('propsList',{owner:'',clue:'',role:'',s1:'',s2:'',s3:'',s4:'',s5:'',s6:'',total:''})">＋ 新增道具列</button>
      </div>
      <div class="sheet-wrap" style="max-height:55vh;">
        <table class="excel-tbl">
          <thead><tr>
            <th class="sticky-c0" style="width:42px;">刪</th>
            <th class="sticky-c1" style="min-width:130px;">負責人</th>
            <th style="min-width:140px;">線索</th>
            <th style="min-width:95px;">角色職責</th>
            <th style="min-width:145px;">步驟一</th>
            <th style="min-width:145px;">步驟二</th>
            <th style="min-width:145px;">步驟三</th>
            <th style="min-width:145px;">步驟四</th>
            <th style="min-width:145px;">步驟五</th>
            <th style="min-width:120px;">步驟六</th>
            <th style="min-width:250px;">總清單</th>
          </tr></thead>
          <tbody>
            ${(w.propsList||[]).map(r => `<tr>
              <td class="sticky-c0" style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('propsList','${escJs(r.id)}')">✕</button></td>
              <td class="sticky-c1"><input class="cell-inp" value="${esc(r.owner)}" oninput="escRowSet('propsList','${escJs(r.id)}','owner',this.value)" /></td>
              ${["clue","role","s1","s2","s3","s4","s5","s6","total"].map(k => `<td><textarea class="cell-ta" oninput="escRowSet('propsList','${escJs(r.id)}','${k}',this.value)">${esc(r[k]||"")}</textarea></td>`).join("")}
            </tr>`).join("")}
          </tbody>
        </table>
      </div>
      <div class="wb-sub-title" style="margin-top:16px;">
        <span>場佈額外所需布置物品</span>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:4px 10px;font-size:12px;" onclick="escRowAdd('borrowItems',{item:'',claim:''})">＋ 新增需借物品</button>
      </div>
      <div class="pf-item" style="margin-bottom:10px;">
        <label>教會有的道具</label>
        <textarea class="doc-act-body" style="min-height:46px;" oninput="escSetField('churchProps',this.value)">${esc(w.churchProps)}</textarea>
      </div>
      <div class="sheet-wrap" style="max-height:none;">
        <table class="excel-tbl">
          <thead><tr><th style="width:42px;">刪</th><th style="min-width:200px;">需要借的</th><th style="min-width:280px;">認領人*數量</th></tr></thead>
          <tbody>
            ${(w.borrowItems||[]).map(r => `<tr>
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('borrowItems','${escJs(r.id)}')">✕</button></td>
              <td><input class="cell-inp" value="${esc(r.item)}" oninput="escRowSet('borrowItems','${escJs(r.id)}','item',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.claim)}" oninput="escRowSet('borrowItems','${escJs(r.id)}','claim',this.value)" /></td>
            </tr>`).join("")}
          </tbody>
        </table>
      </div>
      <div class="pf-item" style="margin-top:10px;">
        <label>劇情所需物品</label>
        <input class="doc-inline-inp" value="${esc(w.storyProps)}" oninput="escSetField('storyProps',this.value)" />
      </div>`;
  } else if (activeEscapeTab === "schedule") {
    const renderDayTbl = (arrKey, labelKey, labelVal, rows) => `
      <div class="wb-sub-title">
        <span><input class="doc-inline-inp" style="width:170px;min-width:120px;font-weight:800;" value="${esc(labelVal)}" oninput="escSetField('${labelKey}',this.value)" /></span>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:4px 10px;font-size:12px;" onclick="escRowAdd('${arrKey}',{no:String((ensureEscWb(getActiveProject()).${arrKey}||[]).length+1),time:'',hostA:'',hostB:'',npc:'',ctrl:'',pax:'',note:''})">＋ 新增場次</button>
      </div>
      <div class="sheet-wrap" style="max-height:48vh;">
        <table class="excel-tbl">
          <thead><tr>
            <th style="width:40px;">刪</th><th style="width:54px;">場次</th><th style="min-width:115px;">時段</th>
            <th style="min-width:125px;">場外招待（教會）</th><th style="min-width:140px;">場外招待（上海）/接電話</th>
            <th style="min-width:85px;">宅男</th><th style="min-width:85px;">場控</th><th style="width:68px;">人數</th><th style="min-width:160px;">備註</th>
          </tr></thead>
          <tbody>
            ${(rows||[]).map(r => `<tr>
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('${arrKey}','${escJs(r.id)}')">✕</button></td>
              ${["no","time","hostA","hostB","npc","ctrl","pax","note"].map(k => `<td><input class="cell-inp" value="${esc(r[k]||"")}" oninput="escRowSet('${arrKey}','${escJs(r.id)}','${k}',this.value)" /></td>`).join("")}
            </tr>`).join("")}
          </tbody>
        </table>
      </div>`;
    bodyHtml = `
      <div class="pf-item" style="margin-bottom:8px;">
        <label>班表總覽說明</label>
        <input class="doc-inline-inp" value="${esc(w.scheduleTitle)}" oninput="escSetField('scheduleTitle',this.value)" />
      </div>
      ${renderDayTbl("day1Rows", "day1Label", w.day1Label, w.day1Rows)}
      <div style="font-size:12px;color:var(--muted);margin:6px 0 14px;">備註：${esc(w.day1Note || "—")}</div>
      ${renderDayTbl("day2Rows", "day2Label", w.day2Label, w.day2Rows)}`;
  } else if (activeEscapeTab === "praise") {
    bodyHtml = `
      <div class="wb-sub-title" style="margin-top:0;">
        <span>誇誇群（開場白・離場・讚美）</span>
        <button class="btn btn-primary" style="flex:0 0 auto;padding:5px 11px;font-size:12px;" onclick="escRowAdd('praise',{type:'讚美',male:'',female:''})">＋ 新增台詞列</button>
      </div>
      <div class="sheet-wrap" style="max-height:68vh;">
        <table class="excel-tbl">
          <thead><tr><th style="width:42px;">刪</th><th style="width:92px;">類型</th><th style="min-width:300px;">男</th><th style="min-width:300px;">女</th></tr></thead>
          <tbody>
            ${(w.praise||[]).map(r => `<tr>
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('praise','${escJs(r.id)}')">✕</button></td>
              <td><select class="cell-sel" onchange="escRowSet('praise','${escJs(r.id)}','type',this.value)">${["開場白","離場","讚美"].map(o => `<option ${r.type===o?"selected":""}>${o}</option>`).join("")}</select></td>
              <td><textarea class="cell-ta" oninput="escRowSet('praise','${escJs(r.id)}','male',this.value)">${esc(r.male||"")}</textarea></td>
              <td><textarea class="cell-ta" oninput="escRowSet('praise','${escJs(r.id)}','female',this.value)">${esc(r.female||"")}</textarea></td>
            </tr>`).join("")}
          </tbody>
        </table>
      </div>`;
  } else if (activeEscapeTab === "cards") {
    bodyHtml = `
      <div class="wb-sub-title" style="margin-top:0;">
        <span>打卡牌內容（成功／失敗）</span>
        <button class="btn btn-primary" style="flex:0 0 auto;padding:5px 11px;font-size:12px;" onclick="escRowAdd('photoCards',{win:'',lose:''})">＋ 新增打卡牌</button>
      </div>
      <div class="sheet-wrap" style="max-height:68vh;max-width:760px;">
        <table class="excel-tbl">
          <thead><tr><th style="width:42px;">刪</th><th style="min-width:260px;">成功</th><th style="min-width:260px;">失敗</th></tr></thead>
          <tbody>
            ${(w.photoCards||[]).map(r => `<tr>
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('photoCards','${escJs(r.id)}')">✕</button></td>
              <td><input class="cell-inp" value="${esc(r.win||"")}" oninput="escRowSet('photoCards','${escJs(r.id)}','win',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.lose||"")}" oninput="escRowSet('photoCards','${escJs(r.id)}','lose',this.value)" /></td>
            </tr>`).join("")}
          </tbody>
        </table>
      </div>`;
  }

  document.getElementById("planContainer").innerHTML = `
    <div class="proj-bar">
      <div class="proj-row" style="justify-content:space-between;flex-wrap:wrap;gap:8px;">
        <div class="out-slot-tabs" role="tablist" aria-label="密室逃脫固定活動工作區">
          <button type="button" role="tab" aria-selected="true" class="out-slot-btn active">密室逃脫</button>
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <button type="button" class="reset-btn arc-write-only" style="background:var(--primary);color:#fff;border-color:var(--primary);" onclick="openArchiveCurrentEscapeModal()">封存至歷屆檔案庫</button>
          <button type="button" class="reset-btn" onclick="exportEscapeMultiSheetExcel()">匯出完整 Excel 總檔</button>
          <button type="button" class="reset-btn" onclick="copyEscapeTabTSV()">複製目前分頁給 Excel</button>
          <div class="tb-more-wrap">
            <button type="button" class="reset-btn" onclick="toggleToolbarMoreMenu(event)">更多工具 ▾</button>
            <div class="tb-more-menu" role="menu">
              <div class="tb-more-group">母庫與場控工具</div>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openConfirmEscapeToMaster('native2019',activeEscapeTab);"><span>目前分頁收入密室母庫</span><small>收錄</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openEscapeOpsModal();"><span>5分鐘場復＋三段提示卡</span><small>場控工具</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openBudgetModal();"><span>預算與墊款報帳</span><small>教會財務</small></button>
              ${w.driveUrl ? `<div class="tb-more-div"></div><a class="tb-more-item" style="text-decoration:none;color:inherit;" href="${esc(safeHref(w.driveUrl))}" target="_blank" rel="noopener noreferrer" onclick="closeToolbarMoreMenu();"><span>開啟原檔來源</span><small>雲端 ↗</small></a>` : ""}
            </div>
          </div>
        </div>
      </div>
      <div class="proj-fields-grid">
        <div class="pf-item" style="grid-column:span 2;"><label>當屆活動名稱</label><input type="text" value="${esc(proj.name || "")}" placeholder="例：2019 密室逃脫（愛情鐘點戰）" oninput="updateProjTitle(this.value)" /></div>
        <div class="pf-item"><label>活動日期</label><input type="date" value="${esc(proj.archiveDate || "")}" onchange="updateProjArchiveDate(this.value)" /></div>
        <div class="pf-item"><label>密室總召／負責人</label><input type="text" value="${esc(proj.lead || "")}" placeholder="輸入本屆負責人姓名..." oninput="updateProjField('lead',this.value)" /></div>
        <div class="pf-item"><label>副召／場佈道具窗口</label><input type="text" value="${esc(proj.coLead || "")}" placeholder="輸入窗口姓名..." oninput="updateProjField('coLead',this.value)" /></div>
      </div>
    </div>

    <div class="wb-tabs">
      ${tabs.map(t => `<button class="wb-tab ${activeEscapeTab === t.k ? "active" : ""}" onclick="switchEscapeTab('${t.k}')">${t.label}</button>`).join("")}
    </div>
    <div class="wb-body">${bodyHtml}${buildHubAttachmentStripHtml('escape_wb', 'wb', '本屆密室逃脫附圖（機關／場佈／線索參考圖）')}</div>
  `;
}

let planOwnerFilter = ""; // "" | "__unassigned__" | ownerName

function parsePropsList(raw) {
  return String(raw || "")
    .split(/[、,，+＋\/\n;；]+/)
    .map(s => s.replace(/[（(][^）)]*[）)]/g, "").replace(/[xX×\*]\s*\d+.*$/, "").trim())
    .filter(s => s && s !== "無" && s !== "無需道具" && s !== "-");
}

function matchPropInVault(propName) {
  const q = String(propName || "").trim().toLowerCase();
  if (!q || typeof propVault === "undefined" || !propVault.length) return null;
  return propVault.find(v => {
    const vn = String(v.name || "").trim().toLowerCase();
    return vn && (vn === q || vn.includes(q) || q.includes(vn));
  }) || null;
}

function setPlanOwnerFilter(owner) {
  planOwnerFilter = (planOwnerFilter === owner) ? "" : owner;
  renderPlanView();
}

function buildOwnerProgressHtml(items) {
  const stats = new Map();
  let unassignedTotal = 0, unassignedApproved = 0;
  items.forEach(x => {
    const o = String(x.ideator || "").trim();
    const ok = isItemApproved(x);
    if (!o) {
      unassignedTotal++;
      if (ok) unassignedApproved++;
    } else {
      if (!stats.has(o)) stats.set(o, { total: 0, approved: 0 });
      const st = stats.get(o);
      st.total++;
      if (ok) st.approved++;
    }
  });
  // Calculate host gap across approved items
  const approved = items.filter(isItemApproved);
  let reqHosts = 0, filledHosts = 0;
  approved.forEach(x => {
    const need = parseInt(x.hostCount || x.hosts, 10) || 2;
    const got = [x.host, x.host2 || x.cohost, x.host3].filter(v => String(v || "").trim()).length;
    reqHosts += need;
    filledHosts += Math.min(need, got);
  });
  const gap = Math.max(0, reqHosts - filledHosts);

  const ownerChips = Array.from(stats.entries()).map(([name, st]) => `
    <button type="button" class="owner-chip ${planOwnerFilter === name ? "active" : ""}" onclick="setPlanOwnerFilter('${escJs(name)}')">
      <span>${esc(name)}</span>
      <span class="oc-stat">${st.approved}/${st.total}通過</span>
    </button>
  `).join("");

  return `
    <div class="owner-progress-bar">
      <button type="button" class="owner-chip ${!planOwnerFilter ? "active" : ""}" onclick="planOwnerFilter='';renderPlanView();">
        <span>全部同工</span><span class="oc-stat">${items.length}</span>
      </button>
      ${ownerChips}
      ${unassignedTotal ? `
        <button type="button" class="owner-chip ${planOwnerFilter === "__unassigned__" ? "active" : ""}" onclick="setPlanOwnerFilter('__unassigned__')">
          <span>未指派</span><span class="oc-stat">${unassignedTotal}</span>
        </button>
      ` : ""}
      <span class="host-gap-pill ${gap === 0 && reqHosts > 0 ? "ok" : ""}">
        ${reqHosts === 0 ? "尚無定案關卡" : (gap === 0 ? `✓ 定案關主已全數到位（${filledHosts}/${reqHosts}）` : `定案關主 ${filledHosts}/${reqHosts}（尚缺 ${gap} 位）`)}
      </span>
    </div>
  `;
}

function formatHostLineBrief(proj, x) {
  const hosts = [x.host, x.host2 || x.cohost, x.host3].filter(v => String(v || "").trim()).join("、") || "待分配";
  const lines = [
    `【${proj.name}｜關主現場資訊】`,
    `• 關卡：#${x.spot || "-"} ${x.themeTitle || "未命名關卡"}${x.hostTitle ? `（關主稱號：${x.hostTitle}）` : ""}`,
    `• 負責關主：${hosts}${x.ideator ? `（發想同工：${x.ideator}）` : ""}`,
    `• 場地位置：${x.parkZone || x.venue || proj.venue || "待定"}`,
    `• 賽制與時長：${x.mode || "單雙隊皆可"}｜約 ${x.duration || 5} 分鐘${x.water ? "｜💧會玩水" : ""}`,
    x.script ? `\n【開場／RPG 台詞】\n${x.script}` : "",
    `\n【玩法規則與步驟】\n${x.rules || x.summary || "（待補）"}`,
    x.scoring || x.format ? `\n【計分與過關條件】\n${x.scoring || x.format}` : "",
    `\n【所需道具】\n${x.props || "無"}`,
    x.notes && x.notes !== "無" ? `\n【⚠️ 避雷與安全提醒】\n${x.notes}` : ""
  ].filter(Boolean);
  return lines.join("\n");
}


function copyAllApprovedHostBriefs() {
  const proj = getActiveProject();
  const approved = (proj.items || []).filter(isItemApproved);
  if (!approved.length) { showToast("目前還沒有「✅ 審核通過」的關卡喔！"); return; }
  const text = approved.map(x => formatHostLineBrief(proj, x)).join("\n\n====================\n\n");
  copyText(text);
  showToast(`已一次複製全部 ${approved.length} 關定案關主文字`);
}

function openPropCompareModal() {
  const proj = getActiveProject();
  const items = proj.items || [];
  const inVaultMap = new Map();
  const needBuyMap = new Map();

  items.forEach(x => {
    const stName = `#${x.spot || "-"} ${x.themeTitle || "未命名"}`;
    parsePropsList(x.props).forEach(pn => {
      const m = matchPropInVault(pn);
      if (m) {
        const key = m.name;
        if (!inVaultMap.has(key)) inVaultMap.set(key, { vault: m, stations: [] });
        inVaultMap.get(key).stations.push(stName);
      } else {
        if (!needBuyMap.has(pn)) needBuyMap.set(pn, { name: pn, stations: [] });
        needBuyMap.get(pn).stations.push(stName);
      }
    });
  });

  const inArr = Array.from(inVaultMap.values());
  const buyArr = Array.from(needBuyMap.values());
  const vaultEmpty = typeof propVault === "undefined" || propVault.length === 0;

  window._lastPropBuyText = [
    `【${proj.name}｜道具比對＆採購外借清單】`,
    inArr.length ? `\n✅ 倉庫可直接領用（${inArr.length} 項）：\n` + inArr.map(r => `• ${r.vault.name}（位置：${r.vault.location || "未填"}｜存量：${r.vault.qty || "?"}）→ 使用關卡：${r.stations.join("、")}`).join("\n") : "",
    buyArr.length ? `\n🛒 待採購／跨組外借（${buyArr.length} 項）：\n` + buyArr.map(r => `• ${r.name} → 使用關卡：${r.stations.join("、")}`).join("\n") : "\n✓ 所有道具皆已在倉庫中！"
  ].filter(Boolean).join("\n");

  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <h2>🧰 道具倉庫比對 ＆ 採購外借清單</h2>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    ${vaultEmpty ? `
      <div style="padding:10px 12px;border-radius:10px;margin-bottom:12px;background:var(--info-bg);border:1px solid #BFDBFE;font-size:12.5px;color:var(--info-fg);display:flex;align-items:center;justify-content:space-between;gap:10px;">
        <span>目前「道具倉庫」尚未匯入常備道具，以下先幫你彙整本屆所有關卡的道具清單；未來匯入道具倉庫後就會自動亮綠燈比對！</span>
        <button type="button" class="btn btn-outline" style="flex:0 0 auto;white-space:nowrap;padding:5px 10px;font-size:12px;" onclick="closeModal('projModal');switchHub('props');">前往道具倉庫</button>
      </div>
    ` : ""}
    <div class="sec-title">✅ 倉庫可直接領用（${inArr.length} 項）</div>
    ${inArr.length ? `
      <table class="prop-cmp-table">
        <thead><tr><th>道具名稱</th><th>倉庫位置</th><th>現存數量</th><th>使用關卡</th></tr></thead>
        <tbody>
          ${inArr.map(r => `<tr><td><strong>${esc(r.vault.name)}</strong></td><td>${esc(r.vault.location || "未填")}</td><td>${esc(r.vault.qty || "-")}</td><td>${esc(r.stations.join("、"))}</td></tr>`).join("")}
        </tbody>
      </table>
    ` : `<div style="font-size:13px;color:var(--muted);padding:6px 0;">尚無比對到倉庫常備道具</div>`}

    <div class="sec-title" style="margin-top:16px;">⚠️ 本屆待採購／跨組外借（${buyArr.length} 項）</div>
    ${buyArr.length ? `
      <table class="prop-cmp-table">
        <thead><tr><th>道具項目</th><th>需求關卡（共 ${buyArr.length} 項）</th></tr></thead>
        <tbody>
          ${buyArr.map(r => `<tr><td><strong>${esc(r.name)}</strong></td><td>${esc(r.stations.join("、"))}</td></tr>`).join("")}
        </tbody>
      </table>
    ` : `<div style="font-size:13px;color:var(--ok-fg);padding:6px 0;">✓ 全部道具皆已在倉庫中，無需額外採購！</div>`}

    <div class="card-actions" style="margin-top:14px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('projModal')">關閉</button>
      <button type="button" class="btn btn-primary" onclick="copyText(window._lastPropBuyText||'');showToast('已複製道具比對與採購清單（可直接貼到 LINE）！');">📋 複製採購清單給 LINE</button>
    </div>
  `;
  document.getElementById("projModal").classList.add("open");
}

// --- v27 Meeting Superpowers: Balance Radar, Fast Review Mode, Homework Generator, Idea Spinner ---
function buildBalanceRadarHtml(items) {
  if (!items || items.length < 2) return "";
  const activeCats = new Set(["體能與速度", "攻防與對抗"]);
  const quietCats = new Set(["動腦與記憶", "搞笑與表達"]);
  let activeCnt = 0, quietCnt = 0, midCnt = 0, waterCnt = 0, soloCnt = 0, pkCnt = 0;
  items.forEach(x => {
    const c = x.category || "";
    if (activeCats.has(c)) activeCnt++;
    else if (quietCats.has(c)) quietCnt++;
    else midCnt++;
    if (x.water) waterCnt++;
    const m = String(x.mode || "");
    if (m.includes("單隊") || m.includes("皆可")) soloCnt++;
    if (m.includes("PK") || m.includes("雙隊") || m.includes("對抗")) pkCnt++;
  });
  const total = items.length;
  const waterPct = Math.round((waterCnt / total) * 100);
  const activePct = Math.round((activeCnt / total) * 100);
  const warns = [];
  if (waterPct > 35) warns.push(`玩水偏高 ${waterPct}%（建議 ≤35%）`);
  if (activePct > 60) warns.push(`動態體能偏多 ${activePct}%（建議補 1–2 關靜態調節）`);
  if (quietCnt === 0 && total >= 5) warns.push("目前零靜態動腦／表達關卡");
  if (soloCnt === 0 && total >= 3) warns.push("全為雙隊PK（奇數小隊恐卡關，建議配單隊關）");

  return `
    <div class="balance-radar">
      <strong style="color:var(--primary);font-size:12px;">體檢雷達</strong>
      <span class="br-metric">動態 ${activeCnt} ｜ 協作技巧 ${midCnt} ｜ 靜態 ${quietCnt}</span>
      <span class="br-metric">💧 玩水 ${waterCnt}/${total} (${waterPct}%)</span>
      <span class="br-metric">單隊可玩 ${soloCnt} ｜ 雙隊PK ${pkCnt}</span>
      ${warns.length
        ? warns.map(w => `<span class="br-warn">⚠️ ${esc(w)}</span>`).join("")
        : `<span class="br-ok">✓ 動靜、玩水與單雙隊比例均衡</span>`}
    </div>
  `;
}

let _fastRevIdx = 0;
let _fastRevOnlyPending = false;

function getFastReviewList() {
  const proj = getActiveProject();
  const all = proj.items || [];
  return _fastRevOnlyPending ? all.filter(x => !isItemApproved(x)) : all;
}

function openFastReviewModal(startIdx) {
  const proj = getActiveProject();
  if (!(proj.items || []).length) { showToast("目前還沒有關卡可以審核，先新增或從母庫挑選幾關吧！"); return; }
  if (typeof startIdx === "number") _fastRevIdx = startIdx;
  const list = getFastReviewList();
  if (!list.length) {
    _fastRevOnlyPending = false;
    showToast("所有關卡都已經審核完畢了！");
    renderFastReviewBody();
    return;
  }
  if (_fastRevIdx >= list.length) _fastRevIdx = 0;
  if (_fastRevIdx < 0) _fastRevIdx = list.length - 1;
  renderFastReviewBody();
  document.getElementById("projModal").classList.add("open");
}

function openFastReviewByUid(uid) {
  const proj = getActiveProject();
  const items = proj.items || [];
  if (!items.length) { showToast("目前還沒有關卡可以審核！"); return; }
  let list = getFastReviewList();
  let idx = list.findIndex(x => x.uid === uid);
  if (idx < 0) {
    _fastRevOnlyPending = false;
    list = getFastReviewList();
    idx = list.findIndex(x => x.uid === uid);
  }
  if (idx < 0) idx = 0;
  _fastRevIdx = idx;
  renderFastReviewBody();
  document.getElementById("projModal").classList.add("open");
}

function getRowReviewBadgeHtml(x) {
  const st = String(x.reviewStatus || "");
  if (isItemApproved(x) || st.includes("通過")) return `<span class="spot-status-dot pass">已過</span>`;
  if (st.includes("修改") || st.includes("調整")) return `<span class="spot-status-dot revise">需改</span>`;
  if (st.includes("不採用") || st.includes("退")) return `<span class="spot-status-dot drop">棄用</span>`;
  return `<span class="spot-status-dot pending">待審</span>`;
}

document.addEventListener("keydown", function(e) {
  const modal = document.getElementById("projModal");
  if (!modal || !modal.classList.contains("open")) return;
  const body = document.getElementById("projModalBody");
  if (!body || !body.querySelector(".fast-rev-card")) return;
  const tag = (document.activeElement && document.activeElement.tagName || "").toUpperCase();
  if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
  if (e.key === "ArrowRight") {
    e.preventDefault();
    const len = Math.max(1, getFastReviewList().length);
    _fastRevIdx = (_fastRevIdx + 1) % len;
    renderFastReviewBody();
  } else if (e.key === "ArrowLeft") {
    e.preventDefault();
    const len = Math.max(1, getFastReviewList().length);
    _fastRevIdx = (_fastRevIdx - 1 + len) % len;
    renderFastReviewBody();
  }
});

function renderFastReviewBody() {
  const proj = getActiveProject();
  const list = getFastReviewList();
  const total = (proj.items || []).length;
  const approvedCnt = (proj.items || []).filter(isItemApproved).length;
  if (!list.length) {
    document.getElementById("projModalBody").innerHTML = `
      <div class="modal-header"><h2>🎯 開會快審模式</h2><button class="close-btn" onclick="closeModal('projModal')">×</button></div>
      <div style="text-align:center;padding:28px 16px;">
        <div style="font-size:18px;font-weight:800;color:var(--ok-fg);margin-bottom:8px;">✅ 目前條件下已全部審核完成！</div>
        <div style="font-size:13.5px;color:var(--muted);margin-bottom:14px;">共 ${approvedCnt} / ${total} 關已通過審核。</div>
        <button class="btn btn-outline" onclick="_fastRevOnlyPending=false;_fastRevIdx=0;renderFastReviewBody();">檢視全部關卡</button>
        <button class="btn btn-primary" onclick="closeModal('projModal');openMeetingHomeworkModal();">📋 產出散會功課公告</button>
      </div>
    `;
    return;
  }
  if (_fastRevIdx >= list.length) _fastRevIdx = 0;
  const x = list[_fastRevIdx];
  const pct = total ? Math.round((approvedCnt / total) * 100) : 0;

  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <div>
        <div style="font-size:12px;color:var(--muted);font-weight:700;">${esc(proj.name)}｜開會投影快審（第 ${_fastRevIdx + 1} / ${list.length} 關）</div>
        <h2>🎯 開會快審模式</h2>
      </div>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:10px;flex-wrap:wrap;">
      <label style="display:flex;align-items:center;gap:6px;font-size:12.5px;font-weight:700;cursor:pointer;">
        <input type="checkbox" ${_fastRevOnlyPending ? "checked" : ""} onchange="_fastRevOnlyPending=this.checked;_fastRevIdx=0;renderFastReviewBody();" />
        <span>只看尚未通過的關卡</span>
      </label>
      <div style="font-size:12.5px;font-weight:700;color:var(--primary);">已通過 ${approvedCnt} / ${total} 關（${pct}%）</div>
    </div>
    ${buildBalanceRadarHtml(proj.items || [])}
    <div class="fast-rev-card">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">
        <span style="font-size:12.5px;font-weight:800;color:var(--muted);">點位 #${esc(x.spot || "-")} ｜ 負責同工：${esc(x.ideator || "未指派")}</span>
        <span class="fast-rev-tag">目前狀態：${esc(x.reviewStatus || (x.riskChecked ? "✅ 審核通過" : "待審核"))}</span>
      </div>
      <div class="fast-rev-title">${esc(x.themeTitle || "未命名關卡")}</div>
      <div class="fast-rev-meta">
        <span class="fast-rev-tag">${esc(x.category || "未分類")}</span>
        <span class="fast-rev-tag">${esc(x.mode || "單雙隊皆可")}</span>
        <span class="fast-rev-tag ${(x.stationScale === "大關卡") ? "scale-badge-big" : ((x.stationScale === "全體大對抗") ? "scale-badge-all" : "")}">${esc(getItemScale(x))}</span>
        <span class="fast-rev-tag">🕒 ${esc(x.duration || 5)} 分鐘</span>
        <span class="fast-rev-tag">👥 建議 ${esc(x.hostCount || x.hosts || 2)} 人</span>
        ${x.water ? `<span class="fast-rev-tag" style="background:#E0F2FE;color:var(--info-fg);">💧 會玩水</span>` : `<span class="fast-rev-tag">無水</span>`}
      </div>
      <div class="mobile-brief-sec" style="margin-top:8px;">
        <h4>玩法步驟與規則</h4>
        <div style="white-space:pre-wrap;font-size:14px;">${esc(x.rules || x.summary || "（尚未填寫規則）")}</div>
      </div>
      <div class="mobile-brief-sec" style="margin-top:8px;">
        <h4>所需道具 ＆ 地點需求</h4>
        <div style="font-size:13.5px;"><strong>道具：</strong>${esc(x.props || "無")} ｜ <strong>地點：</strong>${esc(x.parkZone || x.venue || proj.venue || "待定")}</div>
      </div>
      <div class="form-field" style="margin-top:10px;margin-bottom:0;">
        <label>會議回饋／需修改備註（會自動存進這關並匯入散會功課）</label>
        <input id="frNoteInp" type="text" value="${esc(x.reviewNote || "")}" placeholder="例：道具太複雜請簡化、時間縮短到 5 分鐘..." onpaste="onAttachPasteEvent(event,'item','${escJs(x.uid)}',true)" />
        <div style="margin-top:6px;">${(Array.isArray(x.noteImages) ? x.noteImages : []).length || true ? `<div class="cell-img-bar" style="border:1px dashed #CBD5E1;border-radius:8px;"><label class="cell-img-add">＋ 附加圖片<input type="file" accept="image/*" multiple style="display:none;" onchange="onAttachFileInput(event,'item','${escJs(x.uid)}',true)" /></label>${(Array.isArray(x.noteImages) ? x.noteImages : []).map(im => `<span class="att-thumb-wrap lg" title="點擊放大"><img src="${im.dataUrl}" alt="備註附圖" onclick="openImgLightbox(this.src)" /><button type="button" class="att-thumb-del" onclick="event.stopPropagation();removeAttachedImage('item','${escJs(x.uid)}','${escJs(im.id)}',true)">×</button></span>`).join("")}</div>` : ""}</div>
      </div>
      <div class="fast-rev-actions">
        <button type="button" class="fast-rev-btn pass" onclick="applyFastReview('${escJs(x.uid)}','pass')">✅ 審核通過</button>
        <button type="button" class="fast-rev-btn revise" onclick="applyFastReview('${escJs(x.uid)}','revise')">✏️ 需修改</button>
        <button type="button" class="fast-rev-btn drop" onclick="applyFastReview('${escJs(x.uid)}','drop')">✕ 暫不採用</button>
      </div>
    </div>
    <div style="display:flex;justify-content:space-between;margin-top:12px;">
      <button type="button" class="btn btn-outline" style="flex:0 0 auto;" onclick="_fastRevIdx=(_fastRevIdx-1+getFastReviewList().length)%Math.max(1,getFastReviewList().length);renderFastReviewBody();">← 上一關</button>
      <button type="button" class="btn btn-outline" style="flex:0 0 auto;" onclick="closeModal('projModal');openMeetingHomeworkModal();">📋 直接產出散會功課</button>
      <button type="button" class="btn btn-outline" style="flex:0 0 auto;" onclick="_fastRevIdx=(_fastRevIdx+1)%Math.max(1,getFastReviewList().length);renderFastReviewBody();">下一關 →</button>
    </div>
  `;
}

function applyFastReview(uid, verdict) {
  const proj = getActiveProject();
  const x = (proj.items || []).find(it => it.uid === uid);
  if (!x) return;
  const note = document.getElementById("frNoteInp")?.value.trim() || "";
  x.reviewNote = note;
  if (note && (!x.notes || !x.notes.includes(note))) {
    x.notes = (x.notes && x.notes !== "無" ? x.notes + "\n" : "") + `【會議建議】${note}`;
  }
  if (verdict === "pass") {
    x.reviewStatus = "✅ 審核通過";
    x.riskChecked = true;
  } else if (verdict === "revise") {
    x.reviewStatus = "✏️ 需修改";
    x.riskChecked = false;
  } else {
    x.reviewStatus = "❌ 暫不採用";
    x.riskChecked = false;
  }
  saveProjects();
  renderPlanView();
  if (!_fastRevOnlyPending) _fastRevIdx++;
  renderFastReviewBody();
}

function buildMeetingHomeworkText(nextDate, deadline) {
  const proj = getActiveProject();
  const items = proj.items || [];
  const today = new Date().toISOString().slice(0, 10).replace(/-/g, "/");
  const reviseItems = items.filter(x => String(x.reviewStatus || "").includes("修改"));
  const pendingItems = items.filter(x => !isItemApproved(x) && !String(x.reviewStatus || "").includes("修改") && !String(x.reviewStatus || "").includes("不採用"));
  const approvedItems = items.filter(isItemApproved);
  const hostShort = approvedItems.map(x => {
    const need = parseInt(x.hostCount || x.hosts, 10) || 2;
    const got = [x.host, x.host2 || x.cohost, x.host3].filter(v => String(v || "").trim()).length;
    return { x, gap: Math.max(0, need - got) };
  }).filter(r => r.gap > 0);

  const buyProps = new Set();
  approvedItems.concat(reviseItems).forEach(x => {
    parsePropsList(x.props).forEach(pn => {
      if (!matchPropInVault(pn)) buyProps.add(pn);
    });
  });

  const lines = [
    `【${proj.name}｜散會功課與行動清單（${today}）】`,
    nextDate ? `📅 下次開會時間：${nextDate}` : "",
    deadline ? `⏳ 回家功課截止：${deadline}` : "",
    `📊 目前進度：共 ${items.length} 關發想｜✅ 已通過 ${approvedItems.length} 關｜✏️ 需修改 ${reviseItems.length} 關｜待審 ${pendingItems.length} 關`,
    reviseItems.length ? `\n✏️ 【需修改／補齊關卡（請負責同工於期限前調整）】\n` + reviseItems.map(x => `• ${x.ideator || "未指派"}｜${x.themeTitle}${x.reviewNote ? `（建議：${x.reviewNote}）` : ""}`).join("\n") : "",
    pendingItems.length ? `\n⏳ 【待補細節／下次續審】\n` + pendingItems.map(x => `• ${x.ideator || "未指派"}｜${x.themeTitle || "未命名關卡"}`).join("\n") : "",
    hostShort.length ? `\n👥 【定案關主招募缺口（合計尚缺 ${hostShort.reduce((s, r) => s + r.gap, 0)} 位）】\n` + hostShort.map(r => `• #${r.x.spot || "-"} ${r.x.themeTitle}：尚缺 ${r.gap} 位關主`).join("\n") : (approvedItems.length ? `\n👥 【定案關主】全數已排定完成！` : ""),
    buyProps.size ? `\n🧰 【本屆待採購／外借道具初估（${buyProps.size} 項）】\n• ` + Array.from(buyProps).join("、") : ""
  ].filter(Boolean);
  return lines.join("\n");
}

function openMeetingHomeworkModal() {
  const proj = getActiveProject();
  const txt = buildMeetingHomeworkText("", "");
  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <h2>📋 散會產出「LINE 回家功課公告」</h2>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    <div class="form-grid">
      <div class="form-field"><label>📅 下次開會時間（選填）</label><input id="hwNextDate" type="text" placeholder="例：6/22（日）聚會後" oninput="refreshHomeworkPreview()" /></div>
      <div class="form-field"><label>⏳ 回家功課截止日（選填）</label><input id="hwDeadline" type="text" placeholder="例：6/19（四）23:59 前" oninput="refreshHomeworkPreview()" /></div>
    </div>
    <div class="form-field">
      <label>公告預覽（可直接微調文字）</label>
      <textarea id="hwPreviewTa" rows="12" style="font-size:13.5px;line-height:1.65;">${esc(txt)}</textarea>
    </div>
    <div class="card-actions" style="margin-top:12px;">
      <button type="button" class="btn btn-outline" onclick="saveHomeworkAsMeetingNote()">📝 同時存進「③ 會議記錄」</button>
      <button type="button" class="btn btn-primary" onclick="copyText(document.getElementById('hwPreviewTa').value);showToast('已複製散會回家功課公告，直接貼到 LINE 群組即可！');">📋 複製給 LINE</button>
    </div>
  `;
  document.getElementById("projModal").classList.add("open");
}

function refreshHomeworkPreview() {
  const nd = document.getElementById("hwNextDate")?.value.trim() || "";
  const dl = document.getElementById("hwDeadline")?.value.trim() || "";
  const ta = document.getElementById("hwPreviewTa");
  if (ta) ta.value = buildMeetingHomeworkText(nd, dl);
}

function saveHomeworkAsMeetingNote() {
  const proj = getActiveProject();
  ensureProjectMeetings(proj);
  const body = document.getElementById("hwPreviewTa")?.value.trim() || "";
  if (!body) return;
  const todayIso = new Date().toISOString().slice(0, 10);
  const todaySlash = todayIso.replace(/-/g, "/");
  const nextMtg = document.getElementById("hwNextDate")?.value.trim() || "";
  const mtgObj = {
    id: "mtg_" + Date.now(),
    title: `${todaySlash} 籌備會散會功課與審核進度`,
    date: todayIso,
    nextMeeting: nextMtg,
    attendees: proj.lead || "",
    formUrl: "",
    theme: proj.theme || "",
    sections: [
      { key: "homework_props", title: "📌 散會功課與審核進度公告", body }
    ]
  };
  proj.meetings.unshift(mtgObj);
  syncMeetingToArchive(proj, mtgObj);
  saveProjects();
  renderPlanView();
  showToast("已同步存入專案「③ 會議記錄」與側邊欄「會議記錄庫」！");
}

let _ideaFilters = { ready: true, noWater: false, solo: false, easy: false, cat: "" };
let _ideaDrawn = [];

function drawIdeaCandidates() {
  const proj = getActiveProject();
  const usedIds = new Set((proj.items || []).map(x => x.sourceId).filter(Boolean));
  const pool = GAMES.filter(g => {
    if (getHubOfGame(g) !== "outdoor") return false;
    if (usedIds.has(g.id)) return false;
    if (_ideaFilters.ready && !(g.cooldown && String(g.cooldown).includes("3年"))) {
      // Fallback: check history years if cooldown field absent
      const yrs = (g.history || []).map(h => parseInt(String(h).match(/20\d\d/)?.[0] || "0", 10)).filter(Boolean);
      const maxY = yrs.length ? Math.max(...yrs) : 0;
      if (maxY >= 2024) return false;
    }
    if (_ideaFilters.noWater && g.water) return false;
    if (_ideaFilters.solo && !(String(g.mode || "").includes("單隊") || String(g.mode || "").includes("皆可"))) return false;
    if (_ideaFilters.easy && !String(g.prep || "").includes("低")) return false;
    if (_ideaFilters.cat && g.category !== _ideaFilters.cat) return false;
    return true;
  });
  const shuffled = pool.slice().sort(() => Math.random() - 0.5);
  _ideaDrawn = shuffled.slice(0, 3);
  return { totalPool: pool.length, drawn: _ideaDrawn };
}

function renderIdeaSpinnerBody() {
  const { totalPool, drawn } = drawIdeaCandidates();
  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <h2>✨ 腦袋空了・開會抽靈感</h2>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    <div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;padding:10px 12px;border-radius:12px;background:var(--surface-soft);border:1px solid #E2E8F0;">
      <label class="owner-chip ${_ideaFilters.ready ? "active" : ""}" onclick="_ideaFilters.ready=!_ideaFilters.ready;renderIdeaSpinnerBody();">3年以上未玩</label>
      <label class="owner-chip ${_ideaFilters.noWater ? "active" : ""}" onclick="_ideaFilters.noWater=!_ideaFilters.noWater;renderIdeaSpinnerBody();">不玩水（乾地）</label>
      <label class="owner-chip ${_ideaFilters.solo ? "active" : ""}" onclick="_ideaFilters.solo=!_ideaFilters.solo;renderIdeaSpinnerBody();">單隊可玩</label>
      <label class="owner-chip ${_ideaFilters.easy ? "active" : ""}" onclick="_ideaFilters.easy=!_ideaFilters.easy;renderIdeaSpinnerBody();">低準備救火</label>
      <select class="sheet-filter" onchange="_ideaFilters.cat=this.value;renderIdeaSpinnerBody();">
        <option value="">全部類型</option>
        ${OUTDOOR_CATS.map(c => `<option value="${esc(c)}" ${_ideaFilters.cat === c ? "selected" : ""}>${esc(c)}</option>`).join("")}
      </select>
      <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 12px;margin-left:auto;" onclick="renderIdeaSpinnerBody()">🔄 再抽 3 個（符合 ${totalPool} 款）</button>
    </div>
    ${drawn.length ? `
      <div class="idea-grid">
        ${drawn.map(g => `
          <div class="idea-card">
            <div style="font-size:11.5px;color:var(--muted);font-weight:700;">${esc(g.id)} ｜ ${esc(g.category)} ｜ ${esc(g.mode)}</div>
            <h4>${esc(g.name)}</h4>
            <p>${esc((g.summary || g.rules || "").slice(0, 110))}${(g.summary || g.rules || "").length > 110 ? "..." : ""}</p>
            <div style="font-size:11.5px;color:var(--muted);"><strong>道具：</strong>${esc(g.props || "無")}</div>
            <button type="button" class="btn btn-primary" style="margin-top:4px;padding:7px 10px;font-size:12.5px;" onclick="pickIdeaIntoProject('${escJs(g.id)}')">＋ 加入本屆企劃並指派負責同工</button>
          </div>
        `).join("")}
      </div>
    ` : `<div style="text-align:center;padding:24px;color:var(--muted);font-size:13.5px;">目前勾選條件太嚴格，沒有符合的未選用遊戲，試著放寬一兩個條件再抽！</div>`}
  `;
}

function pickIdeaIntoProject(gameId) {
  const g = GAMES.find(x => x.id === gameId);
  if (!g) return;
  const proj = getActiveProject();
  const nextSpot = String((proj.items || []).length + 1);
  const newItem = Object.assign(makeBlankPlanItem(proj, nextSpot), {
    sourceId: g.id,
    sourceName: g.name,
    isOriginal: false,
    themeTitle: g.name,
    category: g.category || "團隊協作",
    mode: g.mode || "單雙隊皆可",
    water: !!g.water,
    duration: g.duration || 5,
    hosts: g.hosts || 2,
    hostCount: String(g.hosts || 2),
    prep: g.prep || "🟡 中",
    format: g.format || "",
    summary: g.summary || "",
    rules: g.rules || g.summary || "",
    notes: g.notes || "",
    props: g.props || "",
    propTags: (g.propTags || []).slice(),
    craft: g.craft || ""
  });
  proj.items.push(newItem);
  saveProjects();
  updateCartBar();
  renderPlanView();
  closeModal("projModal");
  openRemixModal(newItem.uid);
  showToast(`已將「${g.name}」加入企劃，請選擇負責同工！`);
}

function renderPlanView() {
  const proj = getActiveProject();
  const et = proj.eventType || "carnival";
  if (et === "bigday") { renderNativeBigDayView(proj); return; }
  if (et === "escape") { renderNativeEscapeView(proj); return; }
  const evMeta = EVENT_TYPES[et] || EVENT_TYPES.carnival;
  const isHooray = et === "hooray";
  const stageKey = (activeOutdoorStage === "approved" ? "approved_" : "ideation_") + (isHooray ? "hooray" : "carnival");
  const schema = OUTDOOR_STAGE_SCHEMAS[stageKey] || SHEET_SCHEMAS[et] || SHEET_SCHEMAS.carnival;
  const items = proj.items || [];
  ensureProjectMeetings(proj);
  const approvedItems = items.filter(isItemApproved);
  const totalHosts = approvedItems.reduce((s, x) => s + (parseInt(x.hostCount || x.hosts, 10) || 2), 0);
  const waterCnt = items.filter(x => x.water).length;
  const riskDone = approvedItems.length;
  const mtgCount = (proj.meetings || []).length;

  document.body.classList.toggle("wide-sheet", planViewMode === "sheet");

  const catCounts = {}, propCounts = {};
  items.forEach(x => {
    catCounts[x.category] = (catCounts[x.category] || 0) + 1;
    (x.propTags || []).forEach(p => propCounts[p] = (propCounts[p] || 0) + 1);
  });
  const barHtml = items.length ? Object.entries(catCounts).map(([c, n]) =>
    `<div style="width:${(n/items.length*100).toFixed(1)}%;background:${CAT_COLORS[c]||'#888'}"></div>`
  ).join("") : "";
  const legendHtml = Object.entries(catCounts).map(([c, n]) =>
    `<span><i class="legend-dot" style="background:${CAT_COLORS[c]||'#888'}"></i>${c} ${n}</span>`
  ).join("");
  const propSummary = Object.entries(propCounts).sort((a,b) => b[1]-a[1]).map(([p, n]) => `${p}(${n})`).join("、");

  const execCsvText = et === "bigday" ? "📥 匯出主持Rundown CSV" : (et === "escape" ? "📥 匯出密室主支線＆場復 CSV" : "📥 匯出當日執行總表 CSV");

  // Filter rows inside table
  const q = planSearch.trim().toLowerCase();
  const visibleRows = items.map((x, idx) => ({ x, idx })).filter(({ x }) => {
    if (activeOutdoorStage === "approved" && !isItemApproved(x)) return false;
    if (planOwnerFilter === "__unassigned__" && String(x.ideator || "").trim()) return false;
    if (planOwnerFilter && planOwnerFilter !== "__unassigned__" && String(x.ideator || "").trim() !== planOwnerFilter) return false;
    if (activeOutdoorStage === "ideation") {
      if (planStatusFilter === "pending" && isItemApproved(x)) return false;
      if (planStatusFilter === "done" && !isItemApproved(x)) return false;
    }
    if (q) {
      const hay = schema.map(c => String(x[c.key] || "")).join(" ").toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  const sheetHtml = `
    <div class="sheet-toolbar">
      <div class="sheet-toolbar-left">
        <button class="btn btn-primary" style="flex:0 0 auto;padding:7px 12px;" onclick="addBlankRows(1)">＋ 插入 1 列</button>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:7px 11px;" onclick="addBlankRows(5)">＋ 一次加 5 列</button>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:7px 11px;" onclick="openTsvPasteModal()">📋 從 Excel 貼上多列</button>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:7px 11px;" onclick="copyTableTSV()">複製整張表給 Excel</button>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:7px 11px;border-color:#0F766E;color:var(--primary);" onclick="exportProjectMultiSheetExcel()">匯出完整 Excel 總檔</button>
        <button class="btn btn-outline" style="flex:0 0 auto;padding:7px 11px;" onclick="openPropCompareModal()">🧰 道具比對＆採購</button>
        ${activeOutdoorStage === "approved" ? `<button class="btn btn-primary" style="flex:0 0 auto;padding:7px 11px;" onclick="copyAllApprovedHostBriefs()">📋 複製全部定案關主文字</button>` : ""}
      </div>
      <div class="sheet-toolbar-right">
        <input id="planSearchInput" class="sheet-search" type="search" value="${esc(planSearch)}" placeholder="篩選本表關鍵字..." oninput="planSearch=this.value;_debouncedPlanRender();" />
        <select class="sheet-filter" onchange="planStatusFilter=this.value;renderPlanView();">
          <option value="all" ${planStatusFilter==="all"?"selected":""}>全部狀態 (${items.length})</option>
          <option value="pending" ${planStatusFilter==="pending"?"selected":""}>待審核 (${items.length - riskDone})</option>
          <option value="done" ${planStatusFilter==="done"?"selected":""}>已確認 (${riskDone})</option>
        </select>
      </div>
    </div>
    <div class="sheet-hint-bar">
      <span><strong>${evMeta.short}</strong> · ${schema.length} 欄（點格子即自動存檔）</span>
      <span>⌨️ <strong>Tab</strong> 往右、<strong>Enter</strong> 往下一列（最末列自動新增列）</span>
      <span>🔍 點列首放大鏡可直接帶入母庫遊戲</span>
    </div>
    <div class="sheet-wrap has-footer">
      <table class="excel-tbl">
        <thead>
          <tr>
            <th class="sticky-c0">列操作</th>
            ${schema.map((col, ci) => `<th class="${ci === 0 ? "sticky-c1" : ""}" style="min-width:${col.w}px;width:${col.w}px;">${esc(col.label)}</th>`).join("")}
          </tr>
        </thead>
        <tbody>
          ${visibleRows.length ? visibleRows.map(({ x, idx }, vIdx) => `
            <tr class="${x.riskChecked ? "row-done" : ""}" data-uid="${esc(x.uid)}" ondragstart="onPlanRowDragStart(event,'${escJs(x.uid)}')" ondragover="onPlanRowDragOver(event,'${escJs(x.uid)}')" ondragleave="onPlanRowDragLeave(event)" ondrop="onPlanRowDrop(event,'${escJs(x.uid)}')" ondragend="onPlanRowDragEnd(event)">
              <td class="sticky-c0">
                <div class="row-ops-compact">
                  <div class="row-ops-r">
                    <span class="row-drag-handle" style="width:18px;flex-shrink:0;" title="按住拖曳調整關卡順序" aria-label="拖曳調整關卡順序" onmousedown="armPlanRowDrag(this,'${escJs(x.uid)}')" onmouseup="disarmPlanRowDrag(this.closest('tr'))">⋮⋮</span>
                    <button type="button" class="row-op-btn rev-btn" style="flex:1;" title="單項聚焦審視此關（免橫向拉捲軸）" aria-label="單項聚焦審視此關" onclick="openFastReviewByUid('${escJs(x.uid)}')">審</button>
                    <button type="button" class="row-op-btn more-btn" title="更多操作（帶入／複製／手機卡／回寫／刪除）" aria-label="更多操作" aria-haspopup="menu" aria-expanded="false" onclick="toggleRowActionsMenu(event, this, '${escJs(x.uid)}')"><svg viewBox="0 0 24 24" width="14" height="14" fill="currentColor" stroke="none"><circle cx="12" cy="5" r="2"/><circle cx="12" cy="12" r="2"/><circle cx="12" cy="19" r="2"/></svg></button>
                  </div>
                  <div class="row-ops-r">
                    <button type="button" class="row-op-btn" style="flex:1;" title="上移" aria-label="上移" onclick="movePlanRow('${escJs(x.uid)}',-1)"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="18 15 12 9 6 15"/></svg></button>
                    <button type="button" class="row-op-btn" style="flex:1;" title="下移" aria-label="下移" onclick="movePlanRow('${escJs(x.uid)}',1)"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg></button>
                    <button type="button" class="row-op-btn" style="flex:1;" title="開詳細抽屜（跨組支援/編輯）" aria-label="詳細編輯" onclick="openRemixModal('${escJs(x.uid)}')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg></button>
                  </div>
                </div>
              </td>
              ${schema.map((col, ci) => {
                const tdCls = ci === 0 ? "sticky-c1" : "";
                const val = x[col.key];
                if (col.type === "check") {
                  return `<td class="${tdCls}"><label class="cell-chk-wrap"><input type="checkbox" data-row="${vIdx}" data-col="${ci}" ${val ? "checked" : ""} onchange="updatePlanCell('${escJs(x.uid)}','${col.key}',this.checked)" /></label></td>`;
                }
                if (col.type === "select") {
                  return `<td class="${tdCls}"><select class="cell-sel" data-row="${vIdx}" data-col="${ci}" onchange="updatePlanCell('${escJs(x.uid)}','${col.key}',this.value)">${col.opts.map(o => `<option value="${esc(o)}" ${val === o ? "selected" : ""}>${esc(String(o || "").replace(/^(?:[\u{1F300}-\u{1FAFF}\u2300-\u23FF\u2600-\u27BF\uFE0F]+\s*)+/u, ""))}</option>`).join("")}</select></td>`;
                }
                if (col.type === "textarea") {
                  return `<td class="${tdCls}"><textarea class="cell-ta" data-row="${vIdx}" data-col="${ci}" placeholder="${esc(col.ph||"")}" oninput="updatePlanCell('${escJs(x.uid)}','${col.key}',this.value)" onkeydown="onSheetKeyDown(event,${vIdx},${ci},true)" ${col.key === "notes" ? `onpaste="onAttachPasteEvent(event,'item','${escJs(x.uid)}',false)"` : ""}>${esc(val||"")}</textarea>${col.key === "notes" ? buildInlineNoteImagesHtml(x) : ""}</td>`;
                }
                return `<td class="${tdCls}"><input class="cell-inp" type="text" data-row="${vIdx}" data-col="${ci}" value="${esc(val||"")}" placeholder="${esc(col.ph||"")}" oninput="updatePlanCell('${escJs(x.uid)}','${col.key}',this.value)" onkeydown="onSheetKeyDown(event,${vIdx},${ci},false)" />${ci === 0 ? `<div style="text-align:center;">${getRowReviewBadgeHtml(x)}</div>` : ""}</td>`;
              }).join("")}
            </tr>
          `).join("") : `
            <tr><td colspan="${schema.length + 1}" style="padding:28px;text-align:center;color:var(--muted);">
              目前沒有符合條件的列，點擊上方「<strong>＋ 插入 1 列</strong>」或「<strong>📚 從母庫挑選</strong>」立即開始填表！
            </td></tr>
          `}
        </tbody>
      </table>
    </div>
    <div class="sheet-footer">
      <div id="sheetFooterStats">共 <strong>${items.length}</strong> 列 ｜ 已審核確認 <strong>${riskDone}/${items.length}</strong> ｜ 涉水 <strong>${waterCnt}</strong> 關</div>
      <div style="display:flex;gap:6px;">
        <button class="btn btn-outline" style="padding:5px 10px;font-size:12px;" onclick="addBlankRows(1)">＋ 底部加一列</button>
        <button class="btn btn-accent" style="padding:5px 10px;font-size:12px;" onclick="exportReviewCSV()">📥 審核簡表 CSV</button>
        <button class="btn btn-primary" style="padding:5px 10px;font-size:12px;" onclick="exportExecutionCSV()">${execCsvText}</button>
      </div>
    </div>
  `;

  const cardsHtml = items.length ? items.map((x, idx) => {
    const cardCls = et === "escape" ? "escape-card" : (et === "bigday" ? "bigday-card" : (x.isOriginal ? "orig" : ""));
    return `
      <div class="remix-card ${cardCls}">
        <div class="card-head">
          <div>
            <div style="font-size:12px;color:var(--muted);font-weight:700;">
              ${et === "bigday" ? `段次 ${esc(x.spot||(idx+1))} ${x.timeSlot ? "("+esc(x.timeSlot)+")" : ""}` : (et === "escape" ? `[${esc(x.escapeBranch||"主線")}] 謎題 #${esc(x.spot||(idx+1))}` : `點位 #${esc(x.spot||(idx+1))}`)}
              ・${x.isOriginal ? "✨ 本屆原創" : `🔀 改編自 ${esc(x.sourceId)}`}
            </div>
            <h3 class="card-title" onclick="openRemixModal('${escJs(x.uid)}')">${esc(x.themeTitle || "（未命名）")}</h3>
          </div>
          <span class="badge ${x.riskChecked ? "low" : "mid"}">${x.riskChecked ? "✓ 已確認" : "待審"}</span>
        </div>
        <div class="badges">
          ${x.hostTitle ? `<span class="badge ev-hooray">🏷️ 關主名詞：${esc(x.hostTitle)}</span>` : ""}
          ${x.parkZone ? `<span class="badge hist">📍 ${esc(x.parkZone)}</span>` : ""}
          <span class="badge">${esc(x.category)}</span>
          ${(x.stationScale === "大關卡") ? '<span class="badge scale-badge-big">大關卡</span>' : ((x.stationScale === "全體大對抗") ? '<span class="badge scale-badge-all">全體大對抗</span>' : '')}
          ${x.water ? '<span class="badge water">💧用水</span>' : ''}
          ${(x.supports || []).map(s => `<span class="badge mid">🛠️ ${esc(s)}</span>`).join("")}
        </div>
        <div class="diff-box"><strong>⚡ 改動／重點：</strong>${esc(x.changeSummary || "未填寫")}</div>
        ${et === "escape" && x.escapeAnswer ? `<div style="font-size:12.5px;color:#1E293B;"><strong>🔑 答案／密碼：</strong>${esc(x.escapeAnswer)}</div>` : ""}
        ${et === "bigday" && x.avCue ? `<div style="font-size:12.5px;color:var(--info-fg);"><strong>🎚️ 音控／PPT：</strong>${esc(x.avCue)}</div>` : ""}
        <div class="card-meta">
          <span>👤 ${et === "bigday" ? "主持" : "主關主"}：${esc(x.host || "待排")}</span>
          <span>🤝 搭檔：${esc(x.cohost || "無")}</span>
          <span>🎒 道具負責：${esc(x.propOwner || "待排")}</span>
        </div>
        <div class="card-actions">
          <button class="btn btn-primary" onclick="openRemixModal('${escJs(x.uid)}')">✏️ 編輯詳細</button>
          <button class="btn btn-outline" onclick="copyRemixHostLine('${escJs(x.uid)}')">📋 複製LINE單</button>
          <button class="btn btn-outline" onclick="writeBackToMaster('${escJs(x.uid)}')">⬆️ 回寫母庫</button>
          <button class="reset-btn" onclick="removeRemixItem('${escJs(x.uid)}')">移除</button>
        </div>
      </div>`;
  }).join("") : `
    <div class="ops-card empty-state">
      「<strong>${esc(proj.name)}</strong>」目前尚無內容，點擊上方「＋ 插入 1 列」或「從母庫挑選」即可開始！
    </div>
  `;

  document.getElementById("planContainer").innerHTML = `
    <div class="proj-bar">
      <div class="proj-row">
        ${activeHub === "outdoor" ? `
          <div class="out-slot-tabs" role="tablist" aria-label="年度固定活動工作區">
            ${["proj_hooray", "proj_spring_carnival", "proj_autumn_carnival"].map(slotId => {
              const sp = projects.find(p => p.id === slotId);
              if (!sp) return "";
              const lbl = slotId === "proj_hooray" ? "HOORAY" : (slotId === "proj_spring_carnival" ? "春日嘉年華" : "秋日嘉年華");
              const cnt = (sp.items || []).length;
              return `<button type="button" role="tab" aria-selected="${sp.id === proj.id ? "true" : "false"}" class="out-slot-btn ${sp.id === proj.id ? "active" : ""}" onclick="switchProject('${slotId}')">${lbl}<span class="out-slot-cnt">${cnt}</span></button>`;
            }).join("")}
          </div>
          <div class="view-toggle">
            <button type="button" class="vt-btn ${planViewMode==="sheet"?"active":""}" onclick="setPlanViewMode('sheet')">Excel 表格模式</button>
            <button type="button" class="vt-btn ${planViewMode==="card"?"active":""}" onclick="setPlanViewMode('card')">卡片詳情</button>
          </div>
          <button type="button" class="reset-btn arc-write-only" style="background:#0F766E;color:#fff;border-color:#0F766E;" onclick="openArchiveCurrentOutdoorModal()">封存至歷屆檔案庫</button>
        ` : `
          <select class="proj-select" onchange="switchProject(this.value)">
            ${getHubProjects(activeHub).map(p => `<option value="${esc(p.id)}" ${p.id === proj.id ? "selected" : ""}>${esc(formatProjectOptionLabel(p, (EVENT_TYPES[p.eventType]||EVENT_TYPES.carnival).short + "｜"))}（${(p.items||[]).length}）</option>`).join("")}
          </select>
          <div class="view-toggle">
            <button type="button" class="vt-btn ${planViewMode==="sheet"?"active":""}" onclick="setPlanViewMode('sheet')">Excel 表格模式</button>
            <button type="button" class="vt-btn ${planViewMode==="card"?"active":""}" onclick="setPlanViewMode('card')">卡片詳情</button>
          </div>
          <button type="button" class="reset-btn" style="background:var(--primary);color:#fff;" onclick="openNewProjectModal()">＋ 新活動</button>
          <button type="button" class="reset-btn" onclick="duplicateActiveProject()">複製</button>
          ${getHubProjects(activeHub).length > 1 ? `<button type="button" class="reset-btn" style="color:var(--danger-fg);" onclick="deleteActiveProject()">刪除</button>` : ""}
        `}
      </div>
      ${activeHub === "outdoor" ? "" : `<div style="font-size:12.5px;color:var(--primary-mid);font-weight:600;">${evMeta.label} — ${evMeta.desc}</div>`}
      ${et === "bigday" ? `
        <div class="proj-fields-grid">
          <div class="pf-item"><label>負責組別</label><input type="text" value="${esc(proj.bdTeam || "")}" placeholder="例：阿拍小分隊" oninput="updateProjField('bdTeam',this.value)" /></div>
          <div class="pf-item"><label>BD 日期</label><input type="text" value="${esc(proj.bdDate || "")}" placeholder="例：2026/12/26" oninput="updateProjField('bdDate',this.value)" /></div>
          <div class="pf-item"><label>氛圍</label><input type="text" value="${esc(proj.bdVibe || "")}" placeholder="例：歡樂" oninput="updateProjField('bdVibe',this.value)" /></div>
          <div class="pf-item" style="grid-column:1/-1;"><label>活動目標</label><input type="text" value="${esc(proj.bdGoal || "")}" placeholder="例：創造聖誕節的歡樂氛圍，鼓勵大家邀請新朋友..." oninput="updateProjField('bdGoal',this.value)" /></div>
        </div>
      ` : (et === "escape" ? `
        <div class="proj-fields-grid">
          <div class="pf-item" style="grid-column:span 2;"><label>主角／世界觀檔案</label><input type="text" value="${esc((proj.escapeExtras && proj.escapeExtras.protagonist) || "")}" placeholder="例：姓名：宅宅｜生日：1993｜交往第一天：2011-12-06" oninput="updateEscapeExtra('protagonist',this.value)" /></div>
          <div class="pf-item"><label>場佈負責人</label><input type="text" value="${esc((proj.escapeExtras && proj.escapeExtras.decorLead) || "")}" placeholder="例：惠伃" oninput="updateEscapeExtra('decorLead',this.value)" /></div>
          <div class="pf-item"><label>雲端原始檔連結</label><input type="text" value="${esc((proj.escapeExtras && proj.escapeExtras.driveUrl) || "")}" placeholder="貼上 Google 試算表網址..." oninput="updateEscapeExtra('driveUrl',this.value)" /></div>
        </div>
      ` : `
        <div class="proj-fields-grid">
          <div class="pf-item" style="grid-column:span 2;"><label>當屆活動名稱</label><input type="text" value="${esc(proj.name || "")}" placeholder="${et === "hooray" ? "例：2027 HOORAY（迪士尼）" : (et === "spring_carnival" ? "例：2027 春日嘉年華（動物方城市）" : "例：2027 秋日嘉年華（世界盃）")}" oninput="updateProjTitle(this.value)" /></div>
          <div class="pf-item"><label>📅 歸檔日期（調整排序）</label><input type="date" value="${esc(proj.archiveDate || "")}" onchange="updateProjArchiveDate(this.value)" /></div>
          <div class="pf-item"><label>👤 活動總召／負責人</label><input type="text" value="${esc(proj.lead || "")}" placeholder="輸入主要負責人姓名..." oninput="updateProjField('lead',this.value)" /></div>
          <div class="pf-item"><label>🤝 副召／企劃窗口</label><input type="text" value="${esc(proj.coLead || "")}" placeholder="輸入協辦窗口..." oninput="updateProjField('coLead',this.value)" /></div>
          <div class="pf-item"><label>📍 活動場地</label><input type="text" value="${esc(proj.venue || evMeta.venueDef)}" placeholder="音樂公園" oninput="updateProjField('venue',this.value)" /></div>
        </div>
      `)}
      <div class="proj-meta-bar">
        <span><strong>場地：</strong>${esc(proj.venue || evMeta.venueDef)}</span>
        ${proj.eventTag ? `<span><strong>屆別：</strong>${esc(proj.eventTag)}</span>` : ""}
        ${getHubOfEventType(et) === "outdoor" ? `<span><strong>建議人力：</strong>${totalHosts} 人</span><span><strong>玩水：</strong><span id="projMetaWater">${waterCnt} 關</span></span>` : ""}
        <span><strong>已確認：</strong><span id="projMetaRisk">${riskDone}/${items.length}</span></span>
      </div>
      ${items.length ? `
        <div>
          <div id="planRatioWrap">${buildPlanRatioDashboardHtml(items)}</div>
          <div class="legend" style="margin-top:4px;font-size:11.5px;opacity:0.9;">
            <strong style="color:var(--muted);margin-right:4px;">類別分布：</strong>${legendHtml}
          </div>
          <div id="propsAggPanelWrap">${buildPropsAggInnerHtml(proj)}</div>
        </div>
      ` : ""}
    </div>

    <div class="stage-bar-pro">
      <div class="stage-bar-left">
        <button type="button" class="stage-btn ${activeOutdoorStage === "ideation" ? "active" : ""}" onclick="setOutdoorStage('ideation')">
          ① 關卡發想＆審核 <span class="stage-pill">${items.length}</span>
        </button>
        <button type="button" class="stage-btn ${activeOutdoorStage === "approved" ? "active" : ""}" onclick="setOutdoorStage('approved')">
          ② 定案關主與執行 <span class="stage-pill">${riskDone}</span>
        </button>
        <button type="button" class="stage-btn ${activeOutdoorStage === "meetings" ? "active" : ""}" onclick="setOutdoorStage('meetings')">
          ③ 會議記錄 <span class="stage-pill">${mtgCount}</span>
        </button>
      </div>
      ${activeOutdoorStage === "meetings" ? "" : `
        <div class="stage-bar-right">
          <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 13px;font-size:12.5px;" onclick="setEventFilter('${et}');switchTab('games');">從母庫挑選</button>
          <div class="tb-more-wrap">
            <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:6px 12px;font-size:12.5px;background:var(--card);" onclick="toggleToolbarMoreMenu(event)">更多工具 ▾</button>
            <div class="tb-more-menu" role="menu">
              <div class="tb-more-group">開會與群組通知</div>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openFastReviewModal(0);"><span>開會快審</span><small>逐關審核</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();copyRosterLine();"><span>LINE 排班流程</span><small>複製</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();copyHandoffLine();"><span>LINE 道具交接</span><small>複製</small></button>
              <div class="tb-more-div"></div>
              <div class="tb-more-group">現場執行與行前</div>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openRotationModal();"><span>輪站不撞關排程</span><small>動線表</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openPackingCheckModal();"><span>出車裝箱 ⇄ 撤場清點</span><small>道具組</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openEventHandbookModal();"><span>產出完整活動手冊</span><small>A4／HTML</small></button>
              <div class="tb-more-div"></div>
              <div class="tb-more-group">經費核銷與結案交接</div>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openBudgetModal();"><span>預算與墊款報帳</span><small>教會財務</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openRetroReviewModal();"><span>結案熱度評分與防雷</span><small>回寫母庫</small></button>
            </div>
          </div>
        </div>
      `}
    </div>
    ${activeOutdoorStage === "meetings" ? renderMeetingsPane(proj) : `
      <details class="plan-health-details">
        <summary>
          <span>本屆體檢與同工進度（共 ${items.length} 關｜已定案 ${riskDone} 關｜${activeOutdoorStage === "ideation" ? "第一階段：發想與審核" : "第二階段：關主與執行"}）</span>
          <span style="color:var(--primary);font-size:12px;">展開體檢雷達、負責人篩選與階段說明 ▾</span>
        </summary>
        <div class="plan-health-body">
          ${buildBalanceRadarHtml(items)}
          ${buildOwnerProgressHtml(items)}
          <div style="font-size:12px;color:var(--muted);line-height:1.55;">
            ${activeOutdoorStage === "ideation"
              ? `<strong>第一階段說明：</strong>由各負責同工填寫規則、單雙隊與道具；將審核狀態改為「審核通過」後會自動進入第二階段指派關主。`
              : `<strong>第二階段說明：</strong>僅顯示已通過審核的 ${riskDone} 關，可專心指派關主 1–3、安總協助與正式地點。`}
          </div>
        </div>
      </details>
      ${planViewMode === "sheet" ? sheetHtml : cardsHtml}
    `}
    
    
  `;
}

