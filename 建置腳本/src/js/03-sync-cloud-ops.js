// --- Exports ---
function csvCell(v) { const s = String(v == null ? "" : v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
function downloadBlob(content, filename, mime) {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a"); a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function exportReviewCSV() {
  const proj = getActiveProject();
  const cols = ["序號/點位", "當屆名稱", "關主名詞/支線", "場地/區域", "來源編號", "冷卻燈號", "本屆改動/重點", "避雷已確認", "避雷筆記", "類型", "賽制", "用水", "難度", "道具清單", "跨組支援"];
  const rows = [cols.map(csvCell).join(",")];
  (proj.items || []).forEach((x, i) => {
    rows.push([
      x.spot || String(i+1), x.themeTitle, x.hostTitle || x.escapeBranch || "", x.parkZone || x.venue,
      x.sourceId || "原創", x.cooldownLabel, x.changeSummary, x.riskChecked ? "✓已確認" : "待確認",
      x.notes, x.category, x.mode, x.water ? "💧用水" : "無水", x.prep, x.props,
      [...(x.supports || []), x.craft !== "無" ? x.craft : ""].filter(Boolean).join("｜") || "無"
    ].map(csvCell).join(","));
  });
  downloadBlob("\uFEFF" + rows.join("\r\n"), `${proj.name}_審核簡表.csv`, "text/csv;charset=utf-8");
  showToast("已匯出審核簡表 CSV！");
}

function exportExecutionCSV() {
  const proj = getActiveProject();
  const et = proj.eventType || "carnival";
  let cols, mapRow;
  if (et === "escape") {
    cols = ["編號", "主/支線", "線索/謎題名稱", "解謎類型", "負責人", "信上線索", "解謎步驟邏輯", "正確答案/容錯", "道具清單", "道具組/認領", "場復歸位步驟", "原始檔連結"];
    mapRow = (x, i) => [x.spot||(i+1), x.escapeBranch||"主線", x.themeTitle, x.category, x.host, x.hostTitle||"", x.rules, x.escapeAnswer, x.props, x.propOwner, x.resetSteps, x.docLinks];
  } else if (et === "bigday") {
    cols = ["段次", "流程區塊", "節目/活動名稱", "節目類型", "主持人規則/玩法說明", "題庫/示範題/串場台詞", "預備題/執行細節", "負責同工", "所需道具/獎品", "備註/文案窗口"];
    mapRow = (x, i) => [x.spot||(i+1), x.bdSection||"會前活動", x.themeTitle, x.category, x.rules, x.script, x.avCue, x.host, x.props, x.notes];
  } else {
    cols = ["點位", "當屆主題關名", "關主名詞/角色", "音樂公園/場地分區", "來源編號", "類型", "賽制", "是否用水", "時長(分)", "主關主", "配搭關主", "道具負責", "開場/RPG台詞", "執行步驟", "避雷筆記", "道具清單", "跨組支援", "道具組/場佈", "參考影片"];
    mapRow = (x, i) => [x.spot||(i+1), x.themeTitle, x.hostTitle, x.parkZone||x.venue, x.sourceId||"原創", x.category, x.mode, x.water?"💧用水":"無水", x.duration, x.host, x.cohost, x.propOwner, x.script, x.rules, x.notes, x.props, (x.supports||[]).join("、"), x.craft, x.videoUrl];
  }
  const rows = [cols.map(csvCell).join(",")];
  (proj.items || []).forEach((x, i) => rows.push(mapRow(x, i).map(csvCell).join(",")));
  downloadBlob("\uFEFF" + rows.join("\r\n"), `${proj.name}_執行總表.csv`, "text/csv;charset=utf-8");
  showToast("已匯出專屬執行總表 CSV！");
}

function copyRosterLine() {
  const proj = getActiveProject();
  const et = proj.eventType || "carnival";
  const lines = [`👥 【${proj.name}】排班與流程表`, ``];
  (proj.items || []).forEach((x, i) => {
    const head = et === "bigday" ? `${x.timeSlot || "段次"+(i+1)}｜${x.themeTitle}` : `#${x.spot||(i+1)} ${x.themeTitle}${x.hostTitle ? "（"+x.hostTitle+"）" : ""}｜${x.parkZone||x.venue}`;
    lines.push(`${head}\n   人員：${x.host||"待排"}／${x.cohost||"無"}｜道具負責：${x.propOwner||"待排"}`);
  });
  copyText(lines.join("\n"));
}
function copyHandoffLine() {
  const proj = getActiveProject();
  const lines = [`🛠️ 【${proj.name}】道具與跨組交接清單`, ``];
  (proj.items || []).forEach((x, i) => {
    lines.push(`• #${x.spot||(i+1)} ${x.themeTitle}（負責：${x.propOwner||"待定"}）\n   道具：${x.props}${x.supports&&x.supports.length ? "｜支援：["+x.supports.join("、")+"]" : ""}${x.resetSteps ? "\n   場復："+x.resetSteps : ""}`);
  });
  copyText(lines.join("\n"));
}
function copyRemixHostLine(uid) {
  const proj = getActiveProject();
  const x = (proj.items || []).find(i => i.uid === uid);
  if (!x) return;
  const ruleText = x.rules || x.steps || x.summary || x.briefRule || "尚未填寫";
  const parsedProps = typeof parsePropsList === "function" ? parsePropsList(x.props) : [];
  const vaultHints = parsedProps.map(pn => {
    const m = typeof matchPropInVault === "function" ? matchPropInVault(pn) : null;
    return m ? `${pn}（大倉：${m.location || "已建檔"}）` : `${pn}（需另備）`;
  });
  const lines = [
    `【${proj.name}｜#${x.spot||"?"} ${x.themeTitle || x.sourceName || "未命名"}】`,
    x.hostTitle ? `關主角色：${x.hostTitle}` : "",
    x.parkZone ? `場地位置：${x.parkZone}` : "",
    x.timeSlot ? `時段：${x.timeSlot}｜音控PPT：${x.avCue||"無"}` : "",
    x.escapeBranch ? `路線：${x.escapeBranch}｜答案：${x.escapeAnswer||"見檔案"}` : "",
    `人員：${x.host||"待定"}${x.cohost ? "／搭檔："+x.cohost : ""}`,
    x.script ? `\n台詞／主持稿：\n${x.script}` : "",
    `\n規則步驟：\n${ruleText}`,
    x.resetSteps ? `\n場復步驟：\n${x.resetSteps}` : "",
    x.notes ? `\n備註／避雷：${x.notes}` : "",
    `\n道具清單：${x.props || "無"}`,
    vaultHints.length ? `大倉位置比對：${vaultHints.join("、")}` : "",
    x.docLinks ? `參考資料：${x.docLinks}` : "",
    x.videoUrl ? `參考影片：${x.videoUrl}` : ""
  ].filter(Boolean);
  copyText(lines.join("\n"));
  showToast(`已複製「${x.themeTitle || "此關"}」LINE 關主單（含大倉道具位置）`);
}

// --- Master Detail & Add Master ---
function saveQuickExtras(id) {
  const patch = {
    hostTitle: document.getElementById("extraHostTitle").value.trim(),
    videoUrl: document.getElementById("extraVideoInput").value.trim(),
    script: document.getElementById("extraScriptInput").value.trim(),
    docLinks: document.getElementById("extraDocInput").value.trim()
  };
  const isCust = customGames.some(x => x.id === id);
  if (isCust) { Object.assign(customGames.find(x => x.id === id), patch); saveCustomGames(); }
  else { gameOverrides[id] = Object.assign({}, gameOverrides[id] || {}, patch); saveOverrides(); }
  rebuildGames(); openDetail(id); showToast("已更新母庫補充資料！");
}

function openDetail(id) {
  const g = GAMES.find(x => x.id === id);
  if (!g) return;
  const cd = getCooldown(g.history);
  const pureUrl = extractUrl(g.videoUrl);
  document.getElementById("detailModalBody").innerHTML = `
    <div class="modal-header">
      <div>
        <div style="font-size:12px;color:var(--muted);font-weight:700;">${esc(g.id)}・${esc((g.history || []).join("、") || "無紀錄")}</div>
        <h2>${esc(g.name)} ${g.isCustom ? '<span class="badge custom">✨ 自訂</span>' : ''}</h2>
        <div style="font-size:12.5px;color:var(--muted);margin-top:2px;">歷屆別名：${esc(g.aliases || "無")}</div>
      </div>
      <button class="close-btn" onclick="closeModal('detailModal')">×</button>
    </div>
    <div class="badges" style="margin-bottom:10px;">
      <span class="badge ${cd.cls}">${cd.label}</span>
      ${(g.eventTypes||[]).map(t => EVENT_TYPES[t] ? `<span class="badge ${EVENT_TYPES[t].cls}">${EVENT_TYPES[t].short}</span>` : "").join("")}
      <span class="badge">${esc(g.category)}</span>
      <span class="badge">${esc(g.mode)}</span>
      ${g.water ? '<span class="badge water">💧用水</span>' : '<span class="badge">無水</span>'}
      <span class="badge ${prepClass(g.prep)}">準備：${esc(g.prep)}</span>
    </div>
    <div style="font-size:13px;color:var(--muted);margin-bottom:8px;">
      <strong>場地：</strong>${esc(g.venue)}｜<strong>時長：</strong>${g.duration}分｜<strong>人力：</strong>${g.hosts}人<br/>
      <strong>賽制：</strong>${esc(g.format)}${g.hostTitle ? `｜<strong>常用關主名詞：</strong>${esc(g.hostTitle)}` : ""}
    </div>
    ${pureUrl ? `<div style="margin:8px 0;"><a class="btn btn-video" style="display:inline-block;width:100%;" href="${esc(safeHref(pureUrl))}" target="_blank" rel="noopener noreferrer">🎬 開啟參考示範影片</a></div>` : ""}
    ${g.script ? `<div class="sec-title">🎭 角色／主持台詞</div><div class="script-box">${esc(g.script)}</div>` : ""}
    <div class="sec-title">標準執行步驟</div>
    <div class="rules-box">${esc(g.rules || "尚未填寫")}</div>
    ${g.escapeAnswer ? `<div class="sec-title">🔑 密室答案與場復</div><div class="rules-box">答案：${esc(g.escapeAnswer)}\n場復：${esc(g.resetSteps||"無")}</div>` : ""}
    <div class="sec-title">進階變體與避雷筆記</div>
    <div class="warn-box">${esc(g.notes || "無")}</div>
    <div class="sec-title">道具清單</div>
    <div style="font-size:13.5px;">${esc(g.props || "無")}</div>
    ${g.docLinks ? `<div style="font-size:12.5px;color:var(--primary);margin-top:4px;"><strong>📂 相關資料／檔案：</strong>${esc(g.docLinks)}</div>` : ""}
    <details style="margin-top:12px;background:var(--bg);padding:8px 10px;border-radius:10px;border:1px solid var(--border);">
      <summary style="font-size:12.5px;font-weight:700;color:var(--primary);cursor:pointer;">🎬 補充關主名詞 ／ 台詞 ／ 影片 ／ 資料連結</summary>
      <div style="margin-top:8px;">
        <div class="form-field" style="margin-bottom:6px;"><label>常用關主名詞</label><input id="extraHostTitle" type="text" value="${esc(g.hostTitle || "")}" /></div>
        <div class="form-field" style="margin-bottom:6px;"><label>YouTube 參考影片</label><input id="extraVideoInput" type="text" value="${esc(g.videoUrl || "")}" /></div>
        <div class="form-field" style="margin-bottom:6px;"><label>參考檔案／密室資料連結</label><input id="extraDocInput" type="text" value="${esc(g.docLinks || "")}" /></div>
        <div class="form-field" style="margin-bottom:8px;"><label>RPG／主持台詞</label><textarea id="extraScriptInput" style="min-height:54px;">${esc(g.script || "")}</textarea></div>
        <button class="btn btn-primary" style="width:100%;" onclick="saveQuickExtras('${escJs(g.id)}')">儲存補充資料</button>
      </div>
    </details>
    ${typeof buildArchiveAppearanceStripHtml === "function" ? buildArchiveAppearanceStripHtml(g, true) : ""}
    ${renderSimilarGamesHtml(g)}
    ${buildRetroDetailBoxHtml(g)}
    <div class="card-actions" style="margin-top:14px;">
      <button class="btn btn-outline" onclick="copyHostBrief('${escJs(g.id)}')">📋 複製母庫說明</button>
      <button class="btn btn-primary" onclick="closeModal('detailModal');forkGameToPlan('${escJs(g.id)}');">🔀 改編進本屆企劃</button>
    </div>
    ${g.isCustom ? `<div class="card-actions" style="margin-top:8px;"><button class="btn btn-outline" onclick="closeModal('detailModal');openGameForm('${escJs(g.id)}');">✏️ 編輯母庫</button><button class="btn btn-danger" onclick="deleteCustomGame('${escJs(g.id)}')">🗑️ 刪除</button></div>` : ""}
  `;
  document.getElementById("detailModal").classList.add("open");
}

function copyHostBrief(id) {
  const g = GAMES.find(x => x.id === id); if (!g) return;
  const lines = [`【${g.id} ${g.name}】`, `類型：${g.category}｜賽制：${g.mode}｜場地：${g.venue}`, "", `▶ 步驟：\n${g.rules}`, "", `⚠️ 避雷：${g.notes}`, `🎒 道具：${g.props}`];
  if (g.script) lines.push("", `🎭 台詞：${g.script}`);
  if (g.videoUrl) lines.push(`🎬 影片：${g.videoUrl}`);
  copyText(lines.join("\n"));
}

function toggleFormPropChip(tag) {
  const input = document.getElementById("fgPropTags");
  const cur = parsePropTags(input.value);
  const idx = cur.indexOf(tag);
  if (idx >= 0) cur.splice(idx, 1); else cur.push(tag);
  input.value = cur.join(", ");
  document.querySelectorAll("#formPropChips .prop-mini").forEach(btn => btn.classList.toggle("active", cur.includes(btn.dataset.tag)));
}

function openGameForm(editId) {
  const editing = editId ? customGames.find(x => x.id === editId) : null;
  const targetHub = editing ? getHubOfGame(editing) : activeHub;
  const hmForm = HUB_META[targetHub] || HUB_META.outdoor;
  const defId = editing ? editing.id : getNextGameId(targetHub);
  const topProps = getPropStats().slice(0, 15).map(x => x[0]);
  const curTags = editing ? (editing.propTags || []) : [];
  const curEvs = editing ? (editing.eventTypes || hmForm.eventTypes) : hmForm.eventTypes;

  document.getElementById("formModalBody").innerHTML = `
    <div class="modal-header">
      <div><h2>${editing ? "編輯自訂母庫" : "＋ 新增常駐母庫項目"}</h2><div style="font-size:12px;color:var(--muted);">可收錄嘉年華關卡、HOORAY RPG、BIG DAY 主持小遊戲或密室逃脫謎題</div></div>
      <button class="close-btn" onclick="closeModal('formModal')">×</button>
    </div>
    <form onsubmit="submitGameForm(event, '${editing ? esc(editing.id) : ""}')">
      <div class="form-field">
        <label>適用年度活動（可複選）</label>
        <div class="support-tags" id="fgEvTags">
          ${Object.entries(EVENT_TYPES).map(([k, v]) => `<button type="button" class="sup-tag ${curEvs.includes(k) ? "active" : ""}" data-ev="${k}" onclick="this.classList.toggle('active')">${v.label}</button>`).join("")}
        </div>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>編號</label><input id="fgId" type="text" value="${esc(defId)}" ${editing ? "readonly" : ""} required /></div>
        <div class="form-field"><label>標準名稱 <span class="req">*</span></label><input id="fgName" type="text" value="${esc(editing ? editing.name : "")}" required /></div>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>歷屆別名／關主名詞</label><input id="fgAliases" type="text" value="${esc(editing ? editing.aliases : "")}" /></div>
        <div class="form-field"><label>歷屆使用紀錄</label><input id="fgHistory" type="text" value="${esc(editing ? (editing.history || []).join("、") : "2026新增")}" /></div>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>類型</label><select id="fgCat">${hmForm.cats.map(c => `<option ${editing && editing.category === c ? "selected" : ""}>${c}</option>`).join("")}</select></div>
        <div class="form-field"><label>賽制</label><select id="fgMode">${["雙隊PK","單隊闖關","單雙隊皆可","三隊PK"].map(m => `<option ${editing && editing.mode === m ? "selected" : ""}>${m}</option>`).join("")}</select></div>
        <div class="form-field"><label>是否用水</label><select id="fgWater"><option value="no" ${!editing || !editing.water ? "selected" : ""}>無水</option><option value="yes" ${editing && editing.water ? "selected" : ""}>用水</option></select></div>
        <div class="form-field"><label>準備難度</label><select id="fgPrep">${[{v:"🟢 低",l:"低"},{v:"🟡 中",l:"中"},{v:"🔴 高",l:"高"}].map(p => `<option value="${p.v}" ${editing && editing.prep === p.v ? "selected" : ""}>${p.l}</option>`).join("")}</select></div>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>場地需求</label><input id="fgVenue" type="text" value="${esc(editing ? editing.venue : "室內外皆可")}" /></div>
        <div class="form-field"><label>預估時長(分)</label><input id="fgDuration" type="number" min="1" max="90" value="${editing ? editing.duration : 5}" /></div>
        <div class="form-field"><label>建議人力</label><input id="fgHosts" type="number" min="1" max="20" value="${editing ? editing.hosts : 2}" /></div>
      </div>
      <div class="form-field"><label>一句話玩法／重點 <span class="req">*</span></label><input id="fgSummary" type="text" value="${esc(editing ? editing.summary : "")}" required /></div>
      <div class="form-field"><label>標準步驟／解謎流程</label><textarea id="fgRules">${esc(editing ? editing.rules : "")}</textarea></div>
      <div class="form-field"><label>🎭 主持台詞／RPG 劇情台詞（選填）</label><textarea id="fgScript" style="min-height:52px;">${esc(editing ? (editing.script || "") : "")}</textarea></div>
      <div class="form-field"><label>⚠️ 避雷筆記</label><textarea id="fgNotes" style="min-height:52px;">${esc(editing ? editing.notes : "無")}</textarea></div>
      <div class="form-field"><label>🎒 道具清單</label><input id="fgProps" type="text" value="${esc(editing ? editing.props : "無")}" /></div>
      <div class="form-field">
        <label>常備道具標籤（可點快選）</label>
        <input id="fgPropTags" type="text" value="${esc(curTags.join(", "))}" />
        <div class="prop-chip-row" id="formPropChips">${topProps.map(t => `<button type="button" class="prop-mini ${curTags.includes(t) ? "active" : ""}" data-tag="${esc(t)}" onclick="toggleFormPropChip('${escJs(t)}')">${esc(t)}</button>`).join("")}</div>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>🔐 密室答案／密碼（選填）</label><input id="fgEscAns" type="text" value="${esc(editing ? (editing.escapeAnswer || "") : "")}" /></div>
        <div class="form-field"><label>📂 資料／檔案連結（選填）</label><input id="fgDoc" type="text" value="${esc(editing ? (editing.docLinks || "") : "")}" /></div>
      </div>
      <div class="card-actions" style="margin-top:12px;">
        <button type="button" class="btn btn-outline" onclick="closeModal('formModal')">取消</button>
        <button type="submit" class="btn btn-primary">${editing ? "💾 儲存" : "✓ 新增進母庫"}</button>
      </div>
    </form>
  `;
  document.getElementById("formModal").classList.add("open");
}

function submitGameForm(ev, editId) {
  ev.preventDefault();
  const idVal = document.getElementById("fgId").value.trim().toUpperCase();
  const nameVal = document.getElementById("fgName").value.trim();
  const summaryVal = document.getElementById("fgSummary").value.trim();
  if (!idVal || !nameVal || !summaryVal) return;
  if (!editId && GAMES.some(g => g.id.toUpperCase() === idVal)) { showToast(`編號 ${idVal} 已存在`); return; }
  const evTypes = Array.from(document.querySelectorAll("#fgEvTags .sup-tag.active")).map(b => b.dataset.ev);
  const histStr = document.getElementById("fgHistory").value.trim();
  const obj = {
    id: idVal, hub: (evTypes.length === 1 && evTypes[0] === "bigday") ? "bigday" : ((evTypes.length === 1 && evTypes[0] === "escape") ? "escape" : activeHub), name: nameVal, aliases: document.getElementById("fgAliases").value.trim() || nameVal,
    category: document.getElementById("fgCat").value, mode: document.getElementById("fgMode").value,
    water: document.getElementById("fgWater").value === "yes", venue: document.getElementById("fgVenue").value.trim() || "室內外皆可",
    duration: Math.max(1, parseInt(document.getElementById("fgDuration").value, 10) || 5),
    format: "三戰兩勝", hosts: Math.max(1, parseInt(document.getElementById("fgHosts").value, 10) || 2),
    prep: document.getElementById("fgPrep").value, summary: summaryVal,
    rules: document.getElementById("fgRules").value.trim() || summaryVal,
    notes: document.getElementById("fgNotes").value.trim() || "無",
    props: document.getElementById("fgProps").value.trim() || "無",
    propTags: parsePropTags(document.getElementById("fgPropTags").value),
    craft: "無", history: histStr ? histStr.split(/[、,，]/).map(x => x.trim()).filter(Boolean) : ["新增"],
    mechanics: ["綜合互動"], eventTypes: evTypes.length ? evTypes : ["carnival"],
    script: document.getElementById("fgScript").value.trim(),
    escapeAnswer: document.getElementById("fgEscAns").value.trim(),
    docLinks: document.getElementById("fgDoc").value.trim(),
    hostTitle: "", videoUrl: "", escapeBranch: "", resetSteps: "", isCustom: true
  };
  if (editId) { const idx = customGames.findIndex(x => x.id === editId); if (idx >= 0) customGames[idx] = obj; showToast(`已更新 ${obj.id}`); }
  else { customGames.push(obj); showToast(`已新增進母庫 ${obj.id}！`); }
  saveCustomGames(); rebuildGames(); closeModal("formModal");
}

async function deleteCustomGame(id) {
  if (!await uiConfirm(`確定刪除自訂母庫 ${id}？`)) return;
  customGames = customGames.filter(x => x.id !== id);
  saveCustomGames(); rebuildGames(); closeModal("detailModal");
}

// --- Sync ---
function exportFullCSV() {
  const rows = [CSV_COLUMNS.map(csvCell).join(",")];
  GAMES.forEach(g => {
    rows.push([
      g.id, g.name, g.aliases, g.category, g.mode, g.water ? "💧用水" : "無水",
      g.venue, g.duration, g.format, g.hosts, g.prep, g.summary, g.rules, g.notes, g.props,
      (g.propTags && g.propTags.length) ? g.propTags.join(", ") : "無",
      g.craft, (g.history || []).join("、")
    ].map(csvCell).join(","));
  });
  downloadBlob("\uFEFF" + rows.join("\r\n"), `活動組母庫資料庫_最新${GAMES.length}款.csv`, "text/csv;charset=utf-8");
  showToast(`已匯出母庫 ${GAMES.length} 款 CSV！`);
}

const APP_STORAGE_SCHEMA_KEY = "activity_schema_version";
const APP_STORAGE_SCHEMA_VER = 90;
const LEGACY_PRUNE_KEYS = [
  "activity_projects_v3", "activity_projects_v9",
  "activity_vault_dacang_v2", "activity_vault_dacang_v3",
  "activity_outdoor_3cat_v2", "activity_outdoor_3fixed_v1", "activity_outdoor_cleanup_v1",
  "activity_bigday_2cat_v1", "activity_bd_esc_fixed_slots_v1", "activity_archives_hub_v1"
];

function runStorageMigration() {
  let pruned = 0;
  try {
    const curVer = parseInt(safeGet(APP_STORAGE_SCHEMA_KEY) || "0", 10) || 0;
    if (curVer < APP_STORAGE_SCHEMA_VER) {
      LEGACY_PRUNE_KEYS.forEach(k => {
        if (safeGet(k) !== null) {
          safeRemove(k);
          pruned++;
        }
      });
      safeSet(APP_STORAGE_SCHEMA_KEY, String(APP_STORAGE_SCHEMA_VER));
    }
  } catch (e) { console.warn("Storage migration skipped:", e); }
  return pruned;
}

function buildTeamBackupPayload() {
  const nowIso = new Date().toISOString();
  return {
    version: 5,
    schemaVersion: APP_STORAGE_SCHEMA_VER,
    exportedAt: nowIso,
    customGames,
    gameOverrides,
    projects,
    activeProjectId,
    propVault: typeof propVault !== "undefined" ? propVault : [],
    propTrip: typeof propTrip !== "undefined" ? propTrip : { eventName: "", mode: "pick", returnFilter: "all", items: [] },
    customArchives: typeof loadCustomArchives === "function" ? loadCustomArchives() : [],
    archivePatches: typeof loadArchivePatches === "function" ? loadArchivePatches() : {},
    calendarEvents: typeof calendarEvents !== "undefined" ? calendarEvents : [],
    meetingArchive: typeof meetingArchive !== "undefined" ? meetingArchive : [],
    packingLists: typeof packingLists !== "undefined" ? packingLists : {},
    escapeOpsData: typeof escapeOpsData !== "undefined" ? escapeOpsData : {},
    projectBudgets: typeof projectBudgets !== "undefined" ? projectBudgets : {},
    customOpsSets: typeof customOpsSets !== "undefined" ? customOpsSets : null,
    teamRoster: typeof teamRoster !== "undefined" ? teamRoster : [],
    rosterSiteBaseUrl: typeof rosterSiteBaseUrl !== "undefined" ? rosterSiteBaseUrl : "",
    opsChecked
  };
}

function exportTeamJSON() {
  const payload = buildTeamBackupPayload();
  const stamp = payload.exportedAt.slice(0, 10);
  downloadBlob(JSON.stringify(payload, null, 2), `活動組資料庫備份_${stamp}_${projects.length}專案.json`, "application/json;charset=utf-8");
  safeSet("activity_last_backup_at", payload.exportedAt);
  safeSet("activity_edits_since_backup", "0");
  updateBackupReminderUI();
  if (document.getElementById("syncModal")?.classList.contains("open")) openSyncModal();
  showToast("已匯出完整備份 JSON（含母庫、各館專案、道具倉庫與出庫清單、歷屆封存、行事曆與會議記錄）！");
}

const CLOUD_SYNC_CFG_KEY = "activity_cloud_sync_cfg_v1";
function loadCloudSyncCfg() {
  try {
    const raw = safeGet(CLOUD_SYNC_CFG_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === "object") {
        return { url: "", anonKey: "", roomId: "cl-activity-team", teamSecret: "", lastSyncAt: "", lastUpdatedBy: "", ...parsed };
      }
    }
  } catch (e) { console.warn("[activity-db]", e); }
  return { url: "", anonKey: "", roomId: "cl-activity-team", teamSecret: "", lastSyncAt: "", lastUpdatedBy: "" };
}
function saveCloudSyncCfg(cfg) {
  safeSet(CLOUD_SYNC_CFG_KEY, JSON.stringify(cfg));
}
function saveCloudSyncCfgFromUI() {
  const cur = loadCloudSyncCfg();
  let rawUrl = (document.getElementById("cloudSyncUrl")?.value || "").trim();
  const mdMatch = rawUrl.match(/\((https?:\/\/[^)\s]+)\)/);
  if (mdMatch) rawUrl = mdMatch[1];
  const url = rawUrl.replace(/\/+$/, "");
  const anonKey = (document.getElementById("cloudSyncKey")?.value || "").trim();
  const roomId = (document.getElementById("cloudSyncRoom")?.value || "").trim() || "cl-activity-team";
  const teamSecret = (document.getElementById("cloudSyncSecret")?.value || "").trim();
  saveCloudSyncCfg({ ...cur, url, anonKey, roomId, teamSecret });
  if (document.getElementById("syncModal")?.classList.contains("open")) openSyncModal();
  showToast("已儲存 Supabase 雲端同步設定（僅存於本機瀏覽器）");
}
function copySupabaseSetupSql() {
  const sql = `create table if not exists public.activity_team_state (
  room_id text primary key,
  payload jsonb not null,
  updated_by text default '',
  updated_at timestamptz not null default now()
);
alter table public.activity_team_state enable row level security;
-- 基本團隊共用策略（如需更高資安，可改用下方 x-team-secret 策略）
create policy "activity_team_rw" on public.activity_team_state
  for all using (true) with check (true);

-- 【選配強化版 RLS】取消註解並把 YOUR_SECRET 換成團隊密語，同時在前端填入「團隊通關密語」：
-- drop policy if exists "activity_team_rw" on public.activity_team_state;
-- create policy "activity_team_secret_rw" on public.activity_team_state
--   for all
--   using ((current_setting('request.headers', true)::json ->> 'x-team-secret') = 'YOUR_SECRET')
--   with check ((current_setting('request.headers', true)::json ->> 'x-team-secret') = 'YOUR_SECRET');`;
  copyText(sql);
  showToast("已複製 Supabase 建表 SQL（含選配通關密語 RLS），貼到 SQL Editor 執行即可！");
}
function buildSupabaseHeaders(anonKey, extra, teamSecret) {
  const headers = { "apikey": anonKey, ...(extra || {}) };
  if (!String(anonKey || "").startsWith("sb_publishable_")) {
    headers["Authorization"] = `Bearer ${anonKey}`;
  }
  if (teamSecret) {
    headers["x-team-secret"] = teamSecret;
  }
  return headers;
}
let _cloudSyncBusy = false;
function setCloudSyncButtonsBusy(busy, activeBtnId, loadingText) {
  const ids = ["btnCloudPush", "btnCloudPullMerge", "btnCloudPullReplace"];
  ids.forEach(id => {
    const el = document.getElementById(id);
    if (!el) return;
    if (busy) {
      if (!el.dataset.origHtml) el.dataset.origHtml = el.innerHTML;
      el.disabled = true;
      el.classList.add("is-loading");
      if (id === activeBtnId && loadingText) el.textContent = loadingText;
    } else {
      el.disabled = false;
      el.classList.remove("is-loading");
      if (el.dataset.origHtml) {
        el.innerHTML = el.dataset.origHtml;
        delete el.dataset.origHtml;
      }
    }
  });
}
function setCloudUpdateBadge(hasUpdate, meta) {
  const btn = document.getElementById("btnOpenSync");
  if (!btn) return;
  btn.classList.toggle("has-update", !!hasUpdate);
  if (hasUpdate && meta) {
    const t = meta.updated_at ? meta.updated_at.slice(0, 16).replace("T", " ") : "";
    const by = meta.updated_by || "隊友";
    btn.title = `雲端有新更新（${by} 於 ${t}），建議點此先拉取合併`;
  } else {
    btn.title = "雲端同步、離線備份與人員權限";
  }
}
async function fetchCloudMeta(cfg) {
  const room = encodeURIComponent(cfg.roomId || "cl-activity-team");
  const url = `${cfg.url}/rest/v1/activity_team_state?room_id=eq.${room}&select=updated_at,updated_by`;
  const res = await fetchWithTimeout(url, { headers: buildSupabaseHeaders(cfg.anonKey, {}, cfg.teamSecret) }, 10000);
  if (!res.ok) return null;
  const rows = await res.json();
  return Array.isArray(rows) && rows.length ? rows[0] : null;
}
async function checkCloudUpdateBadge() {
  const cfg = loadCloudSyncCfg();
  if (!cfg.url || !cfg.anonKey || typeof fetch !== "function") return;
  try {
    const remote = await fetchCloudMeta(cfg);
    if (!remote || !remote.updated_at) return;
    const remoteMs = new Date(remote.updated_at).getTime();
    const localMs = cfg.lastSyncAt ? new Date(cfg.lastSyncAt).getTime() : 0;
    if (!isNaN(remoteMs) && remoteMs > localMs + 2000) {
      setCloudUpdateBadge(true, remote);
      showToast(`☁️ 雲端有隊友新更新（${remote.updated_by || "同工"}），可點左側「雲端同步」拉取合併`);
    } else {
      setCloudUpdateBadge(false);
    }
  } catch (e) {
    console.warn("[activity-db] cloud update check skipped:", e);
  }
}
async function cloudPushSnapshot() {
  if (_cloudSyncBusy) return;
  const cfg = loadCloudSyncCfg();
  if (!cfg.url || !cfg.anonKey) {
    showToast("請先填寫並儲存 Supabase Project URL 與 Publishable Key");
    return;
  }
  _cloudSyncBusy = true;
  setCloudSyncButtonsBusy(true, "btnCloudPush", "⏳ 上傳中...");
  const actor = (typeof activeAccessSession !== "undefined" && activeAccessSession && activeAccessSession.name) ? activeAccessSession.name : "活動組同工";
  const payload = buildTeamBackupPayload();
  const endpoint = `${cfg.url}/rest/v1/activity_team_state?on_conflict=room_id`;
  try {
    // v97 Optimistic Locking: check if cloud has a newer snapshot before overwriting
    const remote = await fetchCloudMeta(cfg);
    if (remote && remote.updated_at) {
      const remoteMs = new Date(remote.updated_at).getTime();
      const localMs = cfg.lastSyncAt ? new Date(cfg.lastSyncAt).getTime() : 0;
      if (!isNaN(remoteMs) && remoteMs > localMs + 2000) {
        const rTime = remote.updated_at.slice(0, 16).replace("T", " ");
        const rBy = remote.updated_by || "隊友";
        const force = await uiConfirm(`⚠️ 偵測到雲端已有較新資料（由「${rBy}」於 ${rTime} 更新）。\n\n直接上傳會覆蓋對方剛更新的內容！建議先按「取消」，再點「雲端拉取合併」。\n\n確定要強制覆蓋雲端嗎？`);
        if (!force) {
          setCloudUpdateBadge(true, remote);
          showToast("已取消上傳，建議先點「雲端拉取合併」");
          return;
        }
      }
    }
    showToast("正在上傳最新狀態至 Supabase 雲端...");
    const headers = buildSupabaseHeaders(cfg.anonKey, {
      "Content-Type": "application/json",
      "Prefer": "resolution=merge-duplicates,return=representation"
    }, cfg.teamSecret);
    const res = await fetchWithTimeout(endpoint, {
      method: "POST",
      headers,
      body: JSON.stringify({
        room_id: cfg.roomId || "cl-activity-team",
        payload,
        updated_by: actor,
        updated_at: payload.exportedAt
      })
    }, 12000);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    saveCloudSyncCfg({ ...cfg, lastSyncAt: payload.exportedAt, lastUpdatedBy: actor });
    safeSet("activity_last_backup_at", payload.exportedAt);
    safeSet("activity_edits_since_backup", "0");
    setCloudUpdateBadge(false);
    updateBackupReminderUI();
    if (document.getElementById("syncModal")?.classList.contains("open")) openSyncModal();
    showToast(`已成功上傳雲端（更新者：${actor}）！`);
  } catch (err) {
    console.warn("Cloud push failed:", err);
    showToast(`雲端上傳失敗：${err.message || err}`);
  } finally {
    _cloudSyncBusy = false;
    setCloudSyncButtonsBusy(false);
  }
}
async function cloudPullSnapshot(mode) {
  if (_cloudSyncBusy) return;
  const cfg = loadCloudSyncCfg();
  if (!cfg.url || !cfg.anonKey) {
    showToast("請先填寫並儲存 Supabase Project URL 與 Publishable Key");
    return;
  }
  _cloudSyncBusy = true;
  const activeId = mode === "replace" ? "btnCloudPullReplace" : "btnCloudPullMerge";
  setCloudSyncButtonsBusy(true, activeId, "⏳ 拉取中...");
  const room = encodeURIComponent(cfg.roomId || "cl-activity-team");
  const endpoint = `${cfg.url}/rest/v1/activity_team_state?room_id=eq.${room}&select=room_id,payload,updated_at,updated_by`;
  try {
    showToast("正在從 Supabase 雲端拉取最新資料...");
    const headers = buildSupabaseHeaders(cfg.anonKey, {}, cfg.teamSecret);
    const res = await fetchWithTimeout(endpoint, { headers }, 12000);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const rows = await res.json();
    if (!Array.isArray(rows) || !rows.length || !rows[0].payload) {
      showToast("雲端房號目前尚無資料，請先由主控電腦點「上傳至雲端」");
      return;
    }
    const row = rows[0];
    saveCloudSyncCfg({ ...cfg, lastSyncAt: row.updated_at || new Date().toISOString(), lastUpdatedBy: row.updated_by || "" });
    setCloudUpdateBadge(false);
    await applyTeamJsonObject(row.payload, mode || "merge");
  } catch (err) {
    console.warn("Cloud pull failed:", err);
    showToast(`雲端拉取失敗：${err.message || err}`);
  } finally {
    _cloudSyncBusy = false;
    setCloudSyncButtonsBusy(false);
  }
}

function smartMergeTeamData(data, mode) {
  if (mode === "replace") {
    if (Array.isArray(data.customGames)) customGames = data.customGames;
    if (data.gameOverrides && typeof data.gameOverrides === "object") gameOverrides = data.gameOverrides;
    if (Array.isArray(data.projects) && data.projects.length) projects = data.projects;
    if (data.activeProjectId) activeProjectId = data.activeProjectId;
    if (Array.isArray(data.propVault) && typeof propVault !== "undefined") { propVault = data.propVault; if (typeof savePropVault === "function") savePropVault(); }
    if (data.propTrip && typeof data.propTrip === "object" && Array.isArray(data.propTrip.items) && typeof propTrip !== "undefined") { propTrip = { eventName: "", mode: "pick", returnFilter: "all", ...data.propTrip }; if (typeof savePropTrip === "function") savePropTrip(); }
    if (Array.isArray(data.customArchives) && typeof saveCustomArchives === "function") { saveCustomArchives(data.customArchives); }
    if (data.archivePatches && typeof data.archivePatches === "object" && typeof saveArchivePatches === "function") { saveArchivePatches(data.archivePatches); }
    if (Array.isArray(data.calendarEvents) && typeof calendarEvents !== "undefined") { calendarEvents = data.calendarEvents; if (typeof saveCalendar === "function") saveCalendar(); }
    if (Array.isArray(data.meetingArchive) && typeof meetingArchive !== "undefined") { meetingArchive = data.meetingArchive; if (typeof saveMeetingArchive === "function") saveMeetingArchive(); }
    if (data.packingLists && typeof data.packingLists === "object" && typeof packingLists !== "undefined") { packingLists = data.packingLists; savePackingLists(); }
    if (data.escapeOpsData && typeof data.escapeOpsData === "object" && typeof escapeOpsData !== "undefined") { escapeOpsData = data.escapeOpsData; saveEscapeOpsData(); }
    if (data.projectBudgets && typeof data.projectBudgets === "object" && typeof projectBudgets !== "undefined") { projectBudgets = data.projectBudgets; saveProjectBudgets(); }
    if (Array.isArray(data.teamRoster) && typeof teamRoster !== "undefined") { teamRoster = data.teamRoster; saveTeamRoster(); syncTeamRosterUI(); }
    if (typeof data.rosterSiteBaseUrl === "string" && data.rosterSiteBaseUrl) { rosterSiteBaseUrl = data.rosterSiteBaseUrl; safeSet("activity_roster_site_url_v1", rosterSiteBaseUrl); }
    if (data.customOpsSets && typeof data.customOpsSets === "object") { customOpsSets = data.customOpsSets; saveCustomOpsSets(); }
    if (data.opsChecked && typeof data.opsChecked === "object") { opsChecked = data.opsChecked; safeSet("activity_ops_checked_v3", JSON.stringify(opsChecked)); }
    saveOverrides(); saveCustomGames(); saveProjects(); rebuildGames();
    return { mergedProjs: projects.length, newGames: customGames.length, newProps: (data.propVault || []).length, newCal: (data.calendarEvents || []).length };
  }

  let newGames = 0, mergedProjs = 0, newProps = 0, newCal = 0;
  // 1. Merge customGames by id or exact name
  const gArr = Array.isArray(data) ? data : (Array.isArray(data.customGames) ? data.customGames : []);
  gArr.forEach(item => {
    if (!item || !item.name) return;
    const dupByName = GAMES.some(g => g.name === item.name && getHubOfGame(g) === (item.hub || "outdoor"));
    if (dupByName) return;
    const existId = GAMES.some(g => g.id === item.id);
    const obj = Object.assign({ id: existId || !item.id ? getNextGameId(item.hub || "outdoor") : item.id, mechanics: ["綜合互動"], eventTypes: ["carnival"] }, item, { isCustom: true });
    customGames.push(obj); GAMES.push(obj); newGames++;
  });
  if (!Array.isArray(data) && data.gameOverrides) { Object.assign(gameOverrides, data.gameOverrides); saveOverrides(); }

  // 2. Smart merge projects: if same project id exists, merge new items (by uid) & meetings (by id) without overwriting existing ones!
  if (!Array.isArray(data) && Array.isArray(data.projects)) {
    data.projects.forEach(p => {
      if (!p || !p.name) return;
      const cur = projects.find(x => x.id === p.id);
      if (cur) {
        const curUids = new Set((cur.items || []).map(i => i.uid));
        let addedItems = 0;
        (p.items || []).forEach(it => {
          if (it && it.uid && !curUids.has(it.uid)) { cur.items.push(it); addedItems++; }
        });
        if (Array.isArray(p.meetings)) {
          if (!Array.isArray(cur.meetings)) cur.meetings = [];
          const mIds = new Set(cur.meetings.map(m => m.id));
          p.meetings.forEach(m => { if (m && m.id && !mIds.has(m.id)) cur.meetings.push(m); });
        }
        if (addedItems > 0) mergedProjs++;
      } else {
        projects.push(p);
        mergedProjs++;
      }
    });
  }

  // 3. Smart merge propVault by name
  if (!Array.isArray(data) && Array.isArray(data.propVault) && typeof propVault !== "undefined") {
    const existingNames = new Set(propVault.map(x => String(x.name || "").trim().toLowerCase()));
    data.propVault.forEach(pv => {
      const k = String(pv && pv.name || "").trim().toLowerCase();
      if (k && !existingNames.has(k)) { propVault.push(pv); existingNames.add(k); newProps++; }
    });
    if (typeof savePropVault === "function") savePropVault();
  }

  // 4. Smart merge calendarEvents by id
  if (!Array.isArray(data) && Array.isArray(data.calendarEvents) && typeof calendarEvents !== "undefined") {
    const cIds = new Set(calendarEvents.map(x => x.id));
    data.calendarEvents.forEach(ce => {
      if (ce && ce.id && !cIds.has(ce.id)) { calendarEvents.push(ce); cIds.add(ce.id); newCal++; }
    });
    if (typeof saveCalendar === "function") saveCalendar();
  }

  // 5. Smart merge meetingArchive by id
  let newMeetings = 0;
  if (!Array.isArray(data) && Array.isArray(data.meetingArchive) && typeof meetingArchive !== "undefined") {
    const mIds = new Set(meetingArchive.map(x => x.id));
    data.meetingArchive.forEach(ma => {
      if (ma && ma.id && !mIds.has(ma.id)) { meetingArchive.push(ma); mIds.add(ma.id); newMeetings++; }
    });
    if (typeof saveMeetingArchive === "function") saveMeetingArchive();
  }

  // 6. Smart merge propTrip items by vaultId or (name + location)
  if (!Array.isArray(data) && data.propTrip && typeof data.propTrip === "object" && Array.isArray(data.propTrip.items) && typeof propTrip !== "undefined") {
    if (!propTrip.eventName && data.propTrip.eventName) propTrip.eventName = data.propTrip.eventName;
    const existTripKeys = new Set(propTrip.items.map(t => t.vaultId ? `vid:${t.vaultId}` : `nl:${(t.name||"").trim()}|${(t.location||"").trim()}`));
    data.propTrip.items.forEach(t => {
      if (!t || !t.name) return;
      const k = t.vaultId ? `vid:${t.vaultId}` : `nl:${(t.name||"").trim()}|${(t.location||"").trim()}`;
      if (!existTripKeys.has(k)) { propTrip.items.push(t); existTripKeys.add(k); }
    });
    if (typeof savePropTrip === "function") savePropTrip();
  }

  // 7. Smart merge customArchives by id
  if (!Array.isArray(data) && Array.isArray(data.customArchives) && typeof loadCustomArchives === "function" && typeof saveCustomArchives === "function") {
    const curArcs = loadCustomArchives();
    const arcIds = new Set(curArcs.map(a => a.id));
    let arcChanged = false;
    data.customArchives.forEach(a => {
      if (a && a.id && !arcIds.has(a.id)) { curArcs.push(a); arcIds.add(a.id); arcChanged = true; }
    });
    if (arcChanged) saveCustomArchives(curArcs);
  }

  // 8. Smart merge archivePatches per event id
  if (!Array.isArray(data) && data.archivePatches && typeof data.archivePatches === "object" && typeof loadArchivePatches === "function" && typeof saveArchivePatches === "function") {
    const curPatches = loadArchivePatches();
    let patchChanged = false;
    Object.keys(data.archivePatches).forEach(evId => {
      const inc = data.archivePatches[evId];
      if (!inc || typeof inc !== "object") return;
      if (!curPatches[evId]) {
        curPatches[evId] = inc;
        patchChanged = true;
      } else {
        const dst = curPatches[evId];
        if (!dst.driveUrl && inc.driveUrl) { dst.driveUrl = inc.driveUrl; patchChanged = true; }
        if (!dst.sourceFile && inc.sourceFile) { dst.sourceFile = inc.sourceFile; patchChanged = true; }
        if (!dst.theme && inc.theme) { dst.theme = inc.theme; patchChanged = true; }
        if (Array.isArray(inc.extraItems) && inc.extraItems.length) {
          if (!Array.isArray(dst.extraItems)) dst.extraItems = [];
          const keys = new Set(dst.extraItems.map(x => typeof normGameKey === "function" ? normGameKey(x.themeTitle || x.sourceName) : String(x.themeTitle || x.sourceName || "")));
          inc.extraItems.forEach(ext => {
            const k = typeof normGameKey === "function" ? normGameKey(ext.themeTitle || ext.sourceName) : String(ext.themeTitle || ext.sourceName || "");
            if (k && !keys.has(k)) { dst.extraItems.push(ext); keys.add(k); patchChanged = true; }
          });
        }
      }
    });
    if (patchChanged) saveArchivePatches(curPatches);
  }

  if (!Array.isArray(data) && data.packingLists && typeof data.packingLists === "object" && typeof packingLists !== "undefined") { Object.assign(packingLists, data.packingLists); savePackingLists(); }
  if (!Array.isArray(data) && data.escapeOpsData && typeof data.escapeOpsData === "object" && typeof escapeOpsData !== "undefined") { Object.assign(escapeOpsData, data.escapeOpsData); saveEscapeOpsData(); }
  if (!Array.isArray(data) && data.projectBudgets && typeof data.projectBudgets === "object" && typeof projectBudgets !== "undefined") { Object.assign(projectBudgets, data.projectBudgets); saveProjectBudgets(); }
  if (!Array.isArray(data) && data.customOpsSets && typeof data.customOpsSets === "object") { customOpsSets = data.customOpsSets; saveCustomOpsSets(); }

  saveCustomGames(); saveProjects(); rebuildGames();
  return { mergedProjs, newGames, newProps, newCal, newMeetings };
}

let _pendingSyncImportMode = "merge";
function triggerTeamJsonImport(mode) {
  _pendingSyncImportMode = mode || "merge";
  const inp = document.getElementById("syncJsonFileInput");
  if (!inp) { showToast("找不到檔案選擇器，請重新開啟備份視窗"); return; }
  inp.value = "";
  inp.click();
}
async function applyTeamJsonObject(data, mode) {
  if (mode === "replace" && !await uiConfirm("確定要以這份備份檔「完整覆蓋」目前本機資料嗎？")) return;
  const res = smartMergeTeamData(data, mode || "merge");
  renderPlanView(); renderGames();
  if (typeof renderPropVault === "function" && activeHub === "props") renderPropVault();
  if (typeof renderArchivesHub === "function" && activeHub === "archives") renderArchivesHub();
  if (typeof renderAnnualCalendar === "function" && activeHub === "calendar") renderAnnualCalendar();
  if (typeof renderMeetingsHub === "function" && activeHub === "meetings") renderMeetingsHub();
  if (typeof renderCountdownAlertBar === "function") renderCountdownAlertBar();
  openSyncModal();
  showToast(mode === "replace"
    ? `已完整還原備份（${res.mergedProjs} 個專案、${res.newGames} 款自訂母庫）`
    : `合併完成：更新/新增 ${res.mergedProjs} 專案、${res.newGames} 母庫、${res.newProps} 道具、${res.newCal} 行事曆`);
}
async function importTeamJSON(ev, mode) {
  const useMode = mode || _pendingSyncImportMode || "merge";
  const file = ev.target && ev.target.files && ev.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = async () => {
    try {
      const data = JSON.parse(reader.result);
      await applyTeamJsonObject(data, useMode);
    } catch (e) { showToast("匯入失敗：JSON 格式錯誤"); }
  };
  reader.readAsText(file, "utf-8");
}
async function importTeamJsonFromPaste(mode) {
  const txt = (document.getElementById("syncJsonPasteBox")?.value || "").trim();
  if (!txt) { showToast("請先貼上備份 JSON 內容"); return; }
  try {
    const data = JSON.parse(txt);
    await applyTeamJsonObject(data, mode || "merge");
  } catch (e) { showToast("匯入失敗：JSON 格式不正確，請確認是否完整複製"); }
}

function openSyncModal() {
  const edits = parseInt(safeGet("activity_edits_since_backup") || "0", 10) || 0;
  const lastAt = safeGet("activity_last_backup_at") || "";
  const lastLabel = lastAt ? lastAt.slice(0, 16).replace("T", " ") : "尚未備份過";
  const needsBackup = edits >= 10 || (edits > 0 && lastAt && Math.floor((Date.now() - new Date(lastAt).getTime()) / 86400000) >= 7);
  const usedKB = getLocalStorageUsageKB();
  const maxKB = 5120;
  const pct = Math.min(100, Math.round((usedKB / maxKB) * 100));
  const meterCls = pct >= 85 ? "danger" : (pct >= 65 ? "warn" : "");
  const propCount = (typeof propVault !== "undefined" && Array.isArray(propVault) && propVault.length) ? propVault.length : (typeof DEFAULT_PROP_VAULT_ITEMS !== "undefined" ? DEFAULT_PROP_VAULT_ITEMS.length : 0);
  const cloudCfg = loadCloudSyncCfg();
  const isCloudReady = Boolean(cloudCfg.url && cloudCfg.anonKey);
  const isNonAdminSession = Boolean(typeof activeAccessSession !== "undefined" && activeAccessSession && !activeAccessSession.isPreview && activeAccessSession.role !== "admin");
  const syncInfo = cloudCfg.lastSyncAt
    ? `最後雲端同步：<strong>${esc(cloudCfg.lastSyncAt.slice(0, 16).replace("T", " "))}</strong>${cloudCfg.lastUpdatedBy ? "（" + esc(cloudCfg.lastUpdatedBy) + "）" : ""}`
    : (isCloudReady
        ? `已連線雲端房號：<strong>${esc(cloudCfg.roomId || "cl-activity-team")}</strong>，可直接推拉最新資料`
        : "尚未設定雲端連線（填寫後即可跨裝置直接推拉最新資料）");

  document.getElementById("syncModalBody").innerHTML = `
    <div class="modal-header"><h2>全年度資料同步與備份</h2><button class="close-btn" onclick="closeModal('syncModal')">×</button></div>
    <div class="storage-meter">
      <div style="display:flex;justify-content:space-between;font-weight:700;color:var(--text);">
        <span>本機瀏覽器儲存空間（含會議附圖）</span>
        <span>${usedKB.toLocaleString()} KB / 5,120 KB（${pct}%）</span>
      </div>
      <div class="storage-meter-bar"><div class="storage-meter-fill ${meterCls}" style="width:${pct}%"></div></div>
      <div style="font-size:11.5px;color:var(--muted);">${pct >= 80 ? "空間接近上限，建議立即同步至雲端或匯出備份並清理重複大圖。" : "空間充裕，支援離線自動保存與會議截圖內嵌。"}</div>
    </div>
    <div class="sync-box" style="${needsBackup ? 'background:var(--warn-bg);border-color:var(--warn-border);color:var(--warn-fg);' : ''}">
      <strong>${needsBackup ? "⚠️ 同步提醒：已有 " + edits + " 筆新編輯尚未同步或備份" : "✓ 目前資料狀態良好"}</strong><br/>
      上次備份／同步：<strong>${esc(lastLabel)}</strong>｜母庫 <strong>${GAMES.length} 款</strong>｜專案 <strong>${projects.length} 個</strong>｜道具倉庫 <strong>${propCount} 項</strong>
    </div>

    <div class="sec-title">1. ☁️ 團隊即時雲端同步（Supabase）</div>
    <div class="sync-box" style="margin-bottom:10px;">
      <div style="font-size:12.5px;color:var(--text);margin-bottom:10px;">${syncInfo}</div>
      <div class="card-actions" style="margin-bottom:${isCloudReady ? '8px' : '10px'};">
        <button id="btnCloudPush" type="button" class="btn btn-primary" style="font-size:12.5px;" onclick="cloudPushSnapshot()"><svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:-2px;margin-right:4px;" aria-hidden="true"><path d="M12 19V5"/><path d="M6 11l6-6 6 6"/></svg>上傳至雲端</button>
        <button id="btnCloudPullMerge" type="button" class="btn btn-outline" style="font-size:12.5px;" onclick="cloudPullSnapshot('merge')"><svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:-2px;margin-right:4px;" aria-hidden="true"><path d="M12 5v14"/><path d="M18 13l-6 6-6-6"/></svg>雲端拉取合併</button>
        <button id="btnCloudPullReplace" type="button" class="btn btn-outline" style="font-size:12.5px;color:var(--danger-fg);" onclick="cloudPullSnapshot('replace')"><svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:-2px;margin-right:4px;" aria-hidden="true"><path d="M20 11a8 8 0 0 0-14.5-4.5"/><path d="M4 4v4h4"/><path d="M4 13a8 8 0 0 0 14.5 4.5"/><path d="M20 20v-4h-4"/></svg>雲端覆蓋本機</button>
      </div>
      <details ${isCloudReady ? "" : "open"} style="margin-top:6px;border-top:1px solid var(--border);padding-top:8px;">
        <summary style="cursor:pointer;font-size:12px;font-weight:700;color:var(--muted);">⚙️ 雲端連線設定（${isCloudReady ? "已連線・點此展開修改" : "首次設定"}）</summary>
        <div style="display:grid;gap:6px;margin-top:8px;">
          <input id="cloudSyncUrl" class="vault-inp" type="url" placeholder="Supabase Project URL（例：https://xxxx.supabase.co）" value="${esc(cloudCfg.url)}" />
          <input id="cloudSyncKey" class="vault-inp" type="password" placeholder="Supabase Publishable Key（sb_publishable_...）或 Legacy Anon Key" value="${esc(cloudCfg.anonKey)}" />
          <input id="cloudSyncSecret" class="vault-inp" type="password" placeholder="選填：團隊通關密語（對應 Supabase RLS x-team-secret）" value="${esc(cloudCfg.teamSecret || "")}" />
          <div style="display:flex;gap:6px;">
            <input id="cloudSyncRoom" class="vault-inp" style="flex:1;" type="text" placeholder="團隊同步房號" value="${esc(cloudCfg.roomId || "cl-activity-team")}" />
            <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:6px 12px;font-size:12px;" onclick="saveCloudSyncCfgFromUI()">儲存連線</button>
          </div>
        </div>
        <div style="margin-top:6px;text-align:right;">
          <button type="button" class="reset-btn" style="font-size:11.5px;" onclick="copySupabaseSetupSql()">📋 複製首次建表 SQL（10行）</button>
        </div>
      </details>
    </div>

    <details ${isCloudReady ? "" : "open"} style="border:1px solid var(--border);border-radius:10px;padding:10px 12px;background:var(--surface-soft);margin-bottom:10px;">
      <summary style="cursor:pointer;font-size:13px;font-weight:800;color:var(--text);">2. 進階離線備份與匯出（JSON 整包／母庫 CSV ${GAMES.length} 款）</summary>
      <div style="margin-top:10px;">
        ${isCloudReady ? "" : `<div class="sync-box" style="background:var(--info-bg);border-color:var(--info-border);color:var(--info-fg);margin-bottom:10px;">
          <strong>離線協作提醒：未啟用雲端時，本機資料各自獨立</strong><br/>
          改完按「下載備份（JSON）」傳給組長 → 組長按下方「合併隊友備份」即可安全彙整。
        </div>`}
        <button class="btn btn-outline" style="width:100%;margin-bottom:8px;" onclick="exportFullCSV()">📥 下載最新母庫 CSV（Excel / Notion 18欄・${GAMES.length} 款）</button>
        <button class="btn btn-outline" style="width:100%;margin-bottom:8px;" onclick="exportTeamJSON()">📤 下載完整備份（JSON 整包）</button>
        <input id="syncJsonFileInput" type="file" accept=".json,application/json" style="position:fixed;left:-9999px;top:0;width:1px;height:1px;opacity:0;" onchange="importTeamJSON(event)" />
        <div class="card-actions">
          <button type="button" class="btn btn-outline" style="text-align:center;cursor:pointer;" onclick="triggerTeamJsonImport('merge')">🔀 合併隊友備份</button>
          <button type="button" class="btn btn-outline" style="text-align:center;cursor:pointer;color:var(--danger-fg);" onclick="triggerTeamJsonImport('replace')">🔄 完整覆蓋還原</button>
        </div>
        <details style="margin-top:8px;font-size:12px;color:var(--muted);">
          <summary style="cursor:pointer;font-weight:600;">若預覽視窗無法開啟選檔視窗，可點此直接貼上 JSON 備份內容</summary>
          <textarea id="syncJsonPasteBox" style="width:100%;min-height:74px;margin-top:6px;padding:8px;border:1px solid var(--border);border-radius:8px;font-family:monospace;font-size:11.5px;" placeholder="將 .json 備份檔內容全選複製貼在這裡..."></textarea>
          <div style="display:flex;gap:8px;margin-top:6px;">
            <button type="button" class="btn btn-outline" style="font-size:12px;padding:5px 10px;" onclick="importTeamJsonFromPaste('merge')">貼上並合併</button>
            <button type="button" class="btn btn-outline" style="font-size:12px;padding:5px 10px;color:var(--danger-fg);" onclick="importTeamJsonFromPaste('replace')">貼上並完整覆蓋</button>
          </div>
        </details>
      </div>
    </details>

    ${isNonAdminSession ? "" : `
      <div class="sec-title">3. 活動組人員名單與權限管理</div>
      <button class="btn btn-outline" style="width:100%;" onclick="closeModal('syncModal');openRosterModal();">開啟人員名單與專屬連結管理（目前 ${typeof teamRoster !== "undefined" ? teamRoster.length : 0} 人）</button>
    `}
  `;
  document.getElementById("syncModal").classList.add("open");
}

