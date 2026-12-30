# -*- coding: utf-8 -*-
import os
import re
import json
import shutil
import subprocess
from pathlib import Path
from collections import defaultdict
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from data_part1 import GAMES_PART1
from data_part2 import GAMES_PART2
from data_part3 import GAMES_PART3

BASE_DIR = Path(__file__).resolve().parent
OUT_DIR = str(Path(os.environ.get("OUTPUT_DIR", str(BASE_DIR.parent / "output"))).resolve())
os.makedirs(OUT_DIR, exist_ok=True)

COLUMNS = [
    "編號", "標準遊戲名稱", "歷屆別名", "遊戲類型", "隊伍賽制", "是否用水",
    "場地需求", "預估時長(分)", "賽制說明", "建議關主數", "準備難度",
    "一句話玩法", "標準執行步驟", "進階變體與避雷筆記", "道具清單",
    "常備道具標籤", "需道具組/場佈協助", "歷屆使用紀錄"
]

ALLOWED_CAT = {"技巧與精準", "體能與速度", "動腦與記憶", "團隊協作", "攻防與對抗", "反應與節奏", "搞笑與表達"}
ALLOWED_MODE = {"雙隊PK", "單隊闖關", "單雙隊皆可", "三隊PK"}
ALLOWED_WATER = {"💧用水", "無水"}
ALLOWED_PREP = {"🟢 低", "🟡 中", "🔴 高"}

PROP_NORMALIZATION = {
    "紙杯": "杯子",
    "水槍": "噴水器/水槍",
    "水桶": "臉盆/水桶",
    "臉盆": "臉盆/水桶",
    "抹布": "海綿/抹布",
    "毛巾": "海綿/抹布",
    "海綿": "海綿/抹布",
}

def normalize_prop_tags(s):
    if not s or str(s).strip() in ("", "無", "nan"):
        return "無"
    tags = [t.strip() for t in str(s).split(",") if t.strip()]
    out = []
    for t in tags:
        nt = PROP_NORMALIZATION.get(t, t)
        if nt not in out:
            out.append(nt)
    return ", ".join(out) if out else "無"

all_games = GAMES_PART1 + GAMES_PART2 + GAMES_PART3
rows = []
for idx, g in enumerate(all_games, start=1):
    row = {"編號": f"G{idx:03d}"}
    for col in COLUMNS[1:]:
        row[col] = g[col]
    row["常備道具標籤"] = normalize_prop_tags(row["常備道具標籤"])
    rows.append(row)

df = pd.DataFrame(rows, columns=COLUMNS)

# --- Verification Assertions ---
assert len(df) == len(all_games), "Row count mismatch"
assert df["編號"].nunique() == len(df), "Duplicate IDs detected"
assert set(df["遊戲類型"]).issubset(ALLOWED_CAT), f"Invalid categories: {set(df['遊戲類型']) - ALLOWED_CAT}"
assert set(df["隊伍賽制"]).issubset(ALLOWED_MODE), f"Invalid modes: {set(df['隊伍賽制']) - ALLOWED_MODE}"
assert set(df["是否用水"]).issubset(ALLOWED_WATER), f"Invalid water: {set(df['是否用水']) - ALLOWED_WATER}"
assert set(df["準備難度"]).issubset(ALLOWED_PREP), f"Invalid prep: {set(df['準備難度']) - ALLOWED_PREP}"
assert not df.isna().any().any(), "NaN values detected"

total_games = len(df)
water_count = int((df["是否用水"] == "💧用水").sum())
multi_year_count = int(df["歷屆使用紀錄"].apply(lambda x: len([t for t in str(x).split("、") if t.strip()]) >= 2).sum())

# --- Deliverable B: Notion Import CSV ---
csv_path = os.path.join(OUT_DIR, "活動組遊戲資料庫_Notion匯入版.csv")
df.to_csv(csv_path, index=False, encoding="utf-8-sig")

# --- Deliverable A: Styled 4-Sheet Excel Workbook ---
xlsx_path = os.path.join(OUT_DIR, "活動組遊戲資料庫_完整版.xlsx")
wb = openpyxl.Workbook()

HEADER_FILL = PatternFill("solid", fgColor="1E6B68")
SUBHEADER_FILL = PatternFill("solid", fgColor="D6ECE9")
ZEBRA_FILL = PatternFill("solid", fgColor="F7FAF8")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
WATER_FILL = PatternFill("solid", fgColor="DDF1FA")
PREP_LOW_FILL = PatternFill("solid", fgColor="E2F3E5")
PREP_MID_FILL = PatternFill("solid", fgColor="FFF4D6")
PREP_HIGH_FILL = PatternFill("solid", fgColor="FCE3E1")
WARN_FILL = PatternFill("solid", fgColor="FFF8E6")
DONE_FILL = PatternFill("solid", fgColor="E6F4F1")

FONT_HEADER = Font(name="PingFang TC", size=11, bold=True, color="FFFFFF")
FONT_TITLE = Font(name="PingFang TC", size=14, bold=True, color="1E6B68")
FONT_SECTION = Font(name="PingFang TC", size=11, bold=True, color="1E6B68")
FONT_BODY = Font(name="PingFang TC", size=10, color="222222")
FONT_BOLD = Font(name="PingFang TC", size=10, bold=True, color="1B4D4B")
FONT_WATER = Font(name="PingFang TC", size=10, bold=True, color="0B5D8A")

THIN_BORDER = Border(
    left=Side(style="thin", color="D5E2DF"),
    right=Side(style="thin", color="D5E2DF"),
    top=Side(style="thin", color="D5E2DF"),
    bottom=Side(style="thin", color="D5E2DF"),
)

# Sheet 1: 遊戲主資料庫
ws1 = wb.active
ws1.title = "遊戲主資料庫"
ws1.append(COLUMNS)
for c in range(1, len(COLUMNS) + 1):
    cell = ws1.cell(row=1, column=c)
    cell.fill = HEADER_FILL
    cell.font = FONT_HEADER
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
ws1.row_dimensions[1].height = 30

col_widths = {
    1: 8, 2: 24, 3: 22, 4: 13, 5: 12, 6: 10, 7: 22, 8: 11, 9: 22,
    10: 10, 11: 10, 12: 34, 13: 54, 14: 42, 15: 32, 16: 24, 17: 28, 18: 18
}
center_cols = {1, 4, 5, 6, 8, 10, 11, 18}

for r_idx, row_data in enumerate(df.itertuples(index=False), start=2):
    ws1.append(list(row_data))
    base_fill = ZEBRA_FILL if r_idx % 2 == 1 else WHITE_FILL
    max_lines = 2
    for c_idx, val in enumerate(row_data, start=1):
        text = str(val)
        width = col_widths[c_idx]
        chars_per_line = max(int(width / 1.85), 6)
        lines = sum(max(1, (len(seg) + chars_per_line - 1) // chars_per_line) for seg in text.split("\n"))
        if lines > max_lines:
            max_lines = lines
    ws1.row_dimensions[r_idx].height = min(max(max_lines * 16 + 10, 32), 195)

    for c_idx, val in enumerate(row_data, start=1):
        cell = ws1.cell(row=r_idx, column=c_idx)
        cell.fill = base_fill
        cell.font = FONT_BOLD if c_idx == 2 else FONT_BODY
        cell.border = THIN_BORDER
        cell.alignment = Alignment(
            horizontal="center" if c_idx in center_cols else "left",
            vertical="top" if c_idx in {12, 13, 14, 15, 17} else "center",
            wrap_text=True
        )
        if c_idx == 6 and str(val) == "💧用水":
            cell.fill = WATER_FILL
            cell.font = FONT_WATER
        elif c_idx == 11:
            if "低" in str(val):
                cell.fill = PREP_LOW_FILL
            elif "中" in str(val):
                cell.fill = PREP_MID_FILL
            elif "高" in str(val):
                cell.fill = PREP_HIGH_FILL

for c_idx, w in col_widths.items():
    ws1.column_dimensions[get_column_letter(c_idx)].width = w

ws1.freeze_panes = "C2"
ws1.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{total_games + 1}"

dv_cat = DataValidation(type="list", formula1='"技巧與精準,體能與速度,動腦與記憶,團隊協作,攻防與對抗,反應與節奏,搞笑與表達"', allow_blank=True)
dv_mode = DataValidation(type="list", formula1='"雙隊PK,單隊闖關,單雙隊皆可,三隊PK"', allow_blank=True)
dv_water = DataValidation(type="list", formula1='"💧用水,無水"', allow_blank=True)
dv_prep = DataValidation(type="list", formula1='"🟢 低,🟡 中,🔴 高"', allow_blank=True)
for dv, rng in [(dv_cat, "D2:D250"), (dv_mode, "E2:E250"), (dv_water, "F2:F250"), (dv_prep, "K2:K250")]:
    ws1.add_data_validation(dv)
    dv.add(rng)

# Sheet 2: 常備道具矩陣
ws2 = wb.create_sheet("常備道具矩陣")
prop_to_games = defaultdict(list)
for row in df.itertuples(index=False):
    gid, gname, tags_str = row[0], row[1], row[15]
    for t in [x.strip() for x in str(tags_str).split(",") if x.strip() and x.strip() != "無"]:
        prop_to_games[t].append(f"{gid} {gname}")

ws2.append(["道具類別／關鍵字", "支援遊戲數", "建議庫存性質", "適用遊戲清單"])
for c in range(1, 5):
    cell = ws2.cell(row=1, column=c)
    cell.fill = HEADER_FILL
    cell.font = FONT_HEADER
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = THIN_BORDER
ws2.row_dimensions[1].height = 28

def stock_advice(prop, count):
    consumables = {"氣球", "杯子", "吸管", "膠帶", "水", "畫具/色筆"}
    if prop in consumables:
        return "常備耗材（每次活動補貨）"
    if count >= 10:
        return "核心常備庫存（建議固定留存）"
    if count >= 5:
        return "常用共用庫存"
    return "專案選配／臨時借用"

sorted_props = sorted(prop_to_games.items(), key=lambda x: (-len(x[1]), x[0]))
for idx, (prop, g_list) in enumerate(sorted_props, start=2):
    games_str = "、".join(g_list)
    ws2.append([prop, len(g_list), stock_advice(prop, len(g_list)), games_str])
    fill = ZEBRA_FILL if idx % 2 == 1 else WHITE_FILL
    for c in range(1, 5):
        cell = ws2.cell(row=idx, column=c)
        cell.fill = fill
        cell.font = FONT_BOLD if c == 1 else FONT_BODY
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center" if c in {1, 2, 3} else "left", vertical="center", wrap_text=True)
    lines = max(1, (len(games_str) + 34) // 35)
    ws2.row_dimensions[idx].height = max(lines * 18 + 8, 26)

ws2.column_dimensions["A"].width = 18
ws2.column_dimensions["B"].width = 12
ws2.column_dimensions["C"].width = 24
ws2.column_dimensions["D"].width = 80
ws2.freeze_panes = "A2"
ws2.auto_filter.ref = f"A1:D{len(sorted_props) + 1}"

# Sheet 3: 整併與盤點紀錄
ws3 = wb.create_sheet("整併與盤點紀錄")
ws3.append(["處理類別", "項目名稱 / 來源", "詳細說明與備註"])
for c in range(1, 4):
    cell = ws3.cell(row=1, column=c)
    cell.fill = HEADER_FILL
    cell.font = FONT_HEADER
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = THIN_BORDER
ws3.row_dimensions[1].height = 28

audit_rows = [
    ("盤點總覽", "桌面「活動組」資料夾 50 張原始截圖", f"涵蓋 10 場活動（2017春、2018春、2018秋、2023秋、2024春、2024秋、迪士尼嘉年華、方塊王國、2026春、2026秋），去重整併後共 {total_games} 款標準化遊戲（其中 {water_count} 款用水、{multi_year_count} 款跨年王牌）。"),
    ("跨屆合併（同玩法）", "水手訓練醒腦操（2017春、2023秋）", "合併為單一標準關卡「翻牌記憶配對接力」，保留單雙隊切換規則與2023繞背後翻牌優化。"),
    ("跨屆合併（同玩法）", "醒醐灌頂／★天降甘霖（2017春、2023秋）", "合併為「蒙眼接力擠水入頭頂臉盆」，保留海綿升級版與自轉三圈細節。"),
    ("跨屆合併（同玩法）", "超級濕背秀（2017春、2023秋）", "合併為「噴水射背猜成語攻防戰」，保留禁止身體接觸與場佈文字背帶備註。"),
    ("跨屆合併（同玩法）", "喔嗨唷！動起來！／海盜懸賞令（2017春、2023秋）", "合併為「自轉取搞笑道具還原動作」，保留2023拍照上傳雲端客觀計時版。"),
    ("跨屆合併（同玩法）", "船桅不能倒（2017春、2023秋）", "合併為「圍圈聽指令移位接桿」，同時支援單隊計分與雙隊穿插淘汰制。"),
    ("跨屆合併（同玩法）", "水手對講機／深海潛水員（2017春、2023秋、2026春）", "合併為「含水傳話猜題」，收錄接力傳話版與2026單人含水猜題版。"),
    ("跨屆合併（同玩法）", "海洋知識王（2017春、2023秋）", "合併為「分齡主題知識問答」，收錄國/高/大三組分齡題庫設計。"),
    ("跨屆合併（同玩法）", "發射吧！水球炸彈／★海風勒（2017春、2023秋）", "合併為「濕毛巾裝水吹乒乓球四連杯」，保留指壓板選配與布膠固定建議。"),
    ("跨屆合併（同玩法）", "精衛填海（2017春、2023秋）", "合併為「輪流放石頭進浮碗不溢水」，保留透明箱視覺強化與不須頻繁加水註記。"),
    ("跨屆合併（同玩法）", "同心協力／此疊非彼跌（2018春、2018秋）", "合併為「拉繩吊板疊積木搬運」，保留單隊闖關與雙隊比高度兩種賽制。"),
    ("跨屆合併（同玩法）", "造橋鋪路／默契大考驗（2018春、2023秋）", "合併為「傳巧拼指壓板過河接力」，保留草地防滑與距離勿太長避雷提醒。"),
    ("跨屆合併（同玩法）", "資金守護者／瓦力的寶貝（2024春、迪士尼嘉年華）", "合併為「手腳踩巧拼湊金額買物」，保留單人紙鈔版與雙人加減乘除九宮格版。"),
    ("跨屆合併（同玩法）", "皇家舞會／寶萊塢舞廳（迪士尼嘉年華、2026秋）", "合併為「123木頭人雙重條件裝扮搶票」，核心雙重否定條件完全一致。"),
    ("跨屆合併（同玩法）", "甜甜圈與正義的熱量光譜／精準落點（迪士尼嘉年華、2026秋）", "合併為「兩端光譜給提示猜目標數值」，保留完整正負誤差計分表。"),
    ("同名拆開（異玩法）", "水手點點名（2017版 vs 2023版）", "2017春為「字母編號點名起立淘汰」，2023秋為「背對敲頭頂鋼盆猜器具」，保留兩個獨立編號並加註防混淆警示。"),
    ("非遊戲排除", "2017春 #17 博士、2018春 關主(守門員)", "屬於劇情販賣線索 NPC 與最終通關守門員，非可複用闖關遊戲，已排除於主表外。"),
    ("無關截圖排除", "截圖 2026-11-11 下午1.44.21.png", "為線上英文課程 Webex 畫面，非活動組遊戲資料，已排除。"),
    ("原始資料異常備註", "2017春「水上熱身」＆ 2026秋跳號 #19", "「水上熱身」簡易規則寫水球但詳細規則與道具為坐姿體前彎（以詳細規則為準）；2026秋原表由 #18 直接跳至 #20（無 #19）。"),
    ("年份標記備註", "迪士尼嘉年華、方塊王國", "該兩組截圖未顯示表頭年份，故依主題名稱標記，日後確認舉辦屆次可直接於主表修改。"),
]

for idx, row in enumerate(audit_rows, start=2):
    ws3.append(list(row))
    fill = DONE_FILL if "合併" in row[0] or "總覽" in row[0] else (WARN_FILL if "異常" in row[0] or "拆開" in row[0] or "年份" in row[0] else ZEBRA_FILL)
    for c in range(1, 4):
        cell = ws3.cell(row=idx, column=c)
        cell.fill = fill
        cell.font = FONT_BOLD if c in {1, 2} else FONT_BODY
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center" if c == 1 else "left", vertical="center", wrap_text=True)
    ws3.row_dimensions[idx].height = 38

ws3.column_dimensions["A"].width = 22
ws3.column_dimensions["B"].width = 42
ws3.column_dimensions["C"].width = 80
ws3.freeze_panes = "A2"

# Sheet 4: 使用與維護指南
ws4 = wb.create_sheet("使用與維護指南")
ws4.merge_cells("A1:C1")
ws4["A1"] = f"活動組遊戲資料庫（{total_games}款十屆完整版）— 團隊使用與維護指南"
ws4["A1"].font = FONT_TITLE
ws4["A1"].fill = SUBHEADER_FILL
ws4["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws4.row_dimensions[1].height = 36

guide_rows = [
    ("情境 / 動作", "建議操作方式", "效益與備註"),
    ("1. 挑關卡不重複", "在「遊戲主資料庫」篩選「歷屆使用紀錄」，避開近 2 屆用過的關卡；或用 HTML 速查工具套用篩選。", "避免同批學生連續兩年玩到換湯不換藥的關卡，審核直接看「標準遊戲名稱」與「一句話玩法」。"),
    ("2. 依現有道具配關", "點開「常備道具矩陣」，優先挑選支援遊戲數最高的核心常備道具（如球類、杯子、巧拼、桌子、臉盆/水桶）。", "大幅降低採購與道具組手作負擔，同批道具可跨屆複用。"),
    ("3. 雨天備案救火", "篩選「是否用水 = 無水」＋「場地需求包含室內」＋「準備難度 = 🟢 低」，或在 HTML 網頁點「室內雨備」與「零準備救火」。", "5 分鐘內即可組出完整室內雨備動線。"),
    ("4. 匯入 Notion / Google Sheets", "直接將「活動組遊戲資料庫_Notion匯入版.csv」匯入 Notion，把「常備道具標籤」欄位型態改為 Multi-select 即可。", "支援多人線上共編、手機查關、開會直接投影挑關。"),
    ("5. 活動後 3 分鐘維護", "每屆活動結束後：舊關微調→直接補「歷屆別名 / 歷屆使用紀錄 / 避雷筆記」；全新關卡→接續最後編號往下新增。", "把踩過的雷（場地滑、風太大、道具太脆）留給下一屆，不再重複踩坑。"),
]
for idx, row in enumerate(guide_rows, start=2):
    ws4.append(list(row))
    for c in range(1, 4):
        cell = ws4.cell(row=idx, column=c)
        if idx == 2:
            cell.fill = HEADER_FILL
            cell.font = FONT_HEADER
            cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            cell.fill = ZEBRA_FILL if idx % 2 == 1 else WHITE_FILL
            cell.font = FONT_BOLD if c == 1 else FONT_BODY
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws4.row_dimensions[idx].height = 28 if idx == 2 else 46

ws4.column_dimensions["A"].width = 24
ws4.column_dimensions["B"].width = 48
ws4.column_dimensions["C"].width = 58

wb.save(xlsx_path)

# --- Deliverable C: Mobile-First Zero-Dependency Standalone HTML Query Tool (v3 All-Events Hub) ---
MECHANIC_RULES = [
    ("接力", ["接力", "輪流", "依序", "第一棒", "排成一列"]),
    ("蒙眼", ["蒙眼", "眼罩", "閉眼", "背對"]),
    ("傳話/猜題", ["傳話", "猜題", "比手畫腳", "猜詞", "問答", "答題", "知識", "成語"]),
    ("九宮格/連線", ["九宮格", "賓果", "連線", "井字", "OOXX"]),
    ("平衡/運送", ["平衡", "頭頂", "運送", "搬運", "不掉", "不溢", "疊", "堆疊", "過河"]),
    ("投擲/射擊", ["投", "丟", "射", "彈", "套圈", "水槍", "吹", "踢", "滾球"]),
    ("記憶/翻牌", ["記憶", "翻牌", "配對", "背誦", "記住"]),
    ("攻防/搶奪", ["攻防", "攻擊", "防守", "搶", "撕", "踩破", "拔", "躲避", "淘汰"]),
    ("反應/節奏", ["反應", "指令", "節奏", "搶答", "木頭人", "聽口令", "點名"]),
    ("肢體/搞笑", ["搞笑", "扮", "表情", "姿勢", "拍照", "跳舞", "唱歌", "指壓板", "自轉"]),
]

def extract_mechanics(r):
    text = " ".join([str(r["標準遊戲名稱"]), str(r["一句話玩法"]), str(r["標準執行步驟"]), str(r["道具清單"])])
    found = []
    for label, kws in MECHANIC_RULES:
        if any(k in text for k in kws):
            found.append(label)
    return found[:4] if found else ["綜合互動"]

def infer_event_types(r):
    types = ["carnival", "hooray"]
    is_water = str(r["是否用水"]) == "💧用水"
    venue = str(r["場地需求"])
    cat = str(r["遊戲類型"])
    if (not is_water) and (("室內" in venue) or ("不限" in venue)) and (cat in {"動腦與記憶", "搞笑與表達", "反應與節奏"} or str(r["準備難度"]) == "🟢 低"):
        types.append("bigday")
    if cat == "動腦與記憶":
        types.append("escape")
    return types

games_json_list = []
for _, r in df.iterrows():
    games_json_list.append({
        "id": str(r["編號"]),
        "name": str(r["標準遊戲名稱"]),
        "aliases": str(r["歷屆別名"]),
        "category": str(r["遊戲類型"]),
        "mode": str(r["隊伍賽制"]),
        "water": str(r["是否用水"]) == "💧用水",
        "venue": str(r["場地需求"]),
        "duration": int(r["預估時長(分)"]),
        "format": str(r["賽制說明"]),
        "hosts": int(r["建議關主數"]),
        "prep": str(r["準備難度"]),
        "summary": str(r["一句話玩法"]),
        "rules": str(r["標準執行步驟"]),
        "notes": str(r["進階變體與避雷筆記"]),
        "props": str(r["道具清單"]),
        "propTags": [x.strip() for x in str(r["常備道具標籤"]).split(",") if x.strip() and x.strip() != "無"],
        "craft": str(r["需道具組/場佈協助"]),
        "history": [x.strip() for x in str(r["歷屆使用紀錄"]).split("、") if x.strip()],
        "mechanics": extract_mechanics(r),
        "eventTypes": infer_event_types(r),
        "videoUrl": "",
        "script": "",
        "hostTitle": "",
        "escapeBranch": "",
        "escapeAnswer": "",
        "resetSteps": "",
        "docLinks": "",
    })

safe_json = json.dumps(games_json_list, ensure_ascii=False).replace("</", "<\\/")

html_template = r"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>活動組資料庫</title>
<meta name="description" content="Change Life Church 活動組企劃、資料母庫、BIG DAY、密室逃脫、道具倉庫、年度行事曆與會議記錄整合工作台" />
<meta property="og:title" content="Change Life Church｜活動組資料庫" />
<meta property="og:description" content="嘉年華／HOORAY、BIG DAY、密室逃脫、道具倉庫、年度行事曆與會議記錄整合工作台" />
<meta property="og:type" content="website" />
<meta name="theme-color" content="#1E6B68" />
<link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Cdefs%3E%3ClinearGradient id='g' x1='0' y1='0' x2='1' y2='1'%3E%3Cstop offset='0%25' stop-color='%231E6B68'/%3E%3Cstop offset='100%25' stop-color='%233AA69B'/%3E%3C/linearGradient%3E%3C/defs%3E%3Crect width='64' height='64' rx='16' fill='url(%23g)'/%3E%3Cpath d='M32 14L14 48h36L32 14z' fill='none' stroke='%23ffffff' stroke-width='4.5' stroke-linejoin='round'/%3E%3Cpath d='M32 30v18' stroke='%23ffffff' stroke-width='4' stroke-linecap='round'/%3E%3C/svg%3E" />
<style>  :root {
    --bg: #F6F8F5;
    --card: #FFFFFF;
    --primary: #1E6B68;
    --primary-mid: #2A857F;
    --primary-light: #E6F4F1;
    --water-bg: #DDF1FA; --water-fg: #0B5D8A;
    --text: #1F2933; --muted: #5C6B73; --border: #DCE6E3;
    --ink: #0F172A; --shadow: 0 4px 16px rgba(15,23,42,0.08);
    --warn-bg: #FFF7E0; --warn-border: #F2C94C;
    --low-bg: #E2F3E5; --low-fg: #1F6B35;
    --mid-bg: #FFF4D6; --mid-fg: #8A5A00;
    --high-bg: #FCE3E1; --high-fg: #A6261E;
    --custom-bg: #EDE7FA; --custom-fg: #5B2E91;
    --danger-bg: #FCE3E1; --danger-fg: #A6261E;
    --script-bg: #F3F0FA; --script-border: #9B5DE5;
    --diff-bg: #EAF6FF; --diff-border: #3B82F6;
    --esc-bg: #1E293B; --esc-fg: #F8FAFC;
  }
  * { box-sizing: border-box; -webkit-tap-highlight-color: transparent; }
  body {
    margin: 0; padding: 0 0 88px;
    font-family: -apple-system, BlinkMacSystemFont, "PingFang TC", "Microsoft JhengHei", sans-serif;
    background: var(--bg); color: var(--text); line-height: 1.5;
  }
  header {
    background: linear-gradient(135deg, #1B5E5B 0%, #2A857F 55%, #4EB1A8 100%);
    color: #fff; padding: 15px 14px 12px; position: sticky; top: 0; z-index: 30;
    box-shadow: 0 2px 10px rgba(27,94,91,0.18);
  }
  .header-top {
    display: flex; justify-content: space-between; align-items: center; gap: 8px;
    max-width: 1040px; margin: 0 auto; flex-wrap: wrap;
  }
  .header-title-wrap { display: flex; align-items: baseline; gap: 8px; flex-wrap: wrap; }
  header h1 { margin: 0; font-size: 18px; font-weight: 700; letter-spacing: 0.3px; }
  .stats-pill { font-size: 11.5px; background: rgba(255,255,255,0.2); padding: 3px 9px; border-radius: 999px; white-space: nowrap; }
  .header-actions { display: flex; gap: 6px; align-items: center; }
  .hdr-btn {
    border: none; border-radius: 999px; padding: 6px 11px; font-size: 12px; font-weight: 700;
    cursor: pointer; white-space: nowrap; transition: 0.15s;
  }
  .hdr-btn-add { background: #fff; color: var(--primary); box-shadow: 0 1px 4px rgba(0,0,0,0.12); }
  .hdr-btn-sync { background: rgba(255,255,255,0.2); color: #fff; border: 1px solid rgba(255,255,255,0.35); }
  .tabs {
    display: grid; grid-template-columns: repeat(4, 1fr); gap: 6px; max-width: 1040px; margin: 10px auto 0;
  }
  .tab-btn {
    border: none; border-radius: 10px; padding: 8px 4px; font-size: 12.5px; font-weight: 700;
    background: rgba(255,255,255,0.18); color: #fff; cursor: pointer; transition: 0.15s; white-space: nowrap;
  }
  .tab-btn.active { background: #fff; color: var(--primary); box-shadow: 0 2px 6px rgba(0,0,0,0.1); }
  .tab-badge {
    display: inline-block; background: #FF6B6B; color: #fff; font-size: 10.5px;
    padding: 0 6px; border-radius: 999px; margin-left: 3px; vertical-align: middle;
  }
  main { max-width: 1040px; margin: 0 auto; padding: 14px 14px 24px; }
  .pillar-strip {
    display: flex; gap: 7px; overflow-x: auto; padding-bottom: 6px; margin-bottom: 8px; scrollbar-width: none;
  }
  .pillar-strip::-webkit-scrollbar { display: none; }
  .pillar-btn {
    border: 1.5px solid var(--border); background: #fff; color: var(--text);
    border-radius: 10px; padding: 7px 12px; font-size: 13px; font-weight: 700;
    cursor: pointer; white-space: nowrap; transition: 0.15s;
  }
  .pillar-btn.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .search-wrap { display: flex; gap: 8px; margin-bottom: 10px; }
  .search-input {
    flex: 1; padding: 11px 14px; border: 1.5px solid var(--border); border-radius: 12px;
    font-size: 15px; background: #fff; outline: none;
  }
  .search-input:focus { border-color: var(--primary-mid); }
  .filter-toggle {
    padding: 0 14px; border: 1.5px solid var(--border); border-radius: 12px;
    background: #fff; color: var(--primary); font-weight: 600; font-size: 14px; cursor: pointer; white-space: nowrap;
  }
  .filter-toggle.active { background: var(--primary-light); border-color: var(--primary-mid); }
  .quick-chips {
    display: flex; gap: 7px; overflow-x: auto; padding-bottom: 6px; margin-bottom: 8px; scrollbar-width: none;
  }
  .quick-chips::-webkit-scrollbar { display: none; }
  .chip {
    border: 1px solid var(--border); background: #fff; color: var(--text);
    border-radius: 999px; padding: 6px 12px; font-size: 12.5px; font-weight: 500;
    cursor: pointer; white-space: nowrap; transition: 0.15s;
  }
  .chip.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .sort-bar {
    display: flex; align-items: center; gap: 8px; flex-wrap: wrap;
    background: #fff; border: 1px solid var(--border); border-radius: 12px;
    padding: 8px 12px; margin-bottom: 10px;
  }
  .sort-label { font-size: 13px; font-weight: 700; color: var(--primary); white-space: nowrap; }
  .sort-select {
    flex: 1; min-width: 210px; padding: 7px 10px; border: 1px solid var(--border);
    border-radius: 8px; font-size: 13.5px; background: var(--bg); color: var(--text); font-weight: 600;
  }
  .sort-hint { font-size: 12px; color: var(--muted); width: 100%; }
  .adv-panel {
    display: none; background: #fff; border: 1px solid var(--border); border-radius: 14px;
    padding: 12px; margin-bottom: 12px;
  }
  .adv-panel.open { display: block; }
  .adv-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(145px, 1fr)); gap: 10px; }
  .adv-group label { display: block; font-size: 12px; font-weight: 600; color: var(--muted); margin-bottom: 4px; }
  .adv-group select {
    width: 100%; padding: 8px 10px; border: 1px solid var(--border); border-radius: 8px;
    font-size: 13.5px; background: #fff;
  }
  .prop-chip-row { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 6px; }
  .prop-mini {
    font-size: 12px; padding: 4px 9px; border-radius: 999px; border: 1px solid var(--border);
    background: var(--bg); cursor: pointer;
  }
  .prop-mini.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .adv-footer { display: flex; justify-content: flex-end; margin-top: 10px; }
  .reset-btn {
    border: none; background: #EEF2F1; color: var(--muted); padding: 6px 12px;
    border-radius: 8px; font-size: 12.5px; font-weight: 600; cursor: pointer;
  }
  .result-bar {
    display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap;
    font-size: 13px; color: var(--muted); margin: 4px 2px 10px;
  }
  .cards { display: grid; grid-template-columns: repeat(auto-fill, minmax(295px, 1fr)); gap: 12px; }
  .card {
    background: var(--card); border: 1px solid var(--border); border-radius: 14px;
    padding: 14px; display: flex; flex-direction: column; gap: 8px;
    box-shadow: 0 1px 4px rgba(0,0,0,0.03);
  }
  .card.selected { border-color: var(--primary-mid); box-shadow: 0 0 0 2px rgba(42,133,127,0.18); }
  .card.is-custom { border-left: 4px solid #7C4DFF; }
  .card-head { display: flex; justify-content: space-between; align-items: flex-start; gap: 8px; }
  .card-title { margin: 0; font-size: 16px; font-weight: 700; color: var(--primary); cursor: pointer; }
  .gid { font-size: 11.5px; font-weight: 700; color: var(--muted); background: var(--bg); padding: 2px 7px; border-radius: 6px; white-space: nowrap; }
  .aliases { font-size: 12px; color: var(--muted); }
  .badges { display: flex; flex-wrap: wrap; gap: 5px; }
  .badge { font-size: 11.5px; padding: 2px 7px; border-radius: 6px; font-weight: 600; background: var(--primary-light); color: var(--primary); }
  .badge.water { background: var(--water-bg); color: var(--water-fg); }
  .badge.low { background: var(--low-bg); color: var(--low-fg); }
  .badge.mid { background: var(--mid-bg); color: var(--mid-fg); }
  .badge.high { background: var(--high-bg); color: var(--high-fg); }
  .badge.hist { background: #F0F2F5; color: #4A5568; }
  .badge.mech { background: #EEF2FF; color: #3730A3; }
  .badge.custom { background: var(--custom-bg); color: var(--custom-fg); }
  .badge.video { background: #FDE8E8; color: #B91C1C; }
  .badge.ev-carnival { background: #E6F4EA; color: #137333; }
  .badge.ev-hooray { background: #FEF3C7; color: #B45309; }
  .badge.ev-bigday { background: #E0F2FE; color: #0369A1; }
  .badge.ev-escape { background: #1E293B; color: #F8FAFC; }
  .summary { font-size: 13.5px; color: var(--text); margin: 0; flex: 1; }
  .card-meta { font-size: 12px; color: var(--muted); display: flex; gap: 10px; flex-wrap: wrap; }
  .card-actions { display: flex; gap: 8px; margin-top: 4px; flex-wrap: wrap; }
  .btn {
    flex: 1; border: none; border-radius: 9px; padding: 8px 10px; font-size: 13px; font-weight: 600; cursor: pointer;
    min-width: 85px; text-align: center; text-decoration: none;
  }
  .btn-outline { background: var(--bg); color: var(--primary); border: 1px solid var(--border); }
  .btn-primary { background: var(--primary); color: #fff; }
  .btn-selected { background: #D6ECE9; color: var(--primary); }
  .btn-danger { background: var(--danger-bg); color: var(--danger-fg); }
  .btn-video { background: #FEE2E2; color: #B91C1C; border: 1px solid #FECACA; }
  .btn-accent { background: #3B82F6; color: #fff; }
  .proj-bar {
    background: #fff; border: 1.5px solid var(--primary-mid); border-radius: 14px;
    padding: 12px 14px; margin-bottom: 12px; display: flex; flex-direction: column; gap: 10px;
  }
  .proj-row { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
  .proj-select {
    flex: 1; min-width: 210px; padding: 9px 11px; border: 1.5px solid var(--border);
    border-radius: 10px; font-size: 14.5px; font-weight: 700; color: var(--primary); background: var(--bg);
  }
  .proj-meta-bar {
    display: flex; flex-wrap: wrap; gap: 10px; font-size: 12.5px; color: var(--muted);
    background: var(--bg); padding: 8px 10px; border-radius: 9px;
  }
  .remix-card {
    background: #fff; border: 1px solid var(--border); border-radius: 14px;
    padding: 14px; margin-bottom: 10px; display: flex; flex-direction: column; gap: 8px;
    border-left: 4px solid var(--primary-mid);
  }
  .remix-card.orig { border-left-color: #7C4DFF; }
  .remix-card.escape-card { border-left-color: #1E293B; }
  .remix-card.bigday-card { border-left-color: #0284C7; }
  .diff-box {
    background: var(--diff-bg); border-left: 4px solid var(--diff-border);
    padding: 7px 10px; border-radius: 7px; font-size: 13px; color: #1E3A8A;
  }
  .prop-matrix { display: grid; grid-template-columns: repeat(auto-fill, minmax(260px, 1fr)); gap: 10px; }
  .prop-card {
    background: #fff; border: 1px solid var(--border); border-radius: 12px; padding: 12px 14px;
    cursor: pointer; display: flex; flex-direction: column; gap: 6px;
  }
  .prop-card:hover { border-color: var(--primary-mid); }
  .prop-card-top { display: flex; justify-content: space-between; align-items: center; }
  .prop-name { font-size: 15px; font-weight: 700; color: var(--primary); }
  .prop-count { background: var(--primary); color: #fff; font-size: 12px; font-weight: 700; padding: 2px 9px; border-radius: 999px; }
  .prop-sample { font-size: 12px; color: var(--muted); }
  .cart-bar {
    position: fixed; bottom: 0; left: 0; right: 0; background: #1B5E5B; color: #fff;
    padding: 10px 14px; display: flex; justify-content: space-between; align-items: center; gap: 10px;
    box-shadow: 0 -3px 12px rgba(0,0,0,0.15); z-index: 40;
  }
  .cart-info { font-size: 13px; font-weight: 700; }
  .cart-info span { display: block; opacity: 0.9; font-weight: 400; font-size: 11.5px; }
  .cart-open-btn {
    border: none; background: #fff; color: var(--primary); font-weight: 700;
    padding: 8px 14px; border-radius: 10px; font-size: 13.5px; cursor: pointer; white-space: nowrap;
  }
  .modal-backdrop {
    display: none; position: fixed; inset: 0; background: rgba(15,35,34,0.55);
    z-index: 60; align-items: flex-end; justify-content: center;
  }
  .modal-backdrop.open { display: flex; }
  @media (min-width: 640px) { .modal-backdrop { align-items: center; padding: 20px; } }
  .modal {
    background: #fff; width: 100%; max-width: 720px; max-height: 90vh; overflow-y: auto;
    border-radius: 18px 18px 0 0; padding: 18px 18px 24px;
  }
  @media (min-width: 640px) { .modal { border-radius: 16px; } }
  .modal-header { display: flex; justify-content: space-between; align-items: flex-start; gap: 10px; margin-bottom: 10px; }
  .modal-header h2 { margin: 0; font-size: 18px; color: var(--primary); }
  .close-btn { border: none; background: #EEF2F1; color: #334155 !important; width: 32px; height: 32px; border-radius: 50%; font-size: 18px; font-weight: 700; cursor: pointer; flex-shrink: 0; display: inline-flex; align-items: center; justify-content: center; }
  body.dark-mode .close-btn, body[data-theme="dark"] .close-btn { background: #334155; color: #F1F5F9 !important; }
  .sec-title { font-size: 13px; font-weight: 700; color: var(--primary); margin: 12px 0 5px; }
  .rules-box { white-space: pre-line; font-size: 14px; background: var(--bg); padding: 10px 12px; border-radius: 10px; }
  .warn-box { background: var(--warn-bg); border-left: 4px solid var(--warn-border); padding: 10px 12px; border-radius: 8px; font-size: 13.5px; }
  .script-box { background: var(--script-bg); border-left: 4px solid var(--script-border); padding: 10px 12px; border-radius: 8px; font-size: 13.5px; white-space: pre-line; }
  .balance-bar { display: flex; height: 12px; border-radius: 999px; overflow: hidden; margin: 6px 0; background: #EAEFEF; }
  .legend { display: flex; flex-wrap: wrap; gap: 8px; font-size: 12px; color: var(--muted); margin-bottom: 8px; }
  .legend-dot { display: inline-block; width: 10px; height: 10px; border-radius: 50%; margin-right: 4px; vertical-align: middle; }
  .form-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; }
  .form-field { display: flex; flex-direction: column; gap: 4px; margin-bottom: 10px; }
  .form-field label { font-size: 12.5px; font-weight: 700; color: var(--text); }
  .form-field label .req { color: #D64045; }
  .form-field input, .form-field select, .form-field textarea {
    width: 100%; padding: 8px 10px; border: 1.5px solid var(--border); border-radius: 9px;
    font-size: 14px; font-family: inherit; background: #fff; color: var(--text); outline: none;
  }
  .form-field input:focus, .form-field select:focus, .form-field textarea:focus { border-color: var(--primary-mid); }
  .form-field textarea { min-height: 74px; resize: vertical; line-height: 1.45; }
  .sync-box {
    background: var(--bg); border: 1px solid var(--border); border-radius: 12px;
    padding: 12px 14px; margin-bottom: 12px; font-size: 13.5px;
  }
  .support-tags { display: flex; flex-wrap: wrap; gap: 5px; }
  .sup-tag {
    font-size: 11.5px; padding: 4px 9px; border-radius: 999px; border: 1px solid var(--border);
    background: #fff; color: var(--muted); cursor: pointer;
  }
  .sup-tag.active { background: #FFF0D4; color: #8A5A00; border-color: #F2C94C; font-weight: 700; }
  .ops-card {
    background: #fff; border: 1px solid var(--border); border-radius: 14px;
    padding: 14px; margin-bottom: 12px;
  }
  .ops-card h3 { margin: 0 0 8px; font-size: 15.5px; color: var(--primary); display: flex; justify-content: space-between; align-items: center; }
  .chk-item {
    display: flex; align-items: flex-start; gap: 10px; padding: 8px 6px;
    border-bottom: 1px solid #F0F4F3; cursor: pointer; font-size: 13.5px;
  }
  .chk-item:last-child { border-bottom: none; }
  .chk-item input { margin-top: 3px; width: 17px; height: 17px; accent-color: var(--primary); flex-shrink: 0; }
  .chk-item.done { color: var(--muted); text-decoration: line-through; }
  .chk-time { font-size: 11.5px; font-weight: 700; color: var(--primary-mid); background: var(--primary-light); padding: 1px 6px; border-radius: 5px; margin-right: 6px; white-space: nowrap; }
  .ops-progress { height: 8px; background: #EAEFEF; border-radius: 999px; overflow: hidden; margin-bottom: 10px; }
  .ops-progress-fill { height: 100%; background: var(--primary-mid); transition: width 0.2s; }
  .toast {
    position: fixed; top: 16px; left: 50%; transform: translateX(-50%);
    background: #1F2933; color: #fff; padding: 9px 16px; border-radius: 999px;
    font-size: 13px; font-weight: 600; z-index: 95; opacity: 0; pointer-events: none; transition: opacity 0.2s;
  }
  .toast.show { opacity: 1; }
  .empty-state { text-align: center; padding: 36px 16px; color: var(--muted); }
  body.wide-sheet main { max-width: 100%; padding-left: 16px; padding-right: 16px; }
  .view-toggle {
    display: inline-flex; background: #EEF2F1; border-radius: 9px; padding: 3px; gap: 3px;
  }
  .vt-btn {
    border: none; background: transparent; padding: 5px 11px; border-radius: 7px;
    font-size: 12.5px; font-weight: 700; color: var(--muted); cursor: pointer;
  }
  .vt-btn.active { background: #fff; color: var(--primary); box-shadow: 0 1px 3px rgba(0,0,0,0.08); }
  .sheet-toolbar {
    display: flex; flex-wrap: wrap; gap: 8px; align-items: center; justify-content: space-between;
    background: #fff; border: 1px solid var(--border); border-bottom: none;
    border-radius: 12px 12px 0 0; padding: 10px 12px;
  }
  .sheet-toolbar-left, .sheet-toolbar-right { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
  .sheet-search {
    padding: 6px 10px; border: 1px solid var(--border); border-radius: 8px; font-size: 12.5px; width: 190px;
  }
  .sheet-filter {
    padding: 6px 8px; border: 1px solid var(--border); border-radius: 8px; font-size: 12.5px; background: #fff;
  }
  .sheet-wrap {
    width: 100%; overflow: auto; max-height: 68vh; background: #fff;
    border: 1px solid var(--border); border-radius: 0 0 12px 12px;
    box-shadow: var(--shadow); position: relative;
  }
  .excel-tbl {
    border-collapse: separate; border-spacing: 0; width: max-content; min-width: 100%;
    font-size: 13px;
  }
  .excel-tbl thead th {
    position: sticky; top: 0; z-index: 12;
    background: #1B4332; color: #fff; font-weight: 700; font-size: 12.5px;
    padding: 9px 8px; text-align: left; white-space: nowrap;
    border-right: 1px solid rgba(255,255,255,0.16); border-bottom: 2px solid #0F291E;
  }
  .ui-ico {
    width: 13px; height: 13px; display: inline-block; vertical-align: -2px;
    fill: none; stroke: currentColor; stroke-width: 2;
    stroke-linecap: round; stroke-linejoin: round; flex-shrink: 0;
  }
  .excel-tbl thead th.sticky-c0 { left: 0; z-index: 20; width: 114px; min-width: 114px; text-align: center; }
  .excel-tbl thead th.sticky-c1 { left: 114px; z-index: 20; }
  .excel-tbl tbody td {
    border-right: 1px solid #E2E8F0; border-bottom: 1px solid #E2E8F0;
    padding: 0; vertical-align: top; background: #fff;
  }
  .excel-tbl tbody tr:nth-child(even) td { background: #FAFDFB; }
  .excel-tbl tbody tr:hover td { background: #F0F9F4; }
  .excel-tbl tbody tr.row-done td.sticky-c0 { background: #E6F4EA; }
  .excel-tbl tbody td.sticky-c0 {
    position: sticky; left: 0; z-index: 6; width: 114px; min-width: 114px;
    background: #F4F7F6; padding: 5px 6px; text-align: center; vertical-align: middle;
    border-right: 2px solid #CBD5E1;
  }
  .excel-tbl tbody td.sticky-c1 {
    position: sticky; left: 114px; z-index: 5; border-right: 2px solid #CBD5E1;
  }
  .row-ops { display: flex; flex-direction: column; gap: 3px; width: 100%; align-items: stretch; }
  .row-ops-top { display: flex; align-items: center; justify-content: space-between; gap: 3px; }
  .row-ops-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 3px; }
  .row-op-btn {
    border: 1px solid #D1D9D6; background: #fff; color: #334155; border-radius: 5px;
    font-size: 11px; height: 24px; padding: 0 4px; cursor: pointer; line-height: 1;
    display: inline-flex; align-items: center; justify-content: center; box-sizing: border-box;
    min-width: 24px;
  }
  .row-op-btn svg { width: 13px; height: 13px; display: block; }
  .row-op-btn:hover { background: var(--primary-light); border-color: var(--primary); color: var(--primary); }
  .row-op-btn.del:hover { background: #FEE2E2; border-color: #DC2626; color: #DC2626; }
  .cell-inp, .cell-sel, .cell-ta {
    width: 100%; border: none; background: transparent; font-family: inherit; font-size: 13px;
    color: var(--text); padding: 7px 8px; outline: none; display: block;
  }
  .cell-ta { resize: vertical; min-height: 44px; line-height: 1.45; }
  .cell-inp:focus, .cell-sel:focus, .cell-ta:focus {
    background: #EFF6FF; box-shadow: inset 0 0 0 2px #2563EB;
  }
  .cell-chk-wrap {
    display: flex; align-items: center; justify-content: center; min-height: 42px; cursor: pointer;
  }
  .cell-chk-wrap input { width: 17px; height: 17px; accent-color: var(--primary); cursor: pointer; }
  .sheet-footer {
    display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between;
    padding: 10px 12px; background: #F8FAFC; border: 1px solid var(--border); border-top: none;
    border-radius: 0 0 12px 12px; margin-top: -1px; font-size: 12.5px; color: var(--muted);
  }
  .sheet-wrap.has-footer { border-radius: 0; }
  .sheet-hint-bar {
    font-size: 12px; color: var(--muted); padding: 6px 12px; background: #F4F9F6;
    border-left: 1px solid var(--border); border-right: 1px solid var(--border);
    display: flex; flex-wrap: wrap; gap: 12px; align-items: center;
  }
  .picker-item {
    display: flex; justify-content: space-between; align-items: center; gap: 8px;
    padding: 8px 10px; border-bottom: 1px solid #EEF2F1; cursor: pointer;
  }
  .picker-item:hover { background: var(--primary-light); }
  .hub-bar {
    display: flex; gap: 6px; padding: 8px 14px 4px; max-width: 1080px; margin: 0 auto;
    overflow-x: auto; scrollbar-width: none;
  }
  .hub-bar::-webkit-scrollbar { display: none; }
  .hub-pill {
    flex: 1; min-width: 148px; border: 1.5px solid rgba(255,255,255,0.28);
    background: rgba(255,255,255,0.12); color: rgba(255,255,255,0.88);
    border-radius: 10px; padding: 8px 12px; font-size: 13px; font-weight: 800;
    cursor: pointer; text-align: center; transition: all 0.15s; white-space: nowrap;
  }
  .hub-pill:hover { background: rgba(255,255,255,0.22); }
  .hub-pill.active {
    background: #fff; color: var(--primary); border-color: #fff;
    box-shadow: 0 3px 10px rgba(0,0,0,0.16);
  }
  .hub-pill small { display: block; font-size: 10.5px; font-weight: 600; opacity: 0.8; margin-top: 1px; }
  body[data-hub="bigday"] {
    --primary: #9A3412; --primary-mid: #C2410C; --primary-light: #FFEDD5;
  }
  body[data-hub="bigday"] header { background: linear-gradient(135deg, #9A3412 0%, #C2410C 100%); }
  body[data-hub="bigday"] .excel-tbl thead th { background: #9A3412; border-bottom-color: #7C2D12; }
  body[data-hub="escape"] {
    --primary: #3B0764; --primary-mid: #6D28D9; --primary-light: #F3E8FF;
  }
  body[data-hub="escape"] header { background: linear-gradient(135deg, #3B0764 0%, #5B21B6 100%); }
  body[data-hub="escape"] .excel-tbl thead th { background: #3B0764; border-bottom-color: #2E1065; }
  .hub-cat-chips { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 10px; }
  .proj-fields-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 8px; background: #F8FBF9; border: 1px solid var(--border); border-radius: 10px; padding: 10px 12px; margin-top: 4px; }
  .pf-item { display: flex; flex-direction: column; gap: 3px; }
  .pf-item label { font-size: 11px; font-weight: 700; color: var(--muted); }
  .pf-item input, .pf-item textarea { width: 100%; border: 1px solid var(--border); border-radius: 7px; padding: 5px 8px; font-size: 12.5px; font-family: inherit; background: #fff; color: var(--text); }
  .pf-item input:focus, .pf-item textarea:focus { outline: none; border-color: var(--primary-mid); background: #FFFEF5; }
  .sub-panel { background: var(--card); border: 1px solid var(--border); border-radius: 14px; padding: 14px; margin-top: 14px; box-shadow: 0 2px 8px rgba(0,0,0,0.03); }
  .sub-panel-head { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; margin-bottom: 10px; }
  .sub-panel-head h3 { font-size: 15px; font-weight: 800; color: var(--primary); margin: 0; }
  .budget-total-pill { background: #FEF3C7; color: #92400E; padding: 4px 10px; border-radius: 999px; font-size: 13px; font-weight: 800; }
  .ref-details { border: 1px solid var(--border); border-radius: 10px; background: #FAFCFB; margin-bottom: 8px; overflow: hidden; }
  .ref-details summary { padding: 10px 12px; font-size: 13px; font-weight: 700; color: var(--primary); cursor: pointer; list-style: none; display: flex; justify-content: space-between; align-items: center; }
  .ref-details summary::-webkit-details-marker { display: none; }
  .ref-details[open] summary { border-bottom: 1px solid var(--border); background: #F1F6F3; }
  .ref-body { padding: 10px 12px; font-size: 12.5px; line-height: 1.65; color: var(--text); }
  .ref-grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 10px; }
  .ref-card { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 9px 11px; }
  .ref-card h4 { font-size: 12.5px; font-weight: 800; color: var(--primary-mid); margin: 0 0 6px; display: flex; justify-content: space-between; align-items: center; }
  .ref-list { margin: 0; padding-left: 18px; font-size: 12.5px; }
  .ref-list li { margin-bottom: 3px; }
  .doc-sheet { background: #fff; border: 1px solid var(--border); border-radius: 14px; padding: 22px 26px; box-shadow: 0 2px 10px rgba(0,0,0,0.04); max-width: 960px; margin: 0 auto; }
  .doc-title-row { display: flex; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap; border-bottom: 2px solid #E2ECE6; padding-bottom: 12px; margin-bottom: 16px; }
  .doc-title-inp { font-size: 20px; font-weight: 800; color: var(--primary); border: 1px solid transparent; border-radius: 8px; padding: 4px 8px; flex: 1; min-width: 220px; background: transparent; font-family: inherit; }
  .doc-title-inp:hover, .doc-title-inp:focus { border-color: var(--border); background: #FFFEF5; outline: none; }
  .doc-meta-list { list-style: disc; padding-left: 22px; margin: 0 0 16px; display: flex; flex-direction: column; gap: 8px; }
  .doc-meta-list li { font-size: 14px; color: var(--text); }
  .doc-meta-row { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
  .doc-meta-row strong { min-width: 78px; color: var(--primary); font-size: 13.5px; }
  .doc-inline-inp { flex: 1; min-width: 200px; border: 1px solid var(--border); border-radius: 7px; padding: 5px 9px; font-size: 13.5px; font-family: inherit; background: #FAFCFB; }
  .doc-inline-inp:focus { outline: none; border-color: var(--primary-mid); background: #FFFEF5; }
  .doc-sec-head { font-size: 15px; font-weight: 800; color: var(--primary); margin: 18px 0 8px; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }
  .doc-act-item { border-left: 3px solid #D64045; background: #FFFDFD; border-top: 1px solid #F1E4E4; border-right: 1px solid #F1E4E4; border-bottom: 1px solid #F1E4E4; border-radius: 0 10px 10px 0; padding: 10px 12px; margin-bottom: 8px; }
  .doc-act-top { display: flex; align-items: center; gap: 8px; margin-bottom: 6px; }
  .doc-act-label { font-weight: 800; color: #C1121F; border: 1px solid #F1D3D3; border-radius: 6px; padding: 4px 8px; font-size: 13.5px; width: 190px; background: #FFF7F7; font-family: inherit; }
  .doc-act-body { width: 100%; min-height: 54px; border: 1px solid var(--border); border-radius: 7px; padding: 7px 9px; font-size: 13.5px; font-family: inherit; line-height: 1.55; resize: vertical; background: #fff; }
  .doc-act-body:focus, .doc-act-label:focus { outline: none; border-color: var(--primary-mid); background: #FFFEF5; }
  .doc-q-row { display: flex; align-items: flex-start; gap: 8px; margin-bottom: 6px; }
  .doc-q-num { font-weight: 800; color: var(--primary-mid); min-width: 26px; padding-top: 6px; font-size: 13px; text-align: right; }
  .doc-hl-cyan { display: inline-block; background: #00E5FF; color: #000; font-weight: 800; padding: 2px 8px; border-radius: 4px; font-size: 13.5px; }
  .doc-hl-yellow { display: inline-block; background: #FFE600; color: #000; font-weight: 800; padding: 2px 8px; border-radius: 4px; font-size: 13.5px; }
  .wb-tabs { display: flex; gap: 6px; overflow-x: auto; padding: 4px 2px 0; margin-bottom: -1px; position: relative; z-index: 2; }
  .wb-tab { border: 1px solid var(--border); border-bottom: none; background: #EEF4F0; color: var(--muted); padding: 8px 14px; border-radius: 10px 10px 0 0; font-size: 13px; font-weight: 700; cursor: pointer; white-space: nowrap; transition: all .15s; }
  .wb-tab:hover { background: #E2ECE6; color: var(--primary); }
  .wb-tab.active { background: #fff; color: var(--primary); border-color: var(--border); box-shadow: 0 -2px 6px rgba(0,0,0,0.04); }
  .wb-body { background: #fff; border: 1px solid var(--border); border-radius: 0 12px 12px 12px; padding: 14px; box-shadow: 0 2px 8px rgba(0,0,0,0.03); }
    .btn { display: inline-flex; align-items: center; justify-content: center; gap: 4px; box-sizing: border-box; line-height: 1.25; }
  .wb-sub-title .btn { flex: 0 0 auto; width: auto; min-width: max-content; white-space: nowrap; }
  .wb-tab { flex: 0 0 auto; white-space: nowrap; }
.wb-sub-title { font-size: 14px; font-weight: 800; color: var(--primary); margin: 14px 0 8px; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }
  :root {
    --bg: #F3F5F8;
    --surface: #FFFFFF;
    --card: #FFFFFF;
    --primary: #145D5A;
    --primary-mid: #1F7A75;
    --primary-light: #E6F4F2;
    --text: #0F172A;
    --muted: #64748B;
    --border: #E2E8F0;
    --shadow-sm: 0 1px 2px rgba(15, 23, 42, 0.04), 0 1px 3px rgba(15, 23, 42, 0.06);
    --shadow-md: 0 4px 12px rgba(15, 23, 42, 0.06), 0 1px 3px rgba(15, 23, 42, 0.04);
    --shadow-lg: 0 18px 40px rgba(15, 23, 42, 0.14), 0 4px 12px rgba(15, 23, 42, 0.06);
    --radius-card: 16px;
  }
  body {
    background: var(--bg);
    color: var(--text);
    font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "PingFang TC", "Noto Sans TC", "Microsoft JhengHei", sans-serif;
    -webkit-font-smoothing: antialiased;
  }
  body[data-hub="outdoor"] header {
    background: linear-gradient(135deg, #0D4442 0%, #166561 52%, #248F86 100%);
  }
  body[data-hub="bigday"] header {
    background: linear-gradient(135deg, #7C2D12 0%, #C2410C 55%, #EA580C 100%);
  }
  body[data-hub="bigday"] { --primary: #C2410C; --primary-mid: #EA580C; --primary-light: #FFF3ED; }
  body[data-hub="escape"] header {
    background: linear-gradient(135deg, #1E1B4B 0%, #312E81 55%, #4F46E5 100%);
  }
  body[data-hub="escape"] { --primary: #3730A3; --primary-mid: #4F46E5; --primary-light: #EEF2FF; }
  body[data-hub="props"] header {
    background: linear-gradient(135deg, #292524 0%, #44403C 55%, #78716C 100%);
  }
  body[data-hub="props"] { --primary: #B45309; --primary-mid: #D97706; --primary-light: #FEF3C7; }
  header {
    padding: 14px 16px 12px;
    box-shadow: 0 8px 28px rgba(15, 23, 42, 0.16);
    border-bottom: 1px solid rgba(255,255,255,0.12);
    transition: background 0.3s ease;
  }
  .hub-bar {
    display: grid !important;
    grid-template-columns: repeat(4, minmax(0, 1fr));
    gap: 8px;
    max-width: 1080px;
    margin: 0 auto 12px;
    background: rgba(15, 23, 42, 0.22);
    padding: 5px;
    border-radius: 14px;
    backdrop-filter: blur(8px);
  }
  @media (max-width: 720px) {
    .hub-bar {
      display: flex !important;
      overflow-x: auto;
      scrollbar-width: none;
    }
    .hub-bar::-webkit-scrollbar { display: none; }
    .hub-pill { min-width: 155px; flex-shrink: 0; }
  }
  .hub-pill {
    border: 1px solid transparent;
    background: transparent;
    color: rgba(255,255,255,0.82);
    border-radius: 10px;
    padding: 8px 11px;
    text-align: left;
    cursor: pointer;
    transition: all 0.2s ease;
    font-size: 13.5px;
    font-weight: 700;
    line-height: 1.3;
  }
  .hub-pill small {
    display: block;
    font-size: 11px;
    font-weight: 500;
    opacity: 0.78;
    margin-top: 2px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .hub-pill:hover { background: rgba(255,255,255,0.12); color: #fff; }
  .hub-pill.active {
    background: #FFFFFF;
    color: #0F172A;
    box-shadow: 0 4px 12px rgba(15, 23, 42, 0.18);
  }
  .hub-pill.active small { color: #64748B; opacity: 1; }
  .header-top { max-width: 1080px; }
  header h1 { font-size: 19px; font-weight: 800; letter-spacing: -0.01em; }
  .stats-pill {
    background: rgba(255,255,255,0.18);
    border: 1px solid rgba(255,255,255,0.22);
    font-weight: 600;
    padding: 3px 10px;
  }
  .hdr-btn {
    padding: 7px 13px;
    font-size: 12.5px;
    border-radius: 10px;
    transition: transform 0.15s ease, box-shadow 0.15s ease, background 0.15s ease;
  }
  .hdr-btn:hover { transform: translateY(-1px); }
  .hdr-btn-smart {
    background: rgba(255,255,255,0.16);
    color: #fff;
    border: 1px solid rgba(255,255,255,0.34);
    display: inline-flex;
    align-items: center;
    gap: 6px;
  }
  .hdr-btn-smart kbd {
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-size: 10.5px;
    background: rgba(15,23,42,0.28);
    padding: 1px 5px;
    border-radius: 5px;
    font-weight: 700;
  }
  .tabs {
    max-width: 1080px;
    display: flex;
    gap: 6px;
    margin-top: 10px;
  }
  .tab-btn {
    flex: 1;
    border-radius: 11px;
    padding: 9px 10px;
    font-size: 13px;
    background: rgba(255,255,255,0.14);
    border: 1px solid rgba(255,255,255,0.12);
  }
  .tab-btn:hover { background: rgba(255,255,255,0.22); }
  .tab-btn.active {
    background: #fff;
    color: var(--primary);
    box-shadow: 0 3px 10px rgba(15, 23, 42, 0.14);
  }
  main { max-width: 1080px; padding: 18px 16px 32px; }
  .cards { gap: 14px; }
  .card {
    border-radius: var(--radius-card);
    border: 1px solid var(--border);
    box-shadow: var(--shadow-sm);
    padding: 16px 17px;
    transition: transform 0.18s ease, box-shadow 0.18s ease, border-color 0.18s ease;
  }
  .card:hover {
    transform: translateY(-2px);
    box-shadow: var(--shadow-md);
    border-color: color-mix(in srgb, var(--primary) 32%, var(--border));
  }
  .card-title { font-size: 16px; font-weight: 800; letter-spacing: -0.01em; color: #0F172A; }
  .search-wrap { position: relative; gap: 8px; margin-bottom: 12px; }
  .search-input {
    border-radius: 14px;
    border: 1.5px solid var(--border);
    padding: 12px 16px;
    font-size: 15px;
    box-shadow: var(--shadow-sm);
    transition: border-color 0.18s ease, box-shadow 0.18s ease;
  }
  .search-input:focus {
    border-color: var(--primary);
    box-shadow: 0 0 0 4px color-mix(in srgb, var(--primary) 14%, transparent);
  }
  .filter-toggle, .sort-bar, .adv-panel {
    border-radius: 14px;
    box-shadow: var(--shadow-sm);
  }
  .chip, .pillar-btn {
    border-radius: 999px;
    transition: all 0.15s ease;
  }
  .chip:hover, .pillar-btn:hover { border-color: var(--primary-mid); }
  .modal-backdrop {
    background: rgba(15, 23, 42, 0.48);
    backdrop-filter: blur(5px);
  }
  .modal {
    border-radius: 20px;
    box-shadow: var(--shadow-lg);
    border: 1px solid rgba(255,255,255,0.6);
  }
  .cart-bar {
    background: rgba(255, 255, 255, 0.92);
    backdrop-filter: blur(14px);
    border-top: 1px solid var(--border);
    box-shadow: 0 -6px 24px rgba(15, 23, 42, 0.08);
  }
  .smart-dd {
    display: none;
    position: absolute;
    top: calc(100% + 6px);
    left: 0;
    right: 0;
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 16px;
    box-shadow: var(--shadow-lg);
    z-index: 60;
    max-height: 70vh;
    overflow-y: auto;
    padding: 10px;
  }
  .smart-dd.open { display: block; }
  .smart-sec-title {
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 11.5px;
    font-weight: 800;
    color: var(--muted);
    letter-spacing: 0.04em;
    padding: 6px 10px 4px;
    text-transform: uppercase;
  }
  .smart-sec-title.sim-title {
    color: var(--primary);
    margin-top: 6px;
    border-top: 1px dashed var(--border);
    padding-top: 10px;
  }
  .smart-item {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    padding: 9px 11px;
    border-radius: 11px;
    cursor: pointer;
    transition: background 0.12s ease;
  }
  .smart-item:hover, .smart-item.kbd-active {
    background: var(--primary-light);
  }
  .smart-item-main { min-width: 0; flex: 1; }
  .smart-item-name {
    font-size: 14px;
    font-weight: 700;
    color: #0F172A;
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
  }
  .smart-item-name mark {
    background: #FEF08A;
    color: #0F172A;
    padding: 0 2px;
    border-radius: 4px;
  }
  .smart-item-sub {
    font-size: 12px;
    color: var(--muted);
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    margin-top: 2px;
  }
  .smart-badge {
    font-size: 11px;
    font-weight: 700;
    padding: 2px 8px;
    border-radius: 999px;
    white-space: nowrap;
    background: #F1F5F9;
    color: #334155;
  }
  .smart-badge.sim-why {
    background: var(--primary-light);
    color: var(--primary);
  }
  .smart-footer {
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 11.5px;
    color: var(--muted);
    padding: 8px 10px 2px;
    border-top: 1px solid #F1F5F9;
    margin-top: 6px;
  }
  .spotlight-modal {
    max-width: 680px !important;
    padding: 16px !important;
  }
  .spotlight-inp {
    width: 100%;
    padding: 13px 16px;
    font-size: 16px;
    font-weight: 600;
    border: 2px solid var(--primary);
    border-radius: 14px;
    outline: none;
    background: #F8FAFC;
    color: #0F172A !important;
    caret-color: var(--primary);
    color-scheme: light;
  }
  .spotlight-inp::placeholder { color: #64748B; opacity: 1; }
  body.dark-mode .spotlight-inp,
  body[data-theme="dark"] .spotlight-inp {
    background: #1E293B;
    color: #F1F5F9 !important;
    border-color: var(--primary);
    color-scheme: dark;
  }
  body.dark-mode .spotlight-inp::placeholder,
  body[data-theme="dark"] .spotlight-inp::placeholder { color: #94A3B8; }
  body:not(.dark-mode):not([data-theme="dark"]) input,
  body:not(.dark-mode):not([data-theme="dark"]) textarea,
  body:not(.dark-mode):not([data-theme="dark"]) select {
    color: var(--ink);
    color-scheme: light;
  }
  .spotlight-results {
    margin-top: 10px;
    max-height: 60vh;
    overflow-y: auto;
  }
  .sim-box {
    margin-top: 16px;
    padding: 14px;
    background: #F8FAFC;
    border: 1px solid var(--border);
    border-radius: 14px;
  }
  .sim-box-title {
    font-size: 13.5px;
    font-weight: 800;
    color: var(--primary);
    margin-bottom: 10px;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .sim-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
    gap: 8px;
  }
  .sim-card {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 11px;
    padding: 10px 12px;
    cursor: pointer;
    transition: all 0.15s ease;
    text-align: left;
  }
  .sim-card:hover {
    border-color: var(--primary);
    transform: translateY(-1px);
    box-shadow: var(--shadow-sm);
  }
  .sim-card-name { font-size: 13.5px; font-weight: 700; color: #0F172A; margin-bottom: 4px; }
  .sim-card-why { font-size: 11.5px; color: var(--primary); font-weight: 600; }
  .sim-card-meta { font-size: 11px; color: var(--muted); margin-top: 3px; }
  .vault-hero {
    background: linear-gradient(135deg, #FFFBEB 0%, #FEF3C7 100%);
    border: 1px solid #FDE68A;
    border-radius: 16px;
    padding: 16px 18px;
    margin-bottom: 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 14px;
    flex-wrap: wrap;
  }
  .vault-hero h2 { margin: 0 0 4px; font-size: 17px; color: #78350F; }
  .vault-hero p { margin: 0; font-size: 13px; color: #92400E; max-width: 640px; }
  .vault-kpis {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
    gap: 10px;
    margin-bottom: 14px;
  }
  .vault-kpi {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 12px 14px;
    box-shadow: var(--shadow-sm);
  }
  .vault-kpi-label { font-size: 12px; color: var(--muted); font-weight: 600; }
  .vault-kpi-val { font-size: 22px; font-weight: 800; color: #0F172A; margin-top: 2px; }
  .vault-toolbar {
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
    align-items: center;
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 10px 12px;
    margin-bottom: 12px;
    box-shadow: var(--shadow-sm);
  }
  .vault-empty {
    background: #FFFFFF;
    border: 2px dashed #CBD5E1;
    border-radius: 18px;
    padding: 40px 20px;
    text-align: center;
  }
  .vault-empty-icon { font-size: 40px; margin-bottom: 8px; }
  .vault-empty h3 { margin: 0 0 6px; font-size: 17px; color: #0F172A; }
  .vault-empty p { margin: 0 auto 18px; font-size: 13.5px; color: var(--muted); max-width: 480px; }
  .vault-empty-actions { display: flex; gap: 10px; justify-content: center; flex-wrap: wrap; }
  /* Refined high-taste status pills & indicator dots (replaces crude traffic-light emojis) */
  .v-dot {
    display: inline-block; width: 8px; height: 8px; border-radius: 50%;
    vertical-align: middle; margin-right: 6px; flex: 0 0 auto;
  }
  .v-dot-ok { background: #10B981; box-shadow: 0 0 0 3px rgba(16, 185, 129, 0.18); }
  .v-dot-warn { background: #F59E0B; box-shadow: 0 0 0 3px rgba(245, 158, 11, 0.18); }
  .v-dot-bad { background: #EF4444; box-shadow: 0 0 0 3px rgba(239, 68, 68, 0.18); }
  .v-dot-loan { background: #3B82F6; box-shadow: 0 0 0 3px rgba(59, 130, 246, 0.18); }
  .vault-status-sel {
    font-weight: 700 !important;
    border-radius: 999px !important;
    padding: 5px 10px 5px 24px !important;
    font-size: 12.5px !important;
    background-repeat: no-repeat !important;
    background-position: 10px center !important;
    background-size: 7px 7px !important;
    cursor: pointer;
    transition: background-color .15s ease, border-color .15s ease;
  }
  .vault-status-sel.st-ok {
    background-color: #ECFDF5 !important; border-color: #A7F3D0 !important; color: #047857 !important;
    background-image: radial-gradient(circle, #10B981 62%, transparent 66%) !important;
  }
  .vault-status-sel.st-warn {
    background-color: #FFFBEB !important; border-color: #FDE68A !important; color: #B45309 !important;
    background-image: radial-gradient(circle, #F59E0B 62%, transparent 66%) !important;
  }
  .vault-status-sel.st-bad {
    background-color: #FEF2F2 !important; border-color: #FECACA !important; color: #B91C1C !important;
    background-image: radial-gradient(circle, #EF4444 62%, transparent 66%) !important;
  }
  .vault-status-sel.st-loan {
    background-color: #EFF6FF !important; border-color: #BFDBFE !important; color: #1D4ED8 !important;
    background-image: radial-gradient(circle, #3B82F6 62%, transparent 66%) !important;
  }
  body[data-theme="dark"] .vault-status-sel.st-ok,
  body.dark-mode .vault-status-sel.st-ok {
    background-color: rgba(16, 185, 129, 0.14) !important; border-color: rgba(16, 185, 129, 0.35) !important; color: #6EE7B7 !important;
  }
  body[data-theme="dark"] .vault-status-sel.st-warn,
  body.dark-mode .vault-status-sel.st-warn {
    background-color: rgba(245, 158, 11, 0.14) !important; border-color: rgba(245, 158, 11, 0.35) !important; color: #FCD34D !important;
  }
  body[data-theme="dark"] .vault-status-sel.st-bad,
  body.dark-mode .vault-status-sel.st-bad {
    background-color: rgba(239, 68, 68, 0.14) !important; border-color: rgba(239, 68, 68, 0.35) !important; color: #FCA5A5 !important;
  }
  body[data-theme="dark"] .vault-status-sel.st-loan,
  body.dark-mode .vault-status-sel.st-loan {
    background-color: rgba(59, 130, 246, 0.14) !important; border-color: rgba(59, 130, 246, 0.35) !important; color: #93C5FD !important;
  }
  .vault-subtabs {
    display: flex; gap: 8px; margin: 0 0 14px; flex-wrap: wrap;
    border-bottom: 1px solid var(--border); padding-bottom: 10px;
  }
  .vault-subtab {
    padding: 9px 16px; border-radius: 999px; border: 1px solid var(--border);
    background: var(--surface, #fff); color: var(--text); font-size: 13.5px; font-weight: 700;
    cursor: pointer; transition: all .15s ease; min-height: 40px;
    display: inline-flex; align-items: center; gap: 6px;
  }
  .vault-subtab.active {
    background: var(--primary); color: #fff; border-color: var(--primary);
    box-shadow: 0 2px 8px rgba(15, 118, 110, 0.22);
  }
  .vault-subtab .v-badge {
    font-size: 11.5px; padding: 1px 7px; border-radius: 999px;
    background: rgba(15, 23, 42, 0.08); color: inherit;
  }
  .vault-subtab.active .v-badge { background: rgba(255, 255, 255, 0.22); color: #fff; }
  .trip-head-card {
    background: var(--surface, #fff); border: 1px solid var(--border);
    border-radius: 14px; padding: 14px 16px; margin-bottom: 14px;
    display: flex; flex-direction: column; gap: 10px;
  }
  .trip-mode-bar { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
  .trip-mode-btn {
    padding: 9px 15px; border-radius: 10px; border: 1px solid var(--border);
    background: var(--surface-2, #F8FAFC); color: var(--text);
    font-size: 13.5px; font-weight: 700; cursor: pointer; min-height: 40px;
  }
  .trip-mode-btn.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .trip-box-card {
    background: var(--surface, #fff); border: 1px solid var(--border);
    border-radius: 14px; margin-bottom: 12px; overflow: hidden;
  }
  .trip-box-head {
    padding: 10px 14px; background: var(--surface-2, #F8FAFC);
    border-bottom: 1px solid var(--border);
    display: flex; align-items: center; justify-content: space-between; gap: 10px; flex-wrap: wrap;
    font-weight: 800; font-size: 14px; color: var(--text);
  }
  .trip-box-head.box-done { background: #ECFDF5; color: #065F46; }
  .trip-item-row {
    display: flex; align-items: center; gap: 10px; padding: 10px 14px;
    border-bottom: 1px solid var(--border); flex-wrap: wrap;
  }
  .trip-item-row:last-child { border-bottom: none; }
  .trip-item-row.st-returned { background: rgba(16, 185, 129, 0.06); }
  .trip-item-row.st-consumed { background: rgba(245, 158, 11, 0.08); }
  .trip-item-row.st-damaged { background: rgba(239, 68, 68, 0.08); }
  .trip-pick-chk { width: 24px; height: 24px; accent-color: var(--primary); cursor: pointer; flex: 0 0 auto; }
  .trip-status-group { display: flex; gap: 6px; flex-wrap: wrap; margin-left: auto; }
  .trip-status-btn {
    padding: 6px 11px; border-radius: 8px; border: 1px solid var(--border);
    background: var(--surface, #fff); color: var(--text);
    font-size: 12.5px; font-weight: 700; cursor: pointer; min-height: 36px;
  }
  .trip-status-btn.on-returned { background: #059669; color: #fff; border-color: #059669; }
  .trip-status-btn.on-consumed { background: #D97706; color: #fff; border-color: #D97706; }
  .trip-status-btn.on-damaged { background: #DC2626; color: #fff; border-color: #DC2626; }
  .vault-pull-btn {
    padding: 5px 10px; border-radius: 8px; border: 1px solid var(--primary);
    background: transparent; color: var(--primary); font-size: 12px; font-weight: 700;
    cursor: pointer; white-space: nowrap; min-height: 32px;
  }
  .vault-pull-btn.pulled { background: var(--primary); color: #fff; }
  body[data-theme="dark"] .trip-box-head.box-done,
  body.dark-mode .trip-box-head.box-done { background: rgba(16, 185, 129, 0.16); color: #6EE7B7; }
  body[data-theme="dark"] .vault-subtab,
  body.dark-mode .vault-subtab,
  body[data-theme="dark"] .trip-head-card,
  body.dark-mode .trip-head-card,
  body[data-theme="dark"] .trip-box-card,
  body.dark-mode .trip-box-card,
  body[data-theme="dark"] .trip-status-btn,
  body.dark-mode .trip-status-btn {
    background: var(--surface, #1E293B); border-color: var(--border); color: var(--text);
  }
  @media (max-width: 720px) {
    .trip-status-group { width: 100%; margin-left: 0; }
    .trip-status-btn { flex: 1 1 auto; min-height: 40px; }
  }

  .vault-table-wrap {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 14px;
    overflow-x: auto;
    box-shadow: var(--shadow-sm);
  }
  .vault-table {
    width: 100%;
    border-collapse: collapse;
    min-width: 820px;
    font-size: 13px;
  }
  .vault-table th {
    background: #F8FAFC;
    color: #475569;
    font-weight: 700;
    text-align: left;
    padding: 10px 10px;
    border-bottom: 1px solid var(--border);
    white-space: nowrap;
  }
  .vault-table td {
    padding: 6px 8px;
    border-bottom: 1px solid #F1F5F9;
    vertical-align: middle;
  }
  .vault-table tr:hover td { background: #FFFBEB55; }
  .vault-inp {
    width: 100%;
    border: 1px solid transparent;
    background: transparent;
    border-radius: 7px;
    padding: 6px 8px;
    font-size: 13px;
    color: #0F172A;
    font-family: inherit;
  }
  .vault-inp:hover { border-color: #E2E8F0; background: #F8FAFC; }
  .vault-inp:focus { border-color: var(--primary); background: #FFFFFF; outline: none; }
  .card {
    display: flex;
    flex-direction: column;
  }
  .card-actions {
    margin-top: auto;
    padding-top: 10px;
  }
  @keyframes skelShimmer {
    0% { background-position: -400px 0; }
    100% { background-position: 400px 0; }
  }
  .skel-card {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: var(--radius-card);
    padding: 16px 17px;
    box-shadow: var(--shadow-sm);
    display: flex;
    flex-direction: column;
    gap: 10px;
    min-height: 176px;
  }
  .skel-bar {
    border-radius: 8px;
    background: linear-gradient(90deg, #EEF2F6 25%, #F8FAFC 50%, #EEF2F6 75%);
    background-size: 800px 100%;
    animation: skelShimmer 1.3s ease-in-out infinite;
  }
  .skel-row { display: flex; gap: 8px; align-items: center; }
  .skel-pill { height: 22px; width: 68px; border-radius: 999px; }
  .skel-title { height: 20px; width: 72%; }
  .skel-line { height: 13px; width: 100%; }
  .skel-line.short { width: 64%; }
  .skel-foot { display: flex; gap: 8px; margin-top: auto; padding-top: 6px; }
  .skel-btn { height: 34px; flex: 1; border-radius: 10px; }
  .density-toggle {
    display: inline-flex;
    background: #E2E8F0;
    padding: 3px;
    border-radius: 10px;
    gap: 2px;
  }
  .density-btn {
    border: none;
    background: transparent;
    color: #475569;
    font-size: 12px;
    font-weight: 700;
    padding: 4px 10px;
    border-radius: 7px;
    cursor: pointer;
    transition: all 0.15s ease;
  }
  .density-btn.active {
    background: #FFFFFF;
    color: var(--primary);
    box-shadow: 0 1px 3px rgba(15,23,42,0.12);
  }
  .result-bar-right {
    display: flex;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
  }
  body.compact-cards .cards {
    grid-template-columns: repeat(auto-fill, minmax(236px, 1fr));
    gap: 10px;
  }
  body.compact-cards .card {
    padding: 12px 13px;
    border-radius: 13px;
  }
  body.compact-cards .card-title {
    font-size: 14.5px;
    line-height: 1.3;
  }
  body.compact-cards .aliases,
  body.compact-cards .summary,
  body.compact-cards .card-meta {
    display: none !important;
  }
  body.compact-cards .badges {
    margin: 6px 0 4px;
    gap: 4px;
  }
  body.compact-cards .badge {
    font-size: 11px;
    padding: 2px 7px;
  }
  body.compact-cards .card-actions {
    padding-top: 8px;
    gap: 6px;
  }
  body.compact-cards .card-actions .btn {
    padding: 6px 8px;
    font-size: 12px;
  }
  .skel-table-wrap {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 14px;
    box-shadow: var(--shadow-sm);
    display: flex;
    flex-direction: column;
    gap: 10px;
  }
  .skel-tr {
    display: grid;
    grid-template-columns: 110px 1.2fr 1.6fr 120px;
    gap: 12px;
    align-items: center;
  }
  .skel-td {
    height: 16px;
    border-radius: 6px;
    background: linear-gradient(90deg, #EEF2F6 25%, #F8FAFC 50%, #EEF2F6 75%);
    background-size: 800px 100%;
    animation: skelShimmer 1.1s ease-in-out infinite;
  }
  @media (min-width: 960px) {
    header {
      position: fixed;
      top: 0;
      left: 0;
      bottom: 0;
      width: 256px;
      padding: 12px 12px 12px;
      display: flex;
      flex-direction: column;
      overflow-y: auto;
      z-index: 40;
      border-bottom: none;
      border-right: 1px solid rgba(255,255,255,0.14);
      box-shadow: 4px 0 24px rgba(15, 23, 42, 0.14);
    }
    .header-top {
      order: 1;
      flex-direction: column;
      align-items: stretch;
      margin: 0 0 10px;
      gap: 6px;
      width: 100%;
    }
    .header-title-wrap {
      flex-direction: column;
      gap: 6px;
    }
    header h1 {
      font-size: 17px;
      line-height: 1.3;
    }
    .stats-pill {
      align-self: flex-start;
    }
    .header-actions {
      order: 4;
      flex-direction: column;
      align-items: stretch;
      gap: 7px;
      margin-top: 6px;
    }
    .hdr-btn {
      width: 100%;
      justify-content: center;
      text-align: center;
      padding: 7px 10px;
      font-size: 12.5px;
    }
    .hub-bar {
      order: 2;
      display: flex !important;
      flex-direction: column;
      gap: 5px;
      width: 100%;
      margin: 0 0 14px;
      padding: 6px;
    }
    .hub-pill {
      width: 100%;
      padding: 9px 11px;
    }
    .tabs {
      order: 3;
      flex-direction: column;
      width: 100%;
      margin: 0 0 auto;
      padding-top: 12px;
      border-top: 1px solid rgba(255,255,255,0.16);
      gap: 6px;
    }
    .tab-btn {
      width: 100%;
      text-align: left;
      padding: 9px 12px;
      flex: none;
    }
    main {
      margin-left: 256px;
      max-width: none;
      padding: 20px 28px 92px;
    }
    body.wide-sheet main {
      max-width: none;
      padding: 18px 24px 92px;
    }
    .cart-bar {
      left: 256px;
      right: 0;
      width: auto;
    }
  }
  .stage-bar {
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
    margin: 12px 0;
    background: #FFFFFF;
    padding: 6px;
    border-radius: 14px;
    border: 1px solid var(--border);
    box-shadow: var(--shadow-sm);
  }
  .stage-btn {
    flex: 1;
    min-width: 170px;
    border: 1px solid transparent;
    background: transparent;
    color: #475569;
    border-radius: 10px;
    padding: 9px 12px;
    font-size: 13px;
    font-weight: 700;
    cursor: pointer;
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 6px;
    transition: all 0.15s ease;
  }
  .stage-btn:hover { background: #F1F5F9; color: #0F172A; }
  .stage-btn.active {
    background: var(--primary);
    color: #FFFFFF;
    box-shadow: 0 3px 10px color-mix(in srgb, var(--primary) 26%, transparent);
  }
  .stage-pill {
    font-size: 11px;
    padding: 1px 7px;
    border-radius: 999px;
    background: rgba(15, 23, 42, 0.08);
    color: inherit;
  }
  .stage-btn.active .stage-pill {
    background: rgba(255, 255, 255, 0.24);
    color: #FFFFFF;
  }
  .stage-callout {
    background: #F0FDF9;
    border: 1px solid #99F6E4;
    color: #115E59;
    border-radius: 12px;
    padding: 10px 14px;
    font-size: 13px;
    margin-bottom: 10px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
  }
  .stage-callout.approved-banner {
    background: #EFF6FF;
    border-color: #BFDBFE;
    color: #1E40AF;
  }
  .mtg-shell {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 16px;
    box-shadow: var(--shadow-sm);
    padding: 18px 20px;
  }
  .mtg-top {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
    padding-bottom: 12px;
    border-bottom: 1px solid var(--border);
    margin-bottom: 14px;
  }
  .mtg-tabs {
    display: flex;
    gap: 6px;
    flex-wrap: wrap;
    align-items: center;
  }
  .mtg-tab {
    border: 1px solid var(--border);
    background: #F8FAFC;
    color: #334155;
    border-radius: 999px;
    padding: 6px 13px;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
    transition: all 0.15s ease;
  }
  .mtg-tab.active {
    background: var(--primary);
    color: #FFFFFF;
    border-color: var(--primary);
  }
  .mtg-meta-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
    gap: 10px;
    background: #F8FAFC;
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 12px;
    margin-bottom: 14px;
  }
  .mtg-field label {
    display: block;
    font-size: 11.5px;
    font-weight: 700;
    color: var(--muted);
    margin-bottom: 4px;
  }
  .mtg-field input, .mtg-sec textarea {
    width: 100%;
    border: 1px solid #CBD5E1;
    border-radius: 9px;
    padding: 8px 10px;
    font-size: 13.5px;
    font-family: inherit;
    color: #0F172A;
    background: #FFFFFF;
    line-height: 1.55;
  }
  .mtg-field input:focus, .mtg-sec textarea:focus {
    border-color: var(--primary);
    outline: none;
    box-shadow: 0 0 0 3px color-mix(in srgb, var(--primary) 14%, transparent);
  }
  .mtg-sections {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(320px, 1fr));
    gap: 12px;
  }
  .mtg-sec {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 12px 14px;
  }
  .mtg-sec-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 6px;
  }
  .mtg-sec-title {
    font-size: 13.5px;
    font-weight: 800;
    color: var(--primary);
  }
  body[data-hub="calendar"] header {
    background: linear-gradient(135deg, #1E3A8A 0%, #1D4ED8 55%, #3B82F6 100%);
  }
  body[data-hub="calendar"] { --primary: #1D4ED8; --primary-mid: #2563EB; --primary-light: #EFF6FF; }
  @media (min-width: 721px) and (max-width: 959px) {
    .hub-bar { grid-template-columns: repeat(5, minmax(0, 1fr)); }
  }
  .cal-hero {
    background: linear-gradient(135deg, #EFF6FF 0%, #DBEAFE 100%);
    border: 1px solid #BFDBFE;
    border-radius: 16px;
    padding: 16px 18px;
    margin-bottom: 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 14px;
    flex-wrap: wrap;
  }
  .cal-hero h2 { margin: 0 0 4px; font-size: 17px; color: #1E3A8A; }
  .cal-hero p { margin: 0; font-size: 13px; color: #1E40AF; max-width: 640px; }
  .cal-months-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(245px, 1fr));
    gap: 12px;
  }
  .cal-month-card {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 15px;
    padding: 12px 13px;
    box-shadow: var(--shadow-sm);
    display: flex;
    flex-direction: column;
    gap: 8px;
    min-height: 150px;
  }
  .cal-month-card.has-ev {
    border-color: #BFDBFE;
  }
  .cal-month-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding-bottom: 6px;
    border-bottom: 1px solid #F1F5F9;
  }
  .cal-month-name {
    font-size: 14.5px;
    font-weight: 800;
    color: #0F172A;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .cal-month-add {
    border: 1px solid var(--border);
    background: #F8FAFC;
    color: var(--primary);
    border-radius: 7px;
    padding: 2px 8px;
    font-size: 12px;
    font-weight: 700;
    cursor: pointer;
  }
  .cal-month-add:hover { background: var(--primary-light); border-color: var(--primary); }
  .cal-ev-chip {
    border-radius: 10px;
    padding: 8px 10px;
    border-left: 4px solid var(--primary);
    background: #F8FAFC;
    cursor: pointer;
    transition: transform 0.14s ease, box-shadow 0.14s ease;
  }
  .cal-ev-chip:hover {
    transform: translateY(-1px);
    box-shadow: var(--shadow-sm);
    background: #F1F5F9;
  }
  .cal-ev-jump {
    border: 1px solid rgba(20,93,90,0.22);
    background: rgba(255,255,255,0.85);
    color: var(--primary);
    border-radius: 6px;
    padding: 2px 7px;
    font-size: 11px;
    font-weight: 700;
    cursor: pointer;
    white-space: nowrap;
    transition: background 0.14s ease, color 0.14s ease;
  }
  .cal-ev-jump:hover {
    background: var(--primary);
    color: #fff;
  }
  body[data-theme="dark"] .cal-ev-jump, body.dark-mode .cal-ev-jump {
    background: rgba(30,41,59,0.85);
    border-color: rgba(45,212,191,0.35);
    color: #5EEAD4;
  }
  body[data-theme="dark"] .cal-ev-jump:hover, body.dark-mode .cal-ev-jump:hover {
    background: #0D9488;
    color: #fff;
  }
  .cal-ev-chip.t-carnival { border-left-color: #145D5A; background: #F0FDF9; }
  .cal-ev-chip.t-hooray   { border-left-color: #0D9488; background: #ECFEFF; }
  .cal-ev-chip.t-bigday   { border-left-color: #EA580C; background: #FFF7ED; }
  .cal-ev-chip.t-escape   { border-left-color: #4F46E5; background: #EEF2FF; }
  .cal-ev-chip.t-meeting  { border-left-color: #64748B; background: #F8FAFC; }
  .cal-ev-title {
    font-size: 13px;
    font-weight: 800;
    color: #0F172A;
    display: flex;
    justify-content: space-between;
    gap: 6px;
  }
  .cal-ev-meta {
    font-size: 11.5px;
    color: #475569;
    margin-top: 3px;
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
  }
  .cal-empty-m {
    font-size: 12px;
    color: #94A3B8;
    margin: auto 0;
    text-align: center;
    padding: 16px 0;
  }
  .sidebar-art-card {
    display: none;
    flex-shrink: 0;
    position: relative;
    border-radius: 14px;
    overflow: hidden;
    margin-bottom: 10px;
    border: 2px solid rgba(255,255,255,0.28);
    box-shadow: 0 6px 16px rgba(0,0,0,0.18);
    background: #FFF9EF;
  }
  .sidebar-art-card img {
    display: block;
    width: 100%;
    height: 112px;
    object-fit: cover;
    object-position: center 42%;
  }
  .sidebar-art-cap {
    position: absolute;
    left: 0; right: 0; bottom: 0;
    padding: 5px 10px;
    font-size: 11px;
    font-weight: 700;
    color: #fff;
    background: linear-gradient(transparent, rgba(35,28,22,0.72));
    letter-spacing: 0.3px;
  }
  @media (min-width: 960px) {
    .sidebar-art-card { display: block; }
  }
  .header-mascot-img {
    width: 100%;
    max-width: 224px;
    height: 76px;
    border-radius: 11px;
    object-fit: cover;
    object-position: center center;
    border: 1.5px solid rgba(255,255,255,0.45);
    box-shadow: 0 3px 10px rgba(0,0,0,0.16);
    flex-shrink: 0;
    background: #0F2E34;
    transition: transform 0.2s ease;
  }
  .header-mascot-img:hover { transform: scale(1.08) rotate(-3deg); }
  .hub-art-banner {
    display: flex;
    align-items: center;
    gap: 14px;
    padding: 12px 16px;
    margin-bottom: 14px;
    border-radius: 16px;
    background: linear-gradient(135deg, #FFFDF8 0%, #FFF6E8 55%, #F4FAF6 100%);
    border: 1.5px solid #EFE4D2;
    box-shadow: 0 4px 14px rgba(120,90,50,0.06);
    position: relative;
  }
  .hub-art-banner.hidden { display: none; }
  .hub-art-thumb {
    width: 128px;
    height: 72px;
    border-radius: 12px;
    object-fit: cover;
    object-position: center center;
    border: 2px solid #fff;
    box-shadow: 0 4px 12px rgba(15,46,52,0.16);
    flex-shrink: 0;
    background: #0F2E34;
  }
  .hub-art-banner-text { flex: 1; min-width: 0; }
  .hub-art-banner-title {
    font-size: 15px;
    font-weight: 800;
    color: var(--ink);
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }
  .hub-art-badge {
    font-size: 11px;
    font-weight: 700;
    padding: 2px 8px;
    border-radius: 999px;
    background: var(--primary-soft);
    color: var(--primary);
  }
  .hub-art-banner-sub {
    font-size: 12.5px;
    color: var(--muted);
    margin-top: 3px;
    line-height: 1.5;
  }
  .hub-art-close {
    background: rgba(0,0,0,0.04);
    border: none;
    width: 26px;
    height: 26px;
    border-radius: 999px;
    cursor: pointer;
    color: var(--muted);
    font-size: 14px;
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
  }
  .hub-art-close:hover { background: rgba(0,0,0,0.1); color: var(--ink); }
  .vault-empty-mascot {
    width: 132px;
    height: 132px;
    border-radius: 24px;
    object-fit: cover;
    border: 3px solid #fff;
    box-shadow: 0 8px 22px rgba(80,95,120,0.16);
    margin: 0 auto 14px;
    display: block;
    background: #FFF9EF;
  }
  .hub-pill {
    display: flex !important;
    align-items: center;
    gap: 10px;
    text-align: left;
  }
  .hub-ic {
    width: 32px;
    height: 32px;
    border-radius: 9px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    background: rgba(255,255,255,0.15);
    color: #fff;
    transition: background 0.18s ease, color 0.18s ease, transform 0.18s ease;
  }
  .hub-ic svg {
    width: 18px;
    height: 18px;
    display: block;
  }
  .hub-pill:hover .hub-ic { background: rgba(255,255,255,0.24); transform: translateY(-0.5px); }
  .hub-pill.active .hub-ic { background: var(--hub-ic-bg, #E0F2FE); color: var(--hub-ic-fg, #0369A1); }
  .hub-pill[data-hub="outdoor"].active .hub-ic  { --hub-ic-bg: #DCFCE7; --hub-ic-fg: #15803D; }
  .hub-pill[data-hub="bigday"].active .hub-ic   { --hub-ic-bg: #FFE4E6; --hub-ic-fg: #BE123C; }
  .hub-pill[data-hub="escape"].active .hub-ic   { --hub-ic-bg: #EDE9FE; --hub-ic-fg: #6D28D9; }
  .hub-pill[data-hub="props"].active .hub-ic    { --hub-ic-bg: #FEF3C7; --hub-ic-fg: #B45309; }
  .hub-pill[data-hub="calendar"].active .hub-ic { --hub-ic-bg: #DBEAFE; --hub-ic-fg: #1D4ED8; }
  .hub-lbl {
    display: flex;
    flex-direction: column;
    min-width: 0;
    line-height: 1.25;
  }
  .hub-lbl-main {
    font-size: 13px;
    font-weight: 700;
    letter-spacing: 0.1px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .hdr-btn-ic {
    width: 15px;
    height: 15px;
    flex-shrink: 0;
    display: inline-block;
    vertical-align: -2px;
  }
  .ui-ic {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 1.08em;
    height: 1.08em;
    vertical-align: -0.17em;
    margin-right: 0.24em;
    flex-shrink: 0;
  }
  .ui-ic svg {
    width: 100%;
    height: 100%;
    display: block;
  }
  .ui-ic.ic-green  { color: #16A34A; }
  .ui-ic.ic-amber  { color: #D97706; }
  .ui-ic.ic-red    { color: #DC2626; }
  .ui-ic.ic-blue   { color: #2563EB; }
  .ui-ic.ic-sky    { color: #0284C7; }
  .ui-ic.ic-violet { color: #7C3AED; }
  .ui-ic.ic-rose   { color: #E11D48; }
  .ui-ic.ic-muted  { color: #64748B; }
  .ui-dot {
    display: inline-block;
    width: 8px;
    height: 8px;
    border-radius: 999px;
    vertical-align: 0.05em;
    margin-right: 5px;
    flex-shrink: 0;
  }
  .ui-dot.dot-green { background: #16A34A; box-shadow: 0 0 0 2.5px rgba(22,163,74,0.18); }
  .ui-dot.dot-amber { background: #F59E0B; box-shadow: 0 0 0 2.5px rgba(245,158,11,0.22); }
  .ui-dot.dot-red   { background: #EF4444; box-shadow: 0 0 0 2.5px rgba(239,68,68,0.18); }
  .vault-empty-icon {
    width: 56px;
    height: 56px;
    border-radius: 16px;
    background: var(--primary-soft);
    color: var(--primary);
    display: flex;
    align-items: center;
    justify-content: center;
    margin: 0 auto 12px;
    font-size: 28px;
  }
  .vault-empty-icon .ui-ic { margin-right: 0; width: 28px; height: 28px; }
  .owner-progress-bar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
    padding: 10px 14px;
    margin-bottom: 12px;
    border-radius: 12px;
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    box-shadow: 0 2px 8px rgba(15,23,42,0.03);
  }
  .owner-chip {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 5px 11px;
    border-radius: 999px;
    border: 1px solid #CBD5E1;
    background: #F8FAFC;
    color: var(--ink);
    font-size: 12.5px;
    font-weight: 600;
    cursor: pointer;
    transition: all 0.15s ease;
  }
  .owner-chip:hover { border-color: var(--primary); background: var(--primary-soft); }
  .owner-chip.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .owner-chip .oc-stat { font-size: 11px; opacity: 0.85; font-weight: 700; }
  .host-gap-pill {
    margin-left: auto;
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 5px 12px;
    border-radius: 999px;
    font-size: 12.5px;
    font-weight: 700;
    background: #FEF3C7;
    color: #92400E;
    border: 1px solid #FDE68A;
  }
  .host-gap-pill.ok { background: #DCFCE7; color: #166534; border-color: #BBF7D0; }
  .mobile-brief-card {
    background: #FFFDF9;
    border: 2px solid #E2E8F0;
    border-radius: 16px;
    padding: 18px;
    font-size: 15px;
    line-height: 1.7;
    color: #0F172A;
  }
  .mobile-brief-title {
    font-size: 20px;
    font-weight: 800;
    color: var(--primary);
    margin-bottom: 6px;
  }
  .mobile-brief-sec {
    margin-top: 12px;
    padding: 10px 12px;
    border-radius: 10px;
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
  }
  .mobile-brief-sec h4 {
    margin: 0 0 4px;
    font-size: 13px;
    font-weight: 800;
    color: var(--primary-mid);
  }
  .prop-match-pill {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 2px 8px;
    border-radius: 999px;
    font-size: 11.5px;
    font-weight: 700;
    margin: 2px 4px 2px 0;
  }
  .prop-match-pill.in-vault { background: #DCFCE7; color: #166534; }
  .prop-match-pill.need-buy { background: #FEF3C7; color: #92400E; }
  .backup-dot {
    display: inline-block;
    width: 8px;
    height: 8px;
    border-radius: 999px;
    background: #F59E0B;
    box-shadow: 0 0 0 2px rgba(245,158,11,0.35);
    margin-left: 5px;
    vertical-align: middle;
  }
  .prop-cmp-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 13px;
    margin-top: 8px;
  }
  .prop-cmp-table th, .prop-cmp-table td {
    padding: 8px 10px;
    border-bottom: 1px solid #E2E8F0;
    text-align: left;
    vertical-align: top;
  }
  .prop-cmp-table th { background: #F8FAFC; font-weight: 700; color: var(--muted); font-size: 12px; }
  .balance-radar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
    padding: 9px 14px;
    margin-bottom: 12px;
    border-radius: 12px;
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    font-size: 12.5px;
    color: #334155;
  }
  .br-metric {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 3px 9px;
    border-radius: 8px;
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    font-weight: 600;
  }
  .br-warn {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 4px 10px;
    border-radius: 999px;
    background: #FEF3C7;
    color: #92400E;
    border: 1px solid #FDE68A;
    font-weight: 700;
    font-size: 12px;
  }
  .br-ok {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 4px 10px;
    border-radius: 999px;
    background: #DCFCE7;
    color: #166534;
    border: 1px solid #BBF7D0;
    font-weight: 700;
    font-size: 12px;
  }
  .fast-rev-card {
    background: #FFFFFF;
    border: 2px solid #E2E8F0;
    border-radius: 16px;
    padding: 20px;
    box-shadow: 0 6px 20px rgba(15,23,42,0.06);
  }
  .fast-rev-title {
    font-size: 22px;
    font-weight: 800;
    color: var(--primary);
    margin: 4px 0 8px;
  }
  .fast-rev-meta {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin-bottom: 12px;
    font-size: 13px;
  }
  .fast-rev-tag {
    padding: 4px 10px;
    border-radius: 999px;
    background: #F1F5F9;
    color: #334155;
    font-weight: 700;
  }
  .fast-rev-actions {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 10px;
    margin-top: 14px;
  }
  .fast-rev-btn {
    padding: 12px 10px;
    border-radius: 12px;
    border: 1.5px solid transparent;
    font-size: 14px;
    font-weight: 800;
    cursor: pointer;
    transition: transform 0.12s ease, opacity 0.15s ease;
  }
  .fast-rev-btn:hover { transform: translateY(-1px); }
  .fast-rev-btn.pass { background: #16A34A; color: #fff; }
  .fast-rev-btn.revise { background: #FEF3C7; color: #92400E; border-color: #F59E0B; }
  .fast-rev-btn.drop { background: #FEE2E2; color: #991B1B; border-color: #FCA5A5; }
  .idea-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 12px;
    margin-top: 12px;
  }
  .idea-card {
    background: #FFFFFF;
    border: 1.5px solid #E2E8F0;
    border-radius: 14px;
    padding: 14px;
    display: flex;
    flex-direction: column;
    gap: 8px;
  }
  .idea-card h4 { margin: 0; font-size: 15px; font-weight: 800; color: var(--primary); }
  .idea-card p { margin: 0; font-size: 12.5px; color: #475569; line-height: 1.55; flex: 1; }
  .meeting-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin-bottom: 10px;
    padding: 8px 12px;
    border-radius: 12px;
    background: linear-gradient(90deg, var(--primary-soft) 0%, #F8FAFC 100%);
    border: 1px solid #CBD5E1;
    align-items: center;
  }
  .meeting-bar-label {
    font-size: 12px;
    font-weight: 800;
    color: var(--primary);
    margin-right: 4px;
  }
  body[data-hub="meetings"] header {
    background: linear-gradient(135deg, #1E293B 0%, #334155 55%, #475569 100%);
  }
  body[data-hub="meetings"] { --primary: #334155; --primary-mid: #475569; --primary-light: #F1F5F9; --primary-soft: #E2E8F0; }
  .hub-pill[data-hub="meetings"].active .hub-ic { --hub-ic-bg: #E2E8F0; --hub-ic-fg: #334155; }
  body[data-hub="archives"] header {
    background: linear-gradient(135deg, #134E4A 0%, #0F766E 55%, #0D9488 100%);
  }
  body[data-hub="archives"] { --primary: #0F766E; --primary-mid: #0D9488; --primary-light: #F0FDFA; --primary-soft: #CCFBF1; }
  .hub-pill[data-hub="archives"].active .hub-ic { --hub-ic-bg: #CCFBF1; --hub-ic-fg: #0F766E; }
  body.readonly-mode .arc-write-only { display: none !important; }
  .arc-shell { display: flex; flex-direction: column; gap: 16px; }
  .arc-hero {
    background: var(--surface, #FFFFFF);
    border: 1px solid var(--border, #E2E8F0);
    border-radius: var(--r-lg, 14px);
    padding: 18px 20px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 14px;
  }
  .arc-hero-title { font-size: 19px; font-weight: 800; color: var(--ink, #0F172A); letter-spacing: -0.01em; margin: 0 0 4px; }
  .arc-hero-sub { font-size: 13px; color: var(--muted, #64748B); margin: 0; line-height: 1.5; }
  .arc-kpi-row { display: flex; flex-wrap: wrap; gap: 10px; }
  .arc-kpi {
    background: var(--bg-soft, #F8FAFC);
    border: 1px solid var(--border, #E2E8F0);
    border-radius: var(--r-md, 10px);
    padding: 8px 14px;
    min-width: 96px;
  }
  .arc-kpi-val { font-size: 18px; font-weight: 800; color: var(--primary, #0F766E); font-variant-numeric: tabular-nums; line-height: 1.2; }
  .arc-kpi-lbl { font-size: 11px; color: var(--muted, #64748B); margin-top: 2px; }
  .arc-toolbar {
    background: var(--surface, #FFFFFF);
    border: 1px solid var(--border, #E2E8F0);
    border-radius: var(--r-lg, 14px);
    padding: 14px 16px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 10px;
  }
  .arc-search-wrap { position: relative; flex: 1 1 260px; min-width: 210px; }
  .arc-search-input {
    width: 100%;
    padding: 9px 34px 9px 12px;
    border: 1px solid var(--border, #CBD5E1);
    border-radius: var(--r-md, 10px);
    font-size: 14px;
    background: var(--bg-soft, #F8FAFC);
    color: var(--ink, #0F172A);
  }
  .arc-search-input:focus-visible { outline: 2px solid var(--primary, #0F766E); outline-offset: 1px; background: var(--surface, #FFFFFF); }
  .arc-search-clear {
    position: absolute; right: 8px; top: 50%; transform: translateY(-50%);
    border: none; background: transparent; color: var(--muted, #64748B);
    cursor: pointer; font-size: 14px; padding: 4px 6px; border-radius: 6px;
  }
  .arc-chips { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
  .arc-chip {
    border: 1px solid var(--border, #CBD5E1);
    background: var(--surface, #FFFFFF);
    color: var(--ink-soft, #334155);
    padding: 6px 12px;
    border-radius: var(--r-pill, 999px);
    font-size: 12.5px;
    font-weight: 600;
    cursor: pointer;
    transition: background .15s, border-color .15s, color .15s;
  }
  .arc-chip:hover { border-color: var(--primary, #0F766E); color: var(--primary, #0F766E); }
  .arc-chip.active { background: var(--primary, #0F766E); border-color: var(--primary, #0F766E); color: #FFFFFF; }
  .arc-cat-group { display: flex; flex-direction: column; gap: 10px; margin-bottom: 18px; }
  .arc-cat-group:last-child { margin-bottom: 0; }
  .arc-cat-group-hdr {
    display: flex; align-items: center; gap: 8px;
    font-size: 13.5px; font-weight: 800; color: var(--ink, #0F172A);
    padding-bottom: 6px; border-bottom: 1px solid var(--border, #E2E8F0);
  }
  .arc-cat-group-cnt { font-size: 12px; font-weight: 700; color: var(--muted, #64748B); }
  .arc-events-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
    gap: 10px;
  }
  .arc-ev-card {
    text-align: left;
    background: var(--surface, #FFFFFF);
    border: 1.5px solid var(--border, #E2E8F0);
    border-radius: var(--r-md, 10px);
    padding: 12px 14px;
    cursor: pointer;
    display: flex;
    flex-direction: column;
    gap: 5px;
    transition: border-color .15s, background .15s;
  }
  .arc-ev-card:hover { border-color: var(--primary-mid, #0D9488); }
  .arc-ev-card.active {
    border-color: var(--primary, #0F766E);
    background: var(--primary-light, #F0FDFA);
  }
  .arc-ev-top { display: flex; align-items: center; justify-content: space-between; gap: 6px; }
  .arc-ev-yr { font-size: 12px; font-weight: 800; color: var(--primary, #0F766E); font-variant-numeric: tabular-nums; }
  .arc-ev-cnt { font-size: 11.5px; font-weight: 700; color: var(--muted, #64748B); font-variant-numeric: tabular-nums; }
  .arc-ev-name { font-size: 14px; font-weight: 800; color: var(--ink, #0F172A); line-height: 1.35; }
  .arc-ev-meta { font-size: 11.5px; color: var(--muted, #64748B); display: flex; gap: 6px; flex-wrap: wrap; }
  .arc-type-tag {
    display: inline-flex; align-items: center; padding: 2px 7px; border-radius: 6px;
    font-size: 11px; font-weight: 700;
  }
  .arc-type-tag.hooray { background: #DCFCE7; color: #14532D; border: 1px solid #BBF7D0; }
  .arc-type-tag.spring_carnival { background: #FCE7F3; color: #831843; border: 1px solid #FBCFE8; }
  .arc-type-tag.autumn_carnival { background: #FEF3C7; color: #78350F; border: 1px solid #FDE68A; }
  .arc-type-tag.bigday { background: #EDE9FE; color: #4C1D95; border: 1px solid #DDD6FE; }
  .arc-type-tag.escape { background: #E0F2FE; color: #075985; border: 1px solid #BAE6FD; }
  .arc-detail-card {
    background: var(--surface, #FFFFFF);
    border: 1px solid var(--border, #E2E8F0);
    border-radius: var(--r-lg, 14px);
    overflow: hidden;
  }
  .arc-detail-hdr {
    padding: 16px 20px;
    border-bottom: 1px solid var(--border, #E2E8F0);
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    background: var(--bg-soft, #F8FAFC);
  }
  .arc-detail-title { font-size: 17px; font-weight: 800; color: var(--ink, #0F172A); margin: 0 0 4px; }
  .arc-detail-meta { font-size: 12.5px; color: var(--muted, #64748B); display: flex; flex-wrap: wrap; gap: 10px; }
  .arc-detail-actions { display: flex; flex-wrap: wrap; gap: 8px; }
  .arc-btn {
    display: inline-flex; align-items: center; gap: 6px;
    padding: 7px 13px; border-radius: var(--r-md, 10px);
    font-size: 12.5px; font-weight: 700; cursor: pointer;
    border: 1px solid var(--border, #CBD5E1);
    background: var(--surface, #FFFFFF); color: var(--ink, #0F172A);
  }
  .arc-btn:hover { border-color: var(--primary, #0F766E); color: var(--primary, #0F766E); }
  .arc-btn-primary { background: var(--primary, #0F766E); border-color: var(--primary, #0F766E); color: #FFFFFF; }
  .arc-btn-primary:hover { background: var(--primary-mid, #0D9488); border-color: var(--primary-mid, #0D9488); color: #FFFFFF; }
  .arc-station-list { display: flex; flex-direction: column; divide-y: 1px solid var(--border, #E2E8F0); }
  .arc-station-row {
    padding: 14px 20px;
    border-bottom: 1px solid var(--border, #E2E8F0);
    display: grid;
    grid-template-columns: 54px minmax(0, 1.35fr) minmax(0, 1fr) auto;
    gap: 14px;
    align-items: start;
  }
  .arc-station-row:last-child { border-bottom: none; }
  .arc-spot-badge {
    width: 44px; height: 34px; border-radius: 9px;
    background: var(--primary-light, #F0FDFA);
    border: 1px solid var(--primary-soft, #CCFBF1);
    color: var(--primary, #0F766E);
    font-weight: 800; font-size: 13px; font-variant-numeric: tabular-nums;
    display: flex; align-items: center; justify-content: center;
  }
  .arc-st-title { font-size: 15px; font-weight: 800; color: var(--ink, #0F172A); margin: 0 0 5px; display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
  .arc-badge {
    display: inline-flex; align-items: center; padding: 2px 7px; border-radius: 6px;
    font-size: 11px; font-weight: 700; background: var(--bg-soft, #F1F5F9); color: var(--ink-soft, #475569);
  }
  .arc-badge.water { background: #E0F2FE; color: #0369A1; }
  .arc-badge.trial { background: #FEF3C7; color: #92400E; }
  .arc-st-sub { font-size: 12px; color: var(--muted, #64748B); margin-bottom: 6px; }
  .arc-st-rule { font-size: 13px; color: var(--ink-soft, #334155); line-height: 1.55; white-space: pre-line; }
  .arc-st-props-lbl { font-size: 11.5px; font-weight: 700; color: var(--muted, #64748B); margin-bottom: 4px; }
  .arc-st-props { font-size: 12.5px; color: var(--ink-soft, #334155); line-height: 1.5; white-space: pre-line; background: var(--bg-soft, #F8FAFC); border: 1px solid var(--border, #E2E8F0); border-radius: 8px; padding: 8px 10px; }
  .arc-st-notes { margin-top: 6px; font-size: 12px; color: var(--muted, #64748B); line-height: 1.45; white-space: pre-line; }
  .arc-st-actions { display: flex; flex-direction: column; gap: 6px; align-items: flex-end; }
  .arc-expand-btn {
    border: none; background: transparent; color: var(--primary, #0F766E);
    font-size: 12px; font-weight: 700; cursor: pointer; padding: 4px 0; margin-top: 4px;
  }
  body[data-theme="dark"] .arc-ev-card.active, body.dark-mode .arc-ev-card.active { background: rgba(13, 148, 136, 0.18); }
  body[data-theme="dark"] .arc-type-tag.hooray, body.dark-mode .arc-type-tag.hooray { background: rgba(22, 163, 74, 0.24); color: #86EFAC; border-color: rgba(74, 222, 128, 0.35); }
  body[data-theme="dark"] .arc-type-tag.spring_carnival, body.dark-mode .arc-type-tag.spring_carnival { background: rgba(219, 39, 119, 0.24); color: #F9A8D4; border-color: rgba(244, 114, 182, 0.35); }
  body[data-theme="dark"] .arc-type-tag.autumn_carnival, body.dark-mode .arc-type-tag.autumn_carnival { background: rgba(217, 119, 6, 0.24); color: #FDE68A; border-color: rgba(251, 191, 36, 0.35); }
  body[data-theme="dark"] .arc-type-tag.bigday, body.dark-mode .arc-type-tag.bigday { background: rgba(124, 58, 237, 0.24); color: #DDD6FE; border-color: rgba(167, 139, 250, 0.35); }
  body[data-theme="dark"] .arc-type-tag.escape, body.dark-mode .arc-type-tag.escape { background: rgba(2, 132, 199, 0.24); color: #7DD3FC; border-color: rgba(56, 189, 248, 0.35); }
  body[data-theme="dark"] .arc-badge.water, body.dark-mode .arc-badge.water { background: rgba(2, 132, 199, 0.24); color: #7DD3FC; }
  body[data-theme="dark"] .arc-badge.trial, body.dark-mode .arc-badge.trial { background: rgba(217, 119, 6, 0.24); color: #FDE68A; }
  @media (max-width: 820px) {
    .arc-station-row { grid-template-columns: 1fr; gap: 10px; padding: 14px 14px; }
    .arc-st-actions { flex-direction: row; align-items: center; }
  }
  .out-slot-tabs {
    display: inline-flex; flex-wrap: wrap; gap: 6px; align-items: center;
    background: var(--bg-soft, #F1F5F9); padding: 4px; border-radius: var(--r-md, 10px);
    border: 1px solid var(--border, #E2E8F0);
  }
  .out-slot-btn {
    border: none; background: transparent; color: var(--ink-soft, #334155);
    padding: 7px 14px; border-radius: 8px; font-size: 13.5px; font-weight: 700;
    cursor: pointer; display: inline-flex; align-items: center; gap: 6px;
    transition: background .15s, color .15s;
  }
  .out-slot-btn:hover { color: var(--primary, #15803D); }
  .out-slot-btn.active { background: var(--primary, #15803D); color: #FFFFFF; }
  .out-slot-cnt {
    font-size: 11.5px; font-weight: 800; font-variant-numeric: tabular-nums;
    padding: 1px 7px; border-radius: 999px;
    background: rgba(15, 23, 42, 0.08); color: inherit;
  }
  .out-slot-btn.active .out-slot-cnt { background: rgba(255, 255, 255, 0.24); color: #FFFFFF; }
  .arc-link-strip {
    display: flex; flex-wrap: wrap; align-items: center; gap: 5px;
    margin: 4px 0 6px; font-size: 11.5px; color: var(--muted, #64748B);
  }
  .arc-link-pill {
    display: inline-flex; align-items: center; gap: 3px;
    padding: 2px 8px; border-radius: 999px;
    border: 1px solid #99F6E4; background: #F0FDFA; color: #0F766E;
    font-size: 11px; font-weight: 700; cursor: pointer;
  }
  .arc-link-pill:hover { background: #CCFBF1; border-color: #0D9488; }
  .arc-master-badge {
    display: inline-flex; align-items: center; gap: 4px;
    padding: 3px 9px; border-radius: 999px;
    border: 1px solid #BBF7D0; background: #F0FDF4; color: #166534;
    font-size: 11.5px; font-weight: 700; cursor: pointer;
  }
  .arc-master-badge:hover { background: #DCFCE7; }
  body[data-theme="dark"] .arc-link-pill, body.dark-mode .arc-link-pill { background: rgba(13, 148, 136, 0.2); border-color: rgba(45, 212, 191, 0.4); color: #5EEAD4; }
  body[data-theme="dark"] .arc-master-badge, body.dark-mode .arc-master-badge { background: rgba(22, 163, 74, 0.2); border-color: rgba(74, 222, 128, 0.4); color: #86EFAC; }
  @media (min-width: 721px) and (max-width: 959px) {
    .hub-bar { grid-template-columns: repeat(3, minmax(0, 1fr)); }
  }
  @media (min-width: 960px) {
    .hub-pill { padding: 6px 10px !important; }
    .sidebar-art-card img { height: 96px; }
  }
  .ma-hero {
    background: linear-gradient(135deg, #F8FAFC 0%, #EFF6FF 100%);
    border: 1px solid #CBD5E1;
    border-radius: 16px;
    padding: 16px 18px;
    margin-bottom: 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 14px;
    flex-wrap: wrap;
  }
  .ma-hero h2 { margin: 0 0 4px; font-size: 17px; color: #0F172A; }
  .ma-hero p { margin: 0; font-size: 13px; color: #475569; max-width: 680px; line-height: 1.5; }
  .ma-toolbar {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    align-items: center;
    margin-bottom: 14px;
  }
  .ma-search {
    flex: 1;
    min-width: 210px;
    padding: 8px 12px;
    border-radius: 10px;
    border: 1.5px solid #CBD5E1;
    font-size: 13.5px;
    background: #fff;
  }
  .ma-cat-chip {
    padding: 6px 12px;
    border-radius: 999px;
    border: 1px solid #CBD5E1;
    background: #fff;
    color: #334155;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
    transition: all 0.14s ease;
  }
  .ma-cat-chip:hover { background: #F1F5F9; border-color: #64748B; }
  .ma-cat-chip.active { background: #334155; color: #fff; border-color: #334155; }
  .ma-layout {
    display: grid;
    grid-template-columns: 310px minmax(0, 1fr);
    gap: 14px;
    align-items: start;
  }
  @media (max-width: 820px) {
    .ma-layout { grid-template-columns: 1fr; }
  }
  .ma-list {
    display: flex;
    flex-direction: column;
    gap: 8px;
    max-height: 72vh;
    overflow-y: auto;
    padding-right: 2px;
  }
  .ma-item {
    background: #fff;
    border: 1.5px solid #E2E8F0;
    border-radius: 13px;
    padding: 11px 13px;
    cursor: pointer;
    transition: all 0.14s ease;
    text-align: left;
  }
  .ma-item:hover { border-color: #94A3B8; background: #F8FAFC; }
  .ma-item.active { border-color: #334155; background: #F1F5F9; box-shadow: 0 3px 10px rgba(15,23,42,0.08); }
  .ma-item-top { display: flex; justify-content: space-between; align-items: center; gap: 6px; margin-bottom: 4px; }
  .ma-badge {
    font-size: 11px;
    font-weight: 800;
    padding: 2px 8px;
    border-radius: 999px;
    background: #E2E8F0;
    color: #334155;
  }
  .ma-badge.c-HOORAY { background: #CCFBF1; color: #0F766E; }
  .ma-badge.c-嘉年華 { background: #DCFCE7; color: #166534; }
  .ma-badge.c-BIGDAY { background: #FFEDD5; color: #9A3412; }
  .ma-badge.c-密室逃脫 { background: #EDE9FE; color: #5B21B6; }
  .ma-badge.c-組務例會 { background: #E0E7FF; color: #3730A3; }
  .ma-date { font-size: 11.5px; color: #64748B; font-weight: 700; }
  .ma-title { font-size: 13.5px; font-weight: 800; color: #0F172A; line-height: 1.35; }
  .ma-sub { font-size: 11.5px; color: #64748B; margin-top: 3px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .ma-editor {
    background: #fff;
    border: 1.5px solid #E2E8F0;
    border-radius: 16px;
    padding: 18px;
    box-shadow: var(--shadow-sm);
  }
  .ma-meta-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
    gap: 10px;
    margin-bottom: 12px;
  }
  .ma-field label {
    display: block;
    font-size: 11.5px;
    font-weight: 700;
    color: #64748B;
    margin-bottom: 4px;
  }
  .ma-field input, .ma-field select {
    width: 100%;
    padding: 7px 10px;
    border-radius: 9px;
    border: 1px solid #CBD5E1;
    font-size: 13px;
    background: #fff;
  }
  .ma-body-ta {
    width: 100%;
    min-height: 360px;
    padding: 12px 14px;
    border-radius: 12px;
    border: 1.5px solid #CBD5E1;
    font-size: 13.5px;
    line-height: 1.7;
    font-family: inherit;
    resize: vertical;
    background: #FCFDFF;
  }
  .rich-mtg-wrap {
    border: 1.5px solid #CBD5E1;
    border-radius: 14px;
    background: #FFFFFF;
    overflow: hidden;
    box-shadow: 0 2px 10px rgba(15,23,42,0.04);
    transition: border-color 0.15s ease, box-shadow 0.15s ease;
  }
  .rich-mtg-wrap:focus-within {
    border-color: var(--primary);
    box-shadow: 0 0 0 3px rgba(20,93,90,0.10);
  }
  .rich-tb {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 5px;
    padding: 8px 10px;
    background: #F8FAFC;
    border-bottom: 1px solid #E2E8F0;
    position: sticky;
    top: 0;
    z-index: 4;
  }
  .rich-tb-sep {
    width: 1px;
    height: 20px;
    background: #CBD5E1;
    margin: 0 3px;
  }
  .rich-btn {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 5px 9px;
    border-radius: 8px;
    border: 1px solid #E2E8F0;
    background: #FFFFFF;
    color: #334155;
    font-size: 12px;
    font-weight: 700;
    cursor: pointer;
    transition: all 0.12s ease;
  }
  .rich-btn:hover { background: #F1F5F9; border-color: #94A3B8; color: #0F172A; }
  .rich-btn.primary-tool {
    background: var(--primary-light, #EFF6FF);
    color: var(--primary);
    border-color: #BFDBFE;
  }
  .rich-btn.primary-tool:hover {
    background: var(--primary);
    color: #FFFFFF;
    border-color: var(--primary);
  }
  .rich-btn svg { width: 14px; height: 14px; flex-shrink: 0; }
  .rich-canvas {
    min-height: 480px;
    padding: 20px 24px;
    font-size: 14.5px;
    line-height: 1.75;
    color: #0F172A;
    outline: none;
    overflow-x: auto;
    word-break: break-word;
  }
  .rich-canvas:empty::before {
    content: attr(data-placeholder);
    color: #94A3B8;
    pointer-events: none;
  }
  .rich-canvas h2 {
    font-size: 19px;
    font-weight: 800;
    color: var(--primary);
    margin: 16px 0 8px;
    padding-bottom: 4px;
    border-bottom: 1.5px solid #E2E8F0;
  }
  .rich-canvas h3 {
    font-size: 15.5px;
    font-weight: 800;
    color: #1E293B;
    margin: 14px 0 6px;
  }
  .rich-canvas p, .rich-canvas div { margin: 4px 0; }
  .rich-canvas ul, .rich-canvas ol { padding-left: 22px; margin: 6px 0; }
  .rich-canvas hr { border: none; border-top: 1.5px solid #E2E8F0; margin: 14px 0; }
  .rich-canvas table.mtg-rich-table {
    width: 100%;
    border-collapse: collapse;
    margin: 12px 0;
    table-layout: auto;
    font-size: 13.5px;
    background: #FFFFFF;
    border: 1.5px solid #94A3B8;
  }
  .rich-canvas table.mtg-rich-table th,
  .rich-canvas table.mtg-rich-table td {
    border: 1px solid #CBD5E1;
    padding: 9px 11px;
    min-width: 86px;
    vertical-align: top;
    line-height: 1.55;
  }
  .rich-canvas table.mtg-rich-table th {
    background: #F1F5F9;
    font-weight: 800;
    color: #0F172A;
    text-align: left;
  }
  .rich-canvas table.mtg-rich-table td:focus,
  .rich-canvas table.mtg-rich-table th:focus {
    background: #F8FAFC;
  }
  .mtg-img-block {
    margin: 12px 0;
    display: block;
    position: relative;
    border-radius: 10px;
    border: 1px solid #E2E8F0;
    background: #F8FAFC;
    padding: 8px;
    max-width: 100%;
  }
  .mtg-img-block img {
    display: block;
    max-width: 100%;
    height: auto;
    border-radius: 8px;
    margin: 0 auto;
  }
  .mtg-img-block.sz-sm img { max-width: 35%; }
  .mtg-img-block.sz-md img { max-width: 65%; }
  .mtg-img-block.sz-full img { max-width: 100%; }
  .mtg-img-bar {
    display: flex;
    justify-content: flex-end;
    gap: 5px;
    margin-top: 6px;
    user-select: none;
  }
  .mtg-img-bar button {
    border: 1px solid #CBD5E1;
    background: #FFFFFF;
    color: #475569;
    border-radius: 6px;
    padding: 2px 7px;
    font-size: 11px;
    font-weight: 700;
    cursor: pointer;
  }
  .mtg-img-bar button:hover { background: #F1F5F9; color: #0F172A; }
  .mtg-img-bar button.del { color: #DC2626; border-color: #FECACA; }
  .mtg-rich-tip {
    font-size: 11.5px;
    color: #64748B;
    padding: 6px 12px;
    background: #F8FAFC;
    border-top: 1px solid #E2E8F0;
    display: flex;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 8px;
  }
  .mtg-todo-line {
    display: flex;
    align-items: flex-start;
    gap: 7px;
    margin: 4px 0;
  }
  .mtg-todo-line input[type="checkbox"] {
    margin-top: 5px;
    width: 15px;
    height: 15px;
    accent-color: var(--primary);
    cursor: pointer;
  }
  .mtg-custom-block {
    margin: 14px 0;
    border: 1.5px solid #CBD5E1;
    border-left: 4px solid var(--primary);
    border-radius: 11px;
    background: #F8FAFC;
    padding: 10px 13px;
  }
  .mtg-custom-block-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    margin-bottom: 6px;
    padding-bottom: 5px;
    border-bottom: 1px dashed #CBD5E1;
  }
  .mtg-custom-block-title {
    font-size: 14px;
    font-weight: 800;
    color: var(--primary);
    outline: none;
    flex: 1;
  }
  .mtg-custom-block-del {
    border: 1px solid #FECACA;
    background: #FFFFFF;
    color: #DC2626;
    border-radius: 6px;
    padding: 2px 7px;
    font-size: 11px;
    font-weight: 700;
    cursor: pointer;
  }
  .mtg-custom-block-body {
    min-height: 44px;
    font-size: 13.5px;
    line-height: 1.65;
    color: #0F172A;
    outline: none;
  }
  .parking-box {
    margin-top: 14px;
    border: 1.5px solid #FDE68A;
    background: #FFFBEB;
    border-radius: 14px;
    padding: 13px 15px;
  }
  .parking-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
    margin-bottom: 8px;
  }
  .parking-head h4 {
    margin: 0;
    font-size: 13.5px;
    font-weight: 800;
    color: #92400E;
  }
  .parking-head span {
    font-size: 11.5px;
    color: #B45309;
  }
  .parking-add-row {
    display: flex;
    gap: 7px;
    margin-bottom: 10px;
  }
  .parking-add-row input {
    flex: 1;
    padding: 7px 11px;
    border-radius: 9px;
    border: 1.5px solid #FCD34D;
    background: #FFFFFF;
    font-size: 13px;
  }
  .parking-list {
    display: flex;
    flex-direction: column;
    gap: 7px;
  }
  .parking-item {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
    background: #FFFFFF;
    border: 1px solid #FDE68A;
    border-radius: 10px;
    padding: 7px 10px;
  }
  .parking-item.done .parking-text {
    text-decoration: line-through;
    color: #94A3B8;
  }
  .parking-text {
    flex: 1;
    min-width: 160px;
    font-size: 13px;
    color: #1E293B;
    font-weight: 600;
  }
  .parking-acts {
    display: flex;
    gap: 5px;
    flex-wrap: wrap;
  }
  .parking-btn {
    border: 1px solid #CBD5E1;
    background: #F8FAFC;
    color: #334155;
    border-radius: 7px;
    padding: 3px 8px;
    font-size: 11.5px;
    font-weight: 700;
    cursor: pointer;
    transition: all 0.12s ease;
  }
  .parking-btn:hover { background: #E2E8F0; color: #0F172A; }
  .parking-btn.hw { border-color: #BFDBFE; background: #EFF6FF; color: #1D4ED8; }
  .parking-btn.hw:hover { background: #2563EB; color: #FFFFFF; }
  .parking-btn.prop { border-color: #BBF7D0; background: #F0FDF4; color: #15803D; }
  .parking-btn.prop:hover { background: #16A34A; color: #FFFFFF; }
  .parking-btn.del { border-color: #FECACA; color: #DC2626; background: #FFFFFF; }
  @media (min-width: 960px) {
    header {
      overflow-y: auto;
      scrollbar-width: thin;
      scrollbar-color: rgba(255,255,255,0.28) transparent;
    }
  }
  .skel-img-box {
    margin: 12px 0;
    height: 150px;
    border-radius: 12px;
    border: 1.5px dashed #CBD5E1;
    background: linear-gradient(90deg, #F1F5F9 25%, #E2E8F0 50%, #F1F5F9 75%);
    background-size: 200% 100%;
    animation: skelShimmer 1.2s infinite linear;
    display: flex;
    align-items: center;
    justify-content: center;
    color: #64748B;
    font-size: 13px;
    font-weight: 700;
  }
  @keyframes skelShimmer {
    0% { background-position: 200% 0; }
    100% { background-position: -200% 0; }
  }
  .storage-meter {
    margin: 12px 0 14px;
    padding: 11px 13px;
    border-radius: 12px;
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    font-size: 12.5px;
  }
  .storage-meter-bar {
    height: 8px;
    border-radius: 999px;
    background: #E2E8F0;
    overflow: hidden;
    margin: 6px 0 4px;
  }
  .storage-meter-fill {
    height: 100%;
    border-radius: 999px;
    background: #16A34A;
    transition: width 0.25s ease;
  }
  .storage-meter-fill.warn { background: #F59E0B; }
  .storage-meter-fill.danger { background: #DC2626; }
  @media (prefers-reduced-motion: reduce) {
    *, *::before, *::after {
      animation-duration: 0.01ms !important;
      animation-iteration-count: 1 !important;
      transition-duration: 0.01ms !important;
      scroll-behavior: auto !important;
    }
  }
  .retro-strip {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 5px;
    margin: 7px 0 4px;
    padding: 5px 8px;
    border-radius: 9px;
    background: #FFFBEB;
    border: 1px solid #FDE68A;
    font-size: 11.5px;
  }
  .retro-score {
    font-weight: 800;
    color: #B45309;
    margin-right: 2px;
  }
  .retro-tag {
    padding: 2px 7px;
    border-radius: 999px;
    font-size: 11px;
    font-weight: 700;
    background: #DCFCE7;
    color: #166534;
  }
  .retro-tag.warn {
    background: #FEE2E2;
    color: #991B1B;
  }
  .retro-note-box {
    margin: 12px 0;
    padding: 12px 14px;
    border-radius: 12px;
    background: #FFFBEB;
    border: 1.5px solid #FDE68A;
  }
  .retro-row {
    border: 1.5px solid #E2E8F0;
    border-radius: 12px;
    padding: 12px 14px;
    margin-bottom: 10px;
    background: #FFFFFF;
  }
  .retro-stars {
    display: inline-flex;
    gap: 4px;
  }
  .retro-star-btn {
    border: 1px solid #CBD5E1;
    background: #F8FAFC;
    color: #64748B;
    border-radius: 7px;
    padding: 3px 8px;
    font-size: 12px;
    font-weight: 800;
    cursor: pointer;
  }
  .retro-star-btn.on {
    background: #F59E0B;
    border-color: #D97706;
    color: #FFFFFF;
  }
  .retro-tag-btn {
    border: 1px solid #CBD5E1;
    background: #F8FAFC;
    color: #334155;
    border-radius: 999px;
    padding: 3px 10px;
    font-size: 12px;
    font-weight: 700;
    cursor: pointer;
  }
  .retro-tag-btn.on { background: #16A34A; border-color: #15803D; color: #FFFFFF; }
  .retro-tag-btn.warn-t.on { background: #DC2626; border-color: #B91C1C; color: #FFFFFF; }
  .rot-cfg-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(145px, 1fr));
    gap: 10px;
    margin-bottom: 12px;
    padding: 12px;
    border-radius: 12px;
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
  }
  .rot-cfg-grid label { display: block; font-size: 11.5px; font-weight: 700; color: #475569; margin-bottom: 4px; }
  .rot-cfg-grid input { width: 100%; padding: 6px 9px; border-radius: 8px; border: 1px solid #CBD5E1; font-size: 13px; }
  .rot-tbl-wrap { overflow-x: auto; margin-top: 10px; }
  .rot-tbl {
    width: 100%;
    border-collapse: collapse;
    font-size: 12.5px;
    background: #FFFFFF;
  }
  .rot-tbl th, .rot-tbl td {
    border: 1px solid #CBD5E1;
    padding: 7px 9px;
    text-align: center;
    white-space: nowrap;
  }
  .rot-tbl th { background: #F1F5F9; font-weight: 800; color: #0F172A; }
  .rot-tbl tr.break-row td { background: #FEF3C7; color: #92400E; font-weight: 800; }
  .pack-stats {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin-bottom: 12px;
  }
  .pack-stat-pill {
    padding: 6px 12px;
    border-radius: 999px;
    font-size: 12.5px;
    font-weight: 800;
    background: #F1F5F9;
    color: #334155;
    border: 1px solid #CBD5E1;
    cursor: pointer;
  }
  .pack-stat-pill.active { background: var(--primary); color: #FFFFFF; border-color: var(--primary); }
  .pack-stat-pill.missing { background: #FEE2E2; color: #991B1B; border-color: #FECACA; }
  .pack-stat-pill.missing.active { background: #DC2626; color: #FFFFFF; border-color: #DC2626; }
  .pack-row {
    display: grid;
    grid-template-columns: 78px minmax(140px, 1fr) 88px 88px 34px;
    gap: 8px;
    align-items: center;
    padding: 9px 10px;
    border-radius: 11px;
    border: 1.5px solid #E2E8F0;
    background: #FFFFFF;
    margin-bottom: 7px;
  }
  .pack-row.is-missing {
    border-color: #FCA5A5;
    background: #FEF2F2;
  }
  .pack-row.all-done {
    border-color: #BBF7D0;
    background: #F0FDF4;
  }
  .pack-box-inp {
    width: 100%;
    padding: 5px 7px;
    border-radius: 7px;
    border: 1px solid #CBD5E1;
    font-size: 12px;
    font-weight: 700;
    text-align: center;
  }
  .pack-chk-btn {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 4px;
    padding: 8px 6px;
    border-radius: 9px;
    border: 1.5px solid #CBD5E1;
    background: #F8FAFC;
    color: #475569;
    font-size: 12px;
    font-weight: 800;
    cursor: pointer;
  }
  .pack-chk-btn.out-on { background: #2563EB; border-color: #1D4ED8; color: #FFFFFF; }
  .pack-chk-btn.in-on { background: #16A34A; border-color: #15803D; color: #FFFFFF; }
  @media (max-width: 640px) {
    .pack-row { grid-template-columns: 64px 1fr 72px 72px 30px; gap: 5px; padding: 8px; }
  }
  .sidebar-focus-bar {
    display: flex;
    gap: 6px;
    margin-top: 6px;
  }
  .sb-mini-btn {
    flex: 1;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 5px;
    padding: 6px 8px;
    border-radius: 9px;
    border: 1px solid rgba(255,255,255,0.28);
    background: rgba(255,255,255,0.12);
    color: rgba(255,255,255,0.95);
    font-size: 11.5px;
    font-weight: 700;
    cursor: pointer;
    transition: background 0.14s ease;
  }
  .sb-mini-btn:hover { background: rgba(255,255,255,0.24); }
  .sb-mini-btn svg { width: 14px; height: 14px; flex-shrink: 0; }
  .sidebar-expand-fab {
    display: none;
    position: fixed;
    top: 14px;
    left: 14px;
    z-index: 45;
    align-items: center;
    gap: 6px;
    padding: 8px 13px;
    border-radius: 999px;
    border: 1.5px solid #CBD5E1;
    background: #FFFFFF;
    color: var(--primary);
    font-size: 12.5px;
    font-weight: 800;
    box-shadow: 0 6px 18px rgba(15,23,42,0.14);
    cursor: pointer;
  }
  .sidebar-expand-fab:hover { background: var(--primary); color: #FFFFFF; border-color: var(--primary); }
  @media (min-width: 960px) {
    body.sidebar-collapsed header {
      transform: translateX(-105%);
      pointer-events: none;
    }
    body.sidebar-collapsed main {
      margin-left: 0 !important;
      max-width: 100% !important;
      padding-left: 28px !important;
      padding-right: 28px !important;
    }
    body.sidebar-collapsed .sidebar-expand-fab {
      display: inline-flex;
    }
  }
  .toast-undo-btn {
    margin-left: 10px;
    padding: 3px 10px;
    border-radius: 999px;
    border: 1px solid rgba(255,255,255,0.45);
    background: rgba(255,255,255,0.18);
    color: #FFFFFF;
    font-size: 12px;
    font-weight: 800;
    cursor: pointer;
  }
  .toast-undo-btn:hover { background: #FFFFFF; color: #0F172A; }
  .cd-alert-bar {
    margin-bottom: 12px;
    padding: 12px 16px;
    border-radius: 14px;
    background: linear-gradient(135deg, #FFF7ED 0%, #FFFBEB 100%);
    border: 1.5px solid #FDBA74;
    box-shadow: 0 3px 12px rgba(234,88,12,0.08);
    display: flex;
    flex-direction: column;
    gap: 8px;
  }
  .cd-alert-top {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
  }
  .cd-badge {
    display: inline-flex;
    align-items: center;
    padding: 3px 10px;
    border-radius: 999px;
    background: #EA580C;
    color: #FFFFFF;
    font-size: 12px;
    font-weight: 800;
  }
  .cd-metrics {
    display: flex;
    flex-wrap: wrap;
    gap: 7px;
    align-items: center;
  }
  .cd-chip {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 5px 10px;
    border-radius: 9px;
    background: #FFFFFF;
    border: 1px solid #FED7AA;
    color: #9A3412;
    font-size: 12px;
    font-weight: 700;
    cursor: pointer;
  }
  .cd-chip:hover { background: #FFEDD5; }
  .cd-chip.ok { border-color: #BBF7D0; color: #166534; background: #F0FDF4; }
  .mobile-bottom-nav {
    display: none;
  }
  @media (max-width: 720px) {
    body { padding-bottom: 68px; }
    .mobile-bottom-nav {
      display: grid;
      grid-template-columns: repeat(5, 1fr);
      position: fixed;
      left: 0; right: 0; bottom: 0;
      z-index: 50;
      background: #FFFFFF;
      border-top: 1px solid #E2E8F0;
      box-shadow: 0 -4px 16px rgba(15,23,42,0.08);
      padding: 6px 4px calc(6px + env(safe-area-inset-bottom, 0px));
    }
    .mbn-btn {
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      gap: 3px;
      border: none;
      background: transparent;
      color: #64748B;
      font-size: 10.5px;
      font-weight: 700;
      padding: 4px 2px;
      cursor: pointer;
    }
    .mbn-btn svg { width: 19px; height: 19px; }
    .mbn-btn.active { color: var(--primary); }
  }
  body[data-theme="dark"] {
    --bg: #0B1120;
    --card: #1E293B;
    --text: #F1F5F9;
    --ink: #F8FAFC;
    --muted: #94A3B8;
    --border: #334155;
    background: #0B1120 !important;
    color: #F1F5F9 !important;
  }
  body[data-theme="dark"] .card,
  body[data-theme="dark"] .modal,
  body[data-theme="dark"] .ma-editor,
  body[data-theme="dark"] .ma-item,
  body[data-theme="dark"] .rich-mtg-wrap,
  body[data-theme="dark"] .cal-month-card,
  body[data-theme="dark"] .owner-progress-bar,
  body[data-theme="dark"] .balance-radar,
  body[data-theme="dark"] .retro-row,
  body[data-theme="dark"] .pack-row,
  body[data-theme="dark"] .idea-card,
  body[data-theme="dark"] .fast-rev-card,
  body[data-theme="dark"] .mobile-brief-card,
  body[data-theme="dark"] .mobile-bottom-nav,
  body[data-theme="dark"] .sidebar-expand-fab {
    background: #1E293B !important;
    border-color: #334155 !important;
    color: #F1F5F9 !important;
  }
  body[data-theme="dark"] .hub-art-banner,
  body[data-theme="dark"] .ma-hero,
  body[data-theme="dark"] .cal-hero,
  body[data-theme="dark"] .meeting-bar,
  body[data-theme="dark"] .rich-tb,
  body[data-theme="dark"] .mtg-rich-tip,
  body[data-theme="dark"] .rot-cfg-grid,
  body[data-theme="dark"] .storage-meter,
  body[data-theme="dark"] .mtg-custom-block {
    background: #162032 !important;
    border-color: #334155 !important;
    color: #F1F5F9 !important;
  }
  body[data-theme="dark"] .rich-canvas,
  body[data-theme="dark"] .mtg-custom-block-body,
  body[data-theme="dark"] .ma-title,
  body[data-theme="dark"] .card-title,
  body[data-theme="dark"] .cal-month-name,
  body[data-theme="dark"] .cal-ev-title,
  body[data-theme="dark"] h1, body[data-theme="dark"] h2, body[data-theme="dark"] h3 {
    color: #F8FAFC !important;
  }
  body[data-theme="dark"] input,
  body[data-theme="dark"] select,
  body[data-theme="dark"] textarea {
    background: #0F172A !important;
    color: #F1F5F9 !important;
    border-color: #475569 !important;
  }
  body[data-theme="dark"] .rich-btn,
  body[data-theme="dark"] .reset-btn,
  body[data-theme="dark"] .owner-chip,
  body[data-theme="dark"] .ma-cat-chip,
  body[data-theme="dark"] .pack-stat-pill,
  body[data-theme="dark"] .pack-chk-btn,
  body[data-theme="dark"] .retro-star-btn,
  body[data-theme="dark"] .retro-tag-btn,
  body[data-theme="dark"] .parking-btn,
  body[data-theme="dark"] .br-metric {
    background: #0F172A !important;
    color: #E2E8F0 !important;
    border-color: #475569 !important;
  }
  body[data-theme="dark"] table.mtg-rich-table,
  body[data-theme="dark"] .rot-tbl {
    background: #0F172A !important;
    color: #F1F5F9 !important;
  }
  body[data-theme="dark"] table.mtg-rich-table th,
  body[data-theme="dark"] .rot-tbl th {
    background: #334155 !important;
    color: #F8FAFC !important;
  }
  body[data-theme="dark"] table.mtg-rich-table td,
  body[data-theme="dark"] .rot-tbl td {
    border-color: #475569 !important;
  }
  body[data-theme="dark"] .parking-box,
  body[data-theme="dark"] .retro-strip,
  body[data-theme="dark"] .retro-note-box,
  body[data-theme="dark"] .cd-alert-bar {
    background: #272115 !important;
    border-color: #854D0E !important;
    color: #FEF3C7 !important;
  }
  body[data-theme="dark"] .parking-item {
    background: #1E293B !important;
    border-color: #713F12 !important;
  }
  body[data-theme="dark"] .parking-text { color: #F8FAFC !important; }
  body[data-theme="dark"] .cd-chip {
    background: #1E293B !important;
    border-color: #9A3412 !important;
    color: #FDBA74 !important;
  }
  .v34-tabs {
    display: flex;
    gap: 8px;
    margin-bottom: 12px;
    border-bottom: 1.5px solid #E2E8F0;
    padding-bottom: 8px;
  }
  .v34-tab {
    padding: 7px 14px;
    border-radius: 10px;
    border: 1.5px solid #CBD5E1;
    background: #F8FAFC;
    color: #334155;
    font-size: 13px;
    font-weight: 800;
    cursor: pointer;
  }
  .v34-tab.active {
    background: var(--primary);
    color: #FFFFFF;
    border-color: var(--primary);
  }
  .esc-reset-row {
    display: grid;
    grid-template-columns: 36px 1.2fr 1fr 1.2fr 32px;
    gap: 7px;
    align-items: center;
    padding: 8px 10px;
    border-radius: 10px;
    border: 1.5px solid #E2E8F0;
    background: #FFFFFF;
    margin-bottom: 7px;
  }
  .esc-reset-row.done { background: #F0FDF4; border-color: #BBF7D0; }
  .esc-reset-row input[type="text"] {
    width: 100%;
    padding: 5px 8px;
    border-radius: 7px;
    border: 1px solid #CBD5E1;
    font-size: 12.5px;
  }
  .hint-card {
    border: 1.5px solid #E2E8F0;
    border-radius: 12px;
    padding: 12px 14px;
    margin-bottom: 10px;
    background: #FFFFFF;
  }
  .hint-tiers {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 8px;
    margin-top: 8px;
  }
  @media (max-width: 720px) {
    .hint-tiers { grid-template-columns: 1fr; }
    .esc-reset-row { grid-template-columns: 30px 1fr 1fr 30px; }
  }
  .hint-tier {
    padding: 9px 10px;
    border-radius: 9px;
    border: 1px solid #E2E8F0;
    background: #F8FAFC;
    font-size: 12.5px;
  }
  .hint-tier.t1 { border-left: 4px solid #16A34A; }
  .hint-tier.t2 { border-left: 4px solid #F59E0B; }
  .hint-tier.t3 { border-left: 4px solid #DC2626; }
  .hint-tier label { display: block; font-size: 11px; font-weight: 800; color: #475569; margin-bottom: 4px; }
  .hint-tier textarea { width: 100%; min-height: 58px; padding: 6px 8px; border-radius: 7px; border: 1px solid #CBD5E1; font-size: 12.5px; resize: vertical; }
  .spoiler-blur { filter: blur(5px); cursor: pointer; transition: filter 0.15s ease; }
  .spoiler-blur.revealed { filter: none; }
  .budget-kpis {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(135px, 1fr));
    gap: 8px;
    margin-bottom: 12px;
  }
  .budget-kpi {
    padding: 10px 12px;
    border-radius: 11px;
    background: #F8FAFC;
    border: 1.5px solid #E2E8F0;
  }
  .budget-kpi small { display: block; font-size: 11px; font-weight: 700; color: #64748B; }
  .budget-kpi strong { font-size: 17px; font-weight: 800; color: #0F172A; }
  .budget-kpi.over { background: #FEF2F2; border-color: #FCA5A5; }
  .budget-kpi.over strong { color: #DC2626; }
  .budget-tbl {
    width: 100%;
    border-collapse: collapse;
    font-size: 12.5px;
  }
  .budget-tbl th, .budget-tbl td {
    border-bottom: 1px solid #E2E8F0;
    padding: 7px 6px;
    text-align: left;
    vertical-align: middle;
  }
  .budget-tbl th { background: #F8FAFC; font-weight: 800; color: #475569; font-size: 11.5px; }
  .budget-tbl input[type="text"], .budget-tbl input[type="number"] {
    width: 100%;
    padding: 5px 7px;
    border-radius: 7px;
    border: 1px solid #CBD5E1;
    font-size: 12.5px;
  }
  .reimburse-box {
    margin-top: 12px;
    padding: 11px 14px;
    border-radius: 12px;
    background: #EFF6FF;
    border: 1px solid #BFDBFE;
    font-size: 12.5px;
  }
  .hb-preview {
    background: #FFFFFF;
    border: 1.5px solid #CBD5E1;
    border-radius: 12px;
    padding: 20px 24px;
    max-height: 58vh;
    overflow-y: auto;
    font-size: 13.5px;
    line-height: 1.65;
    color: #0F172A;
  }
  .hb-preview h3 { margin: 16px 0 8px; padding-bottom: 4px; border-bottom: 1.5px solid #E2E8F0; color: var(--primary); font-size: 15.5px; }
  .hb-preview table { width: 100%; border-collapse: collapse; margin: 8px 0 12px; font-size: 12.5px; }
  .hb-preview th, .hb-preview td { border: 1px solid #CBD5E1; padding: 6px 8px; text-align: left; vertical-align: top; }
  .hb-preview th { background: #F1F5F9; font-weight: 800; }
  body[data-theme="dark"] .esc-reset-row,
  body[data-theme="dark"] .hint-card,
  body[data-theme="dark"] .budget-kpi,
  body[data-theme="dark"] .hb-preview {
    background: #1E293B !important;
    border-color: #334155 !important;
    color: #F1F5F9 !important;
  }
  body[data-theme="dark"] .hint-tier,
  body[data-theme="dark"] .reimburse-box {
    background: #162032 !important;
    border-color: #334155 !important;
    color: #E2E8F0 !important;
  }
  .tb-more-wrap {
    position: relative;
    display: inline-flex;
  }
  .tb-more-menu {
    display: none;
    position: absolute;
    right: 0;
    top: calc(100% + 6px);
    min-width: 238px;
    background: #FFFFFF;
    border: 1.5px solid #CBD5E1;
    border-radius: 13px;
    box-shadow: 0 12px 30px rgba(15,23,42,0.16);
    padding: 6px;
    z-index: 42;
  }
  .tb-more-wrap.open .tb-more-menu { display: block; }
  .tb-more-group {
    font-size: 11px;
    font-weight: 800;
    color: #64748B;
    padding: 6px 10px 3px;
    letter-spacing: 0.4px;
  }
  .tb-more-item {
    width: 100%;
    text-align: left;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    padding: 8px 10px;
    border: none;
    border-radius: 8px;
    background: transparent;
    color: #0F172A;
    font-size: 13px;
    font-weight: 700;
    cursor: pointer;
    transition: background 0.12s ease;
  }
  .tb-more-item:hover { background: #F1F5F9; color: var(--primary); }
  .tb-more-item small { font-size: 11px; font-weight: 600; color: #64748B; }
  .tb-more-div { height: 1px; background: #E2E8F0; margin: 5px 6px; }
  body[data-theme="dark"] .tb-more-menu {
    background: #1E293B !important;
    border-color: #475569 !important;
  }
  body[data-theme="dark"] .tb-more-item { color: #F1F5F9 !important; }
  body[data-theme="dark"] .tb-more-item:hover { background: #334155 !important; }
  body[data-theme="dark"] .tb-more-div { background: #334155 !important; }
  .sheet-search {
    background: #FFFFFF !important;
    color: #0F172A !important;
    color-scheme: light;
  }
  body[data-theme="dark"] .sheet-search {
    background: #0F172A !important;
    color: #F1F5F9 !important;
    color-scheme: dark;
  }
  .sheet-toolbar .btn,
  .meeting-bar .btn,
  .stage-bar .btn,
  .stage-btn,
  .tb-more-wrap .btn {
    white-space: nowrap !important;
  }
  .stage-bar-pro {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 8px 10px;
    margin-bottom: 10px;
    box-shadow: var(--shadow-sm);
  }
  .stage-bar-left {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 6px;
  }
  .stage-bar-right {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 6px;
  }
  .plan-health-details {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    margin-bottom: 10px;
    overflow: hidden;
  }
  .plan-health-details > summary {
    list-style: none;
    cursor: pointer;
    padding: 8px 14px;
    font-size: 12.5px;
    font-weight: 700;
    color: #334155;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    user-select: none;
  }
  .plan-health-details > summary::-webkit-details-marker { display: none; }
  .plan-health-details[open] > summary {
    border-bottom: 1px solid #E2E8F0;
    background: #F1F5F9;
  }
  .plan-health-body {
    padding: 12px 14px;
    display: flex;
    flex-direction: column;
    gap: 10px;
  }
  body[data-theme="dark"] .stage-bar-pro,
  body[data-theme="dark"] .plan-health-details {
    background: #1E293B !important;
    border-color: #334155 !important;
    color: #F1F5F9 !important;
  }
  body[data-theme="dark"] .plan-health-details > summary { color: #E2E8F0 !important; }
  body[data-theme="dark"] .plan-health-details[open] > summary { background: #162032 !important; }
  .ops-group-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
    margin-bottom: 10px;
  }
  .ops-group-head h3 { margin: 0; font-size: 15px; }
  .ops-item-row {
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .ops-item-row .chk-item { flex: 1; margin-bottom: 0; }
  .ops-del-btn {
    border: none;
    background: transparent;
    color: #94A3B8;
    font-size: 13px;
    font-weight: 800;
    padding: 4px 7px;
    border-radius: 7px;
    cursor: pointer;
  }
  .ops-del-btn:hover { background: #FEE2E2; color: #DC2626; }
  @media print {
    header, .tabs, .hub-art-banner, .meeting-bar, .rich-tb, .mtg-rich-tip,
    .mtg-img-bar, .parking-add-row, .parking-acts, .filter-bar, .cart-bar,
    .modal-bg, .toast, .pillar-strip, .search-wrap, .ma-toolbar, .ma-list,
    .ma-hero button, .mtg-top button, .mtg-custom-block-del {
      display: none !important;
    }
    body { background: #FFFFFF !important; color: #000000 !important; }
    main, .container {
      margin-left: 0 !important;
      max-width: 100% !important;
      width: 100% !important;
      padding: 0 !important;
    }
    .ma-layout { display: block !important; }
    .ma-editor, .rich-mtg-wrap, .parking-box, .mobile-brief-card {
      border: none !important;
      box-shadow: none !important;
      padding: 0 !important;
    }
    .rich-canvas { padding: 4px 0 !important; min-height: auto !important; }
    table, tr, .mtg-img-block, .mtg-custom-block, .cal-month-card {
      break-inside: avoid;
      page-break-inside: avoid;
    }
  }
  .sb-mini-btn.ro-locked {
    background: #FEF3C7 !important; color: #92400E !important; border-color: #F59E0B !important;
  }
  .ro-banner {
    display: none; align-items: center; justify-content: space-between; gap: 10px; flex-wrap: wrap;
    background: #FFFBEB; border: 1.5px solid #FCD34D; color: #92400E;
    padding: 8px 14px; border-radius: 12px; margin: 0 auto 12px; max-width: 1180px;
    font-size: 12.5px; font-weight: 700;
  }
  body.readonly-mode .ro-banner { display: flex; }
  body.readonly-mode #viewPlan input:not(.sheet-search):not([type="search"]),
  body.readonly-mode #viewPlan textarea,
  body.readonly-mode #viewPlan select:not(#planProjectSelect),
  body.readonly-mode #viewPlan [contenteditable="true"],
  body.readonly-mode #viewMeetings input:not(.sheet-search):not([type="search"]):not(.ma-search),
  body.readonly-mode #viewMeetings textarea,
  body.readonly-mode #viewMeetings select,
  body.readonly-mode #viewMeetings [contenteditable="true"],
  body.readonly-mode #viewProps input:not(.sheet-search):not([type="search"]),
  body.readonly-mode #viewProps textarea,
  body.readonly-mode #viewProps select,
  body.readonly-mode #viewCalendar input:not(.sheet-search):not([type="search"]),
  body.readonly-mode #viewCalendar select {
    pointer-events: none !important;
    background: transparent !important;
    border-color: transparent !important;
    box-shadow: none !important;
    resize: none !important;
    color: var(--ink) !important;
  }
  body.readonly-mode .row-op-btn.del,
  body.readonly-mode .ops-del-btn,
  body.readonly-mode .ops-edit-bar,
  body.readonly-mode .rich-toolbar {
    display: none !important;
  }
  body.dark-mode .ro-banner {
    background: #2D230B; border-color: #B45309; color: #FDE68A;
  }
  .cell-img-bar {
    display: flex; align-items: center; gap: 4px; flex-wrap: wrap;
    padding: 3px 5px 4px; border-top: 1px dashed #E2E8F0; background: #F8FAFC;
  }
  .cell-img-add {
    display: inline-flex; align-items: center; gap: 2px;
    padding: 2px 6px; border-radius: 6px; border: 1px solid #CBD5E1;
    background: #FFFFFF; color: #334155; font-size: 11px; font-weight: 700;
    cursor: pointer; white-space: nowrap; flex: 0 0 auto;
  }
  .cell-img-add:hover { border-color: var(--primary); color: var(--primary); background: var(--primary-light); }
  .att-thumb-wrap {
    position: relative; display: inline-block; width: 42px; height: 42px;
    border-radius: 6px; overflow: hidden; border: 1px solid #CBD5E1; background: #0F172A; flex: 0 0 auto;
  }
  .att-thumb-wrap.lg { width: 78px; height: 78px; border-radius: 9px; }
  .att-thumb-wrap img { width: 100%; height: 100%; object-fit: cover; cursor: zoom-in; display: block; }
  .att-thumb-del {
    position: absolute; top: 1px; right: 1px; width: 16px; height: 16px; border-radius: 50%;
    border: none; background: rgba(15,23,42,0.78); color: #FFFFFF; font-size: 10px; line-height: 1;
    cursor: pointer; display: flex; align-items: center; justify-content: center; padding: 0;
  }
  .att-thumb-del:hover { background: #DC2626; }
  .hub-att-strip {
    margin-top: 14px; padding: 10px 12px; border: 1px dashed #CBD5E1; border-radius: 12px;
    background: #F8FAFC;
  }
  .hub-att-head {
    display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap;
    font-size: 12.5px; font-weight: 800; color: #334155; margin-bottom: 6px;
  }
  .hub-att-list { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; min-height: 24px; }
  .img-lightbox-backdrop {
    position: fixed; inset: 0; z-index: 10050; display: none;
    align-items: center; justify-content: center; padding: 20px;
    background: rgba(15, 23, 42, 0.86); backdrop-filter: blur(4px);
  }
  .img-lightbox-backdrop.open { display: flex; }
  .img-lightbox-backdrop img {
    max-width: 92vw; max-height: 88vh; border-radius: 10px; box-shadow: 0 18px 48px rgba(0,0,0,0.45); background: #fff;
  }
  .img-lightbox-close {
    position: fixed; top: 18px; right: 20px; width: 38px; height: 38px; border-radius: 50%;
    border: 1px solid rgba(255,255,255,0.3); background: rgba(15,23,42,0.7); color: #fff;
    font-size: 20px; font-weight: 700; cursor: pointer;
  }
  body.readonly-mode .cell-img-add,
  body.readonly-mode .att-thumb-del,
  body.readonly-mode .hub-att-upload-btn { display: none !important; }
  body.dark-mode .cell-img-bar, body[data-theme="dark"] .cell-img-bar,
  body.dark-mode .hub-att-strip, body[data-theme="dark"] .hub-att-strip { background: #1E293B; border-color: #475569; }
  body.dark-mode .hub-att-head, body[data-theme="dark"] .hub-att-head { color: #E2E8F0; }
  body.dark-mode .cell-img-add, body[data-theme="dark"] .cell-img-add { background: #0F172A; color: #E2E8F0; border-color: #475569; }
  .row-drag-handle {
    display: inline-flex; align-items: center; justify-content: center;
    width: 22px; height: 24px; border-radius: 6px;
    color: #94A3B8; cursor: grab; font-size: 13px; font-weight: 800; line-height: 1;
    user-select: none; -webkit-user-select: none; flex: 0 0 auto;
    border: 1px solid transparent; letter-spacing: -2px;
  }
  .row-drag-handle:hover { background: #F1F5F9; color: var(--primary); border-color: #CBD5E1; }
  .row-drag-handle:active { cursor: grabbing; }
  tr.row-dragging { opacity: 0.45; }
  tr.drag-over-top > td { border-top: 3px solid var(--primary) !important; }
  tr.drag-over-bottom > td { border-bottom: 3px solid var(--primary) !important; }
  body.readonly-mode .row-drag-handle { pointer-events: none; opacity: 0.35; }
  body.dark-mode .row-drag-handle:hover, body[data-theme="dark"] .row-drag-handle:hover { background: #334155; color: #F1F5F9; border-color: #475569; }
  .row-op-btn.rev-btn {
    background: var(--primary-light);
    color: var(--primary);
    border-color: var(--primary);
    font-weight: 800;
    font-size: 11px;
    padding: 0 4px;
    width: auto;
    min-width: 24px;
  }
  .row-op-btn.rev-btn:hover { background: var(--primary); color: #fff; }
  .spot-status-dot {
    display: inline-block;
    margin-top: 3px;
    padding: 1px 5px;
    border-radius: 999px;
    font-size: 10px;
    font-weight: 800;
    line-height: 1.3;
    white-space: nowrap;
  }
  .spot-status-dot.pass { background: #DCFCE7; color: #166534; }
  .spot-status-dot.revise { background: #FEF3C7; color: #92400E; }
  .spot-status-dot.drop { background: #FEE2E2; color: #991B1B; }
  .spot-status-dot.pending { background: #E2E8F0; color: #475569; }
  .ratio-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 10px;
    margin-bottom: 10px;
  }
  .ratio-card {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 9px 11px;
  }
  .ratio-head {
    display: flex; align-items: center; justify-content: space-between; gap: 6px;
    font-size: 12px; font-weight: 800; color: #334155; margin-bottom: 6px;
  }
  .ratio-warn {
    font-size: 11px; font-weight: 700; color: #B45309; background: #FEF3C7;
    padding: 1px 6px; border-radius: 999px; white-space: nowrap;
  }
  .ratio-bar {
    height: 10px; border-radius: 999px; overflow: hidden; display: flex;
    background: #E2E8F0; margin-bottom: 6px;
  }
  .ratio-bar > div { height: 100%; transition: width .2s ease; }
  .ratio-legend {
    display: flex; flex-wrap: wrap; gap: 4px 10px; font-size: 11.5px; color: #475569; font-weight: 600;
  }
  .ratio-legend span { display: inline-flex; align-items: center; gap: 4px; }
  .ratio-dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; flex: 0 0 auto; }
  .props-agg-box {
    margin-top: 8px;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    background: #FFFFFF;
    overflow: hidden;
  }
  .props-agg-box > summary {
    cursor: pointer; list-style: none;
    padding: 8px 12px;
    display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap;
    font-size: 12.5px; font-weight: 700; color: #334155;
    background: #F8FAFC;
  }
  .props-agg-box > summary::-webkit-details-marker { display: none; }
  .props-agg-body { padding: 10px 12px; border-top: 1px solid #E2E8F0; }
  .props-agg-toolbar {
    display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; margin-bottom: 8px;
  }
  .props-agg-grid {
    display: grid; grid-template-columns: repeat(auto-fill, minmax(210px, 1fr)); gap: 6px;
    max-height: 280px; overflow-y: auto;
  }
  .props-agg-chip {
    border: 1px solid #E2E8F0; border-radius: 9px; padding: 6px 9px; background: #F8FAFC;
    font-size: 12px; display: flex; flex-direction: column; gap: 2px;
  }
  .props-agg-chip-top {
    display: flex; align-items: center; justify-content: space-between; gap: 6px; font-weight: 800; color: #0F172A;
  }
  .props-agg-qty {
    font-size: 11px; font-weight: 800; color: var(--primary); background: var(--primary-light);
    padding: 1px 6px; border-radius: 999px; white-space: nowrap;
  }
  .props-agg-from { font-size: 11px; color: #64748B; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .scale-badge-big {
    background: #FEF3C7 !important; color: #92400E !important; border: 1px solid #F59E0B !important; font-weight: 800 !important;
  }
  .scale-badge-all {
    background: #FEE2E2 !important; color: #991B1B !important; border: 1px solid #EF4444 !important; font-weight: 800 !important;
  }
  body.dark-mode .ratio-card, body[data-theme="dark"] .ratio-card { background: #1E293B; border-color: #334155; }
  body.dark-mode .ratio-head, body[data-theme="dark"] .ratio-head { color: #E2E8F0; }
  body.dark-mode .ratio-legend, body[data-theme="dark"] .ratio-legend { color: #CBD5E1; }
  body.dark-mode .props-agg-box, body[data-theme="dark"] .props-agg-box { background: #0F172A; border-color: #334155; }
  body.dark-mode .props-agg-box > summary, body[data-theme="dark"] .props-agg-box > summary { background: #1E293B; color: #E2E8F0; }
  body.dark-mode .props-agg-chip, body[data-theme="dark"] .props-agg-chip { background: #1E293B; border-color: #334155; }
  body.dark-mode .props-agg-chip-top, body[data-theme="dark"] .props-agg-chip-top { color: #F1F5F9; }
  .hdr-btn-roster {
    background: rgba(255,255,255,0.14);
    color: #fff;
    border: 1px solid rgba(255,255,255,0.28);
  }
  .hdr-btn-roster:hover { background: rgba(255,255,255,0.24); }
  .roster-cnt-pill {
    display: inline-flex; align-items: center; justify-content: center;
    min-width: 20px; height: 18px; padding: 0 6px; border-radius: 999px;
    background: rgba(255,255,255,0.24); color: #fff; font-size: 11px; font-weight: 800;
    margin-left: 2px;
  }
  .roster-modal { max-width: 820px !important; width: 96% !important; max-height: 88vh; overflow-y: auto; }
  .roster-tabs {
    display: flex; gap: 6px; margin-bottom: 14px; border-bottom: 1.5px solid var(--border); padding-bottom: 10px; flex-wrap: wrap;
  }
  .roster-tab-btn {
    padding: 7px 14px; border-radius: 10px; border: 1px solid var(--border);
    background: var(--surface); color: var(--muted); font-size: 13px; font-weight: 700; cursor: pointer;
  }
  .roster-tab-btn.active {
    background: var(--primary); color: #fff; border-color: var(--primary);
  }
  .roster-panel-box {
    background: #F8FAFC; border: 1px solid var(--border); border-radius: 12px; padding: 12px 14px; margin-bottom: 12px;
  }
  .roster-card-list { display: flex; flex-direction: column; gap: 8px; }
  .roster-card {
    border: 1px solid var(--border); border-radius: 12px; padding: 11px 13px; background: var(--surface);
    display: flex; flex-direction: column; gap: 8px;
  }
  .roster-card.disabled { opacity: 0.58; background: #F8FAFC; }
  .roster-card-top {
    display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap;
  }
  .roster-name-wrap { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
  .roster-name { font-size: 14.5px; font-weight: 800; color: var(--ink); }
  .roster-group-tag {
    font-size: 11.5px; font-weight: 700; padding: 2px 8px; border-radius: 999px;
    background: var(--primary-light); color: var(--primary);
  }
  .roster-role-sel {
    padding: 4px 8px; border-radius: 8px; border: 1px solid var(--border);
    font-size: 12px; font-weight: 700; background: #fff; color: #0F172A; cursor: pointer;
  }
  .roster-hub-row { display: flex; align-items: center; gap: 5px; flex-wrap: wrap; }
  .roster-hub-chip {
    padding: 3px 9px; border-radius: 999px; font-size: 11.5px; font-weight: 700;
    border: 1px solid var(--border); background: #F1F5F9; color: #64748B; cursor: pointer;
  }
  .roster-hub-chip.on {
    background: var(--primary-light); color: var(--primary); border-color: var(--primary);
  }
  .roster-enable-btn {
    padding: 4px 10px; border-radius: 999px; font-size: 11.5px; font-weight: 800; cursor: pointer; border: 1px solid;
  }
  .roster-enable-btn.on { background: #ECFDF5; color: #047857; border-color: #6EE7B7; }
  .roster-enable-btn.off { background: #FEF2F2; color: #B91C1C; border-color: #FCA5A5; }
  .roster-paste-area {
    width: 100%; min-height: 82px; padding: 9px 11px; border-radius: 10px;
    border: 1px solid var(--border); font-size: 13px; font-family: inherit; resize: vertical;
    background: #fff; color: #0F172A;
  }
  .access-session-banner {
    display: none; align-items: center; justify-content: space-between; gap: 10px; flex-wrap: wrap;
    background: #EFF6FF; border: 1.5px solid #93C5FD; color: #1E3A8A;
    padding: 8px 14px; border-radius: 12px; margin: 0 auto 12px; max-width: 1180px;
    font-size: 12.5px; font-weight: 700;
  }
  .access-session-banner.show { display: flex; }
  body.dark-mode .roster-panel-box, body[data-theme="dark"] .roster-panel-box { background: #1E293B; border-color: #334155; }
  body.dark-mode .roster-card, body[data-theme="dark"] .roster-card { background: #0F172A; border-color: #334155; }
  body.dark-mode .roster-role-sel, body[data-theme="dark"] .roster-role-sel,
  body.dark-mode .roster-paste-area, body[data-theme="dark"] .roster-paste-area {
    background: #1E293B; color: #F1F5F9; border-color: #475569;
  }
  body.dark-mode .roster-hub-chip, body[data-theme="dark"] .roster-hub-chip { background: #1E293B; color: #94A3B8; border-color: #334155; }
  body.dark-mode .access-session-banner, body[data-theme="dark"] .access-session-banner { background: #172554; border-color: #1D4ED8; color: #BFDBFE; }
  .me-export-quick {
    display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap;
    margin-bottom: 10px;
  }
  .me-export-quick-btns { display: flex; gap: 6px; flex-wrap: wrap; }
  .me-export-count { font-size: 12px; font-weight: 700; color: var(--primary); }
  .me-export-list {
    max-height: 300px; overflow-y: auto; display: flex; flex-direction: column; gap: 6px;
    padding: 4px 2px; border-top: 1px solid var(--border); border-bottom: 1px solid var(--border);
  }
  .me-export-row {
    display: flex; align-items: flex-start; gap: 10px; padding: 9px 11px; border-radius: 10px;
    border: 1px solid var(--border); background: var(--surface); cursor: pointer;
    transition: border-color .15s, background .15s;
  }
  .me-export-row:hover { border-color: var(--primary); background: var(--primary-light); }
  .me-export-row input[type="checkbox"] {
    margin-top: 3px; width: 16px; height: 16px; accent-color: var(--primary); cursor: pointer; flex: 0 0 auto;
  }
  .me-export-info { flex: 1; min-width: 0; }
  .me-export-top { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; margin-bottom: 2px; }
  .me-export-title { font-size: 13.5px; font-weight: 700; color: var(--ink); word-break: break-word; }
  .me-export-sub { font-size: 11.5px; color: var(--muted); margin-top: 2px; }
  body.dark-mode .me-export-row { background: #1E293B; border-color: #334155; }
  body.dark-mode .me-export-row:hover { background: #263449; border-color: var(--primary); }
  .ui-dlg-backdrop {
    position: fixed; inset: 0; z-index: 9999; display: none;
    align-items: center; justify-content: center; padding: 16px;
    background: rgba(15, 23, 42, 0.48); backdrop-filter: blur(4px);
    animation: uiDlgFade .14s ease-out;
  }
  .ui-dlg-backdrop.open { display: flex; }
  @keyframes uiDlgFade { from { opacity: 0; } to { opacity: 1; } }
  .ui-dlg-card {
    width: 100%; max-width: 420px; background: var(--card, #fff); color: var(--ink, #0F172A);
    border: 1px solid var(--border, #DCE6E3); border-radius: 18px;
    box-shadow: 0 22px 50px rgba(15, 23, 42, 0.22); overflow: hidden;
    animation: uiDlgPop .16s cubic-bezier(.22,1,.36,1);
  }
  @keyframes uiDlgPop { from { opacity: 0; transform: translateY(8px) scale(.97); } to { opacity: 1; transform: none; } }
  .ui-dlg-head {
    display: flex; align-items: center; gap: 10px; padding: 16px 20px 8px;
    font-size: 15.5px; font-weight: 800; color: var(--ink, #0F172A);
  }
  .ui-dlg-icon {
    width: 32px; height: 32px; border-radius: 10px; flex-shrink: 0;
    display: inline-flex; align-items: center; justify-content: center;
    background: var(--primary-light, #E6F4F1); color: var(--primary, #1E6B68);
  }
  .ui-dlg-icon.danger { background: #FEF2F2; color: #DC2626; }
  .ui-dlg-body { padding: 4px 20px 16px; font-size: 13.5px; color: var(--muted, #475569); line-height: 1.6; white-space: pre-line; }
  .ui-dlg-input {
    width: 100%; box-sizing: border-box; margin-top: 10px; padding: 10px 12px;
    border: 1.5px solid var(--border, #CBD5E1); border-radius: 10px;
    font-size: 14px; font-family: inherit; color: var(--ink, #0F172A); background: var(--bg, #F8FAFC);
    outline: none; transition: border-color .15s, box-shadow .15s;
  }
  .ui-dlg-input:focus { border-color: var(--primary, #1E6B68); background: var(--card, #fff); box-shadow: 0 0 0 3px rgba(30,107,104,.14); }
  .ui-dlg-foot {
    display: flex; justify-content: flex-end; gap: 8px; padding: 12px 20px 16px;
    border-top: 1px solid var(--border, #E2E8F0); background: rgba(248,250,252,.65);
  }
  body.dark-mode .ui-dlg-card { background: #1E293B; border-color: #334155; color: #F1F5F9; }
  body.dark-mode .ui-dlg-head { color: #F8FAFC; }
  body.dark-mode .ui-dlg-body { color: #CBD5E1; }
  body.dark-mode .ui-dlg-input { background: #0F172A; border-color: #334155; color: #F8FAFC; }
  body.dark-mode .ui-dlg-foot { background: rgba(15,23,42,.5); border-color: #334155; }
  .ui-dlg-btn {
    border: 1.5px solid var(--border, #CBD5E1); border-radius: 10px; padding: 8px 16px;
    font-size: 13px; font-weight: 700; cursor: pointer; background: var(--card, #fff);
    color: var(--ink, #334155); transition: .15s; white-space: nowrap;
  }
  .ui-dlg-btn:hover { filter: brightness(.97); }
  .ui-dlg-btn.primary { background: var(--primary, #1E6B68); border-color: var(--primary, #1E6B68); color: #fff; }
  .ui-dlg-btn.danger { background: #DC2626; border-color: #DC2626; color: #fff; }
  .cart-bar {
    color: var(--ink, #0F172A) !important;
  }
  .cart-bar .cart-info,
  .cart-bar .cart-info * {
    color: var(--ink, #0F172A);
  }
  body.dark-mode .cart-bar {
    background: rgba(15, 23, 42, 0.94) !important;
    border-top-color: #334155 !important;
    color: #F8FAFC !important;
  }
  body.dark-mode .cart-bar .cart-info,
  body.dark-mode .cart-bar .cart-info * {
    color: #F8FAFC !important;
  }
  .sb-mini-btn {
    white-space: nowrap !important;
    flex: 0 0 auto;
    padding: 6px 10px;
  }
  @media (min-width: 960px) {
    .sb-mini-btn { flex: 1; padding: 6px 6px; font-size: 11px; }
  }
  @media (max-width: 959px) {
    #btnToggleSidebar { display: none !important; }
    .header-actions { flex-wrap: wrap; gap: 6px; width: 100%; }
    .sidebar-focus-bar { margin-top: 0; gap: 6px; }
    .tabs { display: flex !important; gap: 6px; }
    .tabs .tab-btn { flex: 1 1 0; min-width: 0; overflow: hidden; text-overflow: ellipsis; padding: 8px 6px; font-size: 12px; }
  }
  @media (max-width: 720px) {
    .cart-bar { bottom: 60px !important; left: 0 !important; right: 0 !important; padding: 8px 12px; }
    .header-mascot-img { height: 54px !important; }
    header h1 { font-size: 16px !important; }
    .hdr-btn { padding: 5px 9px; font-size: 11.5px; }
    .sb-mini-btn { padding: 5px 9px; font-size: 11.5px; }
  }
  @media (max-width: 640px) {
    .hub-art-banner { padding: 10px 12px !important; gap: 10px !important; }
    .hub-art-thumb { width: 76px !important; height: 46px !important; border-radius: 10px !important; }
    .hub-art-copy h2 { font-size: 14px !important; }
    .hub-art-copy p { font-size: 11.5px !important; }
  }
  @media (max-width: 720px) {
    header { padding: 8px 10px 8px !important; }
    .hub-bar { padding: 2px 0 6px !important; gap: 6px !important; }
    .hub-pill { min-width: auto !important; padding: 6px 11px !important; border-radius: 999px !important; }
    .hub-pill .hub-sub { display: none !important; }
    .hub-pill .hub-name { font-size: 12px !important; white-space: nowrap; }
    .header-top { gap: 6px !important; margin-bottom: 6px !important; }
    .header-mascot-img { height: 42px !important; border-radius: 8px !important; }
    .tabs { margin-top: 6px !important; }
  }
  :root {
    --bg-surface: #FFFFFF;
    --bg-elevated: #F8FAFC;
    --bg-row-ops: #F4F7F6;
    --text-main: #0F172A;
    --text-muted: #64748B;
    --border-subtle: #CBD5E1;
    --danger-bg: #FEE2E2;
    --danger-text: #DC2626;
    --z-sticky-c1: 5;
    --z-sticky-c0: 6;
    --z-thead: 20;
    --z-header: 40;
    --z-sidebar: 45;
    --z-drawer: 60;
    --z-modal: 90;
    --z-popover: 120;
    --z-toast: 200;
    --z-lightbox: 10050;
  }
  body.dark-mode, body[data-theme="dark"] {
    --bg-surface: #1E293B;
    --bg-elevated: #0F172A;
    --bg-row-ops: #162032;
    --text-main: #F1F5F9;
    --text-muted: #94A3B8;
    --border-subtle: #334155;
    --danger-bg: rgba(220, 38, 38, 0.2);
    --danger-text: #FCA5A5;
  }
  :focus:not(:focus-visible) { outline: none; }
  button:focus-visible,
  a:focus-visible,
  input:focus-visible,
  select:focus-visible,
  textarea:focus-visible,
  [tabindex]:focus-visible {
    outline: 2px solid var(--primary);
    outline-offset: 2px;
  }
  .cell-inp:focus-visible,
  .cell-sel:focus-visible,
  .cell-ta:focus-visible {
    outline: 2px solid var(--primary);
    outline-offset: -2px;
  }
  .table-scroll, .excel-scroll, .sheet-wrap, .modal-box, .modal-body,
  .drawer-body, .sidebar, .fr-body, .roster-body, .row-act-popover {
    overscroll-behavior: contain;
  }
  .excel-tbl thead th.sticky-c0 { left: 0; z-index: var(--z-thead); width: 98px; min-width: 98px; text-align: center; }
  .excel-tbl thead th.sticky-c1 { left: 98px; z-index: var(--z-thead); }
  .excel-tbl tbody td.sticky-c0 {
    width: 98px; min-width: 98px; z-index: var(--z-sticky-c0);
    background: var(--bg-row-ops); padding: 5px 5px;
    border-right: 2px solid var(--border-subtle);
  }
  .excel-tbl tbody td.sticky-c1 {
    left: 98px; z-index: var(--z-sticky-c1);
    border-right: 2px solid var(--border-subtle);
  }
  .row-ops-compact {
    display: flex; flex-direction: column; gap: 3px; width: 100%;
  }
  .row-ops-r {
    display: flex; align-items: center; justify-content: space-between; gap: 3px;
  }
  .row-op-btn.more-btn {
    width: 24px; flex-shrink: 0; font-weight: 800; color: var(--text-muted);
  }
  .row-op-btn.more-btn[aria-expanded="true"] {
    background: var(--primary-light); border-color: var(--primary); color: var(--primary);
  }
  .row-act-popover {
    position: fixed;
    z-index: var(--z-popover);
    min-width: 176px;
    background: var(--bg-surface);
    color: var(--text-main);
    border: 1px solid var(--border-subtle);
    border-radius: 10px;
    box-shadow: 0 10px 28px rgba(15, 23, 42, 0.16), 0 2px 6px rgba(15, 23, 42, 0.08);
    padding: 5px;
    display: none;
    flex-direction: column;
    gap: 2px;
  }
  .row-act-popover.open { display: flex; }
  .row-act-item {
    display: flex; align-items: center; gap: 8px; width: 100%;
    border: none; background: transparent; color: var(--text-main);
    font-family: inherit; font-size: 13px; font-weight: 500;
    padding: 7px 10px; border-radius: 7px; cursor: pointer; text-align: left;
    transition: background 0.12s ease, color 0.12s ease;
  }
  .row-act-item:hover, .row-act-item:focus-visible {
    background: var(--bg-elevated); color: var(--primary);
  }
  .row-act-item svg { width: 14px; height: 14px; flex-shrink: 0; stroke: currentColor; fill: none; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }
  .row-act-item.danger { color: var(--danger-text); }
  .row-act-item.danger:hover, .row-act-item.danger:focus-visible {
    background: var(--danger-bg); color: var(--danger-text);
  }
  .row-act-sep { height: 1px; background: var(--border-subtle); margin: 3px 6px; opacity: 0.65; }
  body.readonly-mode .row-act-item.edit-only { display: none; }
  :root {
    --r-sm: 6px;
    --r-md: 10px;
    --r-lg: 14px;
    --r-pill: 999px;
  }
  .excel-tbl tbody td.sticky-c1,
  .kpi-num, .kpi-val, .stat-num, .stat-val,
  .ratio-num, .ratio-pct, .ratio-bar-label, .ratio-legend,
  .spot-status-dot, .count-badge, .plan-footer-stat,
  input[type="number"], .cell-inp[data-col="0"] {
    font-variant-numeric: tabular-nums;
  }
  .row-op-btn, .row-drag-handle, .cell-img-add, .cell-img-thumb { border-radius: var(--r-sm); }
  .row-act-popover, .spotlight-inp, .btn, .btn-outline, .btn-primary, .reset-btn { border-radius: var(--r-md); }
  .row-act-item { border-radius: var(--r-sm); }
  .spot-status-dot, .hub-pill { border-radius: var(--r-pill); }
  @media (max-width: 720px) {
    .excel-tbl thead th.sticky-c0 { width: 118px; min-width: 118px; }
    .excel-tbl thead th.sticky-c1 { left: 118px; }
    .excel-tbl tbody td.sticky-c0 { width: 118px; min-width: 118px; padding: 6px; }
    .excel-tbl tbody td.sticky-c1 { left: 118px; }
    .row-ops-compact { gap: 5px; }
    .row-ops-r { gap: 5px; }
    .row-op-btn {
      height: 36px;
      min-width: 32px;
      font-size: 13px;
    }
    .row-op-btn.more-btn { width: 32px; }
    .row-op-btn svg { width: 16px; height: 16px; }
    .row-drag-handle { width: 22px !important; height: 36px; font-size: 15px; }
    .row-act-popover { min-width: 204px; padding: 6px; }
    .row-act-item { min-height: 40px; padding: 10px 12px; font-size: 14px; }
    .btn, .btn-outline, .btn-primary { min-height: 38px; padding-top: 8px; padding-bottom: 8px; }
    .spot-status-dot { font-size: 11px; padding: 2px 7px; }
  }
  .sb-storage-meter {
    margin-top: 6px; padding: 6px 8px;
    border-radius: var(--r-sm, 6px);
    background: rgba(255, 255, 255, 0.08);
    border: 1px solid rgba(255, 255, 255, 0.14);
    font-size: 11px; line-height: 1.25;
    color: rgba(255, 255, 255, 0.85);
    font-variant-numeric: tabular-nums;
    cursor: pointer;
  }
  .sb-storage-row { display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px; gap: 6px; }
  .sb-storage-track { width: 100%; height: 4px; border-radius: 999px; background: rgba(255, 255, 255, 0.18); overflow: hidden; }
  .sb-storage-fill { height: 100%; width: 2%; border-radius: 999px; background: #34D399; transition: width 0.25s ease, background 0.25s ease; }
  .sb-storage-meter.warn .sb-storage-fill { background: #FBBF24; }
  .sb-storage-meter.warn { border-color: rgba(251, 191, 36, 0.45); }
  .sb-storage-meter.danger .sb-storage-fill { background: #F87171; }
  .sb-storage-meter.danger { border-color: rgba(248, 113, 113, 0.55); color: #FEE2E2; }
  body.sidebar-collapsed .sb-storage-meter { display: none; }
  .sb-backup-row {
    display: flex; align-items: center; justify-content: space-between;
    gap: 6px; margin-top: 5px; font-size: 10.5px; line-height: 1.2;
  }
  .sb-backup-badge {
    display: inline-flex; align-items: center; gap: 4px;
    color: rgba(255, 255, 255, 0.85);
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
  }
  .sb-backup-dot { width: 6px; height: 6px; border-radius: 50%; background: #34D399; flex-shrink: 0; }
  .sb-backup-badge.dirty .sb-backup-dot { background: #FBBF24; }
  .sb-backup-badge.dirty { color: #FEF3C7; font-weight: 600; }
  .sb-undo-btn {
    border: 1px solid rgba(255, 255, 255, 0.28);
    background: rgba(255, 255, 255, 0.14);
    color: #FFFFFF; font-family: inherit; font-size: 10.5px; font-weight: 600;
    padding: 2px 7px; border-radius: 5px; cursor: pointer;
    display: none; align-items: center; gap: 3px; white-space: nowrap;
  }
  .sb-undo-btn.visible { display: inline-flex; }
  .sb-undo-btn:hover { background: rgba(255, 255, 255, 0.26); }
  @page { size: landscape; margin: 12mm; }
  @media print {
    header, .sidebar, .sidebar-focus-bar, .sb-storage-meter, .row-act-popover,
    .toast, .modal-backdrop, .cart-bar, .plan-toolbar, .tabs, .hub-bar,
    .excel-tbl thead th.sticky-c0, .excel-tbl tbody td.sticky-c0,
    .row-drag-handle, .cell-img-add, .sb-undo-btn {
      display: none !important;
    }
    body, .app-shell, .main-content, .plan-wrap {
      background: #FFFFFF !important;
      color: #0F172A !important;
      margin: 0 !important;
      padding: 0 !important;
      max-width: none !important;
      box-shadow: none !important;
    }
    .excel-tbl {
      width: 100% !important;
      border-collapse: collapse !important;
      font-size: 11px !important;
    }
    .excel-tbl thead { display: table-header-group; }
    .excel-tbl tr { break-inside: avoid; page-break-inside: avoid; }
    .excel-tbl th, .excel-tbl td {
      position: static !important;
      border: 1px solid #94A3B8 !important;
      background: #FFFFFF !important;
      color: #0F172A !important;
      padding: 5px 6px !important;
    }
    .excel-tbl th {
      background: #F1F5F9 !important;
      font-weight: 700 !important;
    }
    .cell-inp, .cell-sel, .cell-ta {
      border: none !important;
      background: transparent !important;
      color: #0F172A !important;
      padding: 0 !important;
    }
  }
  .card, .game-card, .kpi-card, .stat-card, .plan-card, .sync-box,
  .sheet-wrap, .plan-wrap, .ops-card, .meeting-card, .vault-card,
  .btn, .btn-outline, .btn-primary, .reset-btn, .filter-bar, .toolbar,
  .ratio-card, .ratio-bar-wrap, .prop-summary-card {
    box-shadow: none !important;
  }
  .card, .game-card, .kpi-card, .stat-card, .plan-card, .ops-card,
  .meeting-card, .vault-card, .prop-summary-card {
    border-color: var(--border-subtle);
  }
  .plan-sheet-hint {
    font-size: 12px;
    color: var(--text-muted);
    padding: 4px 2px;
    background: transparent;
    border: none;
  }
@media (max-width: 720px) {
  body { padding-bottom: calc(28px + env(safe-area-inset-bottom, 0px)); }
  .proj-bar { padding: 12px !important; }
  .proj-row { flex-direction: column !important; align-items: stretch !important; gap: 8px !important; }
  .proj-row > div[style*="display:flex"] { width: 100%; flex-wrap: wrap !important; }
  .proj-fields-grid { grid-template-columns: 1fr !important; gap: 8px !important; }
  .proj-fields-grid .pf-item { grid-column: auto !important; }
  .out-slot-tabs, .arc-chips, .wb-tabs {
    flex-wrap: nowrap !important;
    overflow-x: auto !important;
    -webkit-overflow-scrolling: touch;
    scrollbar-width: none;
    max-width: 100%;
    padding-bottom: 4px;
  }
  .out-slot-tabs::-webkit-scrollbar, .arc-chips::-webkit-scrollbar, .wb-tabs::-webkit-scrollbar { display: none; }
  .out-slot-btn, .arc-chip, .wb-tab {
    flex: 0 0 auto !important;
    min-height: 40px;
    padding: 8px 13px !important;
    white-space: nowrap;
  }
  .arc-btn, .reset-btn, .btn { min-height: 40px; }
  .arc-hero { flex-direction: column !important; align-items: flex-start !important; gap: 12px !important; padding: 16px !important; }
  .arc-kpi-row { width: 100%; display: grid !important; grid-template-columns: repeat(3, minmax(0, 1fr)) !important; gap: 8px !important; }
  .arc-kpi { padding: 10px 8px !important; text-align: center; }
  .arc-kpi-val { font-size: 16px !important; }
  .arc-events-grid { grid-template-columns: 1fr !important; }
  .arc-detail-hdr { flex-direction: column !important; align-items: flex-start !important; padding: 14px !important; }
  .arc-detail-actions { width: 100%; }
  .arc-detail-actions .arc-btn { flex: 1 1 calc(50% - 4px); justify-content: center; }
  .arc-st-actions { width: 100%; flex-wrap: wrap !important; }
  .arc-st-actions > * { flex: 1 1 auto; justify-content: center; text-align: center; }
  .card-actions { flex-direction: column !important; }
  .card-actions > * { width: 100% !important; }
  input[type="text"], input[type="search"], input[type="url"], input[type="date"], select, textarea { font-size: 16px !important; }
  .table-wrap, .sheet-wrap { -webkit-overflow-scrolling: touch; }
  /* Outdoor Event-Day Mobile: Station Cards */
  .stage-bar { flex-direction: column !important; align-items: stretch !important; gap: 8px !important; padding: 10px !important; }
  .stage-bar-left, .stage-bar-right { width: 100%; display: flex; flex-wrap: nowrap; overflow-x: auto; gap: 6px; -webkit-overflow-scrolling: touch; scrollbar-width: none; }
  .stage-bar-left::-webkit-scrollbar, .stage-bar-right::-webkit-scrollbar { display: none; }
  .stage-bar-left > *, .stage-bar-right > * { flex: 0 0 auto; min-height: 42px; }
  .view-toggle { width: 100%; display: grid !important; grid-template-columns: 1fr 1fr; }
  .view-toggle .vt-btn { min-height: 42px; justify-content: center; text-align: center; font-size: 13.5px !important; }
  .remix-card, .game-card { padding: 16px 14px !important; gap: 10px !important; border-radius: 14px !important; }
  .remix-card h3, .game-card h3, .game-title { font-size: 16.5px !important; line-height: 1.4 !important; }
  .remix-card .btn, .game-card .btn, .remix-card .reset-btn { min-height: 44px !important; font-size: 14px !important; }
  /* Outdoor Event-Day Mobile: Props Summary & Warehouse */
  .prop-matrix { grid-template-columns: 1fr !important; gap: 10px !important; }
  .prop-card { padding: 14px !important; font-size: 14.5px !important; line-height: 1.55 !important; }
  .vault-table { font-size: 14px !important; }
  .vault-table th, .vault-table td { padding: 10px 8px !important; }
  .vault-table button, .vault-toolbar button { min-height: 42px !important; }
  /* Outdoor Event-Day Mobile: Ops Checklist (One-Thumb Checkoff) */
  .ops-card { padding: 14px 12px !important; border-radius: 14px !important; }
  .ops-card h3 { font-size: 16px !important; flex-wrap: wrap; gap: 8px; }
  .ops-progress { height: 10px !important; margin-bottom: 12px !important; }
  .ops-item-row { align-items: center !important; gap: 8px !important; }
  .chk-item { padding: 12px 8px !important; gap: 12px !important; font-size: 15px !important; line-height: 1.5 !important; flex: 1; }
  .chk-item input[type="checkbox"] { width: 24px !important; height: 24px !important; margin-top: 1px !important; }
  .chk-time { font-size: 12.5px !important; padding: 3px 8px !important; display: inline-block; margin-bottom: 2px; }
  .ops-del-btn { min-width: 38px !important; min-height: 38px !important; display: inline-flex; align-items: center; justify-content: center; font-size: 15px !important; }
  .modal { max-height: 92vh !important; border-radius: 16px 16px 0 0 !important; padding-bottom: calc(16px + env(safe-area-inset-bottom, 0px)) !important; }
}
</style>
<link rel="manifest" href="manifest.json">
<meta name="theme-color" content="#1B4332">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<meta name="apple-mobile-web-app-title" content="活動組資料庫">
</head>
<body>
<header>
  <div class="hub-bar" id="hubBar">
    <button type="button" class="hub-pill active" data-hub="outdoor" onclick="switchHub('outdoor')">
      <span class="hub-ic" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3L3.5 19h17L12 3z" fill="currentColor" fill-opacity="0.16"/><path d="M12 3v16"/><path d="M9.5 19l2.5-5 2.5 5"/><path d="M2 19h20"/></svg></span>
      <span class="hub-lbl"><span class="hub-lbl-main">嘉年華 ／ HOORAY</span><small>音樂公園・營會闖關</small></span>
    </button>
    <button type="button" class="hub-pill" data-hub="bigday" onclick="switchHub('bigday')">
      <span class="hub-ic" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="3" width="6" height="11" rx="3" fill="currentColor" fill-opacity="0.18"/><path d="M5 11a7 7 0 0 0 14 0"/><path d="M12 18v3"/><path d="M8.5 21h7"/></svg></span>
      <span class="hub-lbl"><span class="hub-lbl-main">BIG DAY</span><small>教會主持・節目企劃</small></span>
    </button>
    <button type="button" class="hub-pill" data-hub="escape" onclick="switchHub('escape')">
      <span class="hub-ic" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="8.5" cy="14.5" r="4.5" fill="currentColor" fill-opacity="0.16"/><path d="M12 11l7.5-7.5"/><path d="M16.5 6.5l2.5 2.5"/><path d="M14 9l2 2"/></svg></span>
      <span class="hub-lbl"><span class="hub-lbl-main">密室逃脫</span><small>歷屆原格式・劇本與檔案</small></span>
    </button>
    <button type="button" class="hub-pill" data-hub="archives" onclick="switchHub('archives')">
      <span class="hub-ic" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="4.5" rx="1.2" fill="currentColor" fill-opacity="0.16"/><path d="M5 8.5V19a1.5 1.5 0 0 0 1.5 1.5h11A1.5 1.5 0 0 0 19 19V8.5"/><path d="M9.5 13h5"/></svg></span>
      <span class="hub-lbl"><span class="hub-lbl-main">歷屆檔案庫</span><small>2017–2026 歷屆闖關總檔</small></span>
    </button>
    <button type="button" class="hub-pill" data-hub="props" onclick="switchHub('props')">
      <span class="hub-ic" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8.5A2.5 2.5 0 0 1 5.5 6h13A2.5 2.5 0 0 1 21 8.5v9a2.5 2.5 0 0 1-2.5 2.5h-13A2.5 2.5 0 0 1 3 17.5v-9z" fill="currentColor" fill-opacity="0.16"/><path d="M8 6V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v1"/><path d="M3 11.5h18"/><path d="M10 11.5v2h4v-2"/></svg></span>
      <span class="hub-lbl"><span class="hub-lbl-main">道具倉庫</span><small>獨立盤點・常備道具匯入</small></span>
    </button>
    <button type="button" class="hub-pill" data-hub="calendar" onclick="switchHub('calendar')">
      <span class="hub-ic" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4.5" width="18" height="16.5" rx="2.5" fill="currentColor" fill-opacity="0.16"/><path d="M3 9.5h18"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/><circle cx="8.5" cy="14" r="1" fill="currentColor"/><circle cx="12" cy="14" r="1" fill="currentColor"/><circle cx="15.5" cy="14" r="1" fill="currentColor"/></svg></span>
      <span class="hub-lbl"><span class="hub-lbl-main">年度行事曆</span><small>全年度排程・各活動負責人</small></span>
    </button>
    <button type="button" class="hub-pill" data-hub="meetings" onclick="switchHub('meetings')">
      <span class="hub-ic" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3.5h9l4 4V20a1.5 1.5 0 0 1-1.5 1.5h-11A1.5 1.5 0 0 1 5 20V5A1.5 1.5 0 0 1 6.5 3.5z" fill="currentColor" fill-opacity="0.16"/><path d="M15 3.5V8h4"/><path d="M8.5 12h7"/><path d="M8.5 15.5h7"/><path d="M8.5 19h4.5"/></svg></span>
      <span class="hub-lbl"><span class="hub-lbl-main">會議記錄庫</span><small>跨活動存檔・自動同步搜尋</small></span>
    </button>
  </div>
  <div class="header-top">
    <div class="header-title-wrap">
      <img class="header-mascot-img" id="hubMascotImg" src="__OUTDOOR_ART_URI__" alt="分館吉祥物" />
      <h1>活動組資料庫</h1>
      <div class="stats-pill" id="headerStats">母庫 __TOTAL_GAMES__ 款</div>
    </div>
    <div class="header-actions">
      <button type="button" class="hdr-btn hdr-btn-smart" onclick="openSpotlight()" title="全站搜尋 (⌘K)"><svg class="hdr-btn-ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/></svg> 全站搜尋 <kbd>⌘K</kbd></button>
      <button type="button" class="hdr-btn hdr-btn-add" onclick="onPrimaryAddClick()">＋ 新增母庫</button>
      <button type="button" class="hdr-btn hdr-btn-sync" onclick="openSyncModal()"><svg class="hdr-btn-ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3v12"/><path d="M7 10l5 5 5-5"/><path d="M4 19h16"/></svg> 同步／匯出</button>
      <button type="button" class="hdr-btn hdr-btn-roster" id="btnOpenRoster" onclick="openRosterModal()" title="匯入活動組人員名單與開通分館存取權限"><svg class="hdr-btn-ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg> 人員與權限 <span class="roster-cnt-pill" id="rosterCountPill">11</span></button>
      <div class="sidebar-focus-bar">
        <button type="button" class="sb-mini-btn" id="btnToggleSidebar" onclick="toggleSidebarCollapse()" title="收合側邊欄進入投影專注模式 (快捷鍵 [)">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M9 4v16"/><path d="M15 9l-3 3 3 3"/></svg>
          專注
        </button>
        <button type="button" class="sb-mini-btn" id="btnToggleReadOnly" onclick="toggleReadOnlyMode()" title="切換瀏覽鎖定（防誤觸鍵盤與誤刪）">
          <svg id="roBtnIcon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 9.9-1"/></svg>
          <span id="roBtnLabel">編輯中</span>
        </button>
        <button type="button" class="sb-mini-btn" id="btnToggleDark" onclick="toggleDarkMode()" title="切換深夜護眼模式">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>
          深色
        </button>
      </div>
      <div class="sb-storage-meter" id="sbStorageMeter" onclick="openSyncModal()" title="本機瀏覽器儲存空間用量（上限約 5MB）。點擊開啟同步／匯出備份。">
        <div class="sb-storage-row">
          <span>本機空間</span>
          <span id="sbStorageText">計算中…</span>
        </div>
        <div class="sb-storage-track"><div class="sb-storage-fill" id="sbStorageFill"></div></div>
        <div class="sb-backup-row">
          <span class="sb-backup-badge" id="sbBackupBadge"><span class="sb-backup-dot"></span><span id="sbBackupText">已備份</span></span>
          <button type="button" class="sb-undo-btn" id="btnPlanUndo" onclick="event.stopPropagation();undoLastPlanChange()" title="復原上一步變更 (⌘Z / Ctrl+Z)">↩ 復原</button>
        </div>
      </div>
    </div>
  </div>
  <div class="tabs">
    <button type="button" class="tab-btn" id="tabPlan" onclick="switchTab('plan')">年度企劃</button>
    <button type="button" class="tab-btn active" id="tabGames" onclick="switchTab('games')">📚 母庫速查</button>
    <button type="button" class="tab-btn" id="tabProps" onclick="switchTab('props')">🎒 道具矩陣</button>
    <button type="button" class="tab-btn" id="tabOps" onclick="switchTab('ops')">📋 場控Check</button>
  </div>
</header>

<button type="button" class="sidebar-expand-fab" id="sidebarExpandFab" onclick="toggleSidebarCollapse()" title="展開左側選單 (快捷鍵 [)">
  <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M9 4v16"/><path d="M13 9l3 3-3 3"/></svg>
  展開選單
</button>
<main>
  <div id="countdownAlertHost"></div>
  <div class="hub-art-banner" id="hubArtBanner">
    <img class="hub-art-thumb" id="hubArtThumb" src="__OUTDOOR_ART_URI__" alt="分館插畫" />
    <div class="hub-art-banner-text">
      <div class="hub-art-banner-title">
        <span id="hubArtTitle">Change Life Church｜嘉年華 &amp; HOORAY 活動資料庫</span>
        <span class="hub-art-badge" id="hubArtBadge">大地闖關・三階段審核</span>
      </div>
      <div class="hub-art-banner-sub" id="hubArtSub">從事前發想＆審核表、關主分配到會議記錄一次搞定，輸入關鍵字也能即時推薦類似遊戲！</div>
    </div>
    <button type="button" class="hub-art-close" title="收合插畫橫幅" onclick="dismissHubArtBanner()">×</button>
  </div>
  <!-- TAB 1: MASTER ARCHIVE -->
  <div class="access-session-banner" id="accessSessionBanner">
    <span id="accessSessionText">目前存取身分：管理員</span>
    <button type="button" class="reset-btn" id="btnExitPreview" style="display:none;padding:4px 10px;font-size:12px;" onclick="exitMemberPreview()">結束預覽・切回管理員</button>
  </div>
  <div id="readOnlyBanner" class="ro-banner">
    <span style="display:inline-flex;align-items:center;gap:7px;">
      <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg>
      瀏覽鎖定模式：表格與筆記已唯讀防誤觸（搜尋、切分頁與核對勾選仍可正常使用）
    </span>
    <button type="button" class="reset-btn" style="background:#fff;color:#92400E;border-color:#F59E0B;font-size:12px;padding:4px 11px;white-space:nowrap;" onclick="toggleReadOnlyMode()">解鎖編輯</button>
  </div>
  <section id="viewGames">
    <div class="pillar-strip" id="pillarStrip">
      <button type="button" class="pillar-btn active" data-ev="" onclick="setEventFilter('')">✨ 全部大地關卡</button>
      <button type="button" class="pillar-btn" data-ev="carnival" onclick="setEventFilter('carnival')">春秋日嘉年華（音樂公園）</button>
      <button type="button" class="pillar-btn" data-ev="hooray" onclick="setEventFilter('hooray')">🔥 HOORAY（嘉年華/RPG）</button>
    </div>
    <div class="hub-cat-chips" id="hubCatChips" style="display:none;"></div>
    <div class="search-wrap" id="searchWrap">
      <input class="search-input" id="searchInput" type="search" autocomplete="off" placeholder="搜尋關卡、道具或關鍵字…" oninput="onSmartSearchInput()" onfocus="onSmartSearchInput()" onkeydown="onSmartKeydown(event)" />
      <button type="button" class="filter-toggle" id="advToggleBtn" onclick="toggleAdv()">篩選 ▾</button>
      <div class="smart-dd" id="smartDropdown"></div>
    </div>
    <div class="quick-chips" id="quickChips">
      <button type="button" class="chip" data-q="ready" onclick="toggleQuick('ready')">🟢 可直接復出(3年+)</button>
      <button type="button" class="chip" data-q="indoor" onclick="toggleQuick('indoor')">室內雨備</button>
      <button type="button" class="chip" data-q="classic" onclick="toggleQuick('classic')">跨年王牌</button>
      <button type="button" class="chip" data-q="water" onclick="toggleQuick('water')">💧玩水專區</button>
      <button type="button" class="chip" data-q="solo" onclick="toggleQuick('solo')">單隊可玩</button>
      <button type="button" class="chip" data-q="easy" onclick="toggleQuick('easy')">🟢 零準備救火</button>
      <button type="button" class="chip" data-q="custom" onclick="toggleQuick('custom')">✨ 自訂母庫</button>
    </div>
    <div class="sort-bar">
      <span class="sort-label">⇅ 排序方式</span>
      <select class="sort-select" id="sortSelect" onchange="onSortChange()">
        <option value="id">預設排序（編號 G001 → 最新）</option>
        <option value="cooldown">方案5：時間冷卻度（3年以上未用優先復出）</option>
        <option value="ease">方案1：實戰上手度（先易後難・王牌置頂）</option>
        <option value="spectrum">方案2：體驗光譜（高耗能動 → 靜態動腦）</option>
        <option value="props">方案3：常備道具聚類（高複用器材優先）</option>
        <option value="venue">方案4：場地與人力（無水雨備優先・少關主）</option>
      </select>
      <div class="sort-hint" id="sortHint">依資料庫編號由小到大顯示，方便對照 Excel 與 Notion。</div>
    </div>
    <div class="adv-panel" id="advPanel">
      <div class="adv-grid">
        <div class="adv-group">
          <label>遊戲類型</label>
          <select id="fCat" onchange="renderGames()">
            <option value="">全部類型</option>
            <option>技巧與精準</option><option>體能與速度</option><option>動腦與記憶</option>
            <option>團隊協作</option><option>攻防與對抗</option><option>反應與節奏</option><option>搞笑與表達</option>
          </select>
        </div>
        <div class="adv-group">
          <label>核心機制積木</label>
          <select id="fMech" onchange="renderGames()">
            <option value="">全部機制</option>
            <option>接力</option><option>蒙眼</option><option>傳話/猜題</option><option>九宮格/連線</option>
            <option>平衡/運送</option><option>投擲/射擊</option><option>記憶/翻牌</option>
            <option>攻防/搶奪</option><option>反應/節奏</option><option>肢體/搞笑</option>
          </select>
        </div>
        <div class="adv-group">
          <label>冷卻紅綠燈</label>
          <select id="fCool" onchange="renderGames()">
            <option value="">不限冷卻</option>
            <option value="green">可直接復出 (≤2023)</option>
            <option value="yellow">建議改編 (2024-25)</option>
            <option value="red">近期剛用 (2026)</option>
          </select>
        </div>
        <div class="adv-group">
          <label>隊伍賽制</label>
          <select id="fMode" onchange="renderGames()">
            <option value="">全部賽制</option>
            <option>雙隊PK</option><option>單隊闖關</option><option>單雙隊皆可</option><option>三隊PK</option>
          </select>
        </div>
        <div class="adv-group">
          <label>是否用水</label>
          <select id="fWater" onchange="renderGames()">
            <option value="">不限</option>
            <option value="no">無水</option>
            <option value="yes">用水</option>
          </select>
        </div>
        <div class="adv-group">
          <label>準備難度</label>
          <select id="fPrep" onchange="renderGames()">
            <option value="">全部難度</option>
            <option value="🟢 低">低</option><option value="🟡 中">中</option><option value="🔴 高">高</option>
          </select>
        </div>
      </div>
      <div style="margin-top:10px;">
        <div style="font-size:12px;font-weight:600;color:var(--muted);">熱門常備道具（Top 15）</div>
        <div class="prop-chip-row" id="topPropChips"></div>
      </div>
      <div class="adv-footer">
        <button type="button" class="reset-btn" onclick="resetFilters()">重設篩選</button>
      </div>
    </div>
    <div class="result-bar">
      <span id="resultCount">顯示 __TOTAL_GAMES__ 款母庫項目</span>
      <div class="result-bar-right">
        <span id="activePropHint" style="color:var(--primary);font-weight:600;cursor:pointer;"></span>
        <div class="density-toggle" id="densityToggle" title="切換卡片資訊密度">
          <button type="button" class="density-btn active" id="densDetailBtn" onclick="setCardDensity('detail')">▤ 詳細</button>
          <button type="button" class="density-btn" id="densCompactBtn" onclick="setCardDensity('compact')">☰ 精簡</button>
        </div>
      </div>
    </div>
    <div class="cards" id="gameCards"><div class="skel-card"><div class="skel-row"><div class="skel-bar skel-pill"></div><div class="skel-bar skel-pill" style="width:54px;"></div></div><div class="skel-bar skel-title"></div><div class="skel-bar skel-line"></div><div class="skel-bar skel-line short"></div><div class="skel-foot"><div class="skel-bar skel-btn"></div><div class="skel-bar skel-btn"></div></div></div><div class="skel-card"><div class="skel-row"><div class="skel-bar skel-pill"></div><div class="skel-bar skel-pill" style="width:54px;"></div></div><div class="skel-bar skel-title"></div><div class="skel-bar skel-line"></div><div class="skel-bar skel-line short"></div><div class="skel-foot"><div class="skel-bar skel-btn"></div><div class="skel-bar skel-btn"></div></div></div><div class="skel-card"><div class="skel-row"><div class="skel-bar skel-pill"></div><div class="skel-bar skel-pill" style="width:54px;"></div></div><div class="skel-bar skel-title"></div><div class="skel-bar skel-line"></div><div class="skel-bar skel-line short"></div><div class="skel-foot"><div class="skel-bar skel-btn"></div><div class="skel-bar skel-btn"></div></div></div><div class="skel-card"><div class="skel-row"><div class="skel-bar skel-pill"></div><div class="skel-bar skel-pill" style="width:54px;"></div></div><div class="skel-bar skel-title"></div><div class="skel-bar skel-line"></div><div class="skel-bar skel-line short"></div><div class="skel-foot"><div class="skel-bar skel-btn"></div><div class="skel-bar skel-btn"></div></div></div><div class="skel-card"><div class="skel-row"><div class="skel-bar skel-pill"></div><div class="skel-bar skel-pill" style="width:54px;"></div></div><div class="skel-bar skel-title"></div><div class="skel-bar skel-line"></div><div class="skel-bar skel-line short"></div><div class="skel-foot"><div class="skel-bar skel-btn"></div><div class="skel-bar skel-btn"></div></div></div><div class="skel-card"><div class="skel-row"><div class="skel-bar skel-pill"></div><div class="skel-bar skel-pill" style="width:54px;"></div></div><div class="skel-bar skel-title"></div><div class="skel-bar skel-line"></div><div class="skel-bar skel-line short"></div><div class="skel-foot"><div class="skel-bar skel-btn"></div><div class="skel-bar skel-btn"></div></div></div></div>
  </section>

  <!-- TAB 2: ANNUAL REMIX WORKBENCH -->
  <section id="viewPlan" style="display:none;">
    <div id="planContainer"></div>
  </section>

  <!-- INDEPENDENT PROP VAULT -->
  <section id="viewProps" style="display:none;">
    <div id="propVaultContainer"></div>
  </section>

  <!-- TAB 4: OPS CHECKLIST -->
  <section id="viewOps" style="display:none;">
    <div id="opsContainer"></div>
  </section>

  <!-- ANNUAL CALENDAR HUB -->
  <section id="viewCalendar" style="display:none;">
    <div id="calendarContainer"></div>
  </section>
  <section id="viewMeetings" style="display:none;">
    <div id="meetingsArchiveContainer"></div>
  </section>
  <section id="viewArchives" style="display:none;">
    <div id="archivesContainer"></div>
  </section>
</main>

<div class="cart-bar">
  <div class="cart-info" id="cartBarInfo">目前企劃：載入中...</div>
  <button type="button" class="cart-open-btn" onclick="switchTab('plan')">進入企劃工作台 →</button>
</div>

<div class="modal-backdrop" role="dialog" aria-modal="true" id="detailModal" onclick="if(event.target===this)closeModal('detailModal')">
  <div class="modal" role="dialog" aria-modal="true" id="detailModalBody"></div>
</div>
<div class="modal-backdrop" role="dialog" aria-modal="true" id="remixModal" onclick="if(event.target===this)closeModal('remixModal')">
  <div class="modal" role="dialog" aria-modal="true" id="remixModalBody"></div>
</div>
<div class="modal-backdrop" role="dialog" aria-modal="true" id="formModal" onclick="if(event.target===this)closeModal('formModal')">
  <div class="modal" role="dialog" aria-modal="true" id="formModalBody"></div>
</div>
<div class="modal-backdrop" role="dialog" aria-modal="true" id="syncModal" onclick="if(event.target===this)closeModal('syncModal')">
  <div class="modal" role="dialog" aria-modal="true" id="syncModalBody"></div>
</div>
<div class="modal-backdrop" role="dialog" aria-modal="true" id="rosterModal" onclick="if(event.target===this)closeModal('rosterModal')">
  <div class="modal roster-modal" role="dialog" aria-modal="true" id="rosterModalBody"></div>
</div>
<datalist id="teamRosterDatalist"></datalist>
<div class="modal-backdrop" role="dialog" aria-modal="true" id="projModal" onclick="if(event.target===this)closeModal('projModal')">
  <div class="modal" role="dialog" aria-modal="true" id="projModalBody"></div>
</div>
<div class="modal-backdrop" role="dialog" aria-modal="true" id="spotlightModal" onclick="if(event.target===this)closeModal('spotlightModal')">
  <div class="modal spotlight-modal" id="spotlightModalBody"></div>
</div>
<div class="modal-backdrop" role="dialog" aria-modal="true" id="propImportModal" onclick="if(event.target===this)closeModal('propImportModal')">
  <div class="modal" role="dialog" aria-modal="true" id="propImportModalBody"></div>
</div>

<nav class="mobile-bottom-nav" id="mobileBottomNav" aria-label="手機快速導覽">
  <button type="button" class="mbn-btn active" data-mbn="outdoor" onclick="switchHub('outdoor')">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3L3.5 19h17L12 3z"/></svg>
    <span>嘉年華</span>
  </button>
  <button type="button" class="mbn-btn" data-mbn="meetings" onclick="switchHub('meetings')">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3.5h9l4 4V20a1.5 1.5 0 0 1-1.5 1.5h-11A1.5 1.5 0 0 1 5 20V5A1.5 1.5 0 0 1 6.5 3.5z"/><path d="M8.5 12h7M8.5 16h5"/></svg>
    <span>會議庫</span>
  </button>
  <button type="button" class="mbn-btn" data-mbn="props" onclick="switchHub('props')">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="6" width="18" height="14" rx="2"/><path d="M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/></svg>
    <span>道具庫</span>
  </button>
  <button type="button" class="mbn-btn" data-mbn="calendar" onclick="switchHub('calendar')">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4.5" width="18" height="16.5" rx="2"/><path d="M3 9.5h18M8 2.5v4M16 2.5v4"/></svg>
    <span>行事曆</span>
  </button>
  <button type="button" class="mbn-btn" data-mbn="search" onclick="openSpotlight()">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/></svg>
    <span>搜尋</span>
  </button>
</nav>
<div class="ui-dlg-backdrop" id="uiDialogBackdrop" role="dialog" aria-modal="true" aria-labelledby="uiDlgTitle" onclick="if(event.target===this)resolveUiDialog(null)">
  <div class="ui-dlg-card">
    <div class="ui-dlg-head">
      <span class="ui-dlg-icon" id="uiDlgIcon"></span>
      <span id="uiDlgTitle">確認操作</span>
    </div>
    <div class="ui-dlg-body">
      <div id="uiDlgMsg"></div>
      <input type="text" class="ui-dlg-input" id="uiDlgInput" style="display:none;" onkeydown="if(event.key==='Enter'){event.preventDefault();confirmUiDialog();}else if(event.key==='Escape'){event.preventDefault();resolveUiDialog(null);}" />
    </div>
    <div class="ui-dlg-foot">
      <button type="button" class="ui-dlg-btn" id="uiDlgCancel" onclick="resolveUiDialog(null)">取消</button>
      <button type="button" class="ui-dlg-btn primary" id="uiDlgOk" onclick="confirmUiDialog()">確定</button>
    </div>
  </div>
</div>
<div class="ui-dlg-backdrop" id="meetingExportBackdrop" role="dialog" aria-modal="true" aria-labelledby="meExportTitle" onclick="if(event.target===this)closeMeetingExportModal()">
  <div class="ui-dlg-card" style="max-width:540px;width:100%;">
    <div class="ui-dlg-head">
      <span id="meExportTitle">選擇要匯出的會議記錄</span>
    </div>
    <div class="ui-dlg-body">
      <div style="font-size:12.5px;color:var(--muted);margin-bottom:10px;">可只勾選單一篇會議記錄，或自由複選多篇輸出；預設僅勾選目前開啟的這一篇。</div>
      <div class="me-export-quick">
        <div class="me-export-quick-btns">
          <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;" onclick="toggleMeetingExportAll('active')">僅選目前這篇</button>
          <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;" onclick="toggleMeetingExportAll('all')">全選</button>
          <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;" onclick="toggleMeetingExportAll('none')">取消全選</button>
        </div>
        <span class="me-export-count" id="meExportCount">已選 0 篇</span>
      </div>
      <div class="me-export-list" id="meExportList"></div>
    </div>
    <div class="ui-dlg-foot" style="flex-wrap:wrap;gap:8px;">
      <button type="button" class="ui-dlg-btn" onclick="closeMeetingExportModal()">取消</button>
      <button type="button" class="ui-dlg-btn" onclick="runMeetingExport('pdf')">列印／存 PDF</button>
      <button type="button" class="ui-dlg-btn primary" onclick="runMeetingExport('csv')">匯出 CSV</button>
    </div>
  </div>
</div>
<div class="img-lightbox-backdrop" id="imgLightboxBackdrop" onclick="if(event.target===this)closeImgLightbox()">
  <button type="button" class="img-lightbox-close" onclick="closeImgLightbox()" aria-label="關閉圖片預覽">×</button>
  <img id="imgLightboxEl" src="" alt="附圖預覽" />
</div>
<div class="toast" id="toast"></div>

<script>
const BASE_GAMES = __SAFE_JSON__;
const ESCAPE_2019_URL = "https://docs.google.com/spreadsheets/d/1sHleIwUDAMn9-vkGf-bkdhtrDUYSYLalqEhSIkD3WfA/edit?usp=drivesdk&ouid=111033158954266984917";
const ESCAPE_2024_URL = "https://docs.google.com/spreadsheets/d/1gSz4vDmPPfSviqHAjlyofDTMB1g75M1kS6XAb9W3EQQ/edit?usp=drivesdk&ouid=111033158954266984917";
const ESCAPE_2025_URL = "https://docs.google.com/spreadsheets/d/1Av4KuhJgB4-E6ZhvI18AnI2BGrOkzsZP4yFBMg9p8Ps/edit?usp=drivesdk&ouid=111033158954266984917";
const ESCAPE_2023_URL = "https://drive.google.com/drive/folders/1RGOTe_cjaBsL6K1uRDi2UGV6YZvhVYO2";
const ESCAPE_2023_SHEETS = [{"id": "s23_0", "name": "企劃原稿：故事・技能・演員", "cols": ["區塊", "角色／項目", "詳細設定（2023密室逃脫・請勿外傳 原文）"], "rows": [["基本設定", "主題／方向", "主題：待定｜方向：懸案偵探類"], ["故事背景", "核心情境", "刑事重案組(玩家)需要在時間內破案，死者為當紅女明星，輿論壓力很大，要趕快給粉絲跟記者、大眾一個交代。目前已有五個嫌疑犯，請玩家在時間內趕緊破案，否則不能出案發現場。"], ["玩家特殊技能", "分工說明", "（待討論要不要讓玩家自己選擇or指定好）"], ["玩家特殊技能", "犯罪側寫師 *2", "可以拿到嫌疑犯資料（例：犯人是左手or右手？）"], ["玩家特殊技能", "驗屍官 *1", "可以看屍檢報告，但五分鐘後才能進場（不能帶資料進去）"], ["玩家特殊技能", "警察 *2", "唯二可以觸碰道具的角色（可給手套）"], ["玩家特殊技能", "檢察官 *1", "有嫌疑犯不在場證明證詞、監視器"], ["演員角色", "無理的警察局長（開場角色）", "開場角色，訓話玩家們要在20分鐘內破案，否則不能出案發現場，因為是女明星輿論壓力很大！並告知現在已經有五個嫌犯。"], ["演員角色", "目擊者", "幫助角色（若小隊破案很慢）"], ["演員角色", "記者", "假新聞、干擾（若小隊破案很快）"], ["演員角色", "共犯", "演員角色"], ["演員角色", "法官", "演員角色"], ["死者資訊", "基本資料", "本名：郝襄虹｜藝名：Sakula｜性別：女生｜職業：明星｜感情狀態：有男友"], ["死者資訊", "學歷與關係", "刷台大戲劇系學歷（但與五個嫌疑犯都同個高中畢業）"], ["死者資訊", "死亡與兇器", "死亡地點：死者家裡｜死因：被撞擊，顱內出血死亡｜兇器：花瓶"], ["回家作業（5/27前完成）", "任務項目", "一、嫌疑人背景\n二、線索跟殺機用什麼方式呈現（嫌疑犯資料、屍檢報告、現場道具、不在場證明、監視器、目擊者說詞）"], ["回家作業（5/27前完成）", "企劃分工名單", "姵瑱：死者家屬給玩家的資料｜元：卡蜜拉・周｜翊：二凡｜邱：Rebecca｜佳：林正義｜苡：林正義｜晴：女明星"]]}, {"id": "s23_0b", "name": "嫌疑犯背景與殺機（原稿）", "cols": ["編號", "身分與姓名", "角色定位", "背景與殺機設定（原稿）", "企劃負責"], "rows": [["1", "議員：林正義", "＊兇手（五人都是死者曾經的同學）", "想請當紅女兼曾經的高中同學Sakula站台結果被拒絕，就拿Sakula刷哈佛學歷一事威脅，若不站台就爆料，Sakula反拿「林正義與卡蜜拉一起洗錢」作為把柄，為保自己一命，在雙方爭執中林正義誤殺Sakula。", "佳、苡"], ["2", "男朋友：吳二凡", "嫌疑犯（高中同學）", "看起來溫和，但事實上是個控制狂、恐怖情人，Sakula說想分手，又加上最近與其他男明星炒cp的緋聞讓吳二凡極度不爽，二人正在吵架中。", "翊"], ["3", "女明星：游嫻瑩", "嫌疑犯（高中同學）", "是Sakula死對頭女明星，且學生時期到現在都喜歡吳二凡但得不到他，與Sakula同經紀公司，常被Sakula搶劇本、搶合約，所以看Sakula很不爽。", "晴"], ["4", "化妝師：Rebecca", "嫌疑犯（高中同學）", "從學生時期到現在一直都被Sakula欺負、經常性羞辱，但後來還是做了她的化妝師，最近爸爸病危急著跟Sakula借錢，但Sakula不借反言語羞辱她一波。", "邱"], ["5", "畫廊老闆：卡蜜拉・周", "嫌疑犯（高中同學）", "與Sakula合夥賣假畫，前陣子因賣假畫被爆而吃上官司，Sakula切割、否認自己有參一咖，卡蜜拉獨自面對賠償事宜。（另外也有與林正義用畫廊洗錢）", "元"]]}, {"id": "s23_1", "name": "案情與當天犯案過程", "cols": ["項目", "內容（原始檔案還原）"], "rows": [["案件編號／主題", "2023 密室逃脫道具－案610（當紅女星 郝襄虹／Sakula 偵探推理案）"], ["死亡時間", "6/7 下午約 5 點（相驗屍體證明書：民國112年6月7日）"], ["死亡地點", "新北市板橋區莊敬路56號三樓（住居所）"], ["真兇與動機", "林正義（政治人物，慣用左手、左手受傷）。6/6 晚間訊息要求郝襄虹為選前之夜站台被拒，反遭郝襄虹威脅爆出洗錢內幕，約定 6/7 下午 15:00 至死者家面談。"], ["當天犯案過程", "6/7 案發前，化妝師 Rebecca 於 13:00 進入大樓；離去後，林正義於 15:00 帶著合約進入大樓，兩人溝通發生爭執大打出手，林正義一氣之下用花瓶將對方殺死，清理完現場後開車離去。死者男友吳二凡於 16:00 進入大樓，但未有人應門便氣憤離去。"], ["進入大樓順序", "13:00 Rebecca → 15:00 林正義 → 16:00 吳二凡"], ["死者資訊（家屬證詞）", "郝襄虹（Sakula，女，演員，1995/03/22生，MBTI：ESFP）。鼻子過敏、脾氣大、在校大姐頭、反應快有小聰明、在意金錢。"], ["相驗屍體證明書關鍵", "死亡方式：他殺｜直接死因：中樞神經衰竭 → 腦出血 → 頭部外傷｜其他：上半身及背有多處瘀斑，頸部勒痕。"]]}, {"id": "s23_2", "name": "五位嫌疑人資料（案610）", "cols": ["中文姓名", "職業", "慣用手", "出生日期", "學經歷", "相關紀錄", "不在場證明／說詞", "原始檔連結"], "rows": [["林正義（真兇）", "政治人物", "左手", "1995/04/25", "江翠國中／華僑高中／台大政治學系", "左手受傷", "稱拿站台合約放在門口就走，心情差開車去兜風（可看自家附近監視器）。", "https://docs.google.com/document/d/1WStcDvAznCq1jtjtycoelqznpMyNrL5cEeFnc8UmFCA/edit?usp=drivesdk&ouid=111033158954266984917"], ["林蓓叡 Rebecca", "私人妝造師", "左手", "1995/03/18", "海山國中／華僑高中／實踐大學時尚設計學系", "無（低收入戶／父親腦動脈瘤）", "稱案發當天因私事去找她沒待多久就離開，後來去甜點店吃甜點有發票佐證。", "https://docs.google.com/document/d/1Ca_RJXmZ553RzgNbDfsV2Pz9WRE9v37qxW3ZAOOAWgs/edit?usp=drivesdk&ouid=111033158954266984917"], ["吳二凡", "男模特兒（秘密男友）", "右手", "1995/05/20", "中山國中／華僑高中／國立臺北藝術大學", "無（曾對死者動手）", "稱案發當天 LINE 吵架被分手封鎖，拍攝結束後下午4點去她家按門鈴無人回應。", "https://drive.google.com/file/d/1T7-LWyXjzBR3Nnj3BQQGw2PKqu9xCEBN/view?usp=drivesdk"], ["游嫻瑩", "演員（同經紀公司）", "右手", "1995/06/21", "新埔國中／華僑高中／台藝大戲劇系", "無（與死者不合／搶劇本）", "稱那一整天都在陽明山拍攝，可問經紀人與劇組。", "https://docs.google.com/document/d/1WfuPMXOLU56imsSP-Ew8AL7Kt_rXReAhz1h1AD1V65k/edit?usp=drivesdk&ouid=111033158954266984917"], ["周卡蜜拉", "畫廊老闆", "右手", "1995/01/08", "江翠國中／華僑高中／倫敦藝術大學", "涉嫌販賣假畫爭議", "稱畫廊被搜查、忙著去警局做筆錄調查，沒有時間犯案。", "https://docs.google.com/document/d/1TQqABDGuoUOn0cBeeY-6xx7_rPUcXC2liVgBLNBnQaE/edit?usp=drivesdk&ouid=111033158954266984917"]]}, {"id": "s23_3", "name": "道具與證物檔案總表", "cols": ["分類／資料夾", "道具／檔案名稱", "檔案格式", "用途說明", "雲端連結"], "rows": [["根目錄", "當天犯案過程", "Google 文件", "總場控答案：死亡時間、進入順序與真相", "https://docs.google.com/document/d/1wqzbq0VL0FakZWa7CVeJzf4BmDRTmQTysBJ9W144LF8/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "對話紀錄（都一起打在這喔！）*1", "Google 文件", "6/6 與 6/7 死者與五位嫌疑人及閨蜜的完整對話", "https://docs.google.com/document/d/1g25kSFfrO63pZT82JqTZwBiWyEk-r0_xLmxjcer5J3g/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "Sakula心情札記 *1", "Google 文件", "3/22–6/6 死者日記（含出道日、男友動手、洗錢、爆料等線索）", "https://docs.google.com/document/d/1PBIDlU3P16TFvj7HV4a0eTEO28m_7R2d_tYj4QKmawk/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "匯款紀錄 *1", "Google 試算表", "Sakula 與卡蜜拉帳戶大額金流（含 LIN, JHENG-YI 匯款洗錢證據）", "https://docs.google.com/spreadsheets/d/12hU6xBl0T3WC48suLsiF06KmizK5EOP224hQNb4Zud4/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "死者家屬證詞", "Google 文件", "Sakula 父母對死者個性與五位嫌疑人的看法", "https://docs.google.com/document/d/1qIRZS5NBANQ8HSXeG-NnuvYBGs_IH7RVzypU8_DPx28/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "相驗屍體證明書（Doc／PDF／Keynote）", "Google 文件 / PDF / Key", "法醫相驗報告（腦出血、頭部外傷、頸部勒痕）", "https://docs.google.com/document/d/1pY-11W_-Y7x1mMuhKC4BAYLRCy6Bf5ILG1fYgWFVyrE/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "站台合約書 *1", "Google 文件", "林正義「2023林正義選前之夜」活動演出合約書", "https://docs.google.com/document/d/1COG6Ss7PBwqdBiES5Mo9wqULteHLkWE1bKY3GjGeZGc/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "Rebecca低收入戶證明*1", "Word (.docx)", "林敬廷／林蓓叡板橋區低收入戶資格證明", "https://drive.google.com/file/d/1_NuiJD-IxkkyZ5BMq2gkrUKjIkXZ6fTI/view?usp=drivesdk"], ["根目錄", "Rebecca父親診斷書*1", "Word (.docx)", "林敬廷腦動脈血管瘤自費微創手術診斷書（動機線索）", "https://drive.google.com/file/d/1kkmpt-5k1Xo76ZeS4xQoqoM9LOp3K8s2/view?usp=drivesdk"], ["根目錄", "嫌疑人及死者指紋", "Google 文件", "指紋比對道具", "https://docs.google.com/document/d/1TqD4NaGAX7uHym2Ssu574f6O-0lwIWFHKX1mt0P9RU4/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "供貨收據", "Google 文件", "假畫／進貨收據道具", "https://docs.google.com/document/d/1BAS0LT2NZtG6WimcEcvwtPDVFwPOpooq2o6zgSKDJfE/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "警徽", "Google 文件", "玩家偵探／警察道具", "https://docs.google.com/document/d/1sKRdTUoiTevPJPlQexMGsp8_LrNtbpnuSmttNtoPF2E/edit?usp=drivesdk&ouid=111033158954266984917"], ["根目錄", "林正義競選傳單.PNG", "PNG 圖片", "林正義競選文宣道具", "https://drive.google.com/file/d/1V3A3V9YfxBrvvMKjk79ee3WpaSzYplve/view?usp=drivesdk"], ["根目錄", "大合照.jpg", "JPG 圖片", "高中／人物關係大合照", "https://drive.google.com/file/d/168SxRGe1ye9UdKa2g2V98etHWMmdSVQc/view?usp=drivesdk"], ["根目錄", "演出人員合約書.pdf", "PDF", "經紀／演出合約道具", "https://drive.google.com/file/d/1rBln0RvD2S1MchQarv6Q1YeAkhvwkZGQ/view?usp=drivesdk"], ["子資料夾：嫌疑人資料", "五位嫌疑人調查資料＋範本（共6檔）", "資料夾", "林正義、Rebecca、吳二凡、游嫻瑩、周卡蜜拉個資與筆錄", "https://drive.google.com/drive/folders/1vrcaxawXknInI5KQ6rRHPzT9QILDq5Fi"], ["子資料夾：目擊者證詞", "醫院護理師＿Rebcca.mp4", "MP4 影片", "目擊者證詞影片（Rebecca 相關）", "https://drive.google.com/file/d/1V126FLO1JyAodHjOx1cJpaiiOROg6VQ2/view?usp=drivesdk"], ["子資料夾：目擊者證詞", "路過畫廊的學生＿卡蜜拉.mp4", "MP4 影片", "目擊者證詞影片（卡蜜拉相關）", "https://drive.google.com/file/d/1u6kEOJFpxaaExEJNHACZJyAOTcvpkMPt/view?usp=drivesdk"], ["子資料夾：目擊者證詞", "化妝師助理證詞.mp4", "MP4 影片", "目擊者證詞影片（化妝師助理）", "https://drive.google.com/file/d/1O27ZuE96eRTbethx43tU5ZoNzdR9tOcI/view?usp=drivesdk"], ["子資料夾：要放到電腦的資料", "Rebecca案發當晚錄音檔.mp3", "MP3 音檔", "放置於現場電腦中的關鍵錄音檔", "https://drive.google.com/file/d/17V-LgTdk7UqB-f1ZQKsyyBnB4LB8sbv_/view?usp=drivesdk"], ["子資料夾：要放到電腦的資料", "女星不合截圖 / 截圖.002（新聞報導）", "JPEG 圖片", "Sakula 爆料游嫻瑩／不合新聞網頁截圖", "https://drive.google.com/drive/folders/18_u167kTb0SSSQMz14nR_Id2aII-5S4j"], ["子資料夾：監視器畫面 / USB", "監視器畫面.001–.006.jpeg（共6張）", "資料夾 / JPEG", "大樓出入監視器畫面（對應 13:00 / 15:00 / 16:00 進出時間）", "https://drive.google.com/drive/folders/145lfUpG8rHfp6v9i-kEXRx_UnrthZNcH"]]}, {"id": "s23_4", "name": "對話時間軸與關鍵線索", "cols": ["日期／時間", "對象", "關鍵內容摘要"], "rows": [["6/6 13:12", "閨蜜", "郝抱怨吳二凡控制慾強、疑神疑鬼甚至曾動手，打算找機會分手；閨蜜提醒小心恐怖情人。"], ["6/6 18:00", "林正義", "林邀郝為造勢晚會站台並以幫忙寫論文畢業威脅；郝反威脅爆出林洗錢新聞稿，雙方約 6/7 下午在郝家簽約面談。"], ["6/6 19:23", "卡蜜拉・周", "周狂打電話追問假畫官司責任，郝全部拒接。"], ["6/7 08:30–12:58", "Rebecca", "約下午到郝家討論私事兼妝髮，過程中遭郝言語羞辱；12:58 抵達按電鈴上樓。"], ["6/7 11:08", "游嫻瑩", "游質問郝搶走周編劇新劇本，郝嘲諷其為 B 咖，游回嗆「你在公司最好給我小心點」。"], ["6/7 11:22", "吳二凡", "吳因緋聞與林正義往來爆發爭吵，郝直接提分手並封鎖吳二凡。"], ["6/7 13:56", "卡蜜拉・周", "周再度連環來電怒嗆假畫要死一起死，郝全部拒接。"]]}];
const ESCAPE_UNIVERSAL_SHEETS = [{"id": "su_1", "name": "A.故事背景＆規則", "note": "填寫本屆密室的世界觀、開場說明、通關與失敗條件。", "cols": ["項目", "內容設定"], "rows": [["故事背景", ""], ["開場流程與規則", ""], ["通關／失敗條件", ""], ["場控／角色設定", ""]]}, {"id": "su_2", "name": "B.關卡步驟＆內容", "note": "通用關卡總表：可依本屆主題自由點擊表頭改名或增刪欄位。", "cols": ["編號", "關卡項目", "難易度", "題目／內容", "解法與答案", "所需道具", "負責人", "備註"], "rows": [["1", "", "", "", "", "", "", ""], ["2", "", "", "", "", "", "", ""], ["3", "", "", "", "", "", "", ""]]}, {"id": "su_3", "name": "C-1.現場流程＆台詞", "cols": ["時段／階段", "服事內容／台詞", "負責角色", "備註"], "rows": [["遊戲前 20 分鐘", "聯絡玩家、確認人數與報到", "接待", ""], ["遊戲前 10 分鐘", "確認道具與提示卡就位", "場控", ""], ["開場說明", "背景講解與規則提醒", "場控", ""], ["結尾公布", "解答說明與大合照", "場控", ""]]}, {"id": "su_4", "name": "C-2.場復歸位清單", "cols": ["道具＆動作", "歸位位置", "負責角色", "備註"], "rows": [["", "", "", ""], ["", "", "", ""], ["", "", "", ""]]}, {"id": "su_5", "name": "D.道具及分工總表", "cols": ["道具名稱", "所屬關卡", "設計／規格", "放置地點", "負責人", "完成狀態", "備註"], "rows": [["", "", "", "", "", "", ""], ["", "", "", "", "", "", ""], ["", "", "", "", "", "", ""]]}, {"id": "su_6", "name": "E.服事班表＆下次會更好", "cols": ["日期／分類", "時段／項目", "人員／檢討內容", "備註"], "rows": [["週六", "10:00~12:00", "", ""], ["週日", "11:00~13:00", "", ""], ["下次會更好", "場控與動線", "", ""]]}];
const ESCAPE_2025_SHEETS = [{"id": "s25_1", "name": "A.故事背景", "cols": ["項目", "內容設定"], "rows": [["", "玩家為我國諜報部門破譯軍，需將從敵國攔截到的諜報破譯，並且分辨真偽，依據線索判斷是否是對我國有利且真實的資訊，呈報給上級。\n三封諜報全數正確即通關。"], ["流程規則", "開場\n1.場控講解遊戲背景（國家背景設定）\n遊戲開始\n1.場控給三則諜報（先給兩則，破解完才給最後一則）（從地下滑進去）\n2.從現場的道具中破譯\n3.完成後放在白板上，領取下一則諜報\n\n最終核對\n1.場控給筆記本\n2.玩家依據線索分辨真偽\n3.統一回報要送出的諜報給場控\n4.場控公布答案（說明）"], ["密室設定", ""], ["密室背景", "我國：齊譯國\n敵國：欸勒密\n友軍：弗蘭德\n\n軍事戰力：\n齊譯國和欸勒密已經在打仗，戰火持續。\n弗蘭德國已經開始支援我國。\n我國有一臥底埋伏在欸勒密國，最後戰死送回從敵軍的資訊。+"], ["玩家設定", "破譯員"], ["場控設定", "破譯官－麥 ・ 瑟夫"], ["日期設定", "6 /14"]]}, {"id": "s25_2", "name": "B.步驟", "cols": ["步驟", "破譯本：固定步驟", "內容說明"], "rows": [["1", "摩斯密碼1", "文本"], ["2", "摩斯密碼2", "內容"], ["3", "破譯內容", ""], ["破完三封信", "", ""], ["1", "筆記本", ""], ["2", "核對內容分辨真偽", ""], ["3", "決定呈報信件", ""], ["", "場控公布結果", ""]]}, {"id": "s25_3", "name": "B.內容總表", "cols": ["編號", "負責人", "難易度", "真假", "已確認", "文本", "文本摩斯碼", "類型", "解法摩斯碼", "諜報信內容說明", "解密內容／方法", "給小隊的題目", "破譯後內容", "筆記本內容（請完整填寫以下內容）", "核對方式說明", "會用到的道具", "備註"], "rows": [["1", "廣哥", "困難", "真", "✓", "拼音", "．－－．　－．－－", "鏡像密碼", "－－　．－．　－－－－－", "搭配密碼表破譯", "拼音\n鏡像密碼(偏移0)", "wr4 hzm1 yf4 wfr4  \nhsr2 qrzm1 orb4 bvf4 hsr2 orb4 iv4 blf3 hsr2  \nxsfzm1 bvf4 avmm1 aif4 hzm1 yvr3 xv4", "第三部隊\n時間六月十六日酉時\n穿越珍珠山北側", "重複不用寫：同5", "符合欸勒密高層判斷的行動", "", ""], ["2", "廣哥", "簡單", "真", "✓", "注音", "．　．－．．", "鍵盤轉換", "－．－　－．．．　－", "搭配密碼表破譯", "注音\n鍵盤轉換", "2j/ 04cj/ 584ru4cj84\nfu m,4-4g6ru.3b42j/4ej932j/4e.", "東岸轟炸計畫\n七月二十九日洞拐洞勾", "重複不用寫：同9", "符合欸勒密情報偵察的行動", "", ""], ["3", "廣哥", "困難", "假", "✓", "英文", "．　－．", "鏡像密碼", "－－　．－．　－－－－－", "", "拼音\n鏡像密碼(偏移0)", "GSV YOFV ZOKZXZ KOZM RH MLD RM NLGRLM. ZOO ZTVMGH, KILXVVW GL XSVXPKLRMG VXSL.", "The Blue Alpaca Plan is now in motion. All agents, proceed to checkpoint Echo.", "情報暗語\n藍色：假消息\n紅色：緊急\n綠色：近期計畫\n黑色：未來計畫", "", "", ""], ["4", "世言", "困難", "真", "✓", "英文", "．　－．", "凱撒密碼", "－．－．　－．－．　\n．．．－－", "", "凱撒密碼(偏移3)", "jlqjhu dupb vprnh vdow rqh zhvw", "將軍重傷，命危\nginger army smoke salt one west[薑軍煙鹽一西(將軍奄奄一息)]", "第一頁：將軍完全是精神領袖\n其他頁：將軍染上流感肺功能衰竭", "（敵國精神領袖、勢力強大、最近在前線中彈）", "", ""], ["5", "阿邱", "困難", "假", "✓", "英文", "．　－．", "圖形解密", "", "", "根據圖形的英文首字母，拼湊出諜報內容。ex:⛰️=M(Mountain)", "⛰️🍊🎞🐘 🍎🌳 💃👼⌚️🪡", "Move at dawn", "敵軍預計下週行動皆酉時裝備上身，全體集合出動", "酉時為下午5点到7点17:00-19:00\nMove at dawn 是錯誤資訊(黎明行動)", "圖形解題卡", ""], ["6", "子軒", "困難", "真", "", "英文", "．　－．", "", "", "製作螢光筆劃記的透明板（上面有聖經與經文名的摩斯密碼）\n、不同顏色的圈圈(有混淆的)；對應到幾個單字，最後需要組成一個句子。", "摩斯密碼和透明板標記", "第一節:-.. . ..- - . .-. --- -. --- -- -.--   ..--- ----- : .----第二節:.--- . .-. . -- .. .- ....   ....- -.... : ....-第三節:... .- -- ..- . .-..   .---- ----- : ----.第四節:.--- --- ... .... ..- .- .---- .---- : ....-第五節:-. . .... . -- .. .- ....   ....- : .---- ....-", "The enemy put chariots on the mountains to fight  單字分別在:申命記 20:1 詩篇 125:2 尼希米記 4:14 歷代志下11-11", "近日會議內容：put chariots on the mountains and is preparing to attack", "英文片段的破譯 有出現在日記當中", "透明板、英文聖經、摩斯密碼對照英文表、英文字典", ""], ["7", "琪琪", "困難", "假", "", "中文", "－．－．　．．．．　－", "部首法＋筆畫", "", "透過部首和筆劃，翻字典找到正確的字", "翻找字典", "辶(4-8)月(8-2)西糸(9-20）大(1-2)亻(8-35)田(6-6)常，低(5-31)氵(10-28)言(13-3)土（9-1），飛木(12-23)隹(11-2)以（3-11）走(3-1)阝(6-5)", "近期西線天候異常，低溫警報，飛機難以起降。", "軍事設備採購紀錄\n機型：vvv-174 鷹隼多用途戰機\n產品特色\n支援超音速巡航、優異的環境適應能力，具除冰除霜系統，可以支援高低溫作戰", "因為此飛機具有優異的環境適應能力，和難以起降矛盾，所以為假資訊", "", "筆記本內容以明細方式呈現，可以寫在便利貼上，再貼在筆記本上"], ["8", "姵瑱", "簡單", "假", "✓", "注音", "．　．－．．", "鍵盤轉換", "－．－　－．．．　－", "敵國：招開和平會議，敵國之間通報進度，但其實這場計畫是一個陷阱", "對應鍵盤", "fu/3 cjo6 1l4 fu m,4 g6 n4 b4 ck6 qu/6 cjo4 u4 rup4 2j4", "請回報7/14和平會議進度", "7/14計畫安插狙擊手\n主要目標:齊譯國、弗蘭德、拉楚克", "7/14和平會議其實是個幌子，這是欸勒密的詭計，對外說明要招開會議。實質上則預備了狙擊手要來射殺各國重要代表", "和平會議招開資訊的報紙(陷阱)", "欸勒密將於7月14日召開歷史性和平會議　\n各國領袖受邀齊聚，盼終結戰亂、重啟繁榮\n（欸勒密首都．7月1日訊）\n在全球局勢動盪不安、地緣政治緊張升溫之際，欸勒密王國今日隆重宣布，將於7月14日在首都亞斯塔拉召開一場規模空前的「世界和平會議」，廣邀世界各國政府、外交代表與經濟學者齊聚一堂，為實現持久和平與全球經濟復甦共同努力。\n\n此次會議由欸勒密最高議會主導，並獲得多國使館私下表達支持。據悉，欸勒密國王親自致函邀請超過30位世界重要領袖，包括東洲聯盟議長、北方共和聯盟總理、以及新星海域貿易同盟主席，皆初步表示有出席意願。\n\n欸勒密強調：「我們深知戰爭對人民造成的苦難。唯有摒棄武力，擁抱對話，才能避免更多無辜百姓因戰火而流離失所。我國誠摯地伸出和平之手，願成為各方溝通的橋樑，共同開啟嶄新篇章。」\n\n和平會議將聚焦三大議題：\n（一）終止跨境軍事衝突\n（二）重建國際信任機制\n（三）合作推動戰後地區的經濟復甦計畫\n除了閉門高層會談，亦將設置多場公開論壇及文化交流活動，象徵欸勒密對和平的承諾與開放態度。\n\n雖然過往欸勒密在區域衝突中角色敏感，然本次會議的主動倡議與誠意展現，已令數國外交部重新評估其和平形象。有專家指出：「若欸勒密能藉此成功促成初步停火協議，將可能成為新一代的國際調停者。」\n\n和平的契機是否就此誕生，仍待會議揭幕當日見真章。\n而國際社會，也將屏息以待。"], ["9", "翊宏", "簡單", "真", "", "", "", "地圖", "", "7月偷襲地圖。", "", "偷襲地圖透明片，有標記攻擊地點板", "（找到吻合的東岸地區）", "7/29 東岸 攻擊 （整個圈起來畫星星）", "", "大張洲地圖、數張小國地圖、透明標記圖", ""], ["10", "姵瑱", "困難", "真", "", "中文", "－．－．　．．．．　－", "中文/圖形諧音梗", "", "用emoji拼湊出訊息，需要點想像力和諧音梗的能力", "emoji聯想", "🍜🐲🧧🧺🉐🏰🧣🈶🦠", "拉攏弗蘭德成爲友軍", "備戰狀態，今日會議討論為增加國防利益，預計出口糧食，順勢拉攏其他國家", "欸勒密要拉攏弗蘭德使之成爲友軍一事與筆記本內容吻合，為事實", "", ""], ["11", "苡瑄", "簡單", "真", "✓", "注音", "．　．－．．", "鍵盤轉換", "－．－　－．．．　－", "fu m,42u32j/ 04rup4ej/ ru4jc84u3su3u2/4j061u4fu/3qu 5jp3", "鍵盤", "七月底東岸進攻計劃已擬定完畢 請批准", "回報七月底齊譯國東岸進攻計劃", "重複不用寫：同9", "", "提示卡或是字典", ""], ["12", "苡瑄", "簡單", "假", "", "英文", "．　－．", "摩斯密碼", "", "−·−· ··− ·−· ·−· · −· −\n··· ·· − ··− ·− − ·· −−− −·\n\n· −−·· · −·− ·· · ·−·· / −−−·· −−−··· ·−−−− ·····", "Current Situation\nEzekiel 7:15", "", "「城外有刀劍，城內有瘟疫和饑荒； 在田野的必死在刀下，在城裡的必被饑荒和瘟疫吞滅。」\n‭‭以西結書‬ ‭7‬:‭15‬", "重複不用寫：同8", "", "", ""], ["13", "苡瑄", "簡單", "假", "", "英文", "．　－．", "旗語", "", "旗語打Peace", "旗語", "影片QRcode", "Peace", "X", "（筆記本顯示一點都不Peace）", "", ""], ["14", "宜家", "困難", "真", "", "中文", "－．－．　．．．．　－", "日文空耳", "", "", "日文50音(平假名)及對照羅馬拼音", "ふらんで、ぴあんず、とうし じゅんふぉく", "弗蘭德！騙子！偷襲軍火庫", "幸好有弗蘭德支援削弱軍火\n我們可以更確信他們是友軍", "", "日文50音及羅馬拼音對照表", ""]]}, {"id": "s25_4", "name": "密碼代號", "cols": ["類別", "摩斯密碼", "名稱", "代號", "說明"], "rows": [["文本", "．　－．", "英文", "EN", ""], ["文本", "．　．－．．", "注音", "EL", "注音符號，包含聲調，用數字1234來表示"], ["文本", "．－－．　－．－－", "拼音", "PY", ""], ["文本", "－．－．　．．．．　－", "中文", "CHT", ""], ["解密方式", "－．－．　－．－．　．．．．－", "凱撒密碼", "CC4", "Caesar Cipher + 偏移量"], ["解密方式", "－－　．－．　－－－－－", "鏡像密碼", "MR0、MR1", "Mirror Rotate + 偏移量"], ["解密方式", "－．－　－．．．　－", "鍵盤轉換", "KBT", "KeyBoard Translate"]], "note": "初始密碼說明：在密電最上方有 5 碼的初始密碼，需對照摩斯密碼表解密，解出來後會知道密電使用的文本與對應的解密方式。"}, {"id": "s25_5", "name": "B.內容（早期草稿）", "cols": ["編號", "負責人", "難易度", "類型", "諜報信內容（給小隊的題目）", "解密內容／方法", "破譯後內容\n電報內容跟戰爭相關話題\nEX:資源、糧食、出兵、軍火庫、俘虜、天後、地形.....", "會用到的道具", "備註"], "rows": [["寫前請閱", "範例", "簡單", "摩斯密碼", "-.. . .- .-. / .-.. --- ...- . --..-- / - .... . / .- .. .-. / .. ... / -.-. --- --- .-.. / - --- -.. .- -.-- .-.-.- / .. / .... --- .--. . / -.-- --- ..- / -.-. .- -. / ... . -. -.. / -- --- .-. . / -... .-.. .- -. -.- . - ... / .- -. -.. / .... . .-.. -- .-.-.-", "翻找摩斯密碼本", "Dear the air is cool today. I hope you can send more blankets and help.", "摩斯密碼本", "這個是簡易的說明（超級簡單）大家可以組合各種解法或是自創。一題約五分鐘～"], ["1", "廣哥", "", "凱撒密碼\n鏡像密碼\n鍵盤轉換", "dj/ vu6cj/ 584\ng6ru0 \nxu.4m,4g6n4b4\nvu84j3n0 2u03\naj41ul 5p 5j e;3", "先從密電開頭來確認文本與破譯方式\n觀看相對應密碼表來破譯", "空襲轟炸\n時間六月十四日\n下午三點\n目標為珍珠港", "文本*2\n密碼表*3", ""], ["", "", "", "凱撒密碼\n鏡像密碼\n進位密碼\n鍵盤轉換", "", "", "", "", ""], ["", "", "", "凱撒密碼\n鏡像密碼\n進位密碼\n鍵盤轉換", "", "", "", "", ""], ["2", "翊宏", "簡單", "地圖", "一個洲的地圖，需比對正確的國家輪廓，並有透明標記版來比對是否為本國的資訊，以判斷是否對本國有威脅，可有敵國誤導的透明標記", "", "", "大張洲地圖、數張小國地圖、透明標記圖", ""], ["3", "若晴", "", "", "", "", "", "", ""], ["4", "阿邱", "", "英文/圖形解密", "⛰️🍊🎞🐘 🍎🌳 💃👼⌚️🪡", "根據圖形的英文首字母，拼湊出諜報內容。ex:⛰️=M(Mountain)", "Move at dawn(黎明行動)", "圖卡", ""], ["5", "元仔", "", "", "", "", "", "", ""], ["6", "佳霖", "", "", "", "", "", "", ""], ["7", "姵瑱", "", "線索推理", "蘇立瓦政府宣布，將於下月初主辦「和平與重建高峰會」，邀請包括Z國、Y聯邦以及多個國際組織代表出席，旨在共商反恐與和平重建事宜。\n\n政府發言人表示：「我們的局勢正在穩定，這場峰會將展現我們對和平的承諾。」\n\n媒體報導首都部分地區已解除宵禁，民生設施逐步恢復。社群平台上流傳著「大蘇立瓦正在重生」的標籤，顯示民眾對未來充滿希望。", "翻看過去夥伴遺留在此的筆記本（有部分損壞），推理出電報是真是假\n筆記本中有許多誤導訊息還模糊線索", "", "", ""], ["8", "子軒", "簡單", "英文法", "英文單字被拆成字母分別在各個圈圈裡，用透明螢光筆書寫", "提示或是英文字典", "The enemy is putting many rocket launchers in the mountains and plans to start heavy attacks in three days.", "提示卡或是字典", ""], ["", "子軒", "困難", "", "製作英文字卡  地點、時間、名詞，去組合成句子然後藉由破譯密碼的方式去猜測哪個句子是正確的\n可以用透明螢光筆去書寫，用照光方式去看字卡。間諜可以知道哪個是假的可以混淆資訊。", "", "", "", ""], ["9", "琪琪", "困難", "部首法＋筆畫", "辶月西糸大亻田常雨气瀰氵飛木隹人走阝", "翻找字典", "近期西線天候異常，霧氣瀰漫，飛機難以起降。", "字典", ""], ["10", "苡瑄", "", "", "-.- . -.-- -... --- .- .-. -..\nrup wu0 5jp31o4w.6gk4zo 204", "摩斯密碼本\n鍵盤", "今天準備投射飛彈", "", ""], ["11", "苡瑄", "", "", "−·−· ··− ·−· ·−· · −· −\n··· ·· − ··− ·− − ·· −−− −·\n\n· −−·· · −·− ·· · ·−·· / −−−·· −−−··· ·−−−− ·····", "Current Situation\nEzekiel 7:15", "", "", ""], ["12", "", "", "", "", "", "", "", ""], ["13", "", "", "", "", "", "", "", ""], ["14", "", "", "", "", "", "", "", ""], ["15", "", "", "", "", "", "", "", ""]]}, {"id": "s25_6", "name": "筆記本內容", "cols": ["編號／分類", "撰寫內容", "完成"], "rows": [["", "🔺情報暗語\n藍色：假消息\n紅色：緊急\n綠色：近期計畫\n黑色：未來計畫", ""], ["", "精神領袖#將軍\n主導局勢", ""], ["", "將軍染上流感，肺功能衰竭\n近日士氣低迷", ""], ["", "敵軍預計下週行動皆酉時裝備上身，全體集合出動", ""], ["", "近日會議內容：set chariots on the mountains and is preparing to attack", ""], ["", "7/14計畫安插狙擊手\n主要目標:齊譯國、弗蘭德、拉楚克", ""], ["", "7/29 東岸 攻擊 （整個圈起來畫星星）", ""], ["", "備戰狀態，今日會議討論為增加國防利益，預計出口糧食，順勢拉攏其他國家", ""], ["", "幸好有弗蘭德支援削弱軍火\n我們可以更確信他們是友軍", ""]]}, {"id": "s25_7", "name": "C-1.流程", "cols": ["時間", "服事內容", "同工"], "rows": [["遊戲前二十分鐘", "聯絡玩家：\n1.告知時間\n2.確認是否知道地點\n3.若不知道地點約前十分鐘在捷運三號出口", "接待"], ["遊戲前十分鐘", "預備三封破譯密電", "場控"], ["", "將玩家帶至候位區\n包包放置置物籃", "接待"], ["", "確認人數及收費（若有新增人數或尚未繳費）", "接待"], ["", "講解遊戲背景\n玩家們！現在我們要進入到遊戲的世界裡，所以請發揮你們的想像力，並且要認真聽我以下的背景介紹！\n現在我們是齊譯國的情報部門破譯官，目前正在和欸勒密國交戰，我們的工作是將敵人的電報破譯，也就是欸勒密國的電報，破譯後我們也要跟我國前線埋伏的臥底情報比對，最後分辨出和為真情報，並上交給上級。\n這是在破譯當中很重要的資訊，請仔細閱讀，並注意不要破壞或在道具上做", "接待"], ["遊戲時間", "引導入場", "接待"], ["遊戲時間", "計時", "場控"], ["", "齊譯國的破譯官們！現在我手中截獲三封電報，你們必須在我們已經戰死臥底的情報送來前破譯完成，時間有限！快開始破譯吧\n（發下電報）", "長官（演員）"], ["", "協助他們破譯（給一點點提示）", "長官（演員）"], ["", "場控確認時間倒數給筆記本的時間給演員（倒數15、10、5分鍾）", "場控"], ["遊戲倒數十分鐘", "場控地筆記本\n長官台詞：現在我手中有我國齊譯國戰死臥底的最新情報！這是最新前線的資訊，你們可以用來核對情報的真偽", "場控"], ["遊戲倒數五分鐘", "請決定你們要上交的情報\n（玩家上交情報）", "長官（演員）"], ["", "開燈", "場控"], ["", "長官台詞\n成功：恭喜你們成功上交情報！我國已經做出相應的對策\n失敗：目前接獲前線資訊，情報與第一線情況差非常多！看來你們的破譯能力還要再練練", "長官（演員）"], ["遊戲結束", "遞手拿板＆拍照", "場控"], ["", "引導出場", "場控"], ["", "提醒拿包包", "接待"], ["", "場復", "場控、長官"]]}, {"id": "s25_8", "name": "C-2.場復", "cols": ["道具＆動作", "位置"], "rows": [["地圖", "黑色層架"], ["文本", "藍色記號牛皮紙"], ["密碼說明", "藍色記號牛皮紙"], ["筆記紙回收或更新", ""], ["密碼", "按難度回紙袋（紅色＞困難）"]]}, {"id": "s25_9", "name": "D-1.道具及分工", "cols": ["道具", "諜報編號", "設計內容", "特定地點", "負責人", "已完成", "備註"], "rows": [["無關緊要小廢物", "場佈", "便條紙、黑白照、標語", "", "大家一起", "", ""], ["英文字典", "", "", "", "子軒", "", ""], ["螢光標記透明版", "4", "", "", "子軒", "", ""], ["迷彩包包", "場佈", "", "", "子軒", "", ""], ["折桌", "場佈", "", "", "子軒", "", "教會"], ["凱撒密碼說明", "2", "", "", "世言", "", ""], ["檯燈", "場佈", "", "", "宇婕", "✓", ""], ["A4牛皮紙袋*12", "", "", "", "孟琪", "✓", "購買"], ["A4破譯紙*12", "", "", "", "孟琪", "✓", "購買"], ["五十音（附羅馬拼音）", "12", "", "", "宜家", "", ""], ["軍糧", "場佈", "", "", "宜家", "", ""], ["露營燈", "場佈", "", "", "姵瑱", "", ""], ["摩斯密碼說明", "10", "", "", "苡瑄", "", ""], ["旗語", "11", "", "", "苡瑄", "", ""], ["聖經", "4、10", "", "", "苡瑄", "", ""], ["鍵盤", "6、9", "", "", "苡瑄", "", ""], ["qr code", "11", "", "", "苡瑄", "", ""], ["影片", "11", "", "", "苡瑄", "", ""], ["偽裝網", "場佈", "", "", "苡瑄", "", "兒主"], ["木箱", "場佈", "", "", "苡瑄", "", "兒主"], ["軍盔", "場佈", "", "", "苡瑄", "", "兒主"], ["筆記本", "", "", "", "若晴", "", "製作＆購買筆記本"], ["地圖", "7", "", "", "翊宏", "", ""], ["地圖透明板", "7", "", "", "翊宏", "", ""], ["中文字典", "５", "", "", "琪琪", "", ""], ["木桶", "場佈", "", "", "琪琪", "", "教會"], ["假蠟燭", "場佈", "", "", "琪琪", "", "場佈"], ["桌巾", "場佈", "", "", "琪琪", "", "場佈"], ["白板", "場佈", "", "", "琪琪", "", "教會"], ["迷你層架（黑）", "場佈", "", "", "琪琪", "", "教會"], ["鏡像密碼說明", "1", "", "", "廣哥", "", ""], ["英文文本", "", "", "", "", "✓", ""], ["中文文本", "", "", "", "", "✓", ""], ["壁爐動畫", "場佈", "", "", "", "✓", ""]]}, {"id": "s25_10", "name": "服事表", "cols": ["日期", "時段", "報名", "長官（進度／提示）", "場控（講解／遞道具）", "接待（聯絡／帶位）", "市集小遊戲", "備註／集合"], "rows": [["週六", "10:00~10:30", "尚未報名", "世言", "苡瑄 / 宜家", "琪琪 / 孟琪", "子軒、姵瑱、榆媃、書庭、柏均", "8:30 集合禱告\n12:30 結束"], ["週六", "10:30~11:00", "何恕帆", "世言", "苡瑄 / 宜家", "琪琪 / 孟琪", "子軒、姵瑱", ""], ["週六", "11:00~11:30", "尚未報名", "世言", "宜家", "琪琪 / 孟琪", "子軒、姵瑱", ""], ["週六", "11:30~12:00", "尚未報名", "廣哥", "宜家", "苡瑄", "子軒、姵瑱", ""], ["週六", "12:00~12:30", "張詩妤", "廣哥", "宜家", "苡瑄", "琪琪、孟琪、芷葳、俊安、\n柏均(到14:30)", "12:30-15:00"], ["週六", "12:30~13:00", "黃柏瑋", "廣哥", "宜家 / 姵瑱", "子軒", "琪琪、孟琪", ""], ["週六", "13:00~13:30", "徐慈妤", "世言", "姵瑱", "子軒", "琪琪、孟琪", ""], ["週六", "13:30~14:00", "李為樂 加一", "世言", "姵瑱", "子軒", "琪琪、孟琪", ""], ["週六", "14:00~14:30", "羅苹姐 十人", "世言", "姵瑱", "子軒", "琪琪、孟琪", ""], ["週六", "14:30~15:00", "李一 五人", "世言", "姵瑱", "子軒", "琪琪、孟琪", ""], ["週日", "11:00~11:30", "吳翰霖", "苡瑄", "翰霖", "宇婕", "", ""], ["週日", "11:30~12:00", "陳吟珍", "苡瑄", "翰霖", "宇婕", "", ""], ["週日", "12:00~12:30", "尚未報名", "苡瑄", "翰霖", "宇婕", "", ""], ["週日", "12:30~13:00", "徐秀瑋", "", "苡瑄", "宇婕", "", ""], ["週日", "13:00~13:30", "曾怡穎", "世言", "琪琪", "宇婕", "苡瑄、子軒、楷為\n以心\n芷葳（到4:00）", "13:00-13:30"], ["週日", "13:30~14:00", "尚未報名", "世言", "琪琪", "琪琪", "苡瑄、子軒", "13:30-16:00"], ["週日", "14:00~14:30", "陳虹螢", "世言", "琪琪", "苡瑄", "姵瑱、子軒", ""], ["週日", "14:30~15:00", "朱雅茹", "世言", "琪琪", "苡瑄", "姵瑱、子軒", ""], ["週日", "15:00~15:30", "林貞禎", "廣哥", "琪琪", "苡瑄", "姵瑱、子軒", "16:00-16:00"], ["週日", "15:30~16:00", "王俞佳", "廣哥", "琪琪", "苡瑄", "姵瑱、子軒", ""], ["週日", "16:00~16:30", "黃忠雄", "廣哥", "琪琪", "苡瑄", "姵瑱、子軒", ""], ["週日", "16:30~17:00", "古政坤", "廣哥", "琪琪", "苡瑄", "姵瑱、子軒", ""], ["職務說明", "", "", "長官\n場內確認進度、給提示", "", "", "ㄓㄓ", ""], ["職務說明", "", "", "場控\n背景講解、遞道具", "", "", "", ""], ["職務說明", "", "", "接待\n20分鐘前：電話聯絡，若不知道地點則約10分鐘前於捷運站三號出口\n5分鐘前：帶玩家上樓，確認繳費", "", "", "", ""]]}, {"id": "s25_11", "name": "市集小遊戲", "cols": ["編號", "名稱", "規則", "獎勵", "價位", "道具"], "rows": [["1", "閃電三連 SET！", "遊戲流程：玩家們必須觀察場上的牌，想辦法將任意三張牌組合成「SET」！限時90秒\n\n發現「SET」的玩家，大喊SET，並把三張牌找出來；經關主檢查是否正確的後，該玩家保留他挑選出的牌，3張一組算1分。再從牌庫翻出3張牌補滿中間12張牌。\n\n若該玩家喊SET，但是檢查後發現錯誤，牌依然留在桌上，剛剛找到的三張重回排組。\n\n若玩家都找不出SET，可以再翻開3張牌(2次機會)，之後找出SET後不需補牌，維持桌面上的牌為12張。", "3張一組算10分", "20元一局", "SET桌遊\n小張教會桌"], ["2", "推出高分區！", "▍遊戲規則：\n玩家要用手輕推桌上的塑膠杯，讓杯子滑行至桌面上不同分數區域，越靠近高分區，得分越多！\n\n桌面上貼有膠帶分區，越遠、越難停的位置分數越高！\n\n遊戲流程：每位玩家有 5 次推杯機會。\n　 每次推完後，裁判依照杯子最終停止的位置給分（若超出桌面，該次為 0 分）。\n　5 次推杯後，加總總分，記錄玩家成績！\n\n特別規定：杯子必須「滑行」至分數區，不得直接放置或用力丟擲。\n　-杯子如同時停在兩個分數區交界線上，以「前緣所在區」為準。", "分別標示為「1分」、「5分」、「10分」、「15分」、「出界（0分）」等", "20元一局", "教會白色大桌子\n大紙杯\n布膠\n麥克筆"], ["3", "乒乓連線王！", "遊戲規則：\n　玩家將乒乓球彈地後，讓球彈進前方 25 格洞洞盤，目標是完成橫、直、斜的連線來獲得高分！\n　每位玩家手上有 40顆乒乓球，需依序進行彈射。\n　每次投球必須 先彈地一次再彈入洞內\n　球若未進洞，該球不得分。\n　禁止拋球或用力砸球，須以彈地方式進行，違規球不計分。", "連成一線（橫/直/斜）：+10\n連成三線（橫/直/斜）：+20 \n連成五線（橫/直/斜）：+30 \n盤面全滿（進洞達25格）：+50 分\n其他未連線的成功球：每球 +2 分", "20一局", "乒乓球"], ["4", "", "", "", "", ""], ["5", "", "", "", "", ""], ["中央", "", "", "", "", "獎勵卡\n小包包\n桌子\n標價貼紙"]]}, {"id": "s25_12", "name": "D-2.演員", "cols": ["角色", "演員", "服事內容", "服裝"], "rows": []}, {"id": "s25_13", "name": "D-3.輸出＆打卡牌", "cols": ["成功", "失敗", "備註", "新增"], "rows": [["破案成功！", "破案失敗", "", "招牌"], ["獻上你的膝蓋", "我對不起大眾", "", "夢境分析帽"], ["I’m king of the 密室逃脫！", "明年會更好", "", "成功找回勇氣"], ["我媽生的好！", "線索是什麼，能吃嗎？", "", "E然EMO"], ["還有更難的嗎？", "成事不足，敗事有餘", "", ""], ["比FBI還厲害", "我是超強花瓶", "", ""], ["我有上帝賜給我的智慧和能力", "拖油瓶一枚", "", ""], ["我的字典沒有輸這個字", "我不會 我放棄", "", ""], ["我聰明我驕傲", "成功失智", "", ""], ["太簡單了吧", "我愛讀百科全輸", "", ""]]}, {"id": "s25_15", "name": "E.夜市小遊戲", "cols": ["項目", "區域／攤主", "攤位1", "攤位2", "攤位3", "攤位4", "攤位5", "攤位6"], "rows": [["", "黑玻璃區", "", "", "", "", "", ""], ["活動內容", "攤主", "套圈圈", "甩水瓶", "福不福挑戰*1", "乒乓16宮格*2", "勾酒瓶*2", "串珠吊飾DIY"], ["價錢", "", "一籃50；四籃100", "10戰50元", "一局30", "一籃球50\n三籃120", "三戰50", "基本款：＄200\n公仔款：A區一個加＄30、B區兩個＄30\n大公仔吊飾：＄200/＄100"], ["獎勵", "", "套中即可獲得對應點數卡\n10/20/50點", "成功1次：10點\n破紀錄：10點", "贏關主：50點", "連線一條20點；兩條50點；三條100點\n破紀錄：50點；最多續兩次", "成功：20點", "Ｘ"], ["規則", "", "一籃圈圈共", "", "", "", "", "流程：\n1.挑選珠珠：大顆10顆、小顆10顆\n選擇公仔：A區一個加＄50、B區兩個＄50\n－客人串珠－\n2.收尾＋結帳"], ["遊戲道具", "點點卡＝10點、20\n白板\n白板筆", "圈圈套的柱子\n地貼", "水瓶*10", "鯊魚桌遊", "托盤\n杯子\n乒乓球", "可樂瓶\n圈圈\n線\n棍子", "托盤*4、串珠工具"], ["場佈道具", "", "", "", "", "", "", "中型折桌*1\n兒主小椅*4"], ["夜市遊戲\n獎品規劃", "30/50/100/200/300", "", "時程規劃", "週日｜16:00開始點數兩倍送\n           17:00點數五倍送", "", "", ""], ["遊戲名稱", "", "規則（關主挑戰賽/自我挑戰）", "獲勝方式", "道具", "遊戲時長", "", ""], ["套圈圈", "", "", "", "套圈圈", "", "", ""], ["疊杯", "", "", "", "疊杯", "", "", ""], ["甩水瓶", "", "", "", "水瓶", "", "", ""], ["勾酒瓶", "", "把躺平的酒瓶用鉤環讓他站立", "2分鐘內讓酒瓶站立即可獲勝", "可樂瓶、勾環", "2分鐘", "", ""], ["夜市彈乒乓球", "", "", "", "彈乒乓球", "", "https://youtu.be/Lr0i5R0_opQ?si=1NdVhNZlsRA9bejD", ""], ["投壺", "", "把長箭（長棍？）丟入容器（桶子）中，投滿五個即可勝利", "2分鐘內，投入5根箭即可獲勝", "箭20隻、桶子2個", "2分鐘", "", ""], ["丟沙包", "", "", "", "", "", "", ""], ["其他小記", "", "", "", "", "", "", ""], ["*MVP排行榜", "", "", "", "", "", "", ""]], "note": "收費參考：一局 50 元；三局 120 元"}, {"id": "s25_16", "name": "F.舊班表參考（2024殘留）", "cols": ["日期", "時段", "密室角色", "密室同工", "備註", "任天堂", "備註2", "夜市小遊戲", "備註3", "串珠", "同工備註", "場佈流程"], "rows": [["", "", "", "3人/時段", "", "1-2人/時段", "", "2-3人/時段", "", "", "", ""], ["週六", "10:00~12:00", "Willson", "廣哥/秉翰", "", "莉茵", "", "舒舒、翊宏、宜家、世言", "", "", "昱琪學校面試\n元仔影音服事\n\n\n翊宏、宜家、姵瑱、苡瑄\n廣哥＋世言(避開12:30-13:00)", "場佈流程\n\n週四 拿出夜市小遊戲道具\n\n週五 \n14:00 夜市小遊戲道具加工\n15:00-19:00 預備密室逃脫道具\n21:00 場佈夜市小遊戲"], ["", "", "夢境經理", "姵瑱", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "12:00~13:00", "Willson", "翊宏", "", "潔心", "", "苡瑄、秉翰、舒舒", "", "", "", ""], ["", "", "夢境經理", "宜家", "", "", "", "", "", "", "", ""], ["", "", "場控", "姵瑱", "", "", "", "", "", "", "", ""], ["", "13:00~14:00", "Willson", "翊宏", "", "莉茵", "", "姵瑱、舒舒、潔心", "", "", "", ""], ["", "", "夢境經理", "世言", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "14:00~15:00", "Willson", "世言", "", "潔心", "", "姵瑱、秉翰、莉茵", "", "", "", ""], ["", "", "夢境經理", "舒舒/翊宏", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "u2", "", "", "", "", "", "", ""], ["週日", "10:00~12:00\n10:00 Setting \n11:00第一場開始", "Willson", "世言", "", "", "", "", "", "", "翊宏影音服事\n元仔影音服事\n宜家週日無法\n秉翰影音服事\n姵瑱11:30離開\n\n舒舒、廣哥、世言、", ""], ["", "", "夢境經理", "苡瑄/昱琪", "", "", "", "", "", "", "", ""], ["", "", "場控", "姵瑱", "", "", "", "", "", "", "", ""], ["", "11:30~13:00", "Willson", "廣哥", "", "", "", "", "", "", "", ""], ["", "", "夢境經理", "昱琪", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "13:00~14:00", "Willson", "世言", "", "13:30 Setting -苡瑄", "", "12:30 黑玻璃集合Setting\n預備好即可開始\n\n莉茵、佳霖、子齡、佩恩", "", "12:30 黑玻璃集合Setting\n串珠：舒舒、雨萱、郭郭", "", ""], ["", "", "夢境經理", "廣哥", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄/若晴", "", "", "", "", "", "", "", ""], ["", "14:00-15:00", "Willson", "世言", "", "潔心", "", "莉茵、佳霖、子齡、佩恩", "", "", "", ""], ["", "", "夢境經理", "廣哥(14:00-14:30不在)/苡瑄", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "15:00~16:00", "Willson", "世言/廣哥", "", "莉茵", "", "佳霖、子齡、佩恩、潔心", "", "", "", ""], ["", "", "夢境經理", "世言/廣哥", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "16:00~17:30\n(密室和任天堂到17:00)", "Willson", "世言", "", "潔心", "", "莉茵、佳霖、李妍、承燁", "", "", "", ""], ["", "", "夢境經理", "廣哥", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""]]}, {"id": "s25_17", "name": "下次會更好！", "cols": ["整體", "密室逃脫", "夜市小遊戲"], "rows": [["買食物的時間", "若有設備要播放需再增加一位同工（四位）", "若有DIY，則三個遊戲即可"], ["場復分工", "若有使用藍牙喇叭需要接電播放", "遊戲成功：30 失敗的安慰獎：貼紙、五點"], ["各攤負責人", "六日中午空一場次休息", "攤位擴大"], ["", "週日若前一天已setting完成，則提前30分鐘集合就可", "徵招其他同工"], ["", "", "小腰包（解決找錢動線問題）"], ["", "", "點數送輸出：10/30/20/50/100"], ["", "", "兌換禮物可放靠改變書房那邊"], ["", "", "留奉獻箱的通道給弟兄姊妹投奉獻"], ["", "", "若在黑玻璃區需要有兩隻電風扇"], ["", "", "套圈圈改一籃50；三籃 120"]]}];
const ESCAPE_2024_SHEETS = [{"id": "s24_1", "name": "步驟", "cols": ["步驟", "回憶球", "回憶球裡的紙條＃", "回憶球內的男孩內心想法", "事件", "內心想法呈現方式", "另一視角", "關主確認", "道具"], "rows": [["1", "誤會-失望", "#失望\n#友盡了… #我終究是被遺忘的那個\n#世界上沒有我應該也沒差吧\n#根本不該把我生下來", "原來我沒那麼重要\n你們的遺忘成為了我難以釋懷的失望\n友盡", "慶生", "0.將「失望」寫上白板即觸發影片\n以影片呈現：(男孩的視角)\n1.回教室，看見同學亂動自己抽屜的課本，覺得生氣。\n2.同學在教室內竊竊私語，轉頭看，他們卻安靜了下來。\n3.去廁所揪同學，同學不一起。\n4.早自習時，老師看到同學桌上有張發票嘮叨的說：\"你們才國中，就亂買東西\"，主角看到後起身前往，而同學急忙將發票塞進口袋。", "1.於現實房間內翻找影片中的課本，並找到其中夾了一張同學一起寫的生日賀卡。\n2.可使用\"音量放大器\"，聽見同學竊竊私語地音檔（放有聲影片）", "1.拿出生日卡\n2.有使用到\"聲音放大器\"的道具\n3.看完有聲影片\n4.推測並說出還原生日當天實際狀況", "1.生日賀卡\n2.音量放大器(大聲公）\n3.影片"], ["2", "失敗-悲傷", "#失落\n#我好差勁\n#努力有什麼用\n#還不是這麼爛\n #失敗\n#這一輩子躺平好了", "我是沒有用的人\n對未來好絕望⋯⋯大家都有好學校\n我還有什麼價值\n我不相信這個事實\n不想去新學校\n爸媽會不會對我很失望？", "Willson是班上優秀學生，從小就對自己的期望很高，花了大量時間和精力在學習上，有很多第一名的獎狀貼牆壁一角，桌上的考卷也都是滿分，師長家人都對他有很高期待，然而，當高中放榜通知公布時，他卻沒有進入自己的夢幻學校。", "1. 撕一半的放榜通知書（仍看得到成績跟放榜日期）\n2. 日記：玩家於書桌抽屜可找到一本日記，裡面記錄了他對落榜的心情和內心的掙扎，日記的最後一頁有一段話提到他心中的幾個重要人和事，這是進入下一階段的線索。（結合：沒有跟最好的朋友好好道別，心裡很受傷，放棄與人建立關係）\n3. 電腦桌面有一張的填志願網頁截圖（點開後播回憶音檔：同學期待的話）", "1. 爸媽的信：在眾多考卷、評量中，夾了一張來自爸媽的信，告訴他有情緒沒關係，爸媽會陪他一起面對，並且鼓勵他有情緒要說出來，爸媽永遠都會支持他。\n（如果有媽媽角色，可於進場時，告訴玩家，爸媽的信他好像都沒看）\n2. 小組長的禮物＋小卡：小組長送他一袋禮物，裡面有一張小卡，鼓勵他無論去到哪間學校，神都愛他、與他同在，在神眼中他還是寶貝。上高中是一個新的開始！他在哪裡都可以被神使用成為祝福。還有經文\n（小組長的禮物他沒有發現小卡，只有把禮物拿出來）", "1.放榜通知書、截圖、日記\n以這三項推出他沒考上想要學校\n\n2.爸媽的信\n3.小組長的小卡\n以上兩項是幫助他轉念的關鍵", "1.放榜通知書（實體）\n2.電腦截圖 填志願網頁\n3.日記\n4.爸媽的信\n5.小組長的小卡\n\n其餘：\n日記要有其他天內容、\n電腦可放其他資訊、\n些許高分考卷或評量、\n小組長送的禮物袋、禮物"], ["3", "遺憾-學習好好道別", "#遺憾\n#有些話沒講完\n #人來人往只是日常\n#沒有相識就沒有離別", "我不要再交什麼朋友了，\n反正所有的感情到最後都是分離。", "好友Teddy爸媽因為工作要被調到紐西蘭，臨時決定要移民，Teddy因為不忍心告訴Willson這件事，離開前一天才跟他說，Willson對他的臨時告知感到憤怒，到Teddy出國了都不跟他講話，直到Teddy真的離開臺灣，Willson才慢慢後悔離開前沒有跟他好好道別，因此感到很失落，但又沒有Teddy的聯絡方式，而產生遺憾。", "1.好朋友：合照、團體照(和Teddy看起來很麻吉)、主頁標註、貼文的＃\n*不要寫出Teddy名字 EX：今天跟My BRO去看電影\n2.日記中對應貼文日期：今天跟My Bro Teddy去看電影......Teddy真的是My Bro\n3.對於臨時要出國的Willson感到生氣：Ig貼文", "1.鐵鍊鎖著的內心小盒子（盒外提示字條：傷我心My Bro，密碼：Teddy）\n2.小盒子解開是友情紀念物：合照素描、很多字貼，背面字：（以下這段部分模糊_ _ _ ）【（抱歉）我不知道（怎麼開口），所以拖到最後一刻才說，未來雖然我們不（一定）能（永遠）混在一起，但能（擁有）這段友誼，能擁有跟你（玩樂）的這些回憶才是最珍貴的，我們還要再見！BRO】*可以有負面混淆小字貼\n3.解開盒子同時播放Teddy道歉音檔（音量小且部分模糊）\n4.拼出完整且正確的即通關", "1.兩人合照、團體照、典藏的貼文、日記\n－>推出好朋友就是Teddy\n\n2.IG貼文\n－>知道兩人矛盾並Wilson生氣和遺憾的原因\n\n3.解開內心小盒子，拿到素描和拼出完整Teddy道歉的話\n－>化解心中的矛盾，鼓勵他學習好好道別", "1.合照\n2.IG貼文\n3.鐵鍊\n4.英文密碼鎖\n5.拼字卡片（有磁力）\n6.字貼（軟磁鐵）"]]}, {"id": "s24_2", "name": "場復", "cols": ["道具＆動作", "位置"], "rows": [["擦白版", ""], ["生日賀卡", "課本"], ["音量放大器（大聲公）", "場控收回"], ["放榜通知書", "垃圾桶"], ["日記", "抽屜或書桌"], ["爸媽的信", "雜亂書堆考卷中"], ["小組長的鼓勵卡跟禮物袋", "角落"], ["鎖鏈、要上鎖", "鎖回內心小盒子上"], ["素描、字貼", "內心小盒子裡"], ["內心小盒子", "角落"], ["電腦", "google chrome網頁縮小"], ["夢境PPT回到第一頁", ""], ["氣球三顆灰色還在不在\n（上面的字要注意）", ""]]}, {"id": "s24_3", "name": "Ｗillson背景資訊", "cols": ["人物設定："], "rows": [["名字：Willson/萬爾森"], ["生日：05/11"], ["年紀：16"], ["年級：國三"], ["密室設定："], ["日期：8/25"], ["地點：夢境"], ["場景：他的房間"], ["其他設定"], ["會考日期：5/18-5/19"], ["畢業日期：6/5"], ["會考成績公布：6/7"], ["填志願日期：6/27"], ["放榜日期：7/9"], ["Teddy出國日期：7/10"]]}, {"id": "s24_4", "name": "開場＆閉場台詞", "cols": ["開場台詞（夢境經理）", "備註", "結果", "閉場台詞（Willson）", "場控提示"], "rows": [["現在我們接到一個委託案，案件委託人是一位國三生的母親，他的孩子Willson最近都不太愛說話、也把自己關在房間，但是高中快要開學了，再這樣下去會影響到他未來的人生，媽媽有特別提到，她與先生給予他很多鼓勵，但他都聽不進去。\n\n各位夢境分析師，我們今天的任務是進入他的夢境，你們需要在二十分鐘內找出關鍵的夢境鑰匙，可能是一個事件或誤會，你們要利用這些線索，幫助他打開封閉的內心，否則你們也會被困在他的夢境裡。首先你們要找到Willson的關鍵情緒，寫在白板上，根據情緒找到對應的事件和證據，觸發他的回憶。不要忘記帶上音量放大機（給道具），在對的時機點使用它！\n\n加油，我們已經破解了無數的案件，相信這次的任務也能幫助這位在困境中的人。", "", "成功", "原來是這樣⋯⋯原來大家都是愛我的，如果當下我更信任他們，也有勇氣直接去面對，也許就不會有那麼多遺憾和誤會了。現在我知道，我身旁還有愛我的家人和小組長，有他們的鼓勵，我想我會變得更有勇氣，我應該可以試試看跨出舒適圈，去認識新的朋友，重新開始。\n\n（羞澀的跟玩家拍照）", "多運用白板，找出三個影響他的關鍵情緒\n\n白板可貼線索剪影"], ["", "", "失敗", "哎～連你們都無法拯救我了，我還是繼續睡好了。\n（臉臭唉聲嘆氣拍照）", ""]]}, {"id": "s24_5", "name": "場控Check", "cols": ["情緒：", "#"], "rows": [["破案之鑰：", ""]]}, {"id": "s24_6", "name": "道具及分工", "cols": ["已完成", "道具", "有關\n支線", "設計", "特定地點", "負責人", "備註"], "rows": [["", "氣球", "", "彩色多顆、灰色三顆\n每顆氣球上有#字條", "倒吊、漂浮", "苡瑄", ""], ["", "釣魚線", "", "", "", "教會", ""], ["✓", "腦波貼片、線", "", "", "", "苡瑄", ""], ["✓", "藍牙喇叭", "", "", "", "若晴", ""], ["✓", "夢境狀態圖（投影裝置）", "", "", "", "元仔", ""], ["✓", "玻璃紙、LED燈", "", "", "", "翊宏", ""], ["✓", "充氣床", "", "", "", "苡瑄", ""], ["", "耳塞", "", "", "", "元仔", ""], ["", "動漫海報", "", "", "", "世言", ""], ["✓", "耳罩式耳機", "", "", "", "世言", ""], ["", "籃球", "", "", "", "秉翰", ""], ["✓", "國中自修、課本、考卷", "", "", "", "秉翰、佳霖", ""], ["✓", "獎狀、獎盃", "", "", "", "秉翰、佳霖", ""], ["", "衣物、制服、球衣", "", "", "", "秉翰、佳霖", ""], ["✓", "書包", "", "", "", "秉翰、佳霖", ""], ["✓", "眼罩（購買）", "", "", "", "姵瑱", ""], ["", "拖鞋", "", "", "", "若晴", ""], ["", "門簾", "", "", "", "若晴", ""], ["✓", "公仔、娃娃", "", "", "", "若晴、苡瑄、\n翊宏、世言", ""], ["", "枕頭、涼被", "", "", "", "教會", ""], ["", "伸縮桿", "", "", "", "翊宏", ""], ["✓", "眼鏡", "", "", "", "翊宏", ""], ["✓", "鬧鐘", "", "", "", "翊宏", ""], ["✓", "烏克麗麗", "", "", "", "翊宏", ""], ["✓", "書桌", "", "", "", "辦公室", ""], ["", "椅子", "", "", "", "辦公室", ""], ["", "書櫃", "", "", "", "辦公室", ""], ["", "抽屜櫃", "", "", "", "辦公室", ""], ["", "衣架子", "", "", "", "辦公室", ""], ["", "檯燈", "", "", "", "辦公室", ""], ["✓", "文具組", "", "", "", "辦公室", ""], ["", "書架", "", "", "", "辦公室", ""], ["✓", "鋼琴", "", "", "", "辦公室", ""], ["✓", "垃圾桶", "", "", "", "辦公室", ""], ["✓", "男主視角生日當天影片", "1", "兩隻，一隻無聲、一隻有聲", "PPT投影", "姵瑱、佳霖", ""], ["✓", "生日賀卡", "1", "", "夾在課本中", "姵瑱、佳霖", ""], ["✓", "音量放大器-大聲公", "1", "", "進場就給", "姵瑱、佳霖", ""], ["✓", "日記（至少20天）", "2,3", "1.落榜心情（若晴提供）\n2.透露好朋友是Teddy（苡瑄提供）\n其他天請宜家、根廣提供", "書桌或床頭", "宜家、根廣", ""], ["✓", "W跟T的合照", "3", "", "", "苡瑄", ""], ["✓", "IG貼文（要辦帳號）", "", "1.主頁標註Teddy帳號主頁標註、貼文＃My Bro\n*不要寫出Teddy名字 EX：今天跟My BRO去看電影\n2.對於臨時要出國的Willson感到生氣的貼文", "電腦", "苡瑄", ""], ["✓", "素描", "3", "W跟T的合照、背面teddy的道歉文字", "", "苡瑄", ""], ["✓", "拼字字貼", "3", "", "", "苡瑄", ""], ["✓", "Teddy道歉音檔", "3", "*音量小且部分模糊", "", "苡瑄", ""], ["✓", "撕一半的放榜通知書", "2", "學校錄取通知書", "垃圾桶", "若晴", ""], ["✓", "電腦", "2,3", "1.志願截圖\n2.Willson的IG網頁", "書桌", "若晴", ""], ["✓", "志願截圖", "2", "最後志願是錄取學校", "電腦", "若晴", ""], ["✓", "爸媽的信", "2", "鼓勵的話", "眾多考卷堆中", "若晴", ""], ["✓", "小組長的禮物袋跟小卡", "2", "小卡是鼓勵的話", "角落", "若晴", ""], ["✓", "鎖鏈、密碼鎖、內心小盒子", "3", "英文密碼鎖，密碼TEDDY", "", "翊宏", ""]]}, {"id": "s24_7", "name": "IG", "cols": ["小記／設定", "內容", "備註1", "備註2", "備註3"], "rows": [["頭貼、照片模糊", "", "", "", ""], ["帳號：willson.0511", "", "", "", ""], ["密碼：05110511", "", "", "", ""], ["日期", "事件註記", "照片", "內容", ""], ["2024-04-05", "看電影\n（提供密碼答案）", "電影票", "連假94要和My Teddy Bro去看動作片\n超緊張超刺激！邊看邊討論劇情，Bro真的是模仿天花板，我直接笑沒了。\n之後還在咖啡廳聊學校的事。假期就我們最充實的拉", ""], ["2024-04-20", "混淆貼文", "跟補習班老師合照", "會考前來找愛咪聊天，考試順順順拉", ""], ["", "混淆貼文", "滅火器", "MY Bro：滅人器\nEmily：就滅你", ""], ["", "混淆貼文", "廁所合照一", "江翠最潮＃MYBro＆Me", ""], ["2024-04-30", "混淆貼文", "團體合照", "#會考倒數 #Maria很會Y2K喔 ＃我拍照姿勢真YYDS", ""], ["", "混淆貼文", "廁所合照二", "", ""], ["", "混淆貼文", "背影照", "", ""], ["2024-07-09", "Teddy出國前一天", "黑背景", "移民是小事嗎？還是對你而言是我們不夠好？\n前一天才告訴我這個消息，我真的會謝，為什麼不早點告訴我？我們一起經歷了那麼多美好的時光，如今卻要這麼匆忙地分開。不知未來還有沒有再見面的機會\n#五味雜陳\n這就是長大嗎？還是這就是現實，所有的關係最後都是分開", "摯友"], ["2024-07-10", "Teddy出國", "", "再見，還是應該說掰掰\n你有希望我們再見嗎？", "摯友"], ["2024-08-05", "混淆貼文", "天花板", "希望以這角度過完人生", ""]], "note": "IG 互動網站：https://sites.google.com/view/willson-0511"}, {"id": "s24_8", "name": "日記", "cols": ["日期", "內容", "分類", "重要日程", "事件", "備註", "主題", "貼文日期", "貼文內容"], "rows": [["2024-07-09", "今天放榜，學校出來了。從一早起床開始，心情就沉重得像是被壓上了一座山。我一直期待能夠考上自己理想的學校，但當我打開電腦，心裡的希望一下子就破滅了，我怎麼會考上這間學校？\n\n看著那些幸運的同學收到錄取通知書的喜悅，我只能默默地接受現實，但心裡的失落感卻難以抑制。或許我努力得還不夠吧，或許命運就是這樣開了我一個惡作劇吧。", "", "2024-05-11", "生日", "", "聽音樂", "2024-02-23", "今天放學後，With My Squad朋友們一起在學校附近的公園裡面坐著聊天。有Mike、James、Emma、Lily、Sophia、Ben還有一位不用多說就是My Bro，他是我最好的朋友，我們經常一起聽饒舌音樂。今天我向他們推薦了一首新的饒舌歌，大家都覺得不錯。雖然我不太會表現出來，但其實我內心很興奮。"], ["2024-07-13", "失落感還在纏繞我的心靈，今天的我感覺更加孤獨和迷茫。身邊的朋友都紛紛收到了錄取通知，而我卻成了這個群體中的異類。我覺得彷彿被孤立了。我知道他們都在努力安慰我，但內心的空虛感卻無法填補。或許這就是失敗的滋味吧，一種無法用言語表達的苦澀。我只能默默地承受著，盼望著時間能夠治愈我的心靈創傷。", "", "2024-05-18", "會考", "", "模擬考", "2024-02-28", "今天是第三次模擬考了，結果很不錯，想到一直以來的努力覺得很踏實。晚上和My Bro通了電話，他也考得不錯。我們互相打氣Respect，相信只要努力，就一定能考出好成績。回家後，我開始複習數學，雖然成績一直很不錯，但我知道不能鬆懈還需要更多努力。"], ["2024-07-19", "嗚嗚嗚...我知道我應該要勇敢一點，可是當我看到別人拿著那些閃閃發光的錄取通知書，我就像是個小孩子一樣，忍不住放聲大哭。為什麼我就是沒有那麼好的運氣呢？難過到我連晚餐都吃不下，只能在被子裡躲起來流淚。明明我也努力了，可是為什麼結果還是這樣呢？感覺好像整個世界都在取笑我一樣。嗚嗚嗚...希望明天會好一點。", "", "2024-05-19", "會考", "", "放鬆", "2024-03-03", "這個週末，我和朋友們一起去了遊樂園。我們放下考試的壓力玩得很盡興，跟這群朋友出門，不論做什麼事都好開心，今天一定會成為我們之間珍貴的回憶。"], ["2024-07-23", "今晚，我再次被失落的情緒淹沒。當我獨自躺在床上，回想著過去的努力與汗水，卻換來了這樣的結果，心中充滿了無盡的悔恨和沮喪。我知道自己或許可以找到其他的出路，但當夜深人靜時，這些都顯得如此遙遠和不切實際。我感覺自己彷彿陷入了一個無法擺脫的泥淖，越掙扎越是陷得深。或許，現在的我需要的只是一絲希望和勇氣，足以讓我重新振作起來，面對明天的陽光。", "", "2024-06-05", "畢業", "", "溫書", "2024-03-18", "今天放學後，我和Sophia一起去自習。我們相約每天放學後一起自習，這樣可以互相督促。回家的路上，我們還聊了聊未來的計劃，大家都有自己的夢想，我們互相鼓勵，一定要實現自己的目標。"], ["2024-07-30", "失落感仍然籠罩著我，這似乎已成為我生活的一部分。每一天的挑戰都讓我感覺更加沉重，更加無力。我開始懷疑自己的能力和價值，這樣的情緒讓我更加深陷在失落的漩渦中。我知道，這樣的心境只會讓我更加墮落，但我卻無法自拔。或許，我需要的是一個能夠引導我走出迷霧的方向，一個能夠給予我希望的力量。但現在，我只能在黑暗中孤獨地徘徊，盼望著黎明的到來。", "", "2024-06-07", "成績公布", "", "朋友生日", "2024-03-30", "今天是James的生日，我們這群squad一起幫他慶生。大家準備了蛋糕和禮物，在公園裡度過了愉快的下午，love the vibe。我偷偷期待著自己的生日，希望那天也能有這麼多朋友陪著我。回家後，我繼續準備下個月的模擬考，希望能取得更好的成績。"], ["2024-08-06", "今天我決定躲進我的小世界裡，不想和任何人說話，也不想面對現實。我只是想要在我的被子裡蜷縮著，躲避掉所有的煩惱和失落。我知道這樣不是辦法，可是我真的沒有辦法控制自己的情緒。媽媽一直叫我出去走走，可是我只想要待在這裡，安靜地獨處。可能我需要一點時間，才能夠重新振作起來吧。", "", "2024-06-27", "填志願", "", "看電影(連假)", "2024-04-05", "這個連假，我和My Bro去看了一部電影。我們選了一部新出的動作片，劇情非常緊張刺激。我們邊看邊討論劇情，還模仿了幾句電影裡的經典台詞。看完電影後，我們找了一家咖啡廳坐下來聊了一會兒，討論了一些學校的事情和最近的學習進展。"], ["2024-08-14", "我不敢面對現實的殘酷。房間成了我的避風港，我只想要一直待在這裡，不去想任何事情。我知道自己應該要振作起來，可是每當我想起那個失敗的結果，心裡就像是被一把刀割開一樣，疼得厲害。我不想要面對任何人，也不想要和任何人說話。我只想要在夢中逃避現實，直到所有的痛苦都消失。", "", "2024-07-09", "放榜", "", "溫書", "2024-04-21", "快模擬考了，我和Sophia一起在圖書館自習。她的數學很厲害Skr，給了我不少幫助Respect。發現自己越靠近會考給自己的期望和壓力漸漸越來越大。今天晚上在家聽了一些饒舌音樂，音樂總能讓我放鬆下來，找到我自己讀書的Flow。我喜歡那些歌詞裡的力量，感覺就像是對我內心的鼓勵。"], ["2024-08-19", "黑暗像是一條沒有盡頭的長長隧道，我已經走了很久，卻還是看不到出口。我知道我應該要努力找到光明，可是現在的我卻感覺一點力氣都沒有。我已經被這個失敗壓得喘不過氣來，也不知道該往哪裡走了。或許這就是我注定的命運，一個永遠被黑暗吞噬的命運。我不知道自己還能夠撐多久，但我真的好累好累...快開學了，可是我不想去學校...", "", "2024-07-10", "朋友出國", "", "模擬考", "2024-04-26", "終於結束最後一次模擬考，這次是我的Punchline！考得比上次好很多，讓我充滿信心。老師也表揚了我，說只要保持這樣的狀態，一定能在會考中取得好成績Skr。晚上With My Squad朋友們一起去吃了一頓簡單的晚餐，大家都在討論模擬考的題目。My Bro也考得不錯，我們互相開玩笑，說等會考考完了，一定要好好放鬆一下。"], ["", "", "", "", "", "", "打籃球", "2024-04-28", "這個週末With My Squad，和朋友們去看了一場籃球比賽。現場的氣氛非常熱烈，大家都很興奮。比賽結束後，我們還去吃了燒烤，聊了很多學校的事情。這樣的放鬆讓我覺得心情好多了，也讓我更加有動力去學習。"], ["", "", "", "", "", "", "溫書", "2024-05-02", "今天在家裡自習了一天。最近感覺壓力有點大，所以聽了一些饒舌音樂，感覺好多了。我相信只要我努力，一定能考上理想的學校——全聚萊高中。晚上和My Bro一起去運動，我們在河濱跑步，然後打了一會兒籃球。這樣的運動讓我感覺很放鬆，也讓我有更多的精力去面對學習。My Bro也一直在關心我，讓我感覺好多了。"], ["", "", "", "", "", "", "生日", "2024-05-11", "今天是我生日，但卻是我的Lonely day。一整天朋友們都躲著我，他們不知道再很開心的討論甚麼，當我去問的時候他們卻裝沒事不想讓我參與，讓我覺得很Down。還有人惡整我，亂動我的抽屜。我不知道他們為什麼這樣，心裡很傷心沒有人記得我的B-day，一下課大家都不知道跑去哪裡了，應該是大家忘記了，所以我決定頭也不回的跑回家。Arrive home我獨自待在房間裡，感覺非常lonely。他們真的是My Squad嗎？"], ["", "", "", "", "", "", "溫書", "2024-05-12", "今天大家約我一起去自習，我還是在難過生日那天發生的事情，暫時沒有想要和大家見面。My Bro說找我一起去附近走走，我們稍微聊了一下，心情感覺有比較好。後來大家都出現了，但我似乎還沒辦法很好的面對大家，感覺他們有點欲言又止，我也暫時不想和討論生日當天的事情，眼下會考才是最重要的。晚上用饒舌唱出我的心聲，感覺好多了。"], ["", "", "", "", "", "", "會考準備", "2024-05-17", "明天就是會考了，我要更加努力，才能取得更好的成績。不過，自從生日那天起，我感覺和朋友們有些疏遠，他們好像不再是My Squad，心裡還是有點悶。我告訴自己別再想，專注考試Do my best！"], ["", "", "", "", "", "", "會考考完\n忐忑\n覺得沒考好", "2024-05-19", "會考結束了，感覺心情很複雜。有些題目感覺答得不太好，不知道最終成績會怎麼樣。My Bro也有點擔心，不過我們互相安慰，說無論結果如何，我們都已經盡力了。朋友們也想安慰我，但那天過後，我還是不太願意跟他們分享我的心情。"], ["", "", "", "", "", "", "畢業", "2024-06-05", "今天是畢業典禮，我的心裡覺得lonely，雖然到處洋溢著歡樂與感動的氛圍，但是朋友們的疙瘩我還是沒有和他們講開，對於會考成績也有很多的擔心，雖然大家都叫我不要擔心，但我覺得沒有人明白我的感受。"], ["", "", "", "", "", "", "成績公布", "2024-06-07", "會考成績出來了，我考得很糟糕。這麼長時間的努力，竟然換來這樣的結果，我對自己感到非常失望。"], ["", "", "", "", "", "", "覺得自己很沒用", "2024-06-13", "My Bro和其他朋友聽到我的消息都來安慰我，他們說成績不能代表一切，未來還有很多機會。雖然我知道他們說的是對的，但內心還是很難受。希望能早點振作起來，重新面對未來的挑戰。"], ["", "", "", "", "", "", "填志願", "2024-06-27", "成績和我原本預想的落差很大，心中原本想填的學校都不可能上，不知道該怎麼填寫，讓自己失望、讓爸爸媽媽失望，對未來充滿迷惘。"], ["", "", "", "", "", "", "自暴自棄", "2024-07-01", "真的有點自暴自棄，苦惱了很久，還是決定就照原本心目中的志願來填，也許今年的題目比較難，大家平均的成績都偏低，這樣自我安慰之後就隨便填寫志願交了出去。"], ["", "", "", "", "", "", "放榜", "2024-07-09", "今天放榜了，果然還是沒辦法上我就想要的學校，上了志願的最後一間學校，完全沒有想到要去這個學校...，覺得自己的未來一片黑暗，應該好好和爸爸媽媽商量的，但是我卻賭氣自己填寫志願，我現在好後悔，一個人躲在棉被裡哭泣。"], ["", "", "", "", "", "", "朋友出國", "2024-07-10", "今天My Bro告訴我一個讓我震驚的消息，他們家要移民去紐西蘭了。更糟糕的是，他明天就要走了。我感到非常憤怒，為什麼他沒有提前告訴我？這麼突然的消息讓我無法接受，沒辦法對他Respect，我決定不去送機，讓他明白我的感受。"], ["", "", "", "", "", "", "陷入低潮", "2024-07-31", "My Bro已經走了，心裡好像空了一塊。我開始後悔，為什麼當初沒有去送他好好道別呢？現在我連他的聯絡方式都沒有，只能一個人關在房間裡，感覺非常失落。和其他朋友的關係也沒修復，放榜的結果也很糟，我對所有人失望，對自己是更加的失望，我不想出門、不想和任何人說話，只想一個人靜靜的待在房間裡面。未來的路該怎麼走，我也不知道。"]]}, {"id": "s24_9", "name": "氣球們的＃", "cols": ["好心情氣球＃\n（開心、滿足、樂觀、興奮、感恩、放鬆、幸福）", "一般心情氣球＃\n（緊張、平靜、不公平、擔憂、不安、討厭、生氣）", "壞氣球（壓垮Willson的最後三顆）"], "rows": [["那隻狗也太可愛了吧！", "明天要段考了 書讀不完⋯⋯", ""], ["媽媽今天煮了我最愛的濃湯，好幸福", "他怎麼能夠這樣講話", ""], ["爸說明天要帶我去看棒球，原來他都有在聽我說話", "樓下阿伯抽菸也太臭，還真希望他得肺病", ""], ["我好期待下週的表演，希望可以有好表現", "等等表演會不會出錯啊⋯⋯出錯也太丟臉", ""], ["小珍今天好漂亮喔", "希望不要在小珍面前答錯題目", ""], ["終於考完了！人生啊～", "校長到底要唸到什麼時候 吵死了", ""], ["我就說我這方面很強吧", "我穿這樣會不會很奇怪啊", ""], ["真希望可以跟他們當一輩子的朋友，跟他們在一起好快樂", "真不想看到他，每次看到他就很躁", ""], ["這好好吃⋯⋯", "哈哈哈 躺平好像也不錯", ""], ["雖然今天過得有點差，但明天是新的一天", "這人球品也太差了吧 下次不要找他", ""], ["爽啦 連贏三場", "為什麼都是我⋯⋯", ""], ["", "媽媽好吵 不要再碎碎念了", ""], ["", "老爸都工作到那麼晚才回家還敢說我晚回家", ""], ["", "為什麼大家都只看到堂妹的表現 啊我勒", ""], ["", "人生為什麼要讀書啊", ""], ["", "M3", ""]]}, {"id": "s24_10", "name": "演員", "cols": ["角色", "演員", "服事內容", "服裝"], "rows": [["Willson", "", "", ""], ["夢境經理", "", "整理進度、提示、時間提醒", ""], ["場控", "", "播PPT、音檔、影片、接待、收費", ""]]}, {"id": "s24_11", "name": "打卡牌內容", "cols": ["成功", "失敗", "備註", "新增"], "rows": [["破案成功！", "破案失敗", "", "招牌"], ["獻上你的膝蓋", "我對不起大眾", "", "夢境分析帽"], ["I’m king of the 密室逃脫！", "明年會更好", "", "成功找回勇氣"], ["我媽生的好！", "線索是什麼，能吃嗎？", "", "E然EMO"], ["還有更難的嗎？", "成事不足，敗事有餘", "", ""], ["比FBI還厲害", "我是超強花瓶", "", ""], ["我有上帝賜給我的智慧和能力", "拖油瓶一枚", "", ""], ["我的字典沒有輸這個字", "我不會 我放棄", "", ""], ["我聰明我驕傲", "成功失智", "", ""], ["太簡單了吧", "我愛讀百科全輸", "", ""]]}, {"id": "s24_12", "name": "服事班表", "cols": ["日期", "時段", "密室角色", "密室同工", "備註", "任天堂", "備註2", "夜市小遊戲", "備註3", "串珠", "同工備註", "場佈流程"], "rows": [["", "", "", "3人/時段", "", "1-2人/時段", "", "2-3人/時段", "", "", "", ""], ["週六", "10:00~12:00", "Willson", "廣哥/秉翰", "", "莉茵", "", "舒舒、翊宏、宜家、世言", "", "", "昱琪學校面試\n元仔影音服事\n\n\n翊宏、宜家、姵瑱、苡瑄\n廣哥＋世言(避開12:30-13:00)", "場佈流程\n\n週四 拿出夜市小遊戲道具\n\n週五 \n14:00 夜市小遊戲道具加工\n15:00-19:00 預備密室逃脫道具\n21:00 場佈夜市小遊戲"], ["", "", "夢境經理", "姵瑱", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "12:00~13:00", "Willson", "翊宏", "", "潔心", "", "苡瑄、秉翰、舒舒", "", "", "", ""], ["", "", "夢境經理", "宜家", "", "", "", "", "", "", "", ""], ["", "", "場控", "姵瑱", "", "", "", "", "", "", "", ""], ["", "13:00~14:00", "Willson", "翊宏", "", "莉茵", "", "姵瑱、舒舒、潔心", "", "", "", ""], ["", "", "夢境經理", "世言", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "14:00~15:00", "Willson", "世言", "", "潔心", "", "姵瑱、秉翰、莉茵", "", "", "", ""], ["", "", "夢境經理", "舒舒/翊宏", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "u2", "", "", "", "", "", "", ""], ["週日", "10:00~12:00\n10:00 Setting \n11:00第一場開始", "Willson", "世言", "", "", "", "", "", "", "翊宏影音服事\n元仔影音服事\n宜家週日無法\n秉翰影音服事\n姵瑱11:30離開\n\n舒舒、廣哥、世言、", ""], ["", "", "夢境經理", "苡瑄/昱琪", "", "", "", "", "", "", "", ""], ["", "", "場控", "姵瑱", "", "", "", "", "", "", "", ""], ["", "11:30~13:00", "Willson", "廣哥", "", "", "", "", "", "", "", ""], ["", "", "夢境經理", "昱琪", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "13:00~14:00", "Willson", "世言", "", "13:30 Setting -苡瑄", "", "12:30 黑玻璃集合Setting\n預備好即可開始\n\n莉茵、佳霖、子齡、佩恩", "", "12:30 黑玻璃集合Setting\n串珠：舒舒、雨萱、郭郭", "", ""], ["", "", "夢境經理", "廣哥", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄/若晴", "", "", "", "", "", "", "", ""], ["", "14:00-15:00", "Willson", "世言", "", "潔心", "", "莉茵、佳霖、子齡、佩恩", "", "", "", ""], ["", "", "夢境經理", "廣哥(14:00-14:30不在)/苡瑄", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "15:00~16:00", "Willson", "世言/廣哥", "", "莉茵", "", "佳霖、子齡、佩恩、潔心", "", "", "", ""], ["", "", "夢境經理", "世言/廣哥", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""], ["", "16:00~17:30\n(密室和任天堂到17:00)", "Willson", "世言", "", "潔心", "", "莉茵、佳霖、李妍、承燁", "", "", "", ""], ["", "", "夢境經理", "廣哥", "", "", "", "", "", "", "", ""], ["", "", "場控", "苡瑄", "", "", "", "", "", "", "", ""]]}, {"id": "s24_13", "name": "Switch夜市小遊戲", "cols": ["項目", "區域／攤主", "攤位1", "攤位2", "攤位3", "攤位4", "攤位5", "攤位6", "Switch"], "rows": [["", "黑玻璃區", "", "", "", "", "", "", "週六：親子室、週日：幼主"], ["活動內容", "攤主", "套圈圈", "甩水瓶", "福不福挑戰*1", "乒乓16宮格*2", "勾酒瓶*2", "串珠吊飾DIY", "Switch"], ["價錢", "", "一籃30；四籃100", "10戰50元", "一局30", "一籃球50\n三籃120", "三戰50", "基本款：＄200\n公仔款：A區一個加＄30、B區兩個＄30\n大公仔吊飾：＄200/＄100", "600/50分鐘"], ["獎勵", "", "套中即可獲得對應點數卡\n10/20/50點", "成功1次：10點\n破紀錄：10點", "贏關主：50點", "連線一條20點；兩條50點；三條100點\n破紀錄：50點；最多續兩次", "成功：20點", "Ｘ", "Ｘ"], ["規則", "", "一籃圈圈共", "", "", "", "", "流程：\n1.挑選珠珠：大顆10顆、小顆10顆\n選擇公仔：A區一個加＄50、B區兩個＄50\n－客人串珠－\n2.收尾＋結帳", "流程：\n1.確認是否已繳費（未繳費則先收費）\n2.選飲料和給杯子＊確認是否有大人陪同\n3.確認是否知道如何使用\n4.告知使用規則\n--會友遊玩時間--\n5.剩十分鐘提醒，同時聯絡下一組\n6.時間到提醒，同時確認設備電量、功能是否正常\n7.場復"], ["遊戲道具", "點點卡＝10點、20\n白板\n白板筆", "圈圈套的柱子\n地貼", "水瓶*10", "鯊魚桌遊", "托盤\n杯子\n乒乓球", "可樂瓶\n圈圈\n線\n棍子", "托盤*4、串珠工具", "Switch\n規則、使用方法告示\n飲料\n杯子"], ["場佈道具", "", "", "", "", "", "", "中型折桌*1\n兒主小椅*4", ""], ["夜市遊戲\n獎品規劃", "30/50/100/200/300", "", "時程規劃", "週日｜16:00開始點數兩倍送\n           17:00點數五倍送", "", "", "", ""], ["遊戲名稱", "", "規則（關主挑戰賽/自我挑戰）", "獲勝方式", "道具", "遊戲時長", "", "", ""], ["套圈圈", "", "", "", "套圈圈", "", "", "", ""], ["疊杯", "", "", "", "疊杯", "", "", "", ""], ["甩水瓶", "", "", "", "水瓶", "", "", "", ""], ["勾酒瓶", "", "把躺平的酒瓶用鉤環讓他站立", "2分鐘內讓酒瓶站立即可獲勝", "可樂瓶、勾環", "2分鐘", "", "", ""], ["夜市彈乒乓球", "", "", "", "彈乒乓球", "", "https://youtu.be/Lr0i5R0_opQ?si=1NdVhNZlsRA9bejD", "", ""], ["投壺", "", "把長箭（長棍？）丟入容器（桶子）中，投滿五個即可勝利", "2分鐘內，投入5根箭即可獲勝", "箭20隻、桶子2個", "2分鐘", "", "", ""], ["丟沙包", "", "", "", "", "", "", "", ""], ["其他小記", "", "", "", "", "", "", "", ""], ["*MVP排行榜", "", "", "", "", "", "", "", ""]]}, {"id": "s24_14", "name": "下次會更好！", "cols": ["整體", "密室逃脫", "夜市小遊戲", "遊戲天堂室"], "rows": [["買食物的時間", "若有設備要播放需再增加一位同工（四位）", "若有DIY，則三個遊戲即可", "漲價？800?"], ["場復分工", "若有使用藍牙喇叭需要接電播放", "遊戲成功：30 失敗的安慰獎：貼紙、五點", "飲料剩下太多：下次可以泡麥茶或是減少瓶數"], ["各攤負責人", "六日中午空一場次休息", "攤位擴大", "徵招會玩的同工"], ["", "週日若前一天已setting完成，則提前30分鐘集合就可", "徵招其他同工", "預備酒精"], ["", "", "小腰包（解決找錢動線問題）", "借來的Switch先拍照"], ["", "", "點數送輸出：10/30/20/50/100", ""], ["", "", "兌換禮物可放靠改變書房那邊", ""], ["", "", "留奉獻箱的通道給弟兄姊妹投奉獻", ""], ["", "", "若在黑玻璃區需要有兩隻電風扇", ""], ["", "", "套圈圈改一籃50；三籃 120", ""]]}];
const BASE_BIGDAY_GAMES = [
  {
    id: "BD001", hub: "bigday", eventTypes: ["bigday"],
    name: "聖誕情境題動作對比淘汰賽（會前活動）",
    aliases: "2026聖誕Big day會前活動、全場情境動作淘汰賽",
    category: "破冰互動", mode: "單隊闖關", water: false,
    venue: "教會主會堂舞台", duration: 15, format: "台上5人vs全場動作淘汰", hosts: 2, prep: "🟢 低",
    summary: "以平常不會遇到的情境題，讓台上5位發揮想像力比動作，對比台下觀眾臨場發揮，相同繼續站著、不同坐下，最後留下獲獎。",
    rules: "1. 邀請 5 位同工上台。\n2. 主持人規則：跟台上這五位一樣的動作就可以保持站立（每兩題舞台上會少一個人）。\n3. 每題想 6-8 秒。主持人要講清楚符合的程度（Ex：左右手要一樣、執行的情境一樣即可，如都在拿麥克風）。\n4. 先進行示範題，再依序進行正式 9 題（視淘汰速度搭配預備五題）。\n5. 頒獎完收尾：最後比出一個預備敬拜的動作（主持人比著動作跑掉）。",
    script: "【示範題】跟聖誕老公公一起送禮物時，聖誕老公公突然尿急，需要你來幫忙駕駛雪橇\n\n【正式 9 題】\n1. 與聖誕老公公一起爬煙囪，不小心掉下樓\n2. 聖誕老公公吃太好，太胖了卡在煙囪，你會怎麼幫助他？（下去一位，剩五位）\n3. 如果你是聖誕樹頂端的星星，請展現你最閃耀的姿勢\n4. 抓到爸爸媽媽在聖誕樹下放禮物，原來不是聖誕老公公，你會有什麼反應（多）（下去一位，剩四位）\n5. 去新北歡樂耶誕城，聽演唱會但發現人太多擠不進去的反應（多）\n6. 聖誕節大家拍合照，你會怎麼比動作？（下去一位，剩三位）\n7. 小組聖誕餐會你在幹嘛(比動作)？*只要做同一件事，些微不同沒關係\n8. 你是馬廄裡的馬，看到耶穌出生在你的馬槽裡......你的表情是？（下去一位，剩二位）\n9. 新朋友找不到路，打電話給你，你會怎麼接這通電話？",
    notes: "【預備五題】\n1. 你是聖誕樹上的裝飾，你會是什麼樣子？\n2. 你今年想收到的聖誕禮物是？\n3. 你在吃一個美味的聖誕大餐（比出你在吃的東西）*要有時間想一下\n4. 你收到了一個很意料之外的聖誕交換禮物？\n5. 你為了聖誕餐會精心打扮，結果發現聖誕餐會是下週\n\n【頒獎完】最後，比出一個預備敬拜的動作（主持人比著動作跑掉）",
    props: "電影票、嗶嗶槌、麥克風", propTags: ["題庫"], craft: "無",
    history: ["2026/12/26聖誕BD"], mechanics: ["反應與節奏"], hostTitle: "主持人",
    avCue: "預備五題備用；每兩題舞台少一人；頒獎完主持人比預備敬拜動作跑掉",
    docLinks: "聖誕Big day企劃（阿拍小分隊）", videoUrl: ""
  },
  {
    id: "BD002", hub: "bigday", eventTypes: ["bigday"],
    name: "會後－歡迎新朋友（月刊＋聖誕帥哥送棉花糖）",
    aliases: "歡迎新朋友環節",
    category: "見證/轉場橋段", mode: "單隊闖關", water: false,
    venue: "教會主會堂舞台", duration: 5, format: "司會報告＋招待贈禮", hosts: 2, prep: "🟢 低",
    summary: "司會先補充報告事項，針對第一次來的新朋友由招待送月刊，並邀請12月新朋友起立由聖誕帥哥送上棉花糖小禮物。",
    rules: "1. *司會先補充報告 > 報告事項。\n2. 今天第一次來的新朋友 > 招待送月刊。\n3. 12月來到我們當中的新朋友，邀請你起立，我們有小禮物要送給你（聖誕帥哥出來送棉花糖）。",
    script: "歡迎 12 月來到我們當中的新朋友！邀請你起立，我們有準備聖誕小禮物要送給你～（請聖誕帥哥出場送棉花糖）",
    notes: "需事先與招待同工、聖誕帥哥確認動線與棉花糖份數。",
    props: "教會月刊、棉花糖小禮物", propTags: [], craft: "無",
    history: ["2026/12/26聖誕BD"], mechanics: ["綜合互動"], hostTitle: "司會／招待",
    avCue: "搭配溫馨歡樂背景音樂，招待與聖誕帥哥側台待命",
    docLinks: "聖誕Big day企劃（阿拍小分隊）", videoUrl: ""
  },
  {
    id: "BD003", hub: "bigday", eventTypes: ["bigday"],
    name: "會後－公佈得獎（IG聖誕照片 #小組 抽零食）",
    aliases: "IG打卡抽小組零食",
    category: "抽獎/頒獎", mode: "單隊闖關", water: false,
    venue: "教會主會堂舞台", duration: 5, format: "IG貼文統計抽獎", hosts: 2, prep: "🟢 低",
    summary: "為小組爭取零食的時間！號召 po 出一張聖誕節的照片並 #自己的小組，於 12/26 當週統計，由青崇抽出兩位送整個小組禮物。",
    rules: "1. 事前透過 IG 宣傳（IG文案：姵瑱）。\n2. 參加方式：po 出一張聖誕節的照片，#自己的小組。\n3. 12/26 當週統計名單，青崇現場抽出兩位，贈送整個小組零食禮物（品客、甜甜圈等）。",
    script: "接下來是為小組爭取零食的時間！只要這週有 po 聖誕節照片並 #自己的小組，今天現場抽出兩位送整個小組禮物！",
    notes: "IG文案負責：姵瑱；抽獎前先確認當週統計名單與跨堂點零食配額。",
    props: "品客（小）、甜甜圈、抽獎名單", propTags: [], craft: "無",
    history: ["2026/12/26聖誕BD"], mechanics: ["綜合互動"], hostTitle: "青崇主持",
    avCue: "投影抽出畫面與得獎照片",
    docLinks: "聖誕Big day企劃（阿拍小分隊）", videoUrl: ""
  },
  {
    id: "BD004", hub: "bigday", eventTypes: ["bigday"],
    name: "會後－敬拜後撒糖（祝大家聖誕快樂）",
    aliases: "敬拜後撒棉花糖",
    category: "主持串場梗", mode: "單隊闖關", water: false,
    venue: "教會主會堂舞台", duration: 3, format: "全場歡慶撒糖", hosts: 4, prep: "🟢 低",
    summary: "敬拜後視歌曲氛圍決定是否執行，全場互道聖誕快樂並撒出棉花糖，把聖誕歡樂氣氛推到最高點。",
    rules: "1. 敬拜後（先看敬拜最後一首歌曲適不適合轉歡樂氛圍）。\n2. 主持人帶領全場大喊「祝大家聖誕快樂」，同工沿走道撒棉花糖。",
    script: "祝大家聖誕快樂！！（搭配撒棉花糖）",
    notes: "注意拋撒力道與安全，避免砸到臉部或造成散場地面濕滑。",
    props: "棉花糖（大量）", propTags: [], craft: "無",
    history: ["2026/12/26聖誕BD"], mechanics: ["綜合互動"], hostTitle: "撒糖同工",
    avCue: "視敬拜歌曲氣氛決定是否執行",
    docLinks: "", videoUrl: ""
  },
  {
    id: "BD005", hub: "bigday", eventTypes: ["bigday"],
    name: "開學 BIG DAY 戲劇【腦筋急轉彎－開學版】",
    aliases: "9/7開學BIG DAY、制服日、腦筋急轉彎情境戲劇",
    category: "舞台演出/戲劇", mode: "單隊闖關", water: false,
    venue: "教會主會堂舞台", duration: 15, format: "現場情境劇＋預錄大腦情緒影片", hosts: 4, prep: "🔴 高",
    summary: "邀請學生穿制服參加開學青崇，以《腦筋急轉彎》概念結合現場演出與大腦情緒預錄影片（起床、新同學、上課聽不懂、邀約青崇四段情境），鼓勵學生倚靠神迎接新學期。",
    rules: "1. 3:30 進場，3:45–4:00 進行 15 分鐘特別戲劇活動。\n2. 採「情境（現場演出）＋情緒（影片呈現）」雙軌互動，搭配小型導播機切換。\n3. 涵蓋四段開學真實情境：起床、新環境遇新同學、上課聽不懂、同學相揪反邀去教會。",
    script: "四組劇本分工：\n一、起床（阿邱、若晴｜阿廢、怒怒、驚驚）\n二、在新環境遇到新同學（舒舒、翊宏｜阿羞、阿焦、驚驚）\n三、上課聽不懂（姵瑱、廣哥、佳霖｜怒怒、憂憂）\n四、同學相揪出去玩反邀去青崇（苡瑄、元元｜阿焦、憂憂、樂樂、阿羞）",
    notes: "拍攝期：8/22 下午；劇本截止：8/20；小型導播機由森博哥協助。",
    props: "演員服裝、小型導播機（森博哥）、其他戲劇道具", propTags: ["舞台麥克風"], craft: "需提前分組寫劇本與預錄情緒影片",
    history: ["開學BIG DAY(9/7)"], mechanics: ["肢體/搞笑", "團隊協作"], hostTitle: "戲劇組／情緒演員",
    docLinks: "https://docs.google.com/document/d/1y1qktQpyZEY2qnoD30Ujlh7iFmxsnVigYsZNFRn4MhE/edit?usp=sharing", videoUrl: ""
  },
  {
    id: "BD006", hub: "bigday", eventTypes: ["bigday"],
    name: "2024 金鴿獎頒獎典禮（Hooray 造勢 BIG DAY）",
    aliases: "5/18金鴿獎、Hooray造勢頒獎典禮、特派員播報",
    category: "頒獎/造勢", mode: "單隊闖關", water: false,
    venue: "教會主會堂（同步轉播新莊）", duration: 15, format: "特派員進場互動＋正式頒獎典禮＋Hooray報名號召", hosts: 3, prep: "🟡 中",
    summary: "以正式頒獎典禮形式（著正式服裝）回顧歷年 Hooray，透過小特派員進場播報、牧師 2 分鐘前導影片，頒發最經典活動獎、最佳敬業遊戲角色獎與最佳瘋狂敬拜獎，拉高 Hooray 報名熱度。",
    rules: "1. 3:30 進場時由特派員（廣哥）搭配 CAM 轉播與會眾互動。\n2. 3:45 燈閃三下轉播新莊，播放金鴿獎片頭與牧師前導影片。\n3. 主持一（元仔）、主持二（絮安）依序頒發三項 2023 入圍大獎並穿插各團隊唱名。\n4. 5:18 補充報告＋影片，5:21 特派出場號召報名 Hooray。",
    script: "2023 三大獎得主：\n01. 最經典活動獎：十週年獻詩（得獎）\n02. 最佳敬業遊戲角色獎：皮老闆（得獎）\n03. 最佳瘋狂敬拜獎：What I See（得獎）",
    notes: "當天著正式服裝；元仔購買信封袋；照片與入圍台詞見專案內雲端連結。",
    props: "信封袋、金鴿獎片頭、牧師前導影片、入圍Reels影片、PPT", propTags: ["舞台麥克風"], craft: "需剪輯2分鐘前導片與每首10秒Highlight",
    history: ["2024金鴿獎(5/18)"], mechanics: ["團隊協作", "肢體/搞笑"], hostTitle: "小特派員／頒獎典禮主持",
    docLinks: "https://docs.google.com/spreadsheets/d/1mSkd8FyYzo-tVql11Xpp83ntHc7FMUETMI9OGiGtjsU/edit?usp=sharing", videoUrl: ""
  },
  {
    id: "BD007", hub: "bigday", eventTypes: ["bigday"],
    name: "聖誕小組六芒星合照任務（12/16 聖誕 BIG DAY）",
    aliases: "12/16聖誕Big Day、六芒星尋寶合照、KRISPY donut抽獎",
    category: "破冰互動", mode: "單隊闖關", water: false,
    venue: "江翠／新莊主會堂", duration: 15, format: "10分鐘限時主會堂尋寶合照＋IG限動抽獎", hosts: 3, prep: "🟡 中",
    summary: "讓小組與新朋友在 10 分鐘內合作完成三張指定聖誕合照（尋找藏於主會堂的巨大六芒星、天使牧羊人與羊、耶穌馬槽與東方博士），上傳輔導群組與 IG 限動抽 KRISPY donut。",
    rules: "1. 15:00 先將 12 個巨大六芒星藏於主會堂各處（江翠10／新莊2）。\n2. 15:45–15:48 開場說明規則，15:48–15:58 進行 10 分鐘合照任務。\n3. 完成三張合照上傳輔導群組與 IG 限動標註 @twclcyouth #小組名稱。\n4. 17:25 聖誕老人進場、Arena 播放得獎照片並頒發 KRISPY donut。",
    script: "三張指定合照：\n📸 合照一：聖誕樹＋六芒星（須先找到，可借位）\n📸 合照二：天使＋牧羊人＋羊\n📸 合照三：耶穌馬槽＋三位東方博士",
    notes: "12:00 彩排；江翠（元仔、若晴；根廣）、新莊（苡瑄、佳霖；蒲哥）；江翠四份＋新莊三份甜甜圈。",
    props: "巨大六芒星*12、糖果、照片ref、大籃子、推車、聖誕老公公裝、音效、KRISPY donut", propTags: ["舞台麥克風"], craft: "文宣組輸出巨大六芒星12個",
    history: ["聖誕BIG DAY(12/16)"], mechanics: ["團隊協作", "肢體/搞笑"], hostTitle: "主持人／聖誕老公公",
    docLinks: "聖誕Big day企劃（阿拍小分隊）", videoUrl: ""
  }
];

const BASE_ESCAPE_GAMES = [
  {
    id: "ER001", hub: "escape", eventTypes: ["escape"],
    name: "第一次約會地點（石底煤礦）",
    aliases: "愛情鐘點戰－秘境偶像劇線索",
    category: "空間探索/藏匿", mode: "單隊闖關", water: false,
    venue: "宅宅房間", duration: 10, format: "六步驟連環解謎", hosts: 1, prep: "🟡 中",
    summary: "透過情侶 Bingo、出遊照、旅遊書秘境與牆上偶像劇劇照比對，再以時空膠囊隱形筆燈照出第一次約會地點。",
    rules: "步驟1：找到情侶 bingo 圖表\n步驟2：找地上 12 張出遊照對照圖表\n步驟3：翻閱旅行書找出書中 4 個秘境\n步驟4：拿四個秘境圖對照牆上偶像劇劇照，找出兩個與劇照相符的偶像劇地點\n步驟5：找出時空膠囊，發現瓶中（兩封信、一枝隱形筆）\n步驟6：用隱形筆燈照相片，找出與信內容相符的時間地點",
    script: "信上線索：秘境、偶像劇",
    notes: "負責人：苡瑄｜道具組：苡瑄、若晴、舒舒。",
    props: "bingo圖、情侶出遊照*12、旅遊書*4、標籤紙、偶像劇劇照*12、時空膠囊（玻璃瓶）、信*2、隱形筆",
    propTags: ["圖板/字卡"], craft: "無",
    history: ["2019愛情鐘點戰"], mechanics: ["動腦與記憶"], hostTitle: "秘境、偶像劇",
    escapeBranch: "主線", escapeAnswer: "石底煤礦",
    resetSteps: "1. 回收 12 張出遊照並散放回地面指定點位\n2. 兩封信與隱形筆放回玻璃時空膠囊並藏回原位（確認UV筆電池有電）\n3. 旅遊書*4 歸位書架、確認牆上劇照*12 完整未脫落",
    docLinks: ESCAPE_2019_URL, videoUrl: ""
  },
  {
    id: "ER002", hub: "escape", eventTypes: ["escape"],
    name: "第100天紀念日（2012-03-14）",
    aliases: "愛情鐘點戰－明信片五周年線索",
    category: "文字/圖像解謎", mode: "單隊闖關", water: false,
    venue: "宅宅房間／電腦區", duration: 8, format: "明信片＋電腦日期推算", hosts: 1, prep: "🟢 低",
    summary: "找到五周年出遊風景明信片，到電腦找出相應地點照片右下角日期（推知交往第一天 2011-12-06），搭配桌曆往後推算第 100 天紀念日。",
    rules: "步驟1：找到明信片（可藏於房間任一位置）\n步驟2：解讀明信片內容（得知為兩人在一起五周年出遊的照片）\n步驟3：藉由五周年推知那天是交往紀念日，並到電腦中尋找明信片相應地點的風景照（照片右下角有時間）\n步驟4：找到交往第一天（2011-12-06）後往後推算第 100 天紀念日（現場提供桌曆輔助）",
    script: "信上線索：明信片線索、知道 5 周年約會地點",
    notes: "負責人：樂祈｜道具組：佑恩、均翰、樂祈｜備註：想一下照片右下角時間怎麼製造；容錯 ±2 天（大專無容錯）。",
    props: "風景明信片*1、電腦上的風景照數張、桌曆*1",
    propTags: ["圖板/字卡"], craft: "無",
    history: ["2019愛情鐘點戰"], mechanics: ["動腦與記憶"], hostTitle: "明信片線索 知道5周年 約會地點",
    escapeBranch: "主線", escapeAnswer: "2012-03-14（容錯±2天；大專無容錯）",
    resetSteps: "1. 明信片放回原藏匿點\n2. 電腦關閉照片檢視視窗回到預設畫面\n3. 桌曆翻回預設月份並擦除任何記號",
    docLinks: ESCAPE_2019_URL, videoUrl: ""
  },
  {
    id: "ER003", hub: "escape", eventTypes: ["escape"],
    name: "我們的歌（說了再見）",
    aliases: "愛情鐘點戰－彈指之間吉他譜線索",
    category: "文字/圖像解謎", mode: "單隊闖關", water: false,
    venue: "宅宅房間", duration: 10, format: "平板密碼＋吉他譜形狀比對", hosts: 1, prep: "🟡 中",
    summary: "先破解平板密碼看到吉他譜照片，再從《彈指之間》夾頁謎題解出特定形狀，對照書中同形狀歌曲與吉他譜找出「說了再見」。",
    rules: "步驟1：先破解平板密碼\n步驟2：在平板裡發現一小段吉他譜照片（男主為了女朋友學的）\n步驟3：翻閱《彈指之間》發現裡頭夾著一張謎題\n步驟4：把謎題解開發現是一個形狀\n步驟5：發現《彈指之間》某幾首歌也有相對應一模一樣的形狀\n步驟6：對照前面一小段吉他譜，就會發現是「說了再見」",
    script: "信上線索：為了她學吉他",
    notes: "負責人：丁丁｜道具組：丁丁、惠伃、啟源。",
    props: "平板、謎題1、一小段吉他譜照片（存在電腦/平板裡）、謎題2、《彈指之間》",
    propTags: ["圖板/字卡"], craft: "無",
    history: ["2019愛情鐘點戰"], mechanics: ["動腦與記憶"], hostTitle: "為了她學吉他",
    escapeBranch: "主線", escapeAnswer: "說了再見",
    resetSteps: "1. 平板鎖屏歸位並確認電量\n2. 謎題1、謎題2 夾回《彈指之間》指定頁數\n3. 確認書頁無被玩家折角或畫記",
    docLinks: ESCAPE_2019_URL, videoUrl: ""
  },
  {
    id: "ER004", hub: "escape", eventTypes: ["escape"],
    name: "最印象深刻的電影（你的名字）",
    aliases: "愛情鐘點戰－電影票篩選線索",
    category: "文字/圖像解謎", mode: "單隊闖關", water: false,
    venue: "宅宅房間／書桌區", duration: 8, format: "毀損照片線索＋50張票根篩選", hosts: 1, prep: "🟡 中",
    summary: "從手拿電影票的毀損照片判讀影城名字、附餐與照片日期，再從裝有 50 張電影票的盒子中層層篩選出「你的名字」。",
    rules: "步驟1：找到手拿電影票的照片（照片有毀損）\n步驟2：辨識照片中的影城名字、附餐、照片日期作為篩選條件\n步驟3：找到裝放電影票的盒子\n步驟4：對照前面線索從 50 張電影票中一一篩選，找到相應電影「你的名字」",
    script: "信上線索：是在什麼季節去看的印象深刻的電影",
    notes: "負責人：庭妍｜道具組：庭妍、渝涵、采霓。",
    props: "桌墊、情侶照片*3、動漫圖片*3、放電影票的盒子、電影票*50",
    propTags: ["圖板/字卡"], craft: "無",
    history: ["2019愛情鐘點戰"], mechanics: ["動腦與記憶"], hostTitle: "是在什麼季節去看的印象深刻的電影",
    escapeBranch: "主線", escapeAnswer: "你的名字",
    resetSteps: "1. 確認 50 張電影票全數收齊並打亂放回盒子\n2. 情侶照片*3 與動漫圖片*3 歸回桌墊下與原位",
    docLinks: ESCAPE_2019_URL, videoUrl: ""
  },
  {
    id: "ER005", hub: "escape", eventTypes: ["escape"],
    name: "最愛的食物（章魚燒）",
    aliases: "愛情鐘點戰－電腦密碼＆XBOX＆中華一番ZIP",
    category: "物理機關/操作", mode: "單隊闖關", water: false,
    venue: "宅宅房間／電腦＆XBOX區", duration: 15, format: "四段電腦密碼＋ZIP壓縮檔解謎", hosts: 1, prep: "🔴 高",
    summary: "集齊海報、遊戲王黑暗大法師UV照、喝完可樂瓶底、XBOX標槍最高分共8碼打開筆電，再依《中華一番》38話頁數解開垃圾桶 ZIP 看到放閃食物照。",
    rules: "步驟1：電腦需密碼打開（提示：最愛的女角色／被封印的五卡牌／肥宅快樂水可樂喉搭啦／XBOX標槍最高分）\n步驟2：2次元女角海報後面解出密碼前兩位數 20\n步驟3：找到遊戲王卡冊裡五張黑暗大法師，用 UV 筆照正面出現密碼三四位數\n步驟4：喝乾可樂後發現底部有麥克筆寫上的密碼五六位數\n步驟5：進 XBOX 玩遊戲找到標槍最高分為密碼最後兩位數\n步驟6：筆電輸入帳號密碼，在垃圾桶找到「逝去的回憶最美.zip」（提示：小當家38話完成彗星炒飯那頁）\n步驟7：找漫畫《中華一番》小當家完成彗星炒飯那頁，頁數即 ZIP 密碼\n步驟8：解壓縮 ZIP 看放閃食物合照，得知女友最愛吃「章魚燒」",
    script: "信上線索：資料夾（密碼片段紀錄：20 / 87 / 36）",
    notes: "負責人：根廣｜道具組：根廣、翊宏｜每場需補充全新可樂（底部預先寫好數字）並確認筆電登出鎖定。",
    props: "筆電、電視/螢幕、XBOX(電視遊樂器)、遊戲王卡、遊戲王卡冊、UV筆、漫畫(中華一番)、可樂、麥克筆、無痕膠帶、2次元女角海報",
    propTags: ["搞笑道具"], craft: "需每梯次補可樂並預寫瓶底密碼",
    history: ["2019愛情鐘點戰"], mechanics: ["動腦與記憶", "綜合互動"], hostTitle: "資料夾",
    escapeBranch: "主線", escapeAnswer: "章魚燒",
    resetSteps: "1. 補上一罐全新且底部已寫好五六位數密碼的可樂\n2. 刪除已解壓縮的照片資料夾，確認「逝去的回憶最美.zip」仍在垃圾桶並鎖定筆電登入畫面\n3. 遊戲王卡冊、UV筆、漫畫《中華一番》、海報歸回原位；XBOX 回到選單",
    docLinks: ESCAPE_2019_URL, videoUrl: ""
  },
  {
    id: "ER006", hub: "escape", eventTypes: ["escape"],
    name: "回憶球1：誤會－失望（慶生＆音量放大器）",
    aliases: "2024密室逃脫－Willson夢境：誤會失望",
    category: "空間探索/藏匿", mode: "單隊闖關", water: false,
    venue: "Willson的房間（夢境）", duration: 10, format: "白板觸發影片＋現實翻找課本＋音量放大器", hosts: 1, prep: "🟡 中",
    summary: "將「失望」寫上白板觸發男孩視角影片，再從房間課本翻出生日賀卡並用音量放大器（大聲公）聽見同學竊竊私語的有聲影片還原慶生真相。",
    rules: "【內心想法呈現】0. 將「失望」寫上白板即觸發影片（男孩視角：同學動課本、竊竊私語、不一起去廁所、急忙藏發票）。\n【另一視角】1. 於現實房間內翻找影片中的課本，找到夾在其中的同學手寫生日賀卡。\n2. 使用「音量放大器」聽見同學竊竊私語音檔（播放有聲影片）。\n【關主確認】1. 拿出生日卡 2. 使用聲音放大器道具 3. 看完有聲影片 4. 推測並說出還原生日當天實際狀況。",
    script: "回憶球紙條：#失望 #友盡了… #我終究是被遺忘的那個 #世界上沒有我應該也沒差吧 #根本不該把我生下來",
    notes: "場復：擦白板、生日賀卡放回課本、音量放大器（大聲公）由場控收回。",
    props: "1.生日賀卡 2.音量放大器(大聲公) 3.影片", propTags: ["圖板/字卡"], craft: "無",
    history: ["2024Willson夢境"], mechanics: ["動腦與記憶"], hostTitle: "夢境經理",
    escapeBranch: "主線", escapeAnswer: "同學其實在偷偷籌備慶生驚喜（還原生日當天實際狀況）",
    resetSteps: "擦白板、生日賀卡夾回課本、音量放大器由場控收回、夢境PPT回第一頁",
    docLinks: ESCAPE_2024_URL, videoUrl: ""
  },
  {
    id: "ER007", hub: "escape", eventTypes: ["escape"],
    name: "回憶球2：失敗－悲傷（放榜通知書＆爸媽的信＆小組長小卡）",
    aliases: "2024密室逃脫－Willson夢境：失敗悲傷",
    category: "文字/圖像解謎", mode: "單隊闖關", water: false,
    venue: "Willson的房間（夢境）", duration: 10, format: "放榜書＋日記＋電腦截圖推理＋轉念信物", hosts: 1, prep: "🟡 中",
    summary: "透過撕一半的放榜通知書、日記與電腦填志願截圖推知 Willson 落榜心情，再從考卷堆找出爸媽的信與禮物袋內小組長的小卡幫助轉念。",
    rules: "【內心想法呈現】1. 撕一半的放榜通知書（看得到成績與放榜日期） 2. 書桌抽屜日記（記錄落榜心情與下一階段線索） 3. 電腦桌面填志願網頁截圖（點開播回憶音檔）。\n【另一視角】1. 考卷評量中夾著爸媽的信（鼓勵有情緒沒關係、永遠支持） 2. 小組長禮物袋裡未發現的小卡（神愛他、上高中是新開始＋經文）。\n【關主確認】1. 以放榜通知書、截圖、日記推出沒考上理想學校 2. 找到爸媽的信與小組長小卡作為轉念關鍵。",
    script: "回憶球紙條：#失落 #我好差勁 #努力有什麼用 #還不是這麼爛 #失敗 #這一輩子躺平好了",
    notes: "場復：放榜通知書放回垃圾桶、日記放回抽屜或書桌、爸媽的信放回雜亂書堆考卷中、小組長鼓勵卡跟禮物袋放回角落、電腦縮小 Chrome。",
    props: "1.放榜通知書（實體） 2.電腦截圖填志願網頁 3.日記 4.爸媽的信 5.小組長的小卡、禮物袋、高分考卷評量", propTags: ["圖板/字卡"], craft: "無",
    history: ["2024Willson夢境"], mechanics: ["動腦與記憶"], hostTitle: "夢境經理",
    escapeBranch: "主線", escapeAnswer: "沒考上夢幻高中；以爸媽的信＋小組長小卡幫助轉念",
    resetSteps: "放榜通知書回垃圾桶、日記回抽屜、爸媽的信回考卷堆、禮物袋回角落、Chrome 視窗縮小",
    docLinks: ESCAPE_2024_URL, videoUrl: ""
  },
  {
    id: "ER008", hub: "escape", eventTypes: ["escape"],
    name: "回憶球3：遺憾－學習好好道別（Teddy 鐵鍊內心小盒子）",
    aliases: "2024密室逃脫－Willson夢境：遺憾好好道別",
    category: "密碼鎖推理", mode: "單隊闖關", water: false,
    venue: "Willson的房間（夢境）", duration: 12, format: "IG＋日記推知密碼Teddy＋解鎖磁力拼字", hosts: 1, prep: "🔴 高",
    summary: "比對 IG 貼文、合照與日記推出好友名字 Teddy 解開鐵鍊英文密碼鎖，從內心小盒子拿出合照素描與磁力字貼，邊聽道歉音檔邊拼出完整道歉信通關。",
    rules: "【內心想法呈現】1. 合照、團體照、IG 貼文（My Bro 不寫出本名） 2. 日記對應 4/5 看電影日期寫出 My Bro Teddy 3. 7/9 摯友 IG 貼文看出 Willson 對 Teddy 臨時移民紐西蘭感到生氣與遺憾。\n【另一視角】1. 鐵鍊鎖著的內心小盒子（提示：傷我心My Bro，密碼：Teddy） 2. 打開有合照素描與軟磁鐵字貼，搭配 Teddy 道歉音檔拼出完整道歉文（抱歉／怎麼開口／一定／永遠／擁有／玩樂）。\n【關主確認】推出好朋友是 Teddy → 理解矛盾與遺憾 → 解鎖小盒子並拼出完整道歉話語。",
    script: "回憶球紙條：#遺憾 #有些話沒講完 #人來人往只是日常 #沒有相識就沒有離別",
    notes: "IG 帳號：willson.0511｜密碼：05110511｜網址：https://sites.google.com/view/willson-0511",
    props: "1.合照 2.IG貼文 3.鐵鍊 4.英文密碼鎖(密碼Teddy) 5.拼字卡片（有磁力） 6.字貼（軟磁鐵）", propTags: ["圖板/字卡"], craft: "無",
    history: ["2024Willson夢境"], mechanics: ["動腦與記憶", "團隊協作"], hostTitle: "夢境經理",
    escapeBranch: "主線", escapeAnswer: "密碼：Teddy｜完整拼出 Teddy 道歉信",
    resetSteps: "素描與字貼放回內心小盒子、鎖鏈重新上鎖、內心小盒子放回角落",
    docLinks: ESCAPE_2024_URL, videoUrl: ""
  },
  {
    id: "ER009", hub: "escape", eventTypes: ["escape"],
    name: "2025《破譯》諜報摩斯初始密碼＆真偽辨識",
    aliases: "2025密室逃脫－齊譯國諜報破譯",
    category: "密碼鎖推理", mode: "單隊闖關", water: false,
    venue: "教會教室（破譯室）", duration: 25, format: "5碼摩斯初始密碼＋多套破譯法＋筆記本核對真偽", hosts: 2, prep: "🔴 高",
    summary: "玩家扮演齊譯國破譯員，從門縫滑入攔截自欸勒密敵國的三則密電，先以5碼摩斯密碼解出對應文本與破譯法，最後以臥底筆記本分辨三封諜報真偽呈報上級。",
    rules: "【開場】破譯官（麥・瑟夫）講解齊譯國、欸勒密、弗蘭德三國戰況與臥底背景。\n【遊戲開始】1. 場控從門縫滑入前兩則諜報，破譯完成貼上白板後再領第三則。\n2. 密電最上方 5 碼初始密碼對照摩斯密碼表解密，得知使用文本與對應破譯方式。\n【最終核對】場控提供筆記本，玩家依據線索分辨三封諜報真偽並統一回報，三封全數正確即通關。",
    script: "背景設定：我國齊譯國、敵國欸勒密、友軍弗蘭德；日期設定 6/14；場控角色：破譯官－麥・瑟夫。",
    notes: "完整 16 張原始工作表（含密碼代號、破譯方式＆內容、筆記本內容、C-1流程、C-2場復、D-1道具分工、服事表、市集/夜市小遊戲、下次會更好）請切換至「2025｜密室逃脫總檔案（破譯）」檢視編輯。",
    props: "三則密電信封、摩斯密碼表、破譯本、筆記本、白板、各密電對應文本與道具", propTags: ["圖板/字卡"], craft: "需印製多套密電、文本與筆記本",
    history: ["2025破譯"], mechanics: ["動腦與記憶", "團隊協作"], hostTitle: "破譯官－麥・瑟夫",
    escapeBranch: "主線", escapeAnswer: "破譯三封諜報並依筆記本正確分辨真偽呈報上級",
    resetSteps: "詳見《2025｜密室逃脫總檔案（破譯）》分頁「C-2.場復」",
    docLinks: ESCAPE_2025_URL, videoUrl: ""
  },
  {
    id: "ER010", hub: "escape", eventTypes: ["escape"],
    name: "2023《案610：郝襄虹／Sakula 偵探推理案》五嫌疑人證物推理",
    aliases: "2023密室逃脫道具－女星命案劇本殺式偵探密室",
    category: "文字/圖像解謎", mode: "單隊闖關", water: false,
    venue: "教會教室（命案現場／偵訊室）", duration: 20, format: "刑事重案組特殊技能分工（側寫師/驗屍官/警察/檢察官）＋五嫌疑人物證推理", hosts: 5, prep: "🔴 高",
    summary: "以當紅女星郝襄虹（Sakula）6/7 案發命案為背景，玩家化身偵探交叉比對五位嫌疑人筆錄、慣用手、監視器出入時間、對話紀錄、匯款洗錢證據與目擊者影片找出真兇林正義。",
    rules: "1. 玩家取得死者相驗屍體證明書、家屬證詞與五位嫌疑人調查資料。\n2. 交叉檢視對話紀錄、Sakula 心情札記、匯款紀錄、站台合約書、指紋與電腦內錄音檔／新聞截圖。\n3. 透過 USB／監視器畫面比對 6/7 進入大樓順序（13:00 Rebecca → 15:00 林正義 → 16:00 吳二凡）與慣用手、左手受傷線索鎖定真兇。",
    script: "開場由無理的警察局長訓話：限時20分鐘內破案否則不能離開案發現場！玩家分工：犯罪側寫師*2、驗屍官*1（5分鐘後進場）、警察*2（唯二可戴手套觸碰道具）、檢察官*1。機動演員：目擊者（救場）、記者（干擾）、共犯、法官。",
    notes: "完整道具與證物雲端檔案（含 5 大子資料夾與 30+ 份原始文件／圖片／影片／音檔）請切換至「2023｜密室逃脫（案610：郝襄虹偵探推理案）」檢視並直接點擊連結開啟。",
    props: "相驗屍體證明書、五位嫌疑人檔案、對話紀錄、心情札記、匯款紀錄、合約書、指紋卡、警徽、監視器畫面6張、目擊者影片3支、電腦錄音檔", propTags: ["圖板/字卡"], craft: "需印製大量紙本檔案並準備現場電腦與USB",
    history: ["2023案610偵探推理"], mechanics: ["動腦與記憶", "團隊協作"], hostTitle: "警探／場控",
    escapeBranch: "主線", escapeAnswer: "真兇：林正義（15:00 持站台合約進入爭執殺人）",
    resetSteps: "將所有紙本證物歸回各嫌疑人與現場資料夾、關閉電腦影片與錄音檔、USB 歸位",
    docLinks: ESCAPE_2023_URL, videoUrl: ""
  }
];
const EVENT_TYPES = {
  hooray:          { label: "HOORAY",     short: "HOORAY",     venueDef: "營地大草地", cls: "ev-hooray",   desc: "年度營會：支援嘉年華闖關型與 RPG 劇情台詞型，含關主角色稱號、台詞與線索獎勵。" },
  spring_carnival: { label: "春日嘉年華", short: "春日嘉年華", venueDef: "音樂公園",         cls: "ev-carnival", desc: "春季戶外闖關：聚焦場地分區／點位、道具清單、關主名詞與跨組安總場佈。" },
  autumn_carnival: { label: "秋日嘉年華", short: "秋日嘉年華", venueDef: "音樂公園",         cls: "ev-carnival", desc: "秋季戶外闖關：聚焦場地分區／點位、道具清單、關主名詞與跨組安總場佈。" },
  carnival:        { label: "春日嘉年華", short: "春日嘉年華", venueDef: "音樂公園",         cls: "ev-carnival", desc: "戶外闖關：聚焦場地分區／點位、道具清單、關主名詞與跨組安總場佈。" },
  bigday:          { label: "BIG DAY 節目", short: "BIG DAY",  venueDef: "教會主會堂舞台",   cls: "ev-bigday",   desc: "教會室內主持與小遊戲：聚焦主持人串場台詞、段次時間、台上台下互動與音控／PPT 提示。" },
  escape:          { label: "密室逃脫",     short: "密室逃脫", venueDef: "教會教室／多房間", cls: "ev-escape",   desc: "解謎專案：聚焦主線／支線任務、謎題密碼、大量機關道具、參考資料連結與場復歸位步驟。" }
};
const CAT_COLORS = {
  "技巧與精準": "#2A857F", "體能與速度": "#E07A5F", "動腦與記憶": "#3D5A80",
  "團隊協作": "#52B788", "攻防與對抗": "#D64045", "反應與節奏": "#F2A900", "搞笑與表達": "#9B5DE5"
};
const SORT_HINTS = {
  id: "依資料庫編號由小到大顯示，方便對照 Excel 與 Notion。",
  ease: "準備難度（🟢低→🟡中→🔴高）→ 跨屆驗證次數多→少 → 無水優先 → 時長短→長。",
  spectrum: "動能由強到弱：體能與速度 → 攻防對抗 → 反應節奏 → 技巧精準 → 團隊協作 → 搞笑表達 → 動腦記憶。",
  props: "優先聚合支援關卡數最多的常備道具（如圖板/字卡、臉盆/水桶、杯子），不需道具組協助排前面。",
  venue: "無水優先 → 室內外皆可 → 硬地/桌子 → 草地/大空間 → 戶外空曠，同場地依建議關主數由少到多。",
  cooldown: "🟢 3年以上未用（最久沒玩）優先復出，🔴 2026剛辦過的排最後，開會審核防撞關最方便。"
};
const SPECTRUM_ORDER = {
  "體能與速度": 1, "攻防與對抗": 2, "反應與節奏": 3, "技巧與精準": 4,
  "團隊協作": 5, "搞笑與表達": 6, "動腦與記憶": 7
};
const MODE_ORDER = { "雙隊PK": 1, "單隊闖關": 2, "單雙隊皆可": 3, "三隊PK": 4 };
const PROP_NORM = {
  "紙杯": "杯子", "水槍": "噴水器/水槍", "水桶": "臉盆/水桶", "臉盆": "臉盆/水桶",
  "抹布": "海綿/抹布", "毛巾": "海綿/抹布", "海綿": "海綿/抹布"
};
const SUPPORT_OPTIONS = ["安總佈關", "美工/道具組", "場佈地貼", "需水源/大水桶", "需桌椅搬運", "音控/PPT支援"];
const CSV_COLUMNS = [
  "編號", "標準遊戲名稱", "歷屆別名", "遊戲類型", "隊伍賽制", "是否用水",
  "場地需求", "預估時長(分)", "賽制說明", "建議關主數", "準備難度",
  "一句話玩法", "標準執行步驟", "進階變體與避雷筆記", "道具清單",
  "常備道具標籤", "需道具組/場佈協助", "歷屆使用紀錄"
];

const OPS_SETS = {
  carnival: {
    title: "🌳 音樂公園嘉年華 ／ 🔥 HOORAY 場控檢核",
    groups: [
      { group: "一、場前物資與搬運進場（音樂公園／營地）", items: [
        { id: "c1", time: "進場", text: "道具組／活動組器材上車清點（搬家公司或福音車窗口對接）" },
        { id: "c2", time: "進場", text: "安總桌椅、大水桶、帳篷與音樂公園各區起點線／地貼定位" },
        { id: "c3", time: "進場", text: "雨備方案與乾地替代關卡清單已備妥" }
      ]},
      { group: "二、關主集合、角色名詞與通訊確認", items: [
        { id: "c4", time: "T-90分", text: "主持人開場／閉場、規則／地圖／道具講解彩排完成" },
        { id: "c5", time: "T-90分", text: "確認各關「關主名詞／角色名牌」、RPG 台詞卡與道具箱發放" },
        { id: "c6", time: "T-90分", text: "領取對講機（活動組建議 3 支：總召／場控／機動）並測試頻道" },
        { id: "c7", time: "T-30分", text: "全體關主依音樂公園位置圖就定位，完成試玩與水源安全檢查" }
      ]},
      { group: "三、闖關控管與撤場回寫", items: [
        { id: "c8", time: "進行中", text: "場控巡場排除排隊瓶頸、彈性切換單雙隊與補水／補耗材" },
        { id: "c9", time: "結束後", text: "各關主收拾器材、擦乾用水道具、恢復公園場地清潔（安總確認）" },
        { id: "c10", time: "會後3分", text: "將好玩的新改編按「⬆️ 回寫母庫」並匯出最新 CSV 留存" }
      ]}
    ]
  },
  bigday: {
    title: "🎤 BIG DAY 教會室內節目場控檢核",
    groups: [
      { group: "一、舞台與設備測試", items: [
        { id: "b1", time: "T-60分", text: "測試主持手麥（2支+備用）、背景音效／倒數計時器與投影 PPT 畫面" },
        { id: "b2", time: "T-45分", text: "確認台上／台下小遊戲動線、上台階梯安全與道具擺放桌位置" },
        { id: "b3", time: "T-30分", text: "主持人與場控順過 Rundown、串場台詞與獎品發放窗口" }
      ]},
      { group: "二、現場節目執行與收尾", items: [
        { id: "b4", time: "進行中", text: "場控舉牌提醒主持剩餘時間，確保每個小遊戲節奏緊湊不拖台錢" },
        { id: "b5", time: "結束後", text: "回收台上道具與麥克風，將好用的主持破冰遊戲回寫進母庫" }
      ]}
    ]
  },
  escape: {
    title: "🔐 密室逃脫開局與場復檢核",
    groups: [
      { group: "一、開場前機關與資料總檢", items: [
        { id: "e1", time: "開場前", text: "逐一核對主線與所有支線密碼鎖歸零、鑰匙／隱藏道具藏放點位正確" },
        { id: "e2", time: "開場前", text: "確認所有線索文件、謎題圖卡、提示對講機與 NPC 角色台詞就緒" },
        { id: "e3", time: "開場前", text: "檢查暗房照明／逃生動線安全與計時螢幕設定完成" }
      ]},
      { group: "二、每梯次換場 5 分鐘場復", items: [
        { id: "e4", time: "換場", text: "依各謎題「場復歸位步驟」恢復鎖頭、道具、門片與支線紙本（消耗品補齊）" },
        { id: "e5", time: "會後", text: "記錄最常卡關的謎題與提示時機，更新回密室母庫檔案連結" }
      ]}
    ]
  }
};

const memStore = {};
function safeGet(k) { try { return window.localStorage.getItem(k); } catch (e) { return memStore[k] || null; } }
let _quotaWarnedAt = 0;
function debounce(fn, wait = 150) {
  let t = null;
  return function(...args) {
    if (t) clearTimeout(t);
    t = setTimeout(() => { t = null; fn.apply(this, args); }, wait);
  };
}
function updateStorageMeter() {
  const wrap = document.getElementById("sbStorageMeter");
  const txt = document.getElementById("sbStorageText");
  const fill = document.getElementById("sbStorageFill");
  if (!wrap || !txt || !fill || typeof getLocalStorageUsageKB !== "function") return;
  const kb = getLocalStorageUsageKB();
  const mb = kb / 1024;
  const maxMb = 5.0;
  const pct = Math.min(100, Math.max(2, (mb / maxMb) * 100));
  txt.textContent = mb.toFixed(2) + " / 5 MB";
  fill.style.width = pct.toFixed(1) + "%";
  wrap.classList.toggle("warn", pct >= 75 && pct < 90);
  wrap.classList.toggle("danger", pct >= 90);
}
const _debouncedStorageMeter = debounce(updateStorageMeter, 350);
const _debouncedPlanRender = debounce(() => {
  const active = document.activeElement;
  const isPlanSearch = active && active.id === "planSearchInput";
  const pos = isPlanSearch ? active.selectionStart : null;
  renderPlanView();
  if (isPlanSearch) {
    const el = document.getElementById("planSearchInput");
    if (el) { el.focus(); try { if (pos !== null) el.setSelectionRange(pos, pos); } catch (_) {} }
  }
}, 150);
const _debouncedVaultRender = debounce(() => {
  const active = document.activeElement;
  const isVS = active && active.id === "vaultSearchInput";
  const pos = isVS ? active.selectionStart : null;
  renderPropVault();
  if (isVS) {
    const el = document.getElementById("vaultSearchInput");
    if (el) { el.focus(); try { if (pos !== null) el.setSelectionRange(pos, pos); } catch (_) {} }
  }
}, 150);
const _debouncedCalRender = debounce(() => {
  const active = document.activeElement;
  const isCS = active && active.id === "calSearchInput";
  const pos = isCS ? active.selectionStart : null;
  renderAnnualCalendar();
  if (isCS) {
    const el = document.getElementById("calSearchInput");
    if (el) { el.focus(); try { if (pos !== null) el.setSelectionRange(pos, pos); } catch (_) {} }
  }
}, 150);
const _debouncedPickerRender = debounce(() => {
  if (typeof renderPickerList === "function") renderPickerList();
}, 120);

function safeSet(k, v) {
  try {
    window.localStorage.setItem(k, v);
    _debouncedStorageMeter();
  } catch (e) {
    memStore[k] = v;
    updateStorageMeter();
    const now = Date.now();
    if (now - _quotaWarnedAt > 8000) {
      _quotaWarnedAt = now;
      if (typeof showToast === "function") {
        showToast("瀏覽器儲存空間已滿（約 5MB 上限）！請立即點「同步／匯出」備份 JSON，或刪減圖片以免資料遺失。");
      }
    }
  }
}
if (typeof setTimeout === "function") setTimeout(() => { updateStorageMeter(); if (typeof syncSbBackupBadge === "function") syncSbBackupBadge(); }, 180);
// === v64 ARCHIVED OUTDOOR PROJECTS (2023-2026, 7 EVENTS / 125 STATIONS) & REAL WAREHOUSE VAULT ===
const ARCHIVED_OUTDOOR_PROJECTS = __ARCHIVED_OUTDOOR_JSON__;
const DEFAULT_PROP_VAULT_ITEMS = __DEFAULT_VAULT_JSON__;

// === v61 PWA OFFLINE SERVICE WORKER (http/https only, safe on file://) ===
if (typeof navigator !== "undefined" && "serviceWorker" in navigator && typeof location !== "undefined" && /^https?:$/.test(location.protocol)) {
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("./sw.js").catch(() => {});
  });
}

// === v60 BACKUP BADGE & PLAN UNDO STACK ===
const _planUndoStack = [];
const _PLAN_UNDO_MAX = 12;

function syncSbBackupBadge() {
  const badge = document.getElementById("sbBackupBadge");
  const txt = document.getElementById("sbBackupText");
  if (!badge || !txt) return;
  const edits = parseInt(safeGet("activity_edits_since_backup") || "0", 10) || 0;
  const lastIso = safeGet("activity_last_backup_at") || "";
  if (edits > 0) {
    badge.classList.add("dirty");
    txt.textContent = "未備份 " + edits + " 筆";
  } else {
    badge.classList.remove("dirty");
    if (lastIso) {
      const d = new Date(lastIso);
      const hm = isNaN(d.getTime()) ? "" : (String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0"));
      txt.textContent = hm ? ("已備份 " + hm) : "已備份";
    } else {
      txt.textContent = "尚未匯出備份";
    }
  }
}

function updatePlanUndoUI() {
  const btn = document.getElementById("btnPlanUndo");
  if (!btn) return;
  if (_planUndoStack.length > 0) {
    const top = _planUndoStack[_planUndoStack.length - 1];
    btn.classList.add("visible");
    btn.title = "復原：" + (top.label || "上一步變更") + " (⌘Z / Ctrl+Z)";
  } else {
    btn.classList.remove("visible");
  }
}

function pushPlanUndo(label) {
  try {
    const proj = typeof getActiveProject === "function" ? getActiveProject() : null;
    if (!proj || !Array.isArray(proj.items)) return;
    _planUndoStack.push({
      projectId: proj.id,
      label: label || "上一步變更",
      items: JSON.parse(JSON.stringify(proj.items))
    });
    if (_planUndoStack.length > _PLAN_UNDO_MAX) _planUndoStack.shift();
    updatePlanUndoUI();
  } catch (_) {}
}

function undoLastPlanChange() {
  if (!_planUndoStack.length) {
    if (typeof showToast === "function") showToast("目前沒有可復原的步驟");
    return;
  }
  const snap = _planUndoStack.pop();
  const target = (projects || []).find(p => p.id === snap.projectId) || getActiveProject();
  if (!target) { updatePlanUndoUI(); return; }
  target.items = snap.items;
  saveProjects();
  if (typeof updateCartBar === "function") updateCartBar();
  if (typeof renderGames === "function") renderGames();
  if (typeof renderPlanView === "function") renderPlanView();
  updatePlanUndoUI();
  if (typeof showToast === "function") showToast("已復原：" + (snap.label || "上一步變更"));
}

if (typeof document !== "undefined") {
  document.addEventListener("keydown", (e) => {
    if (!(e.metaKey || e.ctrlKey) || e.shiftKey || e.altKey) return;
    if (e.key.toLowerCase() !== "z") return;
    const tag = (document.activeElement && document.activeElement.tagName || "").toUpperCase();
    const isCE = document.activeElement && document.activeElement.isContentEditable;
    if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || isCE) return;
    if (_planUndoStack.length > 0) {
      e.preventDefault();
      undoLastPlanChange();
    }
  });
}
function getLocalStorageUsageKB() {
  try {
    let bytes = 0;
    for (let i = 0; i < window.localStorage.length; i++) {
      const k = window.localStorage.key(i) || "";
      const v = window.localStorage.getItem(k) || "";
      bytes += (k.length + v.length) * 2;
    }
    return Math.round(bytes / 1024);
  } catch (e) { return 0; }
}

let customGames = [];
let gameOverrides = {};
let projects = [];
let activeProjectId = "";
let opsChecked = {};
let activeOpsSet = "carnival";
let GAMES = [];
let eventFilter = "";
let quickFilter = "";
let selectedProp = "";
let currentSort = "id";

let _toastTimer = null;
let _toastUndoFn = null;
function triggerToastUndo() {
  if (typeof _toastUndoFn === "function") {
    const fn = _toastUndoFn;
    _toastUndoFn = null;
    if (_toastTimer) clearTimeout(_toastTimer);
    const el = document.getElementById("toast");
    if (el) el.classList.remove("show");
    fn();
  }
}
function showToast(msg, undoFn) {
  const el = document.getElementById("toast");
  if (!el) return;
  if (_toastTimer) clearTimeout(_toastTimer);
  _toastUndoFn = typeof undoFn === "function" ? undoFn : null;
  if (_toastUndoFn) {
    el.innerHTML = `<span>${esc(msg)}</span><button type="button" class="toast-undo-btn" onclick="triggerToastUndo()">復原 (5s)</button>`;
  } else {
    el.textContent = msg;
  }
  el.classList.add("show");
  _toastTimer = setTimeout(() => {
    el.classList.remove("show");
    _toastUndoFn = null;
  }, _toastUndoFn ? 5200 : 2400);
}
function copyText(text) {
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(() => showToast("已複製到剪貼簿，可直接貼到 LINE！")).catch(() => fallbackCopy(text));
  } else fallbackCopy(text);
}
function fallbackCopy(text) {
  const ta = document.createElement("textarea");
  ta.value = text; document.body.appendChild(ta); ta.select();
  try { document.execCommand("copy"); showToast("已複製到剪貼簿！"); } catch (e) { showToast("請手動複製"); }
  document.body.removeChild(ta);
}
function esc(s) {
  return String(s || "").replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"})[c]);
}
function parsePropTags(str) {
  if (!str || str.trim() === "無") return [];
  const raw = str.split(/[,，、]/).map(x => x.trim()).filter(Boolean);
  const out = [];
  raw.forEach(t => {
    const nt = PROP_NORM[t] || t;
    if (nt !== "無" && !out.includes(nt)) out.push(nt);
  });
  return out;
}
function extractUrl(text) {
  const m = /https?:\/\/[^\s)）]+/.exec(String(text || ""));
  return m ? m[0] : "";
}

// --- Cooldown Light Logic ---
function eventTagScore(tag) {
  const s = String(tag || "");
  const m = /(20\d{2})/.exec(s);
  if (m) {
    const yr = parseInt(m[1], 10);
    let sub = 0.5;
    if (s.includes("春")) sub = 0.1;
    else if (s.includes("夏")) sub = 0.2;
    else if (s.includes("秋")) sub = 0.3;
    else if (s.includes("冬")) sub = 0.4;
    else if (s.includes("新增")) sub = 0.9;
    return yr + sub;
  }
  if (s.includes("迪士尼") || s.includes("方塊")) return 2025.0;
  return 2027.0;
}
function latestEventScore(history) {
  const arr = history || [];
  if (!arr.length) return 2020.0;
  return Math.max(...arr.map(eventTagScore));
}
function getCooldown(history) {
  const sc = latestEventScore(history);
  if (sc < 2024.0) return { code: "green", label: "🟢 可復出", cls: "low" };
  if (sc < 2026.0) return { code: "yellow", label: "🟡 建議改編", cls: "mid" };
  return { code: "red", label: "🔴 近期用過", cls: "high" };
}

function defaultBigDayBudget() {
  return [
    { id: "bg1", item: "電影票", totalCost: 8520, totalQty: "30 張", jzc: "17 張", xz: "8 張", lk: "5 張", note: "一張284元" },
    { id: "bg2", item: "嗶嗶槌", totalCost: 150, totalQty: "1 支", jzc: "1 支", xz: "1 支", lk: "1 支", note: "" },
    { id: "bg3", item: "品客（小）", totalCost: 1600, totalQty: "2包", jzc: "", xz: "", lk: "x", note: "219元 / 8瓶" },
    { id: "bg4", item: "甜甜圈", totalCost: 1500, totalQty: "4 盒", jzc: "2 盒", xz: "1 盒", lk: "1 盒", note: "" }
  ];
}

function makeBlankBigDayDoc() {
  return {
    team: "阿拍小分隊",
    date: "",
    goal: "",
    vibe: "歡樂",
    activities: [
      { id: "act_1", label: "會前活動", content: "" },
      { id: "act_2", label: "會後-歡迎新朋友", content: "" },
      { id: "act_3", label: "會後-公佈得獎", content: "" },
      { id: "act_4", label: "會後-撒糖", content: "" }
    ],
    flow: "會前活動",
    budget: [{ id: "bg_" + Date.now(), item: "", totalCost: 0, totalQty: "", jzc: "", xz: "", lk: "", note: "" }],
    questionsToRaise: "",
    hostRule: "*主持人：跟台上這五位一樣的動作就可以保持站立(每兩題舞台上會少一個人)\n*每題想6-8秒。主持人要講清楚符合的程度 Ex:左右手要一樣、執行的情境一樣即可",
    demoQ: "(示範) ",
    mainQs: ["", "", "", "", ""],
    backupQs: ["", "", "", "", ""],
    postAward: "最後，比出一個預備敬拜的動作（主持人比著動作跑掉）*頒獎完"
  };
}

function defaultBigDay1226Doc() {
  return {
    team: "阿拍小分隊",
    date: "2026/12/26",
    goal: "創造聖誕節的歡樂氛圍，鼓勵大家邀請新朋友，一起度過快樂的聖誕節",
    vibe: "歡樂",
    activities: [
      { id: "act_1", label: "會前活動", content: "以平常不會遇到的情境題，讓台上的人發揮想像力，對比台下觀眾的臨場發揮，相同的可以繼續站著，不同的坐下，最後留下的獲得禮物。" },
      { id: "act_2", label: "會後-歡迎新朋友", content: "（*司會先補充報告>報告事項）\n• 今天第一次來的新朋友>招待送月刊\n• 12月來到我們當中的新朋友，邀請你起立，我們有小禮物要送給你（聖誕帥哥出來送棉花糖）" },
      { id: "act_3", label: "會後-公佈得獎", content: "為小組爭取零食的時間！po出一張聖誕節的照片，#自己的小組，會抽出兩位送整個小組禮物（12/26當週統計）青崇抽出\n• IG文案-姵瑱" },
      { id: "act_4", label: "會後-撒糖", content: "敬拜後（看歌曲適不適合）祝大家聖誕快樂撒棉花糖" }
    ],
    flow: "會前活動",
    budget: defaultBigDayBudget(),
    questionsToRaise: "",
    hostRule: "*主持人：跟台上這五位一樣的動作就可以保持站立(每兩題舞台上會少一個人)\n*每題想6-8秒。主持人要講清楚符合的程度 Ex:左右手要一樣、執行的情境一樣即可（都在拿麥克風）",
    demoQ: "(示範) 跟聖誕老公公一起送禮物時，聖誕老公公突然尿急，需要你來幫忙駕駛雪橇",
    mainQs: [
      "與聖誕老公公一起爬煙囪，不小心掉下樓",
      "聖誕老公公吃太好，太胖了卡在煙囪，你會怎麼幫助他？（下去一位，剩五位）",
      "如果你是聖誕樹頂端的星星，請展現你最閃耀的姿勢",
      "抓到爸爸媽媽在聖誕樹下放禮物，原來不是聖誕老公公，你會有什麼反應（多）（下去一位，剩四位）",
      "去新北歡樂耶誕城，聽演唱會但發現人太多擠不進去的反應（多）",
      "聖誕節大家拍合照，你會怎麼比動作？（下去一位，剩三位）",
      "小組聖誕餐會你在幹嘛(比動作)？*只要做同一件事，些微不同沒關係",
      "你是馬廄裡的馬，看到耶穌出生在你的馬槽裡......你的表情是？（下去一位，剩二位）",
      "新朋友找不到路，打電話給你，你會怎麼接這通電話？"
    ],
    backupQs: [
      "你是聖誕樹上的裝飾，你會是什麼樣子？",
      "你今年想收到的聖誕禮物是？",
      "你在吃一個美味的聖誕大餐（比出你在吃的東西）*要有時間想一下",
      "你收到了一個很意料之外的聖誕交換禮物？",
      "你為了聖誕餐會精心打扮，結果發現聖誕餐會是下週"
    ],
    postAward: "最後，比出一個預備敬拜的動作（主持人比著動作跑掉）*頒獎完"
  };
}

function makeBlankEscapeWorkbook() {
  return {
    driveUrl: "",
    decorLead: "",
    clues: [
      { id: "cl_1", owner: "", clue: "", s1: "", s2: "", s3: "", s4: "", s5: "", s6: "", s7: "", s8: "", letterClue: "", note: "" },
      { id: "cl_2", owner: "", clue: "", s1: "", s2: "", s3: "", s4: "", s5: "", s6: "", s7: "", s8: "", letterClue: "", note: "" },
      { id: "cl_3", owner: "", clue: "", s1: "", s2: "", s3: "", s4: "", s5: "", s6: "", s7: "", s8: "", letterClue: "", note: "" }
    ],
    profile: [
      { id: "pf_1", k: "姓名", v: "" },
      { id: "pf_2", k: "生日", v: "" },
      { id: "pf_3", k: "關鍵日期／背景", v: "" }
    ],
    answers: [
      { id: "an_1", q: "", a: "", n1: "", n2: "" },
      { id: "an_2", q: "", a: "", n1: "", n2: "" }
    ],
    propsList: [
      { id: "pr_1", owner: "", clue: "", role: "", s1: "", s2: "", s3: "", s4: "", s5: "", s6: "", total: "" }
    ],
    churchProps: "",
    borrowItems: [
      { id: "br_1", item: "", claim: "" }
    ],
    storyProps: "",
    scheduleTitle: "",
    day1Label: "Day 1",
    day1Rows: [
      { id: "d1_1", no: "1", time: "10:00-10:30", hostA: "", hostB: "", npc: "", ctrl: "", pax: "", note: "" }
    ],
    day1Note: "",
    day2Label: "Day 2",
    day2Rows: [
      { id: "d2_1", no: "1", time: "10:00-10:30", hostA: "", hostB: "", npc: "", ctrl: "", pax: "", note: "" }
    ],
    praise: [
      { id: "pz_1", type: "開場白", male: "", female: "" },
      { id: "pz_2", type: "讚美", male: "", female: "" },
      { id: "pz_3", type: "離場", male: "", female: "" }
    ],
    photoCards: [
      { id: "pc_1", win: "", lose: "" }
    ]
  };
}

function defaultEscape2019Workbook() {
  return {
    driveUrl: ESCAPE_2019_URL,
    decorLead: "惠伃",
    clues: [
      { id: "cl_1", owner: "苡瑄", clue: "第一次約會地點", s1: "找到情侶bingo圖表", s2: "找地上12張出遊照對照圖表", s3: "翻閱旅行書找出書中4個秘境", s4: "拿四個秘境圖對照牆上偶像劇劇照找出兩個與劇照相符偶像劇地點", s5: "找出時空膠囊發現瓶中(兩封信、一枝隱形筆)", s6: "用隱形筆燈照相片找出與信內容相符時間地點", s7: "", s8: "", letterClue: "秘境、偶像劇", note: "" },
      { id: "cl_2", owner: "樂祈", clue: "第100天紀念日", s1: "找到明信片(可以放在任何地方)", s2: "解讀明信片內容(內容為他們在一起五周年出遊的照片)", s3: "然後他們要在電腦找", s4: "找到日期 往後推算 100天紀念日", s5: "", s6: "", s7: "", s8: "", letterClue: "明信片線索 知道5周年 約會地點", note: "想一下 時間怎麼製造" },
      { id: "cl_3", owner: "丁丁", clue: "我們的歌", s1: "先破解平板密碼", s2: "在平板裡會發現一小段吉他譜的照片，是他為了女朋友學的", s3: "之後他們會翻彈指之間，發現裏頭有夾著一張謎題", s4: "把謎題解開發現是一個形狀", s5: "發現彈指之間某幾首歌也有相對應一模一樣的形狀", s6: "找到前面一小段的吉他譜，就會發現是某首歌", s7: "", s8: "", letterClue: "為了她學吉他", note: "" },
      { id: "cl_4", owner: "庭妍", clue: "最印象深刻的電影", s1: "找到手拿電影票的照片 (照片有毀損)", s2: "影城名字 附餐 照片日期 是線索", s3: "發現放電影票的盒子", s4: "對照前面的線索一一篩選找到相應的電影", s5: "", s6: "", s7: "", s8: "", letterClue: "是在什麼季節去看的印象深刻的電影", note: "" },
      { id: "cl_5", owner: "根廣", clue: "最愛的食物", s1: "電腦(需要密碼打開) 密碼提示:最愛的女角色/被封印的五卡牌/肥宅快樂水，可樂喉搭啦/XBOX標槍最高分", s2: "2次元女角海報後面 解出密碼前兩位數20", s3: "找到遊戲王卡冊 裡面的五張 黑暗大法師 用UV筆照正面 出現密碼三四位數", s4: "可樂 喝乾可樂後發現底部有 麥克筆寫上的密碼最後五六位數", s5: "進到XBOX裡面玩遊戲 找到標槍 發現最高分 密碼最後兩位數", s6: "筆電輸入帳號密碼 進到電腦裡面之後 在垃圾桶裡 找到\"逝去的回憶最美.zip\"檔 一樣需要密碼 密碼提示:小當家38話完成彗星炒飯那頁", s7: "找漫畫中華一番，小當家完成彗星炒飯那頁，頁數就是ZIP密碼", s8: "解壓縮ZIP看到裡面的照片，看到他們一張張放閃的食物合照 知道他們最愛的食物是什麼", letterClue: "資料夾", note: "密碼數字紀錄：20 / 87 / 36" }
    ],
    profile: [
      { id: "pf_1", k: "姓名", v: "宅宅" },
      { id: "pf_2", k: "生日", v: "1993" },
      { id: "pf_3", k: "與女友交往第一天", v: "2011-12-06" }
    ],
    answers: [
      { id: "an_1", q: "第一次約會地點", a: "石底煤礦", n1: "", n2: "" },
      { id: "an_2", q: "第100天", a: "2012-03-14", n1: "容錯±2天", n2: "大專無容錯" },
      { id: "an_3", q: "我們的歌", a: "說了再見", n1: "", n2: "" },
      { id: "an_4", q: "女友最愛吃的", a: "章魚燒", n1: "", n2: "" },
      { id: "an_5", q: "印象最深的電影", a: "你的名字", n1: "", n2: "" }
    ],
    propsList: [
      { id: "pr_1", owner: "苡瑄、若晴、舒舒", clue: "第一次約會地點", role: "", s1: "bingo圖", s2: "情侶出遊照*12", s3: "旅遊書＊4、標籤紙", s4: "偶像劇劇照*12", s5: "時空膠囊（玻璃瓶）、信＊2、隱形筆", s6: "", total: "bingo圖、情侶出遊照*12、旅遊書＊4、偶像劇劇照*12、時空膠囊（玻璃瓶）、信＊2、隱形筆" },
      { id: "pr_2", owner: "佑恩、均翰、樂祈", clue: "明信片 電腦線索", role: "", s1: "風景明信片", s2: "風景明信片的字 推測出5周年", s3: "藉由5周年知道 那天是交往第一天", s4: "去電腦上找 明信片相應地點，照片右下角有時間", s5: "往後推算100天 (給桌曆輔助)", s6: "", total: "風景明信片*1、電腦上的風景照 數張、桌曆*1" },
      { id: "pr_3", owner: "丁丁、惠伃、啟源", clue: "彈指之間其中一首歌", role: "", s1: "平板、謎題1", s2: "一小段吉他譜照片存在電腦裡", s3: "謎題2", s4: "彈指之間", s5: "", s6: "", total: "平板、謎題1、一小段吉他譜照片存在電腦裡、謎題2、彈指之間" },
      { id: "pr_4", owner: "庭妍、渝涵、采霓", clue: "最印象深刻的電影", role: "", s1: "桌墊、情侶照片*3、動漫圖片*3", s2: "", s3: "放電影票的盒子", s4: "電影票*50", s5: "", s6: "", total: "桌墊、情侶照片*3、動漫圖片*3、盒子、電影票*50" },
      { id: "pr_5", owner: "根廣、翊宏", clue: "最愛吃的食物", role: "", s1: "電腦", s2: "海報", s3: "遊戲王卡、遊戲王卡冊、UV筆", s4: "可樂、麥可筆", s5: "Xbox", s6: "漫畫", total: "筆電、電視/螢幕、XBOX(電視遊樂器)、遊戲王卡、遊戲王卡冊、UV筆、漫畫、可樂、麥可筆、無痕膠帶、海報" }
    ],
    churchProps: "屁墊*4(幼主)、筆筒*1、檯燈*1、衣架組(教會)、枕頭*2(上海)、牧師辦公室(書桌、櫃子)、零食堆",
    borrowItems: [
      { id: "br_1", item: "漫畫*80", claim: "根廣*5(漫畫3 小說2) 翊宏*20 丁*20" },
      { id: "br_2", item: "宅男衣服外套*10", claim: "翊宏*3" },
      { id: "br_3", item: "小玩偶or公仔*35", claim: "根廣*2 翊宏*3 舒舒兩桶" },
      { id: "br_4", item: "動漫海報 大*30小*30", claim: "根廣*5(A3)" },
      { id: "br_5", item: "動漫抱枕或周邊商品", claim: "舒舒海報兩張、拼圖*1、海賊王杯子*1" }
    ],
    storyProps: "劇情所需物品（負責人：佑恩）",
    scheduleTitle: "6/22(六)10:00-15:00/10組 ｜ 6/23(日)10:00-18:00/17場（每場30分鐘）",
    day1Label: "2019/6/22 (六)",
    day1Rows: [
      { id: "d1_1", no: "1", time: "10:00-10:30", hostA: "苡瑄/佑恩", hostB: "庭妍/渝涵", npc: "根廣", ctrl: "啟源", pax: "11", note: "" },
      { id: "d1_2", no: "2", time: "10:30-11:00", hostA: "苡瑄/佑恩", hostB: "庭妍/渝涵", npc: "根廣", ctrl: "啟源", pax: "10", note: "" },
      { id: "d1_3", no: "3", time: "11:00-11:30", hostA: "苡瑄/佑恩", hostB: "庭妍/渝涵", npc: "根廣", ctrl: "啟源", pax: "10", note: "" },
      { id: "d1_4", no: "4", time: "11:30-12:00", hostA: "苡瑄/佑恩", hostB: "庭妍/渝涵", npc: "根廣", ctrl: "啟源", pax: "12", note: "" },
      { id: "d1_5", no: "5", time: "12:00-12:30", hostA: "舒舒/啟源", hostB: "苡瑄/采霓", npc: "博岳", ctrl: "若晴", pax: "10", note: "" },
      { id: "d1_6", no: "6", time: "12:30-13:00", hostA: "舒舒/啟源", hostB: "苡瑄/采霓", npc: "博岳", ctrl: "若晴", pax: "8", note: "" },
      { id: "d1_7", no: "7", time: "13:00-13:30", hostA: "舒舒/啟源", hostB: "苡瑄/采霓", npc: "博岳", ctrl: "若晴", pax: "15", note: "" },
      { id: "d1_8", no: "8", time: "13:30-14:00", hostA: "博岳/均翰", hostB: "根廣/舒舒", npc: "佑恩", ctrl: "翊宏", pax: "9", note: "" },
      { id: "d1_9", no: "9", time: "14:00-14:30", hostA: "博岳/均翰", hostB: "根廣/舒舒", npc: "佑恩", ctrl: "翊宏", pax: "10", note: "" },
      { id: "d1_10", no: "10", time: "14:30-15:00", hostA: "博岳/均翰", hostB: "根廣/舒舒", npc: "佑恩", ctrl: "翊宏", pax: "10", note: "" },
      { id: "d1_11", no: "11", time: "15:00-15:30", hostA: "博岳/均翰", hostB: "根廣/舒舒", npc: "佑恩", ctrl: "翊宏", pax: "", note: "第11場如有需要才加開" }
    ],
    day1Note: "第11場如有需要才加開；黃色代表已預約",
    day2Label: "2019/6/23 (日)",
    day2Rows: [
      { id: "d2_1", no: "2", time: "10:00-10:30", hostA: "x", hostB: "樂祈/若晴", npc: "翊宏", ctrl: "惠伃", pax: "10", note: "" },
      { id: "d2_2", no: "3", time: "10:30-11:00", hostA: "x", hostB: "樂祈/若晴", npc: "翊宏", ctrl: "惠伃", pax: "7", note: "" },
      { id: "d2_3", no: "4", time: "11:00-11:30", hostA: "x", hostB: "樂祈/若晴", npc: "翊宏", ctrl: "惠伃", pax: "", note: "" },
      { id: "d2_4", no: "5", time: "11:30-12:00", hostA: "x", hostB: "樂祈/若晴", npc: "翊宏", ctrl: "惠伃", pax: "14", note: "" },
      { id: "d2_5", no: "6", time: "12:00-12:30", hostA: "x", hostB: "樂祈/若晴", npc: "翊宏", ctrl: "惠伃", pax: "", note: "" },
      { id: "d2_6", no: "7", time: "12:30-13:00", hostA: "x", hostB: "博岳/惠伃", npc: "啟源", ctrl: "庭妍", pax: "10", note: "董杯詠盈(不確定)" },
      { id: "d2_7", no: "8", time: "13:00-13:30", hostA: "采霓/樂祈", hostB: "博岳/惠伃", npc: "啟源", ctrl: "庭妍", pax: "11", note: "" },
      { id: "d2_8", no: "9", time: "13:30-14:00", hostA: "采霓/樂祈", hostB: "博岳/惠伃", npc: "啟源", ctrl: "庭妍", pax: "8", note: "" },
      { id: "d2_9", no: "10", time: "14:00-14:30", hostA: "采霓/樂祈", hostB: "博岳/惠伃", npc: "啟源", ctrl: "渝涵", pax: "8", note: "牧師(可再拉人數)" },
      { id: "d2_10", no: "11", time: "14:30-15:00", hostA: "采霓/樂祈", hostB: "苡瑄/若晴", npc: "均翰", ctrl: "渝涵", pax: "13", note: "" },
      { id: "d2_11", no: "12", time: "15:00-15:30", hostA: "根廣/翊宏", hostB: "苡瑄/若晴", npc: "均翰", ctrl: "渝涵", pax: "13", note: "" },
      { id: "d2_12", no: "13", time: "15:30-16:00", hostA: "根廣/翊宏", hostB: "苡瑄/若晴", npc: "均翰", ctrl: "樂祈", pax: "10", note: "" },
      { id: "d2_13", no: "14", time: "16:00-16:30", hostA: "根廣/翊宏", hostB: "苡瑄/若晴", npc: "均翰", ctrl: "樂祈", pax: "5", note: "" },
      { id: "d2_14", no: "15", time: "16:30-17:00", hostA: "庭妍/均翰", hostB: "啟源/渝涵", npc: "樂祈", ctrl: "采霓", pax: "10", note: "" },
      { id: "d2_15", no: "16", time: "17:00-17:30", hostA: "庭妍/均翰", hostB: "啟源/渝涵", npc: "樂祈", ctrl: "采霓", pax: "10", note: "" },
      { id: "d2_16", no: "17", time: "17:30-18:00", hostA: "庭妍/均翰", hostB: "啟源/渝涵", npc: "樂祈", ctrl: "采霓", pax: "10", note: "華華(可再拉人)" }
    ],
    praise: [
      { id: "pz_1", type: "開場白", male: "1.什麼!?哪來的光?怎麼有道迷人的光照耀進來了?", female: "1.怎麼這個群組魅力值突然上升這麼多，是有天女下凡了嗎？" },
      { id: "pz_2", type: "開場白", male: "2.是梁朝偉!不對!是金成五進來了嗎?怎麼有股帥氣飄進來了～", female: "2.突然感受到一股迷人的魅力，原來是女神進來了!!" },
      { id: "pz_3", type: "開場白", male: "3.我今天不知道為什麼渾身不對勁,怪不舒服的,原來我是在等帥哥你啊! 帥哥一進來你的帥氣就治癒了我!", female: "3.哇小姐姐的頭像真美,名子也好好聽" },
      { id: "pz_4", type: "開場白", male: "4.等一下,有點不對勁,這個群組的顏值怎麼瞬間爆表了?! (對方稱呼)原來是你進來了! 稍微壓抑一下你的帥氣好嗎!我這裡都要受不了了!", female: "4.哇！有美女進來了！！顔値簡直突破天際阿！" },
      { id: "pz_5", type: "離場", male: "1.美好的時光總是過的特別快，男神掰掰。", female: "1.是時候跟我的女神說再見了，如果能再次相會，希望是下一秒QQ" },
      { id: "pz_6", type: "離場", male: "2.可惡，假如時間能停止在這一瞬間就好了，有緣再見了～!", female: "2.最不想面對的事，就是跟美麗的事物道別，我永遠都會記得這短暫美好的時光的!" },
      { id: "pz_7", type: "離場", male: "3.假如時光倒流，我能做甚麼? 和你要FB 在加LINE...能和你聊天真是我的榮幸，再見了小哥哥...", female: "3.曾經有一份真誠的愛擺在我的面前...儘管心如刀割，我仍然必須要和小姐姐說再見了..." },
      { id: "pz_8", type: "離場", male: "4.我怕我沒有機會‧跟你說一聲再見...這幾分鐘在我心中永遠都不會抹去", female: "4.但願我有約書亞的恩膏，可以禱告使日頭停留，月亮止住，讓我還有更多時間和妳聊聊天" },
      { id: "pz_9", type: "讚美", male: "1.假如帥氣滿分是10分，你大概可以拿99分。", female: "1.有種幸福，就是靜靜的看著美麗的事物，而我希望能一直看著你!" },
      { id: "pz_10", type: "讚美", male: "2.金城五也沒你一半帥啊~", female: "2.如果有什麼人能像妳一樣漂亮，那....喔 不!沒有人比妳還漂亮。" },
      { id: "pz_11", type: "讚美", male: "3.原來世界上還有這種超能力，超帥的吸引力!", female: "3.不知道為什麼，世界上有70幾億人，但唯有妳是最出眾又充滿吸引力的。" },
      { id: "pz_12", type: "讚美", male: "4.竟然能帥到讓我心臟怦然心動，真的是我有生以來第一次!", female: "4.看到妳之後，其他女生看起來就像是草，而妳是那盛開的牡丹花。" },
      { id: "pz_13", type: "讚美", male: "5.你真的是帥到我無法呼吸!", female: "5.美麗的最高標準，除了妳，無人能及!" },
      { id: "pz_14", type: "讚美", male: "6.其實我今天有點頭昏腦脹渾身不舒服,但是你的帥氣逼人穿透我五臟六腑,通體舒暢,看到你全身的不舒服頓時就好了!!!", female: "6.美這個字在你面前失去了意義,因為你的存在就是最好的詮釋,原來就是妳美的實底" },
      { id: "pz_15", type: "讚美", male: "7.你不稍微克制一下你的帥氣,我這邊都要忍不住尖叫了!", female: "7.如此冰心玉潔美如天仙的美女我從來沒有看過，仙氣逼人阿！" },
      { id: "pz_16", type: "讚美", male: "8.你的帥氣太強，壓的我喘不過氣來了", female: "8.看到妳，我瞬間懂了什麼叫作沙崙的玫瑰，谷中的百合花" },
      { id: "pz_17", type: "讚美", male: "9.帥到極致、令人震撼大概就是這種感覺", female: "9.才德的婦人誰能得著呢？她的價值遠勝過珍珠，小姐姐妳結婚了嗎？誰娶到妳誰賺到" },
      { id: "pz_18", type: "讚美", male: "10.怎麼會有這麼完美的人?!能和您搭上幾句話，老衲這輩子值了!", female: "10.從剛才和妳的談吐就發現，才德的女子很多，唯獨你超過一切！不只人美，心也美！" }
    ],
    photoCards: [
      { id: "pc_1", win: "只能說666", lose: "成事不足，敗事有餘" },
      { id: "pc_2", win: "獻上你的膝蓋", lose: "我來湊人數的QQ" },
      { id: "pc_3", win: "Wow～很棒嘛！", lose: "明年會更好" },
      { id: "pc_4", win: "I’m king of the 密室逃脫！", lose: "線索宅哪裡，我找不到呀" },
      { id: "pc_5", win: "我媽生的好！", lose: "修煉愛情太辛酸" },
      { id: "pc_6", win: "還有更難的嗎？", lose: "我是超強花瓶" },
      { id: "pc_7", win: "名偵探4ni?", lose: "87分不能再高" },
      { id: "pc_8", win: "也不過如此嘛！", lose: "拖油瓶一枚" },
      { id: "pc_9", win: "我有上帝賜給我的智慧和能力", lose: "我不會 我放棄" },
      { id: "pc_10", win: "我的字典沒有輸這個字", lose: "成功失智" },
      { id: "pc_11", win: "我聰明我驕傲", lose: "我愛讀百科全輸" },
      { id: "pc_12", win: "So Easy ～", lose: "我只是來扯後腿der" }
    ]
  };
}

function defaultProjects() {
  return [
    { id: "proj_hooray",          eventType: "hooray",          name: "HOORAY",     archiveDate: "", eventDate: "", theme: "尚未命名主題", eventTag: "", venue: "營地大草地", items: [] },
    { id: "proj_spring_carnival", eventType: "spring_carnival", name: "春日嘉年華", archiveDate: "", eventDate: "", theme: "尚未命名主題", eventTag: "", venue: "音樂公園",         items: [] },
    { id: "proj_autumn_carnival", eventType: "autumn_carnival", name: "秋日嘉年華", archiveDate: "", eventDate: "", theme: "尚未命名主題", eventTag: "", venue: "音樂公園",         items: [] },
    {
      id: "proj_bigday_20261226", eventType: "bigday",
      name: "BIG DAY", archiveDate: "", eventDate: "2026/12/26",
      theme: "聖誕Big day", eventTag: "BIG DAY", venue: "江子翠／新莊／林口",
      bdDoc: defaultBigDay1226Doc(),
      items: []
    },
    {"id": "proj_bigday_2024_pigeon", "eventType": "bigday", "name": "金鴿獎", "archiveDate": "", "eventDate": "2024/05/18", "theme": "2024 金鴿獎頒獎典禮", "eventTag": "2024金鴿獎", "venue": "教會主會堂（含轉播至新莊）", "lead": "苡瑄 Sherry", "bdDoc": {"team": "苡瑄 Sherry、廣哥（特派員）、元仔（主持一）、絮安（主持二）", "date": "2024/05/18 3:45 準時開始", "goal": "讓大家期待並帶著興奮的心情迎接 Hooray！", "vibe": "正式頒獎典禮感、熱血造勢、歡樂互動（當天著正式服裝）", "sections": [{"label": "進場＆開場轉播", "body": "• CAM 轉播小組員進場畫面\n• 小特派員歡迎大家跟鏡頭互動、就坐、問一些 Hooray 有關的問題\n• **燈閃三下** → **開始轉播至新莊**\n• 金鴿獎片頭 → 牧師前導影片（2分鐘：牧師聲音配歷年 Hooray 畫面，介紹 Hooray 異象）"}, {"label": "2023 入圍者頒獎", "body": "• 01. 最經典活動獎：吃西瓜、搶麥賽、隨機舞蹈、分貝大挑戰、【十週年獻詩（得獎）】\n• 02. 最佳敬業遊戲角色獎：【皮老闆（得獎）】、柯南、奇異博士、甘道夫、黑魔女\n• —各團隊唱名（PPT放團隊照片）—\n• 03. 最佳瘋狂敬拜獎（小編宣傳Reels，每首10秒Highlight）：1.我受造是祢美好旨意、2.耶穌我全心向祢呼求、【3.What I See（得獎）】、4.Dance、5.Take it all"}, {"label": "聚會流程", "body": "• 3:30 會眾進場－特派員一邊播報\n• 3:42 特派員提醒會眾頒獎典禮再三分鐘後開始\n• 3:45 燈閃三下\n• 3:45–4:00 金鴿獎頒獎典禮\n• **聚會**\n• 5:18 補充報告事項＋報告事項影片\n• 5:21 特派出場邀請大家一起報 Hooray"}, {"label": "分工與雲端檔案", "body": "• 特派員：廣哥｜主持一：元仔（購買信封袋）｜主持二：絮安（*當天著正式服裝）\n• 照片雲端資料夾：https://drive.google.com/drive/folders/1mkbEWUVw9SY1eu-w_TtC6XYaAb-fZmN9?usp=sharing\n• 入圍台詞雲端試算表：https://docs.google.com/spreadsheets/d/1mSkd8FyYzo-tVql11Xpp83ntHc7FMUETMI9OGiGtjsU/edit?usp=sharing"}], "flowSummary": "3:30 進場播報 → 3:45 燈閃三下＆金鴿獎頒獎 → 5:18 補充報告 → 5:21 特派邀報 Hooray", "budget": [], "questionsNote": "各獎項入圍名單與得獎名單（入圍台詞 1–2 句打在雲端試算表）", "hostRule": "頒獎典禮串場：特派員進場互動 → 燈閃三下轉播新莊 → 依序頒發三項大獎", "demoQ": "牧師前導影片（2分鐘）：Hooray 異象介紹＋歷年畫面", "questions": ["01. 最經典活動獎：吃西瓜、搶麥賽、隨機舞蹈、分貝大挑戰、十週年獻詩（得獎）", "02. 最佳敬業遊戲角色獎：皮老闆（得獎）、柯南、奇異博士、甘道夫、黑魔女", "03. 最佳瘋狂敬拜獎：1.我受造是祢美好旨意、2.耶穌我全心向祢呼求、3.What I See（得獎）、4.Dance、5.Take it all"], "backupQs": [], "afterAward": "5:18 補充報告事項＋報告事項影片 → 5:21 小特派員出場邀請大家趕快報名 Hooray！"}, "items": []},
    {
      id: "proj_escape_main", eventType: "escape",
      name: "密室逃脫總檔案（破譯）", archiveDate: "2025-06-14", eventDate: "2025/06/14",
      theme: "破譯（齊譯國 vs 欸勒密）", eventTag: "2025破譯", venue: "教會教室（破譯室）",
      escSheets: JSON.parse(JSON.stringify(ESCAPE_2025_SHEETS)),
      driveUrl: ESCAPE_2025_URL,
      items: []
    }
  ];
}

function getActiveProject() {
  if (!projects.length) projects = defaultProjects();
  let hubProjs = getHubProjects(activeHub);
  if (!hubProjs.length) {
    const et = activeHub === "bigday" ? "bigday" : (activeHub === "escape" ? "escape" : "carnival");
    const ev = EVENT_TYPES[et];
    const np = {
      id: "proj_" + activeHub + "_" + Date.now(),
      eventType: et,
      name: "2027｜" + ev.short + " 企劃",
      theme: ev.short,
      eventTag: "2027" + ev.short,
      venue: ev.venueDef,
      items: [1,2,3].map(n => makeBlankPlanItem({eventType: et, venue: ev.venueDef}, n))
    };
    projects.push(np);
    hubProjs = [np];
  }
  let p = hubProjs.find(x => x.id === activeProjectId);
  if (!p) {
    p = hubProjs[0];
    activeProjectId = p.id;
  }
  if (!p.eventType) p.eventType = "carnival";
  return p;
}
function markWorkspaceEdited() {
  const n = (parseInt(safeGet("activity_edits_since_backup") || "0", 10) || 0) + 1;
  safeSet("activity_edits_since_backup", String(n));
  updateBackupReminderUI();
}
function updateBackupReminderUI() {
  if (typeof syncSbBackupBadge === "function") syncSbBackupBadge();
  const edits = parseInt(safeGet("activity_edits_since_backup") || "0", 10) || 0;
  const lastAt = safeGet("activity_last_backup_at") || "";
  const days = lastAt ? Math.floor((Date.now() - new Date(lastAt).getTime()) / 86400000) : 0;
  const needs = edits >= 10 || (edits > 0 && days >= 7);
  const btn = document.querySelector(".hdr-btn-sync");
  if (!btn) return;
  let dot = btn.querySelector(".backup-dot");
  if (needs && !dot) {
    dot = document.createElement("span");
    dot.className = "backup-dot";
    dot.title = `已有 ${edits} 筆修改尚未備份`;
    btn.appendChild(dot);
  } else if (!needs && dot) {
    dot.remove();
  }
}
function saveProjects() {
  safeSet("activity_projects_v10", JSON.stringify(projects));
  safeSet("activity_active_project_v10", activeProjectId);
  markWorkspaceEdited();
}
function saveCustomGames() { safeSet("activity_custom_games", JSON.stringify(customGames)); }
function saveOverrides() { safeSet("activity_game_overrides", JSON.stringify(gameOverrides)); }

function rebuildGames() {
  const mergedBase = BASE_GAMES.map(g => Object.assign({}, g, gameOverrides[g.id] || {}, { hub: "outdoor", eventTypes: ["carnival", "hooray"] }))
    .concat(BASE_BIGDAY_GAMES.map(g => Object.assign({}, g, gameOverrides[g.id] || {}, { hub: "bigday", eventTypes: ["bigday"] })))
    .concat(BASE_ESCAPE_GAMES.map(g => Object.assign({}, g, gameOverrides[g.id] || {}, { hub: "escape", eventTypes: ["escape"] })));
  GAMES = mergedBase.concat(customGames.map(g => Object.assign({ hub: getHubOfGame(g), eventTypes: ["carnival", "hooray"] }, g, { isCustom: true })));
  const hm = HUB_META[activeHub] || HUB_META.outdoor;
  const hubCount = getHubGames(activeHub).length;
  document.getElementById("headerStats").textContent = `${hm.label}・母庫 ${hubCount} 筆`;
  renderTopProps();
  renderPropMatrix();
  updateCartBar();
  renderGames();
  if (document.getElementById("viewPlan").style.display !== "none") renderPlanView();
}

function getNextGameId(hub) {
  const h = hub || activeHub;
  const prefix = (HUB_META[h] || HUB_META.outdoor).idPrefix;
  const re = new RegExp("^" + prefix + "(\\d+)$", "i");
  let maxNum = 0;
  GAMES.forEach(g => {
    const m = re.exec(g.id || "");
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  });
  return prefix + String(maxNum + 1).padStart(3, "0");
}

function getPropStats() {
  const map = {};
  GAMES.forEach(g => {
    (g.propTags || []).forEach(p => {
      if (!map[p]) map[p] = [];
      map[p].push(g);
    });
  });
  return Object.entries(map).sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0], "zh-Hant"));
}

function switchTab(tab) {
  ["games", "plan", "props", "ops", "calendar", "meetings", "archives"].forEach(t => {
    const viewId = "view" + t.charAt(0).toUpperCase() + t.slice(1);
    const tabId = "tab" + t.charAt(0).toUpperCase() + t.slice(1);
    document.getElementById(viewId).style.display = tab === t ? "block" : "none";
    const _tb = document.getElementById(tabId); if (_tb) _tb.classList.toggle("active", tab === t);
  });
  document.body.classList.toggle("wide-sheet", tab === "plan" && planViewMode === "sheet");
  if (tab === "plan") renderPlanView();
  if (tab === "ops") renderOpsChecklist();
  window.scrollTo({ top: 0, behavior: "smooth" });

  const _cb = document.querySelector(".cart-bar"); if (_cb) _cb.style.display = (tab === "games" && (activeHub === "outdoor" || activeHub === "bigday" || activeHub === "escape")) ? "flex" : "none";
}

function onPrimaryAddClick() {
  if (activeHub === "props") { addVaultPropRow(); return; }
  if (activeHub === "calendar") { addCalendarEvent(); return; }
  if (activeHub === "meetings") { addArchiveMeetingRecord(); return; }
  if (activeHub === "archives") { openArchiveImportModal(); return; }
  openGameForm();
}

const HUB_ART = __HUB_ART_JSON__;
const HUB_BANNER_COPY = {
  outdoor:  { title: "Change Life Church｜嘉年華 & HOORAY 活動資料庫", badge: "三階段審核流程", sub: "從事前關卡發想、審核定案配關主到會議記錄一站整合，輸入關鍵字即時推薦類似遊戲！" },
  bigday:   { title: "Change Life Church｜BIG DAY 企劃與節目手冊", badge: "原格式企劃書", sub: "完整保留 BIG DAY 原汁原味企劃格式，標題與歸檔日期皆可自由輸入調整並依日期自動排序。" },
  escape:   { title: "Change Life Church｜密室逃脫歷屆檔案室", badge: "多工作表原檔", sub: "100% 保留歷屆密室原分頁與線索道具邏輯，每個分頁皆可「⬆️ 收入密室母庫」（附再次確認視窗）。" },
  props:    { title: "Change Life Church｜活動組獨立道具倉庫", badge: "實體常備器材", sub: "專收會重複使用的實體道具（不含一次性紙卡），盤點完成後隨時匯入 Excel / CSV！" },
  calendar: { title: "Change Life Church｜全年度行事曆 & 負責人總表", badge: "1–12 月總覽", sub: "一覽全年度四大活動排程與總召／副召／節目／道具窗口，新專案也能自動同步加入行事曆！" },
  meetings: { title: "Change Life Church｜活動組會議記錄總庫", badge: "跨活動自動同步", sub: "集中保存嘉年華、HOORAY、BIG DAY、密室逃脫與組務例會紀錄；專案內寫的會議記錄與散會功課都會自動歸檔於此！" },
  archives: { title: "Change Life Church｜歷屆活動檔案庫（2017–2026）", badge: "歷屆實戰存檔", sub: "收錄歷屆 HOORAY、春秋嘉年華、BIG DAY 與密室逃脫檔案與原檔來源連結，支援跨屆搜尋、補充匯入整合與複製進當年度企劃。" }
};

function dismissHubArtBanner() {
  const el = document.getElementById("hubArtBanner");
  if (el) el.classList.add("hidden");
  safeSet("activity_hide_art_banner", "1");
}

function updateHubArtwork(hub) {
  const uri = HUB_ART[hub] || HUB_ART.outdoor;
  const img = document.getElementById("hubMascotImg");
  if (img && uri) img.src = uri;
  const thumb = document.getElementById("hubArtThumb");
  if (thumb && uri) thumb.src = uri;
  const copy = HUB_BANNER_COPY[hub] || HUB_BANNER_COPY.outdoor;
  const t = document.getElementById("hubArtTitle"); if (t) t.textContent = copy.title;
  const b = document.getElementById("hubArtBadge"); if (b) b.textContent = copy.badge;
  const s = document.getElementById("hubArtSub");   if (s) s.textContent = copy.sub;
  const ban = document.getElementById("hubArtBanner");
  if (ban && safeGet("activity_hide_art_banner") === "1") ban.classList.add("hidden");
}

let isReadOnlyMode = false;
function applyReadOnlyUI(locked) {
  isReadOnlyMode = !!locked;
  document.body.classList.toggle("readonly-mode", isReadOnlyMode);
  const btn = document.getElementById("btnToggleReadOnly");
  const lbl = document.getElementById("roBtnLabel");
  const ico = document.getElementById("roBtnIcon");
  if (btn) btn.classList.toggle("ro-locked", isReadOnlyMode);
  if (lbl) lbl.textContent = isReadOnlyMode ? "瀏覽鎖定" : "編輯中";
  if (ico) {
    ico.innerHTML = isReadOnlyMode
      ? '<rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/>'
      : '<rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 9.9-1"/>';
  }
}
function toggleReadOnlyMode() {
  const next = !isReadOnlyMode;
  safeSet("activity_readonly_mode", next ? "1" : "0");
  applyReadOnlyUI(next);
  showToast(next ? "已開啟「瀏覽鎖定模式」（防誤觸鍵盤與誤刪）" : "已切回「編輯模式」");
}
let _uiDlgResolve = null;
let _uiDlgMode = "confirm";
function resolveUiDialog(val) {
  const bd = document.getElementById("uiDialogBackdrop");
  if (bd) bd.classList.remove("open");
  const fn = _uiDlgResolve;
  _uiDlgResolve = null;
  if (fn) fn(val);
}
function confirmUiDialog() {
  if (_uiDlgMode === "prompt") {
    const inp = document.getElementById("uiDlgInput");
    resolveUiDialog(inp ? inp.value : "");
  } else {
    resolveUiDialog(true);
  }
}
function uiConfirm(message, opts = {}) {
  return new Promise(resolve => {
    _uiDlgResolve = v => resolve(Boolean(v));
    _uiDlgMode = "confirm";
    const isDanger = opts.danger !== false && /刪除|清空|覆蓋|恢復/.test(message);
    const titleEl = document.getElementById("uiDlgTitle");
    const msgEl = document.getElementById("uiDlgMsg");
    const inp = document.getElementById("uiDlgInput");
    const ico = document.getElementById("uiDlgIcon");
    const okBtn = document.getElementById("uiDlgOk");
    const bd = document.getElementById("uiDialogBackdrop");
    if (titleEl) titleEl.textContent = opts.title || (isDanger ? "確認操作" : "請確認");
    if (msgEl) msgEl.textContent = message;
    if (inp) inp.style.display = "none";
    if (ico) {
      ico.className = "ui-dlg-icon" + (isDanger ? " danger" : "");
      ico.innerHTML = isDanger
        ? '<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>'
        : '<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="16" x2="12" y2="12"/><line x1="12" y1="8" x2="12.01" y2="8"/></svg>';
    }
    if (okBtn) {
      okBtn.className = "ui-dlg-btn " + (isDanger ? "danger" : "primary");
      okBtn.textContent = opts.okText || (isDanger ? "確定執行" : "確定");
    }
    if (bd) bd.classList.add("open");
    setTimeout(() => { if (okBtn) okBtn.focus(); }, 20);
  });
}
function uiPrompt(message, defaultVal = "", opts = {}) {
  return new Promise(resolve => {
    _uiDlgResolve = resolve;
    _uiDlgMode = "prompt";
    const titleEl = document.getElementById("uiDlgTitle");
    const msgEl = document.getElementById("uiDlgMsg");
    const inp = document.getElementById("uiDlgInput");
    const ico = document.getElementById("uiDlgIcon");
    const okBtn = document.getElementById("uiDlgOk");
    const bd = document.getElementById("uiDialogBackdrop");
    if (titleEl) titleEl.textContent = opts.title || "輸入內容";
    if (msgEl) msgEl.textContent = message;
    if (ico) {
      ico.className = "ui-dlg-icon";
      ico.innerHTML = '<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"/></svg>';
    }
    if (okBtn) {
      okBtn.className = "ui-dlg-btn primary";
      okBtn.textContent = opts.okText || "確定";
    }
    if (inp) {
      inp.style.display = "block";
      inp.value = defaultVal == null ? "" : String(defaultVal);
      inp.placeholder = opts.placeholder || "";
    }
    if (bd) bd.classList.add("open");
    setTimeout(() => { if (inp) { inp.focus(); inp.select(); } }, 20);
  });
}
function switchHub(hub) {
  activeHub = hub;
  safeSet("activity_active_hub", hub);
  document.body.dataset.hub = hub;
  updateHubArtwork(hub);
  document.querySelectorAll("#hubBar .hub-pill").forEach(b => b.classList.toggle("active", b.dataset.hub === hub));
  document.querySelectorAll("#mobileBottomNav .mbn-btn").forEach(b => b.classList.toggle("active", b.dataset.mbn === hub));
  if (typeof renderCountdownAlertBar === "function") renderCountdownAlertBar();
  const hm = HUB_META[hub] || HUB_META.outdoor;
  const h1 = document.querySelector(".header-title-wrap h1");
  if (h1) h1.textContent = "活動組資料庫";
  const addBtn = document.querySelector(".hdr-btn-add");
  if (addBtn) addBtn.textContent = hm.addBtn;
  const tabsEl = document.querySelector(".tabs");
  const cartBar = document.querySelector(".cart-bar");

  if (hub === "props") {
    if (tabsEl) tabsEl.style.display = "none";
    if (cartBar) cartBar.style.display = "none";
    const statsEl = document.getElementById("headerStats");
    if (statsEl) statsEl.textContent = `獨立道具庫 ${propVault.length} 項`;
    switchTab("props");
    renderPropVault();
    return;
  }
  if (hub === "calendar") {
    if (tabsEl) tabsEl.style.display = "none";
    if (cartBar) cartBar.style.display = "none";
    const statsEl = document.getElementById("headerStats");
    if (statsEl) statsEl.textContent = `${calYear} 年度共 ${calendarEvents.filter(e => String(e.year) === String(calYear)).length} 場活動`;
    switchTab("calendar");
    renderAnnualCalendar();
    return;
  }
  if (hub === "meetings") {
    if (tabsEl) tabsEl.style.display = "none";
    if (cartBar) cartBar.style.display = "none";
    const statsEl = document.getElementById("headerStats");
    if (statsEl) statsEl.textContent = `會議記錄 ${meetingArchive.length} 篇`;
    switchTab("meetings");
    renderMeetingsArchive();
    return;
  }
  if (hub === "archives") {
    if (tabsEl) tabsEl.style.display = "none";
    if (cartBar) cartBar.style.display = "none";
    const allArc = getAllArchivedEvents();
    const totalSt = allArc.reduce((acc, ev) => acc + (ev.items ? ev.items.length : 0), 0);
    const statsEl = document.getElementById("headerStats");
    if (statsEl) statsEl.textContent = `歷屆 ${allArc.length} 屆・共 ${totalSt} 關`;
    switchTab("archives");
    renderArchivesHub();
    return;
  }

  if (tabsEl) tabsEl.style.display = "flex";
  if (cartBar) cartBar.style.display = "";
  const tG = document.getElementById("tabGames");
  if (tG) tG.textContent = hm.tabGames;
  const tP = document.getElementById("tabPlan");
  if (tP) tP.textContent = hm.tabPlan;
  const tO = document.getElementById("tabOps");
  if (tO) tO.textContent = hm.tabOps;
  const tPr = document.getElementById("tabProps");
  if (tPr) tPr.style.display = "none";

  const isOut = hub === "outdoor";
  const ps = document.getElementById("pillarStrip");
  if (ps) ps.style.display = isOut ? "" : "none";
  const qc = document.getElementById("quickChips");
  if (qc) qc.style.display = isOut ? "" : "none";
  const sb = document.querySelector(".sort-bar");
  if (sb) sb.style.display = isOut ? "" : "none";
  const advBtn = document.getElementById("advToggleBtn");
  if (advBtn) advBtn.style.display = isOut ? "" : "none";
  const advP = document.getElementById("advPanel");
  if (advP && !isOut) advP.classList.remove("open");
  const hc = document.getElementById("hubCatChips");
  if (hc) {
    hc.style.display = isOut ? "none" : "flex";
    hubCatFilter = "";
    renderHubCatChips();
  }

  const hubProjs = getHubProjects(hub);
  if (hubProjs.length) activeProjectId = hubProjs[0].id;
  activeOpsSet = hm.opsSet;
  eventFilter = "";
  quickFilter = "";
  selectedProp = "";
  if (document.getElementById("searchInput")) document.getElementById("searchInput").value = "";
  closeSmartDropdown();

  switchTab("plan");
  rebuildGames();
  if (document.getElementById("viewPlan").style.display !== "none") renderPlanView();
  if (document.getElementById("viewOps").style.display !== "none") renderOpsChecklist();
  if (activeOutdoorStage === "ops") renderPlanView();
}

function renderHubCatChips() {
  const hc = document.getElementById("hubCatChips");
  if (!hc) return;
  const hm = HUB_META[activeHub] || HUB_META.outdoor;
  hc.innerHTML = `<button class="chip ${hubCatFilter === "" ? "active" : ""}" onclick="hubCatFilter='';renderHubCatChips();renderGames();">全部類型</button>` +
    hm.cats.map(c => `<button class="chip ${hubCatFilter === c ? "active" : ""}" onclick="hubCatFilter='${esc(c)}';renderHubCatChips();renderGames();">${esc(c)}</button>`).join("");
}

function setEventFilter(ev) {
  eventFilter = ev;
  document.querySelectorAll("#pillarStrip .pillar-btn").forEach(b => b.classList.toggle("active", b.dataset.ev === eventFilter));
  renderGames();
}

function toggleAdv() {
  const p = document.getElementById("advPanel");
  const b = document.getElementById("advToggleBtn");
  p.classList.toggle("open");
  b.classList.toggle("active", p.classList.contains("open"));
}

function toggleQuick(q) {
  quickFilter = quickFilter === q ? "" : q;
  document.querySelectorAll("#quickChips .chip").forEach(c => c.classList.toggle("active", c.dataset.q === quickFilter));
  renderGames();
}

function onSortChange() {
  currentSort = document.getElementById("sortSelect").value;
  safeSet("activity_game_sort", currentSort);
  document.getElementById("sortHint").textContent = SORT_HINTS[currentSort] || "";
  renderGames();
}

function selectPropFilter(p) {
  selectedProp = selectedProp === p ? "" : p;
  renderTopProps();
  switchTab("games");
  renderGames();
}

function resetFilters() {
  document.getElementById("searchInput").value = "";
  ["fCat", "fMech", "fCool", "fMode", "fWater", "fPrep"].forEach(id => document.getElementById(id).value = "");
  eventFilter = "";
  quickFilter = "";
  selectedProp = "";
  document.querySelectorAll("#pillarStrip .pillar-btn").forEach(b => b.classList.toggle("active", b.dataset.ev === ""));
  document.querySelectorAll("#quickChips .chip").forEach(c => c.classList.remove("active"));
  renderTopProps();
  renderGames();
}

function updateCartBar() {
  const proj = getActiveProject();
  const evMeta = EVENT_TYPES[proj.eventType] || EVENT_TYPES.carnival;
  const items = proj.items || [];
  const totalHosts = items.reduce((s, x) => s + (parseInt(x.hosts, 10) || 2), 0);
  const waterCnt = items.filter(x => x.water).length;
  const _ptb = document.getElementById("planTabBadge"); if (_ptb) _ptb.textContent = items.length;
  document.getElementById("cartBarInfo").innerHTML =
    `${evMeta.short}｜${esc(proj.name)}（${items.length} 項）<span>人力 ${totalHosts} 人・玩水 ${waterCnt} 關</span>`;
}

// --- Sorting ---
function prepRank(p) { if (!p) return 2; if (p.includes("低")) return 1; if (p.includes("中")) return 2; return 3; }
function venueRank(v) {
  const s = String(v || "");
  if (s.includes("室內外") || s.includes("不限")) return 1;
  if (s.includes("室內")) return 2;
  if (s.includes("硬地") || s.includes("桌") || s.includes("走廊")) return 3;
  if (s.includes("草地") || s.includes("大空間") || s.includes("空地")) return 4;
  if (s.includes("戶外")) return 5;
  return 3;
}
function idNum(id) { const m = /(\d+)/.exec(String(id || "")); return m ? parseInt(m[1], 10) : 99999; }

function sortGames(list) {
  const arr = list.slice();
  if (currentSort === "id") return arr.sort((a, b) => idNum(a.id) - idNum(b.id));
  if (currentSort === "ease") {
    return arr.sort((a, b) =>
      prepRank(a.prep) - prepRank(b.prep) ||
      (b.history || []).length - (a.history || []).length ||
      (a.water ? 1 : 0) - (b.water ? 1 : 0) ||
      (a.duration || 5) - (b.duration || 5) ||
      idNum(a.id) - idNum(b.id)
    );
  }
  if (currentSort === "spectrum") {
    return arr.sort((a, b) =>
      (SPECTRUM_ORDER[a.category] || 99) - (SPECTRUM_ORDER[b.category] || 99) ||
      (MODE_ORDER[a.mode] || 99) - (MODE_ORDER[b.mode] || 99) ||
      a.name.localeCompare(b.name, "zh-Hant")
    );
  }
  if (currentSort === "props") {
    const freq = {};
    GAMES.forEach(g => (g.propTags || []).forEach(p => { freq[p] = (freq[p] || 0) + 1; }));
    const getTopProp = g => {
      const tags = g.propTags || [];
      if (!tags.length) return { count: 0, name: "zzz" };
      let best = tags[0], bestC = freq[tags[0]] || 0;
      tags.forEach(t => {
        const c = freq[t] || 0;
        if (c > bestC || (c === bestC && t.localeCompare(best, "zh-Hant") < 0)) { best = t; bestC = c; }
      });
      return { count: bestC, name: best };
    };
    return arr.sort((a, b) => {
      const pa = getTopProp(a), pb = getTopProp(b);
      return (pb.count - pa.count) ||
        pa.name.localeCompare(pb.name, "zh-Hant") ||
        ((a.craft === "無" ? 0 : 1) - (b.craft === "無" ? 0 : 1)) ||
        (prepRank(a.prep) - prepRank(b.prep)) ||
        (idNum(a.id) - idNum(b.id));
    });
  }
  if (currentSort === "venue") {
    return arr.sort((a, b) =>
      ((a.water ? 1 : 0) - (b.water ? 1 : 0)) ||
      (venueRank(a.venue) - venueRank(b.venue)) ||
      ((a.hosts || 2) - (b.hosts || 2)) ||
      ((a.duration || 5) - (b.duration || 5)) ||
      (idNum(a.id) - idNum(b.id))
    );
  }
  if (currentSort === "cooldown") {
    return arr.sort((a, b) =>
      (latestEventScore(a.history) - latestEventScore(b.history)) ||
      ((b.history || []).length - (a.history || []).length) ||
      (SPECTRUM_ORDER[a.category] || 99) - (SPECTRUM_ORDER[b.category] || 99) ||
      (idNum(a.id) - idNum(b.id))
    );
  }
  return arr;
}

function filterGames() {
  const kw = document.getElementById("searchInput").value.trim().toLowerCase();
  const cat = document.getElementById("fCat").value;
  const mech = document.getElementById("fMech").value;
  const cool = document.getElementById("fCool").value;
  const mode = document.getElementById("fMode").value;
  const water = document.getElementById("fWater").value;
  const prep = document.getElementById("fPrep").value;

  return getHubGames(activeHub).filter(g => {
    if (activeHub !== "outdoor") {
      if (hubCatFilter && g.category !== hubCatFilter) return false;
      if (kw) {
        const hay = [g.id, g.name, g.category, g.props, g.rules, g.script, g.escapeBranch, g.escapeAnswer, g.docLinks, g.notes].join(" ").toLowerCase();
        if (!hay.includes(kw)) return false;
      }
      return true;
    }
    if (eventFilter && !(g.eventTypes || ["carnival"]).includes(eventFilter)) return false;
    if (kw) {
      const hay = [g.id, g.name, g.aliases, g.summary, g.rules, g.notes, g.props, g.script, g.hostTitle, g.escapeBranch, g.docLinks, (g.mechanics || []).join(" "), (g.propTags || []).join(" "), (g.history || []).join(" ")].join(" ").toLowerCase();
      if (!hay.includes(kw)) return false;
    }
    if (cat && g.category !== cat) return false;
    if (mech && !(g.mechanics || []).includes(mech)) return false;
    if (cool && getCooldown(g.history).code !== cool) return false;
    if (mode && g.mode !== mode) return false;
    if (water === "yes" && !g.water) return false;
    if (water === "no" && g.water) return false;
    if (prep && g.prep !== prep) return false;
    if (selectedProp && !(g.propTags || []).includes(selectedProp)) return false;

    if (quickFilter === "ready") { if (getCooldown(g.history).code !== "green") return false; }
    else if (quickFilter === "indoor") { if (g.water || !(String(g.venue || "").includes("室內") || String(g.venue || "").includes("不限"))) return false; }
    else if (quickFilter === "classic") { if ((g.history || []).length < 2) return false; }
    else if (quickFilter === "water") { if (!g.water) return false; }
    else if (quickFilter === "solo") { if (!(g.mode === "單隊闖關" || g.mode === "單雙隊皆可")) return false; }
    else if (quickFilter === "easy") { if (g.prep !== "🟢 低") return false; }
    else if (quickFilter === "custom") { if (!g.isCustom) return false; }
    return true;
  });
}

function prepClass(p) { if (String(p).includes("低")) return "low"; if (String(p).includes("中")) return "mid"; return "high"; }

function renderGames() {
  const list = sortGames(filterGames());
  const proj = getActiveProject();
  const forkedSourceIds = new Set((proj.items || []).map(x => x.sourceId).filter(Boolean));
  const hubTotal = getHubGames(activeHub).length;
  document.getElementById("resultCount").textContent = `顯示 ${list.length} / ${hubTotal} 筆「${(HUB_META[activeHub]||HUB_META.outdoor).label}」專屬母庫`;
  const hintEl = document.getElementById("activePropHint");
  hintEl.textContent = selectedProp ? `道具篩選：${selectedProp} ✕` : "";
  hintEl.onclick = selectedProp ? () => selectPropFilter(selectedProp) : null;

  const container = document.getElementById("gameCards");
  if (!list.length) {
    const hm = HUB_META[activeHub] || HUB_META.outdoor;
    if (activeHub !== "outdoor" && hubTotal === 0) {
      container.innerHTML = `<div class="ops-card empty-state" style="grid-column:1/-1;">
        <div style="font-size:15px;font-weight:800;color:var(--primary);margin-bottom:6px;">${hm.label} 專屬母庫目前尚無紀錄</div>
        <div style="font-size:13px;margin-bottom:14px;">此館與「嘉年華／HOORAY 152 筆資料母庫」完全獨立，不會混在一起。<br/>你可以新增單筆資料，或直接進企劃試算表從 Excel 貼上多列後回寫母庫。</div>
        <div style="display:flex;gap:8px;justify-content:center;flex-wrap:wrap;">
          <button class="btn btn-primary" style="flex:0 0 auto;" onclick="openGameForm()">${hm.addBtn}</button>
          <button class="btn btn-outline" style="flex:0 0 auto;" onclick="switchTab('plan')">📊 直接開啟固定格式企劃表</button>
        </div>
      </div>`;
    } else {
      container.innerHTML = `<div class="empty-state" style="grid-column:1/-1;">找不到符合條件的項目，可按右上角新增，或重設篩選。</div>`;
    }
    return;
  }
  container.innerHTML = list.map(g => {
    const isForked = forkedSourceIds.has(g.id);
    const cd = getCooldown(g.history);
    const evBadges = (g.eventTypes || []).map(t => EVENT_TYPES[t] ? `<span class="badge ${EVENT_TYPES[t].cls}">${EVENT_TYPES[t].short}</span>` : "").join("");
    return `
      <div class="card ${isForked ? "selected" : ""} ${g.isCustom ? "is-custom" : ""}">
        <div class="card-head">
          <h3 class="card-title" onclick="openDetail('${esc(g.id)}')">${esc(g.name)}</h3>
          <span class="gid">${esc(g.id)}</span>
        </div>
        <div class="aliases">別名：${esc(g.aliases || "無")}</div>
        ${typeof buildArchiveAppearanceStripHtml === "function" ? buildArchiveAppearanceStripHtml(g, false) : ""}
        ${buildRetroCardStripHtml(g)}
        <div class="badges">
          <span class="badge ${cd.cls}">${cd.label}</span>
          ${evBadges}
          ${g.isCustom ? '<span class="badge custom">✨ 自訂</span>' : ''}
          ${g.videoUrl ? '<span class="badge video">🎬 影片</span>' : ''}
          <span class="badge">${esc(g.category)}</span>
          ${g.water ? '<span class="badge water">💧用水</span>' : ''}
          <span class="badge ${prepClass(g.prep)}">${esc(g.prep)}</span>
        </div>
        <p class="summary">${esc(g.summary)}</p>
        <div class="card-meta">
          <span>⏱ ${g.duration}分</span>
          <span>👥 ${g.hosts}人</span>
          <span>🗓 ${esc((g.history || []).join("、") || "無紀錄")}</span>
        </div>
        <div class="card-actions">
          <button class="btn btn-outline" onclick="openDetail('${esc(g.id)}')">查看底稿</button>
          <button class="btn ${isForked ? "btn-selected" : "btn-primary"}" onclick="forkGameToPlan('${esc(g.id)}')">${isForked ? "✓ 已進本屆(編輯)" : "🔀 改編進本屆"}</button>
        </div>
      </div>
    `;
  }).join("");
}

function renderTopProps() {
  const top15 = getPropStats().slice(0, 15);
  document.getElementById("topPropChips").innerHTML = top15.map(([p, arr]) =>
    `<button class="prop-mini ${selectedProp === p ? "active" : ""}" onclick="selectPropFilter('${esc(p)}')">${esc(p)} (${arr.length})</button>`
  ).join("");
}

function renderPropMatrix() {
  const el = document.getElementById("propMatrix");
  if (!el) return;
  const stats = getPropStats();
  el.innerHTML = stats.map(([p, arr]) => `
    <div class="prop-card" onclick="selectPropFilter('${esc(p)}')">
      <div class="prop-card-top">
        <span class="prop-name">${esc(p)}</span>
        <span class="prop-count">${arr.length} 款</span>
      </div>
      <div class="prop-sample">${arr.slice(0, 5).map(g => esc(g.id + " " + g.name)).join("、")}${arr.length > 5 ? " …" : ""}</div>
    </div>
  `).join("");
}

// --- Fork / Remix Into Active Annual Project ---
function forkGameToPlan(sourceId) {
  const proj = getActiveProject();
  const existing = (proj.items || []).find(x => x.sourceId === sourceId);
  if (existing) { openRemixModal(existing.uid); return; }
  const g = GAMES.find(x => x.id === sourceId);
  if (!g) return;
  const uid = "rk_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
  const nextSpot = String((proj.items || []).length + 1);
  const cd = getCooldown(g.history);
  const forkObj = {
    uid, sourceId: g.id, sourceName: g.name, cooldownLabel: cd.label, isOriginal: false,
    spot: nextSpot,
    parkZone: proj.venue || g.venue,
    themeTitle: g.name,
    hostTitle: g.hostTitle || "",
    changeSummary: "沿用母庫標準玩法，套用本屆主題包裝",
    category: g.category, mode: g.mode, water: g.water, venue: g.venue,
    duration: g.duration, format: g.format, hosts: g.hosts, prep: g.prep,
    summary: g.summary, rules: g.rules, notes: g.notes, riskChecked: false,
    props: g.props, propTags: (g.propTags || []).slice(), craft: g.craft,
    videoUrl: g.videoUrl || "", script: g.script || "",
    host: "", cohost: "", propOwner: "", supports: [],
    // BIG DAY & Escape specific fields
    timeSlot: "", avCue: "",
    escapeBranch: g.escapeBranch || "主線",
    escapeAnswer: g.escapeAnswer || "",
    resetSteps: g.resetSteps || "",
    docLinks: g.docLinks || ""
  };
  proj.items.push(forkObj);
  saveProjects();
  updateCartBar();
  renderGames();
  openRemixModal(uid);
  showToast(`已複製 ${g.id} 進「${proj.name}」！`);
}

function getProjectOwnerRoster(proj) {
  const counts = new Map();
  const addName = (n, inc = 0) => {
    const s = String(n || "").trim();
    if (!s) return;
    counts.set(s, (counts.get(s) || 0) + inc);
  };
  (proj.items || []).forEach(x => addName(x.ideator, 1));
  addName(proj.lead, 0);
  addName(proj.coLead, 0);
  (proj.items || []).forEach(x => { addName(x.host, 0); addName(x.cohost, 0); });
  (typeof getActiveRosterNames === "function" ? getActiveRosterNames() : ["阿拍", "苡瑄", "若晴", "元仔", "廣哥", "阿邱", "舒舒", "翊宏", "姵瑱", "佳霖", "絮安"]).forEach(n => addName(n, 0));
  return Array.from(counts.entries())
    .sort((a, b) => (b[1] - a[1]) || a[0].localeCompare(b[0], "zh-Hant"))
    .map(([name, count]) => ({ name, count }));
}

function selectRemixIdeator(name, btnEl) {
  const inp = document.getElementById("rmIdeator");
  if (inp) inp.value = name;
  document.querySelectorAll("#rmIdeatorChips .sup-tag").forEach(b => {
    b.classList.toggle("active", b.dataset.owner === name);
  });
}

function moveItemToOwnerGroup(proj, uid) {
  const items = proj.items || [];
  const idx = items.findIndex(x => x.uid === uid);
  if (idx < 0) return false;
  const item = items[idx];
  const owner = String(item.ideator || "").trim();
  if (!owner) return false;

  // Remove item from current position
  items.splice(idx, 1);

  // Find last index of the same owner
  let lastSame = -1;
  for (let i = 0; i < items.length; i++) {
    if (String(items[i].ideator || "").trim() === owner) lastSame = i;
  }

  if (lastSame >= 0) {
    items.splice(lastSame + 1, 0, item);
  } else {
    // Place after all assigned items, before unassigned items
    let lastAssigned = -1;
    for (let i = 0; i < items.length; i++) {
      if (String(items[i].ideator || "").trim()) lastAssigned = i;
    }
    items.splice(lastAssigned + 1, 0, item);
  }

  // Tidy numeric spot numbers
  items.forEach((x, i) => {
    if (!x.spot || /^\d+$/.test(String(x.spot).trim())) x.spot = String(i + 1);
  });
  return true;
}

function openRemixModal(uid) {
  const proj = getActiveProject();
  const et = proj.eventType || "carnival";
  const item = (proj.items || []).find(x => x.uid === uid);
  if (!item) return;
  const sups = item.supports || [];

  const titleLabel = et === "bigday" ? "節目／小遊戲名稱" : (et === "escape" ? "謎題／支線關卡名稱" : "當屆主題關卡名稱");
  const spotLabel = et === "bigday" ? "節目順序" : (et === "escape" ? "謎題編號" : "點位編號");
  const hostTitleBlock = (et === "carnival" || et === "hooray") ? `
    <div class="form-grid">
      <div class="form-field">
        <label>🏷️ 關主名詞／角色稱號（音樂公園／RPG 用）</label>
        <input id="rmHostTitle" type="text" value="${esc(item.hostTitle || "")}" placeholder="例：海盜船長、馴獸師、精靈守衛" />
      </div>
      <div class="form-field">
        <label>📍 場地分區／具體位置</label>
        <input id="rmParkZone" type="text" value="${esc(item.parkZone || "")}" placeholder="例：音樂公園大草皮北側、涼亭旁" />
      </div>
    </div>
  ` : "";

  const bigdayBlock = et === "bigday" ? `
    <div class="form-grid">
      <div class="form-field"><label>🕒 節目時段（Rundown）</label><input id="rmTimeSlot" type="text" value="${esc(item.timeSlot || "")}" placeholder="例：14:10-14:25" /></div>
      <div class="form-field"><label>🎚️ 音控／PPT／麥克風提示</label><input id="rmAvCue" type="text" value="${esc(item.avCue || "")}" placeholder="例：手麥*2、倒數音效、PPT第5頁" /></div>
    </div>
  ` : "";

  const escapeBlock = et === "escape" ? `
    <div class="form-grid">
      <div class="form-field">
        <label>🗺️ 路線分類（主線／支線）</label>
        <select id="rmEscBranch">
          ${["主線","支線A","支線B","支線C","隱藏彩蛋","前置劇情"].map(b => `<option ${item.escapeBranch === b ? "selected" : ""}>${b}</option>`).join("")}
        </select>
      </div>
      <div class="form-field"><label>📍 所屬房間／區域</label><input id="rmParkZone" type="text" value="${esc(item.parkZone || "")}" placeholder="例：B1教室、主堂右側" /></div>
    </div>
    <div class="form-grid">
      <div class="form-field"><label>🔑 正確答案／密碼／鎖頭設定</label><input id="rmEscAns" type="text" value="${esc(item.escapeAnswer || "")}" placeholder="例：四位數密碼鎖 0428 → 取得紅鑰匙" /></div>
      <div class="form-field"><label>📂 線索文件／題目資料連結</label><input id="rmDocLinks" type="text" value="${esc(item.docLinks || "")}" placeholder="貼上雲端題目檔、圖片或印製檔連結" /></div>
    </div>
    <div class="form-field">
      <label>🔄 換場場復歸位步驟（每梯結束必檢）</label>
      <textarea id="rmReset" style="min-height:54px;" placeholder="1. 密碼鎖撥亂&#10;2. 紅鑰匙放回書本夾層&#10;3. 補一張空白提示紙">${esc(item.resetSteps || "")}</textarea>
    </div>
  ` : "";

  document.getElementById("remixModalBody").innerHTML = `
    <div class="modal-header">
      <div>
        <div style="font-size:12px;color:var(--muted);font-weight:700;">
          ${EVENT_TYPES[et].label}・${item.isOriginal ? "✨ 本屆全新原創" : `🔀 改編自 ${esc(item.sourceId)}（${esc(item.sourceName)}）`}
        </div>
        <h2>編輯本屆企劃項目</h2>
      </div>
      <button class="close-btn" onclick="closeModal('remixModal')">×</button>
    </div>
    <form onsubmit="saveRemixForm(event, '${esc(uid)}')">
      <div class="form-field" style="padding:12px 14px;border-radius:12px;background:var(--primary-soft);border:1.5px solid rgba(15,118,110,0.18);margin-bottom:12px;">
        <label style="color:var(--primary);font-weight:800;margin-bottom:6px;">👤 關卡負責同工（發想／承辦人）</label>
        <input id="rmIdeator" type="text" list="rmIdeatorList" value="${esc(item.ideator || "")}" placeholder="點選下方同工名字，或直接輸入新負責人的名字..." oninput="document.querySelectorAll('#rmIdeatorChips .sup-tag').forEach(b=>b.classList.toggle('active',b.dataset.owner===this.value.trim()))" />
        <datalist id="rmIdeatorList">
          ${getProjectOwnerRoster(proj).map(r => `<option value="${esc(r.name)}"></option>`).join("")}
        </datalist>
        <div class="support-tags" id="rmIdeatorChips" style="margin-top:8px;">
          ${getProjectOwnerRoster(proj).map(r => `<button type="button" class="sup-tag ${(item.ideator || "").trim() === r.name ? "active" : ""}" data-owner="${esc(r.name)}" onclick="selectRemixIdeator('${esc(r.name)}',this)">${esc(r.name)}${r.count ? ` (${r.count})` : ""}</button>`).join("")}
        </div>
        <label style="display:flex;align-items:center;gap:6px;margin-top:8px;font-size:12.5px;font-weight:600;color:var(--ink);cursor:pointer;">
          <input id="rmAutoGroup" type="checkbox" checked style="width:15px;height:15px;accent-color:var(--primary);" />
          <span>儲存後自動排序到該負責人的關卡區塊（同一人的關卡排在一起）</span>
        </label>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>${spotLabel}</label><input id="rmSpot" type="text" value="${esc(item.spot)}" /></div>
        <div class="form-field"><label>${titleLabel} <span class="req">*</span></label><input id="rmTitle" type="text" value="${esc(item.themeTitle)}" required /></div>
      </div>
      ${hostTitleBlock}
      ${bigdayBlock}
      ${escapeBlock}
      <div class="form-field">
        <label>⚡ 本屆改動點／企劃重點（給活動長 30 秒快審）<span class="req">*</span></label>
        <input id="rmChange" type="text" value="${esc(item.changeSummary)}" required />
      </div>
      <div class="form-grid">
        <div class="form-field"><label>類型</label><select id="rmCat">${["技巧與精準","體能與速度","動腦與記憶","團隊協作","攻防與對抗","反應與節奏","搞笑與表達"].map(c => `<option ${item.category === c ? "selected" : ""}>${c}</option>`).join("")}</select></div>
        <div class="form-field"><label>賽制</label><select id="rmMode">${["雙隊PK","單隊闖關","單雙隊皆可","三隊PK"].map(m => `<option ${item.mode === m ? "selected" : ""}>${m}</option>`).join("")}</select></div>
        <div class="form-field"><label>是否用水</label><select id="rmWater"><option value="no" ${!item.water ? "selected" : ""}>無水</option><option value="yes" ${item.water ? "selected" : ""}>用水</option></select></div>
        <div class="form-field"><label>準備難度</label><select id="rmPrep">${[{v:"🟢 低",l:"低"},{v:"🟡 中",l:"中"},{v:"🔴 高",l:"高"}].map(p => `<option value="${p.v}" ${item.prep === p.v ? "selected" : ""}>${p.l}</option>`).join("")}</select></div>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>預估時長(分)</label><input id="rmDur" type="number" min="1" max="90" value="${item.duration}" /></div>
        <div class="form-field"><label>建議人力</label><input id="rmHosts" type="number" min="1" max="20" value="${item.hosts}" /></div>
        <div class="form-field"><label>賽制／過關條件</label><input id="rmFormat" type="text" value="${esc(item.format)}" /></div>
      </div>
      <div class="form-field">
        <label>${et === "bigday" ? "🎭 主持人串場稿與台詞" : (et === "hooray" ? "🎭 RPG 角色開場／過關台詞" : "🎭 關主開場／NPC 提示台詞")}</label>
        <textarea id="rmScript" style="min-height:60px;" placeholder="主持人串場稿、RPG 劇情台詞或 NPC 提示語...">${esc(item.script || "")}</textarea>
      </div>
      <div class="form-field">
        <label>${et === "escape" ? "🧩 解謎邏輯與執行步驟" : "▶ 本屆執行步驟（修改副本不影響母庫）"}</label>
        <textarea id="rmRules">${esc(item.rules)}</textarea>
      </div>
      <div class="form-field">
        <label>⚠️ 避雷筆記與安全對策</label>
        <textarea id="rmNotes" style="min-height:54px;">${esc(item.notes)}</textarea>
        <label style="display:flex;align-items:center;gap:6px;margin-top:4px;font-weight:600;color:var(--primary);cursor:pointer;">
          <input id="rmRiskOk" type="checkbox" ${item.riskChecked ? "checked" : ""} style="width:16px;height:16px;" />
          已確認避雷事項／場地安全（審核打勾）
        </label>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>🎒 所需道具清單（含數量）</label><input id="rmProps" type="text" value="${esc(item.props)}" /></div>
        <div class="form-field"><label>常備道具標籤（逗號分隔）</label><input id="rmPropTags" type="text" value="${esc((item.propTags || []).join(", "))}" /></div>
      </div>
      <div class="form-field"><label>🛠️ 需道具組／場佈協助</label><input id="rmCraft" type="text" value="${esc(item.craft)}" /></div>
      <div class="form-field">
        <label>跨組支援快勾</label>
        <div class="support-tags" id="rmSupTags">
          ${SUPPORT_OPTIONS.map(opt => `<button type="button" class="sup-tag ${sups.includes(opt) ? "active" : ""}" data-sup="${esc(opt)}" onclick="this.classList.toggle('active')">${esc(opt)}</button>`).join("")}
        </div>
      </div>
      <div class="form-grid">
        <div class="form-field"><label>${et === "bigday" ? "主持人" : (et === "escape" ? "NPC／關主" : "主關主")}</label><input id="rmHost" type="text" value="${esc(item.host)}" /></div>
        <div class="form-field"><label>${et === "bigday" ? "搭檔／場控" : "配搭關主"}</label><input id="rmCohost" type="text" value="${esc(item.cohost)}" /></div>
        <div class="form-field"><label>道具負責人</label><input id="rmPropOwner" type="text" value="${esc(item.propOwner)}" /></div>
      </div>
      <div class="form-field"><label>🎬 YouTube 參考影片（選填）</label><input id="rmVideo" type="text" value="${esc(item.videoUrl || "")}" /></div>
      <div class="card-actions" style="margin-top:14px;">
        <button type="button" class="btn btn-outline" onclick="closeModal('remixModal')">取消</button>
        <button type="submit" class="btn btn-primary">💾 儲存本屆企劃</button>
      </div>
    </form>
  `;
  document.getElementById("remixModal").classList.add("open");
}

function valOr(id, fallback) { const el = document.getElementById(id); return el ? el.value.trim() : fallback; }

function saveRemixForm(ev, uid) {
  ev.preventDefault();
  const proj = getActiveProject();
  const item = (proj.items || []).find(x => x.uid === uid);
  if (!item) return;
  item.spot = valOr("rmSpot", item.spot);
  item.themeTitle = valOr("rmTitle", item.themeTitle);
  item.hostTitle = valOr("rmHostTitle", item.hostTitle);
  item.parkZone = valOr("rmParkZone", item.parkZone);
  item.timeSlot = valOr("rmTimeSlot", item.timeSlot);
  item.avCue = valOr("rmAvCue", item.avCue);
  item.escapeBranch = valOr("rmEscBranch", item.escapeBranch);
  item.escapeAnswer = valOr("rmEscAns", item.escapeAnswer);
  item.resetSteps = valOr("rmReset", item.resetSteps);
  item.docLinks = valOr("rmDocLinks", item.docLinks);
  item.changeSummary = valOr("rmChange", item.changeSummary);
  item.category = valOr("rmCat", item.category);
  item.mode = valOr("rmMode", item.mode);
  item.water = valOr("rmWater", "no") === "yes";
  item.prep = valOr("rmPrep", item.prep);
  item.format = valOr("rmFormat", item.format);
  item.duration = Math.max(1, parseInt(valOr("rmDur", "5"), 10) || 5);
  item.hosts = Math.max(1, parseInt(valOr("rmHosts", "2"), 10) || 2);
  item.script = valOr("rmScript", item.script);
  item.rules = valOr("rmRules", item.rules);
  item.notes = valOr("rmNotes", item.notes);
  item.riskChecked = !!document.getElementById("rmRiskOk").checked;
  item.props = valOr("rmProps", item.props);
  item.propTags = parsePropTags(valOr("rmPropTags", ""));
  item.craft = valOr("rmCraft", item.craft);
  item.supports = Array.from(document.querySelectorAll("#rmSupTags .sup-tag.active")).map(b => b.dataset.sup);
  item.host = valOr("rmHost", item.host);
  item.cohost = valOr("rmCohost", item.cohost);
  item.propOwner = valOr("rmPropOwner", item.propOwner);
  item.videoUrl = valOr("rmVideo", item.videoUrl);
  const newIdeator = valOr("rmIdeator", "");
  item.ideator = newIdeator;
  const autoGroup = document.getElementById("rmAutoGroup")?.checked;
  let grouped = false;
  if (autoGroup && newIdeator) {
    grouped = moveItemToOwnerGroup(proj, uid);
  }
  saveProjects();
  updateCartBar();
  renderPlanView();
  closeModal("remixModal");
  showToast(grouped ? `已指派給「${newIdeator}」並自動排序到他的負責關卡區！` : "已儲存本屆企劃！");
}

function removeRemixItem(uid) {
  pushPlanUndo("刪除關卡");
  const proj = getActiveProject();
  proj.items = (proj.items || []).filter(x => x.uid !== uid);
  saveProjects();
  updateCartBar();
  renderGames();
  renderPlanView();
  showToast("已移除項目");
}

let _pendingMasterWrite = null;

function findDuplicateMasterCandidates(name, hub) {
  const q = String(name || "").trim().toLowerCase();
  if (!q || q.length < 2) return [];
  return GAMES.filter(g => {
    if (getHubOfGame(g) !== hub) return false;
    const gn = String(g.name || "").toLowerCase();
    const ga = String(g.aliases || "").toLowerCase();
    return gn === q || gn.includes(q) || q.includes(gn) || ga.includes(q);
  }).slice(0, 3);
}

function writeBackToMaster(uid) {
  const proj = getActiveProject();
  const item = (proj.items || []).find(x => x.uid === uid);
  if (!item) return;
  const hub = getHubOfEventType(proj.eventType);
  const tag = proj.eventTag || formatArchiveDate(proj.archiveDate) || proj.name;
  const existing = item.sourceId ? GAMES.find(g => g.id === item.sourceId) : null;
  const targetId = existing ? existing.id : getNextGameId(hub);
  const titleVal = (item.themeTitle || item.sourceName || "").trim();
  if (!titleVal) {
    showToast("請先填寫關卡名稱，再進行寫入母庫確認！");
    return;
  }
  const dups = existing ? [] : findDuplicateMasterCandidates(titleVal, hub);
  _pendingMasterWrite = { kind: "plan_item", uid, hub, existingId: existing ? existing.id : null, targetId };

  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <h2>⬆️ 再次確認：寫入常駐母庫</h2>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    <form onsubmit="commitWriteBackToMaster(event)">
      <div style="padding:10px 12px;border-radius:10px;margin-bottom:12px;background:${existing ? '#EFF6FF' : '#ECFDF5'};border:1px solid ${existing ? '#BFDBFE' : '#A7F3D0'};font-size:13px;line-height:1.6;">
        <strong>${existing ? `🔄 更新既有母庫（${esc(existing.id)}｜${esc(existing.name)}）` : `✨ 新增收錄進「${esc(HUB_META[hub].label)}」母庫（將配發新編號 ${esc(targetId)}）`}</strong><br/>
        <span style="color:var(--muted);">請核對下方資料無誤後，再按下「✅ 再次確認・正式寫入母庫」按鈕完成入庫。</span>
      </div>
      ${dups.length ? `
        <div style="padding:10px 12px;border-radius:10px;margin-bottom:12px;background:#FFFBEB;border:1px solid #FDE68A;font-size:12.5px;color:#92400E;">
          <strong>⚠️ 防重複提醒：母庫中已有名稱相近的遊戲</strong><br/>
          ${dups.map(d => `• ${esc(d.id)} ${esc(d.name)}（${esc(d.category || "")}）`).join("<br/>")}
        </div>
      ` : ""}
      <div class="form-grid">
        <div class="form-field"><label>入庫遊戲名稱 <span class="req">*</span></label><input id="wmName" type="text" value="${esc(titleVal)}" required /></div>
        <div class="form-field"><label>歸檔屆別標籤</label><input id="wmTag" type="text" value="${esc(tag)}" /></div>
        <div class="form-field"><label>遊戲類型</label><input id="wmCat" type="text" value="${esc(item.category || "團隊協作")}" /></div>
        <div class="form-field"><label>賽制／人力</label><input id="wmMode" type="text" value="${esc(item.mode || "雙隊對抗")}" /></div>
      </div>
      <div class="form-field"><label>所需道具</label><input id="wmProps" type="text" value="${esc(item.props || "")}" placeholder="例：水球、臉盆、秒錶..." /></div>
      <div class="form-field"><label>玩法規則／執行重點</label><textarea id="wmRules" rows="3">${esc(item.rules || item.summary || item.changeSummary || "")}</textarea></div>
      <div class="form-field"><label>實戰避雷筆記（會一併留存）</label><textarea id="wmNotes" rows="2">${esc(item.notes || "")}</textarea></div>
      <div class="card-actions" style="margin-top:12px;">
        <button type="button" class="btn btn-outline" onclick="closeModal('projModal')">取消，先不寫入</button>
        <button type="submit" class="btn btn-primary">✅ 再次確認・正式寫入母庫</button>
      </div>
    </form>
  `;
  document.getElementById("projModal").classList.add("open");
}

function openConfirmBigDayToMaster(actId) {
  const proj = getActiveProject();
  const d = ensureBdDoc(proj);
  const act = (d.activities || []).find(a => a.id === actId);
  if (!act) return;
  const titleVal = (act.label || "").trim() || proj.name;
  const tag = proj.eventTag || formatArchiveDate(proj.archiveDate) || proj.name;
  const targetId = getNextGameId("bigday");
  const dups = findDuplicateMasterCandidates(titleVal, "bigday");
  _pendingMasterWrite = { kind: "bigday_act", actId, hub: "bigday", existingId: null, targetId };

  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <h2>⬆️ 再次確認：收入 BIG DAY 母庫</h2>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    <form onsubmit="commitWriteBackToMaster(event)">
      <div style="padding:10px 12px;border-radius:10px;margin-bottom:12px;background:#FFF1F2;border:1px solid #FECDD3;font-size:13px;line-height:1.6;">
        <strong>✨ 新增收錄進「🎤 BIG DAY 館」母庫（將配發新編號 ${esc(targetId)}）</strong><br/>
        <span style="color:var(--muted);">確認後此段活動企劃將永久收錄至 BIG DAY 母庫，未來開新企劃可直接套用或被全站搜尋找到。</span>
      </div>
      ${dups.length ? `
        <div style="padding:10px 12px;border-radius:10px;margin-bottom:12px;background:#FFFBEB;border:1px solid #FDE68A;font-size:12.5px;color:#92400E;">
          <strong>⚠️ 防重複提醒：BIG DAY 母庫中已有相近名稱</strong><br/>
          ${dups.map(d => `• ${esc(d.id)} ${esc(d.name)}`).join("<br/>")}
        </div>
      ` : ""}
      <div class="form-grid">
        <div class="form-field"><label>入庫節目／遊戲名稱 <span class="req">*</span></label><input id="wmName" type="text" value="${esc(titleVal)}" required /></div>
        <div class="form-field"><label>歸檔屆別標籤</label><input id="wmTag" type="text" value="${esc(tag)}" /></div>
        <div class="form-field"><label>節目分類</label><input id="wmCat" type="text" value="舞台競賽" /></div>
        <div class="form-field"><label>形式</label><input id="wmMode" type="text" value="全場互動" /></div>
      </div>
      <div class="form-field"><label>所需道具／預算備註</label><input id="wmProps" type="text" value="${esc((d.budget || []).map(b => b.item).filter(Boolean).join("、"))}" /></div>
      <div class="form-field"><label>活動內容與規則</label><textarea id="wmRules" rows="4">${esc(act.content || "")}</textarea></div>
      <div class="form-field"><label>主持提醒／避雷筆記</label><textarea id="wmNotes" rows="2">${esc(d.hostRule || "")}</textarea></div>
      <div class="card-actions" style="margin-top:12px;">
        <button type="button" class="btn btn-outline" onclick="closeModal('projModal')">取消，先不寫入</button>
        <button type="submit" class="btn btn-primary">✅ 再次確認・正式寫入母庫</button>
      </div>
    </form>
  `;
  document.getElementById("projModal").classList.add("open");
}

function commitWriteBackToMaster(ev) {
  ev.preventDefault();
  if (!_pendingMasterWrite) return;
  const ctx = _pendingMasterWrite;
  const proj = getActiveProject();
  const name = document.getElementById("wmName").value.trim();
  const tag = document.getElementById("wmTag").value.trim() || proj.eventTag || proj.name;
  const cat = document.getElementById("wmCat").value.trim() || "團隊協作";
  const mode = document.getElementById("wmMode").value.trim() || "雙隊對抗";
  const props = document.getElementById("wmProps").value.trim() || "無";
  const rules = document.getElementById("wmRules").value.trim() || "";
  const notes = document.getElementById("wmNotes").value.trim() || "無";
  if (!name) return;

  if (ctx.kind === "plan_item") {
    const item = (proj.items || []).find(x => x.uid === ctx.uid);
    if (!item) return;
    if (ctx.existingId && GAMES.some(g => g.id === ctx.existingId)) {
      const orig = GAMES.find(g => g.id === ctx.existingId);
      const newHist = (orig.history || []).includes(tag) ? orig.history : (orig.history || []).concat([tag]);
      const newEv = (orig.eventTypes || []).includes(proj.eventType) ? orig.eventTypes : (orig.eventTypes || []).concat([proj.eventType]);
      const newAliases = orig.aliases && !orig.aliases.includes(name) ? `${orig.aliases}、${name}` : (orig.aliases || name);
      const newNotes = notes && notes !== orig.notes ? `${orig.notes}\n【${tag}實戰補充】${notes}` : orig.notes;
      const patch = {
        history: newHist, eventTypes: newEv, aliases: newAliases, notes: newNotes,
        props: props || orig.props, rules: rules || orig.rules,
        hostTitle: item.hostTitle || orig.hostTitle || "",
        videoUrl: item.videoUrl || orig.videoUrl || "",
        script: item.script || orig.script || "",
        escapeBranch: item.escapeBranch || orig.escapeBranch || "",
        escapeAnswer: item.escapeAnswer || orig.escapeAnswer || "",
        resetSteps: item.resetSteps || orig.resetSteps || "",
        docLinks: item.docLinks || orig.docLinks || ""
      };
      if (orig.isCustom) {
        const idx = customGames.findIndex(x => x.id === orig.id);
        if (idx >= 0) Object.assign(customGames[idx], patch);
        saveCustomGames();
      } else {
        gameOverrides[orig.id] = Object.assign({}, gameOverrides[orig.id] || {}, patch);
        saveOverrides();
      }
      rebuildGames();
      closeModal("projModal");
      renderPlanView();
      showToast(`✅ 已確認回寫至母庫 ${orig.id}（${name}）！`);
    } else {
      const newId = getNextGameId(ctx.hub);
      customGames.push({
        id: newId, hub: ctx.hub, name, aliases: name,
        category: cat, mode, water: !!item.water, venue: item.parkZone || item.venue || proj.venue || "",
        duration: item.duration || "5–10分", format: item.format || "輪流挑戰",
        hosts: item.hostCount || item.hosts || "2", prep: item.prep || "低",
        summary: rules || name, rules, notes, props, propTags: item.propTags || [],
        craft: item.craft || "無", history: [tag], mechanics: ["綜合互動"],
        eventTypes: [proj.eventType || "carnival"],
        hostTitle: item.hostTitle || "", videoUrl: item.videoUrl || "", script: item.script || "",
        escapeBranch: item.escapeBranch || "", escapeAnswer: item.escapeAnswer || "",
        resetSteps: item.resetSteps || "", docLinks: item.docLinks || "", isCustom: true
      });
      item.sourceId = newId; item.sourceName = name; item.isOriginal = false;
      saveCustomGames(); saveProjects(); rebuildGames();
      closeModal("projModal");
      renderPlanView();
      showToast(`✅ 已確認收錄進常駐母庫，新編號 ${newId}！`);
    }
  } else if (ctx.kind === "bigday_act") {
    const newId = getNextGameId("bigday");
    customGames.push({
      id: newId, hub: "bigday", name, aliases: name,
      category: cat, mode, water: false, venue: proj.venue || "教會主會堂舞台",
      duration: "10–15分", format: "舞台互動", hosts: "2", prep: "中",
      summary: rules.slice(0, 120) || name, rules, notes, props, propTags: [],
      craft: "無", history: [tag], mechanics: ["舞台互動"],
      eventTypes: ["bigday"], isCustom: true
    });
    saveCustomGames(); rebuildGames();
    closeModal("projModal");
    showToast(`✅ 已確認收錄進 BIG DAY 母庫，新編號 ${newId}！`);
  } else if (ctx.kind === "escape_sheet") {
    const newId = getNextGameId("escape");
    customGames.push({
      id: newId, hub: "escape", name, aliases: name,
      category: cat, mode, water: false, venue: proj.venue || "教會教室",
      duration: "30–60分", format: "密室解謎", hosts: "4", prep: "高",
      summary: rules.slice(0, 140) || name, rules, notes, props, propTags: [],
      craft: "無", history: [tag], mechanics: ["推理與解謎"],
      eventTypes: ["escape"], isCustom: true
    });
    saveCustomGames(); rebuildGames();
    closeModal("projModal");
    showToast(`✅ 已確認收錄進密室逃脫母庫，新編號 ${newId}！`);
  }
  _pendingMasterWrite = null;
}

function openConfirmEscapeToMaster(modeKind, sheetKey) {
  const proj = getActiveProject();
  const tag = proj.eventTag || formatArchiveDate(proj.archiveDate) || proj.name;
  const targetId = getNextGameId("escape");
  let tabName = "";
  let previewLines = [];
  if (modeKind === "generic") {
    const sh = (proj.escSheets || [])[sheetKey];
    if (!sh) return;
    tabName = sh.name || "分頁";
    const cols = sh.cols || [];
    (sh.rows || []).slice(0, 12).forEach(r => {
      const cells = (r || []).map((v, ci) => v ? `${cols[ci] ? cols[ci] + "：" : ""}${v}` : "").filter(Boolean);
      if (cells.length) previewLines.push("• " + cells.join("｜"));
    });
  } else {
    const w = ensureEscWb(proj);
    const tabMap = { clues: "線索步驟邏輯", profile: "宅宅檔案＆正確答案", props: "道具、場佈清單", schedule: "密室逃脫班表", praise: "誇誇群", cards: "打卡牌內容" };
    tabName = tabMap[sheetKey] || sheetKey;
    const arr = Array.isArray(w[sheetKey]) ? w[sheetKey] : [];
    arr.slice(0, 12).forEach(row => {
      const vals = Object.values(row || {}).filter(Boolean);
      if (vals.length) previewLines.push("• " + vals.join("｜"));
    });
  }
  const defaultTitle = `${proj.name}－${tabName}`;
  const dups = findDuplicateMasterCandidates(defaultTitle, "escape");
  _pendingMasterWrite = { kind: "escape_sheet", modeKind, sheetKey, hub: "escape", existingId: null, targetId };

  document.getElementById("projModalBody").innerHTML = `
    <div class="modal-header">
      <h2>⬆️ 再次確認：收入密室逃脫母庫</h2>
      <button class="close-btn" onclick="closeModal('projModal')">×</button>
    </div>
    <form onsubmit="commitWriteBackToMaster(event)">
      <div style="padding:10px 12px;border-radius:10px;margin-bottom:12px;background:#F5F3FF;border:1px solid #DDD6FE;font-size:13px;line-height:1.6;">
        <strong>✨ 新增收錄進「🔐 密室逃脫館」母庫（將配發新編號 ${esc(targetId)}）</strong><br/>
        <span style="color:var(--muted);">已自動整理目前分頁「${esc(tabName)}」的重點內容，請核對或微調後再按下確認入庫。</span>
      </div>
      ${dups.length ? `
        <div style="padding:10px 12px;border-radius:10px;margin-bottom:12px;background:#FFFBEB;border:1px solid #FDE68A;font-size:12.5px;color:#92400E;">
          <strong>⚠️ 防重複提醒：密室母庫中已有相近名稱</strong><br/>
          ${dups.map(d => `• ${esc(d.id)} ${esc(d.name)}`).join("<br/>")}
        </div>
      ` : ""}
      <div class="form-grid">
        <div class="form-field"><label>入庫密室關卡／分頁標題 <span class="req">*</span></label><input id="wmName" type="text" value="${esc(defaultTitle)}" required /></div>
        <div class="form-field"><label>歸檔屆別標籤</label><input id="wmTag" type="text" value="${esc(tag)}" /></div>
        <div class="form-field"><label>密室分類</label><input id="wmCat" type="text" value="謎題與機關" /></div>
        <div class="form-field"><label>形式</label><input id="wmMode" type="text" value="密室分組解謎" /></div>
      </div>
      <div class="form-field"><label>所需道具／線索物件</label><input id="wmProps" type="text" value="" placeholder="例：密碼鎖、紫外線手電筒、提示信封..." /></div>
      <div class="form-field"><label>分頁內容摘要／解謎邏輯</label><textarea id="wmRules" rows="5">${esc(previewLines.join("\n"))}</textarea></div>
      <div class="form-field"><label>場復與執行備註</label><textarea id="wmNotes" rows="2" placeholder="輸入給下一屆密室同工的提醒..."></textarea></div>
      <div class="card-actions" style="margin-top:12px;">
        <button type="button" class="btn btn-outline" onclick="closeModal('projModal')">取消，先不寫入</button>
        <button type="submit" class="btn btn-primary">✅ 再次確認・正式寫入密室母庫</button>
      </div>
    </form>
  `;
  document.getElementById("projModal").classList.add("open");
}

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
  const sWarn = bigTotal > 0 ? `<span class="ratio-warn" style="background:#DCFCE7;color:#166534;">含 ${bigTotal} 個大關</span>` : "";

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
    } catch (e) {}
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
          <button type="button" class="att-thumb-del" title="刪除" onclick="event.stopPropagation();removeAttachedImage('item','${uid}','${esc(im.id)}',false)">×</button>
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
            <button type="button" class="att-thumb-del" title="刪除" onclick="event.stopPropagation();removeAttachedImage('${scope}','${refArg}','${esc(im.id)}',false)">×</button>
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
  try { e.dataTransfer.setData("text/plain", uid); } catch (_) {}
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
    <div style="font-size:11.5px;background:#F4F9F6;border:1px solid var(--border);border-radius:8px;padding:8px;margin-bottom:10px;color:#1B4332;line-height:1.5;">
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
      <div class="picker-item" onclick="fillRowFromMaster('${esc(g.id)}')">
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
            return `<button type="button" role="tab" aria-selected="${p.id === proj.id ? "true" : "false"}" class="out-slot-btn ${p.id === proj.id ? "active" : ""}" onclick="switchProject('${esc(p.id)}')">${esc(lbl)}</button>`;
          }).join("")}
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <button type="button" class="reset-btn arc-write-only" style="background:var(--primary);color:#fff;border-color:var(--primary);" onclick="openArchiveCurrentBigDayModal()">封存至歷屆檔案庫</button>
          <button type="button" class="reset-btn" onclick="copyBigDayDocText()">複製給 Google 文件</button>
          <div class="tb-more-wrap" id="tbMoreToolsWrap">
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
            <input class="doc-act-label" value="${esc(a.label)}" placeholder="例：會前活動" oninput="bdActSet('${esc(a.id)}','label',this.value)" />
            <span style="flex:1;"></span>
            <button class="btn btn-outline" style="flex:0 0 auto;padding:3px 9px;font-size:11.5px;margin-right:6px;" title="將此段活動收入 BIG DAY 母庫（需再次確認）" onclick="openConfirmBigDayToMaster('${esc(a.id)}')">⬆️ 收入母庫</button>
            <button class="row-op-btn del" title="刪除此段落" onclick="bdActDel('${esc(a.id)}')">✕</button>
          </div>
          <textarea class="doc-act-body" placeholder="輸入此段活動說明與執行方式..." oninput="bdActSet('${esc(a.id)}','content',this.value)">${esc(a.content)}</textarea>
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
                <td style="text-align:center;"><button class="row-op-btn del" onclick="bdBudgetDel('${esc(r.id)}')">✕</button></td>
                <td><input class="cell-inp" value="${esc(r.item)}" oninput="bdBudgetSet('${esc(r.id)}','item',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.totalCost ? '$'+Number(r.totalCost).toLocaleString() : '')}" oninput="bdBudgetSet('${esc(r.id)}','totalCost',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.totalQty)}" oninput="bdBudgetSet('${esc(r.id)}','totalQty',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.jzc)}" oninput="bdBudgetSet('${esc(r.id)}','jzc',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.xz)}" oninput="bdBudgetSet('${esc(r.id)}','xz',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.lk)}" oninput="bdBudgetSet('${esc(r.id)}','lk',this.value)" /></td>
                <td><input class="cell-inp" value="${esc(r.note)}" oninput="bdBudgetSet('${esc(r.id)}','note',this.value)" /></td>
              </tr>
            `).join("")}
            <tr style="background:#F4F9F6;font-weight:800;">
              <td></td>
              <td style="padding:8px 10px;">預算</td>
              <td style="padding:8px 10px;color:#92400E;" id="bdBudgetTotalVal">$${sum.toLocaleString()}</td>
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
        <span class="doc-q-num" style="min-width:48px;color:#0369A1;">示範</span>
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
    <div style="border:1.5px solid var(--border);border-radius:12px;padding:12px 14px;background:#fff;display:flex;align-items:center;justify-content:space-between;gap:12px;">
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
          <div class="tb-more-wrap" id="tbMoreToolsWrap">
            <button type="button" class="reset-btn" onclick="toggleToolbarMoreMenu(event)">更多工具 ▾</button>
            <div class="tb-more-menu" role="menu">
              <div class="tb-more-group">現場執行與經費</div>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openEscapeOpsModal();"><span>5分鐘場復＋三段提示卡</span><small>場控工具</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openBudgetModal();"><span>預算與墊款報帳</span><small>教會財務</small></button>
              ${proj.driveUrl ? `<div class="tb-more-div"></div><a class="tb-more-item" style="text-decoration:none;color:inherit;" href="${esc(proj.driveUrl)}" target="_blank" rel="noopener" onclick="closeToolbarMoreMenu();"><span>開啟原檔來源</span><small>雲端 ↗</small></a>` : ""}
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
      <button type="button" class="wb-tab" style="background:#FFF8EB;color:#92400E;border-color:#FCD34D;" onclick="openGsAddSheetModal()">＋ 新增分頁（積木）</button>
    </div>
    <div class="wb-body">
      <div class="wb-sub-title" style="margin-top:0;flex-wrap:wrap;gap:10px;">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <span style="white-space:nowrap;">工作表：<strong>${esc(sh.name)}</strong>（共 ${(sh.rows || []).length} 列 × ${sh.cols.length} 欄）</span>
          <div style="display:inline-flex;align-items:center;gap:5px;flex-wrap:wrap;">
            <button type="button" class="reset-btn" style="font-size:11.5px;padding:4px 9px;white-space:nowrap;display:inline-flex;align-items:center;gap:4px;" onclick="gsRenameSheet(${activeGenericSheetIdx})" title="重新命名此分頁">✎ 改名</button>
            <button type="button" class="reset-btn" style="font-size:11.5px;padding:4px 8px;white-space:nowrap;" onclick="gsMoveSheet(${activeGenericSheetIdx},-1)" ${activeGenericSheetIdx <= 0 ? "disabled" : ""} title="分頁往左移">←</button>
            <button type="button" class="reset-btn" style="font-size:11.5px;padding:4px 8px;white-space:nowrap;" onclick="gsMoveSheet(${activeGenericSheetIdx},1)" ${activeGenericSheetIdx >= sheets.length - 1 ? "disabled" : ""} title="分頁往右移">→</button>
            <button type="button" class="reset-btn" style="font-size:11.5px;padding:4px 9px;white-space:nowrap;display:inline-flex;align-items:center;gap:4px;color:#B91C1C;border-color:#FECACA;background:#FEF2F2;" onclick="gsDeleteSheet(${activeGenericSheetIdx})" title="刪除此分頁（支援5秒復原）">🗑️ 刪分頁</button>
          </div>
        </div>
        <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;">
          <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:5px 10px;font-size:12px;white-space:nowrap;" onclick="gsEditNote(${activeGenericSheetIdx})">📌 ${sh.note ? "編修說明條" : "＋ 說明條"}</button>
          <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:5px 10px;font-size:12px;white-space:nowrap;" onclick="gsColAdd(${activeGenericSheetIdx})">＋ 新增一欄</button>
          <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:5px 10px;font-size:12px;white-space:nowrap;" onclick="openConfirmEscapeToMaster('generic',${activeGenericSheetIdx})">⬆️ 收入密室母庫</button>
          <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:5px 11px;font-size:12px;white-space:nowrap;" onclick="gsRowAdd(${activeGenericSheetIdx})">＋ 新增一列</button>
        </div>
      </div>
      ${sh.note ? `<div style="margin:0 0 10px;padding:9px 13px;background:#EEF2FF;border:1px solid #C7D2FE;border-left:4px solid #4F46E5;border-radius:10px;font-size:12.5px;color:#312E81;display:flex;align-items:flex-start;justify-content:space-between;gap:10px;line-height:1.55;"><span>${esc(sh.note)}</span><button type="button" class="reset-btn" style="flex-shrink:0;font-size:11px;padding:2px 8px;background:#fff;" onclick="gsEditNote(${activeGenericSheetIdx})">編輯</button></div>` : ""}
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
                    return `<td class="${cIdx === 0 ? "sticky-c1" : ""}"><div style="display:flex;align-items:center;gap:4px;padding:3px 6px;"><a href="${esc(v.trim())}" target="_blank" rel="noopener" class="reset-btn" style="text-decoration:none;color:var(--primary);white-space:nowrap;padding:3px 7px;">🔗 開啟</a><input class="cell-inp" value="${esc(v)}" oninput="gsCellSet(${activeGenericSheetIdx},${rIdx},${cIdx},this.value)" /></div></td>`;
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
              <td class="sticky-c0" style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('clues','${esc(r.id)}')">✕</button></td>
              <td class="sticky-c1"><input class="cell-inp" value="${esc(r.owner)}" oninput="escRowSet('clues','${esc(r.id)}','owner',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.clue)}" oninput="escRowSet('clues','${esc(r.id)}','clue',this.value)" /></td>
              ${["s1","s2","s3","s4","s5","s6","s7","s8","letterClue","note"].map(k => `<td><textarea class="cell-ta" oninput="escRowSet('clues','${esc(r.id)}','${k}',this.value)">${esc(r[k]||"")}</textarea></td>`).join("")}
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
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('profile','${esc(r.id)}')">✕</button></td>
              <td><input class="cell-inp" value="${esc(r.k)}" oninput="escRowSet('profile','${esc(r.id)}','k',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.v)}" oninput="escRowSet('profile','${esc(r.id)}','v',this.value)" /></td>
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
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('answers','${esc(r.id)}')">✕</button></td>
              <td><input class="cell-inp" value="${esc(r.q)}" oninput="escRowSet('answers','${esc(r.id)}','q',this.value)" /></td>
              <td><input class="cell-inp" style="font-weight:700;color:var(--primary);" value="${esc(r.a)}" oninput="escRowSet('answers','${esc(r.id)}','a',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.n1)}" oninput="escRowSet('answers','${esc(r.id)}','n1',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.n2)}" oninput="escRowSet('answers','${esc(r.id)}','n2',this.value)" /></td>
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
              <td class="sticky-c0" style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('propsList','${esc(r.id)}')">✕</button></td>
              <td class="sticky-c1"><input class="cell-inp" value="${esc(r.owner)}" oninput="escRowSet('propsList','${esc(r.id)}','owner',this.value)" /></td>
              ${["clue","role","s1","s2","s3","s4","s5","s6","total"].map(k => `<td><textarea class="cell-ta" oninput="escRowSet('propsList','${esc(r.id)}','${k}',this.value)">${esc(r[k]||"")}</textarea></td>`).join("")}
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
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('borrowItems','${esc(r.id)}')">✕</button></td>
              <td><input class="cell-inp" value="${esc(r.item)}" oninput="escRowSet('borrowItems','${esc(r.id)}','item',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.claim)}" oninput="escRowSet('borrowItems','${esc(r.id)}','claim',this.value)" /></td>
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
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('${arrKey}','${esc(r.id)}')">✕</button></td>
              ${["no","time","hostA","hostB","npc","ctrl","pax","note"].map(k => `<td><input class="cell-inp" value="${esc(r[k]||"")}" oninput="escRowSet('${arrKey}','${esc(r.id)}','${k}',this.value)" /></td>`).join("")}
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
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('praise','${esc(r.id)}')">✕</button></td>
              <td><select class="cell-sel" onchange="escRowSet('praise','${esc(r.id)}','type',this.value)">${["開場白","離場","讚美"].map(o => `<option ${r.type===o?"selected":""}>${o}</option>`).join("")}</select></td>
              <td><textarea class="cell-ta" oninput="escRowSet('praise','${esc(r.id)}','male',this.value)">${esc(r.male||"")}</textarea></td>
              <td><textarea class="cell-ta" oninput="escRowSet('praise','${esc(r.id)}','female',this.value)">${esc(r.female||"")}</textarea></td>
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
              <td style="text-align:center;"><button class="row-op-btn del" onclick="escRowDel('photoCards','${esc(r.id)}')">✕</button></td>
              <td><input class="cell-inp" value="${esc(r.win||"")}" oninput="escRowSet('photoCards','${esc(r.id)}','win',this.value)" /></td>
              <td><input class="cell-inp" value="${esc(r.lose||"")}" oninput="escRowSet('photoCards','${esc(r.id)}','lose',this.value)" /></td>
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
          <div class="tb-more-wrap" id="tbMoreToolsWrap">
            <button type="button" class="reset-btn" onclick="toggleToolbarMoreMenu(event)">更多工具 ▾</button>
            <div class="tb-more-menu" role="menu">
              <div class="tb-more-group">母庫與場控工具</div>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openConfirmEscapeToMaster('native2019',activeEscapeTab);"><span>目前分頁收入密室母庫</span><small>收錄</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openEscapeOpsModal();"><span>5分鐘場復＋三段提示卡</span><small>場控工具</small></button>
              <button type="button" class="tb-more-item" onclick="closeToolbarMoreMenu();openBudgetModal();"><span>預算與墊款報帳</span><small>教會財務</small></button>
              ${w.driveUrl ? `<div class="tb-more-div"></div><a class="tb-more-item" style="text-decoration:none;color:inherit;" href="${esc(w.driveUrl)}" target="_blank" rel="noopener" onclick="closeToolbarMoreMenu();"><span>開啟原檔來源</span><small>雲端 ↗</small></a>` : ""}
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
    <button type="button" class="owner-chip ${planOwnerFilter === name ? "active" : ""}" onclick="setPlanOwnerFilter('${esc(name)}')">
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
      <div style="padding:10px 12px;border-radius:10px;margin-bottom:12px;background:#EFF6FF;border:1px solid #BFDBFE;font-size:12.5px;color:#1E3A8A;display:flex;align-items:center;justify-content:space-between;gap:10px;">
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
    ` : `<div style="font-size:13px;color:#166534;padding:6px 0;">✓ 全部道具皆已在倉庫中，無需額外採購！</div>`}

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
        <div style="font-size:18px;font-weight:800;color:#166534;margin-bottom:8px;">✅ 目前條件下已全部審核完成！</div>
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
        ${x.water ? `<span class="fast-rev-tag" style="background:#E0F2FE;color:#0369A1;">💧 會玩水</span>` : `<span class="fast-rev-tag">無水</span>`}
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
        <input id="frNoteInp" type="text" value="${esc(x.reviewNote || "")}" placeholder="例：道具太複雜請簡化、時間縮短到 5 分鐘..." onpaste="onAttachPasteEvent(event,'item','${esc(x.uid)}',true)" />
        <div style="margin-top:6px;">${(Array.isArray(x.noteImages) ? x.noteImages : []).length || true ? `<div class="cell-img-bar" style="border:1px dashed #CBD5E1;border-radius:8px;"><label class="cell-img-add">＋ 附加圖片<input type="file" accept="image/*" multiple style="display:none;" onchange="onAttachFileInput(event,'item','${esc(x.uid)}',true)" /></label>${(Array.isArray(x.noteImages) ? x.noteImages : []).map(im => `<span class="att-thumb-wrap lg" title="點擊放大"><img src="${im.dataUrl}" alt="備註附圖" onclick="openImgLightbox(this.src)" /><button type="button" class="att-thumb-del" onclick="event.stopPropagation();removeAttachedImage('item','${esc(x.uid)}','${esc(im.id)}',true)">×</button></span>`).join("")}</div>` : ""}</div>
      </div>
      <div class="fast-rev-actions">
        <button type="button" class="fast-rev-btn pass" onclick="applyFastReview('${esc(x.uid)}','pass')">✅ 審核通過</button>
        <button type="button" class="fast-rev-btn revise" onclick="applyFastReview('${esc(x.uid)}','revise')">✏️ 需修改</button>
        <button type="button" class="fast-rev-btn drop" onclick="applyFastReview('${esc(x.uid)}','drop')">✕ 暫不採用</button>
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
    <div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;padding:10px 12px;border-radius:12px;background:#F8FAFC;border:1px solid #E2E8F0;">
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
            <div style="font-size:11.5px;color:#475569;"><strong>道具：</strong>${esc(g.props || "無")}</div>
            <button type="button" class="btn btn-primary" style="margin-top:4px;padding:7px 10px;font-size:12.5px;" onclick="pickIdeaIntoProject('${esc(g.id)}')">＋ 加入本屆企劃並指派負責同工</button>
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
        <button class="btn btn-outline" style="flex:0 0 auto;padding:7px 11px;border-color:#0F766E;color:#0F766E;" onclick="exportProjectMultiSheetExcel()">匯出完整 Excel 總檔</button>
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
            <tr class="${x.riskChecked ? "row-done" : ""}" data-uid="${esc(x.uid)}" ondragstart="onPlanRowDragStart(event,'${esc(x.uid)}')" ondragover="onPlanRowDragOver(event,'${esc(x.uid)}')" ondragleave="onPlanRowDragLeave(event)" ondrop="onPlanRowDrop(event,'${esc(x.uid)}')" ondragend="onPlanRowDragEnd(event)">
              <td class="sticky-c0">
                <div class="row-ops-compact">
                  <div class="row-ops-r">
                    <span class="row-drag-handle" style="width:18px;flex-shrink:0;" title="按住拖曳調整關卡順序" aria-label="拖曳調整關卡順序" onmousedown="armPlanRowDrag(this,'${esc(x.uid)}')" onmouseup="disarmPlanRowDrag(this.closest('tr'))">⋮⋮</span>
                    <button type="button" class="row-op-btn rev-btn" style="flex:1;" title="單項聚焦審視此關（免橫向拉捲軸）" aria-label="單項聚焦審視此關" onclick="openFastReviewByUid('${esc(x.uid)}')">審</button>
                    <button type="button" class="row-op-btn more-btn" title="更多操作（帶入／複製／手機卡／回寫／刪除）" aria-label="更多操作" aria-haspopup="menu" aria-expanded="false" onclick="toggleRowActionsMenu(event, this, '${esc(x.uid)}')"><svg viewBox="0 0 24 24" width="14" height="14" fill="currentColor" stroke="none"><circle cx="12" cy="5" r="2"/><circle cx="12" cy="12" r="2"/><circle cx="12" cy="19" r="2"/></svg></button>
                  </div>
                  <div class="row-ops-r">
                    <button type="button" class="row-op-btn" style="flex:1;" title="上移" aria-label="上移" onclick="movePlanRow('${esc(x.uid)}',-1)"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="18 15 12 9 6 15"/></svg></button>
                    <button type="button" class="row-op-btn" style="flex:1;" title="下移" aria-label="下移" onclick="movePlanRow('${esc(x.uid)}',1)"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg></button>
                    <button type="button" class="row-op-btn" style="flex:1;" title="開詳細抽屜（跨組支援/編輯）" aria-label="詳細編輯" onclick="openRemixModal('${esc(x.uid)}')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg></button>
                  </div>
                </div>
              </td>
              ${schema.map((col, ci) => {
                const tdCls = ci === 0 ? "sticky-c1" : "";
                const val = x[col.key];
                if (col.type === "check") {
                  return `<td class="${tdCls}"><label class="cell-chk-wrap"><input type="checkbox" data-row="${vIdx}" data-col="${ci}" ${val ? "checked" : ""} onchange="updatePlanCell('${esc(x.uid)}','${col.key}',this.checked)" /></label></td>`;
                }
                if (col.type === "select") {
                  return `<td class="${tdCls}"><select class="cell-sel" data-row="${vIdx}" data-col="${ci}" onchange="updatePlanCell('${esc(x.uid)}','${col.key}',this.value)">${col.opts.map(o => `<option value="${esc(o)}" ${val === o ? "selected" : ""}>${esc(String(o || "").replace(/^(?:[\u{1F300}-\u{1FAFF}\u2300-\u23FF\u2600-\u27BF\uFE0F]+\s*)+/u, ""))}</option>`).join("")}</select></td>`;
                }
                if (col.type === "textarea") {
                  return `<td class="${tdCls}"><textarea class="cell-ta" data-row="${vIdx}" data-col="${ci}" placeholder="${esc(col.ph||"")}" oninput="updatePlanCell('${esc(x.uid)}','${col.key}',this.value)" onkeydown="onSheetKeyDown(event,${vIdx},${ci},true)" ${col.key === "notes" ? `onpaste="onAttachPasteEvent(event,'item','${esc(x.uid)}',false)"` : ""}>${esc(val||"")}</textarea>${col.key === "notes" ? buildInlineNoteImagesHtml(x) : ""}</td>`;
                }
                return `<td class="${tdCls}"><input class="cell-inp" type="text" data-row="${vIdx}" data-col="${ci}" value="${esc(val||"")}" placeholder="${esc(col.ph||"")}" oninput="updatePlanCell('${esc(x.uid)}','${col.key}',this.value)" onkeydown="onSheetKeyDown(event,${vIdx},${ci},false)" />${ci === 0 ? `<div style="text-align:center;">${getRowReviewBadgeHtml(x)}</div>` : ""}</td>`;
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
            <h3 class="card-title" onclick="openRemixModal('${esc(x.uid)}')">${esc(x.themeTitle || "（未命名）")}</h3>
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
        ${et === "bigday" && x.avCue ? `<div style="font-size:12.5px;color:#0369A1;"><strong>🎚️ 音控／PPT：</strong>${esc(x.avCue)}</div>` : ""}
        <div class="card-meta">
          <span>👤 ${et === "bigday" ? "主持" : "主關主"}：${esc(x.host || "待排")}</span>
          <span>🤝 搭檔：${esc(x.cohost || "無")}</span>
          <span>🎒 道具負責：${esc(x.propOwner || "待排")}</span>
        </div>
        <div class="card-actions">
          <button class="btn btn-primary" onclick="openRemixModal('${esc(x.uid)}')">✏️ 編輯詳細</button>
          <button class="btn btn-outline" onclick="copyRemixHostLine('${esc(x.uid)}')">📋 複製LINE單</button>
          <button class="btn btn-outline" onclick="writeBackToMaster('${esc(x.uid)}')">⬆️ 回寫母庫</button>
          <button class="reset-btn" onclick="removeRemixItem('${esc(x.uid)}')">移除</button>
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
          <div class="tb-more-wrap" id="tbMoreToolsWrap">
            <button type="button" class="btn btn-outline" style="flex:0 0 auto;padding:6px 12px;font-size:12.5px;background:#fff;" onclick="toggleToolbarMoreMenu(event)">更多工具 ▾</button>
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
          <div style="font-size:12px;color:#475569;line-height:1.55;">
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
    ${pureUrl ? `<div style="margin:8px 0;"><a class="btn btn-video" style="display:inline-block;width:100%;" href="${esc(pureUrl)}" target="_blank" rel="noopener">🎬 開啟參考示範影片</a></div>` : ""}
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
        <button class="btn btn-primary" style="width:100%;" onclick="saveQuickExtras('${esc(g.id)}')">儲存補充資料</button>
      </div>
    </details>
    ${typeof buildArchiveAppearanceStripHtml === "function" ? buildArchiveAppearanceStripHtml(g, true) : ""}
    ${renderSimilarGamesHtml(g)}
    ${buildRetroDetailBoxHtml(g)}
    <div class="card-actions" style="margin-top:14px;">
      <button class="btn btn-outline" onclick="copyHostBrief('${esc(g.id)}')">📋 複製母庫說明</button>
      <button class="btn btn-primary" onclick="closeModal('detailModal');forkGameToPlan('${esc(g.id)}');">🔀 改編進本屆企劃</button>
    </div>
    ${g.isCustom ? `<div class="card-actions" style="margin-top:8px;"><button class="btn btn-outline" onclick="closeModal('detailModal');openGameForm('${esc(g.id)}');">✏️ 編輯母庫</button><button class="btn btn-danger" onclick="deleteCustomGame('${esc(g.id)}')">🗑️ 刪除</button></div>` : ""}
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
        <div class="prop-chip-row" id="formPropChips">${topProps.map(t => `<button type="button" class="prop-mini ${curTags.includes(t) ? "active" : ""}" data-tag="${esc(t)}" onclick="toggleFormPropChip('${esc(t)}')">${esc(t)}</button>`).join("")}</div>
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

function exportTeamJSON() {
  const nowIso = new Date().toISOString();
  const payload = {
    version: 5,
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
  const stamp = nowIso.slice(0, 10);
  downloadBlob(JSON.stringify(payload, null, 2), `活動組資料庫備份_${stamp}_${projects.length}專案.json`, "application/json;charset=utf-8");
  safeSet("activity_last_backup_at", nowIso);
  safeSet("activity_edits_since_backup", "0");
  updateBackupReminderUI();
  if (document.getElementById("syncModal")?.classList.contains("open")) openSyncModal();
  showToast("已匯出完整備份 JSON（含母庫、各館專案、道具倉庫與出庫清單、歷屆封存、行事曆與會議記錄）！");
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
  document.getElementById("syncModalBody").innerHTML = `
    <div class="modal-header"><h2>全年度資料同步與備份</h2><button class="close-btn" onclick="closeModal('syncModal')">×</button></div>
    <div class="storage-meter">
      <div style="display:flex;justify-content:space-between;font-weight:700;color:#334155;">
        <span>本機瀏覽器儲存空間（含會議附圖）</span>
        <span>${usedKB.toLocaleString()} KB / 5,120 KB（${pct}%）</span>
      </div>
      <div class="storage-meter-bar"><div class="storage-meter-fill ${meterCls}" style="width:${pct}%"></div></div>
      <div style="font-size:11.5px;color:#64748B;">${pct >= 80 ? "空間接近上限，建議立即匯出完整 JSON 備份並清理重複大圖。" : "空間充裕，支援離線自動保存與會議截圖內嵌。"}</div>
    </div>
    <div class="sync-box" style="${needsBackup ? 'background:#FFFBEB;border-color:#FDE68A;color:#92400E;' : ''}">
      <strong>${needsBackup ? "⚠️ 備份提醒：已有 " + edits + " 筆新編輯尚未匯出備份" : "✓ 目前資料狀態良好"}</strong><br/>
      上次備份：<strong>${esc(lastLabel)}</strong>｜母庫 <strong>${GAMES.length} 款</strong>｜專案 <strong>${projects.length} 個</strong>｜道具倉庫 <strong>${(typeof propVault !== "undefined" && Array.isArray(propVault) && propVault.length) ? propVault.length : (typeof DEFAULT_PROP_VAULT_ITEMS !== "undefined" ? DEFAULT_PROP_VAULT_ITEMS.length : 0)} 項</strong>
    </div>
    <div class="sec-title">1. 匯出常駐母庫（Excel / Notion 18欄）</div>
    <button class="btn btn-primary" style="width:100%;margin-bottom:10px;" onclick="exportFullCSV()">📥 下載最新母庫 CSV（${GAMES.length} 款）</button>
    <div class="sync-box" style="background:#EFF6FF;border-color:#BFDBFE;color:#1E3A8A;margin-top:8px;">
      <strong>多人協作提醒：本機資料各自獨立，不會自動同步</strong><br/>
      每位同工在自己電腦／手機的修改都只存在該瀏覽器裡。<strong>協作標準流程：</strong>改完按「下載完整備份 JSON」傳給組長 → 組長按下方「合併隊友備份」即可安全彙整。
    </div>
    <div class="sec-title">2. 團隊協作與整包備份（含專案、母庫、道具倉庫、年度行事曆）</div>
    <button class="btn btn-primary" style="width:100%;margin-bottom:8px;" onclick="exportTeamJSON()">📤 下載備份（JSON）</button>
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
    <div class="sec-title">3. 活動組人員名單匯入與權限管理</div>
    <button class="btn btn-outline" style="width:100%;" onclick="closeModal('syncModal');openRosterModal();">開啟人員名單匯入與權限開通頁面（目前 ${typeof teamRoster !== "undefined" ? teamRoster.length : 0} 人）</button>
  `;
  document.getElementById("syncModal").classList.add("open");
}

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
  } catch (e) {}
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
            <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;color:#DC2626;" onclick="deleteOpsGroup(${gIdx})">刪除環節</button>
          </div>
        </div>
        ${(grp.items || []).length ? grp.items.map(it => `
          <div class="ops-item-row">
            <label class="chk-item ${opsChecked[it.id] ? "done" : ""}">
              <input type="checkbox" ${opsChecked[it.id] ? "checked" : ""} onchange="toggleOpsItem('${esc(it.id)}')" />
              <span><span class="chk-time">${esc(it.time)}</span>${esc(it.text)}</span>
            </label>
            <button type="button" class="ops-del-btn" title="刪除此項" onclick="deleteOpsItem(${gIdx},'${esc(it.id)}')">✕</button>
          </div>
        `).join("") : `<div style="font-size:12.5px;color:#64748B;padding:6px 2px;">尚無檢查項目，點右上角「＋ 新增項目」即可加入。</div>`}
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
          <button type="button" class="sim-card" onclick="openDetail('${esc(s.game.id)}')">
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
      <div style="font-size:15px;font-weight:800;color:#0F172A;">全站搜尋</div>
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
  } catch (e) {}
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
  const pill = document.getElementById("rosterCountPill");
  if (pill) pill.textContent = String(teamRoster.filter(m => m.enabled !== false).length);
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

function applyAccessSession(session) {
  activeAccessSession = session;
  const banner = document.getElementById("accessSessionBanner");
  const txt = document.getElementById("accessSessionText");
  const exitBtn = document.getElementById("btnExitPreview");
  const rosterBtn = document.getElementById("btnOpenRoster");
  const roBtn = document.getElementById("btnToggleReadOnly");

  if (!session) {
    if (banner) banner.classList.remove("show");
    if (exitBtn) exitBtn.style.display = "none";
    if (rosterBtn) rosterBtn.style.display = "";
    if (roBtn) roBtn.style.display = "";
    document.querySelectorAll(".hub-pill, .mbn-btn[data-mbn]").forEach(el => { el.style.display = ""; });
    // v65 boot migration: Outdoor 3 categories (HOORAY / 春日嘉年華 / 秋日嘉年華) + 2023-2026 archive + 150 大倉 props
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
  applyReadOnlyUI(safeGet("activity_readonly_mode") === "1");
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
    if (roBtn) roBtn.style.display = "none";
    if (rosterBtn && !session.isPreview) rosterBtn.style.display = "none";
  } else if (session.role === "edit") {
    applyReadOnlyUI(false);
    if (roBtn) roBtn.style.display = "";
    if (rosterBtn && !session.isPreview) rosterBtn.style.display = "none";
  } else {
    applyReadOnlyUI(false);
    if (roBtn) roBtn.style.display = "";
    if (rosterBtn) rosterBtn.style.display = "";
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
  } catch (e) {}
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
                <button type="button" class="roster-enable-btn ${m.enabled ? "on" : "off"}" onclick="toggleMemberEnabled('${esc(m.id)}')">${m.enabled ? "✓ 已開通" : "已停用"}</button>
                <span class="roster-name">${esc(m.name)}</span>
                ${m.group ? `<span class="roster-group-tag">${esc(m.group)}</span>` : ""}
                ${m.note ? `<span style="font-size:11.5px;color:var(--muted);">${esc(m.note)}</span>` : ""}
              </div>
              <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
                <select class="roster-role-sel" onchange="setMemberRole('${esc(m.id)}', this.value)">
                  <option value="admin" ${m.role === "admin" ? "selected" : ""}>管理員</option>
                  <option value="edit" ${m.role === "edit" ? "selected" : ""}>可編輯</option>
                  <option value="view" ${m.role === "view" ? "selected" : ""}>僅瀏覽</option>
                </select>
                <button type="button" class="reset-btn" style="padding:4px 9px;font-size:12px;" onclick="previewAsMember('${esc(m.id)}')">預覽視角</button>
                <button type="button" class="btn btn-primary" style="padding:5px 10px;font-size:12px;" onclick="copyMemberInviteLink('${esc(m.id)}')">複製專屬連結</button>
                <button type="button" class="reset-btn" style="padding:4px 8px;font-size:12px;color:var(--danger-fg);" onclick="deleteRosterMember('${esc(m.id)}')">移除</button>
              </div>
            </div>
            <div class="roster-hub-row">
              <span style="font-size:11.5px;font-weight:700;color:var(--muted);margin-right:2px;">開放分館：</span>
              ${ALL_HUB_KEYS.map(hk => {
                const on = (m.hubs || ALL_HUB_KEYS).includes(hk);
                return `<button type="button" class="roster-hub-chip ${on ? "on" : ""}" onclick="toggleMemberHub('${esc(m.id)}','${hk}')">${HUB_SHORT_LABELS[hk]}</button>`;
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
  const nm = propVault[idx].name || "此項目";
  if (!await uiConfirm(`確定要刪除「${nm}」嗎？`)) return;
  propVault.splice(idx, 1);
  savePropVault();
  renderPropVault();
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
  propTrip.items = propTrip.items.filter(x => x.id !== tripId);
  savePropTrip();
  renderPropVault();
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
  propTrip = { eventName: "", mode: "pick", returnFilter: "all", items: [] };
  savePropTrip();
  renderPropVault();
  showToast("已結案並清空本次活動出庫區");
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
        <button type="button" class="trip-mode-btn ${mode === "pick" ? "active" : ""}" onclick="propTrip.mode='pick';savePropTrip();renderPropVault();">🚚 領料出車模式（已打包 ${pickedCnt}/${items.length}）</button>
        <button type="button" class="trip-mode-btn ${mode === "return" ? "active" : ""}" onclick="propTrip.mode='return';savePropTrip();renderPropVault();">📦 照原箱號歸還模式（已歸還 ${returnedCnt}/${items.length}）</button>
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
        <div class="vault-empty-icon">🚚</div>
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
                    <input type="checkbox" class="trip-pick-chk" ${t.picked ? "checked" : ""} onchange="toggleTripPicked('${esc(t.id)}')" />
                  ` : ""}
                  <div style="flex:1;min-width:160px;">
                    <div style="font-weight:800;font-size:14px;color:var(--text);">${esc(t.name)}</div>
                    <div style="font-size:12px;color:var(--muted);margin-top:2px;">
                      原位：${esc(t.location)}${t.vaultQty ? `｜大倉現有 ${esc(t.vaultQty)} ${esc(t.unit || "")}` : ""}
                    </div>
                  </div>
                  <div style="display:flex;align-items:center;gap:6px;">
                    <span style="font-size:12px;color:var(--muted);">本次</span>
                    <input type="text" inputmode="numeric" class="vault-inp" style="width:62px;text-align:center;" value="${esc(t.takeQty)}" oninput="updateTripItemField('${esc(t.id)}','takeQty',this.value)" />
                    <input type="text" class="vault-inp" style="width:120px;" value="${esc(t.note || "")}" placeholder="備註（哪一關借用）" oninput="updateTripItemField('${esc(t.id)}','note',this.value)" />
                  </div>
                  ${mode === "return" ? `
                    <div class="trip-status-group">
                      <button type="button" class="trip-status-btn ${t.returnStatus === "returned" ? "on-returned" : ""}" onclick="setTripReturnStatus('${esc(t.id)}','returned')">${t.returnStatus === "returned" ? "✓ 已歸還原箱" : "已歸還"}</button>
                      <button type="button" class="trip-status-btn ${t.returnStatus === "consumed" ? "on-consumed" : ""}" onclick="setTripReturnStatus('${esc(t.id)}','consumed')">消耗用完</button>
                      <button type="button" class="trip-status-btn ${t.returnStatus === "damaged" ? "on-damaged" : ""}" onclick="setTripReturnStatus('${esc(t.id)}','damaged')">損壞待修</button>
                    </div>
                  ` : `
                    <button type="button" class="reset-btn" style="padding:4px 8px;color:var(--danger-fg);" onclick="removeTripItem('${esc(t.id)}')" title="移出本次分區">✕</button>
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
        📦 大倉總庫存 <span class="v-badge">${totalItems}</span>
      </button>
      <button type="button" class="vault-subtab ${vaultSubTab === "trip" ? "active" : ""}" onclick="vaultSubTab='trip';renderPropVault();">
        🚚 本次活動出庫／歸還區 <span class="v-badge">${tripCount}</span>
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
            ${m.formUrl ? `<a class="reset-btn" style="text-decoration:none;color:var(--primary);background:var(--primary-light);" href="${esc(m.formUrl)}" target="_blank" rel="noopener">🔗 開啟表單連結</a>` : ""}
            <button type="button" class="reset-btn" onclick="copyActiveMeetingText()">📋 複製整篇紀錄</button>
            <button type="button" class="reset-btn" style="color:var(--danger-fg);" onclick="deleteActiveMeeting()">刪除</button>
          </div>
        ` : ""}
      </div>
      ${!m ? `
        <div style="text-align:center;padding:34px 16px;color:var(--muted);">
          <div style="font-size:32px;margin-bottom:6px;">📝</div>
          <div style="font-weight:700;color:#0F172A;margin-bottom:6px;">本活動目前尚無會議記錄</div>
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
  if (!await uiConfirm(`確定刪除「${calendarEvents[idx].title || "此活動"}」？`)) return;
  calendarEvents.splice(idx, 1);
  saveCalendar();
  renderAnnualCalendar();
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
                <div class="cal-ev-chip t-${esc(ev.type)}" onclick="calViewMode='table';calSearch='${esc(ev.title)}';renderAnnualCalendar();" title="點擊於總表編輯此活動與負責人">
                  <div class="cal-ev-title">
                    <span>${esc(ev.title)}</span>
                    <span style="font-size:11px;color:#64748B;white-space:nowrap;">${esc(ev.date || "")}</span>
                  </div>
                  <div class="cal-ev-meta">
                    <span><strong>👤 負責：${esc(ev.lead || "待指派")}</strong></span>
                    <span>${esc(ev.status || "")}</span>
                  </div>
                  <div class="cal-ev-meta" style="margin-top:4px;align-items:center;">
                    <span>${ev.venue ? `📍 ${esc(ev.venue)}` : ""}</span>
                    <button type="button" class="cal-ev-jump" onclick="event.stopPropagation();jumpCalToHub('${esc(ev.type)}')" title="直接前往對應分館">↗ 前往${esc(tMeta.label)}</button>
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
                <select class="vault-inp" onchange="updateCalEvent('${esc(ev.id)}','month',this.value);renderAnnualCalendar();">
                  ${Array.from({length:12}, (_,i) => `<option value="${i+1}" ${Number(ev.month)===(i+1)?"selected":""}>${i+1}月</option>`).join("")}
                </select>
              </td>
              <td><input class="vault-inp" value="${esc(ev.date || "")}" placeholder="04/17" oninput="updateCalEvent('${esc(ev.id)}','date',this.value)" /></td>
              <td>
                <select class="vault-inp" onchange="updateCalEvent('${esc(ev.id)}','type',this.value)">
                  ${CAL_TYPES.map(t => `<option value="${t.key}" ${ev.type===t.key?"selected":""}>${t.label}</option>`).join("")}
                </select>
              </td>
              <td><input class="vault-inp" style="font-weight:700;" value="${esc(ev.title || "")}" placeholder="活動名稱..." oninput="updateCalEvent('${esc(ev.id)}','title',this.value)" /></td>
              <td><input class="vault-inp" style="font-weight:700;color:var(--primary);" value="${esc(ev.lead || "")}" placeholder="主要負責人..." oninput="updateCalEvent('${esc(ev.id)}','lead',this.value)" /></td>
              <td><input class="vault-inp" value="${esc(ev.coLead || "")}" placeholder="副召/協辦..." oninput="updateCalEvent('${esc(ev.id)}','coLead',this.value)" /></td>
              <td><input class="vault-inp" value="${esc(ev.programLead || "")}" placeholder="關卡/節目..." oninput="updateCalEvent('${esc(ev.id)}','programLead',this.value)" /></td>
              <td><input class="vault-inp" value="${esc(ev.opsLead || "")}" placeholder="道具/場控..." oninput="updateCalEvent('${esc(ev.id)}','opsLead',this.value)" /></td>
              <td><input class="vault-inp" value="${esc(ev.venue || "")}" placeholder="地點..." oninput="updateCalEvent('${esc(ev.id)}','venue',this.value)" /></td>
              <td>
                <select class="vault-inp" onchange="updateCalEvent('${esc(ev.id)}','status',this.value)">
                  ${CAL_STATUSES.map(s => `<option ${ev.status===s?"selected":""}>${s}</option>`).join("")}
                </select>
              </td>
              <td><input class="vault-inp" value="${esc(ev.notes || "")}" placeholder="備註..." oninput="updateCalEvent('${esc(ev.id)}','notes',this.value)" /></td>
              <td style="white-space:nowrap;">
                <button type="button" class="reset-btn" style="padding:4px 7px;color:var(--primary);" onclick="jumpCalToHub('${esc(ev.type)}')" title="前往對應活動館">↗</button>
                <button type="button" class="reset-btn" style="padding:4px 7px;color:var(--danger-fg);" onclick="deleteCalEvent('${esc(ev.id)}')" title="刪除">✕</button>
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
        <select class="sort-select" style="min-width:105px;flex:0 0 auto;background:#fff;" onchange="calYear=this.value;renderAnnualCalendar()">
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

// --- v23 Global Minimalist Vector SVG Icon System (replaces all UI emojis) ---
const _svg = (body, cls = "") =>
  `<span class="ui-ic${cls ? " " + cls : ""}" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${body}</svg></span>`;
const _dot = (cls) => `<span class="ui-dot ${cls}" aria-hidden="true"></span>`;

const UI_ICON_MAP = {
  // Status dots & checkmarks
  "🟢": _dot("dot-green"),
  "🟡": _dot("dot-amber"),
  "🔴": _dot("dot-red"),
  "✅": _svg('<circle cx="12" cy="12" r="9" fill="currentColor" fill-opacity="0.14"/><path d="M8.5 12.5l2.3 2.3 4.7-5.3"/>', "ic-green"),
  "⚠️": _svg('<path d="M10.3 3.8L1.8 18.5A2 2 0 0 0 3.5 21.5h17a2 2 0 0 0 1.7-3L13.7 3.8a2 2 0 0 0-3.4 0z" fill="currentColor" fill-opacity="0.14"/><path d="M12 9v4"/><circle cx="12" cy="17" r="0.6" fill="currentColor"/>', "ic-amber"),
  "⚠":  _svg('<path d="M10.3 3.8L1.8 18.5A2 2 0 0 0 3.5 21.5h17a2 2 0 0 0 1.7-3L13.7 3.8a2 2 0 0 0-3.4 0z" fill="currentColor" fill-opacity="0.14"/><path d="M12 9v4"/><circle cx="12" cy="17" r="0.6" fill="currentColor"/>', "ic-amber"),
  "⏳": _svg('<path d="M6 2h12"/><path d="M6 22h12"/><path d="M7 2v4.5a5 5 0 0 0 5 5 5 5 0 0 0 5-5V2"/><path d="M7 22v-4.5a5 5 0 0 1 5-5 5 5 0 0 1 5 5V22"/>', "ic-amber"),

  // Hubs & pillars
  "🌳": _svg('<path d="M12 3L4 19h16L12 3z" fill="currentColor" fill-opacity="0.15"/><path d="M12 3v16"/><path d="M2 19h20"/>', "ic-green"),
  "🔥": _svg('<path d="M12 3c.5 4-3 6-3 10a5 5 0 0 0 10 0c0-3-2-5-3-7-1 1.5-2 2-2 2s.5-2.5-2-5z" fill="currentColor" fill-opacity="0.16"/>', "ic-rose"),
  "🎤": _svg('<rect x="9" y="3" width="6" height="11" rx="3" fill="currentColor" fill-opacity="0.16"/><path d="M5 11a7 7 0 0 0 14 0"/><path d="M12 18v3"/><path d="M8.5 21h7"/>', "ic-rose"),
  "🔐": _svg('<circle cx="8.5" cy="14.5" r="4.5" fill="currentColor" fill-opacity="0.15"/><path d="M12 11l7.5-7.5"/><path d="M16.5 6.5l2.5 2.5"/><path d="M14 9l2 2"/>', "ic-violet"),
  "🔑": _svg('<circle cx="8.5" cy="14.5" r="4.5" fill="currentColor" fill-opacity="0.15"/><path d="M12 11l7.5-7.5"/><path d="M16.5 6.5l2.5 2.5"/>', "ic-violet"),
  "🧰": _svg('<rect x="3" y="7" width="18" height="13" rx="2.5" fill="currentColor" fill-opacity="0.15"/><path d="M8 7V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><path d="M3 12h18"/><path d="M10 12v2h4v-2"/>', "ic-amber"),
  "🎒": _svg('<rect x="5" y="6" width="14" height="15" rx="3" fill="currentColor" fill-opacity="0.14"/><path d="M9 6V4a3 3 0 0 1 6 0v2"/><path d="M5 13h14"/>', "ic-amber"),
  "📅": _svg('<rect x="3" y="4.5" width="18" height="16.5" rx="2.5" fill="currentColor" fill-opacity="0.14"/><path d="M3 9.5h18"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/>', "ic-blue"),
  "🗓️": _svg('<rect x="3" y="4.5" width="18" height="16.5" rx="2.5" fill="currentColor" fill-opacity="0.14"/><path d="M3 9.5h18"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/>', "ic-blue"),
  "🗓": _svg('<rect x="3" y="4.5" width="18" height="16.5" rx="2.5" fill="currentColor" fill-opacity="0.14"/><path d="M3 9.5h18"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/>', "ic-blue"),

  // Core UI actions & navigation
  "✨": _svg('<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8L12 3z" fill="currentColor" fill-opacity="0.16"/>', "ic-amber"),
  "📚": _svg('<path d="M4 5.5A2.5 2.5 0 0 1 6.5 3H20v17H6.5A2.5 2.5 0 0 1 4 17.5v-12z" fill="currentColor" fill-opacity="0.13"/><path d="M4 17.5A2.5 2.5 0 0 1 6.5 15H20"/>'),
  "🎯": _svg('<circle cx="12" cy="12" r="9" fill="currentColor" fill-opacity="0.12"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.5" fill="currentColor"/>'),
  "📋": _svg('<rect x="5" y="4" width="14" height="17" rx="2" fill="currentColor" fill-opacity="0.12"/><path d="M9 4V3a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v1"/><path d="M9 10h6"/><path d="M9 14h6"/>'),
  "📝": _svg('<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z" fill="currentColor" fill-opacity="0.12"/><path d="M14 3v6h6"/><path d="M8 13h8"/><path d="M8 17h5"/>'),
  "📄": _svg('<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z" fill="currentColor" fill-opacity="0.12"/><path d="M14 3v6h6"/>'),
  "📂": _svg('<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z" fill="currentColor" fill-opacity="0.14"/>'),
  "📊": _svg('<path d="M4 20h16"/><rect x="6" y="11" width="3" height="9" rx="1" fill="currentColor" fill-opacity="0.2"/><rect x="10.5" y="6" width="3" height="14" rx="1" fill="currentColor" fill-opacity="0.2"/><rect x="15" y="13" width="3" height="7" rx="1" fill="currentColor" fill-opacity="0.2"/>'),
  "🃏": _svg('<rect x="4" y="4" width="16" height="16" rx="2.5" fill="currentColor" fill-opacity="0.12"/><path d="M4 10h16"/><path d="M10 10v10"/>'),
  "💡": _svg('<path d="M9 18h6"/><path d="M10 21h4"/><path d="M12 3a6 6 0 0 0-3.5 10.9c.7.5 1 1.2 1 2.1h5c0-.9.3-1.6 1-2.1A6 6 0 0 0 12 3z" fill="currentColor" fill-opacity="0.16"/>', "ic-amber"),
  "✏️": _svg('<path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4 11.5-11.5z" fill="currentColor" fill-opacity="0.14"/>'),
  "✏":  _svg('<path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4 11.5-11.5z" fill="currentColor" fill-opacity="0.14"/>'),
  "⬆️": _svg('<path d="M12 19V5"/><path d="M6 11l6-6 6 6"/>', "ic-blue"),
  "⬆":  _svg('<path d="M12 19V5"/><path d="M6 11l6-6 6 6"/>', "ic-blue"),
  "📥": _svg('<path d="M12 3v12"/><path d="M7 10l5 5 5-5"/><path d="M4 19h16"/>'),
  "📤": _svg('<path d="M12 15V3"/><path d="M7 8l5-5 5 5"/><path d="M4 19h16"/>'),
  "💾": _svg('<path d="M5 4h11l3 3v13H5V4z" fill="currentColor" fill-opacity="0.12"/><path d="M8 4v5h7V4"/><rect x="8" y="13" width="8" height="7"/>'),
  "🔍": _svg('<circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/>'),
  "🔄": _svg('<path d="M20 11a8 8 0 0 0-14.5-4.5"/><path d="M4 4v4h4"/><path d="M4 13a8 8 0 0 0 14.5 4.5"/><path d="M20 20v-4h-4"/>'),
  "🔀": _svg('<path d="M16 3h5v5"/><path d="M4 20L21 3"/><path d="M21 16v5h-5"/><path d="M15 15l6 6"/><path d="M4 4l5 5"/>'),
  "🔗": _svg('<path d="M10 13a5 5 0 0 0 7.5.5l2-2a5 5 0 0 0-7-7l-1.5 1.5"/><path d="M14 11a5 5 0 0 0-7.5-.5l-2 2a5 5 0 0 0 7 7l1.5-1.5"/>'),

  // Attributes & metadata
  "💧": _svg('<path d="M12 3s-6 6.8-6 11a6 6 0 0 0 12 0c0-4.2-6-11-6-11z" fill="currentColor" fill-opacity="0.2"/>', "ic-sky"),
  "👤": _svg('<circle cx="12" cy="8" r="4" fill="currentColor" fill-opacity="0.15"/><path d="M4.5 20a7.5 7.5 0 0 1 15 0"/>'),
  "👥": _svg('<circle cx="9" cy="8" r="3.5" fill="currentColor" fill-opacity="0.15"/><path d="M2.5 19.5a6.5 6.5 0 0 1 13 0"/><circle cx="17" cy="9" r="2.5"/><path d="M17.5 14a5 5 0 0 1 4 5"/>'),
  "🤝": _svg('<path d="M16 11l3-3a2.5 2.5 0 0 0-3.5-3.5L13 7"/><path d="M8 11L5 8a2.5 2.5 0 0 1 3.5-3.5L12 8"/><path d="M7 13l4 4a2 2 0 0 0 2.8 0l4.2-4.2"/>'),
  "📍": _svg('<path d="M12 21s-6.5-5.6-6.5-11a6.5 6.5 0 1 1 13 0c0 5.4-6.5 11-6.5 11z" fill="currentColor" fill-opacity="0.16"/><circle cx="12" cy="10" r="2.2"/>', "ic-rose"),
  "🗺️": _svg('<path d="M3 6l6-2 6 2 6-2v14l-6 2-6-2-6 2V6z" fill="currentColor" fill-opacity="0.12"/><path d="M9 4v14"/><path d="M15 6v14"/>'),
  "🗺": _svg('<path d="M3 6l6-2 6 2 6-2v14l-6 2-6-2-6 2V6z" fill="currentColor" fill-opacity="0.12"/><path d="M9 4v14"/><path d="M15 6v14"/>'),
  "🏷️": _svg('<path d="M3 10V4a1 1 0 0 1 1-1h6l10 10-7 7L3 10z" fill="currentColor" fill-opacity="0.14"/><circle cx="7.5" cy="7.5" r="1.2" fill="currentColor"/>'),
  "🏷": _svg('<path d="M3 10V4a1 1 0 0 1 1-1h6l10 10-7 7L3 10z" fill="currentColor" fill-opacity="0.14"/><circle cx="7.5" cy="7.5" r="1.2" fill="currentColor"/>'),
  "🎭": _svg('<circle cx="12" cy="12" r="9" fill="currentColor" fill-opacity="0.12"/><path d="M8.5 14.5s1.2 2 3.5 2 3.5-2 3.5-2"/><circle cx="9" cy="10" r="1" fill="currentColor"/><circle cx="15" cy="10" r="1" fill="currentColor"/>'),
  "🎬": _svg('<rect x="3" y="6" width="18" height="14" rx="2" fill="currentColor" fill-opacity="0.14"/><path d="M3 10h18"/><path d="M7 6l2 4"/><path d="M13 6l2 4"/>'),
  "📸": _svg('<rect x="3" y="6" width="18" height="14" rx="2.5" fill="currentColor" fill-opacity="0.14"/><path d="M8 6l1.5-2h5L16 6"/><circle cx="12" cy="13" r="3.2"/>'),
  "🛠️": _svg('<path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L4 17l3 3 5.3-5.3a4 4 0 0 0 5.4-5.4l-2.2 2.2-2.2-2.2 1.4-3z" fill="currentColor" fill-opacity="0.14"/>'),
  "🛠": _svg('<path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L4 17l3 3 5.3-5.3a4 4 0 0 0 5.4-5.4l-2.2 2.2-2.2-2.2 1.4-3z" fill="currentColor" fill-opacity="0.14"/>'),
  "⚡": _svg('<path d="M13 2L4 14h7l-1 8 9-12h-7l1-8z" fill="currentColor" fill-opacity="0.18"/>', "ic-amber"),
  "🕒": _svg('<circle cx="12" cy="12" r="9" fill="currentColor" fill-opacity="0.12"/><path d="M12 7v5l3 2"/>'),
  "⛰️": _svg('<path d="M3 19l6-11 4 7 3-4 5 8H3z" fill="currentColor" fill-opacity="0.14"/>'),
  "⛰": _svg('<path d="M3 19l6-11 4 7 3-4 5 8H3z" fill="currentColor" fill-opacity="0.14"/>'),
  "🕊️": _svg('<path d="M12 3l2.2 6.2L20 11l-5.8 2L12 19l-2.2-6L4 11l5.8-1.8L12 3z" fill="currentColor" fill-opacity="0.16"/>', "ic-amber"),
  "🎄": _svg('<path d="M12 3l6 10H6l6-10z" fill="currentColor" fill-opacity="0.16"/><path d="M5 18l7-7 7 7H5z" fill="currentColor" fill-opacity="0.16"/><path d="M12 18v3"/>', "ic-green"),
  "📌": _svg('<path d="M12 17v5"/><path d="M7 4h10l-1 5 2 3H6l2-3-1-5z" fill="currentColor" fill-opacity="0.15"/>', "ic-rose"),
  "🎉": _svg('<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8L12 3z" fill="currentColor" fill-opacity="0.16"/>', "ic-rose"),
  "💬": _svg('<path d="M21 11.5a8.5 8.5 0 0 1-12.3 7.6L4 20l1.1-4.3A8.5 8.5 0 1 1 21 11.5z" fill="currentColor" fill-opacity="0.14"/>')
,
  "🗑️": _svg('<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>'),
  "🗑": _svg('<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>'),
  "🎚️": _svg('<line x1="4" y1="21" x2="4" y2="14"/><line x1="4" y1="10" x2="4" y2="3"/><line x1="12" y1="21" x2="12" y2="12"/><line x1="12" y1="8" x2="12" y2="3"/><line x1="20" y1="21" x2="20" y2="16"/><line x1="20" y1="12" x2="20" y2="3"/><line x1="1" y1="14" x2="7" y2="14"/><line x1="9" y1="8" x2="15" y2="8"/><line x1="17" y1="16" x2="23" y2="16"/>'),
  "🎚": _svg('<line x1="4" y1="21" x2="4" y2="14"/><line x1="4" y1="10" x2="4" y2="3"/><line x1="12" y1="21" x2="12" y2="12"/><line x1="12" y1="8" x2="12" y2="3"/><line x1="20" y1="21" x2="20" y2="16"/><line x1="20" y1="12" x2="20" y2="3"/><line x1="1" y1="14" x2="7" y2="14"/><line x1="9" y1="8" x2="15" y2="8"/><line x1="17" y1="16" x2="23" y2="16"/>'),
  "📱": _svg('<rect x="5" y="2" width="14" height="20" rx="2" ry="2"/><line x1="12" y1="18" x2="12.01" y2="18"/>'),
  "🧩": _svg('<path d="M19.439 7.85c-.049.322.059.648.289.878l1.568 1.568c.47.47.706 1.087.706 1.704s-.235 1.233-.706 1.704l-1.611 1.611a.98.98 0 0 1-.837.276c-.47-.07-.802-.48-.968-.925a2.501 2.501 0 1 0-3.214 3.214c.446.166.855.497.925.968a.979.979 0 0 1-.276.837l-1.61 1.61a2.404 2.404 0 0 1-1.705.707 2.402 2.402 0 0 1-1.704-.706l-1.568-1.568a1.026 1.026 0 0 0-.877-.29c-.493.074-.84.504-1.02.968a2.5 2.5 0 1 1-3.237-3.237c.464-.18.894-.527.967-1.02a1.026 1.026 0 0 0-.289-.877l-1.568-1.568A2.402 2.402 0 0 1 1.998 12c0-.617.236-1.234.706-1.704L4.23 8.77c.24-.24.581-.353.917-.303.515.077.877.528 1.073 1.01a2.5 2.5 0 1 0 3.259-3.259c-.482-.196-.933-.558-1.01-1.073-.05-.336.062-.676.303-.917l1.525-1.525A2.402 2.402 0 0 1 12 1.998c.617 0 1.234.236 1.704.706l1.568 1.568c.23.23.556.338.877.29.493-.074.84-.504 1.02-.968a2.5 2.5 0 1 1 3.237 3.237c-.464.18-.894.527-.967 1.02Z"/>')
};

const _UI_EMOJI_KEYS = Object.keys(UI_ICON_MAP).sort((a, b) => b.length - a.length);
const _UI_EMOJI_RE = new RegExp(_UI_EMOJI_KEYS.map(k => k.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|"), "g");
const _SKIP_EMOJI_TAGS = new Set(["SCRIPT", "STYLE", "TEXTAREA", "INPUT", "SELECT", "OPTION", "SVG", "CODE", "PRE"]);

let _emojiUpgradeLock = false;
function upgradeEmojisInDOM(root) {
  if (_emojiUpgradeLock || typeof document === "undefined" || typeof document.createTreeWalker !== "function") return;
  _emojiUpgradeLock = true;
  try {
    const target = root || document.body;
    if (!target) return;
    const walker = document.createTreeWalker(target, 4 /* NodeFilter.SHOW_TEXT */);
    const nodes = [];
    let n;
    while ((n = walker.nextNode())) {
      if (!n.nodeValue || !_UI_EMOJI_RE.test(n.nodeValue)) continue;
      _UI_EMOJI_RE.lastIndex = 0;
      let p = n.parentNode;
      let skip = false;
      while (p && p.nodeType === 1) {
        if (_SKIP_EMOJI_TAGS.has(p.tagName) || (p.getAttribute && p.getAttribute("contenteditable") === "true") || (p.classList && p.classList.contains("ui-ic"))) { skip = true; break; }
        p = p.parentNode;
      }
      if (!skip) nodes.push(n);
    }
    nodes.forEach(textNode => {
      const text = textNode.nodeValue;
      if (!text) return;
      const frag = document.createDocumentFragment();
      let last = 0;
      _UI_EMOJI_RE.lastIndex = 0;
      let match;
      while ((match = _UI_EMOJI_RE.exec(text)) !== null) {
        if (match.index > last) frag.appendChild(document.createTextNode(text.slice(last, match.index)));
        const wrap = document.createElement("span");
        wrap.innerHTML = UI_ICON_MAP[match[0]] || match[0];
        while (wrap.firstChild) frag.appendChild(wrap.firstChild);
        last = match.index + match[0].length;
      }
      if (last < text.length) frag.appendChild(document.createTextNode(text.slice(last)));
      if (textNode.parentNode) textNode.parentNode.replaceChild(frag, textNode);
    });
  } finally {
    _emojiUpgradeLock = false;
  }
}

function initEmojiIconObserver() {
  upgradeEmojisInDOM(document.body);
  if (typeof MutationObserver === "undefined" || !document.body) return;
  let rafPending = false;
  const obs = new MutationObserver(() => {
    if (_emojiUpgradeLock || rafPending) return;
    rafPending = true;
    setTimeout(() => {
      rafPending = false;
      upgradeEmojisInDOM(document.body);
    }, 0);
  });
  obs.observe(document.body, { childList: true, subtree: true, characterData: true });
}

/* === v28: Centralized Meeting Notes Archive (會議記錄庫) === */
const MEETING_ARCHIVE_KEY = "activity_meetings_archive_v1";
const MEETING_CATS = ["全部", "嘉年華", "HOORAY", "BIG DAY", "密室逃脫", "組務例會"];

const DEFAULT_MEETING_ARCHIVE = [
  {
    id: "ma_seed_hfy_0503",
    title: "2. 0503 HFY大地遊戲會議記錄",
    date: "2026-05-03",
    category: "HOORAY",
    projectId: "",
    projectName: "HOORAY 營會（HFY 大地遊戲）",
    nextMeeting: "6/22",
    attendees: "活動組（感謝琪提案）",
    formUrl: "https://pse.is/7mra69",
    sourceMeetingId: "",
    summary: `【開場設定】
開場角色：史蒂芬

【五大村莊】
雪地（白）、叢林（綠）、平原（藍）、莽原（紅）、沙漠（黃）

【大對抗規則】
・限時 20 分鐘內；時段：2:45 / 3:15 / 3:45 / 4:15 / 4:45
・名次獎勵：第一名 3 顆終界之眼、第二名 2 顆、第三名 1 顆、第四五名 2 顆綠寶石
・陣亡機制：輸家回重生點領取 HP 魔鬼氈，並大喊「ＸＸ村莊，重生！」

【15 關闖關】
・贏 5 顆綠寶石、輸 2 顆綠寶石

【商店＆特殊機制】
・福音鞋 15 金幣、護心鏡 6 金幣、皇冠 99 金幣（限量 5 個）、一番賞
・流浪商人直播特價

【回家作業（5 項）＆道具清單（8 項）】
・依分組完成關卡規則微調與道具盤點，下次開會（6/22）前填寫表單：https://pse.is/7mra69`
  },
  {
    id: "ma_seed_bigday_0907",
    title: "09/07 開學 BIG DAY【腦筋急轉彎－開學版】會議記錄",
    date: "2026-09-07",
    category: "BIG DAY",
    projectId: "",
    projectName: "09/07 開學 BIG DAY【腦筋急轉彎－開學版】",
    nextMeeting: "",
    attendees: "活動組・BIG DAY 企劃團隊",
    formUrl: "https://docs.google.com/document/d/1y1qktQpyZEY2qnoD30Ujlh7iFmxsnVigYsZNFRn4MhE/edit?usp=sharing",
    sourceMeetingId: "",
    summary: `【主題】腦筋急轉彎－開學版
【原始會議文件】https://docs.google.com/document/d/1y1qktQpyZEY2qnoD30Ujlh7iFmxsnVigYsZNFRn4MhE/edit?usp=sharing

【重點備忘】
・完整節目企劃與分組分工收錄於「BIG DAY 館」原格式企劃書。
・後續開學 BIG DAY 檢討或延續討論可直接補充於此篇紀錄。`
  }
];

let meetingArchive = (() => {
  try {
    const raw = safeGet(MEETING_ARCHIVE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length) return parsed;
    }
  } catch (e) {}
  return JSON.parse(JSON.stringify(DEFAULT_MEETING_ARCHIVE));
})();

let maFilterCat = "全部";
let maSearchQuery = "";
let activeArchiveMeetingId = meetingArchive[0] ? meetingArchive[0].id : "";

function saveMeetingArchive() {
  safeSet(MEETING_ARCHIVE_KEY, JSON.stringify(meetingArchive));
  if (typeof markWorkspaceEdited === "function") markWorkspaceEdited();
}

function normalizeMeetingDate(dStr) {
  if (!dStr) return new Date().toISOString().slice(0, 10);
  const s = String(dStr).trim().replace(/\//g, "-");
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if (/^\d{2}-\d{2}$/.test(s)) return new Date().getFullYear() + "-" + s;
  return new Date().toISOString().slice(0, 10);
}

function meetingObjToPlainText(m) {
  if (!m) return "";
  if (Array.isArray(m.sections) && m.sections.length) {
    return m.sections
      .filter(s => (s.body || "").trim())
      .map(s => `【${s.title}】\n${s.body.trim()}`)
      .join("\n\n");
  }
  return (m.body || m.summary || "").trim();
}

function guessMeetingCategory(proj) {
  if (!proj) return "組務例會";
  if (proj.eventType === "hooray" || /HOORAY|HFY/i.test(proj.name || "")) return "HOORAY";
  if (proj.eventType === "carnival" || /嘉年華|音樂公園/i.test(proj.name || "")) return "嘉年華";
  if (proj.hub === "bigday" || proj.eventType === "bigday") return "BIG DAY";
  if (proj.hub === "escape" || proj.eventType === "escape") return "密室逃脫";
  return "組務例會";
}

function syncMeetingToArchive(proj, m) {
  if (!m || !m.id) return;
  const rHtml = getMeetingRichHtml(m);
  const text = m.richHtml ? richHtmlToPlainText(m.richHtml) : meetingObjToPlainText(m);
  const existing = meetingArchive.find(x => x.sourceMeetingId === m.id || x.id === ("ma_" + m.id));
  const payload = {
    id: existing ? existing.id : ("ma_" + m.id),
    title: m.title || "未命名會議記錄",
    date: normalizeMeetingDate(m.date),
    category: existing ? existing.category : guessMeetingCategory(proj),
    projectId: proj ? proj.id : "",
    projectName: proj ? proj.name : "",
    nextMeeting: m.nextMeeting || "",
    attendees: m.attendees || (proj && proj.lead) || "",
    formUrl: m.formUrl || "",
    sourceMeetingId: m.id,
    richHtml: rHtml,
    parkingLot: Array.isArray(m.parkingLot) ? m.parkingLot : (existing && Array.isArray(existing.parkingLot) ? existing.parkingLot : []),
    summary: text,
    updatedAt: new Date().toISOString()
  };
  if (existing) {
    Object.assign(existing, payload);
  } else {
    meetingArchive.unshift(payload);
  }
  saveMeetingArchive();
}

function getFilteredArchiveMeetings() {
  const q = (maSearchQuery || "").trim().toLowerCase();
  return meetingArchive
    .filter(m => {
      if (maFilterCat !== "全部" && m.category !== maFilterCat) return false;
      if (!q) return true;
      const hay = `${m.title} ${m.category} ${m.projectName} ${m.attendees} ${m.nextMeeting} ${m.summary}`.toLowerCase();
      return hay.includes(q);
    })
    .sort((a, b) => String(b.date || "").localeCompare(String(a.date || "")));
}

/* === v67: STANDALONE HISTORICAL ARCHIVES HUB (2017-2026) === */
const CUSTOM_ARCHIVES_KEY = "activity_custom_archives_v1";
const ARCHIVE_PATCHES_KEY = "activity_archive_patches_v1";
let arcCategoryFilter = "all";
let arcSearchQuery = "";
let arcWaterOnly = false;
let arcSelectedId = "";
let arcSearchTimer = null;
const arcExpandedUids = new Set();

function loadCustomArchives() {
  try {
    const raw = safeGet(CUSTOM_ARCHIVES_KEY);
    const parsed = raw ? JSON.parse(raw) : [];
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) { return []; }
}
function saveCustomArchives(list) {
  safeSet(CUSTOM_ARCHIVES_KEY, JSON.stringify(list));
  invalidateArcMatchCache();
}
function loadArchivePatches() {
  try {
    const raw = safeGet(ARCHIVE_PATCHES_KEY);
    const parsed = raw ? JSON.parse(raw) : {};
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch (e) { return {}; }
}
function saveArchivePatches(map) {
  safeSet(ARCHIVE_PATCHES_KEY, JSON.stringify(map));
  invalidateArcMatchCache();
}
function applyArchivePatchToEvent(ev, patch) {
  if (!patch) return ev;
  const copy = JSON.parse(JSON.stringify(ev));
  if (patch.driveUrl) copy.driveUrl = patch.driveUrl;
  if (patch.sourceFile) copy.sourceFile = patch.sourceFile;
  if (patch.theme) copy.theme = patch.theme;
  if (Array.isArray(patch.extraItems) && patch.extraItems.length) {
    if (!Array.isArray(copy.items)) copy.items = [];
    patch.extraItems.forEach(ext => {
      const extKey = normGameKey(ext.themeTitle || ext.sourceName);
      const existing = extKey.length >= 2
        ? copy.items.find(it => normGameKey(it.themeTitle || it.sourceName) === extKey)
        : null;
      if (existing) {
        ["hostTitle", "host", "cohost", "ideaOwner", "mode", "duration", "briefRule", "steps", "script", "props", "notes"].forEach(k => {
          if (ext[k] && (!existing[k] || String(existing[k]).trim() === "" || String(existing[k]).includes("未填寫"))) {
            existing[k] = ext[k];
          }
        });
        if (ext.water) existing.water = true;
      } else {
        copy.items.push(ext);
      }
    });
  }
  copy._hasSupplement = true;
  return copy;
}
function buildBridgedBigDayAndEscapeArchives() {
  const builtInHistEscape = [
    { id: "proj_escape_2025", eventType: "escape", name: "密室逃脫總檔案（破譯）", archiveDate: "2025-06-14", eventDate: "2025/06/14", theme: "破譯（齊譯國 vs 欸勒密）", eventTag: "2025", venue: "教會教室（破譯室）", escSheets: ESCAPE_2025_SHEETS, driveUrl: ESCAPE_2025_URL },
    { id: "proj_escape_2024", eventType: "escape", name: "密室逃脫總檔案（Willson 的夢境）", archiveDate: "2024-06-15", eventDate: "2024/06/15", theme: "Willson 的夢境", eventTag: "2024", venue: "教會（Willson的房間／黑玻璃區）", escSheets: ESCAPE_2024_SHEETS, driveUrl: ESCAPE_2024_URL },
    { id: "proj_escape_2023", eventType: "escape", name: "密室逃脫（案610：郝襄虹偵探推理案）", archiveDate: "2023-06-17", eventDate: "2023/06/17", theme: "案610：女星命案偵探推理", eventTag: "2023", venue: "教會教室（命案現場）", escSheets: ESCAPE_2023_SHEETS, driveUrl: ESCAPE_2023_URL },
    { id: "proj_escape_2019", eventType: "escape", name: "密室逃脫-愛情鐘點戰 宅の戀", archiveDate: "2019-06-15", eventDate: "2019/06/15", theme: "愛情鐘點戰 宅の戀", eventTag: "2019", venue: "教會牧師辦公室（宅宅房間）", escWb: defaultEscape2019Workbook(), driveUrl: ESCAPE_2019_URL }
  ];
  const liveBd = ((typeof projects !== "undefined" && Array.isArray(projects) && projects.length)
    ? projects : (typeof defaultProjects === "function" ? defaultProjects() : []))
    .filter(p => p && p.eventType === "bigday");
  const srcProjs = [...liveBd, ...builtInHistEscape];
  const out = [];
  srcProjs.forEach(p => {
    if (!p || (p.eventType !== "bigday" && p.eventType !== "escape")) return;
    const yrMatch = String(p.eventDate || p.archiveDate || p.eventTag || p.name || "").match(/(20\d{2})/);
    const yr = yrMatch ? yrMatch[1] : "歷屆";
    let driveUrl = p.driveUrl || "";
    let sourceFile = p.sourceFile || "";
    const items = [];
    if (p.eventType === "bigday") {
      if (!driveUrl && p.id === "proj_bigday_2024_pigeon") {
        driveUrl = "https://docs.google.com/spreadsheets/d/1mSkd8FyYzo-tVql11Xpp83ntHc7FMUETMI9OGiGtjsU/edit?usp=sharing";
      }
      if (!sourceFile) {
        sourceFile = p.id === "proj_bigday_2024_pigeon" ? "2024 金鴿獎入圍台詞試算表 & 企劃書" : `${p.name || "BIG DAY"} 企劃原檔`;
      }
      const doc = p.bdDoc || {};
      const bdList = (Array.isArray(doc.activities) && doc.activities.length) ? doc.activities : (Array.isArray(doc.sections) ? doc.sections : []);
      if (bdList.length) {
        bdList.forEach((sec, idx) => {
          const secBody = sec.content || sec.body || "";
          items.push({
            uid: `br_bd_${p.id}_s${idx}`,
            spot: String(idx + 1),
            themeTitle: sec.label || `段落 ${idx + 1}`,
            sourceName: sec.label || `段落 ${idx + 1}`,
            mode: "節目橋段",
            ideaOwner: p.lead || doc.team || "",
            briefRule: String(secBody).slice(0, 120),
            steps: String(secBody),
            props: "",
            notes: idx === 0 && doc.flowSummary ? `流程總覽：${doc.flowSummary}` : "",
            water: false
          });
        });
      }
      if (!items.length && (doc.flowSummary || doc.hostRule || doc.goal)) {
        items.push({
          uid: `br_bd_${p.id}_overview`,
          spot: "1",
          themeTitle: "活動流程與主持重點",
          sourceName: "活動流程與主持重點",
          mode: "流程總覽",
          ideaOwner: p.lead || doc.team || "",
          briefRule: doc.flowSummary || doc.goal || "",
          steps: [doc.goal ? `目標：${doc.goal}` : "", doc.flowSummary ? `流程：${doc.flowSummary}` : "", doc.hostRule ? `主持規則：${doc.hostRule}` : "", doc.afterAward ? `頒獎／收尾：${doc.afterAward}` : ""].filter(Boolean).join("\n"),
          props: Array.isArray(doc.budget) && doc.budget.length ? doc.budget.map(b => `${b.item || b.name || ""}${b.cost ? `（${b.cost}）` : ""}`).filter(Boolean).join("、") : "",
          notes: doc.vibe || "",
          water: false
        });
      }
      if (Array.isArray(doc.questions) && doc.questions.length) {
        items.push({
          uid: `br_bd_${p.id}_qs`,
          spot: String(items.length + 1),
          themeTitle: doc.questionsNote ? `題庫／入圍清單（${doc.questionsNote.slice(0, 24)}）` : "互動題庫與頒獎名單",
          sourceName: "互動題庫與頒獎名單",
          mode: "題庫名單",
          briefRule: doc.questions.slice(0, 3).join("\n"),
          steps: doc.questions.join("\n"),
          props: "",
          notes: doc.hostRule || "",
          water: false
        });
      }
      if (Array.isArray(p.items) && p.items.length) {
        p.items.forEach((it, idx) => {
          items.push({
            ...JSON.parse(JSON.stringify(it)),
            uid: it.uid || `br_bd_${p.id}_i${idx}`,
            spot: it.spot || String(items.length + 1)
          });
        });
      }
    } else if (p.eventType === "escape") {
      if (!driveUrl && p.escWb && p.escWb.driveUrl) driveUrl = p.escWb.driveUrl;
      if (!sourceFile) {
        sourceFile = p.id === "proj_escape_2023" ? "2023 案610 雲端原檔資料夾" : `${p.name || "密室逃脫"} 雲端總檔案`;
      }
      if (Array.isArray(p.escSheets) && p.escSheets.length) {
        p.escSheets.forEach((sh, idx) => {
          const cols = Array.isArray(sh.cols) ? sh.cols : [];
          const rows = Array.isArray(sh.rows) ? sh.rows : [];
          const previewLines = rows.slice(0, 12).map(r =>
            cols.length
              ? cols.map((c, ci) => r[ci] ? `${c}：${r[ci]}` : "").filter(Boolean).join("｜")
              : (Array.isArray(r) ? r.filter(Boolean).join("｜") : String(r || ""))
          ).filter(Boolean);
          items.push({
            uid: `br_esc_${p.id}_${sh.id || idx}`,
            spot: String(idx + 1),
            themeTitle: sh.name || `分頁 ${idx + 1}`,
            sourceName: sh.name || `分頁 ${idx + 1}`,
            mode: "密室分頁",
            briefRule: previewLines.slice(0, 3).join("\n"),
            steps: previewLines.join("\n") + (rows.length > 12 ? `\n…（完整 ${rows.length} 列可至密室逃脫館或原檔查看）` : ""),
            props: "",
            notes: `原始工作表共 ${rows.length} 列`,
            water: false
          });
        });
      } else if (p.escWb && Array.isArray(p.escWb.clues)) {
        const wb = p.escWb;
        wb.clues.forEach((cl, idx) => {
          const stepList = [cl.s1, cl.s2, cl.s3, cl.s4, cl.s5, cl.s6, cl.s7, cl.s8].filter(Boolean).map((s, si) => `${si + 1}. ${s}`);
          const pr = (wb.propsList || []).find(x => x.id === `pr_${idx + 1}` || (x.clue && cl.clue && x.clue.includes(cl.clue.slice(0, 4))));
          const ans = (wb.answers || [])[idx];
          items.push({
            uid: `br_esc_${p.id}_${cl.id || idx}`,
            spot: String(idx + 1),
            themeTitle: cl.clue || `線索 ${idx + 1}`,
            sourceName: cl.clue || `線索 ${idx + 1}`,
            mode: "主支線解謎",
            ideaOwner: cl.owner || "",
            briefRule: stepList.slice(0, 3).join("\n"),
            steps: stepList.join("\n"),
            script: cl.letterClue ? `信件線索關鍵字：${cl.letterClue}` : "",
            props: pr ? (pr.total || "") : "",
            notes: [ans ? `正解：${ans.a}${ans.n1 ? `（${ans.n1}）` : ""}` : "", cl.note || ""].filter(Boolean).join("｜"),
            water: false
          });
        });
      }
    }
    out.push({
      id: "arc_bridge_" + p.id,
      sourceProjectId: p.id,
      eventType: p.eventType,
      name: `${yr !== "歷屆" && !String(p.name || "").includes(yr) ? yr + " " : ""}${p.name || p.theme || "歷屆活動"}`,
      archiveDate: p.archiveDate || p.eventDate || (yr !== "歷屆" ? `${yr}-01-01` : ""),
      eventDate: p.eventDate || yr,
      theme: p.theme || p.name || "",
      eventTag: yr,
      venue: p.venue || (p.eventType === "bigday" ? "教會主會堂" : "教會教室"),
      sourceFile,
      driveUrl,
      isBridgedArchive: true,
      items
    });
  });
  return out;
}
function getAllArchivedEvents() {
  const builtIn = (typeof ARCHIVED_OUTDOOR_PROJECTS !== "undefined" && Array.isArray(ARCHIVED_OUTDOOR_PROJECTS))
    ? ARCHIVED_OUTDOOR_PROJECTS : [];
  const bridged = buildBridgedBigDayAndEscapeArchives();
  const custom = loadCustomArchives();
  const patches = loadArchivePatches();
  const merged = [...custom, ...builtIn, ...bridged].map(ev => patches[ev.id] ? applyArchivePatchToEvent(ev, patches[ev.id]) : ev);
  return merged.sort((a, b) => {
    const da = String(a.archiveDate || a.eventTag || "");
    const db = String(b.archiveDate || b.eventTag || "");
    if (db !== da) return db.localeCompare(da);
    return String(b.name || "").localeCompare(String(a.name || ""), "zh-Hant");
  });
}
function arcTypeLabel(et) {
  if (et === "hooray") return "HOORAY";
  if (et === "spring_carnival") return "春日嘉年華";
  if (et === "autumn_carnival") return "秋日嘉年華";
  if (et === "bigday") return "BIG DAY";
  if (et === "escape") return "密室逃脫";
  return "歷屆活動";
}
function jumpToSourceHubProject(eventType, projId) {
  const targetHub = eventType === "bigday" ? "bigday" : (eventType === "escape" ? "escape" : "outdoor");
  activeProjectId = projId;
  safeSet("activity_active_project_v10", activeProjectId);
  switchHub(targetHub);
  activeProjectId = projId;
  if (typeof switchTab === "function") switchTab("plan");
  if (typeof renderPlanView === "function") renderPlanView();
}
function setArcCategory(cat) {
  arcCategoryFilter = cat;
  renderArchivesHub();
}
function toggleArcWaterOnly() {
  arcWaterOnly = !arcWaterOnly;
  renderArchivesHub();
}
function selectArcEvent(id) {
  arcSelectedId = id;
  renderArchivesHub();
}
function onArcSearchInput(val) {
  arcSearchQuery = val || "";
  if (arcSearchTimer) clearTimeout(arcSearchTimer);
  arcSearchTimer = setTimeout(() => {
    renderArchivesHub(true);
  }, 160);
}
function clearArcSearch() {
  arcSearchQuery = "";
  renderArchivesHub();
  const inp = document.getElementById("arcSearchInput");
  if (inp) inp.focus();
}
function toggleArcExpand(uid) {
  if (arcExpandedUids.has(uid)) arcExpandedUids.delete(uid);
  else arcExpandedUids.add(uid);
  renderArchivesHub();
}
function copyArchivedStationToActive(evId, uid) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const st = (ev.items || []).find(it => it.uid === uid);
  if (!st) return;
  const outProjs = getHubProjects("outdoor");
  let target = outProjs.find(p => p.id === activeProjectId) || outProjs[0];
  if (!target) {
    showToast("找不到可加入的嘉年華／HOORAY 企劃");
    return;
  }
  if (typeof pushUndoSnapshot === "function") pushUndoSnapshot(`加入歷屆關卡：${st.themeTitle || st.sourceName}`);
  const cloned = JSON.parse(JSON.stringify(st));
  cloned.uid = "item_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6);
  cloned.spot = String((target.items || []).length + 1);
  cloned.notes = (cloned.notes ? cloned.notes + "\n" : "") + `來源：${ev.name}`;
  if (!Array.isArray(target.items)) target.items = [];
  target.items.push(cloned);
  saveProjects();
  showToast(`已將「${st.themeTitle || st.sourceName}」加入「${target.name}」第 ${cloned.spot} 關`);
}
function getFixedOutdoorSlotId(eventType) {
  if (eventType === "hooray") return "proj_hooray";
  if (eventType === "spring_carnival") return "proj_spring_carnival";
  return "proj_autumn_carnival";
}
function cloneArchivedEventToPlan(evId) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const slotId = getFixedOutdoorSlotId(ev.eventType);
  const slot = projects.find(p => p.id === slotId);
  if (!slot) { showToast("找不到對應的年度工作區"); return; }
  const existingCnt = (slot.items || []).length;
  const slotLabel = arcTypeLabel(ev.eventType);
  if (existingCnt > 0) {
    const ok = confirm(`「${slotLabel}」工作區目前已有 ${existingCnt} 關。\n按「確定」會將「${ev.name}」的 ${(ev.items||[]).length} 關附加在後方（不會覆蓋原本的關卡）。`);
    if (!ok) return;
  }
  if (typeof pushUndoSnapshot === "function") pushUndoSnapshot(`從歷屆帶入：${ev.name}`);
  const baseIdx = (slot.items || []).length;
  const clonedItems = (ev.items || []).map((it, idx) => ({
    ...JSON.parse(JSON.stringify(it)),
    uid: "item_" + Date.now() + "_" + idx + "_" + Math.random().toString(36).slice(2, 5),
    spot: String(baseIdx + idx + 1),
    notes: (it.notes ? it.notes + "\n" : "") + `來源：${ev.name}`
  }));
  if (!Array.isArray(slot.items)) slot.items = [];
  slot.items.push(...clonedItems);
  activeProjectId = slot.id;
  saveProjects();
  safeSet("activity_active_project_v10", activeProjectId);
  switchHub("outdoor");
  activeProjectId = slot.id;
  renderPlanView();
  showToast(`已將「${ev.name}」共 ${clonedItems.length} 關帶入「${slotLabel}」工作區`);
}

/* === v68: ARCHIVE <-> MASTER LIBRARY SMART LINKING & ARCHIVING WORKFLOW === */
let _arcMatchCache = null;
function invalidateArcMatchCache() { _arcMatchCache = null; }
function normGameKey(str) {
  return String(str || "")
    .toLowerCase()
    .replace(/[（(][^）)]*[）)]/g, "")
    .replace(/[\s\-—_・·.。!！?？:：「」『』【】\[\],，、/／'"*＊]+/g, "")
    .trim();
}
function findMasterMatchForArchived(st) {
  if (!st || !Array.isArray(GAMES)) return null;
  if (st.sourceId) {
    const byId = GAMES.find(g => g.id === st.sourceId);
    if (byId) return byId;
  }
  const k1 = normGameKey(st.themeTitle);
  const k2 = normGameKey(st.sourceName);
  const keys = [k1, k2].filter(k => k.length >= 2);
  if (!keys.length) return null;
  for (const g of GAMES) {
    if (getHubOfGame(g) !== "outdoor") continue;
    const gKeys = [normGameKey(g.name)];
    String(g.aliases || "").split(/[,，、/／|｜]+/).forEach(a => {
      const ak = normGameKey(a);
      if (ak.length >= 2) gKeys.push(ak);
    });
    for (const k of keys) {
      if (gKeys.some(gk => gk && (gk === k || (k.length >= 3 && gk.length >= 3 && (gk.includes(k) || k.includes(gk)))))) {
        return g;
      }
    }
  }
  return null;
}
function buildArcMatchCache() {
  const map = new Map();
  const events = getAllArchivedEvents();
  events.forEach(ev => {
    (ev.items || []).forEach(st => {
      if (st.category === "流程總檔" || st.category === "場控檢討") return;
      const g = findMasterMatchForArchived(st);
      if (!g) return;
      if (!map.has(g.id)) map.set(g.id, []);
      const arr = map.get(g.id);
      if (!arr.some(x => x.evId === ev.id && x.uid === st.uid)) {
        arr.push({
          evId: ev.id,
          uid: st.uid,
          yr: ev.eventTag || (ev.archiveDate || "").slice(0, 4) || "歷屆",
          typeLabel: arcTypeLabel(ev.eventType),
          evName: ev.name,
          stTitle: st.themeTitle || st.sourceName || ""
        });
      }
    });
  });
  _arcMatchCache = map;
  return map;
}
function getArchivedAppearancesForGame(game) {
  if (!game || !game.id) return [];
  const map = _arcMatchCache || buildArcMatchCache();
  return map.get(game.id) || [];
}
function jumpToArchivedStation(evId, stTitle) {
  closeModal("detailModal");
  arcCategoryFilter = "all";
  arcWaterOnly = false;
  arcSelectedId = evId;
  arcSearchQuery = stTitle || "";
  switchHub("archives");
}
function buildArchiveAppearanceStripHtml(game, isDetail) {
  const list = getArchivedAppearancesForGame(game);
  if (!list.length) return "";
  const shown = isDetail ? list : list.slice(0, 3);
  const moreCnt = list.length - shown.length;
  return `
    <div class="arc-link-strip" ${isDetail ? 'style="margin:10px 0;padding:8px 10px;background:var(--bg-soft,#F8FAFC);border:1px solid var(--border,#E2E8F0);border-radius:10px;"' : ""}>
      <span style="font-weight:700;">歷屆出場：</span>
      ${shown.map(x => `<button type="button" class="arc-link-pill" onclick="event.stopPropagation();jumpToArchivedStation('${esc(x.evId)}','${esc(x.stTitle)}')" title="前往歷屆檔案庫查看：${esc(x.evName)} — ${esc(x.stTitle)}">${esc(x.yr)} ${esc(x.typeLabel)}${isDetail ? `（${esc(x.stTitle)}）` : ""}</button>`).join("")}
      ${moreCnt > 0 ? `<span style="font-size:11px;color:var(--muted);">+${moreCnt} 屆</span>` : ""}
    </div>
  `;
}
function openArchiveToMasterModal(evId, uid) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const st = (ev.items || []).find(it => it.uid === uid);
  if (!st) return;
  const existing = findMasterMatchForArchived(st);
  const body = document.getElementById("detailModalBody");
  if (!body) return;
  body.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;">
      <h2 style="margin:0;font-size:18px;">${existing ? `更新資料母庫（${esc(existing.id)}）` : "收錄歷屆關卡至資料母庫"}</h2>
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')" style="padding:4px 10px;">✕</button>
    </div>
    ${existing
      ? `<div style="padding:10px 12px;border-radius:10px;background:#FEF3C7;color:#92400E;font-size:12.5px;margin-bottom:12px;">母庫已有相近遊戲 <strong>${esc(existing.id)}｜${esc(existing.name)}</strong>。按「確認收錄」會以新遊戲加入母庫，或建議先確認是否重複。</div>`
      : `<p style="font-size:13px;color:var(--muted);margin:0 0 12px;">將此歷屆關卡去年度化後收錄進「資料母庫」，原本的歷屆檔案快照不會被修改。</p>`}
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:10px;">
      <div class="form-field"><label>母庫遊戲名稱</label><input id="a2mName" type="text" value="${esc(st.themeTitle || st.sourceName || "")}" /></div>
      <div class="form-field"><label>遊戲類型</label>
        <select id="a2mCat">${CAT_OPTS.map(c => `<option value="${esc(c)}" ${(st.category || "團隊合作") === c ? "selected" : ""}>${esc(c)}</option>`).join("")}</select>
      </div>
    </div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:10px;">
      <div class="form-field"><label>賽制</label>
        <select id="a2mMode">${MODE_OPTS.map(m => `<option value="${esc(m)}" ${(st.mode || "單隊闖關") === m ? "selected" : ""}>${esc(m)}</option>`).join("")}</select>
      </div>
      <div class="form-field"><label>是否用水</label>
        <select id="a2mWater"><option value="0" ${!st.water ? "selected" : ""}>無水</option><option value="1" ${st.water ? "selected" : ""}>用水關</option></select>
      </div>
    </div>
    <div class="form-field" style="margin-bottom:10px;"><label>標準玩法規則</label><textarea id="a2mRules" style="min-height:84px;">${esc(st.steps || st.briefRule || "")}</textarea></div>
    <div class="form-field" style="margin-bottom:10px;"><label>通用道具清單</label><textarea id="a2mProps" style="min-height:56px;">${esc(st.props || "")}</textarea></div>
    <div class="form-field" style="margin-bottom:14px;"><label>備註／避雷提醒</label><textarea id="a2mNotes" style="min-height:50px;">${esc(st.notes || "")}</textarea></div>
    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="confirmArchiveToMaster('${esc(ev.id)}','${esc(st.uid)}')">確認收錄進母庫</button>
    </div>
  `;
  openModal("detailModal");
}
function confirmArchiveToMaster(evId, uid) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const name = (document.getElementById("a2mName")?.value || "").trim();
  if (!name) { showToast("請填寫母庫遊戲名稱"); return; }
  const cat = document.getElementById("a2mCat")?.value || "團隊合作";
  const mode = document.getElementById("a2mMode")?.value || "單隊闖關";
  const water = document.getElementById("a2mWater")?.value === "1";
  const rules = (document.getElementById("a2mRules")?.value || "").trim();
  const props = (document.getElementById("a2mProps")?.value || "").trim();
  const notes = (document.getElementById("a2mNotes")?.value || "").trim();
  const targetHub = ev.eventType === "bigday" ? "bigday" : (ev.eventType === "escape" ? "escape" : "outdoor");
  const newId = getNextGameId(targetHub);
  const histTag = `${ev.eventTag || (ev.archiveDate || "").slice(0, 4)} ${arcTypeLabel(ev.eventType)}`.trim();
  customGames.push({
    id: newId, hub: targetHub, name, aliases: name,
    category: cat, mode, water, venue: ev.venue || (targetHub === "bigday" ? "教會主會堂" : (targetHub === "escape" ? "教會教室" : "音樂公園")),
    duration: "8–10分", format: "輪流挑戰", hosts: "2", prep: "低",
    summary: rules.slice(0, 120) || name, rules, notes, props, propTags: [],
    craft: "無", history: [histTag], mechanics: ["綜合互動"],
    eventTypes: [ev.eventType || "carnival"], docLinks: ev.driveUrl || "", isCustom: true
  });
  saveCustomGames();
  invalidateArcMatchCache();
  rebuildGames();
  closeModal("detailModal");
  renderArchivesHub();
  showToast(`已收錄「${name}」至資料母庫（編號 ${newId}）`);
}
function openArchiveCurrentOutdoorModal() {
  const proj = getActiveProject();
  if (!proj) return;
  const items = proj.items || [];
  if (!items.length) {
    showToast("目前工作區還沒有任何關卡，尚無需封存");
    return;
  }
  const yr = String(new Date().getFullYear());
  const defaultTitle = `${yr} ${arcTypeLabel(proj.eventType)}${proj.theme && proj.theme !== "尚未命名主題" ? `（${proj.theme}）` : ""}`;
  const novelItems = items.filter(it => !findMasterMatchForArchived(it));
  const body = document.getElementById("detailModalBody");
  if (!body) return;
  body.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;">
      <h2 style="margin:0;font-size:18px;">封存至歷屆檔案庫</h2>
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')" style="padding:4px 10px;">✕</button>
    </div>
    <p style="font-size:13px;color:var(--muted);margin:0 0 12px;line-height:1.55;">
      將目前「<strong>${esc(arcTypeLabel(proj.eventType))}</strong>」（共 ${items.length} 關）完整快照存進「歷屆檔案庫」，方便未來查閱與參考。
    </p>
    <div style="display:grid;grid-template-columns:1fr 110px;gap:10px;margin-bottom:10px;">
      <div class="form-field"><label>封存檔案名稱</label><input id="arcCurName" type="text" value="${esc(defaultTitle)}" /></div>
      <div class="form-field"><label>年份</label><input id="arcCurYear" type="text" value="${esc(yr)}" /></div>
    </div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px;">
      <div class="form-field"><label>當屆主題</label><input id="arcCurTheme" type="text" value="${esc(proj.theme === "尚未命名主題" ? "" : (proj.theme || ""))}" placeholder="例：動物方城市" /></div>
      <div class="form-field"><label>場地</label><input id="arcCurVenue" type="text" value="${esc(proj.venue || "")}" /></div>
    </div>
    ${novelItems.length ? `
      <div style="border:1px solid var(--border,#E2E8F0);border-radius:10px;padding:10px 12px;margin-bottom:12px;background:var(--bg-soft,#F8FAFC);">
        <div style="font-size:12.5px;font-weight:700;margin-bottom:6px;">偵測到 ${novelItems.length} 個母庫尚未收錄的新關卡，是否一併收入資料母庫？</div>
        <div style="max-height:150px;overflow:auto;display:flex;flex-direction:column;gap:5px;">
          ${novelItems.map(it => `<label style="display:flex;align-items:center;gap:8px;font-size:12.5px;cursor:pointer;"><input type="checkbox" class="arc-novel-chk" value="${esc(it.uid)}" checked /><span>#${esc(it.spot || "")} ${esc(it.themeTitle || it.sourceName || "未命名")}</span></label>`).join("")}
        </div>
      </div>
    ` : ""}
    <label style="display:flex;align-items:center;gap:8px;font-size:13px;font-weight:600;margin-bottom:14px;cursor:pointer;">
      <input type="checkbox" id="arcClearAfter" checked />
      <span>封存後清空此工作區，準備下一屆籌備</span>
    </label>
    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="confirmArchiveCurrentOutdoor()">確認封存</button>
    </div>
  `;
  openModal("detailModal");
}
function confirmArchiveCurrentOutdoor() {
  const proj = getActiveProject();
  if (!proj) return;
  const name = (document.getElementById("arcCurName")?.value || "").trim() || proj.name;
  const yr = (document.getElementById("arcCurYear")?.value || "").trim() || String(new Date().getFullYear());
  const theme = (document.getElementById("arcCurTheme")?.value || "").trim() || proj.theme || "";
  const venue = (document.getElementById("arcCurVenue")?.value || "").trim() || proj.venue || "";
  const clearAfter = !!document.getElementById("arcClearAfter")?.checked;
  if (typeof pushUndoSnapshot === "function") pushUndoSnapshot(`封存至歷屆：${name}`);

  const snapshot = {
    id: "proj_arc_custom_" + Date.now(),
    eventType: proj.eventType,
    name,
    archiveDate: `${yr}-01-01`,
    eventDate: yr,
    theme,
    eventTag: yr,
    venue,
    sourceFile: "本機工作區封存",
    isCustomArchive: true,
    items: JSON.parse(JSON.stringify(proj.items || []))
  };
  const list = loadCustomArchives();
  list.unshift(snapshot);
  saveCustomArchives(list);

  const checkedUids = Array.from(document.querySelectorAll(".arc-novel-chk:checked")).map(el => el.value);
  let addedToMaster = 0;
  if (checkedUids.length) {
    const histTag = `${yr} ${arcTypeLabel(proj.eventType)}`;
    checkedUids.forEach(uid => {
      const it = (proj.items || []).find(x => x.uid === uid);
      if (!it) return;
      const gName = (it.themeTitle || it.sourceName || "").trim();
      if (!gName) return;
      const newId = getNextGameId("outdoor");
      customGames.push({
        id: newId, hub: "outdoor", name: gName, aliases: gName,
        category: it.category || "團隊合作", mode: it.mode || "單隊闖關",
        water: !!it.water, venue: venue || "音樂公園",
        duration: it.duration || "8–10分", format: "輪流挑戰",
        hosts: it.hostCount || "2", prep: "低",
        summary: (it.briefRule || it.steps || gName).slice(0, 120),
        rules: it.steps || it.briefRule || "", notes: it.notes || "",
        props: it.props || "", propTags: it.propTags || [],
        craft: "無", history: [histTag], mechanics: ["綜合互動"],
        eventTypes: [proj.eventType || "carnival"], isCustom: true
      });
      addedToMaster++;
    });
    if (addedToMaster > 0) saveCustomGames();
  }

  if (clearAfter) {
    proj.items = [];
    proj.theme = "尚未命名主題";
    saveProjects();
  }
  invalidateArcMatchCache();
  rebuildGames();
  closeModal("detailModal");
  renderPlanView();
  showToast(`已封存「${name}」至歷屆檔案庫${addedToMaster > 0 ? `，並同步收錄 ${addedToMaster} 款新遊戲進母庫` : ""}`);
}
function exportArchivedEventCsv(evId) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const headers = ["點位", "關卡名稱", "賽制", "規模", "用水", "關主角色", "主關主", "配搭關主", "負責人", "停留時間", "簡述規則", "詳細規則", "關主台詞", "所需道具", "計分與備註"];
  const escCsv = v => '"' + String(v == null ? "" : v).replace(/"/g, '""') + '"';
  const rows = [headers.map(escCsv).join(",")];
  (ev.items || []).forEach(it => {
    rows.push([
      it.spot || "",
      it.themeTitle || it.sourceName || "",
      it.mode || "",
      it.stationScale || "",
      it.water ? "是" : "否",
      it.hostTitle || "",
      it.host || "",
      it.cohost || "",
      it.ideaOwner || "",
      it.duration || "",
      it.briefRule || "",
      it.steps || "",
      it.script || "",
      it.props || "",
      it.notes || ""
    ].map(escCsv).join(","));
  });
  const blob = new Blob(["\uFEFF" + rows.join("\n")], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `${ev.name || ev.id}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}
function deleteCustomArchiveEvent(evId) {
  const list = loadCustomArchives();
  const target = list.find(e => e.id === evId);
  if (!target) return;
  if (!confirm(`確定要移除自行匯入的歷屆檔案「${target.name}」嗎？`)) return;
  const next = list.filter(e => e.id !== evId);
  saveCustomArchives(next);
  if (arcSelectedId === evId) arcSelectedId = "";
  renderArchivesHub();
  showToast(`已移除「${target.name}」`);
}
function toggleArcImpModeUI() {
  const mode = document.getElementById("arcImpMode")?.value || "new";
  const newBox = document.getElementById("arcImpNewFields");
  const mergeBox = document.getElementById("arcImpMergeFields");
  if (newBox) newBox.style.display = mode === "new" ? "block" : "none";
  if (mergeBox) mergeBox.style.display = mode === "merge" ? "block" : "none";
}
function onArcImpTypeChange() {
  const et = document.getElementById("arcImpType")?.value || "hooray";
  const venueEl = document.getElementById("arcImpVenue");
  const nameEl = document.getElementById("arcImpName");
  const defaultVenues = {
    hooray: "營地大草地",
    spring_carnival: "音樂公園",
    autumn_carnival: "音樂公園",
    bigday: "教會主會堂",
    escape: "教會教室"
  };
  const placeholders = {
    hooray: "例：2022 HOORAY（星際大戰）",
    spring_carnival: "例：2022 春日嘉年華（童話世界）",
    autumn_carnival: "例：2022 秋日嘉年華（復古夜市）",
    bigday: "例：2025 BIG DAY（聖誕特企）",
    escape: "例：2022 密室逃脫（古堡之謎）"
  };
  if (venueEl) venueEl.value = defaultVenues[et] || "音樂公園";
  if (nameEl) nameEl.placeholder = placeholders[et] || "輸入活動名稱／主題";
}
function onArcImpTargetChange() {
  const tid = document.getElementById("arcImpTargetId")?.value || "";
  const ev = getAllArchivedEvents().find(e => e.id === tid);
  const srcEl = document.getElementById("arcImpSourceFile");
  const urlEl = document.getElementById("arcImpDriveUrl");
  if (srcEl) srcEl.value = (ev && ev.sourceFile) ? ev.sourceFile : "";
  if (urlEl) urlEl.value = (ev && ev.driveUrl) ? ev.driveUrl : "";
}
function openArchiveImportModal(targetEvId) {
  const body = document.getElementById("detailModalBody");
  if (!body) return;
  const allEvents = getAllArchivedEvents();
  const isMerge = !!targetEvId;
  const initEv = allEvents.find(e => e.id === targetEvId) || allEvents[0] || null;
  body.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;">
      <h2 style="margin:0;font-size:18px;">${isMerge ? "補充匯入資料＆原檔來源" : "匯入／補充歷屆活動資料"}</h2>
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')" style="padding:4px 10px;">✕</button>
    </div>
    <p style="font-size:13px;color:var(--muted);margin:0 0 12px;line-height:1.55;">
      支援 <strong>HOORAY、春秋嘉年華、BIG DAY、密室逃脫</strong>。可直接從 <strong>Excel／Google 試算表複製貼上</strong>或上傳 <strong>CSV</strong>，系統會自動辨識欄位並比對同名項目補齊空白；也可單獨補充或更新「原檔來源名稱與雲端連結」。
    </p>
    <div class="form-field" style="margin-bottom:10px;">
      <label>匯入方式</label>
      <select id="arcImpMode" onchange="toggleArcImpModeUI()">
        <option value="merge" ${isMerge ? "selected" : ""}>補充整合進既有屆別（自動比對去重、補齊欄位與原檔來源）</option>
        <option value="new" ${!isMerge ? "selected" : ""}>建立全新一屆歷屆檔案（含 BIG DAY／密室逃脫）</option>
      </select>
    </div>
    <div id="arcImpMergeFields" style="display:${isMerge ? "block" : "none"};margin-bottom:10px;">
      <div class="form-field" style="margin-bottom:8px;">
        <label>選擇要補充整合的歷屆活動</label>
        <select id="arcImpTargetId" onchange="onArcImpTargetChange()">
          ${allEvents.map(ev => `<option value="${esc(ev.id)}" ${ev.id === targetEvId ? "selected" : ""}>[${esc(arcTypeLabel(ev.eventType))}] ${esc(ev.name)}（目前 ${(ev.items||[]).length} 筆）</option>`).join("")}
        </select>
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
        <div class="form-field">
          <label>原檔來源名稱（選填）</label>
          <input id="arcImpSourceFile" type="text" value="${esc(initEv && initEv.sourceFile ? initEv.sourceFile : "")}" placeholder="例：2023 春日嘉年華闖關總表.xlsx" />
        </div>
        <div class="form-field">
          <label>原檔來源連結（Google 試算表／雲端資料夾）</label>
          <input id="arcImpDriveUrl" type="url" value="${esc(initEv && initEv.driveUrl ? initEv.driveUrl : "")}" placeholder="https://docs.google.com/..." />
        </div>
      </div>
    </div>
    <div id="arcImpNewFields" style="display:${!isMerge ? "block" : "none"};margin-bottom:10px;">
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:8px;">
        <div class="form-field"><label>活動年份</label><input id="arcImpYear" type="text" value="2025" placeholder="例：2025" /></div>
        <div class="form-field"><label>活動類別</label>
          <select id="arcImpType" onchange="onArcImpTypeChange()">
            <option value="hooray">HOORAY</option>
            <option value="spring_carnival">春日嘉年華</option>
            <option value="autumn_carnival">秋日嘉年華</option>
            <option value="bigday">BIG DAY</option>
            <option value="escape">密室逃脫</option>
          </select>
        </div>
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:8px;">
        <div class="form-field"><label>活動名稱／主題</label><input id="arcImpName" type="text" placeholder="例：2025 HOORAY（星際大戰）" /></div>
        <div class="form-field"><label>場地</label><input id="arcImpVenue" type="text" value="營地大草地" /></div>
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
        <div class="form-field">
          <label>原檔來源名稱（選填）</label>
          <input id="arcImpNewSourceFile" type="text" placeholder="例：2025 BIG DAY 總表.xlsx" />
        </div>
        <div class="form-field">
          <label>原檔來源連結（Google 試算表／雲端資料夾）</label>
          <input id="arcImpNewDriveUrl" type="url" placeholder="https://docs.google.com/..." />
        </div>
      </div>
    </div>
    <div class="form-field" style="margin-bottom:10px;">
      <label>方式一：直接從 Excel／Google 試算表複製貼上（含標題列）</label>
      <textarea id="arcImpPaste" style="min-height:105px;font-family:monospace;font-size:12.5px;" placeholder="在 Excel 或 Google 試算表框選含標題列的多列資料，按 Cmd+C 複製後貼在這裡..."></textarea>
    </div>
    <div class="form-field" style="margin-bottom:14px;">
      <label>方式二：或選擇 CSV 檔案（若上方已貼上文字則優先使用貼上內容）</label>
      <input id="arcImpFile" type="file" accept=".csv,text/csv" />
    </div>
    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="handleArchiveCsvImport()">確認匯入整合</button>
    </div>
  `;
  openModal("detailModal");
}
function parseSimpleCsv(text) {
  const rows = [];
  let row = [], cur = "", inQ = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i], nxt = text[i + 1];
    if (inQ) {
      if (ch === '"' && nxt === '"') { cur += '"'; i++; }
      else if (ch === '"') inQ = false;
      else cur += ch;
    } else {
      if (ch === '"') inQ = true;
      else if (ch === ',') { row.push(cur.trim()); cur = ""; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && nxt === '\n') i++;
        row.push(cur.trim());
        if (row.some(c => c !== "")) rows.push(row);
        row = []; cur = "";
      } else cur += ch;
    }
  }
  if (cur.length || row.length) {
    row.push(cur.trim());
    if (row.some(c => c !== "")) rows.push(row);
  }
  return rows;
}
function parseArchiveRowsToItems(rows) {
  if (!rows || rows.length < 2) return [];
  const hdr = rows[0].map(h => String(h || "").trim());
  const findCol = keys => hdr.findIndex(h => keys.some(k => h.includes(k)));
  const cSpot = findCol(["點位", "編號", "關卡編號", "段次", "順序", "題號", "謎題編號"]);
  const cTitle = findCol(["關卡名", "關卡名稱", "遊戲名稱", "節目名稱", "橋段", "謎題名稱", "機關名稱", "線索", "項目", "名稱", "標題"]);
  const cMode = findCol(["賽制", "性質", "路線", "主支線", "類型", "分類"]);
  const cRole = findCol(["角色", "關主名詞", "稱號", "NPC", "舞台位置"]);
  const cHost = findCol(["主關主", "關主", "主持人", "主責", "帶領"]);
  const cCohost = findCol(["配搭", "搭檔", "音控", "PPT", "場控", "協助"]);
  const cOwner = findCol(["負責人", "發想", "設計者", "窗口"]);
  const cBrief = findCol(["簡易規則", "簡述", "摘要"]);
  const cRules = findCol(["詳細規則", "遊戲規則", "執行步驟", "規則", "流程", "內容", "解法", "答案", "機制"]);
  const cScript = findCol(["台詞", "劇本", "主持詞", "提示"]);
  const cProps = findCol(["道具", "器材", "物資", "密碼鎖"]);
  const cNotes = findCol(["計分", "分數", "備註", "筆記", "佈置", "場復", "檢討", "注意"]);
  const cTime = findCol(["時間", "時段", "分鐘"]);
  const items = [];
  const baseTs = Date.now();
  for (let r = 1; r < rows.length; r++) {
    const cols = rows[r];
    const title = (cTitle >= 0 ? (cols[cTitle] || "") : (cols[1] || cols[0] || "")).trim();
    if (!title) continue;
    const rules = (cRules >= 0 ? (cols[cRules] || "") : "").trim();
    const brief = (cBrief >= 0 ? (cols[cBrief] || "") : rules.slice(0, 100)).trim();
    const props = (cProps >= 0 ? (cols[cProps] || "") : "").trim();
    items.push({
      uid: "arc_sup_" + baseTs + "_" + r,
      spot: cSpot >= 0 && cols[cSpot] ? String(cols[cSpot]).trim() : String(items.length + 1),
      themeTitle: title,
      sourceName: title,
      mode: cMode >= 0 && cols[cMode] ? String(cols[cMode]).trim() : "",
      hostTitle: cRole >= 0 ? String(cols[cRole] || "").trim() : "",
      host: cHost >= 0 ? String(cols[cHost] || "").trim() : "",
      cohost: cCohost >= 0 ? String(cols[cCohost] || "").trim() : "",
      ideaOwner: cOwner >= 0 ? String(cols[cOwner] || "").trim() : "",
      briefRule: brief,
      steps: rules || brief,
      script: cScript >= 0 ? String(cols[cScript] || "").trim() : "",
      props: props,
      notes: cNotes >= 0 ? String(cols[cNotes] || "").trim() : "",
      duration: cTime >= 0 ? String(cols[cTime] || "").trim() : "",
      water: /水球|水桶|臉盆|喝水|肥皂水|海綿|潑水/.test(title + rules + props)
    });
  }
  return items;
}
function resetArchiveSupplement(evId) {
  const patches = loadArchivePatches();
  if (!patches[evId]) return;
  if (!confirm("確定要還原此屆別的補充匯入資料與原檔來源修改，回到原始內建檔案嗎？")) return;
  delete patches[evId];
  saveArchivePatches(patches);
  renderArchivesHub();
  showToast("已還原為原始歷屆檔案");
}
function commitArchiveImportRows(rows, sourceLabel) {
  const mode = document.getElementById("arcImpMode")?.value || "new";
  const items = parseArchiveRowsToItems(rows);
  if (mode === "merge") {
    const targetId = document.getElementById("arcImpTargetId")?.value || "";
    const targetEv = getAllArchivedEvents().find(e => e.id === targetId);
    if (!targetEv) { showToast("找不到目標歷屆活動"); return; }
    const driveUrl = (document.getElementById("arcImpDriveUrl")?.value || "").trim();
    const srcFileInput = (document.getElementById("arcImpSourceFile")?.value || "").trim();
    const srcChanged = srcFileInput && srcFileInput !== (targetEv.sourceFile || "");
    const urlChanged = driveUrl && driveUrl !== (targetEv.driveUrl || "");
    if (!items.length && !urlChanged && !srcChanged) {
      showToast("請貼上表格資料、上傳 CSV，或填寫新的原檔來源名稱／連結");
      return;
    }
    const existingKeys = new Set((targetEv.items || []).map(it => normGameKey(it.themeTitle || it.sourceName)).filter(k => k.length >= 2));
    let newCnt = 0, updCnt = 0;
    items.forEach(it => {
      const k = normGameKey(it.themeTitle || it.sourceName);
      if (k.length >= 2 && existingKeys.has(k)) updCnt++;
      else newCnt++;
    });
    const patches = loadArchivePatches();
    const prev = patches[targetId] || { extraItems: [] };
    if (!Array.isArray(prev.extraItems)) prev.extraItems = [];
    prev.extraItems.push(...items);
    if (driveUrl) prev.driveUrl = driveUrl;
    if (srcFileInput) prev.sourceFile = srcFileInput;
    else if (sourceLabel && sourceLabel !== "雲端連結補充" && !prev.sourceFile) prev.sourceFile = sourceLabel;
    patches[targetId] = prev;
    saveArchivePatches(patches);
    arcSelectedId = targetId;
    closeModal("detailModal");
    renderArchivesHub();
    const parts = [];
    if (newCnt) parts.push(`新增 ${newCnt} 筆`);
    if (updCnt) parts.push(`補齊更新 ${updCnt} 筆`);
    if (urlChanged || srcChanged) parts.push("更新原檔來源");
    showToast(`已補充整合進「${targetEv.name}」（${parts.join("、")}）`);
    return;
  }
  const yr = (document.getElementById("arcImpYear")?.value || "").trim() || String(new Date().getFullYear());
  const et = document.getElementById("arcImpType")?.value || "hooray";
  const nameInput = (document.getElementById("arcImpName")?.value || "").trim();
  const venueDefault = et === "hooray" ? "營地大草地" : (et === "bigday" ? "教會主會堂" : (et === "escape" ? "教會教室" : "音樂公園"));
  const venue = (document.getElementById("arcImpVenue")?.value || "").trim() || venueDefault;
  const newDriveUrl = (document.getElementById("arcImpNewDriveUrl")?.value || "").trim();
  const newSourceFile = (document.getElementById("arcImpNewSourceFile")?.value || "").trim() || sourceLabel;
  if (!items.length && !newDriveUrl) {
    showToast("請貼上表格資料、上傳 CSV，或至少填入原檔來源連結");
    return;
  }
  const newEv = {
    id: "proj_arc_custom_" + Date.now(),
    eventType: et,
    name: nameInput || `${yr} ${arcTypeLabel(et)}`,
    archiveDate: `${yr}-01-01`,
    eventDate: yr,
    theme: nameInput || newSourceFile || `${yr} ${arcTypeLabel(et)}`,
    eventTag: yr,
    venue: venue,
    sourceFile: newSourceFile,
    driveUrl: newDriveUrl,
    isCustomArchive: true,
    items: items
  };
  const list = loadCustomArchives();
  list.unshift(newEv);
  saveCustomArchives(list);
  arcSelectedId = newEv.id;
  arcCategoryFilter = "all";
  closeModal("detailModal");
  renderArchivesHub();
  showToast(`已建立「${newEv.name}」（${items.length} 筆${newDriveUrl ? "，已附原檔連結" : ""}）`);
}
function handleArchiveCsvImport() {
  const pasted = (document.getElementById("arcImpPaste")?.value || "").trim();
  if (pasted) {
    const rows = pasted.includes("\t") ? parseQuotedTSV(pasted) : parseSimpleCsv(pasted);
    commitArchiveImportRows(rows, "試算表貼上匯入");
    return;
  }
  const fileInput = document.getElementById("arcImpFile");
  if (fileInput && fileInput.files && fileInput.files[0]) {
    const file = fileInput.files[0];
    const reader = new FileReader();
    reader.onload = () => {
      const text = String(reader.result || "").replace(/^\uFEFF/, "");
      commitArchiveImportRows(parseSimpleCsv(text), file.name);
    };
    reader.readAsText(file, "utf-8");
    return;
  }
  const mode = document.getElementById("arcImpMode")?.value || "new";
  if (mode === "merge") {
    const driveUrl = (document.getElementById("arcImpDriveUrl")?.value || "").trim();
    const srcFile = (document.getElementById("arcImpSourceFile")?.value || "").trim();
    if (driveUrl || srcFile) {
      commitArchiveImportRows([], "雲端連結補充");
      return;
    }
  } else {
    const newDriveUrl = (document.getElementById("arcImpNewDriveUrl")?.value || "").trim();
    if (newDriveUrl) {
      commitArchiveImportRows([], "雲端原檔登錄");
      return;
    }
  }
  showToast("請貼上 Excel／試算表內容、選擇 CSV 檔，或填入原檔來源連結");
}

function renderArcStationCard(ev, st, showEventBadge) {
  const title = st.themeTitle || st.sourceName || "未命名項目";
  const fullRules = st.steps || st.briefRule || "";
  const shortRules = st.briefRule || (fullRules.length > 120 ? fullRules.slice(0, 120) + "…" : fullRules);
  const isLong = fullRules.length > shortRules.length + 10 || (st.script && st.script.length > 0);
  const isExpanded = arcExpandedUids.has(st.uid);
  const isOutdoor = ev.eventType !== "bigday" && ev.eventType !== "escape";
  const hostBits = [];
  if (st.hostTitle) hostBits.push(`角色：${st.hostTitle}`);
  if (st.host) hostBits.push(`${ev.eventType === "bigday" ? "主持" : "關主"}：${st.host}`);
  if (st.cohost) hostBits.push(`配搭：${st.cohost}`);
  if (st.ideaOwner) hostBits.push(`負責：${st.ideaOwner}`);
  if (st.duration) hostBits.push(`時間：${st.duration}`);
  return `
    <div class="arc-station-row">
      <div class="arc-spot-badge">#${esc(st.spot || "—")}</div>
      <div>
        <div class="arc-st-title">
          ${showEventBadge ? `<span class="arc-type-tag ${esc(ev.eventType || "hooray")}">${esc(ev.eventTag || (ev.archiveDate || "").slice(0, 4))} ${esc(arcTypeLabel(ev.eventType))}</span>` : ""}
          <span>${esc(title)}</span>
          ${st.mode ? `<span class="arc-badge">${esc(st.mode)}</span>` : ""}
          ${st.stationScale && st.stationScale !== "一般關" ? `<span class="arc-badge trial">${esc(st.stationScale)}</span>` : ""}
          ${st.water ? `<span class="arc-badge water">用水關</span>` : ""}
        </div>
        ${hostBits.length ? `<div class="arc-st-sub">${esc(hostBits.join(" ｜ "))}</div>` : ""}
        ${(isExpanded ? fullRules : shortRules) ? `<div class="arc-st-rule">${esc(isExpanded ? fullRules : shortRules)}</div>` : ""}
        ${isExpanded && st.script ? `<div class="arc-st-notes"><strong>${ev.eventType === "escape" ? "線索／提示：" : "台詞／劇本："}</strong>${esc(st.script)}</div>` : ""}
        ${isLong ? `<button type="button" class="arc-expand-btn" onclick="toggleArcExpand('${esc(st.uid)}')">${isExpanded ? "收合完整內容 ▲" : "展開完整內容 ▼"}</button>` : ""}
      </div>
      <div>
        ${st.props ? `<div class="arc-st-props-lbl">所需道具</div><div class="arc-st-props">${esc(st.props)}</div>` : `<div class="arc-st-props-lbl">所需道具</div><div class="arc-st-sub">未填寫</div>`}
        ${st.notes ? `<div class="arc-st-notes">${esc(st.notes)}</div>` : ""}
      </div>
      <div class="arc-st-actions">
        ${(() => {
          if (st.category === "流程總檔" || st.category === "場控檢討") return "";
          if (!isOutdoor) {
            return `<button type="button" class="arc-btn arc-write-only" onclick="openArchiveToMasterModal('${esc(ev.id)}','${esc(st.uid)}')" title="收入${esc(arcTypeLabel(ev.eventType))}母庫">收錄進母庫</button>`;
          }
          const m = findMasterMatchForArchived(st);
          const badge = m
            ? `<button type="button" class="arc-master-badge" onclick="openDetail('${esc(m.id)}')" title="點擊查看資料母庫：${esc(m.name)}">已在母庫 ${esc(m.id)}</button>`
            : `<button type="button" class="arc-btn arc-write-only" onclick="openArchiveToMasterModal('${esc(ev.id)}','${esc(st.uid)}')" title="將此關卡去年度化後收入資料母庫">收錄進母庫</button>`;
          return badge + `<button type="button" class="arc-btn arc-write-only" onclick="copyArchivedStationToActive('${esc(ev.id)}','${esc(st.uid)}')" title="將此關卡加入目前嘉年華／HOORAY 企劃">＋ 加入企劃</button>`;
        })()}
      </div>
    </div>
  `;
}

function renderArchivesHub(preserveSearchFocus) {
  const container = document.getElementById("archivesContainer");
  if (!container) return;
  let selStart = null, selEnd = null;
  if (preserveSearchFocus) {
    const prev = document.getElementById("arcSearchInput");
    if (prev && document.activeElement === prev) {
      selStart = prev.selectionStart;
      selEnd = prev.selectionEnd;
    }
  }
  const allEvents = getAllArchivedEvents();
  const totalStations = allEvents.reduce((acc, ev) => acc + (ev.items ? ev.items.length : 0), 0);
  const hoorayCnt = allEvents.filter(e => e.eventType === "hooray").length;
  const springCnt = allEvents.filter(e => e.eventType === "spring_carnival").length;
  const autumnCnt = allEvents.filter(e => e.eventType === "autumn_carnival").length;
  const bigdayCnt = allEvents.filter(e => e.eventType === "bigday").length;
  const escapeCnt = allEvents.filter(e => e.eventType === "escape").length;
  const withSourceCnt = allEvents.filter(e => e.driveUrl).length;

  const filteredEvents = allEvents.filter(ev => arcCategoryFilter === "all" || ev.eventType === arcCategoryFilter);
  if (!filteredEvents.some(e => e.id === arcSelectedId)) {
    arcSelectedId = filteredEvents.length ? filteredEvents[0].id : "";
  }

  const q = arcSearchQuery.trim().toLowerCase();
  const isCrossSearch = q.length > 0 || arcWaterOnly;

  let bodyHtml = "";
  if (isCrossSearch) {
    const matches = [];
    filteredEvents.forEach(ev => {
      (ev.items || []).forEach(st => {
        if (arcWaterOnly && !st.water) return;
        if (q) {
          const hay = [
            ev.name, ev.theme, ev.eventTag, ev.sourceFile,
            st.themeTitle, st.sourceName, st.briefRule, st.steps,
            st.props, st.hostTitle, st.host, st.cohost, st.ideaOwner, st.script, st.notes
          ].join(" ").toLowerCase();
          if (!hay.includes(q)) return;
        }
        matches.push({ ev, st });
      });
    });
    bodyHtml = `
      <div class="arc-detail-card">
        <div class="arc-detail-hdr">
          <div>
            <h3 class="arc-detail-title">跨屆搜尋結果（共 ${matches.length} 筆）</h3>
            <div class="arc-detail-meta">
              <span>範圍：${arcCategoryFilter === "all" ? "全部歷屆" : arcTypeLabel(arcCategoryFilter)}${arcWaterOnly ? " ・ 僅看用水關" : ""}${q ? ` ・ 關鍵字「${esc(arcSearchQuery.trim())}」` : ""}</span>
            </div>
          </div>
          <div class="arc-detail-actions">
            <button type="button" class="arc-btn" onclick="arcWaterOnly=false;clearArcSearch();">回到各屆瀏覽</button>
          </div>
        </div>
        <div class="arc-station-list">
          ${matches.length
            ? matches.map(m => renderArcStationCard(m.ev, m.st, true)).join("")
            : `<div style="padding:36px 20px;text-align:center;color:var(--muted);font-size:14px;">沒有找到符合條件的歷屆項目，試試換個關鍵字或取消篩選。</div>`}
        </div>
      </div>
    `;
  } else {
    const curEv = filteredEvents.find(e => e.id === arcSelectedId) || filteredEvents[0];
    const renderCardBtn = ev => {
      const yr = ev.eventTag || (ev.archiveDate || "").slice(0, 4) || "歷屆";
      const stCnt = (ev.items || []).length;
      const wCnt = (ev.items || []).filter(i => i.water).length;
      const unit = (ev.eventType === "bigday" || ev.eventType === "escape") ? "筆" : "關";
      return `
        <button type="button" class="arc-ev-card ${curEv && curEv.id === ev.id ? "active" : ""}" onclick="selectArcEvent('${esc(ev.id)}')">
          <div class="arc-ev-top">
            <span class="arc-type-tag ${esc(ev.eventType || "hooray")}">${esc(yr)} ${esc(arcTypeLabel(ev.eventType))}</span>
            <span class="arc-ev-cnt">${stCnt} ${unit}</span>
          </div>
          <div class="arc-ev-name">${esc(ev.name)}</div>
          <div class="arc-ev-meta">
            <span>${esc(ev.venue || "")}</span>
            ${wCnt > 0 ? `<span>・ 用水 ${wCnt} 關</span>` : ""}
            ${ev.driveUrl ? `<span>・ 含原檔連結</span>` : ""}
          </div>
        </button>
      `;
    };
    const CAT_ORDER = ["hooray", "spring_carnival", "autumn_carnival", "bigday", "escape"];
    let cardsHtml = "";
    if (arcCategoryFilter === "all") {
      const groups = [];
      CAT_ORDER.forEach(et => {
        const list = filteredEvents.filter(e => e.eventType === et);
        if (list.length) groups.push({ et, label: arcTypeLabel(et), list });
      });
      const others = filteredEvents.filter(e => !CAT_ORDER.includes(e.eventType));
      if (others.length) groups.push({ et: "other", label: "其他歷屆", list: others });
      cardsHtml = groups.map(g => `
        <div class="arc-cat-group">
          <div class="arc-cat-group-hdr">
            <span class="arc-type-tag ${esc(g.et)}">${esc(g.label)}</span>
            <span class="arc-cat-group-cnt">${g.list.length} 屆</span>
          </div>
          <div class="arc-events-grid">
            ${g.list.map(renderCardBtn).join("")}
          </div>
        </div>
      `).join("");
    } else {
      cardsHtml = `<div class="arc-events-grid">${filteredEvents.map(renderCardBtn).join("")}</div>`;
    }
    const isCurOutdoor = curEv && curEv.eventType !== "bigday" && curEv.eventType !== "escape";
    const curUnit = isCurOutdoor ? "關" : "筆";
    const detailHtml = curEv ? `
      <div class="arc-detail-card">
        <div class="arc-detail-hdr">
          <div>
            <h3 class="arc-detail-title">${esc(curEv.name)}</h3>
            <div class="arc-detail-meta">
              <span>主題：${esc(curEv.theme || "—")}</span>
              <span>場地：${esc(curEv.venue || "—")}</span>
              <span>共 ${(curEv.items || []).length} ${curUnit}${isCurOutdoor ? `（用水 ${(curEv.items || []).filter(i => i.water).length} 關）` : ""}</span>
              ${curEv.sourceFile ? `<span>原檔來源：${esc(curEv.sourceFile)}</span>` : ""}
            </div>
          </div>
          <div class="arc-detail-actions">
            <button type="button" class="arc-btn arc-btn-primary arc-write-only" onclick="openArchiveImportModal('${esc(curEv.id)}')">＋ 補充匯入／原檔來源</button>
            ${isCurOutdoor
              ? `<button type="button" class="arc-btn arc-write-only" onclick="cloneArchivedEventToPlan('${esc(curEv.id)}')">帶入當年度工作區</button>`
              : (curEv.sourceProjectId ? `<button type="button" class="arc-btn" onclick="jumpToSourceHubProject('${esc(curEv.eventType)}','${esc(curEv.sourceProjectId)}')">前往${esc(arcTypeLabel(curEv.eventType))}館 ↗</button>` : "")}
            ${curEv.driveUrl ? `<a class="arc-btn" href="${esc(curEv.driveUrl)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">開啟原檔來源 ↗</a>` : ""}
            <button type="button" class="arc-btn" onclick="exportArchivedEventCsv('${esc(curEv.id)}')">匯出 CSV</button>
            ${curEv._hasSupplement ? `<button type="button" class="arc-btn arc-write-only" onclick="resetArchiveSupplement('${esc(curEv.id)}')" style="color:#B45309;">還原補充</button>` : ""}
            ${curEv.isCustomArchive ? `<button type="button" class="arc-btn arc-write-only" onclick="deleteCustomArchiveEvent('${esc(curEv.id)}')" style="color:#B91C1C;">移除</button>` : ""}
          </div>
        </div>
        <div class="arc-station-list">
          ${(curEv.items || []).length
            ? (curEv.items || []).map(st => renderArcStationCard(curEv, st, false)).join("")
            : `<div style="padding:32px 20px;text-align:center;color:var(--muted);font-size:13.5px;">目前尚未匯入明細資料，可點右上方「＋ 補充匯入／原檔來源」從 Excel／Google 試算表貼上或上傳 CSV。</div>`}
        </div>
      </div>
    ` : `<div style="padding:36px 20px;text-align:center;color:var(--muted);">此分類目前沒有歷屆檔案。</div>`;
    bodyHtml = cardsHtml + detailHtml;
  }

  container.innerHTML = `
    <div class="arc-shell">
      <div class="arc-hero">
        <div>
          <h2 class="arc-hero-title">歷屆活動檔案庫（2017–2026）</h2>
          <p class="arc-hero-sub">收錄歷年 HOORAY、春秋嘉年華、BIG DAY 與密室逃脫的原始資料與雲端原檔來源；支援跨屆檢索、從 Excel／試算表補充匯入整合，並可將大地關卡直接帶入當年度工作區。</p>
        </div>
        <div class="arc-kpi-row">
          <div class="arc-kpi"><div class="arc-kpi-val">${allEvents.length} 屆</div><div class="arc-kpi-lbl">歷屆存檔</div></div>
          <div class="arc-kpi"><div class="arc-kpi-val">${totalStations} 筆</div><div class="arc-kpi-lbl">收錄項目總數</div></div>
          <div class="arc-kpi"><div class="arc-kpi-val">${withSourceCnt} 份</div><div class="arc-kpi-lbl">附原檔連結</div></div>
        </div>
      </div>
      <div class="arc-toolbar">
        <div class="arc-search-wrap">
          <input id="arcSearchInput" class="arc-search-input" type="search" value="${esc(arcSearchQuery)}"
            placeholder="跨屆搜尋關卡名、BIG DAY 節目、密室謎題、道具、台詞或原檔名..."
            oninput="onArcSearchInput(this.value)" />
          ${arcSearchQuery ? `<button type="button" class="arc-search-clear" onclick="clearArcSearch()" aria-label="清除搜尋">✕</button>` : ""}
        </div>
        <div class="arc-chips">
          <button type="button" class="arc-chip ${arcCategoryFilter === "all" ? "active" : ""}" onclick="setArcCategory('all')">全部 (${allEvents.length})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "hooray" ? "active" : ""}" onclick="setArcCategory('hooray')">HOORAY (${hoorayCnt})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "spring_carnival" ? "active" : ""}" onclick="setArcCategory('spring_carnival')">春日嘉年華 (${springCnt})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "autumn_carnival" ? "active" : ""}" onclick="setArcCategory('autumn_carnival')">秋日嘉年華 (${autumnCnt})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "bigday" ? "active" : ""}" onclick="setArcCategory('bigday')">BIG DAY (${bigdayCnt})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "escape" ? "active" : ""}" onclick="setArcCategory('escape')">密室逃脫 (${escapeCnt})</button>
          <button type="button" class="arc-chip ${arcWaterOnly ? "active" : ""}" onclick="toggleArcWaterOnly()">僅看用水關</button>
        </div>
      </div>
      ${bodyHtml}
    </div>
  `;

  if (preserveSearchFocus && selStart !== null) {
    const inp = document.getElementById("arcSearchInput");
    if (inp) {
      inp.focus();
      try { inp.setSelectionRange(selStart, selEnd); } catch (e) {}
    }
  }
}

function renderMeetingsArchive() {
  const box = document.getElementById("meetingsArchiveContainer");
  if (!box) return;
  const statsEl = document.getElementById("headerStats");
  if (statsEl && activeHub === "meetings") statsEl.textContent = `會議記錄 ${meetingArchive.length} 篇`;

  const list = getFilteredArchiveMeetings();
  if (!list.some(x => x.id === activeArchiveMeetingId)) {
    activeArchiveMeetingId = list[0] ? list[0].id : "";
  }
  const active = list.find(x => x.id === activeArchiveMeetingId) || null;
  const catCls = c => "c-" + String(c || "").replace(/\s+/g, "");

  box.innerHTML = `
    <div class="ma-hero">
      <div>
        <h2>會議記錄總庫（共 ${meetingArchive.length} 篇）</h2>
        <p>所有在嘉年華／HOORAY「③ 會議記錄」或「散會功課產生器」儲存的內容都會自動同步到這裡；也可以直接新增 BIG DAY、密室逃脫或組務例會紀錄，跨年度一次搜尋。</p>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button type="button" class="btn-primary" onclick="addArchiveMeetingRecord()">＋ 新增會議記錄</button>
        <button type="button" class="reset-btn" onclick="openMeetingExportModal()">選擇匯出</button>
      </div>
    </div>

    <div class="ma-toolbar">
      <input type="text" class="ma-search" placeholder="搜尋會議標題、決議關鍵字（如：終界之眼、雨備、預算、史蒂芬）..." value="${esc(maSearchQuery)}" oninput="setMaSearch(this.value)" />
      ${MEETING_CATS.map(c => `<button type="button" class="ma-cat-chip ${maFilterCat === c ? "active" : ""}" onclick="setMaCategory('${c}')">${c}</button>`).join("")}
    </div>

    <div class="ma-layout">
      <div class="ma-list">
        ${list.length ? list.map(m => `
          <button type="button" class="ma-item ${m.id === activeArchiveMeetingId ? "active" : ""}" onclick="selectArchiveMeeting('${esc(m.id)}')">
            <div class="ma-item-top">
              <span class="ma-badge ${catCls(m.category)}">${esc(m.category || "組務例會")}</span>
              <span class="ma-date">${esc(m.date || "")}</span>
            </div>
            <div class="ma-title">${esc(m.title || "未命名會議記錄")}</div>
            <div class="ma-sub">${esc(m.projectName || m.attendees || "點擊檢視與編輯內容")}</div>
          </button>
        `).join("") : `<div class="ma-editor" style="text-align:center;color:#64748B;">找不到符合條件的會議記錄，可清除搜尋或點「＋ 新增會議記錄」。</div>`}
      </div>

      <div class="ma-editor">
        ${active ? `
          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:12px;">
            <div style="font-size:12px;color:#64748B;font-weight:700;">
              ${active.sourceMeetingId ? "已與專案「③ 會議記錄」自動連動" : "獨立存檔紀錄"}
            </div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">
              ${active.formUrl ? `<a class="reset-btn" style="text-decoration:none;color:var(--primary);background:var(--primary-light);" href="${esc(active.formUrl)}" target="_blank" rel="noopener">開啟外部文件／表單</a>` : ""}
              <button type="button" class="reset-btn" onclick="copyArchiveMeetingText('${esc(active.id)}')">複製整篇（貼 LINE）</button>
              <button type="button" class="reset-btn" onclick="exportSingleArchiveMeetingCSV('${esc(active.id)}')">匯出此篇 CSV</button>
              <button type="button" class="reset-btn" onclick="printArchiveMeetings(['${esc(active.id)}'])">列印／存 PDF</button>
              <button type="button" class="reset-btn" style="color:var(--danger-fg);" onclick="deleteArchiveMeeting('${esc(active.id)}')">刪除</button>
            </div>
          </div>

          <div class="ma-meta-grid">
            <div class="ma-field" style="grid-column:span 2;">
              <label>會議標題</label>
              <input type="text" value="${esc(active.title || "")}" oninput="updateArchiveMeetingField('${esc(active.id)}','title',this.value)" />
            </div>
            <div class="ma-field">
              <label>開會日期（新到舊排序）</label>
              <input type="date" value="${esc(normalizeMeetingDate(active.date))}" onchange="updateArchiveMeetingField('${esc(active.id)}','date',this.value,true)" />
            </div>
            <div class="ma-field">
              <label>所屬活動類別</label>
              <select onchange="updateArchiveMeetingField('${esc(active.id)}','category',this.value,true)">
                ${MEETING_CATS.slice(1).map(c => `<option value="${c}" ${active.category === c ? "selected" : ""}>${c}</option>`).join("")}
              </select>
            </div>
            <div class="ma-field">
              <label>所屬專案／活動名稱</label>
              <input type="text" value="${esc(active.projectName || "")}" placeholder="例：2026 嘉年華、聖誕 BIG DAY" oninput="updateArchiveMeetingField('${esc(active.id)}','projectName',this.value)" />
            </div>
            <div class="ma-field">
              <label>與會人員／紀錄者</label>
              <input type="text" list="teamRosterDatalist" value="${esc(active.attendees || "")}" placeholder="例：阿拍、苡瑄、若晴" oninput="updateArchiveMeetingField('${esc(active.id)}','attendees',this.value)" />
            </div>
            <div class="ma-field">
              <label>下次開會時間</label>
              <input type="text" value="${esc(active.nextMeeting || "")}" placeholder="例：6/22 晚上 8:00" oninput="updateArchiveMeetingField('${esc(active.id)}','nextMeeting',this.value)" />
            </div>
            <div class="ma-field">
              <label>相關連結（Google Doc／表單）</label>
              <input type="url" value="${esc(active.formUrl || "")}" placeholder="https://..." onchange="updateArchiveMeetingField('${esc(active.id)}','formUrl',this.value,true)" />
            </div>
          </div>

          <div class="ma-field">
            <label>會議記錄大格子（支援自由書寫、插入大表格、貼上截圖或上傳圖片・自動即時存檔）</label>
            ${buildRichMeetingEditorHtml("archiveMtgEditor", getMeetingRichHtml(active), "archive", active.id)}
            ${buildParkingLotHtml("archive", active.id, active.parkingLot || [], "archiveMtgEditor")}
          </div>
        ` : `<div style="text-align:center;padding:48px 16px;color:#64748B;">請從左側選擇一篇會議記錄，或點擊右上角「＋ 新增會議記錄」。</div>`}
      </div>
    </div>
  `;
}

function setMaCategory(cat) {
  maFilterCat = cat;
  renderMeetingsArchive();
}

function setMaSearch(q) {
  maSearchQuery = q;
  renderMeetingsArchive();
}

function selectArchiveMeeting(id) {
  activeArchiveMeetingId = id;
  renderMeetingsArchive();
}

function addArchiveMeetingRecord() {
  const today = new Date().toISOString().slice(0, 10);
  const defaultCat = maFilterCat !== "全部" ? maFilterCat : "組務例會";
  const rec = {
    id: "ma_" + Date.now(),
    title: `${today.replace(/-/g, "/")} ${defaultCat}會議記錄`,
    date: today,
    category: defaultCat,
    projectId: "",
    projectName: "",
    nextMeeting: "",
    attendees: "",
    formUrl: "",
    sourceMeetingId: "",
    summary: "【討論重點】\n1. \n\n【決議事項】\n・\n\n【回家作業＆負責人】\n・",
    updatedAt: new Date().toISOString()
  };
  meetingArchive.unshift(rec);
  activeArchiveMeetingId = rec.id;
  saveMeetingArchive();
  renderMeetingsArchive();
  showToast("已新增會議記錄並存檔至會議記錄庫！");
}

function updateArchiveMeetingField(id, field, val, rerender) {
  const rec = meetingArchive.find(x => x.id === id);
  if (!rec) return;
  rec[field] = val;
  rec.updatedAt = new Date().toISOString();
  saveMeetingArchive();
  if (rerender) renderMeetingsArchive();
}

function deleteArchiveMeeting(id) {
  const idx = meetingArchive.findIndex(x => x.id === id);
  if (idx === -1) return;
  const removed = meetingArchive[idx];
  meetingArchive.splice(idx, 1);
  saveMeetingArchive();
  renderMeetingsArchive();
  showToast(`已刪除「${removed.title}」`, () => {
    meetingArchive.splice(Math.min(idx, meetingArchive.length), 0, removed);
    activeArchiveMeetingId = removed.id;
    saveMeetingArchive();
    renderMeetingsArchive();
    showToast("已復原會議記錄！");
  });
}

function copyArchiveMeetingText(id) {
  const rec = meetingArchive.find(x => x.id === id);
  if (!rec) return;
  const lines = [
    `【${rec.title}】`,
    `日期：${rec.date || ""}｜類別：${rec.category || ""}`,
    rec.projectName ? `所屬活動：${rec.projectName}` : "",
    rec.attendees ? `與會人員：${rec.attendees}` : "",
    rec.nextMeeting ? `下次開會：${rec.nextMeeting}` : "",
    rec.formUrl ? `相關連結：${rec.formUrl}` : "",
    "",
    rec.summary || ""
  ].filter((x, i) => i >= 6 || x !== "");
  copyText(lines.join("\n"), "已複製會議記錄（可直接貼到 LINE 群組）！");
}

function sanitizeMeetingFilenamePart(s) {
  return String(s || "會議記錄").replace(/[\\/:*?"<>|\s]+/g, "_").replace(/^_+|_+$/g, "").slice(0, 40) || "會議記錄";
}

function exportArchiveMeetingsCSVByIds(ids) {
  const idSet = new Set(ids || []);
  const targets = meetingArchive.filter(m => idSet.has(m.id));
  if (!targets.length) {
    showToast("請至少勾選一篇要匯出的會議記錄！");
    return;
  }
  const headers = ["日期", "類別", "會議標題", "所屬活動", "與會人員", "下次開會", "連結", "內容摘要"];
  const escCsv = v => '"' + String(v || "").replace(/"/g, '""') + '"';
  const rows = [headers.join(",")].concat(
    targets.map(m =>
      [m.date, m.category, m.title, m.projectName, m.attendees, m.nextMeeting, m.formUrl, m.summary].map(escCsv).join(",")
    )
  );
  const stamp = new Date().toISOString().slice(0, 10);
  const filename = targets.length === 1
    ? `會議記錄_${sanitizeMeetingFilenamePart(targets[0].date || stamp)}_${sanitizeMeetingFilenamePart(targets[0].title)}.csv`
    : `活動組會議記錄_已選${targets.length}篇_${stamp}.csv`;
  downloadBlob("\uFEFF" + rows.join("\n"), filename, "text/csv;charset=utf-8");
  showToast(targets.length === 1 ? `已匯出單篇會議記錄 CSV（${targets[0].title || "未命名"}）！` : `已匯出 ${targets.length} 篇會議記錄 CSV！`);
}

function exportSingleArchiveMeetingCSV(id) {
  exportArchiveMeetingsCSVByIds([id]);
}

function printArchiveMeetings(ids) {
  const idSet = new Set(ids || []);
  const targets = meetingArchive.filter(m => idSet.has(m.id));
  if (!targets.length) {
    showToast("請至少勾選一篇要輸出的會議記錄！");
    return;
  }
  const sectionsHtml = targets.map((m, idx) => {
    const bodyHtml = getMeetingRichHtml(m);
    const parkItems = Array.isArray(m.parkingLot) && m.parkingLot.length
      ? `<div class="mt-park"><h4>會後暫存／待追蹤事項</h4><ul>${m.parkingLot.map(p => `<li>${esc(typeof p === "string" ? p : (p.text || ""))}</li>`).join("")}</ul></div>`
      : "";
    return `
      <article class="mt-doc ${idx < targets.length - 1 ? "mt-break" : ""}">
        <div class="mt-eyebrow">CHANGE LIFE CHURCH｜活動組會議記錄</div>
        <h1>${esc(m.title || "未命名會議記錄")}</h1>
        <table class="mt-meta">
          <tr><th>開會日期</th><td>${esc(m.date || "—")}</td><th>活動類別</th><td>${esc(m.category || "組務例會")}</td></tr>
          <tr><th>所屬活動</th><td>${esc(m.projectName || "—")}</td><th>與會人員</th><td>${esc(m.attendees || "—")}</td></tr>
          <tr><th>下次開會</th><td>${esc(m.nextMeeting || "—")}</td><th>相關連結</th><td>${m.formUrl ? `<a href="${esc(m.formUrl)}" target="_blank" rel="noopener">${esc(m.formUrl)}</a>` : "—"}</td></tr>
        </table>
        <div class="mt-body">${bodyHtml}</div>
        ${parkItems}
      </article>
    `;
  }).join("");
  const docTitle = targets.length === 1
    ? `${targets[0].title || "會議記錄"}｜活動組`
    : `活動組會議記錄（已選 ${targets.length} 篇）`;
  const fullHtml = `<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="UTF-8"><title>${esc(docTitle)}</title>
<style>  @page { size: A4; margin: 16mm; }
  body { font-family: -apple-system, BlinkMacSystemFont, "Noto Sans TC", "PingFang TC", "Microsoft JhengHei", sans-serif; color: #1E293B; line-height: 1.65; margin: 0; padding: 24px; background: #F8FAFC; }
  .mt-print-bar { max-width: 820px; margin: 0 auto 16px; display: flex; justify-content: flex-end; gap: 8px; }
  .mt-print-btn { padding: 8px 16px; border-radius: 8px; border: none; background: #14532D; color: #fff; font-weight: 700; cursor: pointer; font-size: 13px; }
  .mt-doc { max-width: 820px; margin: 0 auto 24px; background: #fff; padding: 28px 32px; border-radius: 12px; border: 1px solid #E2E8F0; }
  .mt-eyebrow { font-size: 11px; letter-spacing: 0.08em; font-weight: 700; color: #0F766E; margin-bottom: 4px; }
  .mt-doc h1 { font-size: 22px; margin: 0 0 14px; color: #0F172A; }
  .mt-meta { width: 100%; border-collapse: collapse; margin-bottom: 18px; font-size: 13px; }
  .mt-meta th, .mt-meta td { border: 1px solid #CBD5E1; padding: 7px 10px; text-align: left; vertical-align: top; }
  .mt-meta th { width: 15%; background: #F1F5F9; color: #334155; font-weight: 700; }
  .mt-body { font-size: 14px; }
  .mt-body h2, .mt-body h3 { color: #0F172A; margin: 14px 0 6px; }
  .mt-body table { width: 100%; border-collapse: collapse; margin: 10px 0; font-size: 13px; }
  .mt-body table th, .mt-body table td { border: 1px solid #CBD5E1; padding: 6px 8px; }
  .mt-body img { max-width: 100%; height: auto; border-radius: 6px; margin: 8px 0; }
  .mt-park { margin-top: 16px; padding: 12px 14px; background: #FFFBEB; border: 1px solid #FDE68A; border-radius: 8px; font-size: 13px; }
  .mt-park h4 { margin: 0 0 6px; color: #92400E; }
  .mt-park ul { margin: 0; padding-left: 18px; }
  @media print {
    body { background: #fff; padding: 0; }
    .mt-print-bar { display: none; }
    .mt-doc { border: none; padding: 0; margin: 0; max-width: none; }
    .mt-break { page-break-after: always; }
  }</style></head><body>
  <div class="mt-print-bar"><button class="mt-print-btn" onclick="window.print()">列印／另存為 PDF</button></div>
  ${sectionsHtml}
</body></html>`;
  const w = window.open("", "_blank");
  if (w) {
    w.document.open();
    w.document.write(fullHtml);
    w.document.close();
    showToast(targets.length === 1 ? `已開啟單篇會議記錄列印／PDF 視窗！` : `已開啟 ${targets.length} 篇會議記錄列印／PDF 視窗！`);
  } else {
    const stamp = new Date().toISOString().slice(0, 10);
    const filename = targets.length === 1
      ? `會議記錄_${sanitizeMeetingFilenamePart(targets[0].date || stamp)}_${sanitizeMeetingFilenamePart(targets[0].title)}.html`
      : `活動組會議記錄_已選${targets.length}篇_${stamp}.html`;
    downloadBlob(fullHtml, filename, "text/html;charset=utf-8");
    showToast("瀏覽器封鎖了彈出視窗，已改為下載獨立列印版 HTML！");
  }
}

function openMeetingExportModal() {
  const bd = document.getElementById("meetingExportBackdrop");
  const listEl = document.getElementById("meExportList");
  if (!bd || !listEl) return;
  const list = getFilteredArchiveMeetings();
  if (!list.length) {
    showToast("目前清單中沒有可匯出的會議記錄！");
    return;
  }
  const catCls = c => "c-" + String(c || "").replace(/\s+/g, "");
  const defaultId = list.some(m => m.id === activeArchiveMeetingId) ? activeArchiveMeetingId : list[0].id;
  listEl.innerHTML = list.map(m => `
    <label class="me-export-row">
      <input type="checkbox" class="me-export-chk" value="${esc(m.id)}" ${m.id === defaultId ? "checked" : ""} onchange="updateMeetingExportCount()" />
      <div class="me-export-info">
        <div class="me-export-top">
          <span class="ma-badge ${catCls(m.category)}">${esc(m.category || "組務例會")}</span>
          <span class="ma-date">${esc(m.date || "")}</span>
          ${m.id === activeArchiveMeetingId ? `<span style="font-size:11px;font-weight:700;color:var(--primary);">目前檢視</span>` : ""}
        </div>
        <div class="me-export-title">${esc(m.title || "未命名會議記錄")}</div>
        ${m.projectName || m.attendees ? `<div class="me-export-sub">${esc(m.projectName || m.attendees)}</div>` : ""}
      </div>
    </label>
  `).join("");
  updateMeetingExportCount();
  bd.classList.add("open");
}

function closeMeetingExportModal() {
  const bd = document.getElementById("meetingExportBackdrop");
  if (bd) bd.classList.remove("open");
}

function toggleMeetingExportAll(mode) {
  const chks = document.querySelectorAll("#meExportList .me-export-chk");
  chks.forEach(c => {
    if (mode === "all") c.checked = true;
    else if (mode === "none") c.checked = false;
    else if (mode === "active") c.checked = (c.value === activeArchiveMeetingId);
  });
  updateMeetingExportCount();
}

function updateMeetingExportCount() {
  const chks = document.querySelectorAll("#meExportList .me-export-chk");
  const checked = Array.from(chks).filter(c => c.checked).length;
  const el = document.getElementById("meExportCount");
  if (el) el.textContent = `已選 ${checked} / ${chks.length} 篇`;
}

function runMeetingExport(format) {
  const ids = Array.from(document.querySelectorAll("#meExportList .me-export-chk:checked")).map(c => c.value);
  if (!ids.length) {
    showToast("請至少勾選一篇要匯出的會議記錄！");
    return;
  }
  closeMeetingExportModal();
  if (format === "pdf") printArchiveMeetings(ids);
  else exportArchiveMeetingsCSVByIds(ids);
}

/* === v29: Rich-Document Meeting Canvas (大格子自由書寫＋大表格＋圖片) === */
function plainTextToRichHtml(text) {
  const s = String(text || "").trim();
  if (!s) return "<p><br></p>";
  return s.split(/\n/).map(line => {
    const t = line.trim();
    if (!t) return "<p><br></p>";
    if (/^【.+】$/.test(t)) return `<h3>${esc(t.slice(1, -1))}</h3>`;
    return `<p>${esc(line)}</p>`;
  }).join("");
}

function getMeetingRichHtml(m) {
  if (!m) return "<p><br></p>";
  if (m.richHtml && String(m.richHtml).trim()) return m.richHtml;
  if (Array.isArray(m.sections) && m.sections.length) {
    const blocks = m.sections.map(sec => {
      const bodyHtml = (sec.body || "").trim()
        ? String(sec.body).trim().split(/\n/).map(l => `<p>${esc(l)}</p>`).join("")
        : "<p><br></p>";
      return `<h3>${esc(sec.title || "")}</h3>${bodyHtml}`;
    }).join("");
    return blocks || "<p><br></p>";
  }
  return plainTextToRichHtml(m.summary || m.body || "");
}

function richHtmlToPlainText(html) {
  if (!html) return "";
  if (typeof document === "undefined" || !document.createElement) {
    return String(html).replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
  }
  const tmp = document.createElement("div");
  tmp.innerHTML = html;
  // Convert tables cleanly to pipe-separated rows for LINE / CSV
  if (typeof tmp.querySelectorAll === "function") {
    tmp.querySelectorAll(".mtg-img-bar").forEach(el => { if (el.remove) el.remove(); });
    tmp.querySelectorAll("table").forEach(tbl => {
      const rows = [];
      tbl.querySelectorAll("tr").forEach(tr => {
        const cells = [];
        tr.querySelectorAll("th,td").forEach(td => cells.push((td.textContent || "").trim()));
        if (cells.some(Boolean)) rows.push(cells.join(" ｜ "));
      });
      const rep = document.createElement("div");
      rep.textContent = "\n" + rows.join("\n") + "\n";
      if (tbl.replaceWith) tbl.replaceWith(rep);
    });
    tmp.querySelectorAll("img").forEach(img => {
      const rep = document.createElement("span");
      rep.textContent = "[附圖]";
      if (img.replaceWith) img.replaceWith(rep);
    });
  }
  const raw = (tmp.innerText || tmp.textContent || "").replace(/\n{3,}/g, "\n\n").trim();
  return raw;
}

function buildRichMeetingEditorHtml(editorId, htmlContent, targetType, recordId) {
  const safeType = esc(targetType);
  const safeId = esc(recordId || "");
  return `
    <div class="rich-mtg-wrap" data-editor-id="${editorId}" data-target-type="${safeType}" data-record-id="${safeId}">
      <div class="rich-tb" onmousedown="event.preventDefault()">
        <button type="button" class="rich-btn" title="大標題" onclick="richExec('${editorId}','formatBlock','H2')">H2</button>
        <button type="button" class="rich-btn" title="小標題" onclick="richExec('${editorId}','formatBlock','H3')">H3</button>
        <button type="button" class="rich-btn" title="一般內文" onclick="richExec('${editorId}','formatBlock','P')">內文</button>
        <button type="button" class="rich-btn" title="粗體" onclick="richExec('${editorId}','bold')"><b>B</b></button>
        <button type="button" class="rich-btn" title="底線" onclick="richExec('${editorId}','underline')"><u>U</u></button>
        <button type="button" class="rich-btn" title="螢光標記" onclick="richExec('${editorId}','hiliteColor','#FEF08A')">標記</button>
        <span class="rich-tb-sep"></span>
        <button type="button" class="rich-btn" title="項目清單" onclick="richExec('${editorId}','insertUnorderedList')">項目清單</button>
        <button type="button" class="rich-btn" title="編號清單" onclick="richExec('${editorId}','insertOrderedList')">編號清單</button>
        <button type="button" class="rich-btn" title="插入待辦勾選" onclick="richInsertTodo('${editorId}')">待辦框</button>
        <button type="button" class="rich-btn primary-tool" title="臨時新增自訂主題區塊（如：服裝、雨備、預算）" onclick="richInsertCustomBlock('${editorId}')">＋ 額外區塊</button>
        <span class="rich-tb-sep"></span>
        <button type="button" class="rich-btn primary-tool" onclick="richInsertTable('${editorId}')">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M9 4v16M15 4v16"/></svg>
          插入大表格
        </button>
        <button type="button" class="rich-btn" title="在游標所在表格新增一列" onclick="richModifyTable('${editorId}','addRow')">＋加列</button>
        <button type="button" class="rich-btn" title="在游標所在表格新增一欄" onclick="richModifyTable('${editorId}','addCol')">＋加欄</button>
        <button type="button" class="rich-btn" title="刪除目前列" onclick="richModifyTable('${editorId}','delRow')">−刪列</button>
        <button type="button" class="rich-btn" title="刪除目前欄" onclick="richModifyTable('${editorId}','delCol')">−刪欄</button>
        <span class="rich-tb-sep"></span>
        <button type="button" class="rich-btn primary-tool" onclick="richTriggerImageUpload('${editorId}')">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="8.5" cy="9.5" r="1.5"/><path d="M21 16l-5-5-4 4-2-2-7 7"/></svg>
          插入圖片
        </button>
        <input type="file" id="${editorId}_imgInput" accept="image/*" multiple style="display:none;" onchange="richHandleImageFiles('${editorId}',this.files);this.value='';" />
      </div>
      <div id="${editorId}" class="rich-canvas" contenteditable="true"
           data-target-type="${safeType}" data-record-id="${safeId}"
           data-placeholder="直接點這裡自由打字、按上方按鈕插入大表格或圖片，也可以直接 Cmd+V / Ctrl+V 貼上截圖或拖曳圖片進來..."
           oninput="scheduleRichMeetingSave('${editorId}')"
           onpaste="richHandlePaste(event,'${editorId}')"
           ondragover="event.preventDefault()"
           ondrop="richHandleDrop(event,'${editorId}')">${htmlContent}</div>
      <div class="mtg-rich-tip">
        <span>支援直接 <b>Cmd+V / Ctrl+V 貼上截圖</b> 或 <b>拖曳圖片</b> 進大格子（會自動壓縮，不卡頓、可離線存檔）</span>
        <span>表格內點任一格即可用上方「＋加列／＋加欄」隨時擴充</span>
      </div>
    </div>
  `;
}

const _richSaveTimers = {};
function scheduleRichMeetingSave(editorId) {
  if (_richSaveTimers[editorId]) clearTimeout(_richSaveTimers[editorId]);
  _richSaveTimers[editorId] = setTimeout(() => {
    delete _richSaveTimers[editorId];
    saveRichMeetingContent(editorId);
  }, 350);
}
function flushPendingRichSaves() {
  Object.keys(_richSaveTimers).forEach(edId => {
    clearTimeout(_richSaveTimers[edId]);
    delete _richSaveTimers[edId];
    saveRichMeetingContent(edId);
  });
}
if (typeof window !== "undefined" && window.addEventListener) {
  window.addEventListener("beforeunload", flushPendingRichSaves);
}

function saveRichMeetingContent(editorId) {
  const el = document.getElementById(editorId);
  if (!el) return;
  const targetType = el.dataset.targetType;
  const recordId = el.dataset.recordId;
  const html = el.innerHTML;
  const plain = richHtmlToPlainText(html);

  if (targetType === "archive") {
    const rec = meetingArchive.find(x => x.id === recordId);
    if (!rec) return;
    rec.richHtml = html;
    rec.summary = plain;
    rec.updatedAt = new Date().toISOString();
    // Bidirectional sync back to linked project meeting if any
    if (rec.sourceMeetingId && rec.projectId) {
      const proj = projects.find(p => p.id === rec.projectId);
      if (proj && Array.isArray(proj.meetings)) {
        const pm = proj.meetings.find(m => m.id === rec.sourceMeetingId);
        if (pm) { pm.richHtml = html; saveProjects(); }
      }
    }
    saveMeetingArchive();
  } else if (targetType === "project") {
    const proj = getActiveProject();
    const list = ensureProjectMeetings(proj);
    const m = list[activeMeetingIdx];
    if (!m) return;
    m.richHtml = html;
    syncMeetingToArchive(proj, m);
    saveProjects();
  }
}

function richExec(editorId, cmd, val) {
  const el = document.getElementById(editorId);
  if (!el) return;
  el.focus();
  try { document.execCommand(cmd, false, val || null); } catch (e) {}
  saveRichMeetingContent(editorId);
}

function richInsertHtmlAtCursor(editorId, htmlStr) {
  const el = document.getElementById(editorId);
  if (!el) return;
  el.focus();
  let inserted = false;
  try {
    inserted = document.execCommand("insertHTML", false, htmlStr);
  } catch (e) {}
  if (!inserted) {
    el.innerHTML += htmlStr;
  }
  saveRichMeetingContent(editorId);
}

function richInsertTodo(editorId) {
  richInsertHtmlAtCursor(editorId, `<div class="mtg-todo-line"><input type="checkbox" onchange="this.checked?this.setAttribute('checked','checked'):this.removeAttribute('checked');saveRichMeetingContent('${editorId}')" /><span>待辦事項...</span></div><p><br></p>`);
}

async function richInsertTable(editorId) {
  const spec = await uiPrompt("請輸入表格大小（格式：列數x欄數，例如 4x4 或 6x5）：", "4x4");
  if (!spec) return;
  const parts = spec.toLowerCase().replace(/[^0-9x×* ,]/g, "").split(/[x×* ,]+/).filter(Boolean);
  const rows = Math.max(2, Math.min(30, parseInt(parts[0], 10) || 4));
  const cols = Math.max(2, Math.min(12, parseInt(parts[1], 10) || 4));
  let h = `<table class="mtg-rich-table"><thead><tr>`;
  for (let c = 1; c <= cols; c++) h += `<th>欄位 ${c}</th>`;
  h += `</tr></thead><tbody>`;
  for (let r = 1; r < rows; r++) {
    h += `<tr>`;
    for (let c = 1; c <= cols; c++) h += `<td><br></td>`;
    h += `</tr>`;
  }
  h += `</tbody></table><p><br></p>`;
  richInsertHtmlAtCursor(editorId, h);
  showToast(`已插入 ${rows} 列 × ${cols} 欄大表格！`);
}

function richGetClosestCell(editorId) {
  const sel = typeof window !== "undefined" && window.getSelection ? window.getSelection() : null;
  if (!sel || !sel.rangeCount) return null;
  let node = sel.anchorNode;
  while (node && node.id !== editorId) {
    if (node.nodeType === 1 && (node.tagName === "TD" || node.tagName === "TH")) return node;
    node = node.parentNode;
  }
  return null;
}

function richModifyTable(editorId, action) {
  const cell = richGetClosestCell(editorId);
  if (!cell) {
    showToast("請先點選表格裡的任一格，再按加列／加欄喔！");
    return;
  }
  const tr = cell.parentElement;
  const table = cell.closest ? cell.closest("table") : null;
  if (!tr || !table) return;
  const colIdx = cell.cellIndex;

  if (action === "addRow") {
    const newTr = document.createElement("tr");
    const colCount = tr.children.length;
    for (let i = 0; i < colCount; i++) {
      const td = document.createElement("td");
      td.innerHTML = "<br>";
      newTr.appendChild(td);
    }
    if (tr.parentElement.tagName === "THEAD") {
      const tbody = table.querySelector("tbody") || table;
      tbody.insertBefore(newTr, tbody.firstChild);
    } else {
      tr.parentElement.insertBefore(newTr, tr.nextSibling);
    }
  } else if (action === "addCol") {
    table.querySelectorAll("tr").forEach(row => {
      const isHead = row.parentElement && row.parentElement.tagName === "THEAD";
      const newCell = document.createElement(isHead ? "th" : "td");
      newCell.innerHTML = isHead ? "新欄位" : "<br>";
      const ref = row.children[colIdx + 1] || null;
      row.insertBefore(newCell, ref);
    });
  } else if (action === "delRow") {
    if (table.querySelectorAll("tr").length <= 2) {
      showToast("表格至少保留 2 列（含表頭）");
      return;
    }
    if (tr.parentElement.tagName === "THEAD") {
      showToast("表頭列無法刪除，請點選內容列");
      return;
    }
    tr.remove();
  } else if (action === "delCol") {
    if (tr.children.length <= 2) {
      showToast("表格至少保留 2 欄");
      return;
    }
    table.querySelectorAll("tr").forEach(row => {
      if (row.children[colIdx]) row.children[colIdx].remove();
    });
  }
  saveRichMeetingContent(editorId);
}

function richTriggerImageUpload(editorId) {
  const inp = document.getElementById(editorId + "_imgInput");
  if (inp) inp.click();
}

function richCompressAndInsertImage(editorId, file) {
  if (!file || !file.type || !file.type.startsWith("image/")) return;
  const phId = "mph_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
  richInsertHtmlAtCursor(editorId, `<div id="${phId}" class="skel-img-box" contenteditable="false">圖片壓縮處理中，請稍候...</div>`);
  const reader = new FileReader();
  reader.onload = ev => {
    const img = new Image();
    img.onload = () => {
      const maxW = 1200;
      let w = img.width, h = img.height;
      if (w > maxW) { h = Math.round(h * (maxW / w)); w = maxW; }
      const canvas = document.createElement("canvas");
      canvas.width = w; canvas.height = h;
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "#FFFFFF";
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);
      const dataUrl = canvas.toDataURL("image/jpeg", 0.82);
      const blockId = "mimg_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
      const html = `<div id="${blockId}" class="mtg-img-block sz-md" contenteditable="false"><img src="${dataUrl}" alt="會議附圖" /><div class="mtg-img-bar"><button type="button" onclick="richResizeImg('${blockId}','sz-sm','${editorId}')">小</button><button type="button" onclick="richResizeImg('${blockId}','sz-md','${editorId}')">中</button><button type="button" onclick="richResizeImg('${blockId}','sz-full','${editorId}')">滿寬</button><button type="button" class="del" onclick="richRemoveImg('${blockId}','${editorId}')">刪除圖片</button></div></div><p><br></p>`;
      const ph = document.getElementById(phId);
      if (ph && ph.outerHTML !== undefined) {
        ph.outerHTML = html;
        saveRichMeetingContent(editorId);
      } else {
        richInsertHtmlAtCursor(editorId, html);
      }
      showToast("已插入圖片（自動最佳化容量）！");
    };
    img.onerror = () => { const ph = document.getElementById(phId); if (ph) ph.remove(); };
    img.src = ev.target.result;
  };
  reader.readAsDataURL(file);
}

function richHandleImageFiles(editorId, fileList) {
  if (!fileList || !fileList.length) return;
  Array.from(fileList).forEach(f => richCompressAndInsertImage(editorId, f));
}

function richHandlePaste(event, editorId) {
  const items = event.clipboardData && event.clipboardData.items ? Array.from(event.clipboardData.items) : [];
  const imgItem = items.find(it => it.type && it.type.startsWith("image/"));
  if (imgItem) {
    event.preventDefault();
    const f = imgItem.getAsFile();
    if (f) richCompressAndInsertImage(editorId, f);
  }
}

function richHandleDrop(event, editorId) {
  const files = event.dataTransfer && event.dataTransfer.files ? Array.from(event.dataTransfer.files) : [];
  const imgFiles = files.filter(f => f.type && f.type.startsWith("image/"));
  if (imgFiles.length) {
    event.preventDefault();
    imgFiles.forEach(f => richCompressAndInsertImage(editorId, f));
  }
}

function richResizeImg(blockId, sizeCls, editorId) {
  const blk = document.getElementById(blockId);
  if (!blk) return;
  blk.classList.remove("sz-sm", "sz-md", "sz-full");
  blk.classList.add(sizeCls);
  saveRichMeetingContent(editorId);
}

function richRemoveImg(blockId, editorId) {
  const blk = document.getElementById(blockId);
  if (blk) blk.remove();
  saveRichMeetingContent(editorId);
}

/* === v30: Custom Ad-hoc Section Blocks + Meeting Parking Lot + 1-Click Promote === */
async function richInsertCustomBlock(editorId) {
  const title = await uiPrompt("請輸入這個額外區塊的標題（例如：雨備動線、同工服裝、突發預算、點心採買）：", "額外補充事項");
  if (!title) return;
  const blkId = "mblk_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
  const html = `
    <div id="${blkId}" class="mtg-custom-block">
      <div class="mtg-custom-block-head" contenteditable="false">
        <span class="mtg-custom-block-title" contenteditable="true" oninput="saveRichMeetingContent('${editorId}')">${esc(title)}</span>
        <button type="button" class="mtg-custom-block-del" onclick="richRemoveCustomBlock('${blkId}','${editorId}')">移除區塊</button>
      </div>
      <div class="mtg-custom-block-body" contenteditable="true" oninput="saveRichMeetingContent('${editorId}')"><p>點這裡輸入內容...</p></div>
    </div><p><br></p>`;
  richInsertHtmlAtCursor(editorId, html);
  showToast(`已新增自訂區塊「${title}」！`);
}

function richRemoveCustomBlock(blkId, editorId) {
  const el = document.getElementById(blkId);
  if (el) el.remove();
  saveRichMeetingContent(editorId);
}

function getMeetingRecordRef(targetType, recordId) {
  if (targetType === "archive") {
    const rec = meetingArchive.find(x => x.id === recordId);
    return { rec, proj: null };
  }
  const proj = getActiveProject();
  const list = ensureProjectMeetings(proj);
  const rec = list.find(x => x.id === recordId) || list[activeMeetingIdx] || null;
  return { rec, proj };
}

function persistMeetingParkingLot(targetType, recordId) {
  const { rec, proj } = getMeetingRecordRef(targetType, recordId);
  if (!rec) return;
  if (targetType === "archive") {
    rec.updatedAt = new Date().toISOString();
    if (rec.sourceMeetingId && rec.projectId) {
      const p = projects.find(x => x.id === rec.projectId);
      if (p && Array.isArray(p.meetings)) {
        const pm = p.meetings.find(m => m.id === rec.sourceMeetingId);
        if (pm) { pm.parkingLot = rec.parkingLot; saveProjects(); }
      }
    }
    saveMeetingArchive();
    renderMeetingsArchive();
  } else {
    syncMeetingToArchive(proj, rec);
    saveProjects();
    renderPlanView();
  }
}

function buildParkingLotHtml(targetType, recordId, notes, editorId) {
  const list = Array.isArray(notes) ? notes : [];
  const inpId = `pkInp_${targetType}_${recordId}`;
  return `
    <div class="parking-box">
      <div class="parking-head">
        <h4>臨時動議／待討論便條（Parking Lot・${list.length} 則）</h4>
        <span>開會冒出的格式外雜項先記這裡，散會可轉成「散會功課」或「道具倉庫」</span>
      </div>
      <div class="parking-add-row">
        <input type="text" id="${esc(inpId)}" placeholder="例：下次要確認營服尺寸、雨備需多借 2 把大傘、補買大聲公電池..." onkeydown="if(event.key==='Enter'){event.preventDefault();addParkingNote('${esc(targetType)}','${esc(recordId)}','${esc(inpId)}');}" />
        <button type="button" class="btn-primary" style="padding:7px 14px;font-size:12.5px;" onclick="addParkingNote('${esc(targetType)}','${esc(recordId)}','${esc(inpId)}')">＋ 記一筆</button>
      </div>
      <div class="parking-list">
        ${list.length ? list.map(n => `
          <div class="parking-item ${n.done ? "done" : ""}">
            <input type="checkbox" ${n.done ? "checked" : ""} onchange="toggleParkingNote('${esc(targetType)}','${esc(recordId)}','${esc(n.id)}')" />
            <span class="parking-text">${esc(n.text)}</span>
            <div class="parking-acts">
              <button type="button" class="parking-btn hw" onclick="promoteParkingToHomework('${esc(targetType)}','${esc(recordId)}','${esc(n.id)}','${esc(editorId)}')">→ 轉散會功課</button>
              <button type="button" class="parking-btn prop" onclick="promoteParkingToPropVault('${esc(targetType)}','${esc(recordId)}','${esc(n.id)}')">→ 轉道具倉庫</button>
              <button type="button" class="parking-btn del" onclick="deleteParkingNote('${esc(targetType)}','${esc(recordId)}','${esc(n.id)}')">刪除</button>
            </div>
          </div>
        `).join("") : `<div style="font-size:12px;color:#B45309;padding:4px 2px;">目前尚無臨時動議便條，想到什麼格式外的事項隨時輸入按 Enter 即可暫存。</div>`}
      </div>
    </div>
  `;
}

function addParkingNote(targetType, recordId, inpId) {
  const inp = document.getElementById(inpId);
  const text = (inp ? inp.value : "").trim();
  if (!text) return;
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec) return;
  if (!Array.isArray(rec.parkingLot)) rec.parkingLot = [];
  rec.parkingLot.unshift({ id: "pk_" + Date.now(), text, done: false });
  if (inp) inp.value = "";
  persistMeetingParkingLot(targetType, recordId);
}

function toggleParkingNote(targetType, recordId, noteId) {
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec || !Array.isArray(rec.parkingLot)) return;
  const item = rec.parkingLot.find(x => x.id === noteId);
  if (!item) return;
  item.done = !item.done;
  persistMeetingParkingLot(targetType, recordId);
}

function deleteParkingNote(targetType, recordId, noteId) {
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec || !Array.isArray(rec.parkingLot)) return;
  const idx = rec.parkingLot.findIndex(x => x.id === noteId);
  if (idx === -1) return;
  const removed = rec.parkingLot[idx];
  rec.parkingLot.splice(idx, 1);
  persistMeetingParkingLot(targetType, recordId);
  showToast("已刪除臨時動議便條", () => {
    rec.parkingLot.splice(Math.min(idx, rec.parkingLot.length), 0, removed);
    persistMeetingParkingLot(targetType, recordId);
    showToast("已復原臨時動議便條！");
  });
}

function promoteParkingToHomework(targetType, recordId, noteId, editorId) {
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec || !Array.isArray(rec.parkingLot)) return;
  const item = rec.parkingLot.find(x => x.id === noteId);
  if (!item) return;
  const ed = document.getElementById(editorId);
  const hwHtml = `<div class="mtg-todo-line"><input type="checkbox" onchange="this.checked?this.setAttribute('checked','checked'):this.removeAttribute('checked');saveRichMeetingContent('${editorId}')" /><span><b>[散會功課]</b> ${esc(item.text)}</span></div>`;
  if (ed) {
    ed.innerHTML += hwHtml;
    saveRichMeetingContent(editorId);
  } else {
    rec.richHtml = getMeetingRichHtml(rec) + hwHtml;
  }
  item.done = true;
  persistMeetingParkingLot(targetType, recordId);
  showToast(`已轉入大格子「散會功課」：${item.text}`);
}

function promoteParkingToPropVault(targetType, recordId, noteId) {
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec || !Array.isArray(rec.parkingLot)) return;
  const item = rec.parkingLot.find(x => x.id === noteId);
  if (!item) return;
  if (typeof propVault !== "undefined" && Array.isArray(propVault)) {
    propVault.unshift({
      id: "P_" + Date.now(),
      name: item.text,
      cat: "會議新增待確認",
      qty: "1",
      unit: "組",
      location: "待採買／待盤點",
      owner: (rec.attendees || ""),
      status: "待補貨",
      note: `由會議「${rec.title || ""}」臨時動議轉入`
    });
    if (typeof savePropVault === "function") savePropVault();
  }
  item.done = true;
  persistMeetingParkingLot(targetType, recordId);
  showToast(`已轉入「道具倉庫」待盤點清單：${item.text}`);
}

/* === v32: Retro Rating + Collision-Free Rotation + Packing/Return Dual Check === */
const RETRO_POS_TAGS = ["超推續用", "氣氛超嗨", "好帶不冷場", "省道具"];
const RETRO_WARN_TAGS = ["易塞車需微調", "道具易損耗", "規則偏複雜", "受風雨影響大"];

function getGameRetro(g) {
  if (!g) return null;
  if (g.retro && (g.retro.score || (g.retro.tags && g.retro.tags.length) || g.retro.note)) return g.retro;
  const ov = gameOverrides && gameOverrides[g.id];
  if (ov && ov.retro && (ov.retro.score || (ov.retro.tags && ov.retro.tags.length) || ov.retro.note)) return ov.retro;
  return null;
}

function buildRetroCardStripHtml(g) {
  const r = getGameRetro(g);
  if (!r) return "";
  const stars = r.score ? `★ ${r.score}/5` : "";
  const tagsHtml = (r.tags || []).slice(0, 3).map(t => {
    const isW = RETRO_WARN_TAGS.includes(t);
    return `<span class="retro-tag ${isW ? "warn" : ""}">${esc(t)}</span>`;
  }).join("");
  return `<div class="retro-strip">${stars ? `<span class="retro-score">${stars}</span>` : ""}${tagsHtml}${r.note ? `<span style="color:#78350F;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:100%;">・${esc(r.note)}</span>` : ""}</div>`;
}

function buildRetroDetailBoxHtml(g) {
  const r = getGameRetro(g);
  return `
    <div class="retro-note-box">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
        <strong style="font-size:13.5px;color:#92400E;">歷屆結案熱度評分與防雷交接</strong>
        <button type="button" class="reset-btn" style="background:#fff;border-color:#FCD34D;color:#92400E;" onclick="openSingleGameRetroModal('${esc(g.id)}')">${r ? "修改評分與心得" : "＋ 撰寫結案評分"}</button>
      </div>
      ${r ? `
        <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-bottom:6px;">
          ${r.score ? `<span class="retro-score" style="font-size:14px;">★ ${r.score} / 5</span>` : ""}
          ${(r.tags || []).map(t => `<span class="retro-tag ${RETRO_WARN_TAGS.includes(t) ? "warn" : ""}">${esc(t)}</span>`).join("")}
          ${r.eventName ? `<span style="font-size:11.5px;color:#B45309;">（來源：${esc(r.eventName)}）</span>` : ""}
        </div>
        ${r.note ? `<div style="font-size:13px;color:#451A03;line-height:1.6;">${esc(r.note)}</div>` : ""}
      ` : `<div style="font-size:12.5px;color:#B45309;">尚未有結案復盤紀錄，活動結束後可填寫熱度分數、防雷標籤與明年交接心得。</div>`}
    </div>
  `;
}

let _retroDraft = {};

function openSingleGameRetroModal(gameId) {
  const g = GAMES.find(x => x.id === gameId);
  if (!g) return;
  const r = getGameRetro(g) || { score: 5, tags: [], note: "", eventName: "" };
  _retroDraft = { [g.id]: { score: r.score || 0, tags: [...(r.tags || [])], note: r.note || "", eventName: r.eventName || "手動評分" } };
  renderRetroModalBody([{ gid: g.id, name: g.name, sub: g.id + "・" + (g.category || "") }], "單關結案熱度評分與防雷標籤", true);
}

function openRetroReviewModal() {
  const proj = getActiveProject();
  const items = (proj && proj.items) ? proj.items : [];
  if (!items.length) {
    showToast("目前專案尚未加入任何關卡，請先從資料母庫或審核表加入關卡。");
    return;
  }
  _retroDraft = {};
  const list = items.map(it => {
    const key = it.sourceId || it.uid;
    const masterG = it.sourceId ? GAMES.find(g => g.id === it.sourceId) : null;
    const r = (masterG && getGameRetro(masterG)) || it.retro || { score: 0, tags: [], note: "" };
    _retroDraft[key] = { score: r.score || 0, tags: [...(r.tags || [])], note: r.note || "", eventName: proj.name || "", sourceId: it.sourceId || "", uid: it.uid };
    return { gid: key, name: it.name, sub: `${it.ideator ? "負責人：" + it.ideator + "｜" : ""}${it.sourceId ? "連動母庫 " + it.sourceId : "本屆原創關卡"}` };
  });
  renderRetroModalBody(list, `活動結案復盤：${proj.name}`, false);
}

function renderRetroModalBody(list, title, isSingle) {
  const body = document.getElementById("syncModalBody");
  if (!body) return;
  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>${esc(title)}</h2>
        <div style="font-size:12.5px;color:#64748B;margin-top:2px;">勾選熱度星等、防雷標籤與一句交接心得，儲存後會自動回寫至「資料母庫」卡片，明年選關一眼就看懂！</div>
      </div>
      <button type="button" class="close-btn" onclick="closeModal('syncModal')">✕</button>
    </div>
    <div style="max-height:62vh;overflow-y:auto;padding-right:4px;margin:10px 0;">
      ${list.map(row => {
        const d = _retroDraft[row.gid] || { score: 0, tags: [], note: "" };
        return `
          <div class="retro-row" data-rgid="${esc(row.gid)}">
            <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px;">
              <div>
                <div style="font-weight:800;font-size:14px;color:#0F172A;">${esc(row.name)}</div>
                <div style="font-size:11.5px;color:#64748B;">${esc(row.sub)}</div>
              </div>
              <div class="retro-stars">
                ${[1,2,3,4,5].map(s => `<button type="button" class="retro-star-btn ${d.score >= s ? "on" : ""}" onclick="setRetroScore('${esc(row.gid)}',${s},this)">★${s}</button>`).join("")}
              </div>
            </div>
            <div style="display:flex;flex-wrap:wrap;gap:6px;margin-bottom:8px;">
              ${RETRO_POS_TAGS.map(t => `<button type="button" class="retro-tag-btn ${(d.tags||[]).includes(t) ? "on" : ""}" onclick="toggleRetroTag('${esc(row.gid)}','${t}',this)">${t}</button>`).join("")}
              ${RETRO_WARN_TAGS.map(t => `<button type="button" class="retro-tag-btn warn-t ${(d.tags||[]).includes(t) ? "on" : ""}" onclick="toggleRetroTag('${esc(row.gid)}','${t}',this)">${t}</button>`).join("")}
            </div>
            <input type="text" style="width:100%;padding:7px 10px;border-radius:8px;border:1px solid #CBD5E1;font-size:13px;"
                   placeholder="明年交接備忘（例：高中生超愛但每場限時改 6 分鐘比較不塞車）"
                   value="${esc(d.note || "")}"
                   oninput="setRetroNote('${esc(row.gid)}',this.value)" />
          </div>
        `;
      }).join("")}
    </div>
    <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:10px;">
      <button type="button" class="reset-btn" onclick="closeModal('syncModal')">取消</button>
      <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:8px 18px;" onclick="saveAllRetroRatings(${isSingle ? 'true' : 'false'})">儲存並回寫至資料母庫</button>
    </div>
  `;
  document.getElementById("syncModal").classList.add("open");
}

function setRetroScore(gid, score, btn) {
  if (!_retroDraft[gid]) _retroDraft[gid] = { score: 0, tags: [], note: "" };
  _retroDraft[gid].score = score;
  const wrap = btn && btn.parentElement;
  if (wrap) {
    Array.from(wrap.children).forEach((b, i) => b.classList.toggle("on", i + 1 <= score));
  }
}

function toggleRetroTag(gid, tag, btn) {
  if (!_retroDraft[gid]) _retroDraft[gid] = { score: 0, tags: [], note: "" };
  const arr = _retroDraft[gid].tags;
  const idx = arr.indexOf(tag);
  if (idx >= 0) arr.splice(idx, 1);
  else arr.push(tag);
  if (btn) btn.classList.toggle("on", idx < 0);
}

function setRetroNote(gid, val) {
  if (!_retroDraft[gid]) _retroDraft[gid] = { score: 0, tags: [], note: "" };
  _retroDraft[gid].note = val;
}

function saveAllRetroRatings(isSingle) {
  const proj = getActiveProject();
  let count = 0;
  Object.keys(_retroDraft).forEach(key => {
    const d = _retroDraft[key];
    if (!d.score && !(d.tags && d.tags.length) && !(d.note || "").trim()) return;
    const retroObj = {
      score: d.score || 0,
      tags: [...(d.tags || [])],
      note: (d.note || "").trim(),
      eventName: d.eventName || (proj && proj.name) || "",
      updatedAt: new Date().toISOString().slice(0, 10)
    };
    const masterId = isSingle ? key : d.sourceId;
    if (masterId) {
      if (!gameOverrides[masterId]) gameOverrides[masterId] = {};
      gameOverrides[masterId].retro = retroObj;
      const g = GAMES.find(x => x.id === masterId);
      if (g) g.retro = retroObj;
    }
    if (!isSingle && proj && Array.isArray(proj.items) && d.uid) {
      const it = proj.items.find(x => x.uid === d.uid);
      if (it) it.retro = retroObj;
    }
    count++;
  });
  saveOverrides();
  if (!isSingle) saveProjects();
  rebuildGames();
  if (typeof renderGames === "function") renderGames();
  closeModal("syncModal");
  showToast(`已儲存 ${count} 筆結案評分與防雷標籤，並同步顯示於資料母庫！`);
}

/* --- 2. 簡易「輪站不撞關」排程表產生器 --- */
let _rotState = {
  teamsText: "雪地白, 叢林綠, 平原藍, 莽原紅, 沙漠黃",
  stationsText: "",
  startTime: "14:00",
  roundMin: 10,
  bufferMin: 3,
  rounds: 6,
  breakAfter: 3,
  breakMin: 20,
  breakLabel: "全體大對抗／中場補水"
};

function openRotationModal() {
  const proj = getActiveProject();
  const approved = (proj && proj.items || []).filter(x => x.status !== "淘汰");
  if (!_rotState.stationsText) {
    _rotState.stationsText = approved.length >= 3
      ? approved.map((x, i) => `${i + 1}.${x.name}`).join(", ")
      : "1.控板滾球, 2.水槍神射手, 3.盲人摸象, 4.記憶翻牌, 5.大聲公傳話, 6.默契比手畫腳";
  }
  renderRotationModal();
  document.getElementById("syncModal").classList.add("open");
}

function parseTimeToMin(hhmm) {
  const m = String(hhmm || "14:00").match(/^(\d{1,2}):(\d{2})$/);
  return m ? (parseInt(m[1], 10) * 60 + parseInt(m[2], 10)) : 840;
}

function minToTimeStr(totalMin) {
  const h = Math.floor(totalMin / 60) % 24;
  const m = totalMin % 60;
  return String(h).padStart(2, "0") + ":" + String(m).padStart(2, "0");
}

function computeRotationSchedule() {
  const teams = _rotState.teamsText.split(/[,，\n、]+/).map(s => s.trim()).filter(Boolean);
  const stations = _rotState.stationsText.split(/[,，\n、]+/).map(s => s.trim()).filter(Boolean);
  const T = Math.max(1, teams.length);
  const S = Math.max(1, stations.length);
  const maxUnique = Math.max(S, T);
  const rounds = Math.max(1, Math.min(20, parseInt(_rotState.rounds, 10) || 6));
  const roundMin = Math.max(2, parseInt(_rotState.roundMin, 10) || 10);
  const bufferMin = Math.max(0, parseInt(_rotState.bufferMin, 10) || 0);
  const breakAfter = parseInt(_rotState.breakAfter, 10) || 0;
  const breakMin = Math.max(0, parseInt(_rotState.breakMin, 10) || 0);

  let curMin = parseTimeToMin(_rotState.startTime);
  const slots = [];
  let collisionCount = 0;

  for (let r = 0; r < rounds; r++) {
    const startStr = minToTimeStr(curMin);
    const endStr = minToTimeStr(curMin + roundMin);
    const assignments = [];
    const usedInRound = new Set();
    for (let t = 0; t < T; t++) {
      const idx = (t + r) % maxUnique;
      if (idx < S) {
        const stName = stations[idx];
        if (usedInRound.has(stName)) collisionCount++;
        usedInRound.add(stName);
        assignments.push(stName);
      } else {
        assignments.push("機動休息／補給");
      }
    }
    slots.push({ type: "round", roundNo: r + 1, time: `${startStr}–${endStr}`, assignments });
    curMin += roundMin + bufferMin;
    if (breakAfter > 0 && r + 1 === breakAfter && breakMin > 0 && r + 1 < rounds) {
      const bStart = minToTimeStr(curMin);
      const bEnd = minToTimeStr(curMin + breakMin);
      slots.push({ type: "break", time: `${bStart}–${bEnd}`, label: _rotState.breakLabel || "大對抗／中場休息" });
      curMin += breakMin + bufferMin;
    }
  }
  return { teams, stations, slots, collisionCount, needWaitSlot: T > S };
}

function renderRotationModal() {
  const body = document.getElementById("syncModalBody");
  if (!body) return;
  const res = computeRotationSchedule();
  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>輪站不撞關排程表產生器</h2>
        <div style="font-size:12.5px;color:#64748B;margin-top:2px;">自動錯開各隊每輪順序，確保同時間每一關最多只有 1 隊；可直接插進會議記錄或複製貼 LINE！</div>
      </div>
      <button type="button" class="close-btn" onclick="closeModal('syncModal')">✕</button>
    </div>

    <div class="rot-cfg-grid">
      <div style="grid-column:span 2;">
        <label>隊伍／村莊名稱（逗號分隔）</label>
        <input type="text" value="${esc(_rotState.teamsText)}" onchange="_rotState.teamsText=this.value;renderRotationModal();" />
      </div>
      <div style="grid-column:span 2;">
        <label>關卡清單（逗號分隔，已自動帶入本屆關卡）</label>
        <input type="text" value="${esc(_rotState.stationsText)}" onchange="_rotState.stationsText=this.value;renderRotationModal();" />
      </div>
      <div><label>開始時間</label><input type="time" value="${esc(_rotState.startTime)}" onchange="_rotState.startTime=this.value;renderRotationModal();" /></div>
      <div><label>每關時長（分）</label><input type="number" min="2" max="60" value="${_rotState.roundMin}" onchange="_rotState.roundMin=this.value;renderRotationModal();" /></div>
      <div><label>換場緩衝（分）</label><input type="number" min="0" max="20" value="${_rotState.bufferMin}" onchange="_rotState.bufferMin=this.value;renderRotationModal();" /></div>
      <div><label>總輪次</label><input type="number" min="1" max="20" value="${_rotState.rounds}" onchange="_rotState.rounds=this.value;renderRotationModal();" /></div>
      <div><label>第幾輪後插中場</label><input type="number" min="0" max="15" value="${_rotState.breakAfter}" onchange="_rotState.breakAfter=this.value;renderRotationModal();" /></div>
      <div><label>中場時長（分）</label><input type="number" min="0" max="60" value="${_rotState.breakMin}" onchange="_rotState.breakMin=this.value;renderRotationModal();" /></div>
      <div style="grid-column:span 2;"><label>中場／大對抗名稱</label><input type="text" value="${esc(_rotState.breakLabel)}" onchange="_rotState.breakLabel=this.value;renderRotationModal();" /></div>
    </div>

    <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
      <span style="font-size:12.5px;font-weight:800;padding:4px 10px;border-radius:999px;background:${res.collisionCount === 0 ? "#DCFCE7;color:#166534" : "#FEE2E2;color:#991B1B"};">
        ${res.collisionCount === 0 ? "零撞關驗證通過（每輪每關僅 1 隊）" : "偵測到重複衝突：" + res.collisionCount}
        ${res.needWaitSlot ? "｜隊數大於關數，已自動安插機動休息站" : ""}
      </span>
      <div style="display:flex;gap:6px;flex-wrap:wrap;">
        <button type="button" class="reset-btn" onclick="copyRotationText()">複製貼 LINE</button>
        <button type="button" class="reset-btn" onclick="exportRotationCSV()">匯出 CSV</button>
        <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 12px;font-size:12.5px;" onclick="insertRotationIntoMeeting()">插入會議記錄</button>
      </div>
    </div>

    <div class="rot-tbl-wrap" style="max-height:42vh;overflow-y:auto;">
      <table class="rot-tbl">
        <thead>
          <tr>
            <th>輪次／時段</th>
            ${res.teams.map(t => `<th>${esc(t)}</th>`).join("")}
          </tr>
        </thead>
        <tbody>
          ${res.slots.map(s => s.type === "break"
            ? `<tr class="break-row"><td>${esc(s.time)}</td><td colspan="${res.teams.length}">${esc(s.label)}</td></tr>`
            : `<tr><td><b>R${s.roundNo}</b><br><span style="font-size:11px;color:#64748B;">${esc(s.time)}</span></td>${s.assignments.map(a => `<td>${esc(a)}</td>`).join("")}</tr>`
          ).join("")}
        </tbody>
      </table>
    </div>
  `;
}

function copyRotationText() {
  const res = computeRotationSchedule();
  const lines = [`【輪站不撞關排程表】（共 ${res.teams.length} 隊 × ${res.stations.length} 關）`];
  res.slots.forEach(s => {
    if (s.type === "break") {
      lines.push(`\n★ ${s.time}｜${s.label}`);
    } else {
      lines.push(`\n第 ${s.roundNo} 輪（${s.time}）`);
      res.teams.forEach((t, i) => lines.push(`・${t} ➔ ${s.assignments[i]}`));
    }
  });
  copyText(lines.join("\n"), "已複製輪站排程表（可直接貼到 LINE 群組）！");
}

function exportRotationCSV() {
  const res = computeRotationSchedule();
  const escCsv = v => '"' + String(v || "").replace(/"/g, '""') + '"';
  const rows = [["輪次", "時段"].concat(res.teams).map(escCsv).join(",")];
  res.slots.forEach(s => {
    if (s.type === "break") {
      rows.push(["中場", s.time].concat(res.teams.map(() => s.label)).map(escCsv).join(","));
    } else {
      rows.push(["R" + s.roundNo, s.time].concat(s.assignments).map(escCsv).join(","));
    }
  });
  downloadBlob("\uFEFF" + rows.join("\n"), `輪站不撞關排程表_${new Date().toISOString().slice(0,10)}.csv`, "text/csv;charset=utf-8");
  showToast("已匯出輪站排程 CSV！");
}

function insertRotationIntoMeeting() {
  const proj = getActiveProject();
  const list = ensureProjectMeetings(proj);
  if (!list.length) addNewMeetingRecord();
  const m = list[activeMeetingIdx] || list[0];
  const res = computeRotationSchedule();
  const tblHtml = `<h3>輪站不撞關排程表（${res.teams.length} 隊 × ${res.stations.length} 關）</h3>
    <table class="mtg-rich-table">
      <thead><tr><th>輪次／時段</th>${res.teams.map(t => `<th>${esc(t)}</th>`).join("")}</tr></thead>
      <tbody>${res.slots.map(s => s.type === "break"
        ? `<tr><td><b>${esc(s.time)}</b></td><td colspan="${res.teams.length}"><b>${esc(s.label)}</b></td></tr>`
        : `<tr><td>R${s.roundNo} (${esc(s.time)})</td>${s.assignments.map(a => `<td>${esc(a)}</td>`).join("")}</tr>`
      ).join("")}</tbody>
    </table><p><br></p>`;
  m.richHtml = getMeetingRichHtml(m) + tblHtml;
  syncMeetingToArchive(proj, m);
  saveProjects();
  closeModal("syncModal");
  showToast("已將輪站排程表插入「③ 會議記錄」大格子並同步至會議記錄庫！");
}

/* --- 3. 「出車裝箱 ⇄ 撤場歸還」雙向清點模式 --- */
const PACKING_STORAGE_KEY = "activity_packing_lists_v1";
let packingLists = (() => {
  try {
    const raw = safeGet(PACKING_STORAGE_KEY);
    if (raw) {
      const p = JSON.parse(raw);
      if (p && typeof p === "object") return p;
    }
  } catch (e) {}
  return {};
})();
let _packFilter = "all"; // all | needOut | missingIn

function savePackingLists() {
  safeSet(PACKING_STORAGE_KEY, JSON.stringify(packingLists));
  if (typeof markWorkspaceEdited === "function") markWorkspaceEdited();
}

function getActivePackingKey() {
  const proj = getActiveProject();
  return proj ? proj.id : "global_vault";
}

function ensurePackingItems(key) {
  if (!Array.isArray(packingLists[key])) packingLists[key] = [];
  if (packingLists[key].length === 0) {
    const proj = getActiveProject();
    const seen = new Set();
    const addRow = (name, source) => {
      const clean = String(name || "").trim();
      if (!clean || seen.has(clean)) return;
      seen.add(clean);
      packingLists[key].push({ id: "pk_" + Date.now() + "_" + packingLists[key].length, boxNo: "A1箱", name: clean, source, outChecked: false, inChecked: false });
    };
    if (proj && Array.isArray(proj.items)) {
      proj.items.filter(x => x.status !== "淘汰").forEach(it => {
        String(it.props || "").split(/[、,，\n／/]+/).forEach(p => addRow(p, it.name));
      });
    }
    if (typeof propVault !== "undefined" && Array.isArray(propVault)) {
      propVault.slice(0, 20).forEach(pv => addRow(pv.name, "道具倉庫"));
    }
    savePackingLists();
  }
  return packingLists[key];
}

function openPackingCheckModal() {
  if (typeof closeModal === "function") closeModal("syncModal");
  if (typeof switchHub === "function") switchHub("props");
  vaultSubTab = "trip";
  if (typeof renderPropVault === "function") renderPropVault();
  showToast("已切換至道具倉庫「本次活動出庫／歸還區」");
}

function renderPackingCheckModal() {
  const body = document.getElementById("syncModalBody");
  if (!body) return;
  const proj = getActiveProject();
  const key = getActivePackingKey();
  const list = ensurePackingItems(key);
  const outDone = list.filter(x => x.outChecked).length;
  const inDone = list.filter(x => x.inChecked).length;
  const missingList = list.filter(x => x.outChecked && !x.inChecked);
  const shown = list.filter(x => {
    if (_packFilter === "needOut") return !x.outChecked;
    if (_packFilter === "missingIn") return x.outChecked && !x.inChecked;
    return true;
  });

  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>出車裝箱 ⇄ 撤場歸還 雙向清點</h2>
        <div style="font-size:12.5px;color:#64748B;margin-top:2px;">專案：${esc(proj ? proj.name : "道具倉庫總清點")}｜出發勾「已上車」、撤場勾「已點收」，有出沒回會自動標紅！</div>
      </div>
      <div style="display:flex;gap:8px;align-items:center;">
        <button type="button" class="reset-btn" onclick="closeModal('syncModal');switchHub('props');vaultSubTab='trip';renderPropVault();">🚚 前往道具倉庫分箱歸還</button>
        <button type="button" class="close-btn" onclick="closeModal('syncModal')">✕</button>
      </div>
    </div>

    <div class="pack-stats">
      <button type="button" class="pack-stat-pill ${_packFilter === "all" ? "active" : ""}" onclick="_packFilter='all';renderPackingCheckModal();">全部（${list.length}）</button>
      <button type="button" class="pack-stat-pill ${_packFilter === "needOut" ? "active" : ""}" onclick="_packFilter='needOut';renderPackingCheckModal();">待裝車（${list.length - outDone}）</button>
      <button type="button" class="pack-stat-pill missing ${_packFilter === "missingIn" ? "active" : ""}" onclick="_packFilter='missingIn';renderPackingCheckModal();">撤場未歸還（${missingList.length}）</button>
      <span style="margin-left:auto;font-size:12px;font-weight:700;color:#475569;align-self:center;">上車 ${outDone}/${list.length}｜歸還 ${inDone}/${list.length}</span>
    </div>

    <div style="display:flex;gap:7px;margin-bottom:10px;flex-wrap:wrap;">
      <input type="text" id="packNewBox" placeholder="箱號 (如 A1箱)" value="A1箱" style="width:96px;padding:7px 9px;border-radius:9px;border:1px solid #CBD5E1;font-size:13px;" />
      <input type="text" id="packNewName" placeholder="臨時追加裝備／道具（按 Enter 新增）..." style="flex:1;min-width:160px;padding:7px 10px;border-radius:9px;border:1px solid #CBD5E1;font-size:13px;" onkeydown="if(event.key==='Enter'){event.preventDefault();addPackingItem();}" />
      <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:7px 14px;font-size:12.5px;" onclick="addPackingItem()">＋ 加入清點</button>
      <button type="button" class="reset-btn" onclick="copyPackingMissingText()">複製漏帶／未歸還名單</button>
    </div>

    <div style="max-height:52vh;overflow-y:auto;padding-right:4px;">
      ${shown.length ? shown.map(item => {
        const isMissing = item.outChecked && !item.inChecked;
        const allDone = item.outChecked && item.inChecked;
        return `
          <div class="pack-row ${isMissing ? "is-missing" : (allDone ? "all-done" : "")}">
            <input type="text" class="pack-box-inp" value="${esc(item.boxNo || "")}" placeholder="箱號" onchange="updatePackingBox('${esc(item.id)}',this.value)" />
            <div>
              <div style="font-weight:800;font-size:13.5px;color:#0F172A;">${esc(item.name)}</div>
              <div style="font-size:11px;color:#64748B;">${esc(item.source || "手動新增")}${isMissing ? '・<b style="color:#DC2626;">尚未點收歸還</b>' : ""}</div>
            </div>
            <button type="button" class="pack-chk-btn ${item.outChecked ? "out-on" : ""}" onclick="togglePackingFlag('${esc(item.id)}','outChecked')">${item.outChecked ? "✓ 已上車" : "待上車"}</button>
            <button type="button" class="pack-chk-btn ${item.inChecked ? "in-on" : ""}" onclick="togglePackingFlag('${esc(item.id)}','inChecked')">${item.inChecked ? "✓ 已歸還" : "待點收"}</button>
            <button type="button" class="reset-btn" style="padding:4px 6px;color:#DC2626;" onclick="deletePackingItem('${esc(item.id)}')">✕</button>
          </div>
        `;
      }).join("") : `<div style="text-align:center;padding:32px;color:#64748B;">目前此篩選條件下沒有項目！</div>`}
    </div>
  `;
}

function addPackingItem() {
  const box = (document.getElementById("packNewBox")?.value || "A1箱").trim();
  const name = (document.getElementById("packNewName")?.value || "").trim();
  if (!name) return;
  const key = getActivePackingKey();
  const list = ensurePackingItems(key);
  list.unshift({ id: "pk_" + Date.now(), boxNo: box, name, source: "手動追加", outChecked: false, inChecked: false });
  savePackingLists();
  renderPackingCheckModal();
}

function updatePackingBox(id, val) {
  const list = ensurePackingItems(getActivePackingKey());
  const item = list.find(x => x.id === id);
  if (!item) return;
  item.boxNo = val.trim();
  savePackingLists();
}

function togglePackingFlag(id, field) {
  const list = ensurePackingItems(getActivePackingKey());
  const item = list.find(x => x.id === id);
  if (!item) return;
  item[field] = !item[field];
  savePackingLists();
  renderPackingCheckModal();
}

function deletePackingItem(id) {
  const key = getActivePackingKey();
  const list = ensurePackingItems(key);
  const idx = list.findIndex(x => x.id === id);
  if (idx === -1) return;
  const removed = list[idx];
  list.splice(idx, 1);
  savePackingLists();
  renderPackingCheckModal();
  showToast(`已移除「${removed.name}」`, () => {
    list.splice(Math.min(idx, list.length), 0, removed);
    savePackingLists();
    renderPackingCheckModal();
    showToast("已復原清點項目！");
  });
}

function copyPackingMissingText() {
  const proj = getActiveProject();
  const list = ensurePackingItems(getActivePackingKey());
  const needOut = list.filter(x => !x.outChecked);
  const missingIn = list.filter(x => x.outChecked && !x.inChecked);
  const lines = [`【出車裝箱 ⇄ 撤場清點回報】${proj ? proj.name : ""}`];
  if (missingIn.length) {
    lines.push(`\n⚠️ 已出車但尚未歸還點收（${missingIn.length} 項）：`);
    missingIn.forEach(x => lines.push(`・[${x.boxNo || "未分箱"}] ${x.name}（${x.source || ""}）`));
  }
  if (needOut.length) {
    lines.push(`\n📦 尚未裝車（${needOut.length} 項）：`);
    needOut.forEach(x => lines.push(`・[${x.boxNo || "未分箱"}] ${x.name}`));
  }
  if (!missingIn.length && !needOut.length) {
    lines.push("\n✅ 全數道具已安全上車並全數點收歸還！");
  }
  copyText(lines.join("\n"), "已複製清點回報（可直接貼 LINE 群組）！");
}

/* === v33: Sidebar Focus Mode, Dark Mode, Mobile Nav & 14-Day Countdown Dashboard === */
let _countdownDismissed = false;

function toggleSidebarCollapse(forceState) {
  const next = typeof forceState === "boolean" ? forceState : !document.body.classList.contains("sidebar-collapsed");
  document.body.classList.toggle("sidebar-collapsed", next);
  safeSet("activity_sidebar_collapsed", next ? "1" : "0");
}

function toggleDarkMode(forceState) {
  const isDark = typeof forceState === "boolean" ? forceState : document.body.dataset.theme !== "dark";
  document.body.dataset.theme = isDark ? "dark" : "light";
  document.body.classList.toggle("dark-mode", isDark);
  safeSet("activity_dark_mode", isDark ? "1" : "0");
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
  try { const r = safeGet(ESCAPE_OPS_KEY); if (r) return JSON.parse(r) || {}; } catch (e) {}
  return {};
})();
let projectBudgets = (() => {
  try { const r = safeGet(PROJECT_BUDGETS_KEY); if (r) return JSON.parse(r) || {}; } catch (e) {}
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
        <div style="font-size:12.5px;color:#64748B;margin-top:2px;">專案：${esc(proj ? proj.name : "密室逃脫")}｜換場可快速重置勾選，方便下一組關主接手。</div>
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
        <div style="display:grid;grid-template-columns:36px 1.2fr 1fr 1.2fr 32px;gap:7px;font-size:11.5px;font-weight:800;color:#64748B;padding:0 10px 6px;">
          <span>歸位</span><span>道具／鎖頭名稱</span><span>初始密碼／狀態</span><span>正確藏放位置</span><span></span>
        </div>
        ${data.resets.map(r => `
          <div class="esc-reset-row ${r.done ? "done" : ""}">
            <input type="checkbox" style="width:18px;height:18px;cursor:pointer;accent-color:var(--primary);" ${r.done ? "checked" : ""} onchange="toggleEscapeReset('${esc(r.id)}')" />
            <input type="text" value="${esc(r.item)}" placeholder="道具或鎖頭名稱" onchange="updateEscapeResetField('${esc(r.id)}','item',this.value)" />
            <input type="text" value="${esc(r.setting)}" placeholder="歸零密碼／狀態" onchange="updateEscapeResetField('${esc(r.id)}','setting',this.value)" />
            <input type="text" value="${esc(r.location)}" placeholder="藏放位置" onchange="updateEscapeResetField('${esc(r.id)}','location',this.value)" />
            <button type="button" class="reset-btn" style="padding:4px 6px;color:#DC2626;" onclick="deleteEscapeResetRow('${esc(r.id)}')">✕</button>
          </div>
        `).join("")}
      </div>
    ` : `
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
        <span style="font-size:12px;color:#64748B;">直給答案預設模糊防劇透，點擊即可顯示；直接輸入文字自動存檔。</span>
        <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 12px;font-size:12.5px;" onclick="addEscapeHintCard()">＋ 新增謎題提示卡</button>
      </div>
      <div style="max-height:52vh;overflow-y:auto;padding-right:4px;">
        ${data.hints.map(h => `
          <div class="hint-card">
            <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">
              <input type="text" style="flex:1;font-weight:800;font-size:14px;padding:5px 8px;border-radius:8px;border:1px solid #CBD5E1;" value="${esc(h.puzzle)}" onchange="updateEscapeHintField('${esc(h.id)}','puzzle',this.value)" />
              <button type="button" class="reset-btn" style="color:#DC2626;" onclick="deleteEscapeHintCard('${esc(h.id)}')">刪除</button>
            </div>
            <div class="hint-tiers">
              <div class="hint-tier t1">
                <label>① 輕提示（方向引導）</label>
                <textarea onchange="updateEscapeHintField('${esc(h.id)}','t1',this.value)">${esc(h.t1)}</textarea>
              </div>
              <div class="hint-tier t2">
                <label>② 中提示（關鍵線索）</label>
                <textarea onchange="updateEscapeHintField('${esc(h.id)}','t2',this.value)">${esc(h.t2)}</textarea>
              </div>
              <div class="hint-tier t3">
                <label>③ 直給答案（點擊解除模糊）</label>
                <textarea class="spoiler-blur" onclick="this.classList.add('revealed')" onchange="updateEscapeHintField('${esc(h.id)}','t3',this.value)">${esc(h.t3)}</textarea>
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
        <div style="font-size:12.5px;color:#64748B;margin-top:2px;">專案：${esc(proj ? proj.name : "活動經費")}｜自動統計預算餘額與每位同工待請款金額，匯出 CSV 交給財務！</div>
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
              <td><input type="text" value="${esc(r.name)}" placeholder="項目名稱" onchange="updateBudgetField('${esc(r.id)}','name',this.value)" /></td>
              <td><input type="text" value="${esc(r.cat)}" placeholder="類別" onchange="updateBudgetField('${esc(r.id)}','cat',this.value)" /></td>
              <td><input type="number" value="${r.est || 0}" onchange="updateBudgetField('${esc(r.id)}','est',Number(this.value)||0,true)" /></td>
              <td><input type="number" value="${r.actual || 0}" onchange="updateBudgetField('${esc(r.id)}','actual',Number(this.value)||0,true)" /></td>
              <td><input type="text" value="${esc(r.payer || "")}" placeholder="例：阿拍" onchange="updateBudgetField('${esc(r.id)}','payer',this.value,true)" /></td>
              <td style="text-align:center;"><input type="checkbox" ${r.hasReceipt ? "checked" : ""} onchange="updateBudgetField('${esc(r.id)}','hasReceipt',this.checked)" /></td>
              <td style="text-align:center;"><input type="checkbox" ${r.reimbursed ? "checked" : ""} onchange="updateBudgetField('${esc(r.id)}','reimbursed',this.checked,true)" /></td>
              <td><button type="button" class="reset-btn" style="padding:3px 6px;color:#DC2626;" onclick="deleteBudgetRow('${esc(r.id)}')">✕</button></td>
            </tr>
          `).join("")}
        </tbody>
      </table>
    </div>

    <div class="reimburse-box">
      <strong>待請款／墊款同工彙總（未勾選「已核銷」者）：</strong>
      <div style="margin-top:5px;display:flex;flex-wrap:wrap;gap:8px;">
        ${payers.length ? payers.map(([p, amt]) => `<span style="padding:4px 10px;border-radius:999px;background:#FFFFFF;border:1px solid #93C5FD;font-weight:800;color:#1E3A8A;">${esc(p)}：$${amt.toLocaleString()}</span>`).join("") : `<span style="color:#64748B;">目前無尚未核銷之同工墊款。</span>`}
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
        <div style="font-size:12px;color:#64748B;font-weight:700;">Change Life Church｜BIG DAY 完整活動企劃與節目手冊</div>
        <h2 style="margin:4px 0 6px;font-size:21px;color:#0F172A;">${esc(proj.name || "BIG DAY 活動手冊")}</h2>
        <div style="font-size:13px;color:#334155;line-height:1.65;">
          BD 日期：<b>${esc(bd.date || proj.archiveDate || "待定")}</b> ｜ 負責組別：<b>${esc(bd.team || "活動組")}</b> ｜ 活動總召：<b>${esc(proj.lead || "待指派")}</b><br>
          活動氛圍：${esc(bd.vibe || "—")} ｜ 企劃預算合計：<b>$${bdBudgetSum.toLocaleString()}</b>${bs.actTotal ? `（墊款報帳實支 $${bs.actTotal.toLocaleString()}）` : ""}
        </div>
        ${bd.goal ? `<div style="margin-top:8px;padding:8px 11px;background:#FFF7ED;border-left:3px solid #D95D39;border-radius:6px;font-size:13px;color:#7C2D12;"><b>活動目標：</b>${esc(bd.goal)}</div>` : ""}
        ${bd.flow ? `<div style="margin-top:6px;font-size:12.5px;color:#475569;"><b>流程總覽：</b>${esc(bd.flow)}</div>` : ""}
      </div>

      <h3>一、活動段落與節目 Rundown（共 ${acts.length} 段）</h3>
      ${acts.length ? acts.map((a, idx) => `
        <div style="border:1px solid #CBD5E1;border-radius:10px;padding:10px 12px;margin-bottom:9px;break-inside:avoid;">
          <div style="font-weight:800;font-size:14px;color:#B45309;margin-bottom:4px;">${idx + 1}. ${esc(a.label || "活動段落")}</div>
          <div style="white-space:pre-line;font-size:13px;color:#1E293B;">${esc(a.content || "（尚未填寫內容）")}</div>
        </div>
      `).join("") : `<p style="color:#64748B;">尚未填寫 BIG DAY 活動段落。</p>`}

      ${(bd.hostRule || bd.demoQ || mainQs.length || backupQs.length || bd.postAward) ? `
        <h3>二、主持人規則與現場題庫</h3>
        ${bd.hostRule ? `<div style="padding:9px 12px;background:#F8FAFC;border:1px solid #CBD5E1;border-radius:8px;white-space:pre-line;font-size:12.5px;margin-bottom:8px;"><b>主持規則：</b>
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
        ${bd.postAward ? `<div style="margin-top:6px;padding:8px 11px;background:#EEF2FF;border-radius:8px;font-size:12.5px;color:#312E81;"><b>頒獎後收尾銜接：</b>${esc(bd.postAward)}</div>` : ""}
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
            <tr style="background:#F8FAFC;font-weight:800;">
              <td>合計</td><td>$${bdBudgetSum.toLocaleString()}</td><td colspan="5"></td>
            </tr>
          </tbody>
        </table>
      ` : `<p style="color:#64748B;">尚未填寫品項預算。</p>`}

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
        <div style="font-size:12px;color:#64748B;font-weight:700;">Change Life Church｜密室逃脫完整工作與場復手冊</div>
        <h2 style="margin:4px 0 6px;font-size:21px;color:#0F172A;">${esc(proj.name || "密室逃脫手冊")}</h2>
        <div style="font-size:13px;color:#334155;">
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
            ${sh.note ? `<div style="font-size:12px;color:#4338CA;background:#EEF2FF;padding:6px 10px;border-radius:6px;margin-bottom:6px;">${esc(sh.note)}</div>` : ""}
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
      <div style="font-size:12px;color:#64748B;font-weight:700;">Change Life Church｜活動組行前交接手冊</div>
      <h2 style="margin:4px 0 6px;font-size:21px;color:#0F172A;">${esc(proj ? proj.name : "活動手冊")}</h2>
      <div style="font-size:13px;color:#334155;">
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
              <td><b>${esc(it.name)}</b><br><span style="font-size:11px;color:#64748B;">${esc(it.roleTitle || "")}</span></td>
              <td>${esc(it.host || "待指派")}</td>
              <td>${esc(it.location || "")}</td>
              <td>${esc(it.duration || "")}分 / ${esc(it.staff || "")}人</td>
              <td>${esc(it.twist || "")}${it.props ? `<br><span style="color:#0369A1;">道具：${esc(it.props)}</span>` : ""}</td>
            </tr>
          `).join("")}
        </tbody>
      </table>
    ` : `<p style="color:#64748B;">本專案目前尚無定案關卡清單。</p>`}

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
    ` : `<p style="color:#64748B;">尚未建立裝箱清點項目，可至「出車裝箱⇄撤場清點」匯入。</p>`}

    <h3>四、各關執行步驟與交接注意事項</h3>
    ${items.map((it, idx) => {
      const mg = it.sourceId ? GAMES.find(g => g.id === it.sourceId) : null;
      const retro = (mg && getGameRetro(mg)) || it.retro;
      return `
        <div style="border:1px solid #CBD5E1;border-radius:10px;padding:10px 12px;margin-bottom:9px;break-inside:avoid;">
          <div style="font-weight:800;font-size:14px;color:#0F172A;">${idx+1}. ${esc(it.name)}（關主：${esc(it.host || "待指派")}｜位置：${esc(it.location || "待定")}）</div>
          ${it.rules ? `<div style="margin-top:4px;white-space:pre-line;font-size:12.5px;">${esc(it.rules)}</div>` : ""}
          ${it.rpgScript ? `<div style="margin-top:4px;font-size:12.5px;color:#4338CA;"><b>開場／台詞：</b>${esc(it.rpgScript)}</div>` : ""}
          ${retro ? `<div style="margin-top:4px;font-size:12px;color:#92400E;"><b>歷屆防雷交接（★${retro.score || "-"}/5）：</b>${esc((retro.tags||[]).join("、"))} ${esc(retro.note || "")}</div>` : ""}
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
        <div style="font-size:12.5px;color:#64748B;margin-top:2px;">${proj && proj.eventType === "bigday" ? "已自動整合本場 BIG DAY 節目段落、主持規則＆題庫、分區預算與舞台場控清單！" : (proj && proj.eventType === "escape" ? "已自動整合本屆密室所有工作表、5 分鐘場復與三段式提示卡！" : "已自動整合本屆關卡、關主名單、輪站不撞關排程、裝箱道具表與歷屆防雷心得！")}</div>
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
      setTimeout(() => { try { w.print(); } catch (e) {} }, 250);
      return;
    }
  }
  if (typeof window !== "undefined" && window.print) window.print();
}

/* === v35: Grouped Toolbar Dropdown Controller === */
function toggleToolbarMoreMenu(ev) {
  if (ev && ev.stopPropagation) ev.stopPropagation();
  const w = document.getElementById("tbMoreToolsWrap");
  if (w) w.classList.toggle("open");
}
function closeToolbarMoreMenu() {
  const w = document.getElementById("tbMoreToolsWrap");
  if (w) w.classList.remove("open");
}
if (typeof document !== "undefined" && document.addEventListener) {
  document.addEventListener("click", e => {
    const w = document.getElementById("tbMoreToolsWrap");
    if (w && w.classList.contains("open") && (!w.contains || !w.contains(e.target))) {
      w.classList.remove("open");
    }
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
      } catch (e) {}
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
  applyReadOnlyUI(safeGet("activity_readonly_mode") === "1");
  const savedHub = safeGet("activity_active_hub");
  if (savedHub && HUB_META[savedHub]) activeHub = savedHub; else activeHub = "outdoor";
  loadTeamRoster();
  switchHub(activeHub);
  applyAccessSessionFromUrl();
  initEmojiIconObserver();
  updateBackupReminderUI();
} catch (err) {
  document.body.innerHTML = `<div style="padding:24px;font-family:sans-serif;"><h2>載入發生錯誤</h2><pre>${err}</pre></div>`;
}

</script>
</body>
</html>
"""

# --- v19 Kawaii Illustration Assets (optimized JPEG data URIs) ---
def _encode_art(img_path, max_w, max_h, quality=78):
    from PIL import Image
    import io, base64
    with Image.open(img_path) as im:
        im = im.convert("RGB")
        im.thumbnail((max_w, max_h), Image.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=quality, optimize=True)
        return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("ascii")

_CLC_HERO = str(BASE_DIR / "changelife_assets" / "changelife_hero.jpg")
_clc_banner_uri = _encode_art(_CLC_HERO, 900, 506, 80)
_clc_thumb_uri = _encode_art(_CLC_HERO, 320, 180, 80)
_HUB_ART_OBJ = {
    "hero": _clc_banner_uri,
    "outdoor": _clc_thumb_uri,
    "bigday": _clc_thumb_uri,
    "escape": _clc_thumb_uri,
    "props": _clc_thumb_uri,
    "calendar": _clc_thumb_uri,
    "meetings": _clc_thumb_uri,
    "archives": _clc_thumb_uri,
}

def _compact_json_file(p):
    if not p.exists():
        return "[]"
    return json.dumps(json.loads(p.read_text(encoding="utf-8")), ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")

_arc_proj_path = BASE_DIR / "archived_outdoor_projects.json"
_arc_proj_json = _compact_json_file(_arc_proj_path)
_def_vault_path = BASE_DIR / "default_prop_vault.json"
_def_vault_json = _compact_json_file(_def_vault_path)

html_content = (
    html_template
    .replace("__ARCHIVED_OUTDOOR_JSON__", _arc_proj_json)
    .replace("__DEFAULT_VAULT_JSON__", _def_vault_json)
    .replace("__TOTAL_GAMES__", str(total_games))
    .replace("__SAFE_JSON__", safe_json)
    .replace("__HUB_ART_JSON__", json.dumps(_HUB_ART_OBJ, ensure_ascii=False, separators=(",", ":")))
    .replace("__HERO_ART_URI__", _HUB_ART_OBJ["hero"])
    .replace("__OUTDOOR_ART_URI__", _HUB_ART_OBJ["outdoor"])
)

def _minify_style_blocks(h):
    def _min(m):
        css = re.sub(r"/\*[\s\S]*?\*/", "", m.group(1))
        css = re.sub(r"[ \t]+", " ", css)
        lines = [ln.strip() for ln in css.splitlines() if ln.strip()]
        return "<style>" + "\n".join(lines) + "</style>"
    return re.sub(r"<style>([\s\S]*?)</style>", _min, h)

html_content = _minify_style_blocks(html_content)
html_path = os.path.join(OUT_DIR, "活動組遊戲速查工具.html")
with open(html_path, "w", encoding="utf-8") as f:
    f.write(html_content)

df_check = pd.read_csv(csv_path, encoding="utf-8-sig")
assert len(df_check) == total_games and list(df_check.columns) == COLUMNS

with open(html_path, "r", encoding="utf-8") as f:
    html_text = f.read()
m = re.search(r"const BASE_GAMES = (\[.*?\]);\n", html_text, re.S)
assert m, "Embedded BASE_GAMES JSON not found in HTML"
parsed_games = json.loads(m.group(1).replace("<\\/", "</"))
assert len(parsed_games) == total_games

# Automatic JavaScript syntax verification via Node.js (if available)
_node_bin = shutil.which("node")
if _node_bin:
    _js_blocks = re.findall(r"<script>([\s\S]*?)</script>", html_text)
    for _idx, _js in enumerate(_js_blocks, 1):
        _check_cmd = [_node_bin, "-e", "let s='';process.stdin.on('data',d=>s+=d);process.stdin.on('end',()=>{new Function(s);});"]
        _res = subprocess.run(_check_cmd, input=_js.encode("utf-8"), capture_output=True)
        assert _res.returncode == 0, f"JS syntax error in <script> #{_idx}: {_res.stderr.decode('utf-8', 'replace')}"
    print(f"[PASS] JS syntax OK ({len(_js_blocks)} script block(s) verified via node)")
else:
    print("[SKIP] node not found; skipped JS syntax verification")

print("=== BUILD & VERIFICATION PASSED ===")
print(f"Total unique games: {total_games} | HTML size: {len(html_text.encode('utf-8'))} bytes")
