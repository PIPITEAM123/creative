# -*- coding: utf-8 -*-
import os
import re
import json
import hashlib
import shutil
from typing import Any
import subprocess
from pathlib import Path
from collections import defaultdict

def load_and_validate_master_games(base_dir: Path) -> list[dict[str, Any]]:
    json_src = base_dir / "games_master.json"
    if not json_src.exists():
        raise FileNotFoundError(f"Required master dataset not found: {json_src}")
    records = json.loads(json_src.read_text(encoding="utf-8"))
    if not isinstance(records, list) or len(records) < 152:
        raise ValueError(f"games_master.json schema error: expected >= 152 records, got {len(records) if isinstance(records, list) else type(records)}")
    seen_names: set[str] = set()
    for i, g in enumerate(records, start=1):
        if not isinstance(g, dict):
            raise ValueError(f"Game #{i} must be an object")
        name = str(g.get("標準遊戲名稱", "")).strip()
        if not name:
            raise ValueError(f"Game #{i} missing 標準遊戲名稱")
        if name in seen_names:
            raise ValueError(f"Duplicate 標準遊戲名稱: {name}")
        seen_names.add(name)
        for col in COLUMNS[1:]:
            if col not in g:
                raise ValueError(f"Game #{i} ({name}) missing required column: {col}")
        if g["遊戲類型"] not in ALLOWED_CAT:
            raise ValueError(f"Game #{i} ({name}) invalid 遊戲類型: {g['遊戲類型']}")
        if g["隊伍賽制"] not in ALLOWED_MODE:
            raise ValueError(f"Game #{i} ({name}) invalid 隊伍賽制: {g['隊伍賽制']}")
        if g["是否用水"] not in ALLOWED_WATER:
            raise ValueError(f"Game #{i} ({name}) invalid 是否用水: {g['是否用水']}")
        if g["準備難度"] not in ALLOWED_PREP:
            raise ValueError(f"Game #{i} ({name}) invalid 準備難度: {g['準備難度']}")
    return records

BASE_DIR = Path(__file__).resolve().parent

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

def normalize_prop_tags(s: Any) -> str:
    if not s or str(s).strip() in ("", "無", "nan"):
        return "無"
    tags = [t.strip() for t in str(s).split(",") if t.strip()]
    out = []
    for t in tags:
        nt = PROP_NORMALIZATION.get(t, t)
        if nt not in out:
            out.append(nt)
    return ", ".join(out) if out else "無"


def _minify_css(raw_css: str) -> str:
    css = re.sub(r"/\*[\s\S]*?\*/", "", raw_css)
    css = re.sub(r"[ \t]+", " ", css)
    return "\n".join(ln.strip() for ln in css.splitlines() if ln.strip())

def main() -> None:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    OUT_DIR = str(Path(os.environ.get("OUTPUT_DIR", str(BASE_DIR.parent / "output"))).resolve())
    os.makedirs(OUT_DIR, exist_ok=True)
    all_games = load_and_validate_master_games(BASE_DIR)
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

    SRC_DIR = BASE_DIR / "src"

    def _load_js_sources(src_dir: Path) -> str:
        js_dir = src_dir / "js"
        if js_dir.is_dir():
            parts = sorted(js_dir.glob("*.js"))
            if parts:
                return "".join(p.read_text(encoding="utf-8") for p in parts)
        return (src_dir / "app.js").read_text(encoding="utf-8")

    def _minify_js(raw_js: str) -> str:
        terser_bin = shutil.which("terser")
        if terser_bin:
            res = subprocess.run(
                [terser_bin, "--compress"],
                input=raw_js.encode("utf-8"),
                capture_output=True,
            )
            if res.returncode == 0 and res.stdout:
                return res.stdout.decode("utf-8")
        return raw_js

    raw_html_shell = (SRC_DIR / "index.template.html").read_text(encoding="utf-8")
    raw_css_src = (SRC_DIR / "styles.css").read_text(encoding="utf-8")
    raw_js_src = _load_js_sources(SRC_DIR)
    html_template = (
        raw_html_shell
        .replace("__INJECT_CSS__", _minify_css(raw_css_src))
        .replace("__INJECT_JS__", raw_js_src)
    )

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

    def _minify_style_blocks(h: str) -> str:
        def _min(m):
            css = re.sub(r"/\*[\s\S]*?\*/", "", m.group(1))
            css = re.sub(r"[ \t]+", " ", css)
            lines = [ln.strip() for ln in css.splitlines() if ln.strip()]
            return "<style>" + "\n".join(lines) + "</style>"
        return re.sub(r"<style>([\s\S]*?)</style>", _min, h)

    # Mode 1: Standalone single-file offline HTML (self-contained for file:// double-click)
    html_content = (
        html_template
        .replace("__ARCHIVED_OUTDOOR_JSON__", _arc_proj_json)
        .replace("__EXTERNAL_ARCHIVE_MANIFEST__", "")
        .replace("__DEFAULT_VAULT_JSON__", _def_vault_json)
        .replace("__TOTAL_GAMES__", str(total_games))
        .replace("__SAFE_JSON__", safe_json)
        .replace("__HUB_ART_JSON__", json.dumps(_HUB_ART_OBJ, ensure_ascii=False, separators=(",", ":")))
        .replace("__HERO_ART_URI__", _HUB_ART_OBJ["hero"])
        .replace("__OUTDOOR_ART_URI__", _HUB_ART_OBJ["outdoor"])
    )
    html_content = _minify_style_blocks(html_content)
    html_path = os.path.join(OUT_DIR, "活動組遊戲速查工具.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_content)

    # Mode 2: Lean Online Web Bundle (external assets + per-year data/archives/YYYY.json lazy-load)
    def _save_art_file(img_path: Path, dest_path: Path, max_w: int, max_h: int, quality: int = 80) -> None:
        from PIL import Image
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        with Image.open(img_path) as im:
            im = im.convert("RGB")
            im.thumbnail((max_w, max_h), Image.LANCZOS)
            im.save(dest_path, format="JPEG", quality=quality, optimize=True)

    WEB_BUNDLE_DIR = Path(OUT_DIR) / "web_bundle"
    (WEB_BUNDLE_DIR / "assets").mkdir(parents=True, exist_ok=True)
    (WEB_BUNDLE_DIR / "data" / "archives").mkdir(parents=True, exist_ok=True)

    _save_art_file(_CLC_HERO, WEB_BUNDLE_DIR / "assets" / "hero.jpg", 900, 506, 80)
    _save_art_file(_CLC_HERO, WEB_BUNDLE_DIR / "assets" / "thumb.jpg", 320, 180, 80)

    # Export per-year archive JSON files + manifest.json
    _arc_list = json.loads(_arc_proj_path.read_text(encoding="utf-8")) if _arc_proj_path.exists() else []
    _by_year = defaultdict(list)
    for _ev in _arc_list:
        _ym = re.search(r"(20\d{2})", str(_ev.get("archiveDate") or _ev.get("name") or _ev.get("id") or ""))
        _yr = _ym.group(1) if _ym else "other"
        _by_year[_yr].append(_ev)

    _archive_files = []
    for _yr in sorted(_by_year.keys(), reverse=True):
        _fname = f"{_yr}.json"
        _archive_files.append(_fname)
        (WEB_BUNDLE_DIR / "data" / "archives" / _fname).write_text(
            json.dumps(_by_year[_yr], ensure_ascii=False, separators=(",", ":")),
            encoding="utf-8",
        )

    (WEB_BUNDLE_DIR / "data" / "archives" / "manifest.json").write_text(
        json.dumps({"years": sorted(_by_year.keys(), reverse=True), "files": _archive_files, "totalEvents": len(_arc_list)}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    # Also export standalone reference copies of games.json & props.json
    (WEB_BUNDLE_DIR / "data" / "games.json").write_text(
        json.dumps(games_json_list, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    if _def_vault_path.exists():
        (WEB_BUNDLE_DIR / "data" / "props.json").write_text(
            _def_vault_path.read_text(encoding="utf-8"), encoding="utf-8"
        )

    _WEB_HUB_ART_OBJ = {k: ("./assets/hero.jpg" if k == "hero" else "./assets/thumb.jpg") for k in _HUB_ART_OBJ}
    _web_css_min = _minify_css(raw_css_src)
    _css_hash = hashlib.sha256(_web_css_min.encode("utf-8")).hexdigest()[:8]
    _css_filename = f"app.{_css_hash}.css"
    for _old_asset in (WEB_BUNDLE_DIR / "assets").glob("app.*.css"):
        _old_asset.unlink()
    (WEB_BUNDLE_DIR / "assets" / _css_filename).write_text(_web_css_min, encoding="utf-8")

    _web_js_populated = (
        raw_js_src
        .replace("__ARCHIVED_OUTDOOR_JSON__", "[]")
        .replace("__EXTERNAL_ARCHIVE_MANIFEST__", "./data/archives/manifest.json")
        .replace("__DEFAULT_VAULT_JSON__", _def_vault_json)
        .replace("__TOTAL_GAMES__", str(total_games))
        .replace("__SAFE_JSON__", safe_json)
        .replace("__HUB_ART_JSON__", json.dumps(_WEB_HUB_ART_OBJ, ensure_ascii=False, separators=(",", ":")))
        .replace("__HERO_ART_URI__", "./assets/hero.jpg")
        .replace("__OUTDOOR_ART_URI__", "./assets/thumb.jpg")
    )
    _web_js_min = _minify_js(_web_js_populated)
    _js_hash = hashlib.sha256(_web_js_min.encode("utf-8")).hexdigest()[:8]
    _js_filename = f"app.{_js_hash}.js"
    for _old_asset in (WEB_BUNDLE_DIR / "assets").glob("app.*.js"):
        _old_asset.unlink()
    (WEB_BUNDLE_DIR / "assets" / _js_filename).write_text(_web_js_min, encoding="utf-8")

    web_html_content = (
        raw_html_shell
        .replace("<style>__INJECT_CSS__</style>", f'<link rel="stylesheet" href="./assets/{_css_filename}" />')
        .replace("__TOTAL_GAMES__", str(total_games))
        .replace("__HERO_ART_URI__", "./assets/hero.jpg")
        .replace("__OUTDOOR_ART_URI__", "./assets/thumb.jpg")
    )
    web_html_content = re.sub(
        r"<script>\s*__INJECT_JS__\s*</script>",
        f'<script src="./assets/{_js_filename}" defer></script>',
        web_html_content,
        count=1,
    )
    assert "__INJECT_JS__" not in web_html_content, "Failed to replace __INJECT_JS__ in lean web index.html"
    web_html_path = WEB_BUNDLE_DIR / "index.html"
    web_html_path.write_text(web_html_content, encoding="utf-8")
    _build_hash = hashlib.sha256(
        (web_html_content + _css_hash + _js_hash).encode("utf-8")
    ).hexdigest()[:8]
    _sw_cache_name = f"cl-activity-db-{_build_hash}"
    _sw_content = f"""// Service Worker for 活動組資料庫 (auto-stamped by build_db.py)
    const CACHE_NAME = "{_sw_cache_name}";
    const PRECACHE_URLS = [
      "./",
      "./index.html",
      "./manifest.json",
      "./assets/{_css_filename}",
      "./assets/{_js_filename}",
      "./assets/hero.jpg",
      "./assets/thumb.jpg",
      "./data/archives/manifest.json"
    ];

    self.addEventListener("install", (event) => {{
      event.waitUntil(
        caches.open(CACHE_NAME).then((cache) => cache.addAll(PRECACHE_URLS)).then(() => self.skipWaiting())
      );
    }});

    self.addEventListener("activate", (event) => {{
      event.waitUntil(
        caches.keys().then((keys) =>
          Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
        ).then(() => self.clients.claim())
      );
    }});

    self.addEventListener("fetch", (event) => {{
      if (event.request.method !== "GET") return;
      const reqUrl = new URL(event.request.url);
      if (reqUrl.origin !== self.location.origin) return;
      const isImmutable = /\\/assets\\/(?:app\\.[a-f0-9]{{8}}\\.(?:css|js)|(?:hero|thumb)\\.jpg)$|\\/data\\/archives\\/\\d{{4}}\\.json$/.test(reqUrl.pathname);
      if (isImmutable) {{
        event.respondWith(
          caches.match(event.request).then((cached) => {{
            if (cached) return cached;
            return fetch(event.request).then((res) => {{
              if (res && res.status === 200 && res.type === "basic") {{
                const clone = res.clone();
                caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
              }}
              return res;
            }});
          }})
        );
        return;
      }}
      event.respondWith(
        fetch(event.request)
          .then((res) => {{
            if (res && res.status === 200 && res.type === "basic") {{
              const clone = res.clone();
              caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
            }}
            return res;
          }})
          .catch(() => caches.match(event.request).then((cached) => cached || caches.match("./index.html")))
      );
    }});
    """
    (WEB_BUNDLE_DIR / "sw.js").write_text(_sw_content, encoding="utf-8")
    print(f"[DUAL-MODE] Lean online index.html: {len(web_html_content.encode('utf-8')):,} bytes | CSS: {_css_filename} ({len(_web_css_min.encode('utf-8')):,} B) | JS: {_js_filename} ({len(_web_js_min.encode('utf-8')):,} B) | SW: {_sw_cache_name}")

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

if __name__ == "__main__":
    main()
