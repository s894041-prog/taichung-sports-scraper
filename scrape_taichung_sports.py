"""
115年全中運決賽成績爬蟲 - 台中市
輸出：
  1. 競賽種類獎牌榜.xlsx  （仿照 PDF 格式：種類橫向、名次+組別縱向，含第4~6名）
  2. 各校競賽種類獲獎一覽表.xlsx（每間學校在各項目的金銀銅牌數）

可重複執行以更新資料。
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
import re, time
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── 常數 ─────────────────────────────────────────────────────────────────────

BASE_URL     = "https://sport115.cyc.edu.tw/Module/Score/Final_Query.php"
HEADERS      = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
UID_TAICHUNG = "007"
PAGE_SIZE    = 50

# 組別顯示順序
GROUP_ORDER = ["高女組", "高中組", "高男組", "國女組", "國中組", "國男組"]

# 運動種類顯示順序（依 PDF 欄位排列）
SPORT_ORDER_PDF = [
    "田徑", "游泳", "競技體操", "韻律體操", "桌球", "羽球", "網球",
    "跆拳道品勢", "跆拳道對打", "柔道", "舉重", "射箭", "軟式網球",
    "空手道", "射擊", "拳擊", "角力", "武術", "自由車", "木球", "輕艇",
    "划船", "擊劍", "滑輪溜冰",
]

RANK_LABELS = {1: "金牌", 2: "銀牌", 3: "銅牌",
               4: "第4名", 5: "第5名", 6: "第6名"}

# 各名次列的顏色（行背景）
RANK_FILLS = {
    "金牌":    PatternFill("solid", fgColor="FFD700"),
    "銀牌":    PatternFill("solid", fgColor="D0D0D0"),
    "銅牌":    PatternFill("solid", fgColor="C87533"),
    "第4至6名": PatternFill("solid", fgColor="FFF2CC"),
    "第4名":   PatternFill("solid", fgColor="FAFAFA"),
    "第5名":   PatternFill("solid", fgColor="FAFAFA"),
    "第6名":   PatternFill("solid", fgColor="FAFAFA"),
    "競賽種類獲獎總計": PatternFill("solid", fgColor="C6EFCE"),
}

THIN   = Side(style="thin",   color="AAAAAA")
MEDIUM = Side(style="medium", color="888888")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_TOP_MED = Border(left=THIN, right=THIN, top=MEDIUM, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left",   vertical="center")


# ─── 爬取單頁 ─────────────────────────────────────────────────────────────────

def fetch_page(page_num: int) -> tuple[list[dict], int]:
    params = {
        "UID": UID_TAICHUNG, "SID": "", "GID": "", "LID": "",
        "DID": "", "Medals": "", "P_Name": "",
        "pageNum_PlayerList": page_num,
    }
    r = requests.get(BASE_URL, params=params, headers=HEADERS, timeout=30)
    soup = BeautifulSoup(r.content.decode("utf-8"), "lxml")

    text = soup.get_text()
    m = re.search(r"共\s*(\d+)\s*筆", text)
    total = int(m.group(1)) if m else 0

    target_table = None
    for tbl in soup.find_all("table"):
        ths = [th.text.strip() for th in tbl.find_all("th")]
        if "名次" in ths and "種類" in ths:
            target_table = tbl
            break

    rows = []
    if target_table is None:
        return rows, total

    skip_header = True
    for tr in target_table.find_all("tr"):
        cells = tr.find_all("td")
        if not cells:
            continue
        if skip_header:
            skip_header = False
            continue
        vals = [c.text.strip() for c in cells]
        if len(vals) != 11:
            continue
        # 排除網站嵌入的搜尋表單列（種類欄為純數字）
        if re.match(r'^\d+$', vals[1]):
            continue
        try:
            rank = int(vals[9])
        except ValueError:
            rank = 0
        try:
            score = float(vals[10])
        except ValueError:
            score = 0.0
        rows.append({
            "種類":    vals[1],
            "組別":    vals[2],
            "日期":    vals[3],
            "單位":    vals[4],
            "比賽項目": vals[5],
            "姓名":    re.split(r"\t", vals[6])[0].strip(),
            "成績":    vals[7],
            "名次":    rank,
            "積分":    score,
        })
    return rows, total


# ─── 爬取全部資料 ─────────────────────────────────────────────────────────────

def fetch_all() -> pd.DataFrame:
    print("正在抓取資料...")
    all_rows, total = fetch_page(0)
    total_pages = (total + PAGE_SIZE - 1) // PAGE_SIZE
    print(f"  共 {total} 筆，{total_pages} 頁")

    for p in range(1, total_pages):
        print(f"  第 {p+1}/{total_pages} 頁", end="\r")
        rows, _ = fetch_page(p)
        all_rows.extend(rows)
        time.sleep(0.3)

    df = pd.DataFrame(all_rows)
    # 去除完全重複列（分頁邊界偶爾重疊）
    df = df.drop_duplicates(
        subset=["種類", "組別", "單位", "比賽項目", "姓名", "名次"]
    ).reset_index(drop=True)
    print(f"\n抓取完成，共 {len(df)} 筆（去重後）")
    return df


# ─── 輔助：建立計數查詢表 ─────────────────────────────────────────────────────

def make_lookup(df: pd.DataFrame, ranks) -> dict:
    """回傳 {(種類, 組別, 名次): count}"""
    sub = df[df["名次"].isin(ranks)]
    counts = sub.groupby(["種類", "組別", "名次"]).size().reset_index(name="n")
    lk = {}
    for _, r in counts.iterrows():
        lk[(r["種類"], r["組別"], r["名次"])] = r["n"]
    return lk


# ─── 表1：競賽種類獎牌榜（PDF 格式） ─────────────────────────────────────────

def build_medal_tally_pdf(df: pd.DataFrame):
    """
    回傳 (row_specs, sports)
    row_specs: list of dict，描述每一列的內容與種類
    sports: 有資料的運動種類清單（依 PDF 順序）
    """
    df6 = df[df["名次"].isin([1, 2, 3, 4, 5, 6])].copy()

    # 確定要顯示的運動種類（依 PDF 順序）
    data_sports = set(df6["種類"].unique())
    sports = [s for s in SPORT_ORDER_PDF if s in data_sports]
    extras = sorted(data_sports - set(SPORT_ORDER_PDF))
    sports = sports + extras

    lk = make_lookup(df6, [1, 2, 3, 4, 5, 6])

    def count_row(rank_list, group_list=None):
        """對指定名次與組別計算各運動種類的數量"""
        if group_list is None:
            group_list = GROUP_ORDER
        d = {}
        for s in sports:
            n = sum(lk.get((s, g, rk), 0)
                    for g in group_list for rk in rank_list)
            d[s] = n
        d["總計"] = sum(d[s] for s in sports)
        return d

    row_specs = []

    # ══ 摘要區：金牌、銀牌、銅牌、第4至6名 ══
    for rank, label in [(1, "金牌"), (2, "銀牌"), (3, "銅牌")]:
        row_specs.append({
            "section":    "summary",
            "rank_label": label,
            "group":      None,
            "data":       count_row([rank]),
        })
    row_specs.append({
        "section":    "summary",
        "rank_label": "第4至6名",
        "group":      None,
        "data":       count_row([4, 5, 6]),
    })

    # ══ 明細區：金、銀、銅（各組別）══
    for rank, label in [(1, "金牌"), (2, "銀牌"), (3, "銅牌")]:
        active_groups = [
            g for g in GROUP_ORDER
            if any(lk.get((s, g, rank), 0) > 0 for s in sports)
        ]
        for i, g in enumerate(active_groups):
            row_specs.append({
                "section":       "detail",
                "rank_label":    label,
                "group":         g,
                "data":          count_row([rank], [g]),
                "is_first":      (i == 0),
                "group_count":   len(active_groups),
            })

    # ══ 明細區：第4、5、6名（各組別）══
    for rank, label in [(4, "第4名"), (5, "第5名"), (6, "第6名")]:
        active_groups = [
            g for g in GROUP_ORDER
            if any(lk.get((s, g, rank), 0) > 0 for s in sports)
        ]
        for i, g in enumerate(active_groups):
            row_specs.append({
                "section":       "detail",
                "rank_label":    label,
                "group":         g,
                "data":          count_row([rank], [g]),
                "is_first":      (i == 0),
                "group_count":   len(active_groups),
            })

    # ══ 合計列 ══
    row_specs.append({
        "section":    "grand_total",
        "rank_label": "競賽種類獲獎總計",
        "group":      None,
        "data":       count_row([1, 2, 3, 4, 5, 6]),
    })

    return row_specs, sports


# ─── 表1 存檔 ─────────────────────────────────────────────────────────────────

def save_medal_tally(row_specs: list, sports: list, path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "競賽種類獎牌榜"

    hdr_fill = PatternFill("solid", fgColor="4472C4")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    ttl_font = Font(bold=True, size=13)
    bold     = Font(bold=True)

    n_sports = len(sports)
    # 欄映射：col 1=名次, col 2=組別, col 3..n_sports+2=運動種類, col n_sports+3=總計
    COL_RANK  = 1
    COL_GROUP = 2
    COL_SPORT_START = 3
    COL_TOTAL = COL_SPORT_START + n_sports
    TOTAL_COLS = COL_TOTAL

    # ── 第1列：標題 ──
    ws.row_dimensions[1].height = 24
    title_cell = ws.cell(1, 1, "競賽種類獎牌榜")
    title_cell.font = ttl_font
    title_cell.alignment = CENTER
    ws.merge_cells(start_row=1, start_column=1,
                   end_row=1, end_column=TOTAL_COLS)

    # ── 第2~3列：標題行 ──
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 48   # 高一點供運動名稱直排

    # 名次、組別、總計：跨第2~3列合併，值必須設在合併範圍的頂左格（第2列）
    for label, ci in [("名次", COL_RANK), ("組別", COL_GROUP), ("總計", COL_TOTAL)]:
        ws.merge_cells(start_row=2, start_column=ci,
                       end_row=3, end_column=ci)
        c = ws.cell(2, ci, label)   # 頂左格
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = CENTER
        c.border = BORDER

    # 「競賽種類」橫跨運動種類欄（第2列，不含總計）
    ws.merge_cells(start_row=2, start_column=COL_SPORT_START,
                   end_row=2, end_column=TOTAL_COLS - 1)
    cat_cell = ws.cell(2, COL_SPORT_START, "競賽種類")
    cat_cell.fill = hdr_fill
    cat_cell.font = hdr_font
    cat_cell.alignment = CENTER
    cat_cell.border = BORDER

    # 第3列：各運動種類名稱（文字直排靠合併留白上方）
    for i, s in enumerate(sports):
        ci = COL_SPORT_START + i
        c = ws.cell(3, ci, s)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = CENTER
        c.border = BORDER

    # ── 資料列 ──
    current_excel_row = 4

    # 追蹤 detail 區合併資訊：{rank_label: [excel_row, ...]}
    detail_merge_map: dict[str, list[int]] = {}

    for spec in row_specs:
        section     = spec["section"]
        rank_label  = spec["rank_label"]
        group       = spec.get("group")
        data        = spec["data"]
        fill        = RANK_FILLS.get(rank_label, PatternFill())
        ws.row_dimensions[current_excel_row].height = 16

        if section == "summary":
            # 名次+組別 兩欄合併，顯示 rank_label
            c = ws.cell(current_excel_row, COL_RANK, rank_label)
            c.fill = fill
            c.font = Font(bold=True)
            c.alignment = CENTER
            c.border = BORDER
            ws.merge_cells(
                start_row=current_excel_row, start_column=COL_RANK,
                end_row=current_excel_row,   end_column=COL_GROUP
            )
            # 資料欄
            for i, s in enumerate(sports):
                ci = COL_SPORT_START + i
                val = data[s] or None   # 0 → 空白
                cell = ws.cell(current_excel_row, ci, val)
                cell.fill = fill
                cell.alignment = CENTER
                cell.border = BORDER
            # 總計
            tc = ws.cell(current_excel_row, COL_TOTAL, data["總計"] or None)
            tc.fill = fill
            tc.font = bold
            tc.alignment = CENTER
            tc.border = BORDER

        elif section == "detail":
            is_first   = spec["is_first"]
            grp_count  = spec["group_count"]

            # 名次欄：第一行寫 label，稍後合併
            c = ws.cell(current_excel_row, COL_RANK,
                        rank_label if is_first else "")
            c.fill = fill
            c.font = Font(bold=True)
            c.alignment = CENTER
            c.border = BORDER

            if rank_label not in detail_merge_map:
                detail_merge_map[rank_label] = []
            detail_merge_map[rank_label].append(current_excel_row)

            # 組別欄
            gc = ws.cell(current_excel_row, COL_GROUP, group)
            gc.alignment = CENTER
            gc.border = BORDER

            # 資料欄
            for i, s in enumerate(sports):
                ci = COL_SPORT_START + i
                val = data[s] or None
                cell = ws.cell(current_excel_row, ci, val)
                cell.alignment = CENTER
                cell.border = BORDER

            # 總計
            tc = ws.cell(current_excel_row, COL_TOTAL,
                         data["總計"] or None)
            tc.font = bold
            tc.alignment = CENTER
            tc.border = BORDER

        elif section == "grand_total":
            # 名次+組別 合併
            c = ws.cell(current_excel_row, COL_RANK, rank_label)
            c.fill = fill
            c.font = Font(bold=True)
            c.alignment = CENTER
            c.border = BORDER_TOP_MED
            ws.merge_cells(
                start_row=current_excel_row, start_column=COL_RANK,
                end_row=current_excel_row,   end_column=COL_GROUP
            )
            for i, s in enumerate(sports):
                ci = COL_SPORT_START + i
                val = data[s] or None
                cell = ws.cell(current_excel_row, ci, val)
                cell.fill = fill
                cell.font = bold
                cell.alignment = CENTER
                cell.border = BORDER_TOP_MED
            tc = ws.cell(current_excel_row, COL_TOTAL, data["總計"] or None)
            tc.fill = fill
            tc.font = Font(bold=True)
            tc.alignment = CENTER
            tc.border = BORDER_TOP_MED

        current_excel_row += 1

    # ── 合併 detail 區的 名次 欄（同一名次跨多個組別行） ──
    for rank_label, rows_list in detail_merge_map.items():
        if len(rows_list) > 1:
            ws.merge_cells(
                start_row=rows_list[0],  start_column=COL_RANK,
                end_row=rows_list[-1],   end_column=COL_RANK,
            )
            # 重設合併後的主儲存格樣式
            mc = ws.cell(rows_list[0], COL_RANK, rank_label)
            mc.fill = RANK_FILLS.get(rank_label, PatternFill())
            mc.font = Font(bold=True)
            mc.alignment = CENTER
            mc.border = BORDER

    # ── 欄寬 ──
    ws.column_dimensions[get_column_letter(COL_RANK)].width  = 9
    ws.column_dimensions[get_column_letter(COL_GROUP)].width = 7
    for i in range(n_sports):
        ws.column_dimensions[get_column_letter(COL_SPORT_START + i)].width = 5
    ws.column_dimensions[get_column_letter(COL_TOTAL)].width = 6

    # 凍結標題列與前兩欄
    ws.freeze_panes = ws.cell(4, COL_SPORT_START)

    wb.save(path)
    print(f"已儲存：{path}")


# ─── 表2：各校競賽種類獲獎一覽表 ──────────────────────────────────────────────

def build_school_tally(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    medal_df = df[df["名次"].isin([1, 2, 3])].copy()
    medal_df["獎牌"] = medal_df["名次"].map({1: "金牌", 2: "銀牌", 3: "銅牌"})
    # 去除「臺中市」前綴，與 PDF 格式一致
    medal_df["學校"] = medal_df["單位"].str.replace("^臺中市", "", regex=True)

    counts = (
        medal_df
        .groupby(["學校", "種類", "獎牌"])
        .size()
        .reset_index(name="數量")
    )
    sports_order = [s for s in SPORT_ORDER_PDF if s in medal_df["種類"].unique()]
    extras = sorted(set(medal_df["種類"].unique()) - set(SPORT_ORDER_PDF))
    sports_order = sports_order + extras

    records = {}
    for school, grp in counts.groupby("學校"):
        records[school] = {}
        for _, row in grp.iterrows():
            records[school][(row["種類"], row["獎牌"])] = row["數量"]

    rows = []
    for school in sorted(records):
        r = {"學校": school}
        tg = ts = tb = 0
        for sport in sports_order:
            g = records[school].get((sport, "金牌"), 0)
            s = records[school].get((sport, "銀牌"), 0)
            b = records[school].get((sport, "銅牌"), 0)
            r[f"{sport}_金"] = g
            r[f"{sport}_銀"] = s
            r[f"{sport}_銅"] = b
            tg += g; ts += s; tb += b
        r["總計_金"] = tg
        r["總計_銀"] = ts
        r["總計_銅"] = tb
        rows.append(r)

    flat_df = pd.DataFrame(rows)
    flat_df = flat_df.sort_values(
        ["總計_金", "總計_銀", "總計_銅"], ascending=False
    ).reset_index(drop=True)
    # 序號欄
    flat_df.insert(0, "序", range(1, len(flat_df) + 1))
    return flat_df, sports_order


def save_school_tally(df: pd.DataFrame, sports_order: list[str], path: Path) -> None:
    """
    格式仿照 PDF：
      標題列 / 三層欄標題（序·學校·總計金銀銅·各種類金銀銅）/ 合計列 / 學校資料列
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "各校獎牌"

    # ─ 樣式 ─
    hdr_fill  = PatternFill("solid", fgColor="4472C4")
    hdr_font  = Font(bold=True, color="FFFFFF", size=9)
    tot_fill  = PatternFill("solid", fgColor="FFF2CC")   # 總計欄淡黃
    tot_font  = Font(bold=True, size=9)
    sum_fill  = PatternFill("solid", fgColor="D9E1F2")   # 合計列淡藍
    sum_font  = Font(bold=True, size=9)
    gold_fill = PatternFill("solid", fgColor="FFF2CC")
    silv_fill = PatternFill("solid", fgColor="F2F2F2")
    brnz_fill = PatternFill("solid", fgColor="FCE4D6")
    data_font = Font(size=9)
    left9     = Alignment(horizontal="left",   vertical="center", wrap_text=False)
    ctr9      = Alignment(horizontal="center", vertical="center", wrap_text=True)

    n_sports  = len(sports_order)
    # 欄位配置（1-based）
    COL_SEQ   = 1          # 序
    COL_SCH   = 2          # 學校
    COL_TG    = 3          # 總計_金
    COL_TS    = 4          # 總計_銀
    COL_TB    = 5          # 總計_銅
    COL_S0    = 6          # 第一個運動種類
    TOTAL_COLS = COL_S0 + n_sports * 3 - 1

    def hdr(row, col, val, merge_end_row=None, merge_end_col=None,
            fill=hdr_fill, font=hdr_font, align=ctr9):
        """寫入標題格並套用樣式，可選合併。"""
        if merge_end_row or merge_end_col:
            ws.merge_cells(
                start_row=row, start_column=col,
                end_row=merge_end_row or row,
                end_column=merge_end_col or col,
            )
        c = ws.cell(row, col, val)
        c.fill = fill; c.font = font; c.alignment = align; c.border = BORDER

    # ══ 第1列：標題 ══
    ws.row_dimensions[1].height = 20
    hdr(1, 1, "各校競賽種類獲獎一覽表",
        merge_end_col=TOTAL_COLS,
        font=Font(bold=True, size=13))

    # ══ 第2列：序·學校(merge r2-r4)·總計(merge 3欄)·競賽種類(merge 所有種類欄) ══
    ws.row_dimensions[2].height = 16
    hdr(2, COL_SEQ, "序",    merge_end_row=4)
    hdr(2, COL_SCH, "學校",  merge_end_row=4)
    hdr(2, COL_TG,  "總計",  merge_end_col=COL_TB)
    hdr(2, COL_S0,  "競賽種類", merge_end_col=TOTAL_COLS)

    # ══ 第3列：總計金銀銅·各運動種類名稱(每個merge3欄) ══
    ws.row_dimensions[3].height = 30
    for ci, label in [(COL_TG, "金"), (COL_TS, "銀"), (COL_TB, "銅")]:
        hdr(3, ci, label)
    for i, sport in enumerate(sports_order):
        sc = COL_S0 + i * 3
        hdr(3, sc, sport, merge_end_col=sc + 2)

    # ══ 第4列：各種類的金銀銅子標題 ══
    ws.row_dimensions[4].height = 16
    for i in range(n_sports):
        sc = COL_S0 + i * 3
        for j, label in enumerate(["金", "銀", "銅"]):
            hdr(4, sc + j, label)

    # ══ 第5列：合計列 ══
    ws.row_dimensions[5].height = 16
    # 序欄空白，學校欄顯示「合計」
    c = ws.cell(5, COL_SEQ, "")
    c.fill = sum_fill; c.font = sum_font; c.border = BORDER; c.alignment = ctr9
    c = ws.cell(5, COL_SCH, "合計")
    c.fill = sum_fill; c.font = sum_font; c.border = BORDER; c.alignment = ctr9

    def write_sum_cell(ci, val):
        c = ws.cell(5, ci, val if val else None)
        c.fill = sum_fill; c.font = sum_font
        c.border = BORDER; c.alignment = ctr9

    # 總計合計
    total_g = int(df["總計_金"].sum())
    total_s = int(df["總計_銀"].sum())
    total_b = int(df["總計_銅"].sum())
    write_sum_cell(COL_TG, total_g)
    write_sum_cell(COL_TS, total_s)
    write_sum_cell(COL_TB, total_b)
    # 各種類合計
    for i, sport in enumerate(sports_order):
        sc = COL_S0 + i * 3
        sg = int(df[f"{sport}_金"].sum())
        ss = int(df[f"{sport}_銀"].sum())
        sb = int(df[f"{sport}_銅"].sum())
        write_sum_cell(sc,     sg)
        write_sum_cell(sc + 1, ss)
        write_sum_cell(sc + 2, sb)

    # ══ 資料列（第6列起）══
    sport_fills = [gold_fill, silv_fill, brnz_fill]

    for r_idx, row_data in df.iterrows():
        er = r_idx + 6
        ws.row_dimensions[er].height = 14

        # 序
        c = ws.cell(er, COL_SEQ, int(row_data["序"]))
        c.font = data_font; c.alignment = ctr9; c.border = BORDER
        # 學校
        c = ws.cell(er, COL_SCH, row_data["學校"])
        c.font = data_font; c.alignment = left9; c.border = BORDER
        # 總計金銀銅
        for ci, key, fill in [
            (COL_TG, "總計_金", gold_fill),
            (COL_TS, "總計_銀", silv_fill),
            (COL_TB, "總計_銅", brnz_fill),
        ]:
            val = int(row_data[key])
            c = ws.cell(er, ci, val if val else None)
            c.fill = fill; c.font = Font(bold=True, size=9)
            c.alignment = ctr9; c.border = BORDER
        # 各種類金銀銅
        for i, sport in enumerate(sports_order):
            sc = COL_S0 + i * 3
            for j, medal in enumerate(["金", "銀", "銅"]):
                val = int(row_data[f"{sport}_{medal}"])
                c = ws.cell(er, sc + j, val if val else None)
                c.fill = sport_fills[j]; c.font = data_font
                c.alignment = ctr9; c.border = BORDER

    # ══ 欄寬 ══
    ws.column_dimensions[get_column_letter(COL_SEQ)].width = 4
    ws.column_dimensions[get_column_letter(COL_SCH)].width = 14
    for ci in range(COL_TG, TOTAL_COLS + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 3.2

    ws.freeze_panes = ws.cell(6, COL_S0)
    wb.save(path)
    print(f"已儲存：{path}")


# ─── 主流程 ───────────────────────────────────────────────────────────────────

def main() -> None:
    df = fetch_all()

    rank_counts = df[df["名次"].isin([1,2,3,4,5,6])]["名次"].value_counts().sort_index()
    print("\n台中市各名次人次：")
    for rk, label in RANK_LABELS.items():
        print(f"  {label}：{rank_counts.get(rk, 0)}")

    out_dir = Path(__file__).parent

    row_specs, sports = build_medal_tally_pdf(df)
    save_medal_tally(row_specs, sports, out_dir / "競賽種類獎牌榜.xlsx")

    tally2, sports_order = build_school_tally(df)
    save_school_tally(tally2, sports_order, out_dir / "各校競賽種類獲獎一覽表.xlsx")

    print("\n完成！")


if __name__ == "__main__":
    main()
