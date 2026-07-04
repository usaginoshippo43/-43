#!/usr/bin/env python3
"""20年ライフプランシート(Excel)を生成するスクリプト。

日本FP協会のキャッシュフロー表の様式に準拠した4シート構成:
  1. 前提条件      … 家族構成・収入・支出・利回りなどの入力シート
  2. ライフイベント表 … 20年間の主なイベントと概算費用
  3. キャッシュフロー表 … 前提条件から数式で自動計算(年が横方向)
  4. グラフ        … 貯蓄残高の推移と年間収支

金額の単位はすべて「万円」。前提条件シートの黄色いセルを
書き換えると、キャッシュフロー表とグラフが自動で再計算される。

使い方: python3 scripts/generate_lifeplan.py [出力パス]
"""

import sys

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

YEARS = 20
START_YEAR = 2026

# ---- スタイル定義 ----
TITLE_FONT = Font(name="Yu Gothic", size=14, bold=True, color="1F3864")
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(name="Yu Gothic", size=10, bold=True, color="FFFFFF")
SECTION_FILL = PatternFill("solid", fgColor="D6E4F0")
SECTION_FONT = Font(name="Yu Gothic", size=10, bold=True, color="1F3864")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")  # 入力セル(黄色)
TOTAL_FILL = PatternFill("solid", fgColor="E2EFDA")
BASE_FONT = Font(name="Yu Gothic", size=10)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

MONEY_FMT = "#,##0"
PCT_FMT = "0.0%"


def style_cell(cell, *, font=BASE_FONT, fill=None, fmt=None, align=None, border=True):
    cell.font = font
    if fill:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if align:
        cell.alignment = align
    if border:
        cell.border = BORDER


# =====================================================================
# 1. 前提条件シート
# =====================================================================
wb = Workbook()
ws_a = wb.active
ws_a.title = "前提条件"

ws_a["A1"] = "前提条件(黄色いセルをご自身の数字に書き換えてください)"
ws_a["A1"].font = TITLE_FONT

# (行, ラベル, 既定値, 表示形式, 補足)
assumptions = [
    ("開始年(西暦)", START_YEAR, MONEY_FMT, "キャッシュフロー表の1年目"),
    ("夫の現在年齢", 35, MONEY_FMT, ""),
    ("妻の現在年齢", 33, MONEY_FMT, ""),
    ("第一子の現在年齢", 5, MONEY_FMT, "いない場合は -99 を入力"),
    ("第二子の現在年齢", 2, MONEY_FMT, "いない場合は -99 を入力"),
    None,
    ("夫の手取り年収(万円)", 480, MONEY_FMT, "額面ではなく可処分所得"),
    ("夫の昇給率(年)", 0.015, PCT_FMT, ""),
    ("妻の手取り年収(万円)", 200, MONEY_FMT, ""),
    ("妻の昇給率(年)", 0.0, PCT_FMT, ""),
    ("夫の退職年齢", 60, MONEY_FMT, ""),
    ("退職金・手取り(万円)", 1500, MONEY_FMT, "退職年に一時収入として計上"),
    ("退職後の年収・65歳まで(万円)", 300, MONEY_FMT, "再雇用等を想定"),
    None,
    ("基本生活費(万円/年)", 300, MONEY_FMT, "食費・水道光熱・通信・日用品など"),
    ("物価上昇率(年)", 0.01, PCT_FMT, "基本生活費・その他支出に適用"),
    ("住居費(万円/年)", 144, MONEY_FMT, "住宅ローン返済または家賃+管理費"),
    ("保険料(万円/年)", 36, MONEY_FMT, "生命保険・医療保険など"),
    ("車両費(万円/年)", 30, MONEY_FMT, "維持費(買い替えは一時支出へ)"),
    ("その他支出(万円/年)", 36, MONEY_FMT, "交際費・レジャー・被服など"),
    None,
    ("現在の貯蓄残高(万円)", 500, MONEY_FMT, "預貯金+運用資産"),
    ("運用利回り(年)", 0.01, PCT_FMT, "貯蓄残高全体に適用"),
]

# ラベル→セル番地の対応表(数式から参照するため)
ref = {}
row = 3
for item in assumptions:
    if item is None:
        row += 1
        continue
    label, value, fmt, note = item
    ws_a.cell(row=row, column=1, value=label)
    style_cell(ws_a.cell(row=row, column=1), fill=SECTION_FILL, font=SECTION_FONT)
    c = ws_a.cell(row=row, column=2, value=value)
    style_cell(c, fill=INPUT_FILL, fmt=fmt, align=Alignment(horizontal="right"))
    ws_a.cell(row=row, column=3, value=note)
    style_cell(ws_a.cell(row=row, column=3), border=False)
    ref[label] = f"前提条件!$B${row}"
    row += 1

# --- 教育費テーブル(子の年齢→年間教育費) ---
edu_start = 3
ws_a["E2"] = "教育費テーブル(子の年齢別・万円/年)"
ws_a["E2"].font = SECTION_FONT
ws_a.cell(row=edu_start, column=5, value="年齢")
ws_a.cell(row=edu_start, column=6, value="教育費/年")
for col in (5, 6):
    style_cell(ws_a.cell(row=edu_start, column=col), font=HEADER_FONT, fill=HEADER_FILL,
               align=Alignment(horizontal="center"))

# 公立中心+大学は私立文系を想定した目安(すべて編集可)
edu_costs = {
    0: 40, 1: 40, 2: 40,            # 保育園
    3: 15, 4: 15, 5: 15,            # 幼稚園(無償化後の実費)
    6: 35, 7: 35, 8: 35, 9: 35, 10: 35, 11: 35,   # 公立小学校(学用品・習い事込み)
    12: 55, 13: 55, 14: 55,         # 公立中学校(塾代込み)
    15: 50, 16: 50, 17: 70,         # 公立高校(17歳は受験費用込み)
    18: 190,                        # 大学入学年(私立文系: 入学金+授業料)
    19: 130, 20: 130, 21: 130,      # 大学在学中
    22: 0,
}
for i, (age, cost) in enumerate(sorted(edu_costs.items())):
    r = edu_start + 1 + i
    ws_a.cell(row=r, column=5, value=age)
    style_cell(ws_a.cell(row=r, column=5), align=Alignment(horizontal="center"))
    c = ws_a.cell(row=r, column=6, value=cost)
    style_cell(c, fill=INPUT_FILL, fmt=MONEY_FMT)
edu_end = edu_start + len(edu_costs)
EDU_TABLE = f"前提条件!$E${edu_start + 1}:$F${edu_end}"

ws_a.column_dimensions["A"].width = 30
ws_a.column_dimensions["B"].width = 12
ws_a.column_dimensions["C"].width = 36
ws_a.column_dimensions["E"].width = 8
ws_a.column_dimensions["F"].width = 12

# =====================================================================
# 2. ライフイベント表
# =====================================================================
ws_e = wb.create_sheet("ライフイベント表")
ws_e["A1"] = "ライフイベント表(サンプル: ご家庭の予定に書き換えてください)"
ws_e["A1"].font = TITLE_FONT

headers = ["年", "対象", "ライフイベント", "概算費用(万円)"]
for i, h in enumerate(headers, start=1):
    c = ws_e.cell(row=3, column=i, value=h)
    style_cell(c, font=HEADER_FONT, fill=HEADER_FILL, align=Alignment(horizontal="center"))

events = [
    (2026, "家族", "家族旅行", 30),
    (2027, "第一子/第二子", "小学校入学/幼稚園入園", 10),
    (2030, "第二子", "小学校入学", 10),
    (2032, "家族", "車の買い替え", 250),
    (2033, "第一子", "中学校入学", 15),
    (2036, "第一子/第二子", "高校入学/中学校入学", 25),
    (2039, "第一子/第二子", "大学受験・入学/高校入学", 30),
    (2040, "住まい", "リフォーム(外壁・水回り)", 300),
    (2042, "第二子", "大学受験・入学", 30),
    (2043, "家族", "車の買い替え", 250),
]
for i, (year, who, event, cost) in enumerate(events):
    r = 4 + i
    for col, v in enumerate((year, who, event, cost), start=1):
        c = ws_e.cell(row=r, column=col, value=v)
        style_cell(c, fill=INPUT_FILL,
                   fmt=MONEY_FMT if col in (1, 4) else None,
                   align=Alignment(horizontal="center") if col == 1 else None)

ws_e["A16"] = "※ 大きな出費はキャッシュフロー表の「一時支出」行にも反映してください(サンプルは反映済み)。"
ws_e["A16"].font = Font(name="Yu Gothic", size=9, color="808080")
for col, w in zip("ABCD", (8, 16, 34, 16)):
    ws_e.column_dimensions[col].width = w

# =====================================================================
# 3. キャッシュフロー表(年が横方向・20年分)
# =====================================================================
ws = wb.create_sheet("キャッシュフロー表")
ws["A1"] = "キャッシュフロー表(単位: 万円 / 前提条件シートから自動計算)"
ws["A1"].font = TITLE_FONT

# 行番号の割り当て
R_YEAR, R_ELAPSE = 3, 4
R_AGE_H, R_AGE_W, R_AGE_C1, R_AGE_C2 = 5, 6, 7, 8
R_EVENT = 9
R_INC_HDR, R_INC_H, R_INC_W, R_INC_ONE, R_INC_TOTAL = 11, 12, 13, 14, 15
R_EXP_HDR = 17
R_LIVING, R_HOUSE, R_EDU1, R_EDU2, R_INS, R_CAR, R_OTHER, R_ONE_EXP, R_EXP_TOTAL = \
    18, 19, 20, 21, 22, 23, 24, 25, 26
R_BALANCE, R_SAVINGS = 28, 29

labels = {
    R_YEAR: "年(西暦)", R_ELAPSE: "経過年数",
    R_AGE_H: "夫の年齢", R_AGE_W: "妻の年齢",
    R_AGE_C1: "第一子の年齢", R_AGE_C2: "第二子の年齢",
    R_EVENT: "ライフイベント",
    R_INC_HDR: "【収入】", R_INC_H: " 夫の収入(手取)", R_INC_W: " 妻の収入(手取)",
    R_INC_ONE: " 一時収入(退職金等)", R_INC_TOTAL: " 収入合計",
    R_EXP_HDR: "【支出】", R_LIVING: " 基本生活費", R_HOUSE: " 住居費",
    R_EDU1: " 教育費(第一子)", R_EDU2: " 教育費(第二子)",
    R_INS: " 保険料", R_CAR: " 車両費", R_OTHER: " その他支出",
    R_ONE_EXP: " 一時支出(イベント費用)", R_EXP_TOTAL: " 支出合計",
    R_BALANCE: "年間収支", R_SAVINGS: "貯蓄残高",
}
for r, label in labels.items():
    c = ws.cell(row=r, column=1, value=label)
    if r in (R_INC_HDR, R_EXP_HDR):
        style_cell(c, font=HEADER_FONT, fill=HEADER_FILL)
    elif r in (R_INC_TOTAL, R_EXP_TOTAL, R_BALANCE, R_SAVINGS):
        style_cell(c, font=SECTION_FONT, fill=TOTAL_FILL)
    else:
        style_cell(c, font=SECTION_FONT, fill=SECTION_FILL)

# キャッシュフロー表の「一時支出」「イベント」のサンプル初期値(年→値)
one_time_exp = {2026: 30, 2027: 10, 2030: 10, 2032: 250, 2033: 15,
                2036: 25, 2039: 30, 2040: 300, 2042: 30, 2043: 250}
event_labels = {2026: "家族旅行", 2027: "小学校/幼稚園", 2030: "小学校入学",
                2032: "車買替", 2033: "中学入学", 2036: "高校/中学",
                2039: "大学/高校", 2040: "リフォーム", 2042: "大学入学",
                2043: "車買替"}

for i in range(YEARS):
    col = 2 + i
    L = get_column_letter(col)
    year = START_YEAR + i

    def put(r, value, *, fmt=MONEY_FMT, fill=None, font=BASE_FONT):
        c = ws.cell(row=r, column=col, value=value)
        style_cell(c, font=font, fill=fill, fmt=fmt,
                   align=Alignment(horizontal="right"))
        return c

    put(R_YEAR, f"={ref['開始年(西暦)']}+{i}", fill=SECTION_FILL, font=SECTION_FONT)
    put(R_ELAPSE, i, fill=SECTION_FILL)
    put(R_AGE_H, f"={ref['夫の現在年齢']}+{i}")
    put(R_AGE_W, f"={ref['妻の現在年齢']}+{i}")
    put(R_AGE_C1, f"=IF({ref['第一子の現在年齢']}+{i}<0,\"\",{ref['第一子の現在年齢']}+{i})")
    put(R_AGE_C2, f"=IF({ref['第二子の現在年齢']}+{i}<0,\"\",{ref['第二子の現在年齢']}+{i})")

    ev = ws.cell(row=R_EVENT, column=col, value=event_labels.get(year, ""))
    style_cell(ev, fill=INPUT_FILL, align=Alignment(horizontal="center", wrap_text=True))
    ev.font = Font(name="Yu Gothic", size=8)

    # 収入
    put(R_INC_H,
        f"=IF({L}{R_AGE_H}<{ref['夫の退職年齢']},"
        f"ROUND({ref['夫の手取り年収(万円)']}*(1+{ref['夫の昇給率(年)']})^{L}{R_ELAPSE},0),"
        f"IF({L}{R_AGE_H}<65,{ref['退職後の年収・65歳まで(万円)']},0))")
    put(R_INC_W,
        f"=IF({L}{R_AGE_W}<{ref['夫の退職年齢']},"
        f"ROUND({ref['妻の手取り年収(万円)']}*(1+{ref['妻の昇給率(年)']})^{L}{R_ELAPSE},0),0)")
    put(R_INC_ONE, f"=IF({L}{R_AGE_H}={ref['夫の退職年齢']},{ref['退職金・手取り(万円)']},0)")
    put(R_INC_TOTAL, f"=SUM({L}{R_INC_H}:{L}{R_INC_ONE})", fill=TOTAL_FILL, font=SECTION_FONT)

    # 支出
    put(R_LIVING, f"=ROUND({ref['基本生活費(万円/年)']}*(1+{ref['物価上昇率(年)']})^{L}{R_ELAPSE},0)")
    put(R_HOUSE, f"={ref['住居費(万円/年)']}")
    put(R_EDU1, f"=IFERROR(VLOOKUP({L}{R_AGE_C1},{EDU_TABLE},2,FALSE),0)")
    put(R_EDU2, f"=IFERROR(VLOOKUP({L}{R_AGE_C2},{EDU_TABLE},2,FALSE),0)")
    put(R_INS, f"={ref['保険料(万円/年)']}")
    put(R_CAR, f"={ref['車両費(万円/年)']}")
    put(R_OTHER, f"=ROUND({ref['その他支出(万円/年)']}*(1+{ref['物価上昇率(年)']})^{L}{R_ELAPSE},0)")
    put(R_ONE_EXP, one_time_exp.get(year, 0), fill=INPUT_FILL)
    put(R_EXP_TOTAL, f"=SUM({L}{R_LIVING}:{L}{R_ONE_EXP})", fill=TOTAL_FILL, font=SECTION_FONT)

    # 収支・残高
    put(R_BALANCE, f"={L}{R_INC_TOTAL}-{L}{R_EXP_TOTAL}", fill=TOTAL_FILL, font=SECTION_FONT)
    if i == 0:
        savings = (f"=ROUND({ref['現在の貯蓄残高(万円)']}*(1+{ref['運用利回り(年)']}),0)"
                   f"+{L}{R_BALANCE}")
    else:
        prev = get_column_letter(col - 1)
        savings = f"=ROUND({prev}{R_SAVINGS}*(1+{ref['運用利回り(年)']}),0)+{L}{R_BALANCE}"
    put(R_SAVINGS, savings, fill=TOTAL_FILL, font=SECTION_FONT)

# マイナスの年間収支・貯蓄残高を赤字表示
red_font = Font(name="Yu Gothic", size=10, bold=True, color="C00000")
last_col = get_column_letter(1 + YEARS)
for r in (R_BALANCE, R_SAVINGS):
    ws.conditional_formatting.add(
        f"B{r}:{last_col}{r}",
        CellIsRule(operator="lessThan", formula=["0"], font=red_font))

ws.column_dimensions["A"].width = 24
for i in range(YEARS):
    ws.column_dimensions[get_column_letter(2 + i)].width = 9
ws.row_dimensions[R_EVENT].height = 28
ws.freeze_panes = "B3"

# =====================================================================
# 4. グラフシート
# =====================================================================
ws_g = wb.create_sheet("グラフ")
ws_g["A1"] = "貯蓄残高の推移と年間収支"
ws_g["A1"].font = TITLE_FONT

years_ref = Reference(ws, min_col=2, max_col=1 + YEARS, min_row=R_YEAR)

line = LineChart()
line.title = "貯蓄残高の推移(万円)"
line.height, line.width = 9, 28
line.add_data(Reference(ws, min_col=1, max_col=1 + YEARS, min_row=R_SAVINGS), from_rows=True, titles_from_data=True)
line.set_categories(years_ref)
line.y_axis.title = "万円"
ws_g.add_chart(line, "A3")

bar = BarChart()
bar.title = "年間収支(万円)"
bar.height, bar.width = 9, 28
bar.add_data(Reference(ws, min_col=1, max_col=1 + YEARS, min_row=R_BALANCE), from_rows=True, titles_from_data=True)
bar.set_categories(years_ref)
bar.y_axis.title = "万円"
ws_g.add_chart(bar, "A22")

# =====================================================================
out = sys.argv[1] if len(sys.argv) > 1 else "lifeplan_20years.xlsx"
wb.save(out)
print(f"saved: {out}")
