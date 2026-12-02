"""Build GrowthCurve.xlsx: level EXP curve, pacing vs. milestones, stat growth and same-level TTK.

Every number below the input block is an Excel formula, so changing a, b, c, d, battles/day or
growth rates re-plans the whole curve. Usage: python build_growth.py GrowthCurve.xlsx
"""
import sys

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

out = sys.argv[1]
F = "Arial"
BLUE = Font(name=F, color="0000FF")
BOLD = Font(name=F, bold=True)
TITLE = Font(name=F, bold=True, size=14)
HDR = PatternFill("solid", fgColor="D9E1F2")
KEY = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="999999")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
MAXL = 50

wb = Workbook()
ws = wb.active
ws.title = "成長曲線"
for col, w in zip("ABCDEFGHIJKLMNO", [8, 12, 12, 12, 13, 11, 10, 10, 10, 10, 11, 11, 4, 22, 12]):
    ws.column_dimensions[col].width = w

ws["A1"] = "等級成長曲線與節奏規劃（休閒 PvP 範例）"
ws["A1"].font = TITLE
ws["A2"] = "藍字是可調參數（右側）；表內全部是公式。目標：前期快、後期慢，並讓同等級對戰的擊殺次數（TTK）維持穩定。"

# ---------------- inputs (N/O)
inputs = [
    ("升級所需 EXP：a", 22, "need(L) = a × L^b"),
    ("升級所需 EXP：b", 2.55, ""),
    ("每場 EXP：c", 100, "exp(L) = c × L^d"),
    ("每場 EXP：d", 1.0, ""),
    ("每日場數", 30, ""),
    ("1 級 HP", 1000, ""),
    ("1 級 ATK", 100, ""),
    ("1 級 DEF", 50, ""),
    ("HP 每級成長率", 0.06, ""),
    ("ATK 每級成長率", 0.06, "和 HP 相同時 TTK 不變"),
    ("DEF 每級成長率", 0.06, ""),
]
ws["N3"] = "參數"
ws["N3"].font = BOLD
cell = {}
for i, (k, v, note) in enumerate(inputs):
    r = 4 + i
    ws.cell(row=r, column=14, value=k)
    c = ws.cell(row=r, column=15, value=v)
    c.font = BLUE
    c.fill = KEY
    c.border = BOX
    if isinstance(v, float) and v < 1:
        c.number_format = "0.0%"
    cell[k] = f"$O${r}"
    if note:
        ws.cell(row=r, column=16, value=note).font = Font(name=F, italic=True, color="808080")
A, B, C, D = cell["升級所需 EXP：a"], cell["升級所需 EXP：b"], cell["每場 EXP：c"], cell["每場 EXP：d"]
PER_DAY = cell["每日場數"]

# ---------------- milestones
ws["N17"] = "節奏目標"
ws["N17"].font = BOLD
for j, h in enumerate(["等級", "目標天數", "模型天數", "差異", "判定"]):
    c = ws.cell(row=18, column=14 + j, value=h)
    c.font = BOLD
    c.fill = HDR
ws.column_dimensions["P"].width = 10
ws.column_dimensions["Q"].width = 10
ws.column_dimensions["R"].width = 12
milestones = [(10, 1), (25, 10), (40, 30), (50, 60)]
for i, (lv, day) in enumerate(milestones):
    r = 19 + i
    ws.cell(row=r, column=14, value=lv).font = BLUE
    ws.cell(row=r, column=15, value=day).font = BLUE
    ws.cell(row=r, column=16, value=f"=INDEX($F$6:$F${5 + MAXL},MATCH(N{r},$A$6:$A${5 + MAXL},0))").number_format = "0.0"
    ws.cell(row=r, column=17, value=f"=P{r}/O{r}-1").number_format = "+0%;-0%"
    ws.cell(row=r, column=18, value=f'=IF(ABS(Q{r})<=0.2,"OK","需調整")')
ws["N24"] = "容許差異 ±20%；「模型天數」= 達到該等級時的累積場數 ÷ 每日場數。"
ws["N24"].font = Font(name=F, italic=True, color="808080")

# ---------------- table
heads = ["等級", "升下一級 EXP", "每場 EXP", "升級場數", "累積場數（到達）", "到達天數",
         "HP", "ATK", "DEF", "單擊傷害", "擊殺同級次數", "戰力"]
for j, h in enumerate(heads):
    c = ws.cell(row=5, column=1 + j, value=h)
    c.font = BOLD
    c.fill = HDR
    c.border = BOX
    c.alignment = Alignment(horizontal="center", wrap_text=True)
ws.row_dimensions[5].height = 30
for L in range(1, MAXL + 1):
    r = 5 + L
    ws.cell(row=r, column=1, value=L)
    if L < MAXL:
        ws.cell(row=r, column=2, value=f"=ROUND({A}*A{r}^{B},0)").number_format = "#,##0"
        ws.cell(row=r, column=3, value=f"=ROUND({C}*A{r}^{D},0)").number_format = "#,##0"
        ws.cell(row=r, column=4, value=f"=B{r}/C{r}").number_format = "0.0"
    ws.cell(row=r, column=5, value=0 if L == 1 else f"=E{r - 1}+D{r - 1}").number_format = "#,##0"
    ws.cell(row=r, column=6, value=f"=E{r}/{PER_DAY}").number_format = "0.0"
    ws.cell(row=r, column=7, value=f"=ROUND({cell['1 級 HP']}*(1+{cell['HP 每級成長率']})^(A{r}-1),0)").number_format = "#,##0"
    ws.cell(row=r, column=8, value=f"=ROUND({cell['1 級 ATK']}*(1+{cell['ATK 每級成長率']})^(A{r}-1),0)").number_format = "#,##0"
    ws.cell(row=r, column=9, value=f"=ROUND({cell['1 級 DEF']}*(1+{cell['DEF 每級成長率']})^(A{r}-1),0)").number_format = "#,##0"
    ws.cell(row=r, column=10, value=f"=H{r}^2/(H{r}+I{r})").number_format = "0.0"
    ws.cell(row=r, column=11, value=f"=G{r}/J{r}").number_format = "0.00"
    ws.cell(row=r, column=12, value=f"=ROUND(G{r}*0.2+H{r}*2+I{r}*1.5,0)").number_format = "#,##0"
last = 5 + MAXL
ws.freeze_panes = "B6"
ws.cell(row=last + 2, column=1, value="公式說明").font = BOLD
notes = [
    "升級場數 = 升下一級 EXP ÷ 每場 EXP，約與 L^(b−d) 成正比；b − d 越大，後期越慢。",
    "單擊傷害 = ATK² ÷ (ATK + DEF)；ATK、DEF 等比例成長時，傷害與 ATK 等比例成長。",
    "擊殺同級次數 = HP ÷ 單擊傷害；HP 與 ATK 成長率相同時固定不變，戰鬥長度不會隨等級失控。",
    "戰力 = HP × 0.2 + ATK × 2 + DEF × 1.5（展示用權重，實務上應以對戰勝率回歸校正）。",
]
for i, t in enumerate(notes):
    ws.cell(row=last + 3 + i, column=1, value=t)

ch = LineChart()
ch.title = "到達天數（等級）"
ch.y_axis.title = "天"
ch.x_axis.title = "等級"
ch.add_data(Reference(ws, min_col=6, min_row=5, max_row=last), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=6, max_row=last))
ch.height, ch.width = 7.5, 15
ch.roundedCorners = False
ch.legend = None
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.title.overlay = False
ws.add_chart(ch, "N27")

wb.save(out)
print("saved", out)
