"""Build JadeDragon_RTP.xlsx: a formula-only Excel version of the Jade Dragon theoretical RTP.

All results are Excel formulas driven by the input cells (paytable, strips, free-game settings),
so changing an input recalculates RTP. Reference values come from slot-math theory.py (exact).
Usage: python build_workbook.py ../../slot-math/config/game_v1.yaml JadeDragon_RTP.xlsx
"""
import sys
import yaml
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as COL
from openpyxl.worksheet.datavalidation import DataValidation

cfg = yaml.safe_load(open(sys.argv[1], encoding="utf-8"))
out = sys.argv[2]

F = "Arial"
BLUE = Font(name=F, color="0000FF")
BLACK = Font(name=F)
BOLD = Font(name=F, bold=True)
GREEN = Font(name=F, color="008000")
TITLE = Font(name=F, bold=True, size=14)
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
KEY_FILL = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="999999")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()


def hdr(ws, row, values, col=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col + i, value=v)
        c.font = BOLD
        c.fill = HDR_FILL
        c.border = BOX
        c.alignment = Alignment(horizontal="center")


def widths(ws, w):
    for i, x in enumerate(w, start=1):
        ws.column_dimensions[COL(i)].width = x


# ---------------------------------------------------------------- 說明
ws = wb.active
ws.title = "說明"
widths(ws, [4, 100])
lines = [
    ("Jade Dragon 理論 RTP 計算表（Excel 公式版）", TITLE),
    ("", None),
    ("用途：用 Excel 公式從賠率表與輪帶直接算出理論 RTP，並拆分主遊戲線獎、Scatter、免費遊戲貢獻。", BLACK),
    ("結果與 Python 有理數精確解（slot-math/theory.py）及 C++ 窮舉 13,798,512 種停輪組合的結果比對，見「RTP總表」。", BLACK),
    ("", None),
    ("顏色規則：藍字 = 可以修改的輸入；黑字 = 公式；綠字 = 引用其他工作表；黃底 = 關鍵結果。", BOLD),
    ("可修改：「參數」的賠率表、Scatter 賠率、免費遊戲設定；「輪帶」的符號（只能填 W、S、H1–H3、L1–L4）。", BLACK),
    ("", None),
    ("工作表", BOLD),
    ("參數：賠率表（線注倍數）、Scatter 賠率（總押注倍數）、免費遊戲次數、再觸發、倍數。", BLACK),
    ("輪帶：5 軸輪帶，長度 26／27／28／27／26。", BLACK),
    ("符號機率：每軸各符號出現次數（COUNTIF）與機率；q = 該符號或 Wild 的機率。", BLACK),
    ("線獎計算：列舉「前導 Wild 數 j、第一個非 Wild 符號 s、連線長度 m」的所有情況，每一列的機率是 5 個軸的因子相乘。", BLACK),
    ("        所有列機率加總必須 = 1（檢查格），線獎期望值 = Σ 機率 × 賠率。", BLACK),
    ("Scatter：逐軸遞推（Poisson-binomial）算出畫面上 0–5 個 S 的機率。", BLACK),
    ("RTP總表：主遊戲線獎 + Scatter + 免費遊戲 = 總 RTP；觸發率、平均免費局數、與精確值的差。", BLACK),
    ("參數掃描／模擬結果：由 VBA 巨集（vba/JadeDragon.bas）寫入。", BLACK),
    ("", None),
    ("計算方法（重點）", BOLD),
    ("1. 期望值線性：20 條線的總期望 = 20 × 單一條線的期望，所以線獎 RTP = 單線期望賠率（線注倍數）÷ 1。", BLACK),
    ("2. 單線上每軸的符號只看該軸停輪位置，5 軸互相獨立，所以一條線的機率 = 5 個軸的機率相乘。", BLACK),
    ("3. 線獎取大規則：賠付 = MAX(前導 Wild 連線賠率, 替代後符號連線賠率)。", BLACK),
    ("4. 輪帶上 S 至少間隔 3 格，每軸畫面最多 1 個 S，所以每軸出現 S 的機率 = 3 × S 個數 ÷ 輪帶長度。", BLACK),
    ("   ⚠ 如果修改輪帶讓兩個 S 距離小於 3 格，這個假設失效，Scatter 公式會算錯（「Scatter」表有提醒）。", BLACK),
    ("5. 可再觸發免費遊戲：平均局數 T = A ÷ (1 − p × R)，需 p × R < 1；免費遊戲 RTP = p × T × 倍數 × (線獎 + Scatter)。", BLACK),
    ("", None),
    ("VBA 巨集：vba/JadeDragon.bas（Alt+F11 → 檔案 → 匯入檔案，存成 .xlsm）。", BOLD),
    ("SweepPay：掃描某個賠率從起值到終值，記錄每個值的 RTP 與拆分。", BLACK),
    ("SolveTargetRTP：用 Goal Seek 找出讓 RTP 等於目標值的賠率，再四捨五入成整數並回報實際 RTP。", BLACK),
    ("MonteCarlo：用工作表上的輪帶與賠率模擬 N 局（含免費遊戲與再觸發），輸出 RTP、標準差、95% 信賴區間與 z 值。", BLACK),
]
for i, (t, f) in enumerate(lines, start=1):
    c = ws.cell(row=i, column=2, value=t)
    if f:
        c.font = f

# ---------------------------------------------------------------- 參數
P = wb.create_sheet("參數")
widths(P, [16, 10, 10, 10, 4, 34, 12])
P["A1"] = "賠率表（線注倍數）"
P["A1"].font = BOLD
hdr(P, 2, ["符號", "3 連", "4 連", "5 連"])
pay_syms = ["W", "H1", "H2", "H3", "L1", "L2", "L3", "L4"]
for i, s in enumerate(pay_syms):
    r = 3 + i
    P.cell(row=r, column=1, value=s).font = BOLD
    for k in (3, 4, 5):
        c = P.cell(row=r, column=k - 1, value=cfg["paytable"][s][k])
        c.font = BLUE
        c.border = BOX
# rows 3..10
P["A12"] = "Scatter 賠率（總押注倍數）"
P["A12"].font = BOLD
hdr(P, 13, ["S 個數", "3 個", "4 個", "5 個"])
P["A14"] = "S"
P["A14"].font = BOLD
for k in (3, 4, 5):
    c = P.cell(row=14, column=k - 1, value=cfg["scatter_pay"][k])
    c.font = BLUE
    c.border = BOX

P["F2"] = "其他設定"
P["F2"].font = BOLD
other = [
    ("線數", cfg["lines_count"], "總押注 = 線數 × 線注；RTP 以總押注為分母"),
    ("觸發免費遊戲的 S 個數", cfg["free_spins"]["trigger_min_scatter"], ""),
    ("免費遊戲次數 A", cfg["free_spins"]["award"], ""),
    ("再觸發加送次數 R", cfg["free_spins"]["retrigger_award"], ""),
    ("免費遊戲獎金倍數", cfg["free_spins"]["multiplier"], "線獎與 Scatter 都乘這個倍數"),
]
for i, (k, v, note) in enumerate(other):
    r = 3 + i
    P.cell(row=r, column=6, value=k)
    c = P.cell(row=r, column=7, value=v)
    c.font = BLUE
    c.border = BOX
    if note:
        c.comment = Comment(note, "model")
# G3 lines, G4 trigger, G5 A, G6 R, G7 mult
widths_extra = {"I": 8, "J": 7, "K": 7, "L": 7, "M": 7, "N": 7}
for k, v in widths_extra.items():
    P.column_dimensions[k].width = v
P["I1"] = "線型（每軸取第幾列，0 = 上）"
P["I1"].font = BOLD
hdr(P, 2, ["線", "軸 1", "軸 2", "軸 3", "軸 4", "軸 5"], col=9)
for i, ln in enumerate(cfg["lines"]):
    P.cell(row=3 + i, column=9, value=i + 1).font = BOLD
    for k, rr in enumerate(ln):
        c = P.cell(row=3 + i, column=10 + k, value=rr)
        c.font = BLUE
        c.alignment = Alignment(horizontal="center")
P["I24"] = "理論 RTP 不需要線型（期望值線性）；VBA 模擬需要。"
P["I24"].font = Font(name=F, italic=True)
P["F10"] = "藍字都可以改；改完其他表會自動重算。"
P["F10"].font = Font(name=F, italic=True)
P["F11"] = "原始數值來源：slot-math/config/game_v1.yaml（model_version 1.0.0）"
P["F11"].font = Font(name=F, italic=True)

# ---------------------------------------------------------------- 輪帶
S = wb.create_sheet("輪帶")
widths(S, [8, 9, 9, 9, 9, 9])
hdr(S, 1, ["位置", "軸 1", "軸 2", "軸 3", "軸 4", "軸 5"])
dv = DataValidation(type="list", formula1='"W,S,H1,H2,H3,L1,L2,L3,L4"', allow_blank=True)
S.add_data_validation(dv)
MAXLEN = 32
for i in range(MAXLEN):
    S.cell(row=2 + i, column=1, value=i).font = Font(name=F, color="808080")
for r, strip in enumerate(cfg["strips"]):
    for i, sym in enumerate(strip):
        c = S.cell(row=2 + i, column=2 + r, value=sym)
        c.font = BLUE
        c.alignment = Alignment(horizontal="center")
    dv.add(f"{COL(2 + r)}2:{COL(2 + r)}{1 + MAXLEN}")
S.cell(row=MAXLEN + 3, column=1, value="長度").font = BOLD
for r in range(5):
    cl = COL(2 + r)
    S.cell(row=MAXLEN + 3, column=2 + r, value=f"=COUNTA({cl}2:{cl}{1 + MAXLEN})").font = BLACK
STRIP_LEN_ROW = MAXLEN + 3  # row 35
S.cell(row=MAXLEN + 5, column=1, value="最多 32 格；空白格不算。可用下拉選單修改符號。").font = Font(name=F, italic=True)

# ---------------------------------------------------------------- 符號機率
Q = wb.create_sheet("符號機率")
widths(Q, [12, 10, 10, 10, 10, 10, 3, 12, 10, 10, 10, 10, 10])
Q["A1"] = "各軸符號個數"
Q["A1"].font = BOLD
hdr(Q, 2, ["符號", "軸 1", "軸 2", "軸 3", "軸 4", "軸 5"])
all_syms = ["W", "S", "H1", "H2", "H3", "L1", "L2", "L3", "L4"]
for i, s in enumerate(all_syms):
    r = 3 + i
    Q.cell(row=r, column=1, value=s).font = BOLD
    for k in range(5):
        cl = COL(2 + k)
        Q.cell(row=r, column=2 + k, value=f"=COUNTIF(輪帶!{cl}$2:{cl}${1 + MAXLEN},$A{r})").font = GREEN
Q.cell(row=12, column=1, value="合計").font = BOLD
for k in range(5):
    cl = COL(2 + k)
    Q.cell(row=12, column=2 + k, value=f"=SUM({cl}3:{cl}11)")
Q.cell(row=13, column=1, value="輪帶長度").font = BOLD
for k in range(5):
    Q.cell(row=13, column=2 + k, value=f"=輪帶!{COL(2 + k)}{STRIP_LEN_ROW}").font = GREEN
Q.cell(row=14, column=1, value="檢查").font = BOLD
for k in range(5):
    cl = COL(2 + k)
    Q.cell(row=14, column=2 + k, value=f'=IF({cl}12={cl}13,"OK","有非法符號")')

# probabilities p_r(s) at H..M, rows 3..11
Q["H1"] = "每軸機率 p（單一位置）"
Q["H1"].font = BOLD
hdr(Q, 2, ["符號", "軸 1", "軸 2", "軸 3", "軸 4", "軸 5"], col=8)
for i, s in enumerate(all_syms):
    r = 3 + i
    Q.cell(row=r, column=8, value=s).font = BOLD
    for k in range(5):
        src = f"{COL(2 + k)}{r}"
        c = Q.cell(row=r, column=9 + k, value=f"={src}/{COL(2 + k)}$13")
        c.number_format = "0.0000"
Q["H13"] = "q = p(s) + p(W)：該位置算作 s 的機率（線獎）"
Q["H13"].font = Font(name=F, italic=True)
PROB_RANGE = "符號機率!$I$3:$M$11"
SYM_RANGE = "符號機率!$H$3:$H$11"

# ---------------------------------------------------------------- 線獎計算
L = wb.create_sheet("線獎計算")
widths(L, [6, 8, 8, 10, 10, 10, 10, 10, 14, 10, 10, 10, 14])
L["A1"] = "單一條線的所有情況：前導 Wild 數 j → 第一個非 Wild 符號 s → 連線長度 m"
L["A1"].font = BOLD
L["A2"] = ("因子規則（軸 r）：r ≤ j → p(W)；r = j+1 → p(s)；j+1 < r ≤ m → q(s)；"
           "r = m+1 → 1 − q(s)（連線在此中斷）；其餘 → 1。s = S 時 m = j+1 且後面不限制。")
L["A2"].font = Font(name=F, italic=True)
hdr(L, 4, ["j", "s", "m", "軸 1", "軸 2", "軸 3", "軸 4", "軸 5", "機率", "Wild 賠率", "符號賠率", "線獎", "機率 × 線獎"])

rows = []
line_syms = ["H1", "H2", "H3", "L1", "L2", "L3", "L4"]
for j in range(5):
    for s in line_syms:
        for m in range(j + 1, 6):
            rows.append((j, s, m))
    rows.append((j, "S", j + 1))
rows.append((5, "-", 5))
first = 5
for idx, (j, s, m) in enumerate(rows):
    r = first + idx
    L.cell(row=r, column=1, value=j)
    L.cell(row=r, column=2, value=s)
    L.cell(row=r, column=3, value=m)
    for k in range(1, 6):
        reel_col = COL(8 + k)  # I..M in 符號機率 (reel k)
        pW = f"符號機率!${reel_col}$3"
        ps = f'IF($B{r}="-",0,INDEX({PROB_RANGE},MATCH($B{r},{SYM_RANGE},0),{k}))'
        q = f"({ps}+{pW})"
        f = (f"=IF({k}<=$A{r},{pW},IF({k}=$A{r}+1,{ps},IF({k}<=$C{r},{q},"
             f'IF(AND({k}=$C{r}+1,$B{r}<>"S"),1-{q},1))))')
        c = L.cell(row=r, column=3 + k, value=f)
        c.number_format = "0.0000"
    L.cell(row=r, column=9, value=f"=PRODUCT(D{r}:H{r})").number_format = "0.000000000"
    L.cell(row=r, column=10, value=f"=IF($A{r}>=3,INDEX(參數!$B$3:$D$3,$A{r}-2),0)")
    L.cell(row=r, column=11,
           value=f'=IF(OR($B{r}="S",$B{r}="-",$C{r}<3),0,INDEX(參數!$B$3:$D$10,MATCH($B{r},參數!$A$3:$A$10,0),$C{r}-2))')
    L.cell(row=r, column=12, value=f"=MAX(J{r},K{r})")
    L.cell(row=r, column=13, value=f"=I{r}*L{r}").number_format = "0.000000000"
last = first + len(rows) - 1
L.cell(row=last + 2, column=8, value="機率合計（必須 = 1）").font = BOLD
c = L.cell(row=last + 2, column=9, value=f"=SUM(I{first}:I{last})")
c.number_format = "0.000000000"
L.cell(row=last + 2, column=10, value=f'=IF(ABS(I{last + 2}-1)<1E-12,"OK","錯誤")').font = BOLD
L.cell(row=last + 3, column=8, value="單線期望賠率（線注倍數）").font = BOLD
c = L.cell(row=last + 3, column=13, value=f"=SUM(M{first}:M{last})")
c.number_format = "0.000000000"
c.fill = KEY_FILL
LINE_E = f"線獎計算!$M${last + 3}"
PSUM_CHECK = f"線獎計算!$J${last + 2}"
L.freeze_panes = "D5"

# per-symbol contribution (for the summary)
L.cell(row=last + 5, column=8, value="各符號線獎貢獻（佔總押注）").font = BOLD
hdr(L, last + 6, ["符號", "貢獻"], col=8)
contrib_rows = {}
for i, s in enumerate(pay_syms):
    r = last + 7 + i
    L.cell(row=r, column=8, value=s).font = BOLD
    if s == "W":
        f = f'=SUMPRODUCT((J{first}:J{last}>=K{first}:K{last})*(J{first}:J{last}>0)*I{first}:I{last}*J{first}:J{last})'
    else:
        f = f'=SUMPRODUCT((B{first}:B{last}="{s}")*(K{first}:K{last}>J{first}:J{last})*I{first}:I{last}*K{first}:K{last})'
    c = L.cell(row=r, column=9, value=f)
    c.number_format = "0.000%"
    contrib_rows[s] = r
r_tot = last + 7 + len(pay_syms)
L.cell(row=r_tot, column=8, value="合計").font = BOLD
L.cell(row=r_tot, column=9, value=f"=SUM(I{last + 7}:I{r_tot - 1})").number_format = "0.000%"
L.cell(row=r_tot + 1, column=8, value="Wild 列：Wild 賠率 ≥ 符號賠率時算 Wild（同分算 Wild，與 theory.py 一致）").font = Font(name=F, italic=True)

# ---------------------------------------------------------------- Scatter
C = wb.create_sheet("Scatter")
widths(C, [24, 11, 11, 11, 11, 11, 11, 4, 14, 12, 14])
C["A1"] = "畫面上 S 個數的分布（逐軸遞推）"
C["A1"].font = BOLD
C["A2"] = "每軸出現 S 的機率 = 3 × S 個數 ÷ 輪帶長度（前提：輪帶上 S 間隔 ≥ 3 格，每軸畫面最多 1 個 S）"
C["A2"].font = Font(name=F, italic=True)
hdr(C, 4, ["", "軸 1", "軸 2", "軸 3", "軸 4", "軸 5"])
C["A5"] = "S 個數"
C["A6"] = "輪帶長度"
C["A7"] = "每軸出現 S 的機率"
for k in range(5):
    cl = COL(2 + k)
    C.cell(row=5, column=2 + k, value=f"=符號機率!{cl}4").font = GREEN
    C.cell(row=6, column=2 + k, value=f"=符號機率!{cl}13").font = GREEN
    c = C.cell(row=7, column=2 + k, value=f"=MIN(1,3*{cl}5/{cl}6)")
    c.number_format = "0.0000"
C["A9"] = "遞推：P(r, k) = P(r−1, k)(1 − p_r) + P(r−1, k−1) p_r"
C["A9"].font = Font(name=F, italic=True)
hdr(C, 10, ["S 個數 k", "起始", "軸 1 後", "軸 2 後", "軸 3 後", "軸 4 後", "軸 5 後"])
for kk in range(6):
    r = 11 + kk
    C.cell(row=r, column=1, value=kk).font = BOLD
    C.cell(row=r, column=2, value=1 if kk == 0 else 0)
    for step in range(1, 6):
        col = 2 + step
        prev = COL(col - 1)
        pr = f"{COL(1 + step)}$7"
        if kk == 0:
            f = f"={prev}{r}*(1-{pr})"
        else:
            f = f"={prev}{r}*(1-{pr})+{prev}{r - 1}*{pr}"
        c = C.cell(row=r, column=col, value=f)
        c.number_format = "0.000000"
C["A18"] = "合計（必須 = 1）"
C["A18"].font = BOLD
C["G18"] = "=SUM(G11:G16)"
C["G18"].number_format = "0.000000"
hdr(C, 4, ["S 個數", "機率", "賠率", "機率 × 賠率"], col=9)
for kk in range(6):
    r = 5 + kk
    C.cell(row=r, column=9, value=kk).font = BOLD
    C.cell(row=r, column=10, value=f"=G{11 + kk}").number_format = "0.000000"
    pay = f"=IF(I{r}>=3,INDEX(參數!$B$14:$D$14,I{r}-2),0)"
    C.cell(row=r, column=11, value=pay).font = GREEN
    C.cell(row=r, column=12, value=f"=J{r}*K{r}").number_format = "0.000000"
C.column_dimensions["L"].width = 14
C["I12"] = "Scatter RTP"
C["I12"].font = BOLD
C["L12"] = "=SUM(L5:L10)"
C["L12"].number_format = "0.0000%"
C["L12"].fill = KEY_FILL
C["I13"] = "觸發機率 p"
C["I13"].font = BOLD
C["L13"] = "=SUMPRODUCT((I5:I10>=參數!G4)*J5:J10)"
C["L13"].number_format = "0.000000"
C["L13"].fill = KEY_FILL
C["I14"] = "約每幾局觸發一次"
C["L14"] = "=1/L13"
C["L14"].number_format = "0.0"

# ---------------------------------------------------------------- RTP總表
R = wb.create_sheet("RTP總表")
widths(R, [34, 16, 16, 16, 44])
R["A1"] = "Jade Dragon 理論 RTP 總表"
R["A1"].font = TITLE
hdr(R, 3, ["項目", "Excel 公式結果", "精確值（Python）", "差", "說明"])
ref = {
    "line": 0.6178915523644868, "scatter": 0.049873203719357564, "fs": 0.2987414088505433,
    "rtp": 0.9665061649343877, "p": 0.018279797125950972, "T": 12.236876131367985,
    "sess": 16.34270921018232,
}
items = [
    ("主遊戲線獎 RTP", f"={LINE_E}", ref["line"], "單線期望賠率；20 條線 ÷ 20 線注總押注後相同", "0.0000%"),
    ("主遊戲 Scatter RTP", "=Scatter!L12", ref["scatter"], "", "0.0000%"),
    ("觸發機率 p", "=Scatter!L13", ref["p"], "S ≥ 觸發個數", "0.000000"),
    ("每次觸發平均免費局數 T", "=參數!G5/(1-B6*參數!G6)", ref["T"], "T = A ÷ (1 − p × R)", "0.0000"),
    ("每局免費遊戲 RTP", "=參數!G7*(B4+B5)", None, "倍數 × (線獎 + Scatter)", "0.0000%"),
    ("一次免費遊戲平均總獎金（倍押注）", "=B7*B8", ref["sess"], "T × 每局免費遊戲 RTP", "0.0000"),
    ("免費遊戲 RTP 貢獻", "=B6*B9", ref["fs"], "p × 一次免費遊戲平均總獎金", "0.0000%"),
    ("總 RTP", "=B4+B5+B10", ref["rtp"], "主遊戲線獎 + Scatter + 免費遊戲", "0.0000%"),
]
for i, (name, f, refv, note, fmt) in enumerate(items):
    r = 4 + i
    R.cell(row=r, column=1, value=name).font = BOLD
    c = R.cell(row=r, column=2, value=f)
    c.number_format = fmt
    if refv is not None:
        c2 = R.cell(row=r, column=3, value=refv)
        c2.number_format = fmt
        c2.font = BLUE
        R.cell(row=r, column=4, value=f"=B{r}-C{r}").number_format = "0.0E+00"
    R.cell(row=r, column=5, value=note)
R["B11"].fill = KEY_FILL
R["B11"].font = Font(name=F, bold=True)
R["C4"].comment = Comment("來源：slot-math/slotmath/theory.py 有理數精確解，"
                          "與 C++ 窮舉 13,798,512 種停輪組合精確相等（reports/v1.0.0/report.md）。"
                          "改了參數後，這欄就不再適用。", "model")
R["A13"] = "貢獻佔比"
R["A13"].font = BOLD
hdr(R, 14, ["項目", "RTP", "佔比"])
for i, (name, ref_cell) in enumerate([("主遊戲線獎", "B4"), ("主遊戲 Scatter", "B5"), ("免費遊戲", "B10")]):
    r = 15 + i
    R.cell(row=r, column=1, value=name)
    R.cell(row=r, column=2, value=f"={ref_cell}").number_format = "0.00%"
    R.cell(row=r, column=3, value=f"=B{r}/$B$11").number_format = "0.0%"
R["A19"] = "檢查"
R["A19"].font = BOLD
R["A20"] = "線獎機率合計 = 1"
R["B20"] = f"={PSUM_CHECK}"
R["A21"] = "Scatter 機率合計 = 1"
R["B21"] = '=IF(ABS(Scatter!G18-1)<1E-12,"OK","錯誤")'
R["A22"] = "再觸發收斂（p × R < 1）"
R["B22"] = '=IF(B6*參數!G6<1,"OK","發散：平均局數無限大")'
R["A23"] = "輪帶符號合法"
R["B23"] = '=IF(COUNTIF(符號機率!B14:F14,"OK")=5,"OK","有非法符號")'
R["A25"] = "目標 RTP 反推（所有賠率等比例縮放）"
R["A25"].font = BOLD
R["A26"] = "目標 RTP"
R["B26"] = 0.95
R["B26"].font = BLUE
R["B26"].number_format = "0.00%"
R["A27"] = "需要的縮放係數"
R["B27"] = "=B26/B11"
R["B27"].number_format = "0.0000"
R["E27"] = "RTP 對所有賠率是線性的：全部 × k，RTP 也 × k。實務上賠率要取整，所以改用 VBA SolveTargetRTP 或調輪帶。"

# ---------------------------------------------------------------- 參數掃描 / 模擬結果 (filled by VBA)
W = wb.create_sheet("參數掃描")
widths(W, [22, 12, 12, 12, 12, 12, 12])
W["A1"] = "參數掃描（VBA：SweepPay）"
W["A1"].font = BOLD
W["A3"] = "符號"
W["B3"] = "L4"
W["A4"] = "連線數（3/4/5）"
W["B4"] = 3
W["A5"] = "起值"
W["B5"] = 1
W["A6"] = "終值"
W["B6"] = 6
W["A7"] = "間隔"
W["B7"] = 1
W["A8"] = "目標 RTP（SolveTargetRTP）"
W["B8"] = 0.95
W["B8"].number_format = "0.00%"
for r in range(3, 9):
    W[f"B{r}"].font = BLUE
    W[f"B{r}"].fill = KEY_FILL
hdr(W, 10, ["賠率", "總 RTP", "線獎", "Scatter", "免費遊戲", "與原值差"])
W["A9"] = "結果（巨集執行後寫入第 11 列起）"
W["A9"].font = Font(name=F, italic=True)

M = wb.create_sheet("模擬結果")
widths(M, [26, 16, 40])
M["A1"] = "蒙地卡羅模擬（VBA：MonteCarlo）"
M["A1"].font = BOLD
M["A3"] = "模擬局數 N"
M["B3"] = 200000
M["A4"] = "亂數種子"
M["B4"] = 2026
for r in (3, 4):
    M[f"B{r}"].font = BLUE
    M[f"B{r}"].fill = KEY_FILL
M["C3"] = "20 萬局的 95% 精度約 ±1.6%（σ≈3.7）"
M["C4"] = "0 到 32767 的整數；同一個種子結果可重現"
M["A6"] = "結果（巨集執行後寫入）"
M["A6"].font = Font(name=F, italic=True)

wb.save(out)
print("saved", out, "line rows", first, last)
