"""Shared matplotlib style with a Traditional Chinese font.

Picks the first Chinese font installed on this computer:
Windows → Microsoft JhengHei, macOS → PingFang TC / Heiti TC, Linux → Noto Sans CJK TC.
"""
import logging

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib import font_manager  # noqa: E402

logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)  # no "findfont" spam

CJK_CANDIDATES = [
    "Microsoft JhengHei",   # Windows 微軟正黑體
    "Microsoft YaHei",      # Windows 微軟雅黑
    "PingFang TC",          # macOS
    "Heiti TC",             # macOS (older)
    "Noto Sans CJK TC",     # Linux
    "Noto Sans TC",
    "Source Han Sans TW",
    "WenQuanYi Zen Hei",
]
_installed = {f.name for f in font_manager.fontManager.ttflist}
CJK_FONT = next((f for f in CJK_CANDIDATES if f in _installed), None)
if CJK_FONT is None:
    print("提醒：找不到中文字型，圖上的中文可能顯示成方框（計算結果不受影響）。")

plt.rcParams.update({
    "font.family": [CJK_FONT, "DejaVu Sans"] if CJK_FONT else ["DejaVu Sans"],
    "axes.unicode_minus": False,
    "figure.dpi": 120,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "axes.grid": True,
    "grid.alpha": 0.25,
})
BLUE, ORANGE, GREEN, RED, GREY = "#2f6db5", "#e07b28", "#3a9a5b", "#c63d3d", "#888888"
