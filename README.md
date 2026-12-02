# 遊戲數值作品集：機率、風控、營運數據排查、戰鬥平衡

作者：侯銘輝（[@Benny021018](https://github.com/Benny021018)）。所有題目都是自行設計的合成題目，不含任何公司資料；作品中的遊戲都沒有上線，所有「營運數據」都是模擬產生的。

這個 repo 延伸自 [slot-math](https://github.com/Benny021018/slot-math)（Jade Dragon 老虎機的精確 RTP 模型與雙實作模擬驗證），補上數值企劃工作中的另外四塊：Excel／VBA、風控、營運數據排查（模擬演練）、戰鬥成長與匹配。

## 給審閱者：每個作品對應的工作內容

| 作品 | 重點結果 | 對應工作內容 |
|---|---|---|
| [01 Excel／VBA RTP 計算表](01_excel_rtp/) | Excel 公式算出理論 RTP **96.6506%**，與 Python 精確解、C++ 窮舉完全一致；VBA 做參數掃描、目標 RTP 反推、蒙地卡羅模擬 | 機率模型搭建；Excel 函數與 VBA |
| [02 風控邏輯](02_risk_control/) | RTP 監控門檻隨 1/√n 收窄；玩家異常門檻用模擬分位數（常態近似誤報多 4.6 倍）；賠付上限 100 倍 = RTP −0.24%；水位調控讓平台收益標準差降為約 1/4.4 | 了解風控體系、設計風控邏輯 |
| [03 模擬營運演練](03_liveops/) | 用模擬器產生 30 天、1,281 萬局的合成營運報表並埋入錯誤；兩個互相抵銷的問題（錯誤輪帶、免費遊戲倍數設錯），從數據找出位置、日期和機制，並用修正後的模型驗證（4 個區段 \|z\| ≤ 1.3） | 監控線上數據、反推數值問題並調整（演練） |
| [04 戰鬥成長、匹配與 AI](04_balance/) | 3 職業勝率從 8%／52%／90% 調到 48.6%–50.8%；Elo K 值排程；匹配等待與公平的取捨；機器人難度反推；Excel 等級節奏表（成長的真實案例見[天魔劫經脈分析](https://github.com/Benny021018/wuxia-rogue/tree/main/tools/meridian_math)） | 調整戰鬥與成長數值、對戰匹配與 AI 邏輯 |

## 執行

```bash
git clone https://github.com/Benny021018/slot-math ../slot-math
pip install numpy scipy pandas pyyaml matplotlib openpyxl
python common/make_cache.py ../slot-math              # 1,000 萬局模擬結果，給 02、03 使用
python 01_excel_rtp/build_workbook.py ../slot-math/config/game_v1.yaml 01_excel_rtp/JadeDragon_RTP.xlsx
python 02_risk_control/risk_sim.py
python 03_liveops/generate_data.py && python 03_liveops/analyze.py
python 04_balance/balance_sim.py && python 04_balance/build_growth.py 04_balance/GrowthCurve.xlsx
```

所有隨機步驟都固定種子，重跑會得到相同的數字。每個資料夾的 `results.json` 保存全部結果。

## 共同原則

1. **先有理論值，再看模擬**：能精確算的就精確算（Excel 公式、解析解），模擬用來驗證，不是用來猜。
2. **判斷異常看 z 值，不看固定誤差**：容許範圍由 σ 和樣本數決定，並考慮同時檢查了多少次。
3. **每個結論都要能被數據推翻**：營運數據的推論用修正後的模型預測各區段，再檢查預測是否成立。
