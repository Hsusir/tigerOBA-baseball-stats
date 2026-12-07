# 虎霸棒球數據網站

公開呈現虎霸的球隊戰績、逐場攻守成績、選手個人頁、排行榜與 2–4 人選手比較。第 2.4 版將主要導覽改為更明確的按鈕樣式，並強化目前頁面、滑鼠懸停與鍵盤焦點狀態。介面規格見 [UI_UX_V2_4.md](UI_UX_V2_4.md)；第 2.3、2.2、2.1 與第 2 版規格分別保留在 [UI_UX_V2_3.md](UI_UX_V2_3.md)、[UI_UX_V2_2.md](UI_UX_V2_2.md)、[UI_UX_V2_1.md](UI_UX_V2_1.md) 與 [UI_UX_V2.md](UI_UX_V2.md)。

網站：[https://hsusir.github.io/tigerOBA-baseball-stats/](https://hsusir.github.io/tigerOBA-baseball-stats/)

## 更新資料

1. 修改 `data/虎霸攻守紀錄表_V5_修正版.xlsx`，保留五張必要工作表與表頭。V5 的名單與部分數量使用公式，修改後請用 Excel 重算並儲存，再推送檔案，網站會讀取已儲存的計算結果。額外的公式說明工作表可保留。
2. 將 Excel 變更推送至 `main` 分支。
3. GitHub Actions 會檢查資料、產生 `site/data.json`，並發布到 GitHub Pages。若資料檢查失敗，當次不發布，舊版網站仍可使用。

Excel 是每次更新的**完整資料快照**。同一位選手在同一場比賽的攻守紀錄不可重複。若同日與同一對手打兩場，目前的資料格式無法區分，需先新增場次識別欄。

## 首次啟用 GitHub Pages

在儲存庫的 **Settings → Pages → Build and deployment → Source** 選擇 **GitHub Actions**。推送至 `main` 後，至 **Actions** 查看「檢查成績並發布網站」的結果。發布成功後，網站預計位於 `https://hsusir.github.io/tigerOBA-baseball-stats/`。

## 本機檢查

安裝 Python 3.12 與 `requirements.txt` 所列套件後，在儲存庫根目錄執行：

```text
python scripts/build_data.py
python -m http.server 8000 --directory site
```

再開啟 `http://localhost:8000/`。執行資料腳本只會產生 `site/data.json`，不修改 Excel。

## 統計口徑與目前限制

- ERA 採 6 局制：`自責分 × 18 ÷ 投球出局數`。
- 打擊進階指標：ISO=`SLG−AVG`、BB%=`四壞÷打席`、K%=`三振÷打席`。
- 投球進階指標採 6 局尺度：K/6=`三振×18÷出局數`、BB/6=`保送×18÷出局數`、K/BB=`三振÷保送`、WHIP=`（被安打＋保送）×3÷出局數`。
- FIP₆=`（13×被全壘打＋3×（保送＋觸身球）−2×三振）×2÷出局數＋2.07`。目前來源的被全壘打欄為空，因此暫顯示「—」；補齊後才會計算。常數 2.07 是標準 FIP 常數 3.10 的六局換算值，尚未依虎霸所屬聯盟校準。
- 守備率：`（刺殺＋助殺）÷（刺殺＋助殺＋失誤）`。沒有守備機會時顯示「—」。
- 比分依「對戰組合」中虎霸的位置判讀；比分與「勝敗」欄不一致時，建置失敗。
- 投球局數 `.1`、`.33` 代表 1 個出局數；`.2`、`.67` 代表 2 個出局數。
- 本次 V5 資料涵蓋 7 場比賽，新增 2026 年 12 月 6 日「世壯鄉民 vs 虎霸」。守備資料涵蓋 2026 年 11 月 28 日與 12 月 6 日共 2 場；守備排名需併看守備機會數。
- 當前選手識別使用「背號＋姓名」。日後若選手換背號，應在資料格式加入固定選手 ID，以保留跨年連續性。
- 原始 Excel 和 GitHub 歷史版本均會公開；請只放入可公開的資料。
