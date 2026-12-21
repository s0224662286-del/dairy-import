# 乳品進口量查詢網站（自動更新）

資料來源：農業部農產貿易統計 TradeCcc。品項：液態乳（鮮乳＋保久乳＋其他液態乳）、鮮乳、保久乳、其他液態乳、冷凍濃縮乳。

## 使用
- 雙擊 `開啟網站.bat`（或直接開 `index.html`）。單月／累計、年份、月份、量／值／均價可切換，表格列出各國與各國家總，並附較上月、較去年同期的增減與增減率。
- 頁首顯示：資料最後更新時間、最後檢查時間、資料涵蓋月份；「資料更新紀錄」列出每次異動內容。

## 自動更新
- 工作排程器工作 `DairyImportDailyUpdate`：每天 12:00 執行 `update_data.py`（無視窗；電腦當時關機則開機後補跑）。
- 比對新舊數字，有變動才更新「資料最後更新」時間；失敗時保留舊資料並在頁首顯示警告。
- 立即手動更新：`立即更新.bat`。紀錄在 `update.log`。
- 重新註冊排程：`powershell -ExecutionPolicy Bypass -File register_task.ps1`；移除：`Unregister-ScheduledTask DairyImportDailyUpdate`。

## 檔案
`index.html` 網頁｜`data.js` / `data.json` 資料（自動產生）｜`update_data.py` 更新器｜`moa_core.py` 農業部查詢核心（複製自 moa_web）。
品項稅則號列在 `update_data.py` 的 `PRODUCTS`，起查年月為民國 110 年 1 月。

## 雲端版
網站：https://s0224662286-del.github.io/dairy-import/（GitHub Pages）。
GitHub 的伺服器連不上農業部網站，所以由本機排程抓資料後 `--push` 推到 GitHub，Pages 自動重新發布。
推送用的 gh 登入存在 `C:\Users\user\.dairy_gh`（排程讀不到 AppData 內的登入）；權杖過期或失效時，用
`$env:GH_CONFIG_DIR='C:\Users\user\.dairy_gh'; gh auth login --insecure-storage -s workflow` 重新登入。
