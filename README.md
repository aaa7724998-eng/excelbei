# 換休登記

把換休 Excel 的「扣哪個月、拆幾筆」改成自動計算的網頁。純前端，沒有伺服器。

- 整天打 `0511`（12 小時），只扣 2 小時打 `0511-02`。
- 從休假當月往前 24 個月內，最舊的月份先扣；超過兩年的列為封存。
- 可匯入勤務預定表，把上面的「換休」確認後一次登記。
- 可匯入超勤津貼報表，帶入當月可換休時數並核對補休；只讀姓名、補休、未請領時數，不讀身分證字號。
- 可匯出每月的換休月報。
- 年份、登記筆數沒有上限；匯出的 Excel 依原格式最多 35 人。
- 匯出以匯入的原檔為底稿，沒變動的格子和版面保持原樣；沒有原檔時用 `layout.js` 的空白版面。

## 資料放在哪裡

姓名和時數只存在使用者瀏覽器的 localStorage，不會上傳（頁面的 CSP 也禁止對外連線）。
清除瀏覽器資料就會消失，換電腦也不會同步，請定期「下載備份」。

**這個倉庫是公開的，請勿把 Excel 或備份檔放進來。** `.gitignore` 已排除這些檔案。

## 開啟網頁

GitHub 倉庫 → Settings → Pages → Source 選 *Deploy from a branch* → 選分支和 `/ (root)` → Save。

## 開發

`node test/test.js` 執行測試（使用虛構資料）。Excel 讀寫使用 [ExcelJS](https://github.com/exceljs/exceljs) 4.4.0（MIT，放在 `vendor/`，改了兩處：預設字型 Calibri 11 → 原檔的新細明體 12；`sheetPr` 內 `outlinePr` 要寫在 `pageSetUpPr` 前面，順序反了 Excel 會跳修復）。

改了 `style.css` 或任何 `.js` 後要執行 `node version.js`，更新 `index.html` 裡的版本碼，避免瀏覽器把新畫面配上舊程式。測試會檢查。
