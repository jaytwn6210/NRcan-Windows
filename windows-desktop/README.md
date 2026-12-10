# Windows 桌面版

此資料夾是獨立的 Windows 桌面程式專案。建置時會讀取上一層的 `節能測試.html`，產生桌面版專用的 `app.html`；原始 HTML 不會被修改或覆寫。

## 開發預覽

```powershell
npm install
npm start
```

## 建置 Windows 可攜版

```powershell
npm install
npm run build
```

若只需建立不依賴安裝程式的 Windows 資料夾版：

```powershell
npm run build:dir
```

## 安裝版與自動更新

目前版本為 1.0.7。執行 `npm run build:installer` 可在 `release` 產生 `NRcan--Windows-Setup-1.0.7.exe`。安裝程式會顯示安裝路徑，使用者可確認或選擇其他資料夾後再安裝；完成頁可選擇立即啟動，亦可勾選移除桌面捷徑。程式左側會顯示版本號與更新狀態，安裝版會在啟動後及每六小時檢查一次更新，也可按「檢查更新」。下載時中央視窗會依實際進度顯示百分比、容量、速度與預估剩餘時間，完成後切換至驗證與安裝狀態；安裝開始時由 Windows 安裝程式接手顯示進度。使用者可以選擇稍後下載或安裝；離線或下載失敗時仍可使用程式。

舊的可攜版不支援原地自動更新。首次請執行安裝版，之後由安裝版接收更新。更新來源為 [NRcan-Windows GitHub Releases](https://github.com/jaytwn6210/NRcan-Windows/releases)；Release 須附上安裝檔、blockmap 與 `latest.yml`。本機升級測試使用 loopback 更新來源。

資料夾版主程式位於 `release\win-unpacked\NRcan CEC DOE 節能測試.exe`。Word 選檔及原檔更新由 Windows 桌面程式處理，不使用瀏覽器的 File System Access 權限。

## 測試專案與內建報告

01–03 頁匯入後，必要量測值會自動連動到 04 與 05。04 左側將「匯入舊 Word（選用）」與「創建表格」並排；後者使用內建 `參考/TDS.docx` 格式，依附件欄位填入 01–03 與 05 數值。只有兩組 Sample 時，第三組對應欄位填入 `--`。原有的 Word 匯入與寫入功能仍可選用。原左側「測試專案」面板已從畫面移除。

按 04「創建表格」後，Windows 桌面版會開啟「另存新檔」視窗，供使用者指定資料夾及檔名；若同名檔案已存在，請另選名稱以免覆寫。HTML 版在瀏覽器支援檔案儲存選擇器時提供相同操作，否則使用瀏覽器的下載設定。

04 頁的「匯入舊 Word（選用）」可在尚未選擇客戶、輸入電壓或填寫 Battery Voltage 時先使用；「創建表格」仍須填寫有效的 Battery Voltage。

Windows 桌面版會將必要數值、計算結果所需參數及來源追溯資訊自動存到使用者資料目錄的 `projects` 資料夾；不保存匯入檔或完整 RAW DATA。已有結果時改選客戶或輸入電壓，程式會先保存舊資料，再建立新資料集。桌面版可在 04 頁「創建表格」下展開「切換舊資料」重新開啟；HTML 版在切換前會自動下載舊資料的 JSON 專案檔，畫面不提供載入舊資料按鈕。重新匯入同一 Sample 與測試頁時會取代該筆資料；讀取或驗證失敗不會覆蓋既有資料。
