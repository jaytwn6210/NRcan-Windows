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

目前版本為 1.0.3。執行 `npm run build:installer` 可在 `release` 產生 `NRcan--Windows-Setup-1.0.3.exe`。程式左側會顯示版本號與更新狀態，安裝版會在啟動後及每六小時檢查一次更新，也可按「檢查更新」。檢查與下載時，畫面中央顯示狀態和下載進度；安裝開始時由 Windows 安裝程式接手顯示進度。使用者可以選擇稍後下載或安裝；離線或下載失敗時仍可使用程式。

舊的可攜版不支援原地自動更新。首次請執行安裝版，之後由安裝版接收更新。更新來源為 [NRcan-Windows GitHub Releases](https://github.com/jaytwn6210/NRcan-Windows/releases)；Release 須附上安裝檔、blockmap 與 `latest.yml`。本機升級測試使用 loopback 更新來源。

資料夾版主程式位於 `release\win-unpacked\NRcan CEC DOE 節能測試.exe`。Word 選檔及原檔更新由 Windows 桌面程式處理，不使用瀏覽器的 File System Access 權限。
