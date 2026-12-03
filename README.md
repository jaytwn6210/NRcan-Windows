# NRcan CEC DOE 節能測試

Windows 桌面版原始碼與單檔網頁版。Windows 安裝與更新說明請見 [windows-desktop/README.md](windows-desktop/README.md)。

## 建置

在 `energy-import` 執行 `node build-local.cjs` 可由 `dist` 產生根目錄的 `節能測試.html`。接著在 `windows-desktop` 執行 `npm ci` 與 `npm run build:installer`，產生 Windows 安裝檔與更新所需的 `latest.yml`、blockmap。

發佈時只將安裝檔、blockmap 與 `latest.yml` 上傳至對應版本的 GitHub Release。測試與原始匯入檔案不納入儲存庫。
