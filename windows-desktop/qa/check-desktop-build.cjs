const assert = require('assert');
const fs = require('fs');
const path = require('path');

const desktopRoot = path.resolve(__dirname, '..');
const original = fs.readFileSync(path.resolve(desktopRoot, '..', '節能測試.html'), 'utf8');
const generated = fs.readFileSync(path.resolve(desktopRoot, 'app.html'), 'utf8');
const marker = '<script src="desktop-bridge.js"></script>';
const layoutMarker = '<script id="desktop-heading-layout">document.addEventListener("DOMContentLoaded",()=>{const heading=document.querySelector(".heading"),actions=document.querySelector(".page-action-stack");if(heading&&actions)heading.append(actions)});</script>';
const main = fs.readFileSync(path.resolve(desktopRoot, 'main.cjs'), 'utf8');
const preload = fs.readFileSync(path.resolve(desktopRoot, 'preload.cjs'), 'utf8');
const bridge = fs.readFileSync(path.resolve(desktopRoot, 'desktop-bridge.js'), 'utf8');
const releaseDir = process.argv[2] || path.resolve(desktopRoot, 'release');
const executable = path.resolve(releaseDir, 'win-unpacked', 'NRcan CEC DOE 節能測試.exe');

assert(generated.includes(marker), '桌面版未載入 Windows 橋接。');
assert(generated.includes(layoutMarker), '桌面版未套用標題列操作區配置。');
assert(original.includes('class="company-letterhead"'), 'HTML 版未加入公司抬頭。');
assert(original.includes('src="data:image/png;base64,'), 'HTML 版公司抬頭未內嵌，無法跨電腦使用。');
assert(fs.existsSync(path.resolve(desktopRoot, 'assets', 'company-letterhead.png')), '找不到公司抬頭圖片。');
assert.strictEqual(generated.replace(marker, '').replace(layoutMarker, ''), original, '桌面版產生過程不應修改原始 HTML 內容。');
assert(main.includes("ipcMain.handle('word:choose'"));
assert(main.includes("ipcMain.handle('word:read'"));
assert(main.includes("ipcMain.handle('word:write'"));
assert(main.includes("ipcMain.handle('report:save'"));
assert(main.includes('allowedWordFiles.has(resolved)'), 'Word 讀寫必須限於使用者已選檔案。');
assert(preload.includes("contextBridge.exposeInMainWorld('desktopWordFiles'"));
assert(preload.includes("contextBridge.exposeInMainWorld('desktopReports'"));
assert(fs.existsSync(path.resolve(desktopRoot, 'report-save.cjs')));
assert(bridge.includes("Object.defineProperty(window, 'showOpenFilePicker'"));
assert(bridge.includes("return 'granted'"));
assert(fs.statSync(executable).size > 10 * 1024 * 1024, 'Windows 主程式不存在或封裝不完整。');

console.log('PASS: original HTML unchanged; Windows bridge, native Word IPC, and packaged executable verified.');
