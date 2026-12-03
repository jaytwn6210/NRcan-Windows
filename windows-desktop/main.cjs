const { app, BrowserWindow, dialog, ipcMain } = require('electron');
const fs = require('fs/promises');
const path = require('path');
const { autoUpdater } = require('electron-updater');
const { createUpdateManager } = require('./updater.cjs');

const allowedWordFiles = new Set();
const MAX_WORD_BYTES = 50 * 1024 * 1024;
const smokeTest = process.argv.includes('--smoke-test');

function assertAllowedWordPath(filePath) {
  const resolved = path.resolve(String(filePath || ''));
  if (!allowedWordFiles.has(resolved)) throw new Error('此檔案尚未經由桌面程式選取。');
  if (path.extname(resolved).toLowerCase() !== '.docx') throw new Error('只能讀寫 .docx Word 檔案。');
  return resolved;
}

ipcMain.handle('word:choose', async () => {
  const result = await dialog.showOpenDialog({
    title: '選擇要寫入的 Word 報告',
    properties: ['openFile'],
    filters: [{ name: 'Word 報告', extensions: ['docx'] }]
  });
  if (result.canceled || !result.filePaths[0]) return null;
  const filePath = path.resolve(result.filePaths[0]);
  const stat = await fs.stat(filePath);
  if (stat.size > MAX_WORD_BYTES) throw new Error('Word 檔案超過 50 MB。');
  allowedWordFiles.add(filePath);
  return { path: filePath, name: path.basename(filePath) };
});

ipcMain.handle('word:read', async (_event, filePath) => {
  const resolved = assertAllowedWordPath(filePath);
  const data = await fs.readFile(resolved);
  if (data.length > MAX_WORD_BYTES) throw new Error('Word 檔案超過 50 MB。');
  const stat = await fs.stat(resolved);
  return { base64: data.toString('base64'), size: data.length, lastModified: stat.mtimeMs };
});

ipcMain.handle('word:write', async (_event, request) => {
  const resolved = assertAllowedWordPath(request && request.path);
  const data = Buffer.from(String(request && request.base64 || ''), 'base64');
  if (!data.length || data.length > MAX_WORD_BYTES) throw new Error('Word 寫入資料無效或超過 50 MB。');
  await fs.writeFile(resolved, data);
  return { size: data.length };
});

function createWindow() {
  const win = new BrowserWindow({
    show: !smokeTest,
    width: 1440,
    height: 960,
    minWidth: 1100,
    minHeight: 720,
    backgroundColor: '#f4f7fa',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true
    }
  });
  if (smokeTest) {
    win.webContents.once('did-fail-load', (_event, code, description) => {
      console.error(`SMOKE FAIL: ${code} ${description}`);
      app.exit(1);
    });
    win.webContents.once('did-finish-load', async () => {
      try {
        const result = await win.webContents.executeJavaScript(`({
          title: document.title,
          desktopBridge: !!window.desktopWordFiles?.isDesktop,
          nativePicker: typeof window.showOpenFilePicker === 'function',
          navigationItems: document.querySelectorAll('#navigation a').length,
          originalInterfaceLoaded: !!document.querySelector('#word-writer')
        })`);
        if (!result.desktopBridge || !result.nativePicker || !result.originalInterfaceLoaded) throw new Error(JSON.stringify(result));
        console.log(`SMOKE PASS: ${JSON.stringify(result)}`);
        app.exit(0);
      } catch (error) {
        console.error(`SMOKE FAIL: ${error.stack || error}`);
        app.exit(1);
      }
    });
  }
  win.loadFile(path.join(__dirname, 'app.html'));
}

app.whenReady().then(() => {
  const updates = createUpdateManager({ app, ipcMain, dialog, autoUpdater, getWindows: () => BrowserWindow.getAllWindows() });
  createWindow();
  if (!smokeTest) updates.start();
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
