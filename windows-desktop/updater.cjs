const { URL } = require('url');

const CHECK_INTERVAL_MS = 6 * 60 * 60 * 1000;
const INSTALL_HANDOFF_DELAY_MS = 1000;

function createUpdateManager({ app, ipcMain, dialog, autoUpdater, getWindows, env = process.env, schedule = setTimeout, repeat = setInterval }) {
  const supported = app.isPackaged && !env.PORTABLE_EXECUTABLE_FILE;
  const localFeed = env.NRCAN_UPDATE_FEED_URL;
  const testAutoAccept = !!localFeed && env.NRCAN_UPDATE_TEST_AUTO_ACCEPT === '1';
  let status = { state: supported ? 'idle' : 'unsupported', message: supported ? '準備檢查更新' : '可攜版請使用安裝版以啟用自動更新' };
  let checking = false;
  let downloading = false;

  function setStatus(state, message, details = {}) {
    status = { state, message, ...details };
    for (const window of getWindows()) {
      if (!window.isDestroyed()) window.webContents.send('update:status', status);
    }
  }

  ipcMain.handle('app:info', () => ({ version: app.getVersion(), updatesSupported: supported, updateStatus: status }));
  ipcMain.handle('update:check', () => check());

  if (supported) {
    autoUpdater.autoDownload = false;
    autoUpdater.autoInstallOnAppQuit = false;
    autoUpdater.disableWebInstaller = true;
    if (localFeed) {
      const url = new URL(localFeed);
      if (url.protocol !== 'http:' || !['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname)) {
        throw new Error('本機更新測試來源必須使用 loopback HTTP。');
      }
      autoUpdater.setFeedURL({ provider: 'generic', url: url.href });
    }

    autoUpdater.on('update-not-available', () => setStatus('current', '已是最新版本'));
    autoUpdater.on('error', error => {
      console.error('UPDATE ERROR:', error);
      setStatus('error', '暫時無法檢查或下載更新，仍可正常使用');
      downloading = false;
    });
    autoUpdater.on('download-progress', progress => {
      const percent = Math.max(0, Math.min(100, Number(progress.percent) || 0));
      const complete = Number(progress.total) > 0 && Number(progress.transferred) >= Number(progress.total);
      setStatus(complete ? 'verifying' : 'downloading', complete ? '下載完成，正在驗證檔案' : `正在下載更新 ${Math.floor(percent)}%`, {
        version: status.version,
        percent,
        transferred: progress.transferred,
        total: progress.total,
        bytesPerSecond: progress.bytesPerSecond
      });
    });
    autoUpdater.on('update-available', async info => {
      setStatus('available', `發現新版 v${info.version}`, { version: info.version });
      const accepted = testAutoAccept || (await dialog.showMessageBox({
        type: 'info',
        title: '有可用更新',
        message: `發現新版 v${info.version}，現在下載嗎？`,
        detail: '下載期間可以繼續使用程式。',
        buttons: ['下載更新', '稍後'],
        defaultId: 0,
        cancelId: 1
      })).response === 0;
      if (!accepted || downloading) return;
      downloading = true;
      setStatus('downloading', `正在下載 v${info.version}`, { version: info.version });
      try {
        await autoUpdater.downloadUpdate();
      } catch (error) {
        console.error('UPDATE DOWNLOAD ERROR:', error);
        setStatus('error', '更新下載失敗，仍可正常使用並稍後重試');
      } finally {
        downloading = false;
      }
    });
    autoUpdater.on('update-downloaded', async info => {
      autoUpdater.autoInstallOnAppQuit = true;
      setStatus('ready', `新版 v${info.version} 已下載`, { version: info.version });
      const accepted = testAutoAccept || (await dialog.showMessageBox({
        type: 'info',
        title: '更新已就緒',
        message: `新版 v${info.version} 已下載。現在重新啟動並安裝嗎？`,
        detail: '選擇「稍後」會在關閉程式時安裝。',
        buttons: ['立即安裝', '稍後'],
        defaultId: 0,
        cancelId: 1
      })).response === 0;
      if (accepted) {
        setStatus('installing', `正在啟動 v${info.version} 安裝程式`, { version: info.version });
        schedule(() => {
          try {
            autoUpdater.quitAndInstall(testAutoAccept, !testAutoAccept);
          } catch (error) {
            console.error('UPDATE INSTALL ERROR:', error);
            setStatus('error', '無法啟動安裝程式，仍可正常使用並稍後重試');
          }
        }, INSTALL_HANDOFF_DELAY_MS);
      } else setStatus('ready', `新版 v${info.version} 將於關閉程式時安裝`, { version: info.version });
    });
  }

  async function check() {
    if (!supported) return status;
    if (checking || downloading || status.state === 'installing') return status;
    checking = true;
    setStatus('checking', '正在檢查更新');
    try {
      await autoUpdater.checkForUpdates();
    } catch (error) {
      console.error('UPDATE CHECK ERROR:', error);
      setStatus('error', '暫時無法檢查更新，仍可正常使用');
    } finally {
      checking = false;
    }
    return status;
  }

  return {
    start() {
      if (!supported) return;
      schedule(() => void check(), 1500);
      repeat(() => void check(), CHECK_INTERVAL_MS);
    },
    check,
    getStatus: () => status
  };
}

module.exports = { createUpdateManager, CHECK_INTERVAL_MS, INSTALL_HANDOFF_DELAY_MS };
