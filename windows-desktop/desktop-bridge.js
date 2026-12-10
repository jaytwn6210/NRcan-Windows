(function () {
  if (!window.desktopWordFiles || !window.desktopWordFiles.isDesktop) return;

  const WORD_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  function base64ToBytes(base64) {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index);
    return bytes;
  }

  function bytesToBase64(value) {
    const bytes = value instanceof Uint8Array ? value : new Uint8Array(value);
    let binary = '';
    const chunkSize = 0x8000;
    for (let index = 0; index < bytes.length; index += chunkSize) {
      binary += String.fromCharCode(...bytes.subarray(index, index + chunkSize));
    }
    return btoa(binary);
  }

  async function normalizeWriteData(value) {
    if (value instanceof Blob) return new Uint8Array(await value.arrayBuffer());
    if (value instanceof ArrayBuffer) return new Uint8Array(value);
    if (ArrayBuffer.isView(value)) return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
    throw new TypeError('不支援的 Word 寫入資料格式。');
  }

  function createWordHandle(selection) {
    return {
      kind: 'file',
      name: selection.name,
      async getFile() {
        const current = await window.desktopWordFiles.read(selection.path);
        return new File([base64ToBytes(current.base64)], selection.name, {
          type: WORD_TYPE,
          lastModified: current.lastModified
        });
      },
      async queryPermission() {
        return 'granted';
      },
      async requestPermission() {
        return 'granted';
      },
      async createWritable() {
        let pending = null;
        let aborted = false;
        return {
          async write(value) {
            if (aborted) throw new DOMException('寫入已取消。', 'AbortError');
            pending = await normalizeWriteData(value);
          },
          async close() {
            if (aborted) throw new DOMException('寫入已取消。', 'AbortError');
            if (!pending) throw new Error('沒有可寫入的 Word 資料。');
            await window.desktopWordFiles.write({ path: selection.path, base64: bytesToBase64(pending) });
            pending = null;
          },
          async abort() {
            aborted = true;
            pending = null;
          }
        };
      }
    };
  }

  Object.defineProperty(window, 'showOpenFilePicker', {
    configurable: true,
    value: async function () {
      const selection = await window.desktopWordFiles.choose();
      if (!selection) throw new DOMException('使用者已取消選擇。', 'AbortError');
      return [createWordHandle(selection)];
    }
  });

  document.addEventListener('DOMContentLoaded', () => {
    const headerActions = document.querySelector('main header .header-actions');
    if (!headerActions || !window.desktopApp) return;
    const panel = document.createElement('div');
    panel.className = 'desktop-version-control';
    const version = document.createElement('span');
    version.className = 'desktop-version-number';
    const status = document.createElement('div');
    status.className = 'desktop-update-sr-only';
    status.setAttribute('role', 'status');
    status.setAttribute('aria-live', 'polite');
    const button = document.createElement('button');
    button.type = 'button';
    button.textContent = '檢查更新';
    button.disabled = true;
    const updateStyles = document.createElement('style');
    updateStyles.textContent = `
      :root{--desktop-hover-border:#2879b1;--desktop-hover-ring:#2879b126;--desktop-hover-shadow:#155b8b1a;--desktop-update-hover-border:#75dfe1;--desktop-update-hover-ring:#75dfe12e}
      @media(prefers-color-scheme:dark){:root{--desktop-hover-border:#64b6e4;--desktop-hover-ring:#64b6e433;--desktop-hover-shadow:#64b6e422;--desktop-update-hover-border:#9af3ed;--desktop-update-hover-ring:#9af3ed38}}
      .desktop-version-control{display:flex;align-items:center;gap:8px;white-space:nowrap;font:11px/1.4 Arial,sans-serif}
      .desktop-version-number{color:#7c8891}
      .desktop-version-control button{padding:6px 10px;border:1px solid #dce4e9;border-radius:6px;background:#fff;color:#3b4c58;font:inherit;cursor:pointer;transition:border-color .2s ease,box-shadow .2s ease}
      .desktop-version-control button:not(:disabled):hover,.desktop-version-control button:focus-visible{border-color:var(--desktop-hover-border);box-shadow:0 0 0 3px var(--desktop-hover-ring),0 4px 12px var(--desktop-hover-shadow)}
      .desktop-version-control button:disabled{opacity:.55;cursor:default}
      .desktop-update-sr-only{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0,0,0,0);white-space:nowrap}
      .desktop-update-progress{position:fixed;left:50%;top:50%;transform:translate(-50%,-50%);z-index:2147483647;width:min(455px,calc(100vw - 30px));box-sizing:border-box;padding:20px;border:1px solid #406766;border-radius:17px;background:linear-gradient(145deg,#102a2d,#0c2227);box-shadow:0 24px 70px #09223488,0 0 0 5px #79dacb14;color:#f5fcff;font:13px/1.5 Arial,sans-serif}
      .desktop-update-progress,.desktop-update-metric,.desktop-update-action{transition:border-color .2s ease,box-shadow .2s ease}
      .desktop-update-progress:hover{border-color:var(--desktop-update-hover-border);box-shadow:0 24px 70px #09223488,0 0 0 8px var(--desktop-update-hover-ring)}
      .desktop-update-metric:hover,.desktop-update-action:hover,.desktop-update-action:focus-visible{border-color:var(--desktop-update-hover-border);box-shadow:0 0 0 3px var(--desktop-update-hover-ring),0 5px 16px #091f3466}
      .desktop-update-progress *{box-sizing:border-box}
      .desktop-update-topline{display:flex;align-items:center;justify-content:space-between;gap:10px}
      .desktop-update-kicker{display:flex;align-items:center;gap:8px;color:#9fe7e8;font-size:11px;letter-spacing:.02em}
      .desktop-update-kicker::before{content:'';width:8px;height:8px;border-radius:50%;background:#5fe2d9;box-shadow:0 0 14px #5fe2d9;animation:desktop-update-pulse 1.7s ease-in-out infinite}
      .desktop-update-version{padding:4px 9px;border:1px solid #466d6c;border-radius:100px;color:#d7f5f2;font-size:11px}
      .desktop-update-title{display:block;margin:14px 0 6px;font-size:20px;line-height:1.3;font-weight:500}
      .desktop-update-message{min-height:19px;color:#abc8c7;font-size:12px}
      .desktop-update-percent{margin:20px 0 8px;font-size:38px;line-height:1;font-weight:700;font-variant-numeric:tabular-nums;letter-spacing:-.04em;color:#ecffff}
      .desktop-update-track{overflow:hidden;height:13px;border:1px solid #5a8095;border-radius:100px;background:#081c2b}
      .desktop-update-fill{position:relative;overflow:hidden;width:0;height:100%;border-radius:100px;background:linear-gradient(90deg,#2c9de6,#4bdfd0);box-shadow:0 0 18px #48d8dc99;transition:width .35s ease-out}
      .desktop-update-fill::after{content:'';position:absolute;inset:0;background:linear-gradient(100deg,transparent 15%,#ffffff88 50%,transparent 85%);transform:translateX(-100%);animation:desktop-update-sheen 1.9s linear infinite}
      .desktop-update-metrics{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:9px;margin-top:15px}
      .desktop-update-metric{padding:10px 12px;border:1px solid #49687b;border-radius:10px;background:#ffffff0b}
      .desktop-update-metric-label{display:block;color:#a9c0ce;font-size:11px}
      .desktop-update-metric-value{display:block;margin-top:3px;color:#fff;font-size:17px;font-weight:700;font-variant-numeric:tabular-nums}
      .desktop-update-note{margin-top:15px;color:#a9c0ce;font-size:12px}
      .desktop-update-action{display:block;width:100%;margin-top:16px;padding:11px;border:1px solid #72d8c0;border-radius:6px;background:linear-gradient(90deg,#38b994,#1d9479);color:#fff;font:inherit;cursor:pointer}
      @keyframes desktop-update-sheen{to{transform:translateX(100%)}}
      @keyframes desktop-update-pulse{50%{opacity:.35;box-shadow:0 0 3px #5fe2d9}}
      @media(prefers-reduced-motion:reduce){.desktop-update-fill{transition:none}.desktop-update-fill::after,.desktop-update-kicker::before{animation:none}}
    `;
    document.body.append(updateStyles);
    const progressPanel = document.createElement('div');
    progressPanel.className = 'desktop-update-progress';
    progressPanel.setAttribute('role', 'status');
    progressPanel.setAttribute('aria-live', 'polite');
    progressPanel.style.display = 'none';
    const progressKicker = document.createElement('div');
    progressKicker.className = 'desktop-update-kicker';
    progressKicker.textContent = '版本更新';
    const progressVersion = document.createElement('span');
    progressVersion.className = 'desktop-update-version';
    const progressTopline = document.createElement('div');
    progressTopline.className = 'desktop-update-topline';
    progressTopline.append(progressKicker, progressVersion);
    const progressTitle = document.createElement('strong');
    progressTitle.className = 'desktop-update-title';
    const progressMessage = document.createElement('div');
    progressMessage.className = 'desktop-update-message';
    const progressPercent = document.createElement('div');
    progressPercent.className = 'desktop-update-percent';
    const progressTrack = document.createElement('div');
    progressTrack.className = 'desktop-update-track';
    progressTrack.setAttribute('role', 'progressbar');
    progressTrack.setAttribute('aria-valuemin', '0');
    progressTrack.setAttribute('aria-valuemax', '100');
    const progressFill = document.createElement('div');
    progressFill.className = 'desktop-update-fill';
    progressTrack.append(progressFill);
    const metrics = document.createElement('div');
    metrics.className = 'desktop-update-metrics';
    function addMetric(label) {
      const item = document.createElement('div');
      item.className = 'desktop-update-metric';
      const caption = document.createElement('span');
      caption.className = 'desktop-update-metric-label';
      caption.textContent = label;
      const value = document.createElement('strong');
      value.className = 'desktop-update-metric-value';
      item.append(caption, value);
      metrics.append(item);
      return value;
    }
    const downloadedValue = addMetric('已下載容量');
    const totalValue = addMetric('總容量');
    const speedValue = addMetric('下載速度');
    const remainingValue = addMetric('預估剩餘時間');
    const progressNote = document.createElement('div');
    progressNote.className = 'desktop-update-note';
    const actionButton = document.createElement('button');
    actionButton.type = 'button';
    actionButton.className = 'desktop-update-action';
    actionButton.textContent = '下載並安裝';
    progressPanel.append(progressTopline, progressTitle, progressMessage, progressPercent, progressTrack, metrics, progressNote, actionButton);
    document.body.append(progressPanel);
    let updatesSupported = false;
    let receivedUpdateEvent = false;
    let currentVersion = '';
    let lastUpdate = { state: 'idle', message: '' };
    let knownVersion = '';
    const bytesText = bytes => Number.isFinite(Number(bytes)) && Number(bytes) >= 0
      ? `${(Number(bytes) / 1000000).toFixed(1)} MB` : '計算中';
    const timeText = seconds => {
      if (!Number.isFinite(seconds) || seconds < 0) return '計算中';
      const minutes = Math.floor(seconds / 60);
      const remainder = Math.ceil(seconds % 60);
      return minutes > 0 ? `${minutes} 分 ${remainder} 秒` : `${remainder} 秒`;
    };
    actionButton.addEventListener('click', () => {
      actionButton.disabled = true;
      window.desktopApp.downloadUpdate().catch(() => {
        renderUpdate({ state: 'error', message: '更新下載失敗，請重試', version: knownVersion });
      });
    });
    function renderUpdate(update) {
      lastUpdate = update;
      if (update.version) knownVersion = update.version;
      status.textContent = update.message;
      const active = ['available', 'checking', 'downloading', 'verifying', 'ready', 'installing'].includes(update.state) || (update.state === 'error' && !!knownVersion);
      button.disabled = !updatesSupported || ['available', 'checking', 'downloading', 'verifying', 'ready', 'installing'].includes(update.state);
      progressPanel.style.display = active ? 'block' : 'none';
      if (!active) return;
      progressPanel.setAttribute('data-state', update.state);
      progressVersion.textContent = knownVersion ? `v${knownVersion}` : 'NRcan';
      progressTitle.textContent = update.state === 'available' ? `發現新版本 ${knownVersion}`
        : update.state === 'checking' ? '正在檢查更新'
        : update.state === 'verifying' ? '正在驗證下載檔案'
        : update.state === 'ready' ? '下載完成，更新已就緒'
        : update.state === 'installing' ? '正在啟動安裝程式'
        : update.state === 'error' ? '更新暫時無法完成'
        : update.version ? `正在下載 v${update.version}` : '正在下載更新';
      progressMessage.textContent = update.state === 'available' && currentVersion
        ? `目前版本 v${currentVersion}，可更新至 v${knownVersion}。` : update.message;
      const isTransfer = update.state === 'downloading' || update.state === 'verifying';
      progressPercent.style.display = progressTrack.style.display = metrics.style.display = isTransfer ? 'block' : 'none';
      metrics.style.display = isTransfer ? 'grid' : 'none';
      actionButton.style.display = ['available', 'error'].includes(update.state) && !!knownVersion ? 'block' : 'none';
      actionButton.disabled = false;
      actionButton.textContent = update.state === 'error' ? '重試下載' : '下載並安裝';
      progressNote.textContent = update.state === 'checking' ? '正在連線確認版本，主程式可繼續使用。'
        : update.state === 'verifying' ? '下載已完成，正在確認更新檔案可用。'
        : update.state === 'ready' ? '檔案已驗證，即將啟動安裝程式。'
        : update.state === 'installing' ? '程式即將關閉，接著由 Windows 安裝程式接手。'
        : update.state === 'downloading' ? '下載期間可繼續使用主程式。' : '';
      progressNote.style.display = progressNote.textContent ? 'block' : 'none';
      if (!isTransfer) return;
      const transferred = Number(update.transferred);
      const total = Number(update.total);
      const speed = Number(update.bytesPerSecond);
      const actualPercent = total > 0 && Number.isFinite(transferred)
        ? Math.max(0, Math.min(100, transferred / total * 100))
        : Number.isFinite(update.percent) ? Math.max(0, Math.min(100, update.percent)) : NaN;
      progressPercent.textContent = Number.isFinite(actualPercent) ? `${actualPercent.toFixed(1)}%` : '—';
      progressFill.style.width = `${Number.isFinite(actualPercent) ? actualPercent : 0}%`;
      if (Number.isFinite(actualPercent)) progressTrack.setAttribute('aria-valuenow', actualPercent.toFixed(1));
      else progressTrack.removeAttribute('aria-valuenow');
      downloadedValue.textContent = Number.isFinite(transferred) && transferred >= 0 ? bytesText(transferred) : '計算中';
      totalValue.textContent = total > 0 ? bytesText(total) : '計算中';
      speedValue.textContent = speed > 0 ? `${bytesText(speed)}/s` : '計算中';
      remainingValue.textContent = total > 0 && speed > 0 && Number.isFinite(transferred)
        ? timeText(Math.max(0, total - transferred) / speed) : '計算中';
    }
    button.addEventListener('click', () => {
      knownVersion = '';
      renderUpdate({ state: 'checking', message: '正在檢查更新' });
      window.desktopApp.checkForUpdates().catch(() => {
        renderUpdate({ state: 'error', message: '暫時無法檢查更新，仍可正常使用' });
      });
    });
    window.desktopApp.onUpdateStatus(update => {
      receivedUpdateEvent = true;
      renderUpdate(update);
    });
    window.desktopApp.getInfo().then(info => {
      currentVersion = info.version;
      version.textContent = `v${info.version}`;
      updatesSupported = info.updatesSupported;
      if (!receivedUpdateEvent) renderUpdate(info.updateStatus);
      else renderUpdate(lastUpdate);
    }).catch(() => { status.textContent = '無法讀取版本資訊'; });
    panel.append(version, button, status);
    headerActions.prepend(panel);
  });

  document.documentElement.dataset.windowsDesktop = 'true';
})();
