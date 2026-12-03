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
    const aside = document.querySelector('aside');
    if (!aside || !window.desktopApp) return;
    const panel = document.createElement('div');
    panel.className = 'desktop-version-panel';
    panel.style.cssText = 'margin:16px 20px 24px;padding:12px;border:1px solid #c7d5df;border-radius:8px;color:#40556a;font:12px/1.5 Arial,sans-serif';
    const version = document.createElement('strong');
    const status = document.createElement('div');
    status.setAttribute('role', 'status');
    status.setAttribute('aria-live', 'polite');
    status.style.margin = '6px 0';
    const button = document.createElement('button');
    button.type = 'button';
    button.textContent = '檢查更新';
    button.disabled = true;
    button.style.cssText = 'padding:5px 10px;border:1px solid #aebbc4;border-radius:5px;background:#fff;color:#153e5c;cursor:pointer';
    const progressPanel = document.createElement('div');
    progressPanel.className = 'desktop-update-progress';
    progressPanel.setAttribute('role', 'status');
    progressPanel.setAttribute('aria-live', 'polite');
    progressPanel.style.cssText = 'display:none;position:fixed;left:50%;top:50%;transform:translate(-50%,-50%);z-index:2147483647;width:min(400px,calc(100vw - 32px));box-sizing:border-box;padding:24px;border:1px solid #9cb7c9;border-radius:12px;background:#fff;box-shadow:0 12px 40px #16364d55;color:#153e5c;font:15px/1.5 Arial,sans-serif;text-align:center';
    const progressTitle = document.createElement('strong');
    progressTitle.style.cssText = 'display:block;font-size:18px;margin-bottom:10px';
    const progressMessage = document.createElement('div');
    const progressBar = document.createElement('progress');
    progressBar.max = 100;
    progressBar.style.cssText = 'display:block;width:100%;height:16px;margin:16px 0 10px';
    const progressDetail = document.createElement('div');
    progressDetail.style.cssText = 'font-size:12px;color:#607589';
    progressPanel.append(progressTitle, progressMessage, progressBar, progressDetail);
    document.body.append(progressPanel);
    let updatesSupported = false;
    let receivedUpdateEvent = false;
    function renderUpdate(update) {
      status.textContent = update.message;
      const active = ['checking', 'downloading', 'installing'].includes(update.state);
      button.disabled = !updatesSupported || active;
      progressPanel.style.display = active ? 'block' : 'none';
      if (!active) return;
      progressTitle.textContent = update.state === 'checking' ? '正在檢查更新' : update.state === 'installing' ? '正在安裝更新' : update.version ? `正在下載 v${update.version}` : '正在下載更新';
      progressMessage.textContent = update.message;
      if (update.state === 'downloading' && Number.isFinite(update.percent)) {
        progressBar.value = update.percent;
        progressDetail.textContent = update.total > 0
          ? `${((Number(update.transferred) || 0) / 1048576).toFixed(1)} / ${(update.total / 1048576).toFixed(1)} MB，下載期間可繼續使用程式`
          : '下載期間可繼續使用程式';
      } else {
        progressBar.removeAttribute('value');
        progressDetail.textContent = update.state === 'installing'
          ? '程式即將關閉，接著由 Windows 安裝程式顯示安裝進度。'
          : '正在連線確認是否有新版，請稍候。';
      }
    }
    button.addEventListener('click', () => {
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
      version.textContent = `版本 v${info.version}`;
      updatesSupported = info.updatesSupported;
      if (!receivedUpdateEvent) renderUpdate(info.updateStatus);
      else button.disabled = !updatesSupported || progressPanel.style.display === 'block';
    }).catch(() => { status.textContent = '無法讀取版本資訊'; });
    panel.append(version, status, button);
    aside.append(panel);
  });

  document.documentElement.dataset.windowsDesktop = 'true';
})();
