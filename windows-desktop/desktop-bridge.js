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
    button.style.cssText = 'padding:5px 10px;border:1px solid #aebbc4;border-radius:5px;background:#fff;color:#153e5c;cursor:pointer';
    button.addEventListener('click', () => window.desktopApp.checkForUpdates().catch(() => {
      status.textContent = '暫時無法檢查更新，仍可正常使用';
    }));
    window.desktopApp.onUpdateStatus(update => { status.textContent = update.message; });
    window.desktopApp.getInfo().then(info => {
      version.textContent = `版本 v${info.version}`;
      status.textContent = info.updateStatus.message;
      button.disabled = !info.updatesSupported;
    }).catch(() => { status.textContent = '無法讀取版本資訊'; });
    panel.append(version, status, button);
    aside.append(panel);
  });

  document.documentElement.dataset.windowsDesktop = 'true';
})();
