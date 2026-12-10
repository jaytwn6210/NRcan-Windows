const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const elements = [];
function element(tag) {
  const node = {
    tag, style: {}, children: [], listeners: {}, attributes: {},
    append(...children) { this.children.push(...children); },
    setAttribute(name, value) { this.attributes[name] = value; },
    removeAttribute(name) { delete this.attributes[name]; if (name === 'value') this.value = undefined; },
    addEventListener(name, listener) { this.listeners[name] = listener; }
  };
  elements.push(node);
  return node;
}

const aside = element('aside');
const headerActions = element('div');
headerActions.prepend = function (child) { this.children.unshift(child); };
const body = element('body');
let onReady;
let onStatus;
let checks = 0;
let downloads = 0;
const document = {
  body,
  documentElement: { dataset: {} },
  querySelector: selector => selector === 'main header .header-actions' ? headerActions : null,
  createElement: element,
  addEventListener: (name, listener) => { if (name === 'DOMContentLoaded') onReady = listener; }
};
const window = {
  desktopWordFiles: { isDesktop: true },
  desktopApp: {
    getInfo: async () => ({ version: '1.0.3', updatesSupported: true, updateStatus: { state: 'idle', message: '準備檢查更新' } }),
    checkForUpdates: async () => { checks++; },
    downloadUpdate: async () => { downloads++; },
    onUpdateStatus: listener => { onStatus = listener; }
  }
};

vm.runInNewContext(fs.readFileSync(path.resolve(__dirname, '..', 'desktop-bridge.js'), 'utf8'), { window, document });
onReady();

(async () => {
  await new Promise(resolve => setImmediate(resolve));
  const panel = elements.find(node => node.className === 'desktop-update-progress');
  const styles = elements.find(node => node.tag === 'style');
  const button = elements.find(node => node.tag === 'button' && node.textContent === '檢查更新');
  assert(panel && button && styles);
  assert.match(styles.textContent, /transition:width/);
  assert.match(styles.textContent, /desktop-update-sheen/);
  assert.match(styles.textContent, /\.desktop-version-control button:not\(:disabled\):hover[^}]*border-color:var\(--desktop-hover-border\)/);
  assert.match(styles.textContent, /\.desktop-update-progress:hover[^}]*0 24px 70px #09223488/);
  assert.match(styles.textContent, /\.desktop-update-metric:hover[^}]*box-shadow:/);
  assert.match(styles.textContent, /prefers-color-scheme:dark/);
  assert.match(styles.textContent, /transition:border-color \.2s ease,box-shadow \.2s ease/);
  assert.equal(require('../package.json').build.nsis.runAfterFinish, true);
  assert.equal(require('../package.json').build.nsis.include, 'installer.nsh');
  const installer = fs.readFileSync(path.resolve(__dirname, '..', 'installer.nsh'), 'utf8');
  assert.match(installer, /MUI_FINISHPAGE_SHOWREADME_TEXT "移除桌面捷徑"/);
  assert.match(installer, /!ifndef BUILD_UNINSTALLER/);
  assert.equal(panel.style.display, 'none');
  assert.equal(headerActions.children[0].className, 'desktop-version-control');
  assert.equal(headerActions.children[0].children[0].textContent, 'v1.0.3');

  button.listeners.click();
  assert.equal(checks, 1);
  assert.equal(panel.style.display, 'block');
  assert.equal(panel.children[1].textContent, '正在檢查更新');

  onStatus({ state: 'available', message: '發現新版 v1.0.4', version: '1.0.4' });
  assert.equal(panel.children[1].textContent, '發現新版本 1.0.4');
  assert.equal(panel.children[7].textContent, '下載並安裝');
  assert.equal(panel.children[2].textContent, '目前版本 v1.0.3，可更新至 v1.0.4。');
  panel.children[7].listeners.click();
  assert.equal(downloads, 1);

  onStatus({ state: 'downloading', message: '正在下載 v1.0.3', version: '1.0.3' });
  assert.equal(panel.children[3].textContent, '—');
  assert.equal(panel.children[5].children[3].children[1].textContent, '計算中');

  onStatus({ state: 'downloading', message: '正在下載更新 42%', version: '1.0.3', percent: 99, transferred: 4250000, total: 10000000, bytesPerSecond: 1000000 });
  assert.equal(panel.style.display, 'block');
  assert.equal(panel.children[3].textContent, '42.5%');
  assert.equal(panel.children[4].children[0].style.width, '42.5%');
  assert.deepEqual(panel.children[5].children.map(item => item.children[1].textContent), ['4.3 MB', '10.0 MB', '1.0 MB/s', '6 秒']);

  onStatus({ state: 'verifying', message: '下載完成，正在驗證檔案', transferred: 10000000, total: 10000000 });
  assert.equal(panel.children[1].textContent, '正在驗證下載檔案');
  assert.equal(panel.children[3].textContent, '100.0%');

  onStatus({ state: 'ready', message: '新版 v1.0.3 已下載', version: '1.0.3' });
  assert.equal(panel.children[1].textContent, '下載完成，更新已就緒');
  assert.equal(panel.children[7].style.display, 'none');

  onStatus({ state: 'installing', message: '正在啟動 v1.0.3 安裝程式', version: '1.0.3' });
  assert.equal(panel.children[4].style.display, 'none');
  assert.match(panel.children[6].textContent, /Windows 安裝程式/);

  onStatus({ state: 'current', message: '已是最新版本' });
  assert.equal(panel.style.display, 'none');
  assert.equal(button.disabled, false);
  console.log('PASS: centered update progress handles checking, download percent, installer handoff, and completion.');
})().catch(error => { console.error(error); process.exitCode = 1; });
