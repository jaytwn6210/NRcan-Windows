const assert = require('assert');
const { EventEmitter } = require('events');
const { createUpdateManager, CHECK_INTERVAL_MS, INSTALL_HANDOFF_DELAY_MS } = require('../updater.cjs');

function fixture({ env = {}, packaged = true } = {}) {
  const handlers = new Map();
  const messages = [];
  const updater = new EventEmitter();
  updater.setFeedURL = value => { updater.feed = value; };
  updater.checkForUpdates = async () => updater.emit('update-not-available');
  updater.downloadUpdate = async () => {};
  updater.quitAndInstall = (silent, forceRunAfter) => { updater.installed = { silent, forceRunAfter }; };
  const timers = [];
  const manager = createUpdateManager({
    app: { isPackaged: packaged, getVersion: () => '1.0.0' },
    ipcMain: { handle: (name, handler) => handlers.set(name, handler) },
    autoUpdater: updater,
    getWindows: () => [{ isDestroyed: () => false, webContents: { send: (_channel, message) => messages.push(message) } }],
    env,
    schedule: (callback, delay) => timers.push({ callback, delay }),
    repeat: (callback, delay) => timers.push({ callback, delay })
  });
  return { manager, updater, handlers, messages, timers };
}

async function nextTick() { await new Promise(resolve => setImmediate(resolve)); }

(async () => {
  const offline = fixture({ env: { PORTABLE_EXECUTABLE_FILE: 'portable.exe' } });
  assert.equal(offline.handlers.get('app:info')().version, '1.0.0');
  assert.equal(offline.handlers.get('app:info')().updatesSupported, false);
  offline.manager.start();
  assert.equal(offline.timers.length, 0);

  const current = fixture({ env: { NRCAN_UPDATE_FEED_URL: 'http://127.0.0.1:8765/' } });
  assert.equal(current.updater.feed.url, 'http://127.0.0.1:8765/');
  current.manager.start();
  assert.deepEqual(current.timers.map(timer => timer.delay), [1500, CHECK_INTERVAL_MS]);
  await current.manager.check();
  assert.equal(current.manager.getStatus().state, 'current');

  const available = fixture({ env: { NRCAN_UPDATE_FEED_URL: 'http://127.0.0.1:8765/', NRCAN_UPDATE_TEST_AUTO_ACCEPT: '1' } });
  available.updater.checkForUpdates = async () => available.updater.emit('update-available', { version: '1.0.1' });
  available.updater.downloadUpdate = async () => {
    available.updater.emit('download-progress', { percent: 42.5, transferred: 425, total: 1000, bytesPerSecond: 200 });
    assert.deepEqual(available.manager.getStatus(), {
      state: 'downloading', message: '正在下載更新 42%', version: '1.0.1', percent: 42.5, transferred: 425, total: 1000, bytesPerSecond: 200
    });
    available.updater.emit('download-progress', { percent: 100, transferred: 1000, total: 1000, bytesPerSecond: 200 });
    assert.equal(available.manager.getStatus().state, 'verifying');
    available.updater.emit('update-downloaded', { version: '1.0.1' });
  };
  await available.manager.check();
  await nextTick();
  assert.equal(available.manager.getStatus().state, 'ready');
  assert.equal(available.timers[0].delay, INSTALL_HANDOFF_DELAY_MS);
  assert.equal(available.updater.installed, undefined);
  available.timers[0].callback();
  assert.equal(available.manager.getStatus().state, 'installing');
  assert.equal(available.timers[1].delay, INSTALL_HANDOFF_DELAY_MS);
  available.timers[1].callback();
  assert.deepEqual(available.updater.installed, { silent: true, forceRunAfter: false });

  const deferred = fixture();
  deferred.updater.emit('update-available', { version: '1.0.1' });
  await nextTick();
  assert.equal(deferred.manager.getStatus().state, 'available');
  assert.equal(deferred.updater.installed, undefined);
  let manualDownloads = 0;
  deferred.updater.downloadUpdate = async () => { manualDownloads++; };
  await deferred.handlers.get('update:download')();
  assert.equal(manualDownloads, 1);

  const failed = fixture();
  failed.updater.checkForUpdates = async () => { throw new Error('offline'); };
  const oldError = console.error;
  console.error = () => {};
  try { await failed.manager.check(); } finally { console.error = oldError; }
  assert.equal(failed.manager.getStatus().state, 'error');
  assert.match(failed.manager.getStatus().message, /仍可正常使用/);

  const downloadFailed = fixture({ env: { NRCAN_UPDATE_FEED_URL: 'http://127.0.0.1:8765/', NRCAN_UPDATE_TEST_AUTO_ACCEPT: '1' } });
  downloadFailed.updater.checkForUpdates = async () => downloadFailed.updater.emit('update-available', { version: '1.0.1' });
  downloadFailed.updater.downloadUpdate = async () => { throw new Error('download unavailable'); };
  console.error = () => {};
  try {
    await downloadFailed.manager.check();
    await nextTick();
  } finally { console.error = oldError; }
  assert.equal(downloadFailed.manager.getStatus().state, 'error');
  assert.match(downloadFailed.manager.getStatus().message, /重試/);
  assert.equal(downloadFailed.updater.installed, undefined);
  console.log('PASS: version, optional update, download/install, offline, failed download, and portable states.');
})().catch(error => { console.error(error); process.exitCode = 1; });
