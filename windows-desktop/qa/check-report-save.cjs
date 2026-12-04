const assert = require('assert');
const fs = require('fs/promises');
const path = require('path');
const { saveReport } = require('../report-save.cjs');

(async () => {
  const directory = await fs.mkdtemp(path.join(__dirname, 'report-save-test-'));
  const target = path.join(directory, 'report.docx');
  const request = { filename: 'report.docx', bytes: new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1]) };
  let canceled = false;
  const dialog = { showSaveDialog: async () => canceled ? { canceled: true } : { canceled: false, filePath: target } };
  const args = { dialog, fs, window: {}, documentsDirectory: directory, request };
  try {
    assert.equal((await saveReport(args)).path, target);
    assert.deepEqual([...await fs.readFile(target)], [...request.bytes]);
    await assert.rejects(saveReport(args), /同名檔案已存在/);
    assert.deepEqual([...await fs.readFile(target)], [...request.bytes]);
    canceled = true;
    assert.deepEqual(await saveReport(args), { canceled: true });
    await assert.rejects(saveReport({ ...args, request: { ...request, bytes: new Uint8Array([1, 2, 3, 4]) } }), /資料無效/);
    console.log('REPORT SAVE PASS: chosen path, cancel, invalid data, and existing file preserved.');
  } finally {
    if (path.dirname(path.resolve(directory)) !== path.resolve(__dirname)) throw Error('測試目錄不在 qa 內，停止清理。');
    await fs.rm(directory, { recursive: true, force: true });
  }
})().catch(error => { console.error(error); process.exitCode = 1; });
