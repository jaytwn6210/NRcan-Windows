const assert = require('assert');
const fs = require('fs');
const fsp = require('fs/promises');
const path = require('path');
const vm = require('vm');
const core = require('../../energy-import/dist/project-core.js');
const { createProjectStore } = require('../project-store.cjs');

(async () => {
  let project = core.fresh('驗證專案');
  project.batteryVoltage = '5';
  const settings = { customer: 'asus', inputVoltage: 115 };
  for (const sample of [1, 2]) {
    project = core.assign(project, 'charge', sample, { e24: '5.519', pm: '0.123' }, { name: 'charge.csv', sheet: 'WT1', system: 'WT1' }, settings);
    project = core.assign(project, 'discharge', sample, { energy: '2.500' }, { name: 'discharge.csv' }, settings);
    project = core.assign(project, 'standby', sample, { power: '0.00123' }, { name: 'standby.csv', system: 'WT1' }, settings);
  }
  assert.deepEqual(core.missing(project), []);
  assert(core.missing({ ...project, settings: { customer: null, inputVoltage: null } }).includes('客戶'));
  assert.deepEqual(core.calculatorValues(project).e24, ['5.519', '5.519', '--']);
  const replacement = core.assign(project, 'charge', 1, { e24: '5.520', pm: '0.123' }, { name: 'new.csv', system: 'WT1' }, settings);
  assert.equal(replacement.samples[0].charge.fields.e24, '5.520');
  assert.equal(replacement.samples[1].charge.fields.e24, '5.519');
  assert.throws(() => core.assign(project, 'charge', 1, {}, {}, { customer: 'other', inputVoltage: 115 }), /新專案/);

  let linked = core.fresh('來源連動');
  linked = core.assign(linked, 'charge', 1, { e24: '5.519', pm: '0.123' }, { name: 'same.csv', system: 'WT1', importSlot: 1 }, settings);
  linked = core.assign(linked, 'charge', 2, { e24: '6.520', pm: '0.124' }, { name: 'same.csv', system: 'WT2', importSlot: 2 }, settings);
  linked = core.assign(linked, 'discharge', 1, { energy: '2.500' }, { name: 'discharge.csv', importSlot: 1 }, settings);
  const cleared = core.clearSource(linked, 'charge', 1, 'same.csv');
  assert(cleared.changed);
  assert.equal(cleared.project.samples[0].charge, null, 'removing 01 file 1 clears its 04 Sample data');
  assert.equal(cleared.project.samples[1].charge.fields.e24, '6.520', 'same-named 01 file 2 remains linked');
  assert.equal(cleared.project.samples[0].discharge.fields.energy, '2.500', '02 data remains');
  assert.equal(core.clearSource(cleared.project, 'charge', 2, 'same.csv').project.samples[1].charge, null);
  const legacy = core.assign(core.fresh(), 'standby', 1, { power: '0.01' }, { name: 'old.csv', system: 'WT1' }, settings);
  assert.equal(core.clearSource(legacy, 'standby', 1, 'old.csv').project.samples[0].standby, null, 'older projects without slot metadata also clear');
  const legacySecond = core.assign(legacy, 'standby', 2, { power: '0.02' }, { name: 'old.csv', system: 'WT2' }, settings);
  assert.equal(core.clearSource(legacySecond, 'standby', 1, 'old.csv', 'old.csv').project.samples[1].standby.fields.power, '0.02', 'same-named older WT2 remains');

  project.rawData = 'PRIVATE RAW CONTENT';
  project.samples[0].charge.rawData = 'PRIVATE RAW CONTENT';
  const directory = await fsp.mkdtemp(path.join(__dirname, 'project-store-test-'));
  try {
    const store = createProjectStore(directory);
    await store.save(project);
    const saved = await store.load(project.id);
    assert.equal(saved.name, '驗證專案');
    assert.equal(saved.samples[0].charge.fields.e24, '5.519');
    assert(!JSON.stringify(saved).includes('PRIVATE RAW CONTENT'));
    assert.equal((await store.list()).length, 1);
    const next = core.fresh('新資料集');
    next.settings = { customer: 'other', inputVoltage: 5 };
    await store.save(next);
    assert.equal((await store.list()).length, 2);
    assert.equal((await store.load(project.id)).samples[0].charge.fields.e24, '5.519');
    assert.equal((await store.load(next.id)).settings.customer, 'other');
    await assert.rejects(store.save({ schemaVersion: 99 }), /格式/);
    assert.equal((await store.load(project.id)).samples[0].charge.fields.e24, '5.519');
  } finally {
    if (path.dirname(path.resolve(directory)) !== path.resolve(__dirname)) throw Error('測試目錄不在 qa 內，停止清理。');
    await fsp.rm(directory, { recursive: true, force: true });
  }

  const context = { Blob, TextEncoder, TextDecoder, Uint8Array, console, setTimeout, nrcanProject: core };
  vm.runInNewContext(fs.readFileSync(path.resolve(__dirname, '../../energy-import/dist/vendor/docx.iife.js'), 'utf8'), context);
  vm.runInNewContext(fs.readFileSync(path.resolve(__dirname, '../../energy-import/dist/project-report.js'), 'utf8'), context);
  vm.runInNewContext(fs.readFileSync(path.resolve(__dirname, '../../energy-import/dist/vendor/xlsx.full.min.js'), 'utf8'), context);
  const options = {
    labels: Object.fromEntries(core.pages.map(page => [page, Object.fromEntries(core.fieldIds[page].map(id => [id, id]))])),
    backend: {
      usage: { productClass: '3', sampleQuantity: 2 }, activeEquation: 'i',
      averages: { eb: '2.500', e24: '5.519', pm: '0.123', psb: '0.00123' },
      sampling: { mean: 0.123, stdev: 0.01, ucl: 0.13, ucl105: 0.12 },
      represented: { higher: 0.123, represented: 0.13, maximum: 1.42 },
      uecByEquation: { i: [0.123, 0.124, null], ii: [0.223, 0.224, null] }
    },
    formatNumber: value => Number.isFinite(value) ? value.toFixed(9) : '—',
    verdict: 'PASS', worksheet: [{ group: 'MEASUREMENT', label: 'E24 / Sample 1', text: '5.519' }]
  };
  const blob = await context.nrcanReport.generate(core.normalize(project), options);
  assert(blob.size > 5000);
  const zip = context.XLSX.CFB.read(new Uint8Array(await blob.arrayBuffer()), { type: 'array' });
  const documentIndex = zip.FullPaths.findIndex(name => name === 'Root Entry/word/document.xml');
  assert(documentIndex >= 0);
  const xml = new TextDecoder().decode(zip.FileIndex[documentIndex].content);
  assert(xml.includes('驗證專案') && xml.includes('5.519') && xml.includes('Battery Charger Calculator'));
  console.log('PASS: sample replacement, whitelist storage, failed-save preservation, and offline DOCX generation.');
})().catch(error => { console.error(error); process.exitCode = 1; });
