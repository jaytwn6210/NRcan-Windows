const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const core = require('../../energy-import/dist/project-core.js');
const root = path.resolve(__dirname, '../../energy-import/dist');
const context = vm.createContext({ Blob, Uint8Array, TextEncoder, TextDecoder, atob, console, nrcanProject: core });
for (const file of ['vendor/xlsx.full.min.js', 'results.js', 'word-write.js', 'tds-template.js', 'tds-report.js']) {
  vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), context, { filename: file });
}
let project = core.fresh('TDS QA');
project.batteryVoltage = '5';
const settings = { customer: 'asus', inputVoltage: 115 };
for (const sample of [1, 2]) {
  project = core.assign(project, 'charge', sample, { e24: sample === 1 ? '5.511' : '5.526', pm: '0.123' }, { name: 'charge.csv', system: `WT${sample}` }, settings);
  project = core.assign(project, 'discharge', sample, { energy: sample === 1 ? '11.081' : '11.585', note: 'Start time: 11:52:25', end: '15:36:16' }, { name: 'discharge.csv' }, settings);
  project = core.assign(project, 'standby', sample, { power: '0.003' }, { name: 'standby.csv', system: `WT${sample}` }, settings);
}
const sampleThreeRows = new Set([7, 10, 13, 16, 19, 22, 25, 28, 31, 34]);
const worksheet = Array.from({ length: 47 }, (_, index) => ({ group: 'QA', label: sampleThreeRows.has(index) ? `Field ${index} / Sample 3` : `Field ${index}`, text: '9' }));
(async () => {
  const blob = await context.nrcanReport.generate(project, { worksheet });
  assert(blob.size > 15000);
  const bytes = new Uint8Array(await blob.arrayBuffer());
  const zip = context.XLSX.CFB.read(bytes, { type: 'array' });
  const index = zip.FullPaths.findIndex(name => name === 'Root Entry/word/document.xml');
  assert(index >= 0);
  const xml = new TextDecoder().decode(zip.FileIndex[index].content);
  for (const value of ['5.511', '5.526', '11.081', '11.585', '0.003', 'Start time: 11:52:25', '--']) assert(xml.includes(value), value);
  assert(!xml.includes('NRcan CEC DOE 節能測試報告'));
  const output = path.join(__dirname, 'tds-verification', 'sample-output.docx');
  fs.mkdirSync(path.dirname(output), { recursive: true });
  fs.writeFileSync(output, bytes);
  console.log(`TDS REPORT PASS: template fields, two Samples, blank third Sample, ${bytes.length} bytes`);
})().catch(error => { console.error(error); process.exitCode = 1; });
