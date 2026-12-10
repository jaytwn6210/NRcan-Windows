(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.nrcanProject = api;
})(globalThis, function () {
  'use strict';
  const schemaVersion = 1;
  const fieldIds = {
    charge: ['voltage', 'frequency', 'thd', 'cf', 'dischargeStart', 'dischargeEnd', 'start', 'initial', 'final', 'duration', 'pm', 'e24', 'average', 'uncertainty', 'powerCf', 'powerPf', 'mcr', 'upc', 'uma', 'upcMeasured', 'judgment'],
    discharge: ['energy', 'date', 'duration', 'current', 'note', 'end'],
    standby: ['date', 'duration', 'power', 'uncertainty', 'cf', 'pf', 'mcr', 'upc', 'uma', 'upcMeasured', 'judgment', 'note']
  };
  const pages = Object.keys(fieldIds);
  const short = (value, length) => String(value ?? '').trim().slice(0, length);
  const validNumber = value => value != null && String(value).trim() !== '' && Number.isFinite(Number(String(value).replace(/,/g, '')));
  function fresh(name = '新測試專案') {
    const id = typeof crypto !== 'undefined' && crypto.randomUUID ? crypto.randomUUID() : `project-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
    return {
      schemaVersion, id, name: short(name, 80) || '新測試專案',
      createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(),
      settings: { customer: null, inputVoltage: null }, batteryVoltage: '',
      samples: [1, 2, 3].map(() => ({ charge: null, discharge: null, standby: null }))
    };
  }
  function normalize(input) {
    if (!input || input.schemaVersion !== schemaVersion || !/^[a-z0-9-]{8,80}$/i.test(String(input.id || '')) || !Array.isArray(input.samples) || input.samples.length !== 3) throw Error('專案檔格式或版本不正確。');
    const date = value => /^\d{4}-\d\d-\d\dT/.test(String(value || '')) ? String(value).slice(0, 35) : new Date().toISOString();
    const project = {
      schemaVersion, id: input.id, name: short(input.name, 80) || '未命名專案',
      createdAt: date(input.createdAt), updatedAt: date(input.updatedAt),
      settings: {
        customer: ['asus', 'other'].includes(input.settings?.customer) ? input.settings.customer : null,
        inputVoltage: [115, 5].includes(input.settings?.inputVoltage) ? input.settings.inputVoltage : null
      },
      batteryVoltage: short(input.batteryVoltage, 32),
      samples: []
    };
    for (const slot of input.samples) {
      const clean = {};
      for (const page of pages) {
        const entry = slot?.[page];
        if (!entry) { clean[page] = null; continue; }
        const fields = {};
        for (const id of fieldIds[page]) fields[id] = short(entry.fields?.[id], 200);
        const source = entry.source || {};
        clean[page] = {
          fields,
          source: {
            name: short(source.name, 200), sheet: short(source.sheet, 100),
            system: ['WT1', 'WT2'].includes(source.system) ? source.system : '',
            importSlot: [1, 2].includes(Number(source.importSlot)) ? Number(source.importSlot) : null,
            cutoffVoltage: short(source.cutoffVoltage, 32), importedAt: date(source.importedAt)
          }
        };
      }
      project.samples.push(clean);
    }
    return project;
  }
  function assign(project, page, sample, fields, source, settings) {
    if (!pages.includes(page) || ![1, 2, 3].includes(sample)) throw Error('測試項目或 Sample 編號不正確。');
    if (!['asus', 'other'].includes(settings.customer) || ![115, 5].includes(settings.inputVoltage)) throw Error('請先選擇客戶與輸入電壓。');
    const next = normalize(project);
    const hasValues = next.samples.some(slot => pages.some(key => !!slot[key]));
    if (hasValues && (next.settings.customer !== settings.customer || next.settings.inputVoltage !== settings.inputVoltage)) throw Error('此專案已有不同客戶或輸入電壓的資料，請建立新專案。');
    next.settings = { customer: settings.customer, inputVoltage: settings.inputVoltage };
    next.samples[sample - 1][page] = {
      fields: Object.fromEntries(fieldIds[page].map(id => [id, short(fields[id], 200)])),
      source: {
        name: short(source.name, 200), sheet: short(source.sheet, 100), system: source.system || '',
        importSlot: [1, 2].includes(Number(source.importSlot)) ? Number(source.importSlot) : null,
        cutoffVoltage: short(source.cutoffVoltage, 32), importedAt: new Date().toISOString()
      }
    };
    next.updatedAt = new Date().toISOString();
    return normalize(next);
  }
  function calculatorValues(project) {
    const clean = normalize(project), read = (page, field, index) => clean.samples[index][page]?.fields[field] || '--';
    return {
      eb: [0, 1, 2].map(i => read('discharge', 'energy', i)),
      e24: [0, 1, 2].map(i => read('charge', 'e24', i)),
      pm: [0, 1, 2].map(i => read('charge', 'pm', i)),
      psb: [0, 1, 2].map(i => read('standby', 'power', i)),
      duration: ['24', '24', '24'], off: ['--', '--', '--'], found: {}
    };
  }
  function clearSource(project, page, importSlot, filename, otherSourceFilename = '') {
    if (!pages.includes(page) || ![1, 2].includes(importSlot)) throw Error('來源位置不正確。');
    const next = normalize(project);
    let changed = false;
    for (const [index, sample] of next.samples.entries()) {
      const entry = sample[page];
      if (!entry) continue;
      const source = entry.source;
      const legacyMatch = source.importSlot === null && filename && source.name === filename &&
        (otherSourceFilename !== filename || (page === 'discharge' ? index + 1 === importSlot : source.system === 'WT' + importSlot));
      if (source.importSlot === importSlot || legacyMatch) {
        sample[page] = null;
        changed = true;
      }
    }
    if (changed) next.updatedAt = new Date().toISOString();
    return { project: next, changed };
  }
  function missing(project) {
    const clean = normalize(project), values = calculatorValues(clean), absent = [];
    if (!clean.settings.customer) absent.push('客戶');
    if (!clean.settings.inputVoltage) absent.push('輸入電壓');
    if (!validNumber(clean.batteryVoltage) || Number(clean.batteryVoltage) <= 0) absent.push('Battery Voltage');
    let complete = 0;
    for (let index = 0; index < 3; index++) {
      const fields = ['eb', 'e24', 'pm', 'psb'];
      const present = fields.filter(field => validNumber(values[field][index]));
      if (present.length === fields.length) complete++;
      else if (present.length) absent.push(`Sample ${index + 1}：缺少 ${fields.filter(field => !present.includes(field)).join('、')}`);
    }
    if (complete < 2) absent.push('至少需要 2 組完整 Sample（每組需有 01 E24／Pm、02 Eb、03 Psb）');
    return absent;
  }
  return { schemaVersion, fieldIds, pages, fresh, normalize, assign, clearSource, calculatorValues, missing, validNumber };
});
