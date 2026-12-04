(function (root) {
  'use strict';
  const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  function templateBytes() {
    if (!root.nrcanTdsTemplateBase64) throw Error('TDS Word 範本未載入。');
    const binary = atob(root.nrcanTdsTemplateBase64);
    return Uint8Array.from(binary, character => character.charCodeAt(0));
  }
  function text(value) { return String(value ?? '').trim() || '--'; }
  function pageValues(page, entry) {
    const fields = entry?.fields || {};
    const ids = page === 'charge' ? chargeFields.slice(0, 21).map(([id]) => id) : page === 'discharge' ? ['energy', 'date', 'duration', 'current', 'note'] : ['date', 'duration', 'power', 'uncertainty', 'cf', 'pf', 'mcr', 'upc', 'uma', 'upcMeasured', 'judgment', 'note'];
    return ids.map(id => {
      let value = text(fields[id]);
      if (page === 'discharge' && id === 'note' && value !== '--' && fields.end && !/End time:/i.test(value)) value += '； End time: ' + text(fields.end);
      return { id, label: id, text: value };
    });
  }
  function generate(input, options) {
    const project = root.nrcanProject.normalize(input);
    let bytes = templateBytes();
    for (const page of ['charge', 'discharge', 'standby']) {
      for (let sample = 1; sample <= 3; sample++) {
        bytes = patchChargeWord(bytes, sample, pageValues(page, project.samples[sample - 1][page]), page);
      }
    }
    const worksheet = options.worksheet.map(item => ({ ...item }));
    for (let sample = 1; sample <= 3; sample++) {
      const slot = project.samples[sample - 1];
      if (slot.charge || slot.discharge || slot.standby) continue;
      for (const item of worksheet) if (item.label.endsWith(` / Sample ${sample}`)) item.text = '--';
    }
    bytes = patchCalculatorWord(bytes, worksheet);
    return Promise.resolve(new Blob([bytes], { type: mime }));
  }
  root.nrcanReport = { generate };
})(globalThis);
