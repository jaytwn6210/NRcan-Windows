(function () {
  'use strict';
  const core = globalThis.nrcanProject;
  if (!core || !globalThis.nrcanReport) throw Error('測試專案元件未載入。');
  const desktop = window.desktopProjects || null;
  let project = core.fresh();
  const saveTimers = new Map();
  let saveQueue = Promise.resolve();
  let selectedSystem = '';
  let switchingSettings = false;
  let reportBusy = false;

  const panel = document.createElement('section');
  panel.className = 'project-panel';
  panel.setAttribute('aria-label', '測試專案');
  const title = document.createElement('h3');
  title.textContent = '測試專案';
  const projectSelect = document.createElement('select');
  projectSelect.setAttribute('aria-label', '切換測試專案');
  projectSelect.hidden = !desktop;
  const name = document.createElement('input');
  name.type = 'text';
  name.maxLength = 80;
  name.dataset.autoAdvance = 'off';
  name.placeholder = '專案名稱';
  name.setAttribute('aria-label', '專案名稱');
  const sample = document.createElement('select');
  sample.setAttribute('aria-label', '指派的 Sample');
  for (let index = 1; index <= 3; index++) sample.add(new Option(`Sample ${index}`, String(index)));
  const system = document.createElement('select');
  system.setAttribute('aria-label', '指派的 WT 系統');
  const dischargeSource = document.createElement('select');
  dischargeSource.setAttribute('aria-label', '02 放電資料來源');
  dischargeSource.add(new Option('檔案 1', '1'));
  dischargeSource.add(new Option('檔案 2', '2'));
  const capture = document.createElement('button');
  capture.type = 'button';
  capture.textContent = '將本頁結果加入 Sample';
  const useProject = document.createElement('button');
  useProject.type = 'button';
  useProject.textContent = '05 使用專案資料';
  const preview = document.createElement('button');
  preview.type = 'button';
  preview.textContent = '預覽報告';
  const report = document.createElement('button');
  report.type = 'button';
  report.textContent = '創建表格';
  report.className = 'primary';
  report.setAttribute('aria-label', '創建表格：產生 TDS Word');
  const newProject = document.createElement('button');
  newProject.type = 'button';
  newProject.textContent = '新專案';
  const exportProject = document.createElement('button');
  exportProject.type = 'button';
  exportProject.textContent = '下載專案檔';
  const importProject = document.createElement('button');
  importProject.type = 'button';
  importProject.textContent = '匯入專案檔';
  const projectFile = document.createElement('input');
  projectFile.type = 'file';
  projectFile.accept = '.json,application/json';
  projectFile.hidden = true;
  const summary = document.createElement('div');
  summary.className = 'project-summary';
  const message = document.createElement('div');
  message.className = 'project-message';
  message.setAttribute('role', 'status');
  message.setAttribute('aria-live', 'polite');
  const row = (...children) => {
    const box = document.createElement('div');
    box.className = 'project-row';
    box.append(...children);
    return box;
  };
  panel.append(title, projectSelect, name, row(sample, system, dischargeSource), capture, useProject, summary, row(preview, report), row(newProject, exportProject), importProject, projectFile, message);
  const reportBox = document.createElement('section');
  reportBox.className = 'nav-import backend-report-box';
  reportBox.setAttribute('aria-label', '創建 TDS 表格');
  const reportStatus = document.createElement('div');
  reportStatus.className = 'nav-import-status';
  reportStatus.textContent = '內建 TDS 範本';
  const historyControls = document.createElement('details');
  historyControls.className = 'backend-project-history';
  historyControls.hidden = !desktop;
  const historyTitle = document.createElement('summary');
  historyTitle.textContent = '切換舊資料';
  importProject.textContent = '載入舊資料';
  importProject.hidden = !!desktop;
  historyControls.append(historyTitle, projectSelect, importProject, projectFile);
  reportBox.append(reportStatus, report, historyControls, message);
  const previewDialog = document.createElement('dialog');
  previewDialog.className = 'project-preview';
  document.body.append(previewDialog);
  $('export-button').textContent = '寫入既有 Word（選用）';

  function notify(text, error = false) {
    message.textContent = text;
    message.classList.toggle('error', error);
  }
  function hasCaptured() {
    return project.samples.some(slot => core.pages.some(page => !!slot[page]));
  }
  function updatePanel() {
    if (document.activeElement !== name) name.value = project.name;
    reportBox.classList.remove('is-locked');
    reportBox.removeAttribute('aria-disabled');
    reportStatus.textContent = '內建 TDS 範本';
    report.disabled = reportBusy;
    historyControls.inert = false;
    const page = current;
    const sourcePage = core.pages.includes(page);
    const systems = sourcePage && page !== 'discharge' ? [...new Set([...detectWTSystems(state[page].book, page === 'charge'), ...(state[page].second?.book ? ['WT2'] : [])])] : [];
    const previous = selectedSystem;
    system.replaceChildren(new Option('選擇 WT', ''), ...systems.map(value => new Option(value, value)));
    selectedSystem = systems.includes(previous) ? previous : systems.length === 1 ? systems[0] : '';
    system.value = selectedSystem;
    system.hidden = !sourcePage || page === 'discharge';
    dischargeSource.hidden = page !== 'discharge';
    capture.disabled = !sourcePage || !configurationComplete() || !(page === 'discharge' ? window.dischargeFileSource(Number(dischargeSource.value)).book : state[page].book || state[page].second?.book);
    capture.textContent = sourcePage ? `將 ${page === 'charge' ? '01' : page === 'discharge' ? '02' : '03'} 結果加入 Sample ${sample.value}` : '切換至 01–03 指派 Sample';
    useProject.disabled = !hasCaptured();
    summary.textContent = project.samples.map((slot, index) => `S${index + 1}：${slot.charge ? '01✓' : '01—'} ${slot.discharge ? '02✓' : '02—'} ${slot.standby ? '03✓' : '03—'}`).join('  ·  ');
    const optionalImport = document.querySelector('.test-nav-item[data-page="calculator"] .nav-import, .test-nav-item[data-page="backend"] .nav-import');
    const optionalPick = optionalImport?.querySelector('.nav-import-actions .primary');
    if (optionalPick) optionalPick.textContent = '匯入舊 Word（選用）';
    if (page === 'backend') {
      const importBox = document.querySelector('.test-nav-item[data-page="backend"]>.nav-import');
      if (importBox) {
        const paired = document.createElement('div');
        paired.className = 'backend-import-row';
        importBox.before(paired);
        paired.append(importBox, reportBox);
      }
    }
    const calculatorHelp = document.querySelector('.sidebar-calculator-setup p');
    if (calculatorHelp) calculatorHelp.textContent = '此電壓用於專案計算；舊 Word 匯入為選用。';
    if (!desktop) exportProject.title = 'HTML 版請下載專案檔，日後可重新匯入。';
  }
  function syncCalculator() {
    const hasData = hasCaptured();
    state.calculator.batteryVoltage = project.batteryVoltage;
    state.calculator.book = hasData ? { kind: 'calculator-docx', source: 'project', values: core.calculatorValues(project) } : null;
    state.calculator.file = hasData ? { name: '專案結果（內部連動）', size: 0 } : null;
    render();
  }
  window.nrcanProjectSourceRemoved = function (page, importSlot, filename) {
    const otherFilename = importSlot === 1 ? state[page].second?.file?.name : state[page].file?.name;
    const result = core.clearSource(project, page, importSlot, filename, otherFilename);
    if (!result.changed) { render(); return; }
    project = result.project;
    syncCalculator();
    scheduleSave();
    notify(`已同步清除 04 中來自 ${page === 'charge' ? '01' : page === 'discharge' ? '02' : '03'} 檔案 ${importSlot} 的資料。`);
  };
  function clearCurrentImports() {
    for (const page of core.pages) {
      state[page].book = null;
      state[page].file = null;
      state[page].sheet = 0;
      state[page].error = '';
    }
    const second = state.discharge.second;
    if (second) { second.book = null; second.file = null; second.sheet = 0; second.error = ''; }
    for (const page of ['charge', 'standby']) {
      const slot = state[page].second;
      if (slot) { slot.book = null; slot.file = null; slot.sheet = 0; slot.error = ''; }
    }
  }
  async function refreshProjectList() {
    if (!desktop) return;
    const list = await desktop.list();
    projectSelect.replaceChildren(...list.map(item => new Option(`${item.name} · ${item.updatedAt.slice(0, 16).replace('T', ' ')}`, item.id)));
    projectSelect.value = project.id;
  }
  async function persistCurrent() {
    if (!desktop) return;
    clearTimeout(saveTimers.get(project.id));
    saveTimers.delete(project.id);
    await saveQueue.catch(() => {});
    await desktop.save(core.normalize(project));
  }
  function scheduleSave() {
    project.updatedAt = new Date().toISOString();
    if (!desktop) return;
    const snapshot = core.normalize(project);
    clearTimeout(saveTimers.get(snapshot.id));
    saveTimers.set(snapshot.id, setTimeout(() => {
      saveTimers.delete(snapshot.id);
      saveQueue = saveQueue.catch(() => {}).then(() => desktop.save(snapshot)).then(async saved => {
        if (project.id === saved.id) project.updatedAt = saved.updatedAt;
        await refreshProjectList();
        if (project.id === saved.id) notify('專案已自動儲存。');
      }).catch(error => notify(`專案儲存失敗：${error.message}`, true));
    }, 400));
  }
  function applyProject(next) {
    clearCurrentImports();
    project = core.normalize(next);
    testSettings.customer = project.settings.customer;
    testSettings.inputVoltage = project.settings.inputVoltage;
    for (const option of document.querySelectorAll('input[name="customer-option"]')) option.checked = option.value === testSettings.customer;
    for (const option of document.querySelectorAll('input[name="input-voltage"]')) option.checked = Number(option.value) === testSettings.inputVoltage;
    syncCalculator();
    updatePanel();
  }
  function fileDownload(data, filename, type) {
    const url = URL.createObjectURL(new Blob([data], { type }));
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = filename;
    anchor.hidden = true;
    document.body.append(anchor);
    anchor.click();
    anchor.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }
  function safeName() { return project.name.replace(/[\\/:*?"<>|]/g, '_').slice(0, 60) || '測試專案'; }
  function restoreSettings(settings) {
    testSettings.customer = settings.customer;
    testSettings.inputVoltage = settings.inputVoltage;
    for (const option of document.querySelectorAll('input[name="customer-option"]')) option.checked = option.value === settings.customer;
    for (const option of document.querySelectorAll('input[name="input-voltage"]')) option.checked = Number(option.value) === settings.inputVoltage;
    render();
  }
  async function switchSettings(settings) {
    const old = core.normalize(project);
    try {
      if (desktop) await persistCurrent();
      else fileDownload(JSON.stringify(old, null, 2), `${safeName()}-切換前.json`, 'application/json');
      const next = core.fresh(`測試 ${new Date().toLocaleString('zh-TW', { hour12: false })}`);
      next.settings = settings;
      if (desktop) next.updatedAt = (await desktop.save(next)).updatedAt;
      applyProject(next);
      if (desktop) await refreshProjectList();
      notify(desktop ? '已保存舊資料並建立新測試資料集；可在 04 頁切換舊資料。' : '已下載舊資料的專案檔，並建立新測試資料集。');
    } catch (error) {
      restoreSettings(old.settings);
      notify(`切換失敗，原資料仍保留：${error.message}`, true);
    } finally { switchingSettings = false; }
  }
  function reportOptions() {
    const values = core.calculatorValues(project);
    const chain = calculatorBackendChain(values, project.batteryVoltage);
    const verdict = calculatorVerdict(chain.represented.higher, chain.represented.represented, chain.represented.maximum);
    return {
      labels: {
        charge: Object.fromEntries(chargeFields.slice(0, 21).map(([id, label]) => [id, chargeReportLabels[id] || label])),
        discharge: Object.fromEntries(extraReports.discharge.fields.map(([id, label]) => [id, label])),
        standby: Object.fromEntries(extraReports.standby.fields.map(([id, label]) => [id, label]))
      },
      backend: chain, verdict,
      formatNumber: value => Number.isFinite(value) ? calculatorRoundedText(value, 9) : '—',
      worksheet: wordCalculatorValues()
    };
  }
  function validateReport() { return reportOptions(); }

  sample.onchange = updatePanel;
  dischargeSource.onchange = updatePanel;
  system.onchange = () => { selectedSystem = system.value; };
  name.oninput = () => { project.name = name.value.slice(0, 80); scheduleSave(); };
  capture.onclick = () => {
    try {
      const page = current, number = Number(sample.value), systemValue = page === 'discharge' ? '' : selectedSystem;
      const source = page === 'discharge' ? window.dischargeFileSource(Number(dischargeSource.value)) : window.wtFileSource?.(page, systemValue) || state[page];
      if (!core.pages.includes(page) || !source.book) throw Error('請先匯入此頁量測檔。');
      if (page !== 'discharge' && !systemValue) throw Error('請先選擇 WT1 或 WT2。');
      const fields = page === 'discharge' ? Object.fromEntries(Object.entries(extractExtraReport('discharge', { ...source, cutoffVoltage: state.discharge.cutoffVoltage })).map(([id, value]) => [id, value?.text || ''])) : Object.fromEntries(wordChargeValues(page, number, systemValue).map(item => [item.id, item.text]));
      const required = page === 'charge' ? ['e24', 'pm'] : page === 'discharge' ? ['energy'] : ['power'];
      if (required.some(id => !core.validNumber(fields[id]))) throw Error('此筆測試尚未取得有效的必要數值，未取代原有 Sample。');
      const sheet = source.book.SheetNames[source.sheet] || '';
      project = core.assign(project, page, number, fields, {
        name: source.file?.name || '', sheet, system: systemValue,
        importSlot: source === state[page].second ? 2 : page === 'discharge' ? Number(dischargeSource.value) : 1,
        cutoffVoltage: page === 'discharge' ? state.discharge.cutoffVoltage : ''
      }, testSettings);
      syncCalculator();
      scheduleSave();
      notify(`已將 ${page === 'charge' ? '01' : page === 'discharge' ? '02' : '03'} 的結果寫入 Sample ${number}。`);
    } catch (error) { notify(error.message, true); }
  };
  window.addEventListener('nrcan:discharge-imported', event => {
    const slot = Number(event.detail?.slot);
    try {
      const source = window.dischargeFileSource(slot);
      const result = extractExtraReport('discharge', { ...source, cutoffVoltage: state.discharge.cutoffVoltage });
      if (!source.book || !core.validNumber(result.energy?.text)) throw Error('放電能量尚未有效，未寫入專案。');
      const fields = Object.fromEntries(['energy', 'date', 'duration', 'current', 'note', 'end'].map(id => [id, result[id]?.text || '']));
      project = core.assign(project, 'discharge', slot, fields, {
        name: source.file?.name || '', sheet: source.book.SheetNames[source.sheet] || '',
        importSlot: slot,
        cutoffVoltage: state.discharge.cutoffVoltage
      }, testSettings);
      syncCalculator();
      scheduleSave();
      notify(`檔案 ${slot} 的 02 結果已自動加入 Sample ${slot}。`);
    } catch (error) { notify(`檔案 ${slot} 未加入專案：${error.message}`, true); }
  });
  window.addEventListener('nrcan:wt2-imported', event => {
    const page = event.detail?.page;
    if (!['charge', 'standby'].includes(page)) return;
    try {
      const source = state[page].second;
      const fields = Object.fromEntries(wordChargeValues(page, 2, 'WT2').map(item => [item.id, item.text]));
      const required = page === 'charge' ? ['e24', 'pm'] : ['power'];
      if (required.some(id => !core.validNumber(fields[id]))) throw Error('必要數值尚未有效，原有 Sample 2 已保留。');
      project = core.assign(project, page, 2, fields, {
        name: source.file?.name || '', sheet: source.book.SheetNames[source.sheet] || '', system: 'WT2', importSlot: 2
      }, testSettings);
      syncCalculator();
      scheduleSave();
      notify(`${page === 'charge' ? '01' : '03'} WT2 已自動連動 Sample 2。`);
    } catch (error) { notify(`WT2 未加入專案：${error.message}`, true); }
  });
  const projectRemove = removeImportedFile;
  removeImportedFile = function (target = current) {
    const filename = state[target]?.file?.name;
    const hadBook = !!state[target]?.book;
    const result = projectRemove(target);
    if (target === 'discharge' && hadBook) window.nrcanProjectSourceRemoved(target, 1, filename);
    return result;
  };
  const projectImport = importFile;
  importFile = async function (file, target = current) {
    const result = await projectImport(file, target);
    if (!['charge', 'standby'].includes(target) || !file || state[target].file !== file) return result;
    const source = state[target];
    const systems = detectWTSystems(source.book, target === 'charge');
    const updated = [];
    for (const systemName of systems) {
      const number = Number(systemName.slice(2));
      if (![1, 2].includes(number)) continue;
      try {
        const fields = Object.fromEntries(wordChargeValues(target, number, systemName).map(item => [item.id, item.text]));
        const required = target === 'charge' ? ['e24', 'pm'] : ['power'];
        if (required.some(id => !core.validNumber(fields[id]))) continue;
        project = core.assign(project, target, number, fields, {
          name: source.file?.name || '', sheet: source.book.SheetNames[source.sheet] || '', system: systemName, importSlot: 1
        }, testSettings);
        updated.push(number);
      } catch (error) { notify(`${target === 'charge' ? '01' : '03'} ${systemName} 未加入專案：${error.message}`, true); }
    }
    if (updated.length) {
      syncCalculator();
      scheduleSave();
      notify(`${target === 'charge' ? '01' : '03'} 已自動連動 Sample ${updated.join('、')}；04／05 數值已更新。`);
    }
    return result;
  };
  useProject.onclick = () => { syncCalculator(); notify('05 已改用專案中的 01–03 結果。'); };
  newProject.onclick = () => {
    if (!desktop && hasCaptured() && !window.confirm('目前 HTML 專案尚未自動保存。建立新專案前是否已下載專案檔？')) return;
    const selected = { customer: testSettings.customer, inputVoltage: testSettings.inputVoltage };
    project = core.fresh();
    project.settings = selected;
    project.batteryVoltage = '';
    syncCalculator();
    scheduleSave();
    notify('已建立新專案。');
  };
  exportProject.onclick = () => {
    try {
      fileDownload(JSON.stringify(core.normalize(project), null, 2), `${safeName()}-專案.json`, 'application/json');
      notify('已下載只含必要數值的專案檔。');
    } catch (error) { notify(error.message, true); }
  };
  importProject.onclick = () => projectFile.click();
  projectFile.onchange = async () => {
    const file = projectFile.files?.[0];
    projectFile.value = '';
    if (!file) return;
    try {
      if (file.size > 128 * 1024) throw Error('專案檔超過 128 KB。');
      const loaded = core.normalize(JSON.parse(await file.text()));
      if (loaded.id !== project.id && hasCaptured()) {
        if (desktop) await persistCurrent();
        else fileDownload(JSON.stringify(core.normalize(project), null, 2), `${safeName()}-切換前.json`, 'application/json');
      }
      applyProject(loaded);
      scheduleSave();
      notify(`已載入「${project.name}」。`);
    } catch (error) { notify(`無法匯入專案：${error.message}`, true); }
  };
  projectSelect.onchange = async () => {
    const targetId = projectSelect.value;
    try {
      if (targetId === project.id) return;
      await persistCurrent();
      const loaded = await desktop.load(targetId);
      if (!loaded) throw Error('找不到專案檔。');
      applyProject(loaded);
      notify(`已切換至「${project.name}」。`);
    } catch (error) { projectSelect.value = project.id; notify(error.message, true); }
  };
  preview.onclick = () => {
    const missing = core.missing(project), values = core.calculatorValues(project);
    previewDialog.replaceChildren();
    const heading = document.createElement('h2');
    heading.textContent = `${project.name}｜報告預覽`;
    const info = document.createElement('p');
    info.textContent = missing.length ? `尚未完成：${missing.join('；')}` : '必要數值已齊全，可匯出正式 Word。';
    const table = document.createElement('table');
    for (const [label, key] of [['放電能量 Eb', 'eb'], ['充電能量 E24', 'e24'], ['維持功率 Pm', 'pm'], ['待機功率 Psb', 'psb']]) {
      const row = table.insertRow();
      for (const text of [label, ...values[key]]) row.insertCell().textContent = text;
    }
    const close = document.createElement('button');
    close.type = 'button';
    close.textContent = '關閉';
    close.onclick = () => previewDialog.close();
    previewDialog.append(heading, info, table, close);
    previewDialog.showModal();
  };
  report.onclick = async () => {
    if (reportBusy) return;
    reportBusy = true;
    report.disabled = true;
    try {
      syncCalculator();
      const options = validateReport();
      const filename = `${safeName()}-TDS.docx`;
      let saveHandle = null;
      if (!window.desktopReports?.save && typeof window.showSaveFilePicker === 'function') {
        try {
          saveHandle = await window.showSaveFilePicker({
            suggestedName: filename,
            types: [{ description: 'Word 文件', accept: { 'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'] } }]
          });
        } catch (error) {
          if (error.name === 'AbortError') { notify('已取消儲存。'); return; }
          if (!['SecurityError', 'NotAllowedError'].includes(error.name)) throw error;
        }
      }
      const blob = await globalThis.nrcanReport.generate(core.normalize(project), options);
      if (window.desktopReports?.save) {
        const result = await window.desktopReports.save({ filename, bytes: new Uint8Array(await blob.arrayBuffer()) });
        notify(result.canceled ? '已取消儲存。' : `Word 表格已儲存至：${result.path}`);
      } else if (saveHandle) {
        const writer = await saveHandle.createWritable();
        try { await writer.write(blob); await writer.close(); }
        catch (error) { await writer.abort().catch(() => {}); throw error; }
        notify(`Word 表格已儲存為：${saveHandle.name}`);
      } else {
        fileDownload(blob, filename, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
        notify('已交由瀏覽器下載；儲存位置依瀏覽器的下載設定。');
      }
    } catch (error) { notify(error.message, !error.incomplete); }
    finally { reportBusy = false; updatePanel(); }
  };
  document.addEventListener('input', event => {
    if (event.target.id === 'sidebar-calculator-battery-voltage') {
      project.batteryVoltage = event.target.value.slice(0, 32);
      updatePanel();
      scheduleSave();
    }
  });
  document.addEventListener('change', event => {
    if (!event.target.matches('input[name="customer-option"], input[name="input-voltage"]')) return;
    if (switchingSettings) { restoreSettings(project.settings); return; }
    if (hasCaptured() && (project.settings.customer !== testSettings.customer || project.settings.inputVoltage !== testSettings.inputVoltage)) {
      switchingSettings = true;
      void switchSettings({ customer: testSettings.customer, inputVoltage: testSettings.inputVoltage });
    } else {
      project.settings = { customer: testSettings.customer, inputVoltage: testSettings.inputVoltage };
      scheduleSave();
    }
  });
  const originalRender = render;
  render = function (...args) { const result = originalRender(...args); updatePanel(); return result; };
  updatePanel();
  if (desktop) desktop.list().then(async list => {
    if (list.length) {
      const latest = await desktop.load(list[0].id);
      if (latest) applyProject(latest);
    }
    await refreshProjectList();
    notify(list.length ? `已恢復「${project.name}」。` : '新專案將自動保存。');
  }).catch(error => notify(`無法讀取專案：${error.message}`, true));
  else notify('');
})();
