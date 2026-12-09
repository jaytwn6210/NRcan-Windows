(function () {
  'use strict';
  const pages = { charge: '01 充電24小時', standby: '03 待機10分鐘' };
  for (const page of Object.keys(pages)) state[page].second = { book: null, file: null, sheet: 0, error: '', busy: false };
  const source = (page, system) => system === 'WT2' && state[page].second?.book ? state[page].second : state[page];
  window.wtFileSource = source;
  const singleSystem = (book, page) => {
    const systems = detectWTSystems(book, page === 'charge');
    if (systems.length !== 1) throw Error(systems.length ? '檔案 2 只能包含一套 WT 資料。' : '檔案 2 找不到 WT1 或 WT2 量測欄位。');
    return systems[0];
  };

  const previousChargeReport = getChargeReport;
  getChargeReport = function (s, system = null) {
    if (s !== state.charge || system !== 'WT2' || !s.second?.book) return previousChargeReport(s, system);
    const second = s.second;
    const actualSystem = singleSystem(second.book, 'charge');
    second.manualDischargeStart = s.manualDischargeStart;
    second.manualDischargeEnd = s.manualDischargeEnd;
    const report = previousChargeReport(second, actualSystem);
    report.system = 'WT2';
    return report;
  };

  const previousExtraReport = extractExtraReport;
  extractExtraReport = function (page, s) {
    const report = previousExtraReport(page, s);
    if (page !== 'standby' || s !== state.standby || !s.second?.book) return report;
    const second = s.second;
    const secondary = previousExtraReport(page, {
      ...second,
      instrumentVoltageRange: second.instrumentVoltageRange || s.instrumentVoltageRange,
      instrumentCurrentRange: second.instrumentCurrentRange || s.instrumentCurrentRange
    });
    report.wt2 = secondary;
    return report;
  };

  const previousChargeRender = renderChargeResults;
  renderChargeResults = function () {
    previousChargeRender();
    const second = state.charge.second;
    if (current !== 'charge' || !second.book) return;
    const host = document.querySelector('#charge-results');
    const note = host?.querySelector('.charge-import-rule');
    if (note) note.textContent = 'WT1 與 WT2 分別取自左側對應檔案；WT2 來源：' + second.file.name + '。';
    const values = getChargeReport(state.charge, 'WT2');
    for (const cell of host.querySelectorAll('[data-wt-system="WT2"]')) {
      const ref = values[cell.dataset.chargeField]?.ref;
      if (ref) cell.title = second.book.SheetNames[second.sheet] + '!' + ref;
    }
  };
  const previousExtraRender = renderExtraResults;
  renderExtraResults = function () {
    previousExtraRender();
    const second = state.standby.second;
    if (current !== 'standby' || !second.book) return;
    const host = document.querySelector('#standby-results');
    const note = host?.querySelector('.result-intro p');
    if (note) note.textContent = 'WT1 與 WT2 分別取自左側對應檔案；WT2 來源：' + second.file.name + '。';
    const values = extractExtraReport('standby', state.standby).wt2;
    for (const cell of host.querySelectorAll('[data-result-system="WT2"]')) {
      const ref = values[cell.dataset.resultField]?.ref;
      if (ref) cell.title = second.book.SheetNames[second.sheet] + '!' + ref;
    }
  };

  async function importSecond(page, file) {
    const slot = state[page].second;
    if (!canImportPage(page) || slot.busy || !file) return;
    if (!/\.(xlsx|xls|csv)$/i.test(file.name) || file.size > 20 * 1024 * 1024) {
      slot.error = '請選擇 20 MB 以下的 Excel／CSV 檔案。'; render(); return;
    }
    slot.busy = true; slot.error = ''; render();
    try {
      const book = readImportedWorkbook(new Uint8Array(await file.arrayBuffer()), file.name);
      if (!book.SheetNames.length) throw Error('檔案沒有工作表。');
      const actualSystem = page === 'standby' ? 'WT1' : singleSystem(book, page);
      if (page === 'standby' && !detectWTSystems(book, false).includes('WT1')) {
        throw Error('檔案找不到 WT1 量測欄位。');
      }
      const ranges = extractImportedInstrumentRanges(book);
      const candidate = {
        book, file: { name: file.name, size: file.size }, sheet: 0,
        instrumentVoltageRange: ranges.voltage.valid ? ranges.voltage.text : state[page].instrumentVoltageRange,
        instrumentCurrentRange: ranges.current.valid ? ranges.current.text : state[page].instrumentCurrentRange
      };
      const validSheet = book.SheetNames.findIndex(name => Object.values(book.Sheets[name] || {}).some(cell =>
        typeof cell?.v === 'string' && new RegExp('^' + actualSystem + ':(?:P-[12]|MATH)$', 'i').test(cell.v.trim())));
      if (validSheet < 0) throw Error('找不到 WT1 或 WT2 功率量測欄位。');
      Object.assign(slot, candidate, { sheet: validSheet, error: '' });
      window.dispatchEvent(new CustomEvent('nrcan:wt2-imported', { detail: { page } }));
    } catch (error) {
      slot.error = 'WT2 匯入失敗：' + error.message;
    } finally {
      slot.busy = false;
      render();
    }
  }
  window.importWT2File = importSecond;

  const previousNavigation = renderNavigation;
  renderNavigation = function () {
    previousNavigation();
    for (const [page, name] of Object.entries(pages)) {
      const item = document.querySelector('.test-nav-item[data-page="' + page + '"]');
      const first = item?.querySelector('.nav-import');
      if (!first) continue;
      const slot = state[page].second;
      first.setAttribute('aria-label', name + ' WT1 檔案匯入');
      const firstButton = first.querySelector('.nav-import-actions .primary');
      if (firstButton) firstButton.textContent = state[page].book ? '重匯 WT1' : '選擇 WT1';
      const box = document.createElement('section');
      box.className = 'nav-import wt-second-import' + (slot.book ? ' success' : '');
      box.hidden = first.hidden;
      box.setAttribute('aria-label', name + ' WT2 檔案匯入');
      const status = document.createElement('div');
      status.className = 'nav-import-status';
      status.textContent = slot.busy ? 'WT2 正在讀取…' : slot.book ? '✓ WT2：' + slot.file.name : 'WT2：尚未匯入';
      status.title = slot.file?.name || '';
      const actions = document.createElement('div');
      actions.className = 'nav-import-actions';
      const pick = document.createElement('button');
      pick.type = 'button'; pick.className = 'primary';
      pick.textContent = slot.book ? '重匯 WT2' : '選擇 WT2';
      pick.disabled = !canImportPage(page) || slot.busy;
      const remove = document.createElement('button');
      remove.type = 'button'; remove.className = 'secondary';
      remove.textContent = '移除 WT2'; remove.disabled = !slot.book || slot.busy;
      remove.onclick = () => { slot.book = slot.file = null; slot.sheet = 0; slot.error = ''; render(); };
      const input = document.createElement('input');
      input.type = 'file'; input.accept = '.xlsx,.xls,.csv'; input.hidden = true;
      pick.onclick = () => input.click();
      input.onchange = () => { const file = input.files?.[0]; input.value = ''; if (file) void importSecond(page, file); };
      actions.append(pick, remove, input);
      box.append(status, actions);
      if (slot.book?.SheetNames.length > 1) {
        const label = document.createElement('label');
        label.className = 'wt-second-sheet';
        label.textContent = 'WT2 工作表 ';
        const select = document.createElement('select');
        select.setAttribute('aria-label', name + ' WT2 工作表');
        slot.book.SheetNames.forEach((sheetName, index) => select.add(new Option(sheetName, String(index))));
        select.value = String(slot.sheet);
        select.onchange = () => { slot.sheet = Number(select.value); render(); };
        label.append(select); box.append(label);
      }
      const hint = document.createElement('div');
      hint.className = 'nav-import-hint';
      hint.textContent = '.xlsx / .xls / .csv · 上限 20 MB';
      box.append(hint);
      if (slot.error) {
        const error = document.createElement('div');
        error.className = 'nav-import-error';
        error.setAttribute('role', 'status');
        error.textContent = slot.error;
        box.append(error);
      }
      box.addEventListener('dragover', event => event.preventDefault());
      box.addEventListener('drop', event => {
        event.preventDefault(); event.stopPropagation();
        if (!canImportPage(page) || slot.busy) return;
        if (event.dataTransfer.files.length !== 1) { slot.error = '每次請匯入一個檔案。'; render(); return; }
        void importSecond(page, event.dataTransfer.files[0]);
      });
      const row = document.createElement('div');
      row.className = 'wt-import-row';
      first.before(row);
      row.append(first, box);
    }
  };
  function refreshSecondGate(page) {
    const box = document.querySelector('.test-nav-item[data-page="' + page + '"] .wt-second-import');
    if (!box) return;
    const allowed = canImportPage(page) && !state[page].second.busy;
    box.querySelector('.nav-import-actions .primary').disabled = !allowed;
    box.querySelector('input[type="file"]').disabled = !allowed;
  }
  const previousChargeGate = refreshSidebarChargeGate;
  refreshSidebarChargeGate = function () { previousChargeGate(); refreshSecondGate('charge'); };
  const previousStandbyGate = refreshSidebarStandbyGate;
  refreshSidebarStandbyGate = function () { previousStandbyGate(); refreshSecondGate('standby'); };
  const previousRemove = removeImportedFile;
  removeImportedFile = function (page = current) {
    const slot = state[page]?.second;
    previousRemove(page);
    if (slot) { state[page].second = slot; render(); }
  };
  render();
})();
