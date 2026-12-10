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
      if (page === 'charge' && state.charge.book) {
        const warning = getChargeReport(state.charge, 'WT1').warning;
        if (warning) {
          const notice = document.createElement('div');
          notice.className = 'nav-import-error';
          notice.setAttribute('role', 'status');
          notice.textContent = warning.includes('未達 24 小時') ? '⚠ 未滿 24 小時，Pm／E24 暫無值' : '⚠ ' + warning;
          notice.title = warning;
          first.append(notice);
        }
      }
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
      remove.onclick = () => {
        const filename = slot.file?.name;
        slot.book = slot.file = null; slot.sheet = 0; slot.error = '';
        if (window.nrcanProjectSourceRemoved) window.nrcanProjectSourceRemoved(page, 2, filename);
        else render();
      };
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
      if (page === 'charge' && slot.book) {
        const warning = getChargeReport(state.charge, 'WT2').warning;
        if (warning) {
          const notice = document.createElement('div');
          notice.className = 'nav-import-error';
          notice.setAttribute('role', 'status');
          notice.textContent = warning.includes('未達 24 小時') ? '⚠ 未滿 24 小時，Pm／E24 暫無值' : '⚠ ' + warning;
          notice.title = warning;
          box.append(notice);
        }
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
    if (!Object.hasOwn(pages, page)) return previousRemove(page);
    const source = state[page];
    if (!source || source.busy) return;
    const filename = source.file?.name;
    const hadBook = !!source.book;
    source.book = null;
    source.file = null;
    source.sheet = 0;
    source.error = '';
    if (hadBook && window.nrcanProjectSourceRemoved) window.nrcanProjectSourceRemoved(page, 1, filename);
    else render();
  };
  render();
})();

// Explain empty WT results at the cell where the user expects a value.
(function () {
  'use strict';
  const missing = text => !text || text.trim() === '—' || text.trim() === '--';
  const numberSet = value => value !== null && value !== undefined && String(value).trim() !== '' && Number.isFinite(Number(value)) && Number(value) > 0;
  const sourceFor = (page, system) => window.wtFileSource?.(page, system) || state[page];
  const hasImportedSystem = (page, system, source) => !!source.book &&
    (source === state[page].second || detectWTSystems(source.book, page === 'charge').includes(system));
  function sourceSystem(page, system, source) {
    if (source === state[page].second) return page === 'standby' ? 'WT1' : (detectWTSystems(source.book, true)[0] || 'WT1');
    return system;
  }
  function hasHeader(source, name) {
    const sheet = source.book?.Sheets[source.book.SheetNames[source.sheet]];
    if (!sheet) return false;
    const range = sheet['!ref'] ? XLSX.utils.decode_range(sheet['!ref']) : null;
    const lastRow = Math.min(range?.e.r ?? 30, 30);
    for (let row = 0; row <= lastRow; row++) for (let col = 0; col <= 24; col++) {
      const cell = sheet[XLSX.utils.encode_cell({ r: row, c: col })];
      if (String(cell?.v ?? '').trim().toUpperCase() === name) return true;
    }
    return false;
  }
  function explain(cell, reason) {
    if (!reason || !missing(cell.textContent)) return;
    cell.title = reason;
    cell.dataset.missingReason = reason;
    cell.setAttribute('aria-description', reason);
  }
  function chargeReason(id, report, source, prefix, system) {
    if (!source.book) return '尚未匯入 ' + system + ' 檔案';
    if (!report.available) return report.warning || '檔案不含 ' + prefix + ' 量測欄位';
    if (testSettings.inputVoltage === 5 && ['upc', 'upcMeasured', 'thd', 'cf'].includes(id)) return '5 Vdc 不適用';
    if (!report.complete) return report.warning || '尚未取得完整 24 小時資料';
    if (['powerPf', 'mcr', 'upc', 'uncertainty', 'upcMeasured', 'judgment', 'uma'].includes(id)
      && !hasHeader(source, prefix + ':PF-1')) return '缺少 ' + prefix + ':PF-1';
    if (id === 'powerPf') return prefix + ':PF-1 無有效數值';
    if (['uncertainty', 'uma'].includes(id)
      && (!numberSet(source.instrumentVoltageRange) || !numberSet(source.instrumentCurrentRange))) return '請填儀器電壓與電流檔位';
    if (id === 'e24' && report.warning) return report.warning;
    if (['mcr', 'upc', 'upcMeasured', 'judgment'].includes(id)) return '缺少 CF 或 PF 計算值';
    return '來源資料不足，無法計算';
  }
  function standbyReason(id, source, prefix, system) {
    if (!source.book) return '尚未匯入 ' + system + ' 檔案';
    if (!detectWTSystems(source.book, false).includes(prefix)) return '檔案不含 ' + prefix + ' 量測欄位';
    if (testSettings.inputVoltage === 5 && ['upc', 'upcMeasured'].includes(id)) return '5 Vdc 不適用';
    if (['pf', 'mcr', 'upc', 'uncertainty', 'uma', 'upcMeasured', 'judgment'].includes(id)
      && !hasHeader(source, prefix + ':PF-1')) return '缺少 ' + prefix + ':PF-1';
    if (id === 'pf') return prefix + ':PF-1 無有效數值';
    if (['uncertainty', 'uma'].includes(id)
      && (!numberSet(source.instrumentVoltageRange) || !numberSet(source.instrumentCurrentRange))) return '請填儀器電壓與電流檔位';
    if (['mcr', 'upc', 'upcMeasured', 'judgment'].includes(id)) return '缺少 CF 或 PF 計算值';
    if (id === 'date') return '找不到有效日期／時間';
    return '10 分鐘量測資料不足，無法計算';
  }
  const previousChargeRender = renderChargeResults;
  renderChargeResults = function () {
    previousChargeRender();
    if (current !== 'charge') return;
    const reports = { WT1: getChargeReport(state.charge, 'WT1'), WT2: getChargeReport(state.charge, 'WT2') };
    for (const cell of document.querySelectorAll('#charge-results [data-charge-field][data-wt-system]')) {
      if (!missing(cell.textContent) || cell.querySelector('input')) continue;
      const system = cell.dataset.wtSystem, source = sourceFor('charge', system);
      if (!hasImportedSystem('charge', system, source)) { cell.textContent = '--'; cell.title = ''; continue; }
      explain(cell, chargeReason(cell.dataset.chargeField, reports[system], source, sourceSystem('charge', system, source), system));
    }
  };
  const previousExtraRender = renderExtraResults;
  renderExtraResults = function () {
    previousExtraRender();
    if (current !== 'standby') return;
    for (const cell of document.querySelectorAll('#standby-results [data-result-field][data-result-system]')) {
      if (!missing(cell.textContent)) continue;
      const system = cell.dataset.resultSystem, source = sourceFor('standby', system);
      if (!hasImportedSystem('standby', system, source)) { cell.textContent = '--'; cell.title = ''; continue; }
      explain(cell, standbyReason(cell.dataset.resultField, source, sourceSystem('standby', system, source), system));
    }
  };
})();
