(function () {
  'use strict';
  const primary = state.discharge;
  const second = primary.second = { book: null, file: null, sheet: 0, error: '', busy: false };
  const source = slot => slot === 2 ? second : primary;
  const ready = () => canImportPage('discharge');
  const originalImport = importFile;
  importFile = async function (file, target = current) {
    const result = await originalImport(file, target);
    if (target === 'discharge' && file && primary.file === file) {
      window.dispatchEvent(new CustomEvent('nrcan:discharge-imported', { detail: { slot: 1 } }));
    }
    return result;
  };
  const originalNavigation = renderNavigation;
  renderNavigation = function () {
    originalNavigation();
    const item = document.querySelector('.test-nav-item[data-page="discharge"]');
    const first = item?.querySelector('.nav-import');
    if (!first) return;
    first.setAttribute('aria-label', '電池放電：檔案 1');
    const firstButton = first.querySelector('.nav-import-actions .primary');
    if (firstButton) firstButton.textContent = firstButton.textContent.replace('選擇檔案', '選擇檔案 1').replace('重新匯入', '重匯檔案 1');
    const box = document.createElement('section');
    box.className = 'nav-import discharge-second-import' + (second.book ? ' success' : '');
    box.hidden = first.hidden;
    box.setAttribute('aria-label', '電池放電：檔案 2');
    const status = document.createElement('div');
    status.className = 'nav-import-status';
    status.textContent = second.busy ? '檔案 2 正在讀取…' : second.book ? '✓ 檔案 2：' + second.file.name : '檔案 2：尚未匯入';
    const actions = document.createElement('div');
    actions.className = 'nav-import-actions';
    const pick = document.createElement('button');
    pick.type = 'button';
    pick.className = 'primary';
    pick.textContent = second.book ? '重匯檔案 2' : '選擇檔案 2';
    pick.disabled = !ready() || second.busy;
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.className = 'secondary';
    remove.textContent = '移除檔案 2';
    remove.disabled = !second.book || second.busy;
    remove.onclick = () => {
      const filename = second.file?.name;
      second.book = second.file = null; second.sheet = 0; second.error = '';
      if (window.nrcanProjectSourceRemoved) window.nrcanProjectSourceRemoved('discharge', 2, filename);
      else render();
    };
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.xlsx,.xls,.csv';
    input.hidden = true;
    pick.onclick = () => input.click();
    input.onchange = () => { const file = input.files?.[0]; input.value = ''; if (file) importSecond(file); };
    actions.append(pick, remove, input);
    box.append(status, actions);
    if (second.book?.SheetNames.length > 1) {
      const label = document.createElement('label');
      label.className = 'discharge-second-sheet';
      label.textContent = '檔案 2 工作表 ';
      const select = document.createElement('select');
      select.setAttribute('aria-label', '檔案 2 工作表');
      second.book.SheetNames.forEach((name, index) => select.add(new Option(name, String(index))));
      select.value = String(second.sheet);
      select.onchange = () => { second.sheet = Number(select.value); render(); };
      label.append(select);
      box.append(label);
    }
    const hint = document.createElement('div');
    hint.className = 'nav-import-hint';
    hint.textContent = '.xlsx / .xls / .csv · 上限 20 MB';
    box.append(hint);
    if (second.error) { const error = document.createElement('div'); error.className = 'nav-import-error'; error.setAttribute('role', 'status'); error.textContent = second.error; box.append(error); }
    box.addEventListener('dragover', event => event.preventDefault());
    box.addEventListener('drop', event => { event.preventDefault(); event.stopPropagation(); if (!ready() || second.busy) return; if (event.dataTransfer.files.length !== 1) { second.error = '每次請匯入一個檔案。'; render(); return; } importSecond(event.dataTransfer.files[0]); });
    const row = document.createElement('div');
    row.className = 'discharge-import-row';
    first.before(row);
    row.append(first, box);
  };
  async function importSecond(file) {
    if (!ready() || second.busy) return;
    if (!/\.(xlsx|xls|csv)$/i.test(file.name) || file.size > 20 * 1024 * 1024) { second.error = '請選擇 20 MB 以下的 Excel／CSV 檔案。'; render(); return; }
    second.busy = true; second.error = ''; render();
    try {
      const book = readImportedWorkbook(new Uint8Array(await file.arrayBuffer()), file.name);
      validateWTBook(book, 'discharge');
      if (!book.SheetNames.length) throw Error('空白工作簿');
      const validSheet = book.SheetNames.findIndex((_name, index) => {
        const result = extractExtraReport('discharge', { book, file, sheet: index, cutoffVoltage: primary.cutoffVoltage });
        return Number.isFinite(result.energy.displayValue ?? result.energy.value);
      });
      if (validSheet < 0) throw Error('所有工作表皆無法取得有效放電能量');
      second.book = book; second.file = file; second.sheet = validSheet;
      window.dispatchEvent(new CustomEvent('nrcan:discharge-imported', { detail: { slot: 2 } }));
    } catch (error) { second.error = '檔案 2 匯入失敗：' + error.message; }
    finally { second.busy = false; render(); }
  }
  function secondValues() {
    second.cutoffVoltage = primary.cutoffVoltage;
    return extractExtraReport('discharge', second);
  }
  const originalResults = renderExtraResults;
  renderExtraResults = function () {
    originalResults();
    if (current !== 'discharge') return;
    const host = document.querySelector('#discharge-results');
    const table = host?.querySelector('.extra-result-table');
    if (!table) return;
    const header = table.tHead?.rows[0];
    if (header) { header.cells[1].textContent = 'Result：檔案 1'; const th = document.createElement('th'); th.textContent = 'Result：檔案 2'; header.append(th); }
    const values = secondValues();
    for (const row of table.tBodies[0].rows) {
      const firstCell = row.querySelector('[data-result-field]');
      if (!firstCell) continue;
      firstCell.dataset.resultSource = '1';
      const id = firstCell.dataset.resultField;
      const cell = row.insertCell();
      cell.dataset.resultField = id;
      cell.dataset.resultSource = '2';
      cell.textContent = values[id]?.text || '—';
      cell.title = second.book && values[id]?.ref ? second.book.SheetNames[second.sheet] + '!' + values[id].ref : '檔案 2 尚未匯入';
    }
    const note = host.querySelector('.extra-result-note');
    if (note) {
      const detail = document.createElement('div'); detail.className = 'discharge-second-note';
      detail.textContent = '檔案 2：' + (second.book ? `${values.note.text}； End time: ${values.end.text}` : '—');
      note.append(detail);
    }
  };
  const originalRefresh = refreshDischargeValues;
  refreshDischargeValues = function (host, s) {
    originalRefresh(host, s);
    const values = secondValues();
    for (const cell of host.querySelectorAll('[data-result-source="2"]')) cell.textContent = values[cell.dataset.resultField]?.text || '—';
    const detail = host.querySelector('.discharge-second-note');
    if (detail) detail.textContent = '檔案 2：' + (second.book ? `${values.note.text}； End time: ${values.end.text}` : '—');
  };
  const originalRender = render;
  render = function (...args) {
    const result = originalRender(...args);
    if (current === 'discharge' && second.book && ready()) document.querySelector('#export-button').disabled = false;
    return result;
  };
  window.dischargeFileSource = source;
})();
