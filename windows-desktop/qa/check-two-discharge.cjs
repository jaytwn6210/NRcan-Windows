const { app, BrowserWindow } = require('electron');
const path = require('path');

app.whenReady().then(async () => {
  const win = new BrowserWindow({ show: false, webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true } });
  try {
    await win.loadFile(path.resolve(__dirname, '..', '..', '節能測試.html'));
    const result = await win.webContents.executeJavaScript(`(async () => {
      testSettings.customer = 'asus'; testSettings.inputVoltage = 115;
      state.discharge.cutoffVoltage = 3;
      location.hash = '#discharge';
      render();
      const csv = energy => 'CURRENT,Voltage,Wh,Time\\n' + Array.from({length: 52}, (_, i) => '1,3.5,' + energy + ',2026-12-04 10:' + String(i % 60).padStart(2, '0') + ':00').join('\\n');
      await importFile(new File([csv(5.511)], 'first.csv', {type: 'text/csv'}), 'discharge');
      const box = document.querySelector('.discharge-second-import');
      const compactRow = box.parentElement.classList.contains('discharge-import-row') && box.previousElementSibling.classList.contains('nav-import');
      const input = box.querySelector('input[type="file"]');
      Object.defineProperty(input, 'files', { configurable: true, value: [new File([csv(5.526)], 'second.csv', {type: 'text/csv'})] });
      input.onchange();
      await new Promise(resolve => setTimeout(resolve, 150));
      const values = [...document.querySelectorAll('#discharge-results [data-result-field="energy"]')].map(cell => cell.textContent);
      const automaticEb = state.calculator.book?.values.eb.slice(0, 2);
      const wordState = wordWriteStates.discharge;
      wordState.dischargeSource = 1;
      const wordOne = wordChargeValues('discharge', 3).find(item => item.id === 'energy').text;
      wordState.dischargeSource = 2;
      const wordTwo = wordChargeValues('discharge', 3).find(item => item.id === 'energy').text;
      wordState.target = {};
      wordState.sample = null;
      wordWriteState = wordState;
      refreshWordWriter();
      const wordSourceChoices = [...document.querySelectorAll('input[name="word-discharge-source"]')].map(input => ({ value: input.value, disabled: input.disabled }));
      location.hash = '#backend'; navigate();
      const backendRow = document.querySelector('.backend-import-row');
      const compactBackend = !!backendRow && backendRow.children.length === 2 && backendRow.querySelector('.backend-report-box button')?.textContent === '創建表格' && !document.querySelector('.project-panel');
      const oldLoaderHidden = document.querySelector('.backend-project-history')?.hidden === true;
      const reportBox = backendRow.querySelector('.backend-report-box');
      const reportButton = reportBox.querySelector('button');
      const blockedUntilBattery = reportButton.disabled && reportBox.classList.contains('is-locked') && reportBox.getAttribute('aria-disabled') === 'true';
      const battery = document.querySelector('#sidebar-calculator-battery-voltage');
      battery.value = '5';
      battery.dispatchEvent(new Event('input', {bubbles:true}));
      const activatedWithBattery = !reportButton.disabled && !reportBox.classList.contains('is-locked') && reportBox.getAttribute('aria-disabled') === 'false';
      reportButton.click();
      await new Promise(resolve => setTimeout(resolve, 30));
      const pendingReport = document.querySelector('.project-message')?.textContent;
      const pendingIsError = document.querySelector('.project-message')?.classList.contains('error');
      const before = state.discharge.second.file?.name;
      const originalWordValues = wordChargeValues;
      wordChargeValues = (page, _sample, system) => page === 'charge' ? [{id:'e24', text: system === 'WT1' ? '5.511' : '5.526'}, {id:'pm', text: system === 'WT1' ? '0.123' : '0.124'}] : [{id:'power', text: system === 'WT1' ? '0.003' : '0.004'}];
      for (const page of ['charge', 'standby']) {
        state[page].instrumentVoltageRange = '1'; state[page].instrumentCurrentRange = '1';
        await importFile(new File([',WT1:P-1,WT2:P-1\\n,0.123,0.124'], page + '.csv', {type:'text/csv'}), page);
      }
      wordChargeValues = originalWordValues;
      const linked = { e24: state.calculator.book?.values.e24.slice(0, 2), pm: state.calculator.book?.values.pm.slice(0, 2), psb: state.calculator.book?.values.psb.slice(0, 2) };
      let pickedName = '', writtenSize = 0, writerClosed = false;
      const originalPicker = window.showSaveFilePicker;
      window.showSaveFilePicker = async options => {
        pickedName = options.suggestedName;
        return { name: pickedName, createWritable: async () => ({ write: async blob => { writtenSize = blob.size; }, close: async () => { writerClosed = true; }, abort: async () => {} }) };
      };
      await reportButton.onclick();
      window.showSaveFilePicker = async () => { throw new DOMException('已取消', 'AbortError'); };
      await reportButton.onclick();
      const saveCanceled = document.querySelector('.project-message')?.textContent === '已取消儲存。';
      window.showSaveFilePicker = originalPicker;
      const selectedSaveLocation = { pickedName, writtenSize, writerClosed, saveCanceled };
      Object.defineProperty(input, 'files', { configurable: true, value: [new File(['bad'], 'bad.txt')] });
      input.onchange();
      await new Promise(resolve => setTimeout(resolve, 50));
      const failedImport = { after: state.discharge.second.file?.name, error: state.discharge.second.error, projectEb: state.calculator.book?.values.eb[1] };
      let savedBlob = null, downloadedName = '';
      const originalCreateUrl = URL.createObjectURL;
      const originalClick = HTMLAnchorElement.prototype.click;
      URL.createObjectURL = blob => { savedBlob = blob; return originalCreateUrl(blob); };
      HTMLAnchorElement.prototype.click = function () { downloadedName = this.download; };
      document.querySelector('input[name="customer-option"][value="other"]').click();
      await new Promise(resolve => setTimeout(resolve, 80));
      URL.createObjectURL = originalCreateUrl;
      HTMLAnchorElement.prototype.click = originalClick;
      const oldProjectText = await savedBlob.text();
      const oldProject = JSON.parse(oldProjectText);
      const switched = { customer: testSettings.customer, cleared: !state.charge.book && !state.discharge.book && !state.discharge.second.book && !state.standby.book && !state.calculator.book, oldEb: oldProject.samples[1].discharge.fields.energy, oldE24: oldProject.samples[0].charge.fields.e24, downloadedName };
      const historyInput = document.querySelector('.backend-project-history input[type="file"]');
      Object.defineProperty(historyInput, 'files', { configurable: true, value: [new File([oldProjectText], 'old.json', {type:'application/json'})] });
      await historyInput.onchange();
      const restored = { customer: testSettings.customer, eb: state.calculator.book?.values.eb[1], e24: state.calculator.book?.values.e24[0] };
      const white = node => getComputedStyle(node).backgroundColor === 'rgb(255, 255, 255)';
      const visuals = { customer: white(document.querySelector('.customer-options')), voltage: white(document.querySelector('.input-voltage-options:not(.customer-options)')), battery: white(document.querySelector('#sidebar-calculator-battery-voltage')), floating: getComputedStyle(document.querySelector('#word-writer')).boxShadow !== 'none' };
      for (const [page, ids] of [['charge', ['sidebar-charge-voltage-range', 'sidebar-charge-current-range']], ['discharge', ['sidebar-discharge-cutoff']], ['standby', ['sidebar-standby-voltage-range', 'sidebar-standby-current-range']]]) {
        location.hash = '#' + page; navigate();
        visuals[page] = ids.every(id => white(document.getElementById(id)));
      }
      return { buttons: [...document.querySelectorAll('.test-nav-item[data-page="discharge"] .nav-import-actions .primary')].map(button => button.textContent), compactRow, compactBackend, oldLoaderHidden, blockedUntilBattery, activatedWithBattery, values, automaticEb, wordOne, wordTwo, wordSourceChoices, linked, selectedSaveLocation, pendingReport, pendingIsError, before, ...failedImport, switched, restored, visuals };
    })()`);
    if (!result.compactRow || !result.compactBackend || !result.oldLoaderHidden || !result.blockedUntilBattery || !result.activatedWithBattery || Object.values(result.visuals).some(value => !value) || result.values.join(',') !== '5.511,5.526' || result.automaticEb.join(',') !== '5.511,5.526' || result.wordOne !== '5.511' || result.wordTwo !== '5.526' || result.wordSourceChoices.length !== 2 || result.wordSourceChoices.some(choice => choice.disabled) || result.linked.e24.join(',') !== '5.511,5.526' || result.linked.pm.join(',') !== '0.123,0.124' || result.linked.psb.join(',') !== '0.003,0.004' || !result.selectedSaveLocation.pickedName.endsWith('-TDS.docx') || result.selectedSaveLocation.writtenSize < 10000 || !result.selectedSaveLocation.writerClosed || !result.selectedSaveLocation.saveCanceled || !result.pendingReport.includes('01 E24／Pm') || result.pendingIsError || result.before !== 'second.csv' || result.after !== 'second.csv' || !result.error || result.buttons.length !== 2 || result.projectEb !== '5.526' || result.switched.customer !== 'other' || !result.switched.cleared || result.switched.oldEb !== '5.526' || result.switched.oldE24 !== '5.511' || !result.switched.downloadedName.endsWith('-切換前.json') || result.restored.customer !== 'asus' || result.restored.eb !== '5.526' || result.restored.e24 !== '5.511') throw Error(JSON.stringify(result));
    console.log('TWO DISCHARGE PASS: ' + JSON.stringify(result));
    app.exit(0);
  } catch (error) { console.error('TWO DISCHARGE FAIL: ' + (error.stack || error)); app.exit(1); }
});
