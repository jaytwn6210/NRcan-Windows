const { app, BrowserWindow } = require('electron');
const path = require('path');

app.whenReady().then(async () => {
  const win = new BrowserWindow({ show: false, webPreferences: { preload: path.join(__dirname, 'mock-project-preload.cjs'), contextIsolation: false, nodeIntegration: false, sandbox: false } });
  try {
    await win.loadFile(path.resolve(__dirname, '..', '..', '節能測試.html'));
    const result = await win.webContents.executeJavaScript(`(async () => {
      await new Promise(resolve => setTimeout(resolve, 30));
      testSettings.customer = 'asus'; testSettings.inputVoltage = 115;
      state.discharge.cutoffVoltage = 3;
      const csv = 'CURRENT,Voltage,Wh,Time\\n' + Array.from({length: 52}, (_, i) => '1,3.5,5.511,2026-12-04 10:' + String(i % 60).padStart(2, '0') + ':00').join('\\n');
      await importFile(new File([csv], 'first.csv', {type: 'text/csv'}), 'discharge');
      await new Promise(resolve => setTimeout(resolve, 450));
      const oldId = (await desktopProjects.list())[0]?.id;
      document.querySelector('input[name="customer-option"][value="other"]').click();
      await new Promise(resolve => setTimeout(resolve, 80));
      const created = await desktopProjects.list();
      const old = await desktopProjects.load(oldId);
      const switched = { count: created.length, current: testSettings.customer, cleared: !state.discharge.book && !state.calculator.book, oldEnergy: old?.samples[0].discharge?.fields.energy };
      location.hash = '#backend'; navigate();
      const select = document.querySelector('select[aria-label="切換測試專案"]');
      select.value = oldId;
      await select.onchange();
      const restored = { current: testSettings.customer, energy: state.calculator.book?.values.eb[0], visible: !!select.closest('.backend-project-history') };
      return { switched, restored };
    })()`);
    if (result.switched.count !== 2 || result.switched.current !== 'other' || !result.switched.cleared || result.switched.oldEnergy !== '5.511' || result.restored.current !== 'asus' || result.restored.energy !== '5.511' || !result.restored.visible) throw Error(JSON.stringify(result));
    console.log('PROJECT SWITCH PASS: ' + JSON.stringify(result));
    app.exit(0);
  } catch (error) { console.error('PROJECT SWITCH FAIL: ' + (error.stack || error)); app.exit(1); }
});
