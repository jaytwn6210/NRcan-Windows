const { app, BrowserWindow } = require('electron');
const path = require('path');

app.whenReady().then(async () => {
  const win = new BrowserWindow({ show: false, webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true } });
  win.webContents.once('did-fail-load', (_event, code, description) => {
    console.error(`HTML SMOKE FAIL: ${code} ${description}`);
    app.exit(1);
  });
  win.webContents.once('did-finish-load', async () => {
    try {
      const result = await win.webContents.executeJavaScript(`(async () => {
        const initialBackend = document.querySelector('.test-nav-item[data-page="backend"]');
        const initialImportBox = initialBackend.querySelector('.nav-import');
        const initiallyVisible = !!initialImportBox && !initialImportBox.hidden && getComputedStyle(initialImportBox).display !== 'none';
        initialBackend.querySelector('a').click();
        await new Promise(resolve => setTimeout(resolve, 25));
        const backend = document.querySelector('.test-nav-item[data-page="backend"]');
        const importBox = backend.querySelector('.backend-import-row > .nav-import:not(.backend-report-box)');
        const result = {
          projectPanelRemoved: !document.querySelector('.project-panel'),
          projectModel: !!window.nrcanProject?.calculatorValues,
          reportGenerator: !!window.nrcanReport?.generate,
          browserMode: !window.desktopProjects,
          navigationItems: document.querySelectorAll('#navigation a').length,
          initiallyVisible,
          clickedBackend: current === 'backend',
          backendAccessible: backend.querySelector('a').getAttribute('aria-disabled') !== 'true',
          importVisible: !!importBox && !importBox.hidden,
          importEnabled: !!importBox && !importBox.querySelector('.nav-import-actions .primary')?.disabled,
          reportLocked: backend.querySelector('.backend-report-box button')?.disabled ?? null,
          otherPagesLocked: document.querySelector('.test-nav-item[data-page="charge"] a').getAttribute('aria-disabled') === 'true'
        };
        location.hash = '#charge'; navigate();
        result.backendHiddenAfterLeaving = document.querySelector('#backend-workspace').hidden;
        return result;
      })()`);
      if (!result.projectPanelRemoved || !result.projectModel || !result.reportGenerator || !result.browserMode || result.navigationItems !== 7 || !result.initiallyVisible || !result.clickedBackend || !result.backendAccessible || !result.importVisible || !result.importEnabled || !result.reportLocked || !result.otherPagesLocked || !result.backendHiddenAfterLeaving) throw Error(JSON.stringify(result));
      console.log(`HTML SMOKE PASS: ${JSON.stringify(result)}`);
      app.exit(0);
    } catch (error) {
      console.error(`HTML SMOKE FAIL: ${error.stack || error}`);
      app.exit(1);
    }
  });
  await win.loadFile(path.resolve(__dirname, '..', '..', '節能測試.html'));
});
