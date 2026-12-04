const path = require('path');

const MAX_REPORT_BYTES = 20 * 1024 * 1024;

async function saveReport({ dialog, fs, window, documentsDirectory, request }) {
  const bytes = request?.bytes;
  if (!bytes || typeof bytes.byteLength !== 'number') throw Error('Word 報告資料無效。');
  const data = Buffer.from(bytes);
  if (data.length < 4 || data.length > MAX_REPORT_BYTES || data[0] !== 0x50 || data[1] !== 0x4b) throw Error('Word 報告資料無效或超過 20 MB。');
  const name = path.basename(String(request.filename || '測試報告-TDS.docx')).replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  if (!name.toLowerCase().endsWith('.docx')) throw Error('報告檔名必須以 .docx 結尾。');
  const selection = await dialog.showSaveDialog(window, {
    title: '選擇 TDS Word 表格的儲存位置',
    defaultPath: path.join(documentsDirectory, name),
    filters: [{ name: 'Word 文件', extensions: ['docx'] }]
  });
  if (selection.canceled || !selection.filePath) return { canceled: true };
  const filePath = path.resolve(selection.filePath);
  if (path.extname(filePath).toLowerCase() !== '.docx') throw Error('請選擇 .docx 檔名。');
  try { await fs.writeFile(filePath, data, { flag: 'wx' }); }
  catch (error) {
    if (error.code === 'EEXIST') throw Error('同名檔案已存在，請選擇其他檔名或位置。');
    throw error;
  }
  return { canceled: false, path: filePath, size: data.length };
}

module.exports = { saveReport };
