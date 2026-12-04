(function (root) {
  'use strict';
  function generate(project, options) {
    if (!root.docx?.Document || !root.docx?.Packer) throw Error('Word 報告元件未載入。');
    const d = root.docx;
    const paragraph = (text, heading) => new d.Paragraph({ text: String(text ?? ''), ...(heading ? { heading } : {}) });
    const table = (titles, rows) => new d.Table({
      width: { size: 100, type: d.WidthType.PERCENTAGE },
      rows: [titles, ...rows].map((values, rowIndex) => new d.TableRow({
        children: values.map(value => new d.TableCell({
          shading: rowIndex === 0 ? { fill: 'E8F0F6' } : undefined,
          children: [paragraph(value === '' || value == null ? '—' : value)]
        }))
      }))
    });
    const section = (title, children) => [paragraph(title, d.HeadingLevel.HEADING_1), ...children, paragraph('')];
    const display = value => value === '' || value == null ? '—' : String(value);
    const contents = [paragraph('NRcan CEC DOE 節能測試報告', d.HeadingLevel.TITLE), paragraph('')];
    contents.push(table(['專案', '資料'], [
      ['名稱', project.name], ['客戶', project.settings.customer === 'asus' ? '華碩' : '其它客戶'],
      ['輸入電壓', `${project.settings.inputVoltage} V`], ['電池電壓', `${project.batteryVoltage} V`],
      ['報告產生時間', new Date().toLocaleString('zh-TW')]
    ]));
    const sourcePages = [
      ['charge', '01 充電 24 小時'], ['discharge', '02 電池放電'], ['standby', '03 待機 10 分鐘']
    ];
    for (const [page, title] of sourcePages) {
      const ids = root.nrcanProject.fieldIds[page];
      const rows = ids.map(id => [options.labels[page][id] || id, ...project.samples.map(slot => display(slot[page]?.fields[id]))]);
      const sources = ['來源檔案', ...project.samples.map(slot => display(slot[page]?.source.name))];
      const systems = ['WT 系統', ...project.samples.map(slot => display(slot[page]?.source.system))];
      contents.push(...section(title, [table(['測試項目', 'Sample 1', 'Sample 2', 'Sample 3'], [sources, ...(page === 'discharge' ? [] : [systems]), ...rows])]));
    }
    const chain = options.backend, precision = options.formatNumber;
    const backendRows = [
      ['產品類別', chain.usage.productClass], ['有效樣本數', chain.usage.sampleQuantity],
      ['適用方程式', chain.activeEquation ? `Equation (${chain.activeEquation})` : '—'],
      ['Eb 平均值 (Wh)', chain.averages.eb], ['E24 平均值 (Wh)', chain.averages.e24],
      ['Pm 平均值 (W)', chain.averages.pm], ['Psb 平均值 (W)', chain.averages.psb],
      ['Sample mean (kWh)', precision(chain.sampling?.mean)], ['STDEV (kWh)', precision(chain.sampling?.stdev)],
      ['UCL (kWh)', precision(chain.sampling?.ucl)], ['UCL/1.05 (kWh)', precision(chain.sampling?.ucl105)],
      ['較高值 (kWh)', precision(chain.represented.higher)],
      ['代表值 (kWh)', precision(chain.represented.represented)],
      ['最大耗能值 (kWh)', precision(chain.represented.maximum)],
      ['判定', options.verdict]
    ];
    contents.push(...section('04 後台計算', [
      table(['方程式', 'Sample 1', 'Sample 2', 'Sample 3'], [
        ['Equation (i)', ...chain.uecByEquation.i.map(precision)],
        ['Equation (ii)', ...chain.uecByEquation.ii.map(precision)]
      ]), paragraph(''), table(['計算項目', '結果'], backendRows)
    ]));
    const groups = [...new Set(options.worksheet.map(item => item.group))];
    const worksheet = [];
    for (const group of groups) {
      worksheet.push(paragraph(group, d.HeadingLevel.HEADING_2));
      worksheet.push(table(['欄位', '結果'], options.worksheet.filter(item => item.group === group).map(item => [item.label, display(item.text)])));
      worksheet.push(paragraph(''));
    }
    contents.push(...section('05 Battery Charger Calculator', worksheet));
    contents.push(paragraph('本報告由程式內已保存的必要數值產生；來源量測檔未嵌入報告。'));
    const document = new d.Document({ sections: [{ properties: {}, children: contents }] });
    return d.Packer.toBlob(document);
  }
  root.nrcanReport = { generate };
})(globalThis);
