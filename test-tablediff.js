// 表格差异引擎自测：用同一份表 + 修改副本
const ExcelJS = require('exceljs');
const t = require('./core/tablediff');
const path = require('path');

(async () => {
  const src = 'C:/Users/Administrator/Desktop/薪资/C组资源使用2026年10月.xlsx';
  const copy = path.join(__dirname, 'data', '_test_table_copy.xlsx');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(src);
  let ws = wb.worksheets[0];
  for (const c of wb.worksheets) if (c.rowCount > ws.rowCount) ws = c;
  // 改动数据量最多的工作表第 3 行第 3 列，制造一处字段差异
  ws.getRow(3).getCell(3).value = '__CHANGED__';
  await wb.xlsx.writeFile(copy);
  const r = await t.compare(src, copy, { headerA: 0, headerB: 0, keyA: 0, keyB: 0 });
  console.log('summary:', JSON.stringify(r.summary), 'total', r.total);
  console.log('meta:', JSON.stringify(r.meta));
  console.log('sample diffs:', r.fieldDiffs.slice(0, 3));
  const same = await t.compare(src, src, { headerA: 0, headerB: 0, keyA: 0, keyB: 0 });
  console.log('self compare total:', same.total, 'identicalRows:', same.identicalRows);
})().catch(e => { console.error('TEST FAIL', e); process.exit(1); });
