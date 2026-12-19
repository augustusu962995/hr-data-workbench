// 薪资拆分（core/salarysplit.js）回归测试：空行清理、异常留档、双行表头、公式无缓存提示、真实表基线
// 运行：node scripts/test-split.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const ExcelJS = require('exceljs');
const { loadWorkbook } = require('../core/excelload');
const { split, analyze } = require('../core/salarysplit');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}
function countEmptyRows(ws) {
  let n = 0;
  for (let r = 2; r <= ws.rowCount; r++) {
    let ne = 0;
    ws.getRow(r).eachCell({ includeEmpty: false }, c => { if (c.value !== null && c.value !== undefined && String(c.value).trim() !== '') ne++; });
    if (!ne) n++;
  }
  return n;
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'split_test_'));
  try {
    // A. 纯明细：表头下空两行、数据间空行、重复专员、未填专员行、尾部空行
    {
      const src = path.join(tmp, '11月骑手达标明细（测试）-王海洋.xlsx');
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.addRow(['序号', '主管', '招聘专员', '专员属性', '城市', '主体', '责任人', '所属门店组编号', '所属门店组名称', '骑手ID', '姓名', '联系方式', '入职时间', '性质', '前端奖励金额', '达标备注', '其他备注', '收集月份', '达标金额', '骑手个数']);
      ws.addRow([]); ws.addRow([]);
      ws.addRow([28, '王海洋', '杜文欣', '小象', '廊坊', '驰通小象', '赵忠运', '站1', '', '920000', '曹伟', '159', '2026/11/30', '全职', '', '', '', '11月', 0, 0]);
      ws.addRow([29, '王海洋', '杜文欣', '小象', '石家庄', '驰通小象', '赵忠运', '站2', '', '922817', '崔玉祥', '176', '2026/11/25', '全职', '', '', '', '11月', 0, 0]);
      ws.addRow([]);
      ws.addRow([35, '王海洋', '费景霞', '小象', '北京', '渌源达', '自营', '站3', '', '100001', '张三', '138', '2026/11/20', '全职', '', '', '', '11月', 0, 0]);
      ws.addRow([]);
      ws.addRow([36, '王海洋', '杜文欣', '小象', '北京', '渌源达', '自营', '站4', '', '100002', '李四', '138', '2026/11/20', '全职', '', '', '', '11月', 0, 0]);
      ws.getRow(9).getCell(11).font = { bold: true };
      ws.addRow([50, '王海洋', '', '小象', '天津', '渌源达', '自营', '站5', '', '100009', '王五', '138', '2026/11/20', '全职', '', '', '', '11月', 0, 0]);
      ws.addRow([]); ws.addRow([]);
      await wb.xlsx.writeFile(src);
      const desk = path.join(tmp, 'deskA'); fs.mkdirSync(desk);
      const res = await split(src, { desktopDir: desk });
      ok(res.ok && res.files.length === 3, 'detail split produces 3 files (2 people + abnormal)', res.error || res.files.map(f => f.file));
      const du = res.files.find(f => f.name === '杜文欣');
      const wbOut = await loadWorkbook(du.path);
      const wsD = wbOut.worksheets[0];
      ok(wsD.rowCount - 1 === 3 && countEmptyRows(wsD) === 0, '杜文欣 file rows=3 and no blank rows (header blanks removed)');
      const names = [];
      wsD.eachRow({ includeEmpty: false }, (row, r) => { if (r >= 2) names.push(row.getCell(11).value); });
      ok(JSON.stringify(names) === JSON.stringify(['曹伟', '崔玉祥', '李四']), 'compacted rows keep original person values in order', names);
      ok(wsD.getRow(2).getCell(3).value === '杜文欣' && wsD.getRow(3).getCell(3).value === '杜文欣', 'compacted rows keep personnel column');
      ok(wsD.getRow(4).getCell(11).font && wsD.getRow(4).getCell(11).font.bold === true, 'compacted rows keep cell styles (bold)');
      const ex = res.files.find(f => /异常记录/.test(f.file));
      const wbEx = await loadWorkbook(ex.path);
      ok(wbEx.worksheets[0].rowCount === 2 && countEmptyRows(wbEx.worksheets[0]) === 0, 'abnormal file keeps only header + 1 row, no blank rows');
      ok((res.warnings || []).length === 0, 'no warnings for clean split', res.warnings);
    }

    // B. 双行表头（姓名在上行纵向合并、应发/实发在下行）
    {
      const src = path.join(tmp, '11月薪资测试-王海洋.xlsx');
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('工资表');
      ws.addRow(['姓名', '', '薪资', '']);
      ws.addRow(['', '部门', '应发工资', '实发工资']);
      ws.addRow(['张三', '招聘部', 8000, 7500]);
      ws.addRow(['李四', '招聘部', 9000, 8500]);
      await wb.xlsx.writeFile(src);
      const info = await analyze(src);
      ok(info.ok && info.mode === 'salary' && info.people.length === 2, 'two-row header recognized as salary sheet', info.error || info.people);
      const desk = path.join(tmp, 'deskB'); fs.mkdirSync(desk);
      const res = await split(src, { desktopDir: desk });
      ok(res.ok && res.files.length === 2, 'two-row header split produces 2 files', res.error);
      const f = res.files.find(x => x.name === '张三');
      const wbOut = await loadWorkbook(f.path);
      const wsOut = wbOut.worksheets[0];
      const vals = [];
      wsOut.eachRow({ includeEmpty: false }, (row, r) => { const v = []; row.eachCell({ includeEmpty: false }, (c, i) => { if (i <= 4) v.push(c.value); }); vals.push(r + ':' + v.join('|')); });
      ok(vals.some(x => x.includes('应发工资')) && vals.some(x => x.includes('张三') && x.includes(8000)), 'two-row header preserved in output (header not corrupted, data kept)', vals);
    }

    // C. 公式无缓存结果：拆分结果带提示
    {
      const src = path.join(tmp, '11月骑手达标明细（公式）-王海洋.xlsx');
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.addRow(['序号', '主管', '招聘专员', '专员属性', '姓名', '达标金额']);
      ws.addRow([1, '王海洋', '杜文欣', '小象', '张三', { formula: '1+1' }]);
      await wb.xlsx.writeFile(src);
      const info = await analyze(src);
      ok(info.ok && info.formulaGaps === 1, 'formula without cached result detected', { gaps: info.formulaGaps });
      const desk = path.join(tmp, 'deskC'); fs.mkdirSync(desk);
      const res = await split(src, { desktopDir: desk });
      ok(res.ok && (res.warnings || []).some(w => /公式单元格/.test(w)), 'split result warns about formula gaps', res.warnings);
    }

    // D. 真实 11 月表基线（文件存在才测）
    {
      const real = 'C:/Users/Administrator/Desktop/11月骑手达标明 细（渌源达+派珩+冠兴+准点达+专员）-王海洋.xlsx';
      if (fs.existsSync(real)) {
        const desk = path.join(tmp, 'deskD'); fs.mkdirSync(desk);
        const res = await split(real, { desktopDir: desk });
        const got = {};
        for (const f of res.files || []) got[f.name] = f.detailCount;
        const expected = { '杜文欣': 14, '费景霞': 21, '何延彤': 39, '蒋欣然': 5, '王迎雪': 14, '吴春霞': 14, '朱娜': 7 };
        ok(res.ok && JSON.stringify(got) === JSON.stringify(expected) && (res.warnings || []).length === 0, 'real 11月 detail table baseline counts & no warnings', got);
        let bad = 0;
        for (const f of res.files || []) {
          const wb = await loadWorkbook(f.path);
          bad += countEmptyRows(wb.worksheets[0]);
          if (wb.worksheets[0].rowCount - 1 !== f.detailCount) bad++;
        }
        ok(bad === 0, 'real 11月 files have no blank rows and row counts match detailCount');
      } else {
        console.log('  SKIP real 11月 table (file not found)');
      }
    }
  } finally {
    try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
  }
  console.log(`\nSPLIT RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
