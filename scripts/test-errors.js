// 异常输入演练：损坏文件 / 空数据表 / 后台线程错误传递，全部应给中文可操作提示，不静默不卡死
// 运行：node scripts/test-errors.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const ExcelJS = require('exceljs');
const { Worker } = require('worker_threads');
const { analyze } = require('../core/salarysplit');
const { compare: tableCompare } = require('../core/tablediff');
const { compare: wbCompare } = require('../core/workbookdiff');
const { compare: siteCompare } = require('../core/sitediff');
const { compareFiles: attCompare } = require('../core/attendance');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}
async function expectReject(promise, re, name) {
  let msg = '';
  try { await promise; } catch (e) { msg = (e && e.message) || String(e); }
  ok(re.test(msg), name, msg || '没有抛错');
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'err_test_'));
  try {
    const bad = path.join(tmp, '损坏的表格.xlsx');
    fs.writeFileSync(bad, 'this is not an excel workbook');
    const emptyDetail = path.join(tmp, '11月骑手达标明细（空表）-王海洋.xlsx');
    {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.addRow(['序号', '主管', '招聘专员', '专员属性', '姓名']);
      await wb.xlsx.writeFile(emptyDetail);
    }

    await expectReject(analyze(bad), /不是有效|损坏|读取表格失败/, 'salarysplit corrupt file → 中文错误');
    await expectReject(tableCompare(bad, bad, {}), /不是有效|损坏|读取表格失败/, 'tablediff corrupt file → 中文错误');
    await expectReject(wbCompare(bad, bad), /不是有效|损坏|读取表格失败/, 'workbookdiff corrupt file → 中文错误');
    await expectReject(siteCompare(bad, bad), /不是有效|损坏|读取表格失败/, 'sitediff corrupt file → 中文错误');
    await expectReject(attCompare(bad, bad, {}, () => {}), /不是有效|损坏|读取表格失败/, 'attendance corrupt file → 中文错误');

    const emptyRes = await analyze(emptyDetail);
    ok(emptyRes && emptyRes.ok === false && /没有读到专员姓名/.test(emptyRes.error || ''), 'salarysplit empty detail table → 明确中文原因', emptyRes && emptyRes.error);

    // 后台工作线程：损坏文件应把中文错误原样传回父线程（界面靠它弹提示）
    const workerMsg = await new Promise((resolve) => {
      const w = new Worker(path.join(__dirname, '..', 'core', 'task-worker.js'), {
        workerData: { moduleName: 'salarysplit', method: 'split', args: [bad, { desktopDir: tmp }] }
      });
      let out = null;
      w.on('message', m => { if (m && (m.type === 'error' || m.type === 'result')) { out = m; w.terminate(); } });
      w.on('error', e => { out = { type: 'error', error: e.message }; });
      w.on('exit', () => resolve(out));
      setTimeout(() => { try { w.terminate(); } catch (_) {} resolve(out); }, 8000);
    });
    ok(workerMsg && workerMsg.type === 'error' && /不是有效|损坏|读取表格失败/.test(workerMsg.error || ''), 'worker thread forwards Chinese error to parent', workerMsg);
  } finally {
    try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
  }
  console.log(`\nERRORS RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
