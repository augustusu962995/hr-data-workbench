// 考勤核对回归：考勤机/人工表读取、差异分类、姓名写法兜底、周期识别、标注版导出
// 运行：node scripts/test-attendance.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const ExcelJS = require('exceljs');
const { compareFiles, detectPeriod, parseMachineCell, parseManualMark, exportAnnotatedManual } = require('../core/attendance');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'att_test_'));
  try {
    // 单元格解析单元测试
    ok(parseMachineCell('迟到5分钟').late === 5 && parseMachineCell('迟到5分钟').kind === 'other', 'parse machine late');
    ok(parseMachineCell('旷工60分钟').absent === 1 && parseMachineCell('旷工60分钟').kind === 'absent', 'parse machine absent');
    ok(parseMachineCell('事假4小时').leaveType === '事假' && parseMachineCell('事假4小时').leaveHours === 4, 'parse machine leave');
    ok(parseMachineMarkSafe(), 'parse manual marks');
    function parseMachineMarkSafe() {
      return parseManualMark('√').kind === 'normal' && parseManualMark('休').kind === 'rest' && parseManualMark('半天').kind === 'half' && parseManualMark('请假').kind === 'leave' && parseManualMark('离职').kind === 'resigned';
    }

    // 周期识别
    const p = detectPeriod('20261101-20261130考勤机.xlsx', '2026年11月考勤统计.xlsx');
    ok(p && p.year === 2026 && p.month === 11, 'detectPeriod from file names', p);

    // 构造考勤机表（30 天列）与人工表（1..30 数字表头）
    const days = Array.from({ length: 30 }, (_, i) => i + 1);
    const machineFile = path.join(tmp, '20261101-20261130考勤机.xlsx');
    {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('月报');
      const header = ['姓名', '账号', '规则', ...days.map(d => `11-${String(d).padStart(2, '0')}`)];
      ws.addRow(header);
      const mkDay = (d, val) => { const arr = days.map(x => x === d ? val : '正常'); return arr; };
      ws.addRow(['张三', '001', 'A', ...days.map(() => '正常')]);
      ws.addRow(['李四', '002', 'A', ...mkDay(2, '迟到5分钟').map((v, i) => i === 1 ? v : (i === 2 ? '缺卡1次' : v))]);
      ws.addRow(['王五', '003', 'A', ...mkDay(4, '事假8小时')]);
      ws.addRow(['E吴春玲', '004', 'A', ...days.map(() => '正常')]);
      await wb.xlsx.writeFile(machineFile);
    }
    const manualFile = path.join(tmp, '2026年11月考勤统计.xlsx');
    {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('11月考勤');
      ws.addRow(['姓名', ...days]);
      const mk = (fn) => days.map(fn);
      ws.addRow(['张三', ...mk(() => '√')]);
      ws.addRow(['李四', ...mk(d => d === 3 ? '√' : '√')]);   // day2 空白、day3 正常
      ws.addRow(['王五', ...mk(d => d === 4 ? '' : '√')]);
      ws.addRow(['吴春玲', ...mk(() => '√')]);
      ws.addRow(['赵六', ...mk(() => '√')]);
      await wb.xlsx.writeFile(manualFile);
    }

    const t0 = Date.now();
    const res = await compareFiles(machineFile, manualFile, {}, () => {});
    const ms = Date.now() - t0;
    console.log('  compareFiles ok=', res.ok, 'total=', res.total, 'summary=', JSON.stringify(res.summary), 'ms=', ms);
    ok(res.ok && res.total === 3, 'compare totals 3 diffs', { total: res.total, summary: res.summary, diffs: (res.diffs || []).map(d => d.name + ':' + d.type) });
    const types = (res.diffs || []).map(d => d.type).sort().join(',');
    ok(types === ['未打卡', '请假', '迟到'].sort().join(','), 'diff types late/absent/leave', types);
    ok((res.notes || []).some(n => /E吴春玲|吴春玲/.test(n)), 'name spelling variant matched & noted', res.notes);
    ok((res.notes || []).some(n => /赵六/.test(n)), 'manual-only person noted');
    ok((res.diffs || []).every(d => d.date.startsWith('2026-11-')), 'diff dates use detected period');

    // 多月份工作表选择：2 月不能误选「12月」工作表（子串「2月」），有精确 2 月表时优先它
    {
      const multi = path.join(tmp, '2026年考勤多表.xlsx');
      const wb = new ExcelJS.Workbook();
      const addSheet = (name, person, n) => {
        const ws = wb.addWorksheet(name);
        ws.addRow(['姓名', ...days]);
        for (let i = 0; i < n; i++) ws.addRow([person + i, ...days.map(() => '√')]);
      };
      addSheet('12月考勤', '甲', 1);
      addSheet('其它考勤', '乙', 3);
      addSheet('其它考勤2', '丙', 2);
      await wb.xlsx.writeFile(multi);
      const { parseManual } = require('../core/attendance');
      const picked = await parseManual(multi, 2);
      ok(picked.sheet !== '12月考勤', 'month=2 must not pick 12月 sheet by substring', picked.sheet);
      ok(picked.sheet === '其它考勤', 'month=2 falls back to largest sheet when no Feb sheet', picked.sheet);
      // 有精确「2月」表时优先它（即使人数更少）
      const multi2 = path.join(tmp, '2026年考勤多表2.xlsx');
      const wb2 = new ExcelJS.Workbook();
      const addSheet2 = (name, person, n) => {
        const ws = wb2.addWorksheet(name);
        ws.addRow(['姓名', ...days]);
        for (let i = 0; i < n; i++) ws.addRow([person + i, ...days.map(() => '√')]);
      };
      addSheet2('12月考勤', '甲', 5);
      addSheet2('02月考勤', '乙', 1);
      await wb2.xlsx.writeFile(multi2);
      const picked2 = await parseManual(multi2, 2);
      ok(picked2.sheet === '02月考勤', 'exact 02月 sheet is preferred over larger 12月 sheet', picked2.sheet);
    }

    // 真实考勤机月报样本（存在才测）
    {
      const mf = 'C:/Users/Administrator/Desktop/站收回/上下班打卡_月报_20241101-20241130.xlsx';
      if (fs.existsSync(mf)) {
        const { parseMachine } = require('../core/attendance');
        const r = await parseMachine(mf);
        ok(r.records.length === 43 && Object.keys(r.dateCols).length === 30 && /正常/.test(r.records[0].days[1].raw), 'real machine export parses 43 people x 30 days');
      } else console.log('  SKIP real machine export (file not found)');
    }

    // 标注版导出：差异格标红 + 差异清单 sheet，且自检通过
    const outFile = path.join(tmp, '标注版_11月考勤.xlsx');
    const ex = await exportAnnotatedManual(res, manualFile, outFile);
    ok(ex.ok && fs.existsSync(outFile), 'annotated export written', ex);
    console.log('  annotated marked=', ex.marked, 'skipped=', ex.skipped, 'markedOk=', ex.markedOk);
  } finally {
    try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
  }
  console.log(`\nATTENDANCE RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
