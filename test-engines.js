// 开发期引擎自测（不参与打包）
const a = require('./core/attendance');
const t = require('./core/tablediff');

(async () => {
  const A = 'C:/Users/Administrator/Desktop/2906招聘组上下班打卡_月报_20261001-20261031.xlsx';
  const B = 'C:/Users/Administrator/Desktop/薪资/新零售C组考勤2026年10月.xlsx';
  const machine = await a.parseMachine(A);
  const manual = await a.parseManual(B, 10);
  console.log('machine:', machine.sheet, 'people', machine.records.length, 'days', Object.keys(machine.dateCols).length);
  console.log('manual:', manual.sheet, 'people', manual.records.length, 'days', Object.keys(manual.dateCols).length);
  console.log('manual source row', manual.sourceRow, 'key cols sample', Object.entries(manual.dateCols).slice(0, 3));
  const r = a.compare(machine, manual, { month: 10 });
  console.log('summary:', JSON.stringify(r.summary), 'total', r.total, 'matched', r.matchedPeople);
  console.log('duplicates:', JSON.stringify(r.duplicateInfo));
  console.log('notes sample:', r.notes.slice(0, 5));
  console.log('diff sample:', r.diffs.slice(0, 8));
  const byName = {};
  r.diffs.forEach(d => { byName[d.name] = (byName[d.name] || 0) + 1; });
  console.log('byName:', JSON.stringify(byName));
})().catch(e => { console.error('TEST FAIL', e); process.exit(1); });
