// 用打包后的 Electron 二进制（ELECTRON_RUN_AS_NODE）验证封装环境
const path = require('path');
const root = path.resolve(__dirname, 'dist', 'win-unpacked', 'resources', 'app');
const attendance = require(path.join(root, 'core', 'attendance'));
const tablediff = require(path.join(root, 'core', 'tablediff'));
const ocr = require(path.join(root, 'core', 'ocr'));

(async () => {
  const out = {};
  try {
    const m = await attendance.parseMachine('C:/Users/Administrator/Desktop/2906招聘组上下班打卡_月报_20261001-20261031.xlsx');
    const b = await attendance.parseManual('C:/Users/Administrator/Desktop/薪资/新零售C组考勤2026年10月.xlsx', 10);
    const r = attendance.compare(m, b, { month: 10 });
    out.attendance = { ok: r.ok, total: r.total, summary: r.summary };
  } catch (e) { out.attendance = { ok: false, error: e.message || String(e) }; }
  try {
    const f = 'C:/Users/Administrator/Desktop/薪资/C组资源使用2026年10月.xlsx';
    const r = await tablediff.compare(f, f, { headerA: 0, headerB: 0, keyA: 0, keyB: 0 });
    out.table = { ok: r.ok, rows: r.meta.rowsA, identical: r.identicalRows };
  } catch (e) { out.table = { ok: false, error: e.message || String(e) }; }
  try {
    const img = path.join(root, 'data', '_ocr_test.png');
    const r = await ocr.recognize(img);
    out.ocr = { ok: r.ok, ms: r.ms, text: (r.text || '').trim().slice(0, 80) };
    await ocr.terminate();
  } catch (e) { out.ocr = { ok: false, error: e.message || String(e) }; }
  console.log(JSON.stringify(out, null, 2));
  process.exit(0);
})().catch(e => { console.error(e); process.exit(1); });
