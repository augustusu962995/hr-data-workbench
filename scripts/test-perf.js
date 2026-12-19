// 大表拆分性能基准：3000 行 × 6 位专员，校验条数/空行/耗时（改动删行或压缩逻辑后必跑）
// 运行：node scripts/test-perf.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const ExcelJS = require('exceljs');
const { loadWorkbook } = require('../core/excelload');
const { split } = require('../core/salarysplit');

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'perf_test_'));
  let failed = 0;
  try {
    const N = 3000, P = 6;
    const src = path.join(tmp, '11月骑手达标明细（性能基准）-王海洋.xlsx');
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.addRow(['序号', '主管', '招聘专员', '专员属性', '城市', '主体', '责任人', '门店组编号', '门店名称', '骑手ID', '姓名', '入职时间', '收集月份', '达标金额']);
    const people = Array.from({ length: P }, (_, i) => '专员' + (i + 1));
    for (let i = 0; i < N; i++) {
      ws.addRow([i + 1, '王海洋', people[i % P], '小象', '北京', '渌源达', '自营', 'SJ' + (i % 50), '站点' + (i % 50), 1000000 + i, '骑手' + i, '2026/11/20', '11月', 0]);
    }
    await wb.xlsx.writeFile(src);
    const desk = path.join(tmp, 'desk'); fs.mkdirSync(desk);
    const t0 = Date.now();
    const res = await split(src, { desktopDir: desk });
    const ms = Date.now() - t0;
    console.log(`  ${N} 行 × ${P} 位专员拆分耗时 ${ms}ms（${(ms / 1000).toFixed(1)}s）`);
    if (!res.ok || (res.files || []).length !== P || (res.warnings || []).length) { failed++; console.log('  FAIL split result', res.error || res.warnings); }
    else {
      let bad = 0;
      for (const f of res.files) {
        if (f.detailCount !== N / P) bad++;
        const out = await loadWorkbook(f.path);
        if (out.worksheets[0].rowCount - 1 !== N / P) bad++;
      }
      if (bad) { failed++; console.log('  FAIL row counts', bad); } else console.log('  PASS row counts for all people');
    }
    if (ms > 30000) { failed++; console.log(`  FAIL too slow: ${ms}ms > 30000ms`); }
    else console.log('  PASS performance budget (<= 30s)');
  } finally {
    try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
  }
  console.log(failed ? '\nPERF RESULT FAIL' : '\nPERF RESULT PASS');
  process.exit(failed ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
