// 入职漏斗统计回归：业务线改名修正、漏斗指标、分组对比、快照存取校验
// 运行：node scripts/test-funnel.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const funnel = require('../core/funnel');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'funnel_test_'));
  try {
    const fixed = funnel.fixBizRows([{ biz: '京东闪购', invite: 10 }, { biz: '小象超市', invite: 5 }, { biz: ' 闪购 ', invite: 1 }]);
    ok(fixed[0].biz === '淘宝闪购' && fixed[1].biz === '小象超市' && fixed[2].biz === '淘宝闪购', 'fixBizRows maps legacy biz names');

    const a = funnel.analyze([{ invite: 100, arrive: 50, hire: 20, offer: 30 }, { invite: 50, arrive: 25, hire: 5, offer: 10 }]);
    ok(a.invite === 150 && a.arrive === 75 && a.hire === 25 && Math.abs(a.arriveRate - 0.5) < 1e-9 && Math.abs(a.hireRate - 25 / 75) < 1e-9, 'analyze totals & rates', a);

    const rowsA = [{ city: '北京', invite: 100, arrive: 50, hire: 20, offer: 30 }, { city: '天津', invite: 50, arrive: 25, hire: 5, offer: 10 }];
    const rowsB = [{ city: '北京', invite: 100, arrive: 40, hire: 10, offer: 12 }, { city: '上海', invite: 20, arrive: 10, hire: 2, offer: 4 }];
    const cmp = funnel.compare(rowsA, rowsB, 'city');
    const bj = cmp.items.find(x => x.key === '北京');
    const sh = cmp.items.find(x => x.key === '上海');
    ok(cmp.ok && cmp.items.length === 3, 'compare returns 3 city groups', cmp.items.map(x => x.key));
    ok(bj && bj.diffHire === 10 && Math.abs(bj.diffPP - (0.4 - 0.25) * 100) < 1e-9, 'compare Beijing hire diff & pp diff', bj);
    ok(sh && sh.hireA === 0 && sh.hireB === 2 && sh.diffHire === -2, 'compare groups only in B', sh);

    funnel.setDataDir(tmp);
    funnel.saveSnapshot('2026-12-18', '测试', [{ biz: '京东闪购', invite: 3, arrive: 2, hire: 1, offer: 1 }]);
    const loaded = funnel.loadSnapshot('2026-12-18');
    ok(loaded.date === '2026-12-18' && loaded.rows[0].biz === '淘宝闪购' && funnel.listSnapshots().some(s => s.date === '2026-12-18' && s.rows === 1), 'snapshot save/load roundtrip + legacy biz fix + list');
    let msg = '';
    try { funnel.saveSnapshot('2026/12/18', 'x', []); } catch (e) { msg = e.message; }
    ok(/YYYY-MM-DD/.test(msg), 'saveSnapshot rejects bad date', msg);
    funnel.deleteSnapshot('2026-12-18');
    ok(!funnel.listSnapshots().some(s => s.date === '2026-12-18'), 'deleteSnapshot removes snapshot');
  } finally {
    try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
  }
  console.log(`\nFUNNEL RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
