// 入职漏斗 OCR 文本解析回归：城市识别（含小城市）、合计行剔除、业务线/主体识别、差异标记
// 运行：node scripts/test-ocr-text.js
'use strict';
const { parseText, toTsv } = require('../core/ocr');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}

(async () => {
  const text = [
    '业务线\t主体\t城市\t邀约\t到面\t入职人数\t入职面单',
    '小象超市 北京 100 80 60 50',
    '小象超市 莆田 50 30 20 10',
    '京东秒送 GX 石家庄 120 90 60 55',
    '闪购 PH 廊坊 40 30 20 15',
    '合计 310 230 160 130'
  ].join('\n');
  const r = parseText(text);
  ok(r.ok && r.rows.length === 4, 'parseText returns 4 rows and skips 合计 row', { n: r.rows.length, rows: r.rows });
  ok(r.rows.map(x => x.city).join(',') === '北京,莆田,石家庄,廊坊', 'cities recognized incl. 莆田 (expanded city dict)', r.rows.map(x => x.city));
  ok(r.rows[0].biz === '小象超市' && r.rows[1].biz === '小象超市' && r.rows[2].biz === '京东秒送' && r.rows[3].biz === '淘宝闪购', 'biz detection', r.rows.map(x => x.biz));
  ok(r.rows[0].org === 'LYD' && r.rows[2].org === 'GX' && r.rows[3].org === 'PH', 'org detection (inherit / explicit)', r.rows.map(x => x.org));
  ok(r.rows[0].invite === 100 && r.rows[0].arrive === 80 && r.rows[0].hire === 60 && r.rows[0].offer === 50, 'numeric columns mapped');
  const bad = parseText('小象超市 北京 10 20 30 8');
  ok(bad.rows.length === 1 && (bad.rows[0].flags || []).includes('到面>邀约') && (bad.rows[0].flags || []).includes('入职>到面'), 'invalid funnel flags marked', bad.rows[0]);
  ok(toTsv(r.tables).split('\n').length === 5 && /北京\t100\t80\t60\t50/.test(toTsv(r.tables)), 'toTsv format');
  const empty = parseText('这里没有数字');
  ok(empty.rows.length === 0 && empty.warnings.length > 0, 'no numeric text gives warning');
  console.log(`\nOCR TEXT RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
