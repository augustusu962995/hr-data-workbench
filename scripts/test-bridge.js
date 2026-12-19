// 漏斗网页版桥接服务回归：静态资源、快照增删查、畸形 URL、路径穿越防护
// 运行：node scripts/test-bridge.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const http = require('http');
const bridge = require('../core/funnel-bridge');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}
function req(port, method, urlPath, body) {
  return new Promise((resolve, reject) => {
    const buf = body ? Buffer.from(JSON.stringify(body), 'utf8') : null;
    const r = http.request({ host: '127.0.0.1', port, method, path: urlPath, headers: buf ? { 'Content-Type': 'application/json', 'Content-Length': buf.length } : {} }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => resolve({ status: res.statusCode, text: Buffer.concat(chunks).toString('utf8'), headers: res.headers }));
    });
    r.setTimeout(3000, () => r.destroy(new Error('request timeout')));
    r.on('error', reject);
    if (buf) r.write(buf);
    r.end();
  });
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'bridge_test_'));
  let port = 0;
  try {
    port = await bridge.start(18791, { dataDir: tmp });
    ok(port > 0, 'bridge starts on port', port);

    let r = await req(port, 'GET', '/api/ping');
    ok(r.status === 200 && JSON.parse(r.text).ok === true, 'GET /api/ping');

    r = await req(port, 'GET', '/index.html');
    ok(r.status === 200 && /<html/i.test(r.text) && /text\/html/.test(r.headers['content-type'] || ''), 'GET /index.html static file');

    r = await req(port, 'POST', '/api/snapshots', { date: '2026-12-19', label: '测试', rows: [{ biz: '京东闪购', invite: 10, arrive: 8, hire: 5, offer: 6 }] });
    ok(r.status === 200 && JSON.parse(r.text).ok === true, 'POST /api/snapshots');
    r = await req(port, 'GET', '/api/snapshots');
    let snaps = JSON.parse(r.text).snapshots || [];
    ok(snaps.length === 1 && snaps[0].date === '2026-12-19' && snaps[0].rows[0].biz === '淘宝闪购', 'GET /api/snapshots returns saved rows with legacy biz fixed', snaps);
    ok(fs.existsSync(path.join(tmp, '2026-12-19.json')) && fs.readdirSync(tmp).every(f => !f.endsWith('.tmp')), 'snapshot write is atomic (no temp leftovers)');

    r = await req(port, 'POST', '/api/snapshots', { date: '2026/12/19', rows: [{ invite: 1 }] });
    ok(r.status === 400 && /YYYY-MM-DD/.test(r.text), 'POST bad date → 400');
    r = await req(port, 'POST', '/api/snapshots', { date: '2026-12-20', rows: [] });
    ok(r.status === 400 && /没有数据/.test(r.text), 'POST empty rows → 400');

    r = await req(port, 'GET', '/%E0%A4%A');
    ok(r.status === 400 && /编码不合法/.test(r.text), 'malformed URL encoding → 400 (no hang)', { status: r.status, text: r.text.slice(0, 80) });
    r = await req(port, 'GET', '/..%2f..%2fpackage.json');
    ok((r.status === 403 || r.status === 404) && !/hr-data-workbench/.test(r.text), 'path traversal blocked', { status: r.status, text: r.text.slice(0, 80) });

    r = await req(port, 'DELETE', '/api/snapshots/2026-12-19');
    ok(r.status === 200 && JSON.parse(r.text).ok === true, 'DELETE /api/snapshots/:date');
    r = await req(port, 'DELETE', '/api/snapshots/2026-12-19');
    ok(r.status === 404 && /没有这一期/.test(r.text), 'DELETE missing snapshot → 404');
    r = await req(port, 'DELETE', '/api/snapshots/2026-13-99');
    ok(r.status === 400, 'DELETE bad date → 400');
  } finally {
    try { bridge.stop(); } catch (_) {}
    try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
  }
  console.log(`\nBRIDGE RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
