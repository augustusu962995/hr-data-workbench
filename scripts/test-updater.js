// 在线更新器回归：模拟更新服务器（version.json + 分卷附件 + Range 续传 + SHA256 校验）
// 运行：node scripts/test-updater.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const http = require('http');
const crypto = require('crypto');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}
const sha = buf => crypto.createHash('sha256').update(buf).digest('hex');

(async () => {
  const root = path.join(os.tmpdir(), 'hr-workbench-update');
  const cleanupDir = v => { try { fs.rmSync(path.join(root, v), { recursive: true, force: true }); } catch (_) {} };
  const payload1 = crypto.randomBytes(160 * 1024);
  const payload2 = crypto.randomBytes(90 * 1024);
  const full = Buffer.concat([payload1, payload2]);
  const part1 = 'setup-9.9.9.part1', part2 = 'setup-9.9.9.part2';

  let current = {
    version: '9.9.9',
    parts: { [part1]: payload1, [part2]: payload2 },
    meta: () => ({ version: '9.9.9', date: '2026-12-19', notes: ['测试更新'], installer: { name: 'setup-test.exe', size: full.length, sha256: sha(full), parts: [{ name: part1, size: payload1.length }, { name: part2, size: payload2.length }] } })
  };
  const seen = [];
  const server = http.createServer((req, res) => {
    const url = req.url.split('?')[0];
    if (url === '/version.json') { res.writeHead(200, { 'Content-Type': 'application/json' }); return res.end(JSON.stringify(current.meta())); }
    if (url.startsWith('/parts/')) {
      const name = decodeURIComponent(url.slice('/parts/'.length));
      const buf = current.parts[name] || (current.override && current.override[name]);
      if (!buf) { res.writeHead(404); return res.end('not found'); }
      const range = req.headers.range || '';
      seen.push({ url, range });
      const m = /^bytes=(\d+)-$/.exec(range);
      if (m) {
        const from = Number(m[1]);
        res.writeHead(206, { 'Content-Type': 'application/octet-stream', 'Content-Range': `bytes ${from}-${buf.length - 1}/${buf.length}`, 'Content-Length': buf.length - from });
        return res.end(buf.slice(from));
      }
      res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': buf.length });
      return res.end(buf);
    }
    res.writeHead(404); res.end('not found');
  });
  await new Promise(r => server.listen(0, '127.0.0.1', r));
  const port = server.address().port;
  process.env.HR_UPDATE_BASE = `http://127.0.0.1:${port}`;
  const updater = require('../core/updater');

  try {
    ok(updater.cmpVersion('1.0.10', '1.0.9') === 1 && updater.cmpVersion('1.0.9', '1.0.9') === 0 && updater.cmpVersion('1.0.9', '1.1.0') === -1, 'cmpVersion ordering');

    const info = await updater.check();
    ok(info.ok && info.configured && info.hasUpdate && info.latest.version === '9.9.9' && info.latest.parts.length === 2, 'check() sees newer version + parts', info);

    // 预置半截分卷测试断点续传（.part 文件 5000 字节 → 应发 Range 请求）
    cleanupDir('9.9.9');
    const dir = path.join(root, '9.9.9');
    fs.mkdirSync(dir, { recursive: true });
    fs.writeFileSync(path.join(dir, part1 + '.part'), payload1.slice(0, 5000));

    const prog = [];
    const dl = await updater.download(p => { if (prog.length < 200) prog.push(p); });
    ok(dl.ok && fs.existsSync(dl.path) && dl.size === full.length && dl.version === '9.9.9', 'download merges parts into installer', { ok: dl.ok, error: dl.error, size: dl.size });
    if (dl.ok) {
      const got = fs.readFileSync(dl.path);
      ok(got.equals(full), 'merged installer bytes equal original payload');
    }
    ok(seen.some(x => x.url.endsWith(part1) && x.range === 'bytes=5000-'), 'resume sends Range: bytes=5000- for partial part', seen.filter(x => x.url.endsWith(part1)));
    ok(prog.some(p => p.phase === 'connect') && prog.some(p => p.phase === 'download') && prog.some(p => p.phase === 'verify') && prog.some(p => p.phase === 'done'), 'progress phases connect/download/verify/done', [...new Set(prog.map(p => p.phase))]);
    ok(!fs.existsSync(path.join(dir, part1)) && !fs.existsSync(path.join(dir, part2)), 'part files cleaned after successful merge');

    // 校验失败：安装包校验不通过 → 删除产物并给中文提示
    cleanupDir('9.9.9'); cleanupDir('9.9.10');
    const p1 = Buffer.from('AAAA'), p2 = Buffer.from('BBBB');
    const badMeta = { version: '9.9.10', date: '2026-12-19', notes: [], installer: { name: 'bad-setup.exe', size: 8, sha256: '0'.repeat(64), parts: [{ name: 'setup-9.9.10.part1', size: 4 }, { name: 'setup-9.9.10.part2', size: 4 }] } };
    current = { version: '9.9.10', parts: { 'setup-9.9.10.part1': p1, 'setup-9.9.10.part2': p2 }, meta: () => badMeta };
    const dl2 = await updater.download(() => {});
    ok(dl2.ok === false && /校验失败/.test(dl2.error || ''), 'checksum mismatch → Chinese error', dl2);
    const badDir = path.join(root, '9.9.10');
    ok(!fs.existsSync(path.join(badDir, 'bad-setup.exe')), 'corrupted installer removed after checksum mismatch');

    // 无更新场景
    current = { version: '0.0.1', parts: {}, meta: () => ({ version: '0.0.1', installer: { name: 'x.exe', size: 1, sha256: '', parts: [] } }) };
    const info2 = await updater.check();
    ok(info2.ok && info2.hasUpdate === false, 'check() reports no update for older remote version');
  } finally {
    try { cleanupDir('9.9.9'); cleanupDir('9.9.10'); } catch (_) {}
    try { server.close(); } catch (_) {}
  }
  console.log(`\nUPDATER RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
