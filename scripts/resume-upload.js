/**
 * 断点续传：v1.0.12 上传中途 ECONNRESET，重跑 release.js 会重复上传同名分卷。
 * 这里只做三件事：删掉不完整的同名附件 → 补齐剩余分卷 → 按配额清理更早版本。
 */
const fs = require('fs');
const path = require('path');
const https = require('https');
const crypto = require('crypto');

const OWNER = 'one1eno';
const REPO = 'hr-data-workbench';
const VERSION = process.argv[2] || '1.0.12';
const KEEP = 3;
const token = (process.env.GITEE_TOKEN || '').trim();
const partsDir = path.join(__dirname, '..', 'dist', '_publish', 'parts');

function httpJson(method, urlPath, bodyObj) {
  return new Promise((resolve, reject) => {
    const body = bodyObj ? JSON.stringify(Object.assign({ access_token: token }, bodyObj)) : '';
    const req = https.request({
      host: 'gitee.com', path: urlPath, method,
      headers: Object.assign({ 'User-Agent': 'hr-workbench-release', Accept: 'application/json' },
        body ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(body) } : {}),
      timeout: 120000
    }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        const txt = Buffer.concat(chunks).toString('utf8');
        let j = null; try { j = JSON.parse(txt); } catch (_) {}
        if (res.statusCode >= 200 && res.statusCode < 300) return resolve(j || txt);
        reject(new Error(`HTTP ${res.statusCode} ${txt.slice(0, 200)}`));
      });
    });
    req.on('timeout', () => req.destroy(new Error('请求超时')));
    req.on('error', reject);
    if (body) req.write(body);
    req.end();
  });
}

const api = (method, p, body) =>
  httpJson(method, `/api/v5${p}${p.includes('?') ? '&' : '?'}access_token=${encodeURIComponent(token)}`, body);

function upload(releaseId, file) {
  return new Promise((resolve, reject) => {
    const boundary = '----hrwb' + crypto.randomBytes(8).toString('hex');
    const name = path.basename(file);
    const head = Buffer.from(
      `--${boundary}\r\nContent-Disposition: form-data; name="access_token"\r\n\r\n${token}\r\n`
      + `--${boundary}\r\nContent-Disposition: form-data; name="file"; filename="${name}"\r\n`
      + 'Content-Type: application/octet-stream\r\n\r\n', 'utf8');
    const tail = Buffer.from(`\r\n--${boundary}--\r\n`, 'utf8');
    const size = fs.statSync(file).size;
    const req = https.request({
      host: 'gitee.com',
      path: `/api/v5/repos/${OWNER}/${REPO}/releases/${releaseId}/attach_files`,
      method: 'POST',
      headers: {
        'Content-Type': `multipart/form-data; boundary=${boundary}`,
        'Content-Length': head.length + size + tail.length,
        'User-Agent': 'hr-workbench-release'
      },
      timeout: 900000
    }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        const txt = Buffer.concat(chunks).toString('utf8');
        let j = null; try { j = JSON.parse(txt); } catch (_) {}
        if (res.statusCode >= 200 && res.statusCode < 300 && j) return resolve(j);
        reject(new Error(`上传失败 HTTP ${res.statusCode} ${txt.slice(0, 200)}`));
      });
    });
    req.on('timeout', () => req.destroy(new Error('上传超时')));
    req.on('error', reject);
    req.write(head);
    const rs = fs.createReadStream(file);
    rs.on('error', reject);
    rs.pipe(req, { end: false });
    rs.on('end', () => { req.write(tail); req.end(); });
  });
}

const mb = n => (n / 1048576).toFixed(1) + ' MB';

(async () => {
  if (!token) throw new Error('缺少 GITEE_TOKEN');
  const rel = await api('GET', `/repos/${OWNER}/${REPO}/releases/tags/v${VERSION}`);
  console.log(`release #${rel.id} v${rel.tag_name}`);
  let files = await api('GET', `/repos/${OWNER}/${REPO}/releases/${rel.id}/attach_files`) || [];
  console.log('现有附件：', files.map(f => `${f.name}(${mb(f.size)})`).join(', ') || '无');

  const locals = fs.readdirSync(partsDir).filter(n => n.startsWith(`setup-${VERSION}`)).sort()
    .map(n => ({ name: n, size: fs.statSync(path.join(partsDir, n)).size }));

  // 1) 删掉大小不对（上次中断留下的半个文件）或数量超出的同名附件
  for (const f of files) {
    const local = locals.find(l => l.name === f.name);
    if (!local || local.size !== f.size) {
      console.log(`删除不完整附件 ${f.name}（远端 ${mb(f.size)}，本地 ${local ? mb(local.size) : '不存在'}）`);
      await api('DELETE', `/repos/${OWNER}/${REPO}/releases/${rel.id}/attach_files/${f.id}`);
    }
  }

  // 2) 补传缺失的
  files = await api('GET', `/repos/${OWNER}/${REPO}/releases/${rel.id}/attach_files`) || [];
  for (const l of locals) {
    if (files.some(f => f.name === l.name && f.size === l.size)) { console.log(`已存在 ${l.name}`); continue; }
    let ok = false;
    for (let attempt = 1; attempt <= 3 && !ok; attempt++) {
      try {
        console.log(`上传 ${l.name} ${mb(l.size)}（第 ${attempt} 次）`);
        await upload(rel.id, path.join(partsDir, l.name));
        ok = true;
      } catch (e) {
        console.log('  失败：' + e.message);
        if (attempt === 3) throw e;
        await new Promise(r => setTimeout(r, 4000));
      }
    }
  }

  // 3) 只留最近 KEEP 个版本的附件
  const rels = [];
  for (let page = 1; page <= 5; page++) {
    const batch = await api('GET', `/repos/${OWNER}/${REPO}/releases?per_page=100&page=${page}`) || [];
    rels.push(...batch);
    if (batch.length < 100) break;
  }
  const withParts = rels.filter(r => (r.assets || []).some(a => /\.part\d+$/.test(a.name || '')))
    .sort((a, b) => String(b.created_at || '').localeCompare(String(a.created_at || '')));
  console.log('带分卷的版本：', withParts.map(r => r.tag_name).join(', '));
  for (const r of withParts.slice(KEEP)) {
    const fsx = await api('GET', `/repos/${OWNER}/${REPO}/releases/${r.id}/attach_files`) || [];
    for (const f of fsx) {
      await api('DELETE', `/repos/${OWNER}/${REPO}/releases/${r.id}/attach_files/${f.id}`);
      console.log(`已删 ${r.tag_name}/${f.name} ${mb(f.size || 0)}`);
    }
  }

  files = await api('GET', `/repos/${OWNER}/${REPO}/releases/${rel.id}/attach_files`) || [];
  console.log('\n最终 v' + VERSION + ' 附件：');
  files.forEach(f => console.log(`  ${f.name}  ${mb(f.size)}`));
  console.log('OK');
})().catch(e => { console.error('失败：' + (e && e.message)); process.exit(1); });
