#!/usr/bin/env node
/**
 * 只清 Gitee Release 附件配额：保留最近 2 个带分卷的版本，更早的只删附件、保留说明。
 * 配额满导致上传报 400 时，先跑这个，再跑 resume-upload.js <version>。
 */
const https = require('https');
const token = process.env.GITEE_TOKEN || '';
if (!token) { console.error('缺少 GITEE_TOKEN'); process.exit(1); }
const OWNER = 'one1eno', REPO = 'hr-data-workbench', KEEP = 3;

function api(method, apiPath) {
  const url = new URL(`https://gitee.com/api/v5${apiPath}`);
  url.searchParams.set('access_token', token);
  return new Promise((resolve, reject) => {
    const req = https.request({
      method, hostname: url.hostname, path: url.pathname + url.search,
      headers: { 'User-Agent': 'hr-workbench-release' }, timeout: 30000
    }, res => {
      let s = '';
      res.on('data', d => s += d);
      res.on('end', () => {
        if (res.statusCode >= 400) return reject(new Error(`HTTP ${res.statusCode} ${s.slice(0, 160)}`));
        try { resolve(s ? JSON.parse(s) : null); } catch { resolve(s); }
      });
    });
    req.on('error', reject);
    req.on('timeout', () => req.destroy(new Error('timeout')));
    req.end();
  });
}

(async () => {
  const rels = [];
  for (let page = 1; page <= 5; page++) {
    const batch = await api('GET', `/repos/${OWNER}/${REPO}/releases?per_page=100&page=${page}`) || [];
    rels.push(...batch);
    if (batch.length < 100) break;
  }
  const withParts = rels.filter(r => (r.assets || []).some(a => /\.part\d+$/.test(a.name || '')))
    .sort((a, b) => String(b.created_at || '').localeCompare(String(a.created_at || '')));
  console.log('带分卷的版本：', withParts.map(r => r.tag_name).join(', ') || '无');
  let freed = 0;
  for (const r of withParts.slice(KEEP)) {
    const files = await api('GET', `/repos/${OWNER}/${REPO}/releases/${r.id}/attach_files`) || [];
    for (const f of files) {
      await api('DELETE', `/repos/${OWNER}/${REPO}/releases/${r.id}/attach_files/${f.id}`);
      freed += f.size || 0;
      console.log(`已删 ${r.tag_name}/${f.name} ${(f.size / 1048576).toFixed(1)} MB`);
    }
  }
  console.log(`释放 ${(freed / 1048576).toFixed(1)} MB`);
})().catch(e => { console.error('失败：' + e.message); process.exit(1); });
