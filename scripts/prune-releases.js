#!/usr/bin/env node
/**
 * Gitee 上只保留最近 KEEP 个版本：
 *   - 删除更早的 Release（先删其附件）
 *   - 删除更早的 tag
 * 用法：GITEE_TOKEN=xxx node scripts/prune-releases.js [--keep 3] [--dry-run]
 */
const https = require('https');

const token = process.env.GITEE_TOKEN || '';
if (!token) { console.error('缺少 GITEE_TOKEN'); process.exit(1); }
const OWNER = 'one1eno', REPO = 'hr-data-workbench';
const args = process.argv.slice(2);
const DRY = args.includes('--dry-run');
const keepArg = args.indexOf('--keep');
const KEEP = keepArg >= 0 && args[keepArg + 1] ? Math.max(1, Number(args[keepArg + 1]) || 3) : 3;

function api(method, apiPath, withToken = true) {
  const sep = apiPath.includes('?') ? '&' : '?';
  const path = `/api/v5${apiPath}` + (withToken ? `${sep}access_token=${encodeURIComponent(token)}` : '');
  return new Promise((resolve, reject) => {
    const req = https.request({
      method, hostname: 'gitee.com', path,
      headers: { 'User-Agent': 'hr-workbench-release', Accept: 'application/json' }, timeout: 30000
    }, res => {
      let s = '';
      res.on('data', d => s += d);
      res.on('end', () => {
        if (res.statusCode >= 400) return reject(new Error(`HTTP ${res.statusCode} ${s.slice(0, 160)}`));
        try { resolve(s ? JSON.parse(s) : null); } catch (_) { resolve(s); }
      });
    });
    req.on('error', reject);
    req.on('timeout', () => req.destroy(new Error('timeout')));
    req.end();
  });
}
const sleep = ms => new Promise(r => setTimeout(r, ms));
function verKey(tag) {
  const m = String(tag || '').match(/(\d+)\.(\d+)\.(\d+)/);
  return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : [0, 0, 0];
}
function cmpVer(a, b) {
  const ka = verKey(a.tag_name || a.name), kb = verKey(b.tag_name || b.name);
  for (let i = 0; i < 3; i++) if (ka[i] !== kb[i]) return kb[i] - ka[i];
  return String(b.created_at || b.commit && b.commit.date || '').localeCompare(String(a.created_at || a.commit && a.commit.date || ''));
}

(async () => {
  const rels = [];
  for (let page = 1; page <= 10; page++) {
    const batch = await api('GET', `/repos/${OWNER}/${REPO}/releases?per_page=100&page=${page}`) || [];
    rels.push(...batch);
    if (batch.length < 100) break;
  }
  rels.sort(cmpVer);
  const keep = rels.slice(0, KEEP);
  const drop = rels.slice(KEEP);
  console.log(`Release 共 ${rels.length} 个；保留最近 ${KEEP} 个：${keep.map(r => r.tag_name).join('、')}`);
  console.log(`待删除 ${drop.length} 个：${drop.map(r => r.tag_name).join('、')}`);

  const keepTags = new Set(keep.map(r => r.tag_name));
  for (const r of drop) {
    console.log(`  - ${r.tag_name} (id ${r.id})`);
    if (DRY) continue;
    let files = [];
    try { files = await api('GET', `/repos/${OWNER}/${REPO}/releases/${r.id}/attach_files`) || []; } catch (_) {}
    for (const f of files) {
      try { await api('DELETE', `/repos/${OWNER}/${REPO}/releases/${r.id}/attach_files/${f.id}`); }
      catch (e) { console.log(`      删附件失败 ${f.name}: ${e.message}`); }
    }
    try { await api('DELETE', `/repos/${OWNER}/${REPO}/releases/${r.id}`); }
    catch (e) { console.log(`      删 Release 失败: ${e.message}`); }
    await sleep(120);
  }

  // Gitee OpenAPI 没有删除 tag 的接口，旧标签用 git push --delete 清掉（删 Release 不会自动删 tag）
  let tags = [];
  try { tags = await api('GET', `/repos/${OWNER}/${REPO}/tags?per_page=100`) || []; } catch (e) { console.log('查询 tags 失败：' + e.message); }
  const stale = tags.filter(t => /^v\d+\.\d+\.\d+$/.test(t.name || '') && !keepTags.has(t.name));
  if (stale.length) {
    console.log(`清理残留 tag ${stale.length} 个：${stale.map(t => t.name).join('、')}`);
    if (!DRY) {
      const { execFileSync } = require('child_process');
      const fs = require('fs'), os = require('os'), path = require('path');
      const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'hr-tags-'));
      const remote = `https://${encodeURIComponent(OWNER)}:${encodeURIComponent(token)}@gitee.com/${OWNER}/${REPO}.git`;
      try {
        execFileSync('git', ['init', '-q'], { cwd: tmp });
        for (let i = 0; i < stale.length; i += 20) {
          const batch = stale.slice(i, i + 20);
          execFileSync('git', ['push', '-q', remote, ...batch.map(t => `:refs/tags/${t.name}`)], { cwd: tmp, stdio: 'pipe' });
          console.log(`  已删除 tag ${batch.map(t => t.name).join('、')}`);
        }
      } catch (e) {
        console.log('  删 tag 失败：' + String(e.stderr || e.message || e).slice(0, 200));
      } finally {
        try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
      }
    }
  }
  console.log(DRY ? '（dry-run，未执行删除）' : '清理完成');
})().catch(e => { console.error('失败：' + e.message); process.exit(1); });
