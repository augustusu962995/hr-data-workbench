// 把当前发布的安装包与版本信息同步到 GitHub（与 Gitee 双线发布）
// 用法：
//   GITHUB_TOKEN=xxx node scripts/github-release.js 1.0.57
//   令牌也可以放在 scripts/.github-token
// 做的事：
//   1. 确认 GitHub 仓库存在（不存在则创建公开仓库）
//   2. 更新仓库 main 分支的 version.json（公开可读的版本信息）
//   3. 创建/更新 tag 对应 Release（正文 = 更新说明），上传完整安装包与 version.json 作为附件
//   4. GitHub 只保留最近 keep 个版本（默认 3，与 Gitee 一致）
'use strict';
const fs = require('fs');
const path = require('path');
const https = require('https');
const crypto = require('crypto');

const ROOT = path.join(__dirname, '..');
const cfgAll = JSON.parse(fs.readFileSync(path.join(ROOT, 'core', 'update-config.json'), 'utf8'));
const gh = cfgAll.github || { owner: 'augustusu962995', repo: 'hr-data-workbench' };
const owner = gh.owner;
const repo = gh.repo;

const argv = process.argv.slice(2);
const version = argv.find(a => /^\d+\.\d+\.\d+$/.test(a));
if (!version) { console.error('用法：node scripts/github-release.js <version>'); process.exit(1); }
const KEEP = 3;

function readToken() {
  if (process.env.GITHUB_TOKEN) return process.env.GITHUB_TOKEN.trim();
  const f = path.join(__dirname, '.github-token');
  if (fs.existsSync(f)) return fs.readFileSync(f, 'utf8').trim();
  return '';
}
const TOKEN = readToken();
if (!TOKEN) { console.error('缺少 GITHUB_TOKEN（环境变量或 scripts/.github-token）'); process.exit(1); }

const UA = 'hr-workbench-release';
function api(method, apiPath, body, raw) {
  return new Promise((resolve, reject) => {
    const isUpload = /^https:\/\//.test(apiPath);
    const url = new URL(isUpload ? apiPath : `https://api.github.com${apiPath}`);
    const payload = raw ? body : (body ? JSON.stringify(body) : null);
    const req = https.request({
      hostname: url.hostname,
      path: url.pathname + url.search,
      method,
      headers: Object.assign({
        'User-Agent': UA,
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${TOKEN}`,
        'X-GitHub-Api-Version': '2022-11-28'
      }, payload ? { 'Content-Type': raw ? 'application/octet-stream' : 'application/json', 'Content-Length': Buffer.isBuffer(payload) ? payload.length : Buffer.byteLength(payload) } : {})
    }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        const txt = Buffer.concat(chunks).toString('utf8');
        let j = null;
        try { j = JSON.parse(txt); } catch (_) { j = null; }
        if (res.statusCode >= 200 && res.statusCode < 300) return resolve(j || txt);
        reject(new Error(`HTTP ${res.statusCode} ${method} ${url.pathname}: ${(j && j.message) || txt.slice(0, 200)}`));
      });
    });
    req.setTimeout(180000, () => req.destroy(new Error('请求 GitHub 超时')));
    req.on('error', reject);
    if (payload) req.write(payload);
    req.end();
  });
}

function uploadAsset(uploadUrl, file, name, size) {
  return new Promise((resolve, reject) => {
    const u = new URL(String(uploadUrl).replace(/\{[^}]*\}$/, ''));
    u.searchParams.set('name', name);
    const req = https.request({
      hostname: u.hostname,
      path: u.pathname + u.search,
      method: 'POST',
      headers: {
        'User-Agent': UA,
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${TOKEN}`,
        'X-GitHub-Api-Version': '2022-11-28',
        'Content-Type': 'application/octet-stream',
        'Content-Length': size
      }
    }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        const txt = Buffer.concat(chunks).toString('utf8');
        let j = null;
        try { j = JSON.parse(txt); } catch (_) { j = null; }
        if (res.statusCode >= 200 && res.statusCode < 300 && j) return resolve(j);
        reject(new Error(`上传附件失败 HTTP ${res.statusCode}: ${txt.slice(0, 200)}`));
      });
    });
    req.setTimeout(600000, () => req.destroy(new Error('上传 GitHub 附件超时')));
    req.on('error', reject);
    const rs = fs.createReadStream(file);
    rs.on('error', reject);
    rs.pipe(req, { end: false });
    rs.on('end', () => req.end());
  });
}

async function ensureRepo() {
  try {
    await api('GET', `/repos/${owner}/${repo}`);
  } catch (e) {
    if (!/HTTP 404/.test(e.message)) throw e;
    console.log(`      仓库 ${owner}/${repo} 不存在，正在创建公开仓库…`);
    await api('POST', '/user/repos', { name: repo, description: '人事数据核对工作台 发布仓库（安装包与版本信息）', private: false, has_issues: false, has_wiki: false });
  }
}

async function putVersionJson(content) {
  const b64 = Buffer.from(content, 'utf8').toString('base64');
  let sha = null;
  try {
    const cur = await api('GET', `/repos/${owner}/${repo}/contents/version.json`);
    if (cur && cur.sha) sha = cur.sha;
  } catch (e) { if (!/HTTP 404/.test(e.message)) throw e; }
  const body = { message: `release v${version}: update version.json`, content: b64 };
  if (sha) body.sha = sha;
  await api('PUT', `/repos/${owner}/${repo}/contents/version.json`, body);
  console.log('      main 分支 version.json 已更新');
}

async function prune(keep) {
  try {
    const rels = await api('GET', `/repos/${owner}/${repo}/releases?per_page=100`);
    const list = (Array.isArray(rels) ? rels : []).slice().sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));
    const drop = list.slice(keep);
    for (const r of drop) {
      try { await api('DELETE', `/repos/${owner}/${repo}/releases/${r.id}`); } catch (e) { console.log('      删除 Release 失败', r.tag_name, e.message); }
      try { await api('DELETE', `/repos/${owner}/${repo}/git/refs/tags/${encodeURIComponent(r.tag_name)}`); } catch (_) {}
      console.log(`      已清理旧版本 ${r.tag_name}`);
    }
    if (list.length) console.log(`      GitHub 保留最近 ${Math.min(keep, list.length)} 个版本：${list.slice(0, keep).map(r => r.tag_name).join('、')}`);
  } catch (e) { console.log('      清理旧版本失败（不影响本次发布）：' + e.message); }
}

async function main() {
  const pubDir = path.join(ROOT, 'dist', '_publish');
  const vfile = path.join(pubDir, 'version.json');
  if (!fs.existsSync(vfile)) throw new Error('找不到 dist/_publish/version.json，请先执行 release.js 生成发布物');
  const meta = JSON.parse(fs.readFileSync(vfile, 'utf8'));
  if (String(meta.version) !== version) throw new Error(`version.json 版本是 ${meta.version}，与参数 ${version} 不一致`);
  const exeName = meta.installer && meta.installer.name;
  const exePath = path.join(ROOT, 'dist', exeName || '');
  if (!exeName || !fs.existsSync(exePath)) throw new Error('找不到安装包：' + exePath);

  console.log(`\n[GitHub] ${owner}/${repo} → v${version}`);
  await ensureRepo();
  await putVersionJson(fs.readFileSync(vfile, 'utf8'));

  const tag = `v${version}`;
  const body = (meta.notes || []).join('\n');
  let rel = null;
  try { rel = await api('GET', `/repos/${owner}/${repo}/releases/tags/${encodeURIComponent(tag)}`); } catch (e) { if (!/HTTP 404/.test(e.message)) throw e; }
  if (!rel) {
    rel = await api('POST', `/repos/${owner}/${repo}/releases`, { tag_name: tag, name: tag, body, draft: false, prerelease: false, target_commitish: 'main' });
    console.log(`      Release #${rel.id} ${tag} 已创建`);
  } else {
    rel = await api('PATCH', `/repos/${owner}/${repo}/releases/${rel.id}`, { name: tag, body });
    console.log(`      Release #${rel.id} ${tag} 已更新`);
  }

  // 附件：完整安装包（GitHub 单附件上限 2GB，无需分卷）+ version.json。
  // GitHub 会把含中文/空格的附件名改成点号（人事… Setup 1.0.57.exe → Setup.1.0.57.exe），
  // 这里直接用稳定的 ASCII 名 Setup-<版本>.exe，避免重跑时对不上名字重复上传报 422。
  const assets = rel.assets || [];
  const exeSize = fs.statSync(exePath).size;
  const ghExeName = `Setup-${version}.exe`;
  const toUpload = [{ file: exePath, name: ghExeName, size: exeSize }];
  toUpload.push({ file: vfile, name: 'version.json', size: fs.statSync(vfile).size });
  let uploadUrl = rel.upload_url;
  // PATCH 后的 release 对象不带 upload_url 时重新取一次
  if (!uploadUrl) { const again = await api('GET', `/repos/${owner}/${repo}/releases/${rel.id}`); uploadUrl = again.upload_url; }
  // 清理历史遗留名字的安装包附件（同大小，仅名字不同），避免同版本多个 exe 附件
  for (const a of assets) {
    if (/\.exe$/i.test(a.name || '') && a.name !== ghExeName && Number(a.size) === exeSize) {
      try { await api('DELETE', `/repos/${owner}/${repo}/releases/assets/${a.id}`); console.log(`      移除旧命名附件 ${a.name}`); } catch (_) {}
    }
  }
  for (const it of toUpload) {
    const exist = assets.find(a => a.name === it.name);
    if (exist) {
      if (Number(exist.size) === it.size) { console.log(`      附件 ${it.name} 已存在且大小一致，跳过`); continue; }
      await api('DELETE', `/repos/${owner}/${repo}/releases/assets/${exist.id}`);
    }
    console.log(`      上传附件 ${it.name}  ${(it.size / 1048576).toFixed(1)} MB`);
    await uploadAsset(uploadUrl, it.file, it.name, it.size);
  }

  await prune(KEEP);
  console.log(`GitHub 发布完成：https://github.com/${owner}/${repo}/releases/tag/${tag}`);
}

main().catch(e => { console.error('\nGitHub 同步失败：' + ((e && e.message) || e)); process.exit(1); });
