// 把工程源码同步到 GitHub 仓库（单次提交，走 Git Data API，不依赖 git 协议）
// 用法：node scripts/sync-source.js ["提交说明"]
// 令牌：环境变量 GITHUB_TOKEN 或 scripts/.github-token
// 只同步源码；node_modules / dist / cache / data / funnel-data / _shots / .workbuddy / 令牌文件按白名单排除。
'use strict';
const fs = require('fs');
const path = require('path');
const https = require('https');
const crypto = require('crypto');

const ROOT = path.join(__dirname, '..');
const cfgAll = JSON.parse(fs.readFileSync(path.join(ROOT, 'core', 'update-config.json'), 'utf8'));
const gh = cfgAll.github || { owner: 'augustusu962995', repo: 'hr-data-workbench' };
const owner = gh.owner, repo = gh.repo;
const message = process.argv[2] || `chore: 同步源码（${new Date().toISOString().slice(0, 10)}）`;

function readToken() {
  if (process.env.GITHUB_TOKEN) return process.env.GITHUB_TOKEN.trim();
  const f = path.join(__dirname, '.github-token');
  if (fs.existsSync(f)) return fs.readFileSync(f, 'utf8').trim();
  return '';
}
const TOKEN = readToken();
if (!TOKEN) { console.error('缺少 GITHUB_TOKEN（环境变量或 scripts/.github-token）'); process.exit(1); }

const IGNORE_DIRS = new Set(['node_modules', 'dist', 'cache', 'data', 'funnel-data', '_shots', '.workbuddy', '.git']);
const IGNORE_REL = new Set(['scripts/.github-token']);
const IGNORE_FILE_RE = /(\.log|\.tmp|^~\$|\.DS_Store)$/i;

function collectFiles(dir, rel, out) {
  for (const name of fs.readdirSync(dir)) {
    const abs = path.join(dir, name);
    const r = rel ? `${rel}/${name}` : name;
    const st = fs.lstatSync(abs);
    if (st.isDirectory()) {
      if (IGNORE_DIRS.has(name)) continue;
      collectFiles(abs, r, out);
    } else if (st.isFile()) {
      if (IGNORE_REL.has(r) || IGNORE_FILE_RE.test(name)) continue;
      // tessdata 只提交打包用的 .gz（20MB/11MB），未压缩的 43MB/23MB 原始文件超出 GitHub API 单次上传上限，本地保留即可
      if (/^tessdata\/.*\.traineddata$/i.test(r)) continue;
      out.push({ abs, rel: r, size: st.size });
    }
  }
  return out;
}
function gitBlobSha(buf) {
  return crypto.createHash('sha1').update(`blob ${buf.length}\0`).update(buf).digest('hex');
}
function api(method, apiPath, body) {
  return new Promise((resolve, reject) => {
    const payload = body ? JSON.stringify(body) : null;
    const req = https.request({
      hostname: 'api.github.com', path: apiPath, method,
      headers: Object.assign({
        'User-Agent': 'hr-workbench-source-sync',
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${TOKEN}`,
        'X-GitHub-Api-Version': '2022-11-28'
      }, payload ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(payload) } : {})
    }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        const txt = Buffer.concat(chunks).toString('utf8');
        let j = null;
        try { j = JSON.parse(txt); } catch (_) { j = null; }
        if (res.statusCode >= 200 && res.statusCode < 300) return resolve(j || txt);
        reject(new Error(`HTTP ${res.statusCode} ${method} ${apiPath}: ${(j && j.message) || txt.slice(0, 200)}`));
      });
    });
    req.setTimeout(300000, () => req.destroy(new Error('请求 GitHub 超时')));
    req.on('error', reject);
    if (payload) req.write(payload);
    req.end();
  });
}

async function main() {
  const files = collectFiles(ROOT, '', []);
  console.log(`[源码同步] 本地文件 ${files.length} 个，共 ${(files.reduce((s, f) => s + f.size, 0) / 1048576).toFixed(1)} MB`);
  // 远端 main 头与树
  let ref = null;
  try { ref = await api('GET', `/repos/${owner}/${repo}/git/ref/heads/main`); }
  catch (e) { if (!/HTTP 404/.test(e.message)) throw e; }
  let baseTreeSha = null, headSha = null, remoteTree = new Map();
  if (ref && ref.object) {
    headSha = ref.object.sha;
    const commit = await api('GET', `/repos/${owner}/${repo}/git/commits/${headSha}`);
    baseTreeSha = commit.tree.sha;
    const t = await api('GET', `/repos/${owner}/${repo}/git/trees/${baseTreeSha}?recursive=1`);
    for (const it of t.tree || []) if (it.type === 'blob') remoteTree.set(it.path, it.sha);
  }
  const entries = [];
  let uploaded = 0, reused = 0, bytes = 0;
  for (const f of files) {
    const buf = fs.readFileSync(f.abs);
    const sha = gitBlobSha(buf);
    let finalSha = sha;
    if (remoteTree.get(f.rel) === sha) { reused++; }
    else {
      const blob = await api('POST', `/repos/${owner}/${repo}/git/blobs`, { content: buf.toString('base64'), encoding: 'base64' });
      finalSha = blob.sha;
      uploaded++; bytes += buf.length;
      if (uploaded % 15 === 0) console.log(`  已上传 ${uploaded} 个文件（${(bytes / 1048576).toFixed(1)} MB）…`);
    }
    entries.push({ path: f.rel, mode: '100644', type: 'blob', sha: finalSha });
  }
  console.log(`  新上传 ${uploaded} 个（${(bytes / 1048576).toFixed(1)} MB），未变化复用 ${reused} 个`);
  const tree = await api('POST', `/repos/${owner}/${repo}/git/trees`, baseTreeSha ? { base_tree: baseTreeSha, tree: entries } : { tree: entries });
  if (baseTreeSha && tree.sha === baseTreeSha) { console.log('源码与远端一致，无需提交'); return; }
  const commit = await api('POST', `/repos/${owner}/${repo}/git/commits`, { message, tree: tree.sha, parents: headSha ? [headSha] : [] });
  if (ref && ref.object) await api('PATCH', `/repos/${owner}/${repo}/git/refs/heads/main`, { sha: commit.sha, force: false });
  else await api('POST', `/repos/${owner}/${repo}/git/refs`, { ref: 'refs/heads/main', sha: commit.sha });
  console.log(`源码已提交：${commit.sha.slice(0, 10)}  ${message}`);
  console.log(`https://github.com/${owner}/${repo}`);
}
main().catch(e => { console.error('源码同步失败：' + ((e && e.message) || e)); process.exit(1); });
