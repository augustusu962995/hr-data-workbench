'use strict';
/**
 * 一键发布到 Gitee
 *
 * 用法：
 *   node scripts/release.js --bump patch --notes "修复A|新增B"
 *   node scripts/release.js --version 1.2.0 --notes "..." --skip-build
 *
 * 做的事：
 *   1. 递增 package.json 版本号
 *   2. electron-builder 打双架构安装包（自动绕过 winCodeSign 符号链接问题）
 *   3. 把安装包切成 <95MB 的分卷（Gitee 单文件上限 100MB）
 *   4. 生成 version.json（版本、日期、更新说明、分卷清单、SHA256）
 *   5. 用一个临时 git 仓库 orphan 单提交 force push 到 Gitee 的 dist 分支
 *
 * 需要环境变量（或写在 scripts/.gitee-token）：
 *   GITEE_TOKEN  私人令牌（projects 权限）
 * Gitee 用户名与仓库名读 core/update-config.json
 */
const fs = require('fs');
const path = require('path');
const os = require('os');
const crypto = require('crypto');
const { execFileSync } = require('child_process');

const ROOT = path.join(__dirname, '..');
const PKG_FILE = path.join(ROOT, 'package.json');
const CFG_FILE = path.join(ROOT, 'core', 'update-config.json');
const PART_SIZE = 95 * 1024 * 1024;

const argv = process.argv.slice(2);
function arg(name, def) {
  const i = argv.indexOf('--' + name);
  return i >= 0 ? argv[i + 1] : def;
}
function has(name) { return argv.includes('--' + name); }

const log = (...a) => console.log(...a);

function readJson(f) { return JSON.parse(fs.readFileSync(f, 'utf8')); }
function writeJson(f, o) { fs.writeFileSync(f, JSON.stringify(o, null, 2) + '\n', 'utf8'); }

function bumpVersion(v, kind) {
  const p = String(v).split('.').map(n => parseInt(n, 10) || 0);
  while (p.length < 3) p.push(0);
  if (kind === 'major') { p[0]++; p[1] = 0; p[2] = 0; }
  else if (kind === 'minor') { p[1]++; p[2] = 0; }
  else { p[2]++; }
  return p.join('.');
}

function sha256(buf) { return crypto.createHash('sha256').update(buf).digest('hex'); }
function sha256File(f) {
  return new Promise((resolve, reject) => {
    const h = crypto.createHash('sha256');
    const rs = fs.createReadStream(f);
    rs.on('data', c => h.update(c));
    rs.on('error', reject);
    rs.on('end', () => resolve(h.digest('hex')));
  });
}

function sh(cmd, args, opts) {
  log('  $ ' + cmd + ' ' + args.join(' '));
  return execFileSync(cmd, args, Object.assign({ cwd: ROOT, stdio: 'inherit' }, opts || {}));
}

/** 本地只留最新版：安装包只放在 dist/，不再复制到桌面。
    桌面上残留的旧安装包（以前脚本放的）顺手清掉，避免误点启动安装。 */
function cleanupOldInstallers(version, exeName) {
  const dirs = [path.join(ROOT, 'dist'), path.join(os.homedir(), 'Desktop')];
  const re = /^(?:人事数据核对工作台 Setup |安装包-人事数据核对工作台 ).+\.exe(\.blockmap)?$/;
  let removed = 0;
  for (const dir of dirs) {
    if (!fs.existsSync(dir)) continue;
    for (const f of fs.readdirSync(dir)) {
      if (!re.test(f)) continue;
      if (dir === path.join(ROOT, 'dist') && (f === exeName || f === exeName + '.blockmap')) continue;
      try {
        fs.unlinkSync(path.join(dir, f));
        removed++;
        log(`      删除旧版：${path.join(dir, f)}`);
      } catch (_) {}
    }
  }
  if (removed) log(`\n[6/6] 已清理 ${removed} 个旧版文件，最新版只保留在 dist/`);
}

function readToken() {  if (process.env.GITEE_TOKEN) return process.env.GITEE_TOKEN.trim();
  const f = path.join(__dirname, '.gitee-token');
  if (fs.existsSync(f)) return fs.readFileSync(f, 'utf8').trim();
  return '';
}

/* ---------- Release 附件配额（Gitee 仓库附件总共 1GB）----------
   一个版本 4 个分卷约 300MB，留 3 个版本就爆配额（会报「文件大小已超出仓库附件配额」）。
   所以发布完只保留最近 keep 个版本的安装包，更早的 release 保留说明文字、只删附件。
*/
async function pruneOldReleaseAssets(cfg, token, keep) {
  let rels = [];
  try {
    rels = await giteeApi(cfg, token, 'GET', `/repos/${cfg.owner}/${cfg.repo}/releases?per_page=30`);
  } catch (e) {
    log(`      查询历史版本失败（不影响发布）：${e.message}`);
    return;
  }
  const withParts = (rels || [])
    .filter(r => (r.assets || []).some(a => /\.part\d+$/.test(a.name || '')))
    .sort((a, b) => String(b.created_at || '').localeCompare(String(a.created_at || '')));
  const drop = withParts.slice(keep);
  if (!drop.length) return;
  let freed = 0, n = 0;
  for (const rel of drop) {
    let files = [];
    try {
      files = await giteeApi(cfg, token, 'GET', `/repos/${cfg.owner}/${cfg.repo}/releases/${rel.id}/attach_files`);
    } catch (_) { continue; }
    for (const f of files || []) {
      try {
        await httpJson('DELETE',
          `/api/v5/repos/${cfg.owner}/${cfg.repo}/releases/${rel.id}/attach_files/${f.id}?access_token=${encodeURIComponent(token)}`,
          token);
        freed += f.size || 0; n++;
      } catch (e) {
        log(`      删附件失败 ${rel.tag_name}/${f.name}：${e.message}`);
      }
    }
  }
  if (n) log(`      已释放 ${(freed / 1048576).toFixed(1)} MB 配额（${drop.map(r => r.tag_name).join('、')} 只留 Release 说明，安装包已删）`);
}

/* ---------- Gitee OpenAPI（只用 https，不装依赖） ---------- */
const https = require('https');

function httpJson(method, urlPath, token, bodyObj) {
  return new Promise((resolve, reject) => {
    const body = bodyObj ? JSON.stringify(Object.assign({ access_token: token }, bodyObj)) : '';
    const req = https.request({
      host: 'gitee.com',
      path: urlPath,
      method,
      headers: Object.assign(
        { 'User-Agent': 'hr-workbench-release', Accept: 'application/json' },
        body ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(body) } : {}
      ),
      timeout: 120000
    }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        const txt = Buffer.concat(chunks).toString('utf8');
        let j = null;
        try { j = JSON.parse(txt); } catch (_) { j = null; }
        if (res.statusCode >= 200 && res.statusCode < 300) return resolve(j || txt);   // 204 之类没有响应体，也算成功
        reject(new Error(`HTTP ${res.statusCode} ${txt.slice(0, 200)}`));
      });
    });
    req.on('timeout', () => req.destroy(new Error('请求超时')));
    req.on('error', reject);
    if (body) req.write(body);
    req.end();
  });
}

function giteeApi(cfg, token, method, apiPath, body) {
  // apiPath 里可能已经带了查询参数（如 ?per_page=30），access_token 要接在后面，不能用第二个 ?
  const sep = apiPath.includes('?') ? '&' : '?';
  const urlPath = `/api/v5${apiPath}` + (method === 'GET' ? `${sep}access_token=${encodeURIComponent(token)}` : '');
  return httpJson(method, urlPath, token, body);
}

/** 以流的方式上传附件，避免把 300MB 读进内存 */
function giteeUpload(cfg, token, releaseId, file) {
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
      path: `/api/v5/repos/${cfg.owner}/${cfg.repo}/releases/${releaseId}/attach_files`,
      method: 'POST',
      headers: {
        'Content-Type': `multipart/form-data; boundary=${boundary}`,
        'Content-Length': head.length + size + tail.length,
        'User-Agent': 'hr-workbench-release'
      },
      timeout: 600000
    }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        const txt = Buffer.concat(chunks).toString('utf8');
        let j = null;
        try { j = JSON.parse(txt); } catch (_) { j = null; }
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

async function splitFile(src, outDir, baseName, version) {
  const stat = fs.statSync(src);
  const total = stat.size;
  const count = Math.ceil(total / PART_SIZE);
  const parts = [];
  fs.mkdirSync(outDir, { recursive: true });
  for (let i = 0; i < count; i++) {
    const start = i * PART_SIZE;
    const end = Math.min(total, start + PART_SIZE);
    const len = end - start;
    const name = `${baseName}-${version}.part${i + 1}`;
    const dest = path.join(outDir, name);
    log(`  分卷 ${i + 1}/${count}  ${name}  ${(len / 1048576).toFixed(1)} MB`);
    const buf = Buffer.alloc(len);
    const fd = fs.openSync(src, 'r');
    fs.readSync(fd, buf, 0, len, start);
    fs.closeSync(fd);
    fs.writeFileSync(dest, buf);
    parts.push({ name, size: len });
  }
  return parts;
}

async function main() {
  const cfg = readJson(CFG_FILE);
  const pkg = readJson(PKG_FILE);
  if (!cfg.owner || /^YOUR_/i.test(cfg.owner)) {
    console.error('请先在 core/update-config.json 里填写 Gitee 用户名（owner）与仓库名（repo）');
    process.exit(1);
  }

  // 1) 版本号
  let version = arg('version', '');
  if (!version) {
    const kind = arg('bump', 'patch');
    version = bumpVersion(pkg.version, kind);
  }
  log(`\n[1/5] 版本：${pkg.version} → ${version}`);

  // 2) 构建
  const exeName = `${pkg.build.productName} Setup ${version}.exe`;
  const exePath = path.join(ROOT, 'dist', exeName);

  if (has('skip-build')) {
    log('[2/5] 跳过构建（--skip-build）');
  } else {
    log('[2/5] 构建 64 位安装包…');
    pkg.version = version;
    writeJson(PKG_FILE, pkg);
    const backup = JSON.parse(JSON.stringify(pkg));
    // 规避非提权环境下的 winCodeSign 符号链接失败
    pkg.build.win = Object.assign({}, pkg.build.win, { signAndEditExecutable: false });
    writeJson(PKG_FILE, pkg);
    try {
      // Node 24 在 Windows 上 spawnSync 直接执行 .cmd 会报 EINVAL，必须经 shell 启动
      sh(process.platform === 'win32' ? 'npx.cmd' : 'npx',
        ['electron-builder', '--win', '--x64'],
        { stdio: 'inherit', shell: process.platform === 'win32' });
    } finally {
      writeJson(PKG_FILE, backup);
    }
  }

  if (!fs.existsSync(exePath)) {
    console.error('找不到安装包：' + exePath);
    process.exit(1);
  }
  const exeSize = fs.statSync(exePath).size;
  log(`      ${exeName}  ${(exeSize / 1048576).toFixed(1)} MB`);

  // 3) 切分
  log('[3/5] 切分安装包…');
  const workDir = path.join(ROOT, 'dist', '_publish');
  const partsDir = path.join(workDir, 'parts');
  fs.rmSync(workDir, { recursive: true, force: true });
  fs.mkdirSync(partsDir, { recursive: true });
  const parts = await splitFile(exePath, partsDir, 'setup', version);

  // 4) version.json
  log('[4/5] 生成 version.json…');
  const notesRaw = arg('notes', '') || (fs.existsSync(path.join(ROOT, 'release-notes.txt'))
    ? fs.readFileSync(path.join(ROOT, 'release-notes.txt'), 'utf8').trim()
    : '');
  const notes = notesRaw
    ? notesRaw.split(/\r?\n|\|/).map(s => s.trim()).filter(Boolean)
    : ['功能优化与问题修复'];
  const versionFile = path.join(workDir, 'version.json');
  const payload = {
    version,
    date: new Date().toISOString().slice(0, 10),
    notes,
    page: `https://gitee.com/${cfg.owner}/${cfg.repo}`,
    installer: {
      name: exeName,
      size: exeSize,
      sha256: await sha256File(exePath),
      parts
    }
  };
  writeJson(versionFile, payload);
  log('      ' + JSON.stringify({ version, parts: parts.length, notes: notes.length }));

  // 5) 推送
  log('[5/5] 推送到 Gitee…');
  const token = readToken();
  if (!token) {
    log('\n未找到 GITEE_TOKEN，已把待上传文件生成在：' + workDir);
    log('设置令牌后重跑：set GITEE_TOKEN=xxxx && node scripts/release.js --skip-build');
    process.exit(0);
  }
  const remote = `https://${encodeURIComponent(cfg.owner)}:${encodeURIComponent(token)}@gitee.com/${cfg.owner}/${cfg.repo}.git`;
  const repoDir = path.join(os.tmpdir(), 'hr-wb-publish');
  fs.rmSync(repoDir, { recursive: true, force: true });
  fs.mkdirSync(repoDir, { recursive: true });
  execFileSync('git', ['init', '-q'], { cwd: repoDir });
  execFileSync('git', ['config', 'user.email', 'release@local'], { cwd: repoDir });
  execFileSync('git', ['config', 'user.name', 'release-bot'], { cwd: repoDir });
  execFileSync('git', ['checkout', '-q', '-b', cfg.branch || 'dist'], { cwd: repoDir });
  // 分支上只放 version.json（小文件可匿名读取）；
  // 安装包分卷放 Release 附件（Gitee 对 raw 大文件禁止匿名下载，附件才放行）
  fs.copyFileSync(versionFile, path.join(repoDir, 'version.json'));
  if (!has('keep-parts')) {
    const partsOnBranch = path.join(repoDir, 'parts');
    fs.rmSync(partsOnBranch, { recursive: true, force: true });
  }
  execFileSync('git', ['add', '-A'], { cwd: repoDir });
  execFileSync('git', ['commit', '-q', '-m', `release v${version}`], { cwd: repoDir });
  execFileSync('git', ['push', '-q', '--force', remote, `${cfg.branch || 'dist'}:${cfg.branch || 'dist'}`], { cwd: repoDir, stdio: 'inherit' });

  // 6) Release 附件：建/改 tag 对应的 release，把分卷作为附件传上去
  log('[6/6] 上传分卷到 Release 附件…');
  const tag = `v${version}`;
  const rel = await giteeApi(cfg, token, 'POST', `/repos/${cfg.owner}/${cfg.repo}/releases`, {
    tag_name: tag, name: tag, body: notes.join('\n'), target_commitish: cfg.branch || 'dist'
  }).catch(async e => {
    // 已存在同名 tag 时接口会报错，改为按 tag 查找
    log('      release 可能已存在，改为查找：' + (e.message || e));
    return giteeApi(cfg, token, 'GET', `/repos/${cfg.owner}/${cfg.repo}/releases/tags/${tag}`);
  });
  if (!rel || !rel.id) throw new Error('创建 Release 失败');
  log(`      release #${rel.id} ${rel.tag_name}`);
  for (const p of parts) {
    const file = path.join(partsDir, p.name);
    log(`      上传附件 ${p.name}  ${(p.size / 1048576).toFixed(1)} MB`);
    await giteeUpload(cfg, token, rel.id, file);
  }

  // Gitee 上只保留最近 3 个版本：更早的 Release 与 tag 一并删除（含附件），顺便释放 1GB 附件配额
  try {
    execFileSync(process.execPath, [path.join(__dirname, 'prune-releases.js'), '--keep', '3'], {
      env: Object.assign({}, process.env, { GITEE_TOKEN: token }), stdio: 'inherit'
    });
  } catch (e) { log('      清理旧版本失败：' + (e && e.message)); }

  // 6) 本地只留最新版：清掉 dist 与桌面上的旧安装包（含 blockmap）
  cleanupOldInstallers(version, path.basename(exePath));

  // 7) 同步 GitHub（与 Gitee 双线发布；GitHub 失败不影响 Gitee 已发布结果，但明确提示）
  try {
    const ghToken = process.env.GITHUB_TOKEN || (fs.existsSync(path.join(__dirname, '.github-token')) ? fs.readFileSync(path.join(__dirname, '.github-token'), 'utf8').trim() : '');
    if (ghToken) {
      log('\n[GitHub] 同步发布到 GitHub…');
      sh(process.execPath, [path.join(__dirname, 'github-release.js'), version], { env: Object.assign({}, process.env, { GITHUB_TOKEN: ghToken }) });
      // 发布成功后同步源码到 GitHub main（只传有变化的文件，未变化自动跳过）
      try {
        sh(process.execPath, [path.join(__dirname, 'sync-source.js'), `chore: 发布 v${version} 源码同步`], { env: Object.assign({}, process.env, { GITHUB_TOKEN: ghToken }) });
      } catch (e2) {
        log('[GitHub] 源码同步失败（发布物已上传）：' + ((e2 && e2.message) || e2));
      }
    } else {
      log('\n[GitHub] 未找到 GITHUB_TOKEN / scripts/.github-token，跳过 GitHub 同步');
    }
  } catch (e) {
    log('\n[GitHub] 同步失败（Gitee 已发布成功）：' + ((e && e.message) || e));
  }

  log(`\n发布完成：v${version}`);
  log(`版本文件：https://gitee.com/${cfg.owner}/${cfg.repo}/raw/${cfg.branch || 'dist'}/version.json`);
  log(`Release：  https://gitee.com/${cfg.owner}/${cfg.repo}/releases/tag/${tag}`);
  log('\n提示：装到你本机的旧版本后，打开软件 2~3 秒内右上角会出现更新提示。');
}

main().catch(e => {
  console.error('\n发布失败：' + (e && e.message || e));
  process.exit(1);
});
