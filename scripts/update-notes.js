#!/usr/bin/env node
/**
 * 只更新「更新说明」，不动安装包与附件。
 *
 *   GITEE_TOKEN=xxx node scripts/update-notes.js 1.0.21 --notes "条目A|条目B|条目C"
 *   GITEE_TOKEN=xxx node scripts/update-notes.js 1.0.21 --file release-notes.txt
 *   GITEE_TOKEN=xxx node scripts/update-notes.js 1.0.21 --notes "..." --gitee       # 同时改 Release 页面正文
 *
 * 做三件事：
 *   1) 改写 dist 分支上的 version.json 里的 notes（软件内「更新内容」读的就是这里）
 *   2) 可选：改 Gitee Release 页面正文（--gitee）
 *   3) 同步本地 dist/_publish/version.json，保持与远端一致
 *
 * 说明文字规范（写死的约定，见 .workbuddy/memory/MEMORY.md）：
 *   - 以【类别】开头：新增 / 优化 / 修复 / 调整
 *   - 一句一事，先讲对用户的影响，再讲怎么做的，不复述用户原话、不用引号
 *   - 不写「你说」「你反馈」这类指向个人的措辞
 */
const fs = require('fs');
const path = require('path');
const os = require('os');
const https = require('https');
const { execFileSync } = require('child_process');

const ROOT = path.join(__dirname, '..');
const cfg = JSON.parse(fs.readFileSync(path.join(ROOT, 'core', 'update-config.json'), 'utf8'));
const token = process.env.GITEE_TOKEN || '';
if (!token) { console.error('缺少 GITEE_TOKEN'); process.exit(1); }

const argv = process.argv.slice(2);
const version = argv.find(a => /^\d+\.\d+\.\d+$/.test(a));
const arg = (name, dft = '') => {
  const i = argv.indexOf('--' + name);
  if (i < 0) return dft;
  const v = argv[i + 1];
  return (v && !v.startsWith('--')) ? v : '1';
};
const has = name => argv.includes('--' + name);

if (!version) { console.error('用法：node scripts/update-notes.js <version> --notes "a|b|c" [--gitee]'); process.exit(1); }

let raw = arg('notes', '');
const file = arg('file', '');
if (file) raw = fs.readFileSync(path.join(ROOT, file), 'utf8');
if (!raw.trim()) { console.error('没有说明内容（--notes 或 --file）'); process.exit(1); }
const notes = raw.split(/\r?\n|\|/).map(s => s.trim()).filter(Boolean);

function api(method, apiPath, body) {
  const url = new URL(`https://gitee.com/api/v5${apiPath}`);
  url.searchParams.set('access_token', token);
  const payload = body ? JSON.stringify(body) : '';
  return new Promise((resolve, reject) => {
    const req = https.request({
      method, hostname: url.hostname, path: url.pathname + url.search,
      headers: payload ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(payload) } : {},
      timeout: 30000
    }, res => {
      let s = '';
      res.on('data', d => s += d);
      res.on('end', () => {
        if (res.statusCode >= 400) return reject(new Error(`HTTP ${res.statusCode} ${s.slice(0, 200)}`));
        try { resolve(s ? JSON.parse(s) : null); } catch { resolve(s); }
      });
    });
    req.on('error', reject);
    req.on('timeout', () => req.destroy(new Error('timeout')));
    if (payload) req.write(payload);
    req.end();
  });
}

const branch = cfg.branch || 'dist';
const bodyOnly = has('body-only');   // 只改 Gitee 页面正文（改历史版本说明时用）

(async () => {
  // 1) 分支上的 version.json
  const remote = `https://${encodeURIComponent(cfg.owner)}:${encodeURIComponent(token)}@gitee.com/${cfg.owner}/${cfg.repo}.git`;
  const dir = path.join(os.tmpdir(), 'hr-wb-notes');
  if (!bodyOnly) {
    fs.rmSync(dir, { recursive: true, force: true });
    fs.mkdirSync(dir, { recursive: true });
    execFileSync('git', ['init', '-q'], { cwd: dir });
    execFileSync('git', ['config', 'user.email', 'release@local'], { cwd: dir });
    execFileSync('git', ['config', 'user.name', 'release-bot'], { cwd: dir });
    execFileSync('git', ['checkout', '-q', '-b', branch], { cwd: dir });
    execFileSync('git', ['pull', '-q', '--depth', '1', remote, branch], { cwd: dir });

    const vf = path.join(dir, 'version.json');
    const data = JSON.parse(fs.readFileSync(vf, 'utf8'));
    if (String(data.version) !== version) {
      console.error(`远端最新版本是 ${data.version}，与 ${version} 不一致；只允许改当前线上版本的说明。`);
      console.error('（改历史版本的页面文案请加 --body-only，它不碰 version.json）');
      process.exit(2);
    }
    data.notes = notes;
    fs.writeFileSync(vf, JSON.stringify(data, null, 2) + '\n');
    execFileSync('git', ['add', 'version.json'], { cwd: dir });
    execFileSync('git', ['commit', '-q', '-m', `notes v${version}`], { cwd: dir });
    execFileSync('git', ['push', '-q', '--force', remote, `${branch}:${branch}`], { cwd: dir, stdio: 'inherit' });
    console.log(`✓ dist 分支 version.json 已更新（${notes.length} 条）`);

    // 本地副本
    const local = path.join(ROOT, 'dist', '_publish', 'version.json');
    if (fs.existsSync(local)) {
      const lj = JSON.parse(fs.readFileSync(local, 'utf8'));
      if (String(lj.version) === version) {
        lj.notes = notes;
        fs.writeFileSync(local, JSON.stringify(lj, null, 2) + '\n');
      }
    }
  }

  // 2) Release 页面正文
  if (has('gitee') || bodyOnly) {
    const rel = await api('GET', `/repos/${cfg.owner}/${cfg.repo}/releases/tags/v${version}`);
    if (!rel || !rel.id) { console.error('找不到对应 Release'); process.exit(3); }
    await api('PATCH', `/repos/${cfg.owner}/${cfg.repo}/releases/${rel.id}`, {
      tag_name: `v${version}`, name: `v${version}`, body: notes.join('\n')
    });
    console.log(`✓ Release v${version} 正文已更新`);
  }

  console.log('\n新说明：');
  notes.forEach((n, i) => console.log(`  ${i + 1}. ${n}`));
})().catch(e => { console.error('失败：' + (e.message || e)); process.exit(1); });
