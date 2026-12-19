/**
 * 自动生成 build.files 里的 node_modules 白名单。
 *
 * 为什么需要：electron-builder 在显式配置了 files 之后，对**被提升到顶层 node_modules 的传递依赖**
 * 会漏收（例如 exceljs → unzipper → binary → chainsaw → traverse → dunder-proto → call-bind-apply-helpers），
 * 打出来的包一启动就 Cannot find module。历史上靠手工抄一份 30 条的清单硬顶，漏一个就炸。
 *
 * 这里改成从 package.json 的 dependencies 出发遍历真实的依赖图（同时解析嵌套 node_modules），
 * 把实际会被 require 到的目录一律加进白名单。
 *
 * 用法：node scripts/sync-deps.js          写入 package.json
 *      node scripts/sync-deps.js --check  只打印，不写
 */
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..');
const PKG_PATH = path.join(ROOT, 'package.json');
const pkg = JSON.parse(fs.readFileSync(PKG_PATH, 'utf8'));

const found = new Map();   // 相对路径 -> 包名

function resolvePkgDir(name, fromDir) {
  // 从 fromDir 逐级向上找 node_modules/<name>
  let dir = fromDir;
  while (true) {
    const cand = path.join(dir, 'node_modules', name);
    if (fs.existsSync(path.join(cand, 'package.json'))) return cand;
    const up = path.dirname(dir);
    if (up === dir) break;
    dir = up;
  }
  return null;
}

const queue = Object.keys(pkg.dependencies || {}).map(n => ({ name: n, from: ROOT }));
const seen = new Set();

while (queue.length) {
  const { name, from } = queue.shift();
  const dir = resolvePkgDir(name, from);
  if (!dir) { console.log('  ! 找不到包：' + name); continue; }
  const rel = path.relative(ROOT, dir).replace(/\\/g, '/');
  if (seen.has(rel)) continue;
  seen.add(rel);
  found.set(rel, name);

  let j;
  try { j = JSON.parse(fs.readFileSync(path.join(dir, 'package.json'), 'utf8')); } catch (_) { continue; }
  const deps = Object.assign({}, j.dependencies, j.optionalDependencies);
  for (const d of Object.keys(deps)) queue.push({ name: d, from: dir });
}

const entries = [...found.keys()].sort()
  .map(rel => (rel.startsWith('node_modules/') ? rel + '/**/*' : '**/' + rel + '/**/*'));

const files = (pkg.build && pkg.build.files) || [];
const keep = files.filter(f => !/^node_modules\//.test(f) && !/^!node_modules\//.test(f) && !/^\*\*\//.test(f));
const negs = files.filter(f => f.startsWith('!'));

const next = [...keep, ...entries, ...negs];
const before = files.length;

if (process.argv.includes('--check')) {
  console.log('解析到 ' + entries.length + ' 个包目录');
  console.log(entries.join('\n'));
  process.exit(0);
}

pkg.build.files = next;
fs.writeFileSync(PKG_PATH, JSON.stringify(pkg, null, 2) + '\n');
console.log('已写入 package.json：node_modules 白名单 ' + entries.length + ' 条（原 ' + before + ' 条）');
