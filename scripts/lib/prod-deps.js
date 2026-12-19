/**
 * 生产依赖收集：从 package.json 的 dependencies 出发，遍历真实的 require 可达集合。
 *
 * 背景：electron-builder 在显式配置 files 之后，对部分被提升到顶层 node_modules 的传递依赖会漏收
 * （实测漏过 exceljs → unzipper → binary → chainsaw → traverse → dunder-proto → call-bind-apply-helpers），
 * 打包结果一启动就 Cannot find module。这里自己算一遍，打包后核对并补齐。
 */
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..', '..');

function resolvePkgDir(name, fromDir) {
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

/** 返回 [{ name, rel, abs }]，rel 为相对项目根、正斜杠路径 */
function collect(root) {
  root = root || ROOT;
  const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
  const out = [];
  const seen = new Set();
  const queue = Object.keys(pkg.dependencies || {}).map(n => ({ name: n, from: root }));
  while (queue.length) {
    const { name, from } = queue.shift();
    const dir = resolvePkgDir(name, from);
    if (!dir) continue;
    const rel = path.relative(root, dir).replace(/\\/g, '/');
    if (seen.has(rel)) continue;
    seen.add(rel);
    out.push({ name, rel, abs: dir });
    let j;
    try { j = JSON.parse(fs.readFileSync(path.join(dir, 'package.json'), 'utf8')); } catch (_) { continue; }
    for (const d of Object.keys(Object.assign({}, j.dependencies, j.optionalDependencies))) {
      queue.push({ name: d, from: dir });
    }
  }
  return out;
}

/** 打包时可以安全丢掉的目录/文件（只用于补齐时过滤，避免把类型声明和测试塞进包里） */
function skipDir(name) {
  return name === '@types' || name === 'test' || name === 'tests' || name === '__tests__'
    || name === 'example' || name === 'examples' || name === '.github' || name === 'node_modules';
}
function skipFile(name) {
  return name.endsWith('.d.ts') || name.endsWith('.map');
}

/** 把 srcDir 递归拷到 dstDir，跳过无用文件 */
function copyFiltered(srcDir, dstDir) {
  fs.mkdirSync(dstDir, { recursive: true });
  for (const ent of fs.readdirSync(srcDir, { withFileTypes: true })) {
    const s = path.join(srcDir, ent.name);
    const d = path.join(dstDir, ent.name);
    if (ent.isDirectory()) {
      if (skipDir(ent.name)) continue;
      copyFiltered(s, d);
    } else if (ent.isFile()) {
      if (skipFile(ent.name)) continue;
      fs.copyFileSync(s, d);
    }
  }
}

module.exports = { collect, copyFiltered, ROOT };
