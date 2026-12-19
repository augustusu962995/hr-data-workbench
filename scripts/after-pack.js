/**
 * afterPack：给 exe 写入图标与版本信息。
 *
 * 为什么不用 electron-builder 自带的那套：它需要下载 winCodeSign 包，
 * 而解压时要在 darwin 目录里建符号链接，当前账户没这个权限（客户端没有所需的特权），
 * 每次都失败重试。所以 build.win.signAndEditExecutable 关掉，
 * 打包完在这里用项目内自带的 rcedit 手工写，效果一样但不依赖网络与符号链接。
 */
const path = require('path');
const fs = require('fs');
const { spawnSync } = require('child_process');
const { collect, copyFiltered } = require('./lib/prod-deps');

/**
 * 核对运行期依赖是否齐全。
 * electron-builder 偶尔会漏收被提升的传递依赖（历史上漏过 call-bind-apply-helpers），
 * 漏了就是启动白屏 + Cannot find module，所以这里按自己算的依赖集合补齐。
 * （打包配置里 asar 是关的，补进去的文件能直接被 require 到）
 */
const NODE_MODULES = path.join(__dirname, '..', 'node_modules');

function wantedDeps() {
  const out = [];
  const seen = new Set();
  for (const dep of collect()) {
    if (/^@types\//.test(dep.name)) continue;   // 类型声明运行期用不到
    const rel = path.relative(NODE_MODULES, dep.abs).replace(/\\/g, '/');
    if (seen.has(rel)) continue;
    seen.add(rel);
    out.push({ rel, abs: dep.abs, name: dep.name });
  }
  return out;
}

function ensureNodeModules(appDir) {
  const nm = path.join(appDir, 'node_modules');
  const missing = [];
  let copied = 0;
  for (const dep of wantedDeps()) {
    const target = path.join(nm, dep.rel);
    if (fs.existsSync(path.join(target, 'package.json'))) continue;
    missing.push(dep.name);
    copyFiltered(dep.abs, target);
    copied++;
  }
  if (copied) console.log(`  • afterPack  补齐漏收的依赖 ${copied} 个：${missing.join(', ')}`);
}

exports.default = async function afterPack(context) {
  const { appOutDir, packager, arch } = context;
  if (process.platform !== 'win32') return;

  const appInfo = packager.appInfo;
  const exeName = `${appInfo.productFilename}.exe`;
  const exePath = path.join(appOutDir, exeName);
  if (!fs.existsSync(exePath)) {
    console.log(`  • afterPack  跳过：找不到 ${exePath}`);
    return;
  }

  // context.arch 可能是枚举数字，直接看输出目录名更可靠（win-ia32-unpacked / win-unpacked）
  const isIa32 = /ia32/i.test(appOutDir) || arch === 'ia32' || (arch && arch.name === 'ia32');
  const archName = isIa32 ? 'ia32' : 'x64';
  const rcedit = path.join(__dirname, 'bin', isIa32 ? 'rcedit-ia32.exe' : 'rcedit-x64.exe');
  const icon = path.join(packager.projectDir, 'assets', 'app.ico');
  const version = appInfo.version;
  const company = appInfo.companyName || 'HR Workbench';
  const desc = appInfo.description || appInfo.productName;

  const args = [
    exePath,
    '--set-icon', icon,
    '--set-version-string', 'ProductName', appInfo.productName,
    '--set-version-string', 'FileDescription', desc,
    '--set-version-string', 'CompanyName', company,
    '--set-version-string', 'LegalCopyright', `Copyright © ${new Date().getFullYear()} ${company}`,
    '--set-version-string', 'OriginalFilename', exeName,
    '--set-version-string', 'InternalName', appInfo.productName,
    '--set-file-version', version,
    '--set-product-version', version
  ];

  const r = spawnSync(rcedit, args, { stdio: 'pipe' });
  if (r.status === 0) {
    console.log(`  • afterPack  已写入图标与版本：${archName} → ${exeName} (v${version})`);
  } else {
    const msg = [(r.error && r.error.message), r.stdout && r.stdout.toString(), r.stderr && r.stderr.toString()]
      .filter(Boolean).join(' | ');
    console.log(`  • afterPack  失败(${r.status})：${msg}`);
    throw new Error(`rcedit 写入 exe 图标失败：${msg}`);
  }

  // 最后核对运行期依赖是否齐全（electron-builder 偶有漏包）
  try { ensureNodeModules(path.join(appOutDir, 'resources', 'app')); }
  catch (e) { console.log('  • afterPack  依赖核对失败：' + (e.message || e)); }
};
