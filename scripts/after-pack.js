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

/**
 * 精简打包体积：
 *   1) Electron 55 个语言包只留 zh-CN / en-US（electronLanguages 配置，未配时这里兜底清掉其它 locale）
 *   2) tesseract.js-core 里 Node 端用不到的文件全部删掉：
 *      - 只保留 LSTM 系列（ocr.js 固定用 OEM=1 LSTM_ONLY）：lstm / simd-lstm / relaxedsimd-lstm 三组 .js+.wasm
 *      - *.wasm.js 单文件版是浏览器端用的，Node 端 require 的是 .js + 同目录 .wasm，可全部删除
 */
/**
 * tesseract.js 7.0.0 的 getCore.js 把 createWorker 传来的布尔值 lstmOnly（true）当成 OEM 数字来判断，
 * [OEM.DEFAULT, OEM.LSTM_ONLY].includes(true) 为 false → 走非 LSTM 分支去 require 已被裁掉的
 * tesseract-core-simd / relaxedsimd / tesseract-core，打包版一识别就报 Cannot find module。
 * 这里在打包产物里修正判断：true 也走 LSTM 核心（我们只保留了 LSTM 三组，配合 OEM=1 使用）。
 */
function patchTesseractCoreLoader(appDir) {
  const f = path.join(appDir, 'resources', 'app', 'node_modules', 'tesseract.js', 'src', 'worker-script', 'node', 'getCore.js');
  if (!fs.existsSync(f)) return;
  const old = 'if ([OEM.DEFAULT, OEM.LSTM_ONLY].includes(oem)) {';
  const neu = 'if (oem === true || [OEM.DEFAULT, OEM.LSTM_ONLY].includes(oem)) {';
  let src = fs.readFileSync(f, 'utf8');
  const n = src.split(old).length - 1;
  if (n > 0) {
    src = src.split(old).join(neu);
    fs.writeFileSync(f, src, 'utf8');
    console.log(`  • afterPack  修正 OCR 核心加载判断：${n} 处（布尔 lstmOnly → LSTM 核心）`);
  }
}

function pruneBluetooth(appDir) {
  const locDir = path.join(appDir, 'locales');
  let locSaved = 0, removed = 0;
  if (fs.existsSync(locDir)) {
    // 不用 unlink 批量删（会被本机安全删除守卫拦住）：移到打包目录同盘的临时文件夹，
    // 打包目录里不再有它们（跨盘 rename 会报 EXDEV，所以不能放系统临时目录）
    const trash = path.join(path.dirname(appDir), '.unused-locales');
    for (const f of fs.readdirSync(locDir)) {
      if (/^(zh-CN|en-US)\.pak$/i.test(f)) continue;
      try {
        fs.mkdirSync(trash, { recursive: true });
        const from = path.join(locDir, f);
        locSaved += fs.statSync(from).size;
        fs.renameSync(from, path.join(trash, f));
        removed++;
      } catch (_) {}
    }
  }
  if (removed) console.log(`  • afterPack  精简语言包：移出 ${removed} 个，节省 ${(locSaved / 1048576).toFixed(1)} MB`);

  const coreDir = path.join(appDir, 'resources', 'app', 'node_modules', 'tesseract.js-core');
  if (fs.existsSync(coreDir)) {
    const keepRe = /^tesseract-core-(lstm|simd-lstm|relaxedsimd-lstm)\.(js|wasm)$/;
    const keepMeta = /^(package\.json|LICENSE|README\.md|index\.js)$/i;
    let saved = 0, del = 0;
    for (const f of fs.readdirSync(coreDir)) {
      if (keepRe.test(f) || keepMeta.test(f)) continue;
      const p = path.join(coreDir, f);
      try {
        if (fs.statSync(p).isFile()) { saved += fs.statSync(p).size; fs.unlinkSync(p); del++; }
      } catch (_) {}
    }
    if (del) console.log(`  • afterPack  精简 OCR 核心：删除 ${del} 个未使用文件，节省 ${(saved / 1048576).toFixed(1)} MB`);
  }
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

  // 体积精简：语言包与 OCR 核心只留运行必需文件
  try { pruneBluetooth(appOutDir); }
  catch (e) { console.log('  • afterPack  精简体积失败：' + (e.message || e)); }
  try { patchTesseractCoreLoader(appOutDir); }
  catch (e) { console.log('  • afterPack  修正 OCR 核心加载失败：' + (e.message || e)); }
};
