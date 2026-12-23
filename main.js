const { app, BrowserWindow, ipcMain, dialog, Menu, shell, clipboard } = require('electron');
const path = require('path');
const fs = require('fs');
const { Worker } = require('worker_threads');

// 主进程兜底：未捕获异常 / 未处理 Promise 写日志而不是直接闪退（用户回来软件没了最难受）
function logMainError(kind, err) {
  try {
    const dir = path.join(app.getPath('userData'), 'logs');
    fs.mkdirSync(dir, { recursive: true });
    fs.appendFileSync(path.join(dir, 'main-error.log'), `[${new Date().toISOString()}] ${kind}: ${(err && err.stack) || err}\n`, 'utf8');
  } catch (_) { /* 日志都写不了就不再折腾用户 */ }
}
process.on('uncaughtException', err => { logMainError('uncaughtException', err); });
process.on('unhandledRejection', err => { logMainError('unhandledRejection', err); });

const funnel = require('./core/funnel');
const updater = require('./core/updater');

// 重型依赖（exceljs / jimp / tesseract）改成「第一次真用到才加载」：
// 冷启动时这几个包要读上千个小文件（exceljs 519 个、jimp 518 个），
// 之前全部在窗口出现前 require，首启动能拖到十几秒。
const loadedCore = {};
function lazyCore(name) {
  return () => (loadedCore[name] || (loadedCore[name] = require('./core/' + name)));
}
const attendance = lazyCore('attendance');
const tablediff = lazyCore('tablediff');
const workbookdiff = lazyCore('workbookdiff');
const cloudsync = lazyCore('cloudsync');
const salarysplit = lazyCore('salarysplit');
const sitediff = lazyCore('sitediff');
const ocr = lazyCore('ocr');
const bridge = lazyCore('funnel-bridge');

/**
 * 把 Excel 读取 / 比对 / 拆分等重任务放到 worker 线程执行。
 * 之前这些任务直接跑在主进程：ExcelJS 解析大表时主线程几秒到几十秒不响应，
 * Windows 会把窗口标成「未响应」。放到独立线程后界面照常刷新，并通过
 * task:progress 事件把进度推给进度条。
 */
function runBackgroundTask(scope, moduleName, method, args) {
  return new Promise((resolve, reject) => {
    let settled = false;
    let worker;
    try {
      worker = new Worker(path.join(__dirname, 'core', 'task-worker.js'), {
        workerData: { moduleName, method, args: args || [] }
      });
    } catch (e) { reject(e); return; }
    const finish = (fn, value) => {
      if (settled) return;
      settled = true;
      try { worker.terminate(); } catch (_) { /* ignore */ }
      fn(value);
    };
    worker.on('message', msg => {
      if (!msg) return;
      if (msg.type === 'progress') {
        if (mainWindow && !mainWindow.isDestroyed() && mainWindow.webContents) {
          try { mainWindow.webContents.send('task:progress', { scope, percent: msg.percent, text: msg.text || '' }); } catch (_) {}
        }
      } else if (msg.type === 'result') {
        finish(resolve, msg.result);
      } else if (msg.type === 'error') {
        const err = new Error(msg.error || '后台任务失败');
        if (msg.stack) err.stack = msg.stack;
        finish(reject, err);
      }
    });
    worker.on('error', e => finish(reject, e));
    worker.on('exit', code => {
      if (!settled) {
        if (code === 0) finish(resolve, undefined);
        else finish(reject, new Error('后台处理异常退出（' + code + '）'));
      }
    });
  });
}

let mainWindow;
const userData = app.getPath('userData');
// 漏斗快照统一放用户数据目录：覆盖安装/升级不会丢（旧版放 resources/app/funnel-data，装一次就没了）
const SNAPSHOT_DIR = path.join(userData, 'funnel-snapshots');
funnel.setDataDir(SNAPSHOT_DIR);

function ok(fn) {
  return async (event, ...args) => {
    try { return await fn(...args); }
    catch (e) { return { ok: false, error: (e && e.message) || String(e) }; }
  };
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1480,
    height: 940,
    minWidth: 1120,
    minHeight: 720,
    title: '人事数据核对工作台',
    backgroundColor: '#FFFFFF',
    icon: path.join(__dirname, 'assets', 'app.ico'),
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      spellcheck: false
    }
  });
  Menu.setApplicationMenu(null);
  mainWindow.loadFile(path.join(__dirname, 'src', 'index.html'));
  mainWindow.webContents.setWindowOpenHandler(({ url }) => { shell.openExternal(url); return { action: 'deny' }; });

  // 启动后静默检查更新：有新版再通知界面，不打断正常使用
  mainWindow.webContents.on('did-finish-load', () => {
    const quietCheck = async () => {
      try {
        const r = await updater.check();
        if (r && r.ok && r.hasUpdate) mainWindow.webContents.send('update:available', r);
      } catch (_) { /* 网络不可用时静默跳过 */ }
    };
    setTimeout(quietCheck, 2500);
    // 一直开着也不错过新版：每 4 小时再静默查一次（只弹顶部条，不打断）
    setInterval(quietCheck, 4 * 60 * 60 * 1000);
    // 清掉旧的更新缓存：保留当前运行版本的目录，正在下载的由 updater 内部保护
    setTimeout(() => updater.cleanup([updater.localVersion()]), 90000);
  });
}

const SELFTEST = process.argv.includes('--selftest') || process.env.HR_WORKBENCH_SELFTEST === '1';

async function runSelfTest() {
  const out = { time: new Date().toISOString(), checks: {} };
  try {
    const a = 'C:/Users/Administrator/Desktop/2906招聘组上下班打卡_月报_20261001-20261031.xlsx';
    const b = 'C:/Users/Administrator/Desktop/薪资/新零售C组考勤2026年10月.xlsx';
    const machine = await attendance().parseMachine(a);
    const manual = await attendance().parseManual(b, 10);
    const r = attendance().compare(machine, manual, { month: 10 });
    out.checks.attendance = { ok: r.ok, total: r.total, summary: r.summary };
  } catch (e) { out.checks.attendance = { ok: false, error: e.message || String(e) }; }
  try {
    const f = 'C:/Users/Administrator/Desktop/薪资/C组资源使用2026年10月.xlsx';
    const r = await tablediff().compare(f, f, { headerA: 0, headerB: 0, keyA: 0, keyB: 0 });
    out.checks.table = { ok: r.ok, rows: r.meta.rowsA, identical: r.identicalRows };
  } catch (e) { out.checks.table = { ok: false, error: e.message || String(e) }; }
  try {
    const img = path.join(__dirname, 'data', '_ocr_test.png');
    const r = await ocr().recognize(img);
    out.checks.ocr = { ok: r.ok, ms: r.ms, text: (r.text || '').trim().slice(0, 80) };
    await ocr().terminate();
  } catch (e) { out.checks.ocr = { ok: false, error: e.message || String(e) }; }
  const dest = path.join(__dirname, 'data', 'selftest-result.json');
  fs.writeFileSync(dest, JSON.stringify(out, null, 2), 'utf8');
  app.exit(0);
}

let bridgeReady = null;   // 漏斗引擎在后台起，窗口不等人

/* 升级后快捷方式可能缺失（安装器的 keepShortcuts 分支不会补建缺失项）：
   启动时把桌面和开始菜单都检查一遍，缺了就补。同一版本只补一次，
   用户自己删掉的不再硬塞回来。 */
function ensureDesktopShortcut() {
  try {
    if (!app.isPackaged) return;                       // 开发运行不碰桌面
    const exe = process.execPath;
    if (!/Programs\\|Program Files|AppData\\Local/i.test(exe)) return;
    const lnk = path.join(app.getPath('desktop'), '人事数据核对工作台.lnk');
    const startLnk = path.join(app.getPath('appData'), 'Microsoft', 'Windows', 'Start Menu', 'Programs', '人事数据核对工作台.lnk');
    const mark = path.join(userData, 'shortcut.marker');
    const stamp = app.getVersion() + '|' + exe;
    const prev = fs.existsSync(mark) ? fs.readFileSync(mark, 'utf8').trim() : '';
    const linkOpts = {
      target: exe,
      cwd: path.dirname(exe),
      description: '人事数据核对工作台',
      icon: exe,
      iconIndex: 0
    };
    let created = false;
    if (!fs.existsSync(lnk) && prev !== stamp) {
      if (shell.writeShortcutLink(lnk, 'create', linkOpts)) created = true;
    }
    if (!fs.existsSync(startLnk) && prev !== stamp) {
      try { fs.mkdirSync(path.dirname(startLnk), { recursive: true }); } catch (_) {}
      if (shell.writeShortcutLink(startLnk, 'create', linkOpts)) created = true;
    }
    if (created || (fs.existsSync(lnk) && fs.existsSync(startLnk))) fs.writeFileSync(mark, stamp, 'utf8');
  } catch (_) { /* 没权限写桌面就算了，不影响主流程 */ }
}

// 打开软件时直接从金山文档公开分享链接下载原始 xlsx，
// 只在不变化时复用本地缓存；失败则沿用旧副本，不打断启动
function syncCloudCaches() {
  const dir = path.join(__dirname, 'cache');
  return cloudsync().syncAll(dir).then(r => {
    const lines = (r.results || []).map(x => `${x.name}: ${x.ok ? (x.skipped ? '未变化' : '已更新') : '失败(' + x.error + ')'}`).join('，');
    console.log('云文档同步：' + lines);
    if (mainWindow && mainWindow.webContents) mainWindow.webContents.send('cloud:sync', r);
    // 必须把结果返回给 IPC 调用方：之前 then 里没 return，按钮拿到 undefined 总提示「云端刷新失败」
    return r;
  }).catch(e => {
    console.error('云文档同步失败：' + e.message);
    return { ok: false, error: (e && e.message) || '云文档同步失败' };
  });
}

app.whenReady().then(() => {
  if (SELFTEST) return runSelfTest();
  syncCloudCaches();
  createWindow();                                  // 先把窗口弹出来，别的都在后台做
  ensureDesktopShortcut();
  bridgeReady = bridge().start(8791, {
    dataDir: SNAPSHOT_DIR,
    // 老版本留下的快照目录：能读到就迁进来（升级后第一次启动生效）
    migrateFrom: [
      process.resourcesPath ? path.join(process.resourcesPath, 'app', 'funnel-data') : '',
      path.join(__dirname, 'funnel-data'),
      path.join(userData, 'snapshots')
    ]
  }).catch(e => ({ ok: false, error: (e && e.message) || String(e) }));
});
app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    // 只在真正加载过时才动这些模块，避免退出时反而去加载一堆东西
    if (loadedCore['funnel-bridge']) loadedCore['funnel-bridge'].stop();
    const o = loadedCore['ocr'];
    if (o) Promise.resolve(o.terminate()).catch(() => {}).finally(() => app.quit());
    else app.quit();
  }
});

ipcMain.handle('funnel:webUrl', ok(async () => {
  if (bridgeReady) await bridgeReady;   // 用户点漏斗页时等服务就绪，通常已经起好了
  return { ok: true, url: bridge().getUrl(), port: bridge().getPort() };
}));
ipcMain.handle('shell:openExternal', ok(async (url) => {
  const u = String(url || '');
  if (/^http:\/\/127\.0\.0\.1:/.test(u) || /^https:\/\/([a-z0-9-]+\.)?gitee\.com\//i.test(u)) {
    await shell.openExternal(u);
    return { ok: true };
  }
  return { ok: false, error: '不安全的地址' };
}));

/* ---------------- 剪贴板 ---------------- */
// file:// 页面拿不到 navigator.clipboard，统一走主进程写系统剪贴板
ipcMain.handle('clipboard:write', ok(async (text) => { clipboard.writeText(String(text == null ? '' : text)); return { ok: true }; }));

/* ---------------- 在线更新 ---------------- */
ipcMain.handle('update:config', ok(async () => ({ ok: true, config: updater.publicConfig(), version: updater.localVersion() })));
ipcMain.handle('update:check', ok(async () => updater.check()));
// 注意：ok() 不会把 event 传给 fn，进度必须从 mainWindow 发；顺带把进度打到任务栏图标上
let lastProgress = null;
// 兜底：界面除了听 update:progress 事件，还会按 300ms 拉一次快照（事件丢了也能看到进度）
ipcMain.handle('update:progressSnapshot', ok(async () => ({ ok: true, progress: lastProgress })));
ipcMain.handle('update:download', ok(async () => {
  lastProgress = null;
  const send = p => {
    lastProgress = p || null;
    try { if (mainWindow && !mainWindow.isDestroyed()) mainWindow.webContents.send('update:progress', p); } catch (_) {}
    try {
      if (!mainWindow || mainWindow.isDestroyed()) return;
      if (p && (p.phase === 'download' || p.phase === 'merge' || p.phase === 'verify')) {
        mainWindow.setProgressBar(Math.min(0.99, Math.max(0.02, (Number(p.percent) || 0) / 100)));
      } else if (p && p.phase === 'done') {
        mainWindow.setProgressBar(1);
        setTimeout(() => { try { mainWindow.setProgressBar(-1); } catch (_) {} }, 1500);
      }
    } catch (_) {}
  };
  const r = await updater.download(send);
  if (!r || !r.ok) { try { if (mainWindow) mainWindow.setProgressBar(-1); } catch (_) {} }
  return r;
}));
ipcMain.handle('update:install', ok(async (installerPath) => updater.install(installerPath)));
app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });

ipcMain.handle('dialog:open', ok(async (kind) => {
  const filters = kind === 'image'
    ? [{ name: '图片', extensions: ['png', 'jpg', 'jpeg', 'bmp', 'webp'] }]
    : kind === 'excel'
      ? [{ name: '表格', extensions: ['xlsx', 'xls', 'xlsm', 'csv', 'tsv'] }]
      : [{ name: '所有文件', extensions: ['*'] }];
  const r = await dialog.showOpenDialog(mainWindow, {
    title: '选择文件', properties: ['openFile'], filters,
    defaultPath: app.getPath('desktop')
  });
  if (r.canceled || !r.filePaths.length) return { ok: false, canceled: true };
  return { ok: true, path: r.filePaths[0], name: path.basename(r.filePaths[0]) };
}));

ipcMain.handle('dialog:save', ok(async (defaultName) => {
  const r = await dialog.showSaveDialog(mainWindow, {
    title: '保存结果',
    defaultPath: path.join(app.getPath('desktop'), defaultName),
    filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
  });
  if (r.canceled || !r.filePath) return { ok: false, canceled: true };
  return { ok: true, path: r.filePath };
}));

ipcMain.handle('attendance:detectPeriod', ok(async (fileA, fileB) => attendance().detectPeriod(fileA, fileB)));
ipcMain.handle('attendance:compare', ok(async (fileA, fileB, options) => (
  runBackgroundTask('attendance', 'attendance', 'compareFiles', [fileA, fileB, options || {}])
)));

ipcMain.handle('attendance:export', ok(async (result, defaultName) => {
  const p = await dialog.showSaveDialog(mainWindow, {
    title: '导出考勤差异报告',
    defaultPath: path.join(app.getPath('desktop'), defaultName || '考勤差异报告.xlsx'),
    filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
  });
  if (p.canceled || !p.filePath) return { ok: false, canceled: true };
  return { ok: true, path: await attendance().exportReport(result, p.filePath) };
}));

ipcMain.handle('attendance:exportAnnotated', ok(async (result, manualFile, defaultName) => {
  const p = await dialog.showSaveDialog(mainWindow, {
    title: '导出标注版人工表',
    defaultPath: path.join(app.getPath('desktop'), defaultName || '人工统计表_已标注差异.xlsx'),
    filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
  });
  if (p.canceled || !p.filePath) return { ok: false, canceled: true };
  const r = await attendance().exportAnnotatedManual(result, manualFile, p.filePath);
  return { ok: true, ...r };
}));

ipcMain.handle('cloud:sync', ok(async () => syncCloudCaches()));
ipcMain.handle('salary:split', ok(async (file) => runBackgroundTask('split', 'salarysplit', 'split', [file, { desktopDir: app.getPath('desktop') }])));
ipcMain.handle('shell:openPath', ok(async (p) => {
  const s = String(p || '');
  if (!s) return { ok: false, error: '路径为空' };
  const err = await shell.openPath(s);
  return err ? { ok: false, error: err } : { ok: true };
}));



ipcMain.handle('cache:cloudDoc', ok(async (which) => {
  const key = which === 'dd' ? 'dd' : 'xx';
  const name = key === 'dd' ? '云文档-DD站点信息表.xlsx' : '云文档-站点信息表.xlsx';
  const p = path.join(__dirname, 'cache', name);
  if (!fs.existsSync(p)) return { ok: false, error: `${name} 缓存还没生成，等首次同步完成后再点` };
  const st = fs.statSync(p);
  let checkedAt = '';
  try {
    const meta = JSON.parse(fs.readFileSync(path.join(__dirname, 'cache', 'cloud-meta.json'), 'utf8'));
    checkedAt = (meta._checked && meta._checked[key]) || '';
  } catch (_) {}
  return { ok: true, path: p, mtime: st.mtime.toISOString(), checkedAt, size: st.size };
}));

ipcMain.handle('table:compare', ok(async (fileA, fileB, options) => runBackgroundTask('compare', 'tablediff', 'compare', [fileA, fileB, options || {}])));
ipcMain.handle('workbook:compare', ok(async (fileA, fileB) => runBackgroundTask('compare', 'workbookdiff', 'compare', [fileA, fileB])));
ipcMain.handle('workbook:textCompare', ok(async (fileA, fileB) => runBackgroundTask('compare', 'workbookdiff', 'compareText', [fileA, fileB])));
ipcMain.handle('workbook:export', ok(async (result, defaultName) => {
  const p = await dialog.showSaveDialog(mainWindow, {
    title: '导出工作簿逐格对比报告',
    defaultPath: path.join(app.getPath('desktop'), defaultName || '工作簿逐格对比.xlsx'),
    filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
  });
  if (p.canceled || !p.filePath) return { ok: false, canceled: true };
  return workbookdiff().exportReport(result, p.filePath);
}));
ipcMain.handle('table:export', ok(async (result, defaultName) => {
  const p = await dialog.showSaveDialog(mainWindow, {
    title: '导出表格差异报告',
    defaultPath: path.join(app.getPath('desktop'), defaultName || '表格差异报告.xlsx'),
    filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
  });
  if (p.canceled || !p.filePath) return { ok: false, canceled: true };
  return { ok: true, path: await tablediff().exportReport(result, p.filePath) };
}));

ipcMain.handle('site:compare', ok(async (fileA, fileB, options) => runBackgroundTask('compare', 'sitediff', 'compare', [fileA, fileB, options || {}])));
ipcMain.handle('site:export', ok(async (result, defaultName) => {
  const p = await dialog.showSaveDialog(mainWindow, {
    title: '导出站点综合对比',
    defaultPath: path.join(app.getPath('desktop'), defaultName || '站点综合对比.xlsx'),
    filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
  });
  if (p.canceled || !p.filePath) return { ok: false, canceled: true };
  return { ok: true, path: await sitediff().exportReport(result, p.filePath) };
}));
// 云文档修订清单：把差异翻成「云文档该改成什么」，带工作表/行号/列
ipcMain.handle('site:exportCloudFix', ok(async (result, defaultName) => {
  const p = await dialog.showSaveDialog(mainWindow, {
    title: '导出云文档修订清单',
    defaultPath: path.join(app.getPath('desktop'), defaultName || '云文档修订清单.xlsx'),
    filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
  });
  if (p.canceled || !p.filePath) return { ok: false, canceled: true };
  return await sitediff().exportCloudFix(result, p.filePath);
}));

ipcMain.handle('ocr:recognize', ok(async (file) => {
  const result = await ocr().recognize(file);
  if (mainWindow) mainWindow.webContents.send('ocr:progress', { phase: 'done', percent: 100 });
  return result;
}));
ipcMain.handle('ocr:parseText', ok(async (text) => ocr().parseText(text)));

ipcMain.handle('funnel:analyze', ok(async (rows) => funnel.analyze(rows)));
ipcMain.handle('funnel:compare', ok(async (a, b, dim) => funnel.compare(a, b, dim)));
ipcMain.handle('funnel:list', ok(async () => ({ ok: true, snapshots: funnel.listSnapshots() })));
ipcMain.handle('funnel:load', ok(async (date) => ({ ok: true, data: funnel.loadSnapshot(date) })));
ipcMain.handle('funnel:save', ok(async (date, label, rows) => funnel.saveSnapshot(date, label, rows)));
ipcMain.handle('funnel:delete', ok(async (date) => funnel.deleteSnapshot(date)));

ipcMain.handle('funnel:export', ok(async (rows, defaultName) => {
  const p = await dialog.showSaveDialog(mainWindow, {
    title: '导出 CSV',
    defaultPath: path.join(app.getPath('desktop'), defaultName || '入职漏斗.csv'),
    filters: [{ name: 'CSV', extensions: ['csv'] }]
  });
  if (p.canceled || !p.filePath) return { ok: false, canceled: true };
  const lines = ['业务线,主体,城市,邀约,到面,入职人数,入职面单,识别置信度'];
  rows.forEach(r => lines.push([r.biz, r.org, r.city, r.invite, r.arrive, r.hire, r.offer, r.confidence].join(',')));
  fs.writeFileSync(p.filePath, '\uFEFF' + lines.join('\n'), 'utf8');
  return { ok: true, path: p.filePath };
}));

ipcMain.handle('funnel:exportTsv', ok(async (rows, defaultName) => {
  const p = await dialog.showSaveDialog(mainWindow, {
    title: '导出 TSV',
    defaultPath: path.join(app.getPath('desktop'), defaultName || '入职漏斗.tsv'),
    filters: [{ name: 'TSV 文本', extensions: ['tsv', 'txt'] }]
  });
  if (p.canceled || !p.filePath) return { ok: false, canceled: true };
  const lines = ['业务线\t主体\t城市\t邀约\t到面\t入职人数\t入职面单'];
  rows.forEach(r => lines.push([r.biz, r.org, r.city, r.invite, r.arrive, r.hire, r.offer].join('\t')));
  fs.writeFileSync(p.filePath, '\uFEFF' + lines.join('\n'), 'utf8');
  return { ok: true, path: p.filePath };
}));

ipcMain.handle('app:info', ok(async () => ({ ok: true, version: app.getVersion(), name: app.getName() })));
