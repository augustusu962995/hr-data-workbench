'use strict';
/**
 * 在线更新：从 Gitee 仓库（dist 分支）读取 version.json 判断是否有新版本，
 * 下载分卷 → 合并 → 校验 SHA256 → 启动安装程序。
 *
 * Node 16 / Electron 22 环境，不使用 fetch，只用 https。
 */
const fs = require('fs');
const path = require('path');
const os = require('os');
const https = require('https');
const http = require('http');
const crypto = require('crypto');
const { spawn } = require('child_process');

let appRef = null;
function app() {
  if (!appRef) { appRef = require('electron').app; }
  return appRef;
}

const CONFIG_PATH = path.join(__dirname, 'update-config.json');
let cfgCache = null;

/**
 * 正在下载的版本号集合。
 * 启动后 90 秒会做一次缓存清理，之前那次清理把正在下的 1.0.13 目录里 part1 删了，
 * 结果下到 99% 合并时报 ENOENT: setup-1.0.13.part1 —— 这里必须把活动目录排除掉。
 */
const ACTIVE = new Set();

function getConfig() {
  if (cfgCache) return cfgCache;
  let raw = {};
  try { raw = JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf8')); } catch (_) { raw = {}; }
  const owner = String(raw.owner || '').trim();
  const repo = String(raw.repo || '').trim();
  const branch = String(raw.branch || 'dist').trim();
  cfgCache = {
    owner,
    repo,
    branch,
    timeout: Number(raw.timeout) || 20000,
    mock: !!process.env.HR_UPDATE_BASE,
    configured: !!process.env.HR_UPDATE_BASE || !!(owner && repo && !/^(YOUR_|待填|xxx)/i.test(owner + repo))
  };
  return cfgCache;
}

function publicConfig() {
  const c = getConfig();
  return {
    configured: c.configured,
    owner: c.configured ? c.owner : '',
    repo: c.configured ? c.repo : '',
    branch: c.branch,
    page: c.configured ? `https://gitee.com/${c.owner}/${c.repo}` : ''
  };
}

/** 拼 raw 直链：https://gitee.com/{owner}/{repo}/raw/{branch}/{file} */
function rawUrl(file) {
  const rel = String(file).split('/').map(encodeURIComponent).join('/');
  // 调试用：HR_UPDATE_BASE=http://127.0.0.1:8899 可指向本地模拟服务
  const base = process.env.HR_UPDATE_BASE;
  if (base) return base.replace(/\/+$/, '') + '/' + rel;
  const c = getConfig();
  return `https://gitee.com/${encodeURIComponent(c.owner)}/${encodeURIComponent(c.repo)}/raw/${encodeURIComponent(c.branch)}/${rel}`;
}

/**
 * 安装包分卷的下载地址。
 * Gitee 对 raw 分支上的大文件做了限制（>几 MB 就返回 403 large file require login），
 * 所以分卷统一走 Release 附件：/{owner}/{repo}/releases/download/v{版本}/{文件名}
 */
function assetUrl(file, version) {
  const base = process.env.HR_UPDATE_BASE;
  if (base) return base.replace(/\/+$/, '') + '/parts/' + encodeURIComponent(file);
  const c = getConfig();
  const tag = 'v' + String(version || '').replace(/^v/i, '');
  return `https://gitee.com/${encodeURIComponent(c.owner)}/${encodeURIComponent(c.repo)}`
    + `/releases/download/${encodeURIComponent(tag)}/${encodeURIComponent(file)}`;
}

/** 读取 version.json：优先用 API（无跳转、不怕 raw 域名被墙），失败再退回 raw */
async function fetchVersionJson() {
  const c = getConfig();
  if (!process.env.HR_UPDATE_BASE) {
    try {
      const api = `https://gitee.com/api/v5/repos/${encodeURIComponent(c.owner)}/${encodeURIComponent(c.repo)}`
        + `/contents/version.json?ref=${encodeURIComponent(c.branch)}`;
      const buf = await httpGet(api, { timeout: c.timeout });
      const j = JSON.parse(buf.toString('utf8'));
      if (j && j.content) return Buffer.from(String(j.content).replace(/\s/g, ''), 'base64');
    } catch (_) { /* 退回 raw 直链 */ }
  }
  return httpGet(rawUrl('version.json') + '?t=' + Date.now());
}

const UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) HRWorkbench-Updater/1.0';

function pickClient(url) {
  return /^http:\/\//i.test(url) ? http : https;
}

function friendlyError(e) {
  const msg = String((e && e.message) || e || '');
  if (/ENOTFOUND|EAI_AGAIN|getaddrinfo/i.test(msg)) return '无法解析服务器地址，请检查网络或 DNS';
  if (/ETIMEDOUT|timeout|超时/i.test(msg)) return '连接超时，请检查网络';
  if (/ECONNREFUSED|ECONNRESET|socket hang up|EPIPE/i.test(msg)) return '连接被中断，请重试（已下载的部分会接着下，不会从头来）';
  if (/ENOSPC/i.test(msg)) return '磁盘空间不足，请清理 C 盘后重试';
  if (/ENOENT/i.test(msg)) return '临时文件被清理了（常见于磁盘清理工具或杀毒软件），请重试';
  if (/certificate|CERT_|self signed|unable to verify/i.test(msg)) return '证书校验失败（Win7 可能缺少根证书），请手动下载安装包';
  if (/HTTP 404/.test(msg)) return '更新信息不存在（仓库或分支未发布）';
  if (/HTTP 403/.test(msg)) return '更新文件无权下载：请确认仓库为公开，且安装包已作为 Release 附件上传';
  return msg || '未知错误';
}

/** 文件大小，不存在或读不到时返回 0 */
function sizeOf(file) {
  try { return fs.statSync(file).size; } catch (_) { return 0; }
}

/** 简单 GET，返回 Buffer（跟随重定向） */
function httpGet(url, opts) {
  opts = opts || {};
  const left = opts.maxRedirects == null ? 6 : opts.maxRedirects;
  const timeout = opts.timeout || getConfig().timeout;
  return new Promise((resolve, reject) => {
    let done = false;
    const fail = e => { if (!done) { done = true; reject(e); } };
    let req;
    try {
      req = pickClient(url).get(url, {
        headers: {
          'User-Agent': UA,
          Accept: '*/*',
          'Cache-Control': 'no-cache',
          Pragma: 'no-cache'
        },
        timeout
      }, res => {
        const code = res.statusCode || 0;
        if (code >= 300 && code < 400 && res.headers.location && left > 0) {
          res.resume();
          const next = new URL(res.headers.location, url).toString();
          httpGet(next, Object.assign({}, opts, { maxRedirects: left - 1 })).then(resolve, fail);
          return;
        }
        if (code !== 200) {
          res.resume();
          fail(new Error('HTTP ' + code));
          return;
        }
        const chunks = [];
        res.on('data', c => chunks.push(c));
        res.on('end', () => { if (!done) { done = true; resolve(Buffer.concat(chunks)); } });
        res.on('error', fail);
      });
    } catch (e) { fail(e); return; }
    req.on('timeout', () => req.destroy(new Error('请求超时')));
    req.on('error', fail);
  });
}

/** 发起 GET 并跟随重定向，resolve 成最终的响应流（只接受 200/206） */
function openStream(url, redirectsLeft, headers, timeout) {
  return new Promise((resolve, reject) => {
    let req;
    try {
      req = pickClient(url).get(url, { headers: headers || {}, timeout }, res => {
        const code = res.statusCode || 0;
        if (code >= 300 && code < 400 && res.headers.location && redirectsLeft > 0) {
          res.resume();
          const next = new URL(res.headers.location, url).toString();
          openStream(next, redirectsLeft - 1, headers, timeout).then(resolve, reject);
          return;
        }
        if (code !== 200 && code !== 206) {
          res.resume();
          reject(new Error('HTTP ' + code));
          return;
        }
        resolve(res);
      });
    } catch (e) { reject(e); return; }
    req.on('timeout', () => req.destroy(new Error('下载超时')));
    req.on('error', reject);
  });
}

/** 下载到文件，onProgress(该分卷已下载字节)；支持断点续传与 302 跳转 */
function downloadToFile(url, dest, onProgress, expectedSize, opts) {
  opts = opts || {};
  const timeout = Number(opts.timeout) || 60000;
  const tmp = dest + '.part';
  let resumeFrom = 0;
  try { if (fs.existsSync(tmp)) resumeFrom = fs.statSync(tmp).size; } catch (_) { resumeFrom = 0; }
  const canResume = resumeFrom > 0 && expectedSize && resumeFrom < expectedSize;
  if (!canResume && resumeFrom > 0) { try { fs.unlinkSync(tmp); } catch (_) {} }

  const headers = { 'User-Agent': UA, Accept: '*/*', 'Accept-Encoding': 'identity' };
  if (canResume) headers.Range = `bytes=${resumeFrom}-`;

  return openStream(url, 6, headers, timeout).then(res => {
    const resuming = canResume && res.statusCode === 206;
    const base = resuming ? resumeFrom : 0;
    return new Promise((resolve, reject) => {
      let done = false;
      const ws = fs.createWriteStream(tmp, { flags: resuming ? 'a' : 'w' });
      const fail = e => {
        if (done) return;
        done = true;
        try { ws.destroy(); } catch (_) {}
        reject(e);
      };
      ws.on('error', fail);
      let got = 0;
      res.on('data', c => {
        got += c.length;
        ws.write(c);
        if (typeof onProgress === 'function') onProgress(base + got);
      });
      res.on('error', fail);
      res.on('end', () => {
        if (done) return;
        ws.end(() => {
          if (done) return;
          try { fs.renameSync(tmp, dest); } catch (e) { return fail(e); }
          done = true;
          try { resolve({ size: fs.statSync(dest).size }); } catch (e) { fail(e); }
        });
      });
    });
  });
}

function sha256File(file) {
  return new Promise((resolve, reject) => {
    const h = crypto.createHash('sha256');
    const rs = fs.createReadStream(file);
    rs.on('data', c => h.update(c));
    rs.on('error', reject);
    rs.on('end', () => resolve(h.digest('hex')));
  });
}

function cmpVersion(a, b) {
  const pa = String(a || '').split(/[.-]/).map(x => parseInt(x, 10) || 0);
  const pb = String(b || '').split(/[.-]/).map(x => parseInt(x, 10) || 0);
  const n = Math.max(pa.length, pb.length);
  for (let i = 0; i < n; i++) {
    const x = pa[i] || 0;
    const y = pb[i] || 0;
    if (x > y) return 1;
    if (x < y) return -1;
  }
  return 0;
}

function localVersion() {
  try { return app().getVersion(); } catch (_) { return require('../package.json').version; }
}

/** 检查更新；返回 { ok, configured, hasUpdate, local, latest, error } */
async function check() {
  const c = getConfig();
  if (!c.configured) {
    return { ok: false, configured: false, error: '尚未配置更新仓库' };
  }
  let buf;
  try {
    buf = await fetchVersionJson();
  } catch (e) {
    return { ok: false, configured: true, error: friendlyError(e) };
  }
  let remote;
  try {
    remote = JSON.parse(buf.toString('utf8').replace(/^\uFEFF/, ''));
  } catch (e) {
    return { ok: false, configured: true, error: '更新信息格式不正确（version.json 不是合法 JSON）' };
  }
  const lv = localVersion();
  const rv = String(remote.version || '').trim();
  if (!rv) return { ok: false, configured: true, error: '更新信息缺少 version 字段' };

  const inst = remote.installer || {};
  const parts = Array.isArray(inst.parts) ? inst.parts.filter(p => p && p.name) : [];
  const latest = {
    version: rv,
    date: String(remote.date || ''),
    notes: Array.isArray(remote.notes) ? remote.notes.map(String) : (remote.notes ? [String(remote.notes)] : []),
    size: Number(inst.size) || 0,
    sha256: String(inst.sha256 || ''),
    name: String(inst.name || ''),
    parts,
    page: String(remote.page || c.page || ''),
    mandatory: !!remote.mandatory
  };
  const hasUpdate = cmpVersion(rv, lv) > 0;
  return {
    ok: true,
    configured: true,
    hasUpdate,
    local: { version: lv },
    latest,
    page: latest.page
  };
}

/**
 * 下载并合并安装包
 * 分卷并行下载（默认 3 路），每个分卷单独断点续传；
 * 合并前逐卷核对大小，缺失/不符的补下一轮，避免下到 99% 才炸。
 * @param {(p:{phase:string,percent:number,received:number,total:number,label:string})=>void} onProgress
 */
async function download(onProgress) {
  const emit = p => { try { if (typeof onProgress === 'function') onProgress(p); } catch (_) {} };
  // 先把「已经开始」告诉界面，避免点了更新之后十几秒没有任何动静
  emit({ phase: 'connect', percent: 0, received: 0, total: 0, label: '正在连接更新服务器…' });
  const info = await check();
  if (!info.ok) return { ok: false, error: info.error || '检查更新失败' };
  if (!info.hasUpdate) return { ok: false, error: '当前已是最新版本' };

  const latest = info.latest;
  const parts = latest.parts || [];
  if (!parts.length) return { ok: false, error: '更新包缺少分卷信息，请联系管理员重新发布' };

  const dir = path.join(os.tmpdir(), 'hr-workbench-update', latest.version);
  fs.mkdirSync(dir, { recursive: true });

  // 标记该版本正在下载：启动 90 秒后的缓存清理不能把这个目录删掉（v1.0.13 的 ENOENT 就是这么来的）
  ACTIVE.add(String(latest.version));

  const totalBytes = parts.reduce((a, p) => a + (Number(p.size) || 0), 0);
  const gotMap = new Map();          // 分卷名 -> 已落盘字节
  const partOf = new Map();          // 分卷名 -> {index, expect}
  parts.forEach((p, i) => partOf.set(p.name, { index: i, expect: Number(p.size) || 0 }));

  const sumGot = () => { let n = 0; gotMap.forEach(v => { n += v; }); return n; };
  const emitProgress = (label, force) => {
    const cur = sumGot();
    const now = Date.now();
    if (!force && now - lastEmit < 120 && cur < totalBytes) return;
    lastEmit = now;
    emit({
      phase: 'download',
      percent: totalBytes ? Math.min(99, Math.round(cur / totalBytes * 100)) : 0,
      received: cur,
      total: totalBytes,
      label
    });
  };
  let lastEmit = 0;

  try {
    // ---- 并行下载（3 路） ----
    const CONCURRENCY = Math.min(3, parts.length);
    let cursor = 0;
    emitProgress(`准备下载 ${parts.length} 个分卷（${CONCURRENCY} 路并行）`, true);

    const worker = async () => {
      while (true) {
        const idx = cursor++;
        if (idx >= parts.length) return;
        const p = parts[idx];
        const file = path.join(dir, p.name);
        const expect = Number(p.size) || 0;

        // 已经完整的直接跳过（上次下完、或上一轮已补好）
        const ready = await sizeOf(file);
        if (ready > 0 && (!expect || ready === expect)) {
          gotMap.set(p.name, ready);
          emitProgress(`第 ${idx + 1}/${parts.length} 个分卷（已存在）`);
          continue;
        }
        if (ready > 0) { try { fs.unlinkSync(file); } catch (_) {} }

        gotMap.set(p.name, 0);
        // Release 附件优先；失败退回 raw 分支
        const sources = [assetUrl(p.name, latest.version), rawUrl('parts/' + p.name)];
        let okPart = false, lastErr = null;
        for (const src of sources) {
          for (let attempt = 0; attempt < 2 && !okPart; attempt++) {
            try {
              await downloadToFile(src, file, gotBytes => {
                gotMap.set(p.name, gotBytes);
                emitProgress(`正在下载第 ${idx + 1}/${parts.length} 个分卷（并行 ${CONCURRENCY} 路）`);
              }, expect);
              okPart = true;
            } catch (e) {
              lastErr = e;
              try { fs.unlinkSync(file + '.part'); } catch (_) {}
            }
          }
          if (okPart) break;
        }
        if (!okPart) throw Object.assign(new Error(friendlyError(lastErr)), { part: p.name });
      }
    };

    await Promise.all(Array.from({ length: CONCURRENCY }, worker));

    // ---- 合并前核对：缺的、大小不对的补一轮 ----
    for (let round = 0; round < 2; round++) {
      const bad = [];
      for (const p of parts) {
        const f = path.join(dir, p.name);
        const s = await sizeOf(f);
        const expect = Number(p.size) || 0;
        if (!s || (expect && s !== expect)) bad.push(p.name);
        else gotMap.set(p.name, s);
      }
      if (!bad.length) break;
      if (round === 1) return { ok: false, error: `分卷校验未通过（${bad.join('、')}），请重试或手动下载安装包` };
      emit({ phase: 'download', percent: 99, received: sumGot(), total: totalBytes, label: `补下缺失的分卷（${bad.length} 个）` });
      for (const name of bad) {
        const p = parts.find(x => x.name === name);
        const f = path.join(dir, name);
        try { fs.unlinkSync(f); } catch (_) {}
        await downloadToFile(assetUrl(name, latest.version), f, got => {
          gotMap.set(name, got);
          emitProgress(`补下 ${name}`);
        }, Number(p.size) || 0);
        gotMap.set(name, await sizeOf(f));
      }
    }

    // ---- 合并 ----
    emit({ phase: 'merge', percent: 99, received: totalBytes, total: totalBytes, label: '正在合并安装包' });
    const exeName = latest.name || `人事数据核对工作台 Setup ${latest.version}.exe`;
    const outFile = path.join(dir, exeName.replace(/[\\/:*?"<>|]/g, '_'));
    try { if (fs.existsSync(outFile)) fs.unlinkSync(outFile); } catch (_) {}

    try {
      await new Promise((resolve, reject) => {
        const ws = fs.createWriteStream(outFile);
        ws.on('error', reject);
        ws.on('finish', resolve);
        let idx = 0;
        const next = () => {
          if (idx >= parts.length) { ws.end(); return; }
          const f = path.join(dir, parts[idx++].name);
          if (!fs.existsSync(f)) return reject(new Error('分卷文件缺失：' + path.basename(f)));
          const rs = fs.createReadStream(f);
          rs.on('error', reject);
          rs.on('end', next);
          rs.pipe(ws, { end: false });
        };
        next();
      });

      // ---- 校验 ----
      emit({ phase: 'verify', percent: 99, received: totalBytes, total: totalBytes, label: '正在校验文件完整性' });
      if (latest.sha256) {
        const h = await sha256File(outFile);
        if (h.toLowerCase() !== latest.sha256.toLowerCase()) {
          try { fs.unlinkSync(outFile); } catch (_) {}
          return { ok: false, error: '安装包校验失败（文件可能损坏），已删除，请重试' };
        }
      }
    } catch (e) {
      // 失败时不要留一个 0 字节的 exe 在缓存里，下次会被误认成下好了
      try { if (fs.existsSync(outFile) && fs.statSync(outFile).size === 0) fs.unlinkSync(outFile); } catch (_) {}
      throw e;
    }

    // 合并成功后清掉分卷临时文件，省出 300MB
    for (const p of parts) {
      for (const suffix of ['', '.part']) {
        try { fs.unlinkSync(path.join(dir, p.name + suffix)); } catch (_) {}
      }
    }

    emit({ phase: 'done', percent: 100, received: totalBytes, total: totalBytes, label: '下载完成' });
    return { ok: true, path: outFile, size: fs.statSync(outFile).size, version: latest.version };
  } catch (e) {
    return { ok: false, error: e && e.part ? `分卷 ${e.part} 下载失败：${e.message}` : friendlyError(e) };
  } finally {
    ACTIVE.delete(String(latest.version));
  }
}

function logInstall(msg) {
  try {
    const dir = app().getPath('userData');
    fs.appendFileSync(path.join(dir, 'update-install.log'), new Date().toISOString() + ' ' + msg + '\n');
  } catch (_) { /* 写不了日志不影响安装 */ }
}

/** 启动安装程序并退出当前应用 */
function install(installerPath) {
  return new Promise(resolve => {
    try {
      if (!installerPath || !fs.existsSync(installerPath)) {
        resolve({ ok: false, error: '安装包不存在，请重新下载' });
        return;
      }
      // 参数必须带 --updated：
      //   1) 安装器才会走「升级」分支，自己等旧进程退出（必要时结束它），
      //      否则就是边跑边覆盖，DLL 被占用写不进去，装完打不开（找不到 ffmpeg.dll 就是这么来的）；
      //   2) 只有升级分支会保留桌面/开始菜单快捷方式，不带这个参数卸载阶段会把图标一起删掉并跳过重建。
      // /S 静默；--updated 走升级分支（等旧进程退出、按覆盖方式替换文件）；
      // --force-run 让静默安装结束后自动启动新版本，不用再手动找图标。
      logInstall(`启动安装器 ${installerPath}`);
      const child = spawn(installerPath, ['/S', '--updated', '--force-run'], { detached: true, stdio: 'ignore', windowsHide: true });
      child.on('error', e => {
        logInstall('启动失败：' + e.message);
        try { require('electron').shell.openPath(installerPath); } catch (_) {}
        resolve({ ok: false, error: '无法启动安装程序：' + e.message });
      });
      child.on('exit', (code) => logInstall(`安装器退出 code=${code}`));
      logInstall('pid=' + child.pid);
      child.unref();
      resolve({ ok: true });
      // 尽快让出 exe / dll 句柄：先正常退出，8 秒还没退干净就强退（安装器那边最多再等 1 秒）
      setTimeout(() => {
        try { app().quit(); } catch (_) {}
        setTimeout(() => { try { app().exit(0); } catch (_) {} }, 8000);
      }, 250);
    } catch (e) {
      resolve({ ok: false, error: e.message || String(e) });
    }
  });
}

/**
 * 清理已下载的旧版本临时文件。
 * keep 可以是版本号或版本号数组：正在下载的、刚改过（10 分钟内）的目录一律不动。
 */
function cleanup(keep) {
  try {
    const root = path.join(os.tmpdir(), 'hr-workbench-update');
    if (!fs.existsSync(root)) return;
    const keepSet = new Set([].concat(keep || []).filter(Boolean).map(String));
    ACTIVE.forEach(v => keepSet.add(String(v)));
    const now = Date.now();
    for (const name of fs.readdirSync(root)) {
      if (keepSet.has(name)) continue;
      const p = path.join(root, name);
      // 刚写过文件说明可能正在用，先别动
      try { if (now - fs.statSync(p).mtimeMs < 10 * 60 * 1000) continue; } catch (_) {}
      try { fs.rmSync(p, { recursive: true, force: true }); } catch (_) {}
    }
  } catch (_) { /* 忽略清理失败 */ }
}

module.exports = {
  getConfig,
  publicConfig,
  check,
  download,
  install,
  cleanup,
  cmpVersion,
  localVersion
};
