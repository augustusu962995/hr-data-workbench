/* 漏斗网页版桥接服务
 * 在 Electron 主进程起本地 HTTP 服务，实现旧网页版 index.html 依赖的 4 个接口：
 *   GET  /api/ping
 *   POST /api/ocr            -> 复用 core/ocr.js recognize()
 *   GET  /api/snapshots
 *   POST /api/snapshots
 *   DELETE /api/snapshots/:date
 * 静态文件从 resources/funnel-web/ 提供（网页版本体）。
 * 这样旧网页版 index.html 的 JS 一行都不用改。
 */
const http = require('http');
const fs = require('fs');
const path = require('path');
const os = require('os');
const crypto = require('crypto');
// OCR 引擎（jimp + tesseract）延迟到第一次收到识别请求时再加载：冷启动别去读那 500 多个小文件
let _ocr = null;
const ocr = () => (_ocr || (_ocr = require('./ocr')));
const { fixBizRows } = require('./funnel');

const MIME = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
  '.png': 'image/png', '.jpg': 'image/jpeg', '.svg': 'image/svg+xml', '.ico': 'image/x-icon'
};
const CORS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, POST, DELETE, OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type',
  'Access-Control-Max-Age': '86400'
};

let server = null;
let dataDir = null;
let webDir = null;
let port = 0;
let dataDirOpt = '';        // 由 main.js 指定（userData 下，覆盖安装不丢）
let migrateDirs = [];       // 旧版本的安装目录快照，启动时拷过来

function send(res, code, body, type = 'application/json; charset=utf-8') {
  res.writeHead(code, Object.assign({ 'Content-Type': type, 'Cache-Control': 'no-store' }, CORS));
  res.end(body);
}
function readBody(req, limit = 40 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = []; let size = 0;
    req.on('data', c => { size += c.length; if (size > limit) { reject(new Error('内容太大')); req.destroy(); return; } chunks.push(c); });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}
// 旧版把快照写在 resources/app/funnel-data，覆盖安装会连目录一起删。
// 启动时把还能找到的 .json 拷进新目录，尽量不丢历史。
function migrateLegacy() {
  for (const dir of migrateDirs) {
    try {
      if (!dir || !fs.existsSync(dir)) continue;
      if (path.resolve(dir) === path.resolve(dataDir)) continue;
      for (const f of fs.readdirSync(dir)) {
        if (!f.endsWith('.json')) continue;
        const dst = path.join(dataDir, f);
        if (fs.existsSync(dst)) continue;
        fs.copyFileSync(path.join(dir, f), dst);
      }
    } catch (_) { /* 迁移失败不影响启动 */ }
  }
}

function initDirs() {
  if (!dataDir) {
    // 优先用调用方指定的用户数据目录；没有才退回安装目录（兼容单独跑 server 的场景）
    const base = process.resourcesPath ? path.join(process.resourcesPath, 'app') : path.join(__dirname, '..');
    dataDir = dataDirOpt || path.join(base, 'funnel-data');
    if (!fs.existsSync(dataDir)) fs.mkdirSync(dataDir, { recursive: true });
    migrateLegacy();
  }
  if (!webDir) {
    // asar=false 打包后代码在 resources/app/；开发时就是工程根
    webDir = path.join(__dirname, '..', 'funnel-web');
    if (!fs.existsSync(path.join(webDir, 'index.html')) && process.resourcesPath) {
      webDir = path.join(process.resourcesPath, 'app', 'funnel-web');
    }
  }
}

// 严格日期校验：不仅看格式，还要求是真实存在的日期（2026-13-99 不算）
function isValidIsoDate(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s || ''))) return false;
  const [y, m, d] = String(s).split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
}

// 快照写入先写临时文件再改名，避免写到一半断电/崩溃留下半截 JSON
function writeJsonAtomic(file, payload) {
  const tmp = `${file}.${process.pid}.${crypto.randomBytes(4).toString('hex')}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(payload, null, 1), 'utf8');
  fs.renameSync(tmp, file);
}

const handler = async (req, res) => {
  initDirs();
  let url;
  try {
    url = decodeURIComponent(req.url.split('?')[0]);
  } catch (_) {
    // 畸形百分号编码（如 /%E0%A4%A）以前会让 async handler 抛错、请求一直挂着
    return send(res, 400, JSON.stringify({ ok: false, error: 'URL 编码不合法' }));
  }
  if (req.method === 'OPTIONS') { res.writeHead(204, CORS); return res.end(); }

  if (url === '/api/ping') return send(res, 200, JSON.stringify({ ok: true, engine: 'tesseract · chi_sim', version: 1 }));

  if (url === '/api/snapshots' && req.method === 'GET') {
    try {
      const list = fs.readdirSync(dataDir).filter(f => f.endsWith('.json')).map(f => {
        try { const j = JSON.parse(fs.readFileSync(path.join(dataDir, f), 'utf8'));
          return { date: j.date, label: j.label || '', savedAt: j.savedAt || '', rows: fixBizRows(j.rows || []) }; }
        catch (_) { return null; }
      }).filter(Boolean).sort((a, b) => (a.date < b.date ? -1 : 1));
      return send(res, 200, JSON.stringify({ ok: true, snapshots: list }));
    } catch (e) { return send(res, 500, JSON.stringify({ ok: false, error: e.message })); }
  }

  if (url === '/api/snapshots' && req.method === 'POST') {
    try {
      const body = JSON.parse((await readBody(req, 8 * 1024 * 1024)).toString('utf8') || '{}');
      if (!isValidIsoDate(body.date)) return send(res, 400, JSON.stringify({ ok: false, error: '日期格式应为 YYYY-MM-DD' }));
      if (!Array.isArray(body.rows) || !body.rows.length) return send(res, 400, JSON.stringify({ ok: false, error: '没有数据可存' }));
      const payload = { date: body.date, label: body.label || '', savedAt: new Date().toISOString(), rows: fixBizRows(body.rows) };
      writeJsonAtomic(path.join(dataDir, body.date + '.json'), payload);
      return send(res, 200, JSON.stringify({ ok: true, date: body.date, rows: body.rows.length }));
    } catch (e) { return send(res, 500, JSON.stringify({ ok: false, error: e.message })); }
  }

  if (url.indexOf('/api/snapshots/') === 0 && req.method === 'DELETE') {
    const date = url.slice('/api/snapshots/'.length);
    if (!isValidIsoDate(date)) return send(res, 400, JSON.stringify({ ok: false, error: '日期不合法' }));
    try {
      const f = path.join(dataDir, date + '.json');
      if (!fs.existsSync(f)) return send(res, 404, JSON.stringify({ ok: false, error: '没有这一期' }));
      fs.unlinkSync(f);
      return send(res, 200, JSON.stringify({ ok: true, date }));
    } catch (e) {
      return send(res, 500, JSON.stringify({ ok: false, error: e.message }));
    }
  }

  if (url === '/api/ocr' && req.method === 'POST') {
    const t0 = Date.now(); let tmp = null;
    try {
      const buf = await readBody(req);
      if (!buf.length) return send(res, 400, JSON.stringify({ ok: false, error: '没有收到图片' }));
      const ct = req.headers['content-type'] || '';
      const ext = /png/.test(ct) ? '.png' : /webp/.test(ct) ? '.webp' : /bmp/.test(ct) ? '.bmp' : '.jpg';
      tmp = path.join(os.tmpdir(), `funnel_bridge_${Date.now()}_${crypto.randomBytes(4).toString('hex')}${ext}`);
      fs.writeFileSync(tmp, buf);
      const result = await ocr().recognize(tmp);
      return send(res, 200, JSON.stringify(result));
    } catch (e) {
      return send(res, 500, JSON.stringify({ ok: false, error: e.message || String(e), ms: Date.now() - t0 }));
    } finally { if (tmp) { try { fs.unlinkSync(tmp); } catch (_) {} } }
  }

  // 静态文件（网页版 index.html 及资源）
  let file = url === '/' ? '/index.html' : url;
  const rootDir = path.resolve(webDir);
  const rel = String(file).replace(/^[/\\]+/, '').split(/[/\\]+/).filter(seg => seg && seg !== '.' && seg !== '..').join(path.sep);
  const full = path.resolve(rootDir, rel);
  // 目录边界判断：C://app//funnel-web 不能放行 C://app//funnel-web-secret
  if (full !== rootDir && !full.startsWith(rootDir + path.sep)) return send(res, 403, 'forbidden', 'text/plain; charset=utf-8');
  fs.readFile(full, (err, data) => {
    if (err) return send(res, 404, '找不到文件：' + file, 'text/plain; charset=utf-8');
    res.writeHead(200, { 'Content-Type': MIME[path.extname(full).toLowerCase()] || 'application/octet-stream', 'Cache-Control': 'no-cache' });
    res.end(data);
  });
};

function start(preferredPort = 8791, options = {}) {
  if (options.dataDir) dataDirOpt = options.dataDir;
  if (Array.isArray(options.migrateFrom)) migrateDirs = options.migrateFrom.filter(Boolean);
  return new Promise((resolve) => {
    if (server && server.listening) return resolve(port);
    // 兜底捕获 async handler 的任何未处理异常，避免请求永远挂起
    server = http.createServer((req, res) => {
      Promise.resolve(handler(req, res)).catch(e => {
        try { send(res, 500, JSON.stringify({ ok: false, error: (e && e.message) || String(e) })); } catch (_) {}
      });
    });
    const tryPort = (p, attempt) => {
      server.once('error', err => {
        if (err.code === 'EADDRINUSE' && attempt < 10) { tryPort(p + 1, attempt + 1); return; }
        resolve(0);
      });
      server.listen(p, '127.0.0.1', () => { port = p; resolve(p); });
    };
    tryPort(preferredPort, 0);
  });
}
function stop() { if (server) { try { server.close(); } catch (_) {} server = null; } }
function getPort() { return port; }
function getUrl() { return port ? `http://127.0.0.1:${port}/index.html` : ''; }

module.exports = { start, stop, getPort, getUrl };
