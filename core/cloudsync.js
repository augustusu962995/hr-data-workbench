// 金山文档公开分享链接：直接下载原始 xlsx，不依赖 WorkBuddy 自动化
'use strict';
const fs = require('fs');
const path = require('path');
const https = require('https');
const { URL } = require('url');

const UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0 Safari/537.36';
const SOURCES = [
  { key: 'xx', link: 'cdZxh6veW4M3', name: '云文档-站点信息表.xlsx' },
  { key: 'dd', link: 'cuLrZdlZuYqc', name: '云文档-DD站点信息表.xlsx' }
];
const FALLBACK_DIR = 'D:/workbuddyy/2026-11-30-14-43-19/project/cache';

function request(url, headers, redirects) {
  redirects = redirects == null ? 5 : redirects;
  return new Promise((resolve, reject) => {
    const u = new URL(url);
    const req = https.get(u, {
      headers: Object.assign({ 'User-Agent': UA, 'Accept': '*/*' }, headers || {}),
      timeout: 30000
    }, res => {
      if ([301, 302, 303, 307, 308].includes(res.statusCode) && res.headers.location) {
        res.resume();
        if (redirects <= 0) return reject(new Error('重定向过多'));
        return request(new URL(res.headers.location, u).href, headers, redirects - 1).then(resolve, reject);
      }
      if (res.statusCode < 200 || res.statusCode >= 300) {
        res.resume();
        return reject(new Error(`HTTP ${res.statusCode}`));
      }
      resolve(res);
    });
    req.on('timeout', () => req.destroy(new Error('请求超时')));
    req.on('error', reject);
  });
}

async function getText(url, headers) {
  const res = await request(url, headers);
  const chunks = [];
  for await (const c of res) chunks.push(c);
  return Buffer.concat(chunks).toString('utf8');
}

async function downloadFile(url, dest, headers) {
  const res = await request(url, headers, 8);
  const chunks = [];
  for await (const c of res) chunks.push(c);
  const buf = Buffer.concat(chunks);
  if (buf.length < 4096 || buf[0] !== 0x50 || buf[1] !== 0x4b) throw new Error('下载内容不是有效的 xlsx');
  fs.writeFileSync(dest, buf);
  return buf.length;
}

async function syncOne(src, destDir) {
  const referer = `https://www.kdocs.cn/l/${src.link}`;
  const headers = { Referer: referer };
  const api = `https://www.kdocs.cn/api/office/file/${src.link}/download`;
  const metaPath = path.join(destDir, 'cloud-meta.json');
  let meta = {};
  try { meta = JSON.parse(fs.readFileSync(metaPath, 'utf8')); } catch (_) {}
  const json = JSON.parse(await getText(api, headers));
  const url = json.download_url || json.url;
  if (!url) throw new Error('接口没返回下载地址');
  const stamp = `${json.fver || ''}/${json.fize || ''}`;
  const dest = path.join(destDir, src.name);
  if (meta[src.key] === stamp && fs.existsSync(dest)) {
    return { key: src.key, name: src.name, ok: true, skipped: true, size: fs.statSync(dest).size };
  }
  const tmp = dest + '.part';
  const size = await downloadFile(url, tmp, headers);
  fs.renameSync(tmp, dest);
  meta[src.key] = stamp;
  fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2));
  return { key: src.key, name: src.name, ok: true, size, mtime: new Date().toISOString() };
}

async function syncAll(destDir) {
  fs.mkdirSync(destDir, { recursive: true });
  const out = [];
  for (const src of SOURCES) {
    try {
      out.push(await syncOne(src, destDir));
    } catch (e) {
      // 断网 / 接口变了：退回本地已有副本，不覆盖
      const dest = path.join(destDir, src.name);
      const old = path.join(FALLBACK_DIR, src.name);
      if (!fs.existsSync(dest) && fs.existsSync(old)) {
        try { fs.copyFileSync(old, dest); } catch (_) {}
      }
      out.push({ key: src.key, name: src.name, ok: false, error: e.message, hasCache: fs.existsSync(dest) });
    }
  }
  return { ok: true, results: out };
}

module.exports = { syncAll, SOURCES };
