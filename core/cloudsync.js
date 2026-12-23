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

function cleanEtag(h) {
  return String(h || '').replace(/^W\//, '').replace(/"/g, '').trim();
}

async function getText(url, headers) {
  const res = await request(url, headers);
  const chunks = [];
  for await (const c of res) chunks.push(c);
  return Buffer.concat(chunks).toString('utf8');
}

// 只取前 2 个字节探测远端版本：金山对象存储支持 Range，返回 206 + ETag + Content-Range 总大小，
// 不用每次把 18MB/35MB 全下下来就能知道云文档有没有变。
async function getRemoteInfo(url, headers) {
  const res = await request(url, Object.assign({}, headers, { Range: 'bytes=0-1' }), 8);
  const status = res.statusCode;
  const etag = cleanEtag(res.headers.etag);
  const cr = String(res.headers['content-range'] || '');
  const m = cr.match(/\/(\d+)\s*$/);
  let size = m ? Number(m[1]) : 0;
  if (!size && status === 200) size = Number(res.headers['content-length'] || 0) || 0;
  if (status === 200) {
    // 服务端忽略 Range 时不能把整包读进内存，直接断开；版本信息退回接口字段/大小
    res.on('error', () => {});
    res.destroy();
  } else {
    res.resume();
  }
  return { etag, size, status };
}

// 流式写临时文件（不再把整包 35MB 缓存在内存里），校验 zip 头
async function downloadFile(url, dest, headers) {
  const res = await request(url, headers, 8);
  const etag = cleanEtag(res.headers.etag);
  return await new Promise((resolve, reject) => {
    const out = fs.createWriteStream(dest);
    let size = 0;
    let head = Buffer.alloc(0);
    let failed = false;
    const fail = e => {
      if (failed) return;
      failed = true;
      try { out.destroy(); } catch (_) {}
      try { res.destroy(); } catch (_) {}
      reject(e);
    };
    res.on('data', c => {
      size += c.length;
      if (head.length < 4) head = Buffer.concat([head, c.slice(0, 4 - head.length)]);
    });
    res.on('error', fail);
    out.on('error', fail);
    out.on('finish', () => {
      if (failed) return;
      if (size < 4096 || head[0] !== 0x50 || head[1] !== 0x4b) return fail(new Error('下载内容不是有效的 xlsx'));
      resolve({ size, etag });
    });
    res.pipe(out);
  });
}

async function syncOne(src, destDir) {
  const referer = `https://www.kdocs.cn/l/${src.link}`;
  const headers = { Referer: referer };
  const api = `https://www.kdocs.cn/api/office/file/${src.link}/download`;
  const metaPath = path.join(destDir, 'cloud-meta.json');
  let meta = {};
  try { meta = JSON.parse(fs.readFileSync(metaPath, 'utf8')); } catch (_) {}
  if (!meta || typeof meta !== 'object') meta = {};
  if (!meta._checked || typeof meta._checked !== 'object') meta._checked = {};

  const json = JSON.parse(await getText(api, headers));
  const url = json.download_url || json.url;
  if (!url) throw new Error('接口没返回下载地址');

  let remote = null;
  try { remote = await getRemoteInfo(url, headers); } catch (_) { remote = null; }
  const now = new Date().toISOString();
  const dest = path.join(destDir, src.name);

  // 版本标识：优先用对象存储的 ETag + 总大小；接口的 fver/fize 现在固定返回 0，不能拿来当版本号。
  // 之前 stamp 写成 `${fver||''}/${fize||''}` = "/"，第一次同步后 meta 一直是 "/"，
  // 之后每次都比对 "/" === "/" → 直接跳过，云文档改了也永远不更新（缓存停留在昨天的原因）。
  let stamp = '';
  if (remote && remote.etag) stamp = `etag:${remote.etag}:${remote.size || 0}`;
  else if (Number(json.fver) > 0 && Number(json.fize) > 0) stamp = `ver:${json.fver}/${json.fize}`;

  const prev = String(meta[src.key] || '').trim();
  const prevValid = prev.startsWith('etag:') || prev.startsWith('ver:') || prev.startsWith('size:');
  if (stamp && prevValid && prev === stamp && fs.existsSync(dest)) {
    meta._checked[src.key] = now;
    fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2));
    const st = fs.statSync(dest);
    return { key: src.key, name: src.name, ok: true, skipped: true, size: st.size, mtime: st.mtime.toISOString(), checkedAt: now };
  }

  const tmp = dest + '.part';
  const got = await downloadFile(url, tmp, headers);
  fs.renameSync(tmp, dest);
  meta[src.key] = got.etag ? `etag:${got.etag}:${got.size}` : (stamp || `size:${got.size}`);
  meta._checked[src.key] = now;
  fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2));
  return { key: src.key, name: src.name, ok: true, size: got.size, mtime: now, checkedAt: now };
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
