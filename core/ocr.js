const Jimp = require('jimp');
const Tesseract = require('tesseract.js');
const path = require('path');
const os = require('os');
const fs = require('fs');

// 打包后语言包在 resources/tessdata，开发时在工程根目录 tessdata
const RES_TESS = path.join(process.resourcesPath || '', 'tessdata');
const TESS_DIR = fs.existsSync(RES_TESS) ? RES_TESS : path.join(__dirname, '..', 'tessdata');

const CJK = /[\u4e00-\u9fa5]/;
const ORG_RE = /^(LYD|PH|ZDD|GX|CT)$/i;
const ORG_LOOSE = /(LYD|PH|ZDD|GX|CT)/i;
const ORG_CN = [[/渌源达|禄源达/,'LYD'],[/派珩/,'PH'],[/冠兴/,'GX'],[/驰通/,'CT'],[/准点达/,'ZDD']];
function orgFromText(t) {
  for (const [re, key] of ORG_CN) if (re.test(t)) return key;
  const m = String(t).toUpperCase().match(ORG_LOOSE);
  return m ? m[0] : null;
}
// 常用城市（用于模糊纠错与“整行包含城市”兜底，保持精简避免把普通词误认成城市）
const CITY_CURATED = ('北京 上海 天津 重庆 石家庄 太原 晋中 南昌 九江 廊坊 成都 大连 深圳 济南 哈尔滨 长春 郑州 武汉 西安 合肥 南京 苏州 无锡 常州 徐州 青岛 烟台 潍坊 临沂 洛阳 长沙 福州 厦门 昆明 贵阳 南宁 广州 佛山 东莞 沈阳 唐山 保定 邯郸 沧州 衡水 邢台 秦皇岛 张家口 承德 德州 聊城 滨州 菏泽 淄博 威海 泰安 济宁 枣庄 日照 包头 呼和浩特 银川 西宁 兰州 乌鲁木齐 拉萨 海口 三亚 珠海 中山 惠州 江门 汕头 湛江 桂林 柳州 株洲 湘潭 岳阳 常德 襄阳 宜昌 芜湖 蚌埠 阜阳 安庆 盐城 扬州 镇江 泰州 南通 连云港 淮安 宿迁 湖州 嘉兴 绍兴 金华 台州 温州 丽水 衢州 舟山').split(' ');
// 精确匹配允许全国城市词典（莆田、秦皇岛等 OCR 常见小城市也能认出来）
const { CITIES: ALL_CITIES } = require('./citydict');
const CITY_SET = new Set(CITY_CURATED.concat(ALL_CITIES));
function isCityName(name) { return CITY_SET.has(name); }
const CITY_BAD = /业务|主体|城市|主管|合计|全部|月份|概览|留存|入职|邀约|到面|人数|数据|规模|效率|质量|截止|维度|统计|闪购|秒送|小象|超市|京东|淘宝|状态|备注|跑单|面单|业务线/;

let workerPromise = null;
function getWorker() {
  if (!workerPromise) {
    workerPromise = (async () => {
      const w = await Tesseract.createWorker('chi_sim+eng', 1, {
        langPath: TESS_DIR,
        cachePath: path.join(os.tmpdir(), 'hr-workbench-ocr-cache'),
        gzip: true,
      });
      await w.setParameters({ tessedit_pageseg_mode: '6', preserve_interword_spaces: '1' });
      return w;
    })();
  }
  return workerPromise;
}

async function enhance(file, targetWidth = 0) {
  const img = await Jimp.read(file);
  // 统一放大到原图的 2 倍（2400~3200 之间），太小认不出字母，太大反而慢且容易串行
  const tw = targetWidth || Math.max(2400, Math.min(3200, img.bitmap.width * 2));
  const scale = Math.max(1, Math.min(4.2, tw / img.bitmap.width));
  img.scale(scale).grayscale().contrast(0.28).normalize();
  return { buf: await img.getBufferAsync(Jimp.MIME_PNG), scale, width: img.bitmap.width, height: img.bitmap.height };
}

async function readOrgLabels(file, worker, mainScale) {
  try {
    const img = await Jimp.read(file);
    const W = img.bitmap.width, H = img.bitmap.height;
    const cropW = Math.max(60, Math.round(W * 0.18));
    const crop = img.clone().crop(0, 0, cropW, H);
    const s2 = Math.max(1, Math.min(4, 3600 / cropW));
    crop.scale(s2).grayscale().contrast(0.35).normalize();
    const buf = await crop.getBufferAsync(Jimp.MIME_PNG);
    const { data } = await worker.recognize(buf, {}, { text: true, tsv: true });
    const out = [];
    data.tsv.split('\n').map(r => r.split('\t')).forEach(c => {
      if (c[0] !== '5' || !c[11]) return;
      const t = c[11].trim().toUpperCase();
      const org = /^(LYD|PH|ZDD|GX|CT)$/.test(t) ? t : (t.match(/^(LYD|PH|ZDD|GX|CT)\b/) || [])[1];
      if (!org) return;
      const ySource = (+c[7] + +c[9] / 2) / s2;
      out.push({ org, y: ySource * mainScale });
    });
    out.sort((a, b) => a.y - b.y);
    return out;
  } catch (e) {
    return [];
  }
}

function wordsFromTsv(tsv) {
  return tsv.split('\n').map(r => r.split('\t'))
    .filter(c => c[0] === '5' && c[11] && c[11].trim())
    .map(c => ({ text: c[11].trim(), left: +c[6], top: +c[7], width: +c[8], height: +c[9], conf: +c[10] }))
    .map(w => ({ ...w, xc: w.left + w.width / 2, yc: w.top + w.height / 2 }));
}

function clusterRows(words) {
  const ws = words.filter(w => w.conf > 20).sort((a, b) => a.yc - b.yc || a.left - b.left);
  const hs = ws.map(w => w.height).sort((a, b) => a - b);
  const medH = hs[Math.floor(hs.length / 2)] || 40;
  const rows = [];
  for (const w of ws) {
    const cur = rows[rows.length - 1];
    if (cur && Math.abs(w.yc - cur.yc) <= medH * 0.55) {
      cur.words.push(w);
      cur.yc = (cur.yc * (cur.words.length - 1) + w.yc) / cur.words.length;
    } else rows.push({ yc: w.yc, words: [w] });
  }
  rows.forEach(r => r.words.sort((a, b) => a.left - b.left));
  return rows;
}

function lev(a, b) {
  const m = a.length, n = b.length;
  const dp = Array.from({ length: m + 1 }, (_, i) => [i, ...Array(n).fill(0)]);
  for (let j = 1; j <= n; j++) dp[0][j] = j;
  for (let i = 1; i <= m; i++) for (let j = 1; j <= n; j++) {
    dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  }
  return dp[m][n];
}
function fixCity(raw, flags) {
  let c = String(raw || '').replace(/^.*(京东|秒送|淘宝|闪购|小象|超市|城市|月份)/, '').trim();
  if (isCityName(c)) return c;
  // 末尾 2~3 字命中词库（如“广扬京”→“北京”）
  for (const len of [3, 2]) {
    if (c.length > len) {
      const tail = c.slice(-len);
      if (isCityName(tail)) { flags.push('城市名已修正'); return tail; }
      if (len === 2) {
        const near = CITY_CURATED.find(d => d.length === 2 && lev(tail, d) === 1);
        if (near) { flags.push('城市名已修正'); return near; }
      }
    }
  }
  let best = null, bd = 9;
  for (const cand of CITY_CURATED) {
    if (Math.abs(cand.length - c.length) > 1) continue;
    const d = lev(c, cand);
    if (d < bd) { bd = d; best = cand; }
  }
  if (best && bd <= 1) { flags.push('城市名已修正'); return best; }
  return c;
}

function kmeans1d(values, k) {
  if (!values.length) return [];
  const sorted = values.slice().sort((a, b) => a - b);
  const kk = Math.min(k, sorted.length);
  let centers = Array.from({ length: kk }, (_, i) => sorted[Math.floor((i + 0.5) * sorted.length / kk)]);
  for (let it = 0; it < 30; it++) {
    const buckets = Array.from({ length: kk }, () => []);
    for (const v of values) {
      let bi = 0, bd = Infinity;
      centers.forEach((c, i) => { const d = Math.abs(v - c); if (d < bd) { bd = d; bi = i; } });
      buckets[bi].push(v);
    }
    centers = buckets.map((b, i) => b.length ? b.reduce((x, y) => x + y, 0) / b.length : centers[i]);
  }
  return centers.slice().sort((a, b) => a - b);
}

function extract(tsvText, dbg, width, labels) {
  const words = wordsFromTsv(tsvText || '');
  if (!words.length) return { tables: [], warnings: ['图片里没读到文字，可能太模糊'] };
  const rows = clusterRows(words);

  // 把“孤立行”（只有 1~3 个词、没有数字，如单独识别出的 GX/PH 或表头碎片）
  // 并入最近的数据行，否则主体字母会丢失
  const isOrphan = r => {
    const t = r.words.map(w => w.text).join('');
    const hasNum = r.words.some(w => /^\d{1,4}$/.test(w.text));
    if (hasNum) return false;
    if (r.words.length > 3) return false;
    if (/月份|留存|业务线|主体|城市|邀约|到面|入职|合计/.test(t)) return false;
    return true;
  };
  const isData = r => r.words.filter(w => /^\d{1,4}$/.test(w.text)).length >= 2;
  for (const r of rows) {
    if (!isOrphan(r)) continue;
    let best = null, bd = 1e9;
    for (const d of rows) {
      if (d === r || !isData(d)) continue;
      const dy = Math.abs(d.yc - r.yc);
      if (dy < bd) { bd = dy; best = d; }
    }
    if (best && bd < 120) {
      best.words = best.words.concat(r.words.map(w => ({ ...w, merged: true })));
      best.words.sort((a, b) => a.left - b.left);
      r.dead = true;
    }
  }

  // 按标题行切表
  const sections = [];
  let cur = null;
  for (const row of rows) {
    if (row.dead) continue;
    const text = row.words.map(w => w.text).join('');
    if (/留存/.test(text) && /秒送|小象|闪购|主管/.test(text) && text.length < 42) {
      const biz = /小象/.test(text) ? '小象超市' : /闪购/.test(text) ? '淘宝闪购' : /主管/.test(text) ? '主管' : '京东秒送';
      cur = { biz, rows: [] };
      sections.push(cur);
      continue;
    }
    if (cur) cur.rows.push(row);
  }
  const dataSecs = sections.filter(s => s.biz !== '主管');
  if (!dataSecs.length) {
    return {
      tables: [],
      warnings: ['没找到“留存率”表头行，可能不是这张报表的截图；可把下方识别文本直接粘贴解析'],
      rawText: words.map(w => w.text).join(' ')
    };
  }

  const ints = [];
  const xLimit = (width || 2400) * 0.62;   // 只统计“人数列”所在的左半部分，百分比列不参与聚类
  dataSecs.forEach(s => s.rows.forEach(r => r.words.forEach(w => {
    if (/^\d{1,4}$/.test(w.text) && w.xc < xLimit) ints.push(w.xc);
  })));
  const centers = kmeans1d(ints, 4);
  const keys = ['invite', 'arrive', 'hire', 'offer'];
  if (centers.length < 4) return { tables: [], warnings: ['数值列不足 4 列，无法定位'], centers };

  const tables = [];
  for (const sec of dataSecs) {
    const out = { biz: sec.biz, rows: [] };
    let lastOrg = /小象/.test(sec.biz) ? 'CT' : /闪购/.test(sec.biz) ? 'GX' : 'LYD';
    const seenOrgs = new Set();
    let orgIndex = -1;
    // 本表 y 范围内识别到的主体标签（单独裁列识别，比整页准确得多）
    const ys = sec.rows.map(r => r.yc);
    const y0 = Math.min(...ys), y1 = Math.max(...ys);
    // 行高（取行间距中位数），用来判断「主体推断」可不可信
    const gaps = ys.slice().sort((a, b) => a - b).map((v, i, arr) => (i ? v - arr[i - 1] : 0)).filter(Boolean).sort((a, b) => a - b);
    const rowH = gaps.length ? gaps[Math.floor(gaps.length / 2)] : 28;
    const localLabels = (labels || []).filter(l => l.y > y0 - 80 && l.y < y1 + 80);
    for (const row of sec.rows) {
      const rowLabel = row.words.map(w => w.text).join('');
      if (/^(合计|总计|小计)/.test(rowLabel)) continue;   // 汇总行不进明细
      const nums = row.words.filter(w => /^\d{1,4}$/.test(w.text));
      if (nums.length < 3) continue;
      const put = {}, dist = {};
      for (const n of nums) {
        let bi = -1, bd = Infinity;
        centers.forEach((c, i) => { const d = Math.abs(n.xc - c); if (d < bd) { bd = d; bi = i; } });
        if (bd > 190) continue;
        if (dist[bi] == null || bd < dist[bi]) { dist[bi] = bd; put[keys[bi]] = +n.text; }
      }
      if (!('arrive' in put) || !('invite' in put)) {
        if (dbg) dbg.push({ y: Math.round(row.yc), reason: '缺到面/邀约列', keys: Object.keys(put).join(','), text: row.words.map(w => w.text).join('|').slice(0, 80) });
        continue;
      }

      // 城市：数值左侧最近的汉字串，单字向前合并
      const left = row.words.filter(w => w.xc < centers[0] - 30);
      let city = '';
      for (let i = left.length - 1; i >= 0; i--) {
        const t = left[i].text;
        if (!CJK.test(t)) continue;
        if (t.length >= 2) { if (!CITY_BAD.test(t)) city = t; break; }
        let s = t, j = i - 1;
        while (s.length < 3 && j >= 0) {
          const p = left[j].text;
          if (!CJK.test(p) || p.length !== 1) break;
          s = p + s; j--;
        }
        if (!CITY_BAD.test(s)) city = s;
        break;
      }
      const flags = [];
      if (!city) { city = '?'; flags.push('城市未识别'); }
      city = fixCity(city, flags);

      // 主体：整行找字母标记（含低置信度）
      const orgW = row.words.find(w => ORG_RE.test(w.text)) ||
        row.words.find(w => ORG_LOOSE.test(w.text) && w.text.length <= 5) ||
        row.words.find(w => /渌源达|禄源达|派珩|冠兴|驰通|准点达/.test(w.text));
      let org = orgW ? orgFromText(orgW.text) : null;
      if (!org && localLabels.length) {
        // 主体列常是合并单元格（一个标签管好几行），只能按「离本行最近的标签」推断。
        // 这种推断在块高不等时会串行（哈尔滨被判成准点达就是这么来的），
        // 所以：距离偏远或两个标签几乎一样近时，标「主体按位置推断」让人扫一眼。
        let best = null, bd = 1e9, second = 1e9;
        for (const l of localLabels) {
          const d = Math.abs(l.y - row.yc);
          if (d < bd) { second = bd; bd = d; best = l; }
          else if (d < second) second = d;
        }
        if (best) {
          org = best.org; seenOrgs.add(org);
          if (bd > rowH * 1.2 || (second - bd) < rowH * 0.6) flags.push('主体按位置推断');
        }
      }
      if (org) { lastOrg = org; seenOrgs.add(org); orgIndex = out.rows.length; }
      else {
        org = lastOrg;
        if (seenOrgs.size >= 2) flags.push('主体待确认');
      }

      const rec = {
        biz: sec.biz, org, city,
        invite: put.invite || 0, arrive: put.arrive || 0,
        hire: put.hire || 0, offer: put.offer || 0,
        confidence: Math.round(row.words.reduce((s, w) => s + w.conf, 0) / row.words.length)
      };
      if (rec.arrive > rec.invite) flags.push('到面>邀约');
      if (rec.hire > rec.arrive) flags.push('入职>到面');
      if (Object.keys(put).length < 4) flags.push('少一列');
      if (city.length < 2) flags.push('城市名不全');
      if (flags.length) rec.flags = flags;
      out.rows.push(rec);

    }
    // 同城同主体出现多行：不删，只标记，交给人工判断
    const seenKey = new Map();
    for (const r of out.rows) {
      const k = r.org + '|' + r.city;
      if (seenKey.has(k)) {
        r.flags = (r.flags || []).concat('同城同主体重复，请核对');
        const first = seenKey.get(k);
        first.flags = (first.flags || []).concat('同城同主体重复，请核对');
      } else seenKey.set(k, r);
    }

    // 只合并“四个数字完全一样”的重复行，避免把不同城市的真实行吞掉
    const seen = new Set();
    const kept = [];
    for (const r of out.rows) {
      const k = [r.org, r.city, r.invite, r.arrive, r.hire, r.offer].join('|');
      if (seen.has(k)) continue;
      seen.add(k);
      kept.push(r);
    }
    if (kept.length !== out.rows.length) {
      (out.warnings = out.warnings || []).push(`合并了 ${out.rows.length - kept.length} 行完全重复的识别`);
      out.rows = kept;
    }
    if (out.rows.length) tables.push(out);
  }
  return { tables, warnings: [], centers, dbg };
}

function toTsv(tables) {
  const lines = ['业务线\t主体\t城市\t邀约\t到面\t入职人数\t入职面单'];
  tables.forEach(t => t.rows.forEach(r => lines.push([r.biz, r.org, r.city, r.invite, r.arrive, r.hire, r.offer].join('\t'))));
  return lines.join('\n');
}

/* 解析粘贴的报表文本（TSV / 空格分隔 / 制表符），作为 OCR 识别的替代方案 */
function parseText(text) {
  const lines = String(text || '').split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  const rows = [];
  let lastBiz = '京东秒送', lastOrg = null;
  const skip = /^(业务线|主体|城市|邀约|到面|入职|面单|合计|总计)/;
  for (const line of lines) {
    // 合计/总计/小计是汇总行，不是城市数据，带多少数字都不能当记录收进来
    if (/^(合计|总计|小计)/.test(line)) continue;
    // 表头行跳过（含少量数字但主要是文字表头）
    if (skip.test(line) && (line.match(/\d/g) || []).length < 3) continue;
    const nums = (line.match(/\d{1,5}/g) || []).map(Number);
    if (nums.length < 3) continue;

    let biz = lastBiz;
    if (/小象/.test(line)) biz = '小象超市';
    else if (/闪购/.test(line)) biz = '淘宝闪购';
    else if (/秒送/.test(line)) biz = '京东秒送';
    lastBiz = biz;

    let org = orgFromText(line);
    if (org) lastOrg = org; else org = lastOrg;

    let city = '';
    const segs = line.match(/[\u4e00-\u9fa5]{2,6}/g) || [];
    for (const seg of segs) {
      if (CITY_BAD.test(seg)) continue;
      if (isCityName(seg)) { city = seg; break; }
      const c = fixCity(seg, []);
      if (isCityName(c)) { city = c; break; }
    }
    if (!city) {
      for (const d of CITY_CURATED) {
        if (line.includes(d)) { city = d; break; }
      }
    }
    if (!city) city = '?';

    const [invite, arrive, hire, offer] = nums;
    const rec = {
      biz, org: org || 'LYD', city,
      invite: invite || 0, arrive: arrive || 0, hire: hire || 0, offer: offer || 0,
      confidence: 100
    };
    if (rec.arrive > rec.invite) rec.flags = ['到面>邀约'];
    if (rec.hire > rec.arrive) rec.flags = (rec.flags || []).concat(['入职>到面']);
    rows.push(rec);
  }
  const tables = rows.length ? [{ biz: rows[0].biz, rows }] : [];
  return { ok: true, rows, tables, tsv: toTsv(tables), warnings: rows.length ? [] : ['没解析出有效数据行，请检查粘贴内容'] };
}

async function recognize(file) {
  const t0 = Date.now();
  const { buf, width, height, scale } = await enhance(file);
  const worker = await getWorker();
  const labels = await readOrgLabels(file, worker, scale);
  const { data } = await worker.recognize(buf, {}, { text: true, tsv: true });
  const dbg = [];
  const extracted = extract(data.tsv || '', dbg, width, labels);
  const rows = extracted.tables.reduce((n, t) => n + t.rows.length, 0);
  return {
    ok: true,
    ms: Date.now() - t0,
    image: { width, height, scale: +scale.toFixed(2) },
    rows,
    tables: extracted.tables,
    tsv: toTsv(extracted.tables),
    warnings: extracted.warnings || [],
    text: (data.text || '').slice(0, 4000),
    centers: extracted.centers ? extracted.centers.map(c => Math.round(c)) : [],
    dbg: dbg.slice(0, 12),
    labels: labels.map(l => ({ org: l.org, y: Math.round(l.y) }))
  };
}

async function terminate() {
  if (workerPromise) {
    try { const w = await workerPromise; await w.terminate(); } catch (_) {}
    workerPromise = null;
  }
}

module.exports = { recognize, extract, toTsv, parseText, terminate };
