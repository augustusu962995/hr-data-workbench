// 入职漏斗统计与快照对比
const fs = require('fs');
const path = require('path');

let DATA_DIR = path.join(__dirname, '..', 'data');
function setDataDir(dir) { DATA_DIR = dir; if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true }); }

function sum(rows, key) { return rows.reduce((s, r) => s + (Number(r[key]) || 0), 0); }

// 业务线改名：「京东闪购」实为淘宝体系的闪购，历史快照里存的是旧名，读出来统一纠正
const BIZ_ALIAS = { '京东闪购': '淘宝闪购', '闪购': '淘宝闪购' };
function fixBizRows(rows) {
  return (Array.isArray(rows) ? rows : []).map(r => {
    const b = r && BIZ_ALIAS[String(r.biz || '').trim()];
    return b ? Object.assign({}, r, { biz: b }) : r;
  });
}

function analyze(rows) {
  const list = Array.isArray(rows) ? rows : [];
  const invite = sum(list, 'invite'), arrive = sum(list, 'arrive'), hire = sum(list, 'hire'), offer = sum(list, 'offer');
  const rate = (a, b) => b > 0 ? a / b : 0;
  return {
    rows: list.length,
    invite, arrive, hire, offer,
    arriveRate: rate(arrive, invite),
    hireRate: rate(hire, arrive),
    offerRate: rate(offer, arrive),
    offerPerHire: rate(offer, hire)
  };
}

function groupBy(rows, dim) {
  const map = new Map();
  for (const r of rows || []) {
    const key = String(r[dim] || '未知');
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(r);
  }
  return map;
}

function compare(rowsA, rowsB, dim) {
  const magA = groupBy(rowsA, dim), magB = groupBy(rowsB, dim);
  const keys = [...new Set([...magA.keys(), ...magB.keys()])].sort();
  const items = keys.map(key => {
    const a = analyze(magA.get(key) || []), b = analyze(magB.get(key) || []);
    return {
      key,
      arriveA: a.arrive, arriveB: b.arrive,
      hireA: a.hire, hireB: b.hire,
      rateA: a.hireRate, rateB: b.hireRate,
      diffPP: (a.hireRate - b.hireRate) * 100,
      diffHire: a.hire - b.hire
    };
  });
  const totalA = analyze(rowsA), totalB = analyze(rowsB);
  return {
    ok: true,
    dimension: dim,
    totalA, totalB,
    diffPP: (totalA.hireRate - totalB.hireRate) * 100,
    items
  };
}

function listSnapshots() {
  if (!fs.existsSync(DATA_DIR)) return [];
  return fs.readdirSync(DATA_DIR).filter(f => f.endsWith('.json')).map(f => {
    try {
      const j = JSON.parse(fs.readFileSync(path.join(DATA_DIR, f), 'utf8'));
      return { date: j.date, label: j.label || '', savedAt: j.savedAt || '', rows: (j.rows || []).length };
    } catch (e) { return null; }
  }).filter(Boolean).sort((a, b) => a.date < b.date ? -1 : 1);
}

function loadSnapshot(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('日期格式不合法');
  const f = path.join(DATA_DIR, date + '.json');
  if (!fs.existsSync(f)) throw new Error('没有这一期快照：' + date);
  const j = JSON.parse(fs.readFileSync(f, 'utf8'));
  j.rows = fixBizRows(j.rows);
  return j;
}

function saveSnapshot(date, label, rows) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date || '')) throw new Error('日期格式应为 YYYY-MM-DD');
  if (!Array.isArray(rows) || !rows.length) throw new Error('没有数据可存');
  if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
  const payload = { date, label: label || '', savedAt: new Date().toISOString(), rows: fixBizRows(rows) };
  fs.writeFileSync(path.join(DATA_DIR, date + '.json'), JSON.stringify(payload, null, 1), 'utf8');
  return { ok: true, date, rows: rows.length };
}

function deleteSnapshot(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('日期不合法');
  const f = path.join(DATA_DIR, date + '.json');
  if (!fs.existsSync(f)) throw new Error('没有这一期');
  fs.unlinkSync(f);
  return { ok: true, date };
}

module.exports = { analyze, compare, listSnapshots, loadSnapshot, saveSnapshot, deleteSnapshot, setDataDir, fixBizRows };
