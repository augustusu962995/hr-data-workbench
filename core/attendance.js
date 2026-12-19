// 考勤差异核对引擎
// A 表：考勤机导出的月报；B 表：人工统计表。输出按「姓名 + 日期」对齐的四类差异。
const ExcelJS = require('exceljs');
const { loadWorkbook } = require('./excelload');

const CN_DATE = /(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})/;

function pad2(n) { return String(n).padStart(2, '0'); }

function cellText(cell) {
  if (!cell) return '';
  const v = cell.value;
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'object') {
    if (Array.isArray(v) && v.length) return v.map(x => x.text || '').join('');
    if (v.text !== undefined) return String(v.text);
    if (v.result !== undefined) return String(v.result);
    if (v.richText) return v.richText.map(x => x.text).join('');
    return '';
  }
  return String(v).trim();
}

function normalizeName(s) {
  return String(s || '')
    .replace(/[（(]已离职[）)]/g, '')
    .replace(/[\s\u3000]/g, '')
    .replace(/[（(]新[）)]/g, '')
    .trim();
}

function excelSerialToDay(v) {
  if (v instanceof Date) return v.getDate();
  if (typeof v !== 'number') return null;
  if (v > 40000 && v < 60000) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
    return d.getUTCDate();
  }
  if (v >= 1 && v <= 31 && Number.isInteger(v)) return v;
  return null;
}

/* 从一个单元格值解析出「日号 + 月份」，兼容：
 *  - Date（ExcelJS 按 UTC 零点给值；转换自 .xls 的按本地零点）
 *  - 文本日期 2026-11-01 / 2026/11/1 / 2026年11月1日
 *  - Excel 日期序列号 45292
 */
function dayInfoFromValue(v) {
  if (v === null || v === undefined) return null;
  if (v instanceof Date) {
    const utcMidnight = v.getUTCHours() === 0 && v.getUTCMinutes() === 0;
    const day = utcMidnight ? v.getUTCDate() : v.getDate();
    const month = utcMidnight ? v.getUTCMonth() + 1 : v.getMonth() + 1;
    if (day >= 1 && day <= 31) return { day, month };
    return null;
  }
  if (typeof v === 'object') {
    if (v.result !== undefined) return dayInfoFromValue(v.result);
    return null;
  }
  if (typeof v === 'number') {
    if (v > 40000 && v < 60000) {
      const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
      return { day: d.getUTCDate(), month: d.getUTCMonth() + 1, serial: Math.floor(v) };
    }
    return null;
  }
  const s = String(v).trim();
  const m = s.match(/^(\d{4})\s*[-/年.]\s*(\d{1,2})\s*[-/月.]\s*(\d{1,2})/);
  if (m) {
    const day = +m[3], month = +m[2];
    if (day >= 1 && day <= 31 && month >= 1 && month <= 12) return { day, month };
  }
  return null;
}

function findCol(ws, keyword, maxRow = 12) {
  const limit = Math.min(ws.rowCount, maxRow);
  for (let r = 1; r <= limit; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= row.cellCount; c++) {
      const t = cellText(row.getCell(c)).replace(/[\s\u3000]/g, '');
      if (t && t === keyword) return { row: r, col: c };
    }
  }
  // 退路：表头写成「员工姓名」「姓名/工号」等
  for (let r = 1; r <= limit; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= row.cellCount; c++) {
      const t = cellText(row.getCell(c)).replace(/[\s\u3000]/g, '');
      if (t && t.length <= 8 && t.includes(keyword)) return { row: r, col: c };
    }
  }
  return null;
}

function parseMachineCell(raw) {
  const s = String(raw || '').replace(/\s+/g, ' ').trim();
  if (!s) return { kind: 'empty', raw: s };
  const out = { kind: 'other', raw: s, late: 0, early: 0, absent: 0, missing: 0, leaveHours: 0, leaveType: '' };
  let m;
  if ((m = s.match(/迟到\s*(\d+)\s*分钟/))) out.late = +m[1];
  if ((m = s.match(/早退\s*(\d+)\s*分钟/))) out.early = +m[1];
  if ((m = s.match(/旷工\s*([\d.]+)\s*分钟/))) out.absent = +m[1] / 60;
  else if (/旷工/.test(s)) out.absent = 8.5;
  if ((m = s.match(/缺卡\s*(\d+)\s*次/))) out.missing = +m[1];
  else if (/缺卡/.test(s)) out.missing = 1;
  if ((m = s.match(/(事假|病假|年假|调休假|婚假|产假|陪产假|其他假)\s*([\d.]+)\s*小时/))) {
    out.leaveType = m[1]; out.leaveHours = +m[2];
  } else if (/请假/.test(s)) {
    out.leaveType = '请假';
    const h = s.match(/([\d.]+)\s*小时/);
    out.leaveHours = h ? +h[1] : 8;
  }
  if (/正常（休息）|正常\(休息\)/.test(s)) out.kind = 'rest';
  else if (/正常（请假）|正常\(请假\)/.test(s) || out.leaveHours) out.kind = 'leave';
  else if (/正常/.test(s)) out.kind = 'normal';
  else if (out.absent) out.kind = 'absent';
  else if (out.missing) out.kind = 'missing';
  return out;
}

function parseManualMark(raw) {
  const s = String(raw || '').replace(/\s+/g, '').trim();
  if (!s) return { kind: 'empty', raw: s };
  if (s === '√' || s === '对' || s === '正常') return { kind: 'normal', raw: s };
  if (/休/.test(s)) return { kind: 'rest', raw: s };
  if (/半/.test(s)) return { kind: 'half', raw: s, leaveHours: 4 };
  if (/假/.test(s)) return { kind: 'leave', raw: s, leaveHours: 8 };
  if (/离职/.test(s)) return { kind: 'resigned', raw: s };
  return { kind: 'other', raw: s };
}

async function parseMachine(file) {
  const wb = await loadWorkbook(file);
  const candidates = [];
  const rejected = [];
  for (const ws of wb.worksheets) {
    const nameHit = findCol(ws, '姓名');
    if (!nameHit) { rejected.push(`${ws.name}：无「姓名」表头`); continue; }
    // 在表头区寻找日期列：优先识别 "10-01" 形式，其次识别日期序列号行
    let dateCols = null;
    for (let r = 1; r <= Math.min(ws.rowCount, 8); r++) {
      const row = ws.getRow(r);
      const found = {};
      for (let c = 1; c <= row.cellCount; c++) {
        const t = cellText(row.getCell(c));
        let day = null;
        const m = t.match(/^(\d{1,2})[-/](\d{1,2})$/);
        if (m && +m[1] <= 12 && +m[2] >= 1 && +m[2] <= 31) day = +m[2];
        if (!day) {
          const info = dayInfoFromValue(row.getCell(c).value);
          if (info) day = info.day;
        }
        if (!day) {
          // 考勤机表头形如 "1\n星期四"：取首行数字作为日号
          const firstLine = t.split(/[\r\n]/)[0].trim();
          const m2 = firstLine.match(/^(\d{1,2})$/);
          if (m2 && +m2[1] >= 1 && +m2[1] <= 31) day = +m2[1];
        }
        if (day && !found[day]) found[day] = c;
      }
      if (Object.keys(found).length >= 20) { dateCols = found; break; }
    }
    if (!dateCols) { rejected.push(`${ws.name}：找到「姓名」但未识别出日期列（需 ≥20 个日期列）`); continue; }
    const records = [];
    for (let r = nameHit.row + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const name = normalizeName(cellText(row.getCell(nameHit.col)));
      if (!name || name === '姓名' || /合计|总计|小计/.test(name)) continue;
      const days = {};
      for (const [day, col] of Object.entries(dateCols)) {
        const raw = cellText(row.getCell(col));
        days[day] = parseMachineCell(raw);
      }
      records.push({
        name,
        fileRow: r,
        account: cellText(row.getCell(nameHit.col + 1)),
        rule: cellText(row.getCell(nameHit.col + 2)),
        days
      });
    }
    candidates.push({ sheet: ws.name, records, dateCols });
  }
  if (!candidates.length) {
    const detail = rejected.length ? `（${rejected.slice(0, 4).join('；')}）` : '';
    throw new Error('未找到考勤机表：需要含「姓名」表头和至少 20 个日期列' + detail);
  }
  candidates.sort((a, b) => b.records.length - a.records.length);
  return candidates[0];
}

async function parseManual(file, month) {
  const wb = await loadWorkbook(file);
  const candidates = [];
  const rejected = [];
  for (const ws of wb.worksheets) {
    const nameHit = findCol(ws, '姓名', 8);
    if (!nameHit) { rejected.push(`${ws.name}：无「姓名」表头`); continue; }
    // 日期列：优先找完整日期行（最准确），否则找 1-31 数字行
    let dateCols = null, sourceRow = 0, serialMonth = null;
    const scanLimit = Math.min(ws.rowCount, nameHit.row + 2);
    for (let r = 1; r <= scanLimit && !dateCols; r++) {
      const row = ws.getRow(r);
      const found = {};
      let serialCount = 0, mth = null;
      for (let c = 1; c <= row.cellCount; c++) {
        const raw = row.getCell(c).value;
        const info = dayInfoFromValue(raw);
        if (!info) continue;
        if (!found[info.day]) found[info.day] = c;
        serialCount++;
        if (!mth) mth = info.month;
      }
      if (serialCount >= 20 && Object.keys(found).length >= 20) {
        dateCols = found; sourceRow = r; serialMonth = mth;
      }
    }
    // 退路：普通 1-31 日号行
    for (let r = 1; r <= scanLimit && !dateCols; r++) {
      const row = ws.getRow(r);
      const found = {};
      for (let c = 1; c <= row.cellCount; c++) {
        const t = cellText(row.getCell(c));
        if (/^\d{1,2}$/.test(t) && +t >= 1 && +t <= 31 && !found[+t]) found[+t] = c;
      }
      if (Object.keys(found).length >= 20) { dateCols = found; sourceRow = r; }
    }
    if (!dateCols) { rejected.push(`${ws.name}：找到「姓名」但未识别出日期列`); continue; }
    // 迟到汇总列（B 表通常整列为空）
    const lateHit = findCol(ws, '迟到', 8);
    const records = [];
    for (let r = nameHit.row + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const name = normalizeName(cellText(row.getCell(nameHit.col)));
      if (!name || name === '姓名' || /合计|总计|小计/.test(name)) continue;
      const days = {};
      for (const [day, col] of Object.entries(dateCols)) {
        days[day] = parseManualMark(cellText(row.getCell(col)));
      }
      records.push({
        name,
        fileRow: r,
        lateSummary: lateHit ? cellText(row.getCell(lateHit.col)) : '',
        days
      });
    }
    candidates.push({ sheet: ws.name, records, dateCols, sourceRow, serialMonth });
  }
  if (!candidates.length) {
    const detail = rejected.length ? `（${rejected.slice(0, 4).join('；')}）` : '';
    throw new Error('未找到人工统计表：需要含「姓名」表头和日期列（日期号或日期序列号）' + detail);
  }
  const bySize = (a, b) => b.records.length - a.records.length;
  const m = Number(month);
  if (m >= 1 && m <= 12) {
    // 按数字边界匹配月份：sheet「12月」不能因为包含子串「2月」被当成 2 月，sheet「11月」同理
    const monthRe = new RegExp(`(?:^|[^0-9])0?${m}月`);
    const byName = candidates.find(c => monthRe.test(c.sheet.replace(/\s/g, '')));
    if (byName) return byName;
    const bySerial = candidates.filter(c => c.serialMonth === m).sort(bySize)[0];
    if (bySerial) return bySerial;
  }
  return candidates.sort(bySize)[0];
}

function indexRecords(records) {
  const map = new Map();
  for (const rec of records) {
    if (!map.has(rec.name)) map.set(rec.name, []);
    map.get(rec.name).push(rec);
  }
  return map;
}

/* 姓名归一：只保留汉字，用于「E吴春玲 / 吴春玲」「宋玉欣␣」这类写法差异的兜底匹配 */
function looseName(s) {
  return String(s || '').replace(/[^\u4e00-\u9fff]/g, '');
}

// 按「汉字姓名」分组，组内保留两表各自的原始写法
function groupRecords(map) {
  const idx = new Map();
  for (const [name, list] of map) {
    const key = looseName(name) || name;
    if (!idx.has(key)) idx.set(key, { names: [], list: [] });
    const g = idx.get(key);
    if (!g.names.includes(name)) g.names.push(name);
    g.list.push(...list);
  }
  return idx;
}

// 同名多账号时，优先选旷工天数较少的账号（更接近人工统计口径）
function pickDuplicate(list) {
  if (!list || list.length <= 1) return { rec: list && list[0], note: '' };
  const scored = list.map(r => {
    let absent = 0, normal = 0;
    for (const d of Object.values(r.days)) {
      if (d.kind === 'absent') absent++;
      if (d.kind === 'normal') normal++;
    }
    return { r, score: normal - absent * 2 };
  }).sort((a, b) => b.score - a.score);
  return { rec: scored[0].r, note: `同名 ${list.length} 个账号，默认取第 ${scored[0].r.fileRow} 行（可在界面中切换）` };
}

/* 从文件名 / 表内容自动识别统计周期（年月）
 * 返回 { year, month, source } —— 优先考勤机文件名（形如 20261101-20261130），
 * 其次人工表文件名（2026年11月），再退到人工表 sheet 名（11月）。
 */
function detectPeriod(fileA, fileB, manualWorkbook) {
  const nameA = String(fileA || '').split(/[\\/]/).pop();
  const nameB = String(fileB || '').split(/[\\/]/).pop();
  const found = [];
  // 考勤机：20261101-20261130 / 2026-11-01 / 2026年11月
  let m = nameA.match(/(20\d{2})[-年]?0?(\d{1,2})[-月]?\d{1,2}\s*[-~至]\s*(?:20\d{2}[-年]?)?0?(\d{1,2})/);
  if (m) found.push({ year: +m[1], month: +m[2], source: '考勤机文件名' });
  else {
    m = nameA.match(/(20\d{2})[-年]?0?(\d{1,2})/);
    if (m) found.push({ year: +m[1], month: +m[2], source: '考勤机文件名' });
  }
  // 人工表文件名：2026年11月 / 2026-11 / 202611
  m = nameB.match(/(20\d{2})\s*年\s*0?(\d{1,2})\s*月/);
  if (m) found.push({ year: +m[1], month: +m[2], source: '人工表文件名' });
  else {
    m = nameB.match(/(20\d{2})[-_]?0?(\d{1,2})(?=[-_\s.]|$)/);
    if (m) found.push({ year: +m[1], month: +m[2], source: '人工表文件名' });
  }
  // 人工表 sheet 名（11月）——需要调用方传入已加载的 workbook
  if (manualWorkbook && manualWorkbook.worksheets) {
    const s = manualWorkbook.worksheets.map(w => w.name).join(' ');
    m = s.match(/(?:^|\s)0?(\d{1,2})月/);
    if (m) found.push({ month: +m[1], year: found[0] ? found[0].year : null, source: '人工表工作表' });
  }
  if (!found.length) return null;
  const primary = found[0];
  // 年份：取第一个识别到的年份；没有则从其它来源补
  const year = primary.year || found.find(f => f.year)?.year || new Date().getFullYear();
  return { year, month: primary.month, source: primary.source, all: found };
}

function compare(machine, manual, options = {}) {
  const overrides = options.duplicateOverrides || {};
  const gA = groupRecords(indexRecords(machine.records));
  const gB = groupRecords(indexRecords(manual.records));
  const names = [...new Set([...gA.keys(), ...gB.keys()])].sort();
  const diffs = [];
  const notes = [];
  const dupInfo = [];
  const allDays = [...new Set([...Object.keys(machine.dateCols), ...Object.keys(manual.dateCols)])]
    .map(Number).sort((a, b) => a - b);

  for (const key of names) {
    const a = gA.get(key);
    const b = gB.get(key);
    const name = (a && a.names[0]) || (b && b.names[0]) || key;
    const listA = (a && a.list) || [];
    let recA;
    if (overrides[name] != null) {
      recA = listA.find(r => r.fileRow === Number(overrides[name])) || listA[0];
    } else {
      const picked = pickDuplicate(listA);
      recA = picked.rec;
      if (picked.note) dupInfo.push({ name, rows: listA.map(r => r.fileRow), chosen: recA && recA.fileRow });
    }
    const recB = b && b.list[0];
    // 两表姓名写法不同（E吴春玲 / 吴春玲、尾部空格等）时提示一句，避免看着像串了人
    if (a && b) {
      const wa = a.names.filter(n => !b.names.includes(n));
      if (wa.length) notes.push(`${name}：两表姓名写法不同（考勤机「${wa.join('/')}」，人工表「${b.names.join('/')}」），已按姓名汉字匹配`);
    }
    if (!recA) { notes.push(`${name}：考勤机表中未找到，无法比对`); continue; }
    if (!recB) { notes.push(`${name}：人工统计表中未找到，无法比对`); continue; }

    for (const day of allDays) {
      const a = recA.days[day] || { kind: 'empty', raw: '' };
      const b = recB.days[day] || { kind: 'empty', raw: '' };
      const date = `${options.year || 2026}-${String(options.month || 10).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      // 记录人工表单元格位置，供「标注版人工表」导出时定位（行号 + 日号对应列）
      const manualRow = recB ? recB.fileRow : null;
      const manualCol = manual.dateCols ? (manual.dateCols[day] || null) : null;
      const push = (type, aValue, bValue, note) => diffs.push({
        name, date, day, type, aValue, bValue, note: note || '',
        manualRow, manualCol, manualSheet: manual.sheet
      });

      // 迟到
      if (a.late > 0) {
        const bLate = Number(String(recB.lateSummary || '').replace(/[^\d.]/g, '')) || 0;
        if (!b || b.kind !== 'late') push('迟到', `迟到${a.late}分钟`, b.raw || '未记录', bLate > 0 ? '人工表有月度迟到汇总但当日无标记' : '人工表当日无迟到记录');
      }
      // 早退
      if (a.early > 0 && !/早退/.test(b.raw || '')) push('早退', `早退${a.early}分钟`, b.raw || '未记录', '人工表无早退标记');
      // 未打卡
      if ((a.absent > 0 || a.missing > 0) && (b.kind === 'normal' || b.kind === 'empty')) {
        const av = a.absent > 0 ? `旷工${a.absent}小时` : `缺卡${a.missing}次`;
        push('未打卡', av, b.raw || '空白', b.kind === 'normal' ? '考勤机记未打卡，人工记正常出勤' : '');
      }
      // 请假
      const aLeave = a.leaveHours > 0 || a.kind === 'leave';
      const bLeave = b.kind === 'leave' || b.kind === 'half';
      if (aLeave && !bLeave) push('请假', a.leaveType ? `${a.leaveType}${a.leaveHours}小时` : '请假', b.raw || '未记录', '一方请假一方正常');
      else if (!aLeave && bLeave) push('请假', a.raw || (a.kind === 'absent' ? '旷工' : '正常'), b.raw, '人工记请假，考勤机无请假记录');
      else if (aLeave && bLeave && a.leaveType && b.kind === 'half') push('请假', `${a.leaveType}${a.leaveHours}小时`, '半天', '假别/时长口径不同');
      // 假期口径提示（不计入差异）
      if (a.absent > 0 && b.kind === 'rest') notes.push(`${name} ${date}：考勤机记旷工，人工记休息（可能为节假日）`);
    }
  }

  const summary = { 迟到: 0, 早退: 0, 未打卡: 0, 请假: 0 };
  diffs.forEach(d => { summary[d.type] = (summary[d.type] || 0) + 1; });
  return {
    ok: true,
    machine: { sheet: machine.sheet, people: machine.records.length, days: Object.keys(machine.dateCols).length },
    manual: { sheet: manual.sheet, people: manual.records.length, days: Object.keys(manual.dateCols).length },
    matchedPeople: names.length,
    total: diffs.length,
    summary,
    diffs,
    duplicateInfo: dupInfo,
    notes: notes.slice(0, 200)
  };
}

/* 导出标注版人工表：在原始人工表的差异单元格上标红 + 插入批注，其余内容原样保留 */
async function exportAnnotatedManual(result, manualFile, outputPath) {
  const wb = await loadWorkbook(manualFile);
  const sheetName = (result.manual && result.manual.sheet) || (result.diffs[0] && result.diffs[0].manualSheet);
  const ws = wb.getWorksheet(sheetName) || wb.worksheets[0];
  if (!ws) throw new Error('人工表中找不到工作表：' + (sheetName || '未知'));

  // 按单元格聚合差异（同一格可能有多条）
  const byCell = new Map();
  for (const d of result.diffs || []) {
    if (!d.manualRow || !d.manualCol) continue;
    const key = `${d.manualRow}:${d.manualCol}`;
    if (!byCell.has(key)) byCell.set(key, []);
    byCell.get(key).push(d);
  }

  const RED_ARGB = 'FFFFCDD2'; // 浅红底
  // 原表若本来就用过这个底色，先记下基数，写出后用于自检
  let baseRed = 0;
  for (const s of wb.worksheets) {
    s.eachRow({ includeEmpty: true }, row => row.eachCell({ includeEmpty: true }, c => {
      if (c.fill && c.fill.fgColor && String(c.fill.fgColor.argb || '').toUpperCase() === RED_ARGB) baseRed++;
    }));
  }

  let marked = 0, skipped = 0;
  for (const [key, diffs] of byCell.entries()) {
    const [row, col] = key.split(':').map(Number);
    const cell = ws.getCell(row, col);
    // 关键：exceljs 在多个单元格间共享同一个 style 对象，直接改 fill/font 会污染所有共享样式的格子
    // （表现为整张表连空单元格都被刷红），所以必须先克隆本格样式再改
    cell.style = Object.assign({}, cell.style);
    // 批注：写明每条差异的类型、考勤机值、人工值、说明
    const lines = diffs.map(d => {
      const parts = [`【${d.type}】${d.date}`];
      parts.push(`考勤机：${d.aValue || '—'}`);
      parts.push(`人工表：${d.bValue || '—'}`);
      if (d.note) parts.push(`说明：${d.note}`);
      return parts.join('\n');
    });
    const header = `核对差异 ${diffs.length} 条（请核对此格）\n` + '─'.repeat(20) + '\n';
    const noteText = header + lines.join('\n\n' + '─'.repeat(20) + '\n');
    try {
      cell.note = { texts: [{ text: noteText }] };
    } catch (_) {
      // 极老版本 exceljs 可能不支持 note，退化为写进单元格批注属性
      cell.note = noteText;
    }
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED_ARGB } };
    cell.font = Object.assign({}, cell.font || {}, { color: { argb: 'FFC5221F' }, bold: true });
    marked++;
  }
  skipped = (result.diffs || []).length - [...byCell.values()].reduce((s, arr) => s + arr.length, 0);

  // 加一个说明 sheet，列出全部差异（方便筛选查看）
  const list = wb.addWorksheet('差异清单');
  list.columns = [
    { header: '姓名', width: 14 }, { header: '日期', width: 14 }, { header: '类型', width: 12 },
    { header: '考勤机值', width: 26 }, { header: '人工统计值', width: 22 }, { header: '说明', width: 42 },
    { header: '定位', width: 16 }
  ];
  list.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  list.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A73E8' } };
  (result.diffs || []).forEach(d => {
    const r = list.addRow([d.name, d.date, d.type, d.aValue, d.bValue, d.note,
      d.manualRow && d.manualCol ? `${sheetName}!第${d.manualRow}行第${d.manualCol}列` : '—']);
    r.getCell(3).font = { color: { argb: 'FFC5221F' }, bold: true };
  });
  list.views = [{ state: 'frozen', ySplit: 1 }];

  await wb.xlsx.writeFile(outputPath);

  // 写后自检：确认只有差异格被着色，避免“满屏红”再次发生
  let redAfter = 0;
  try {
    const chk = new ExcelJS.Workbook();
    await chk.xlsx.readFile(outputPath);
    for (const s of chk.worksheets) {
      s.eachRow({ includeEmpty: true }, row => row.eachCell({ includeEmpty: true }, c => {
        if (c.fill && c.fill.fgColor && String(c.fill.fgColor.argb || '').toUpperCase() === RED_ARGB) redAfter++;
      }));
    }
  } catch (_) { /* 自检失败不影响导出 */ }
  const markedOk = !redAfter || (redAfter - baseRed) === marked;

  return { ok: true, path: outputPath, marked, skipped, sheet: sheetName, markedOk };
}

async function exportReport(result, outputPath) {
  const wb = new ExcelJS.Workbook();
  wb.creator = '人事数据核对工作台';
  const ws = wb.addWorksheet('差异明细');
  ws.columns = [
    { header: '序号', key: 'i', width: 8 },
    { header: '姓名', key: 'name', width: 14 },
    { header: '日期', key: 'date', width: 14 },
    { header: '差异类型', key: 'type', width: 12 },
    { header: '考勤机值', key: 'aValue', width: 26 },
    { header: '人工统计值', key: 'bValue', width: 20 },
    { header: '说明', key: 'note', width: 42 }
  ];
  ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A73E8' } };
  result.diffs.forEach((d, i) => {
    const row = ws.addRow({ i: i + 1, ...d });
    row.getCell(4).font = { color: { argb: 'FFC5221F' }, bold: true };
  });
  ws.autoFilter = { from: 'A1', to: 'G1' };
  ws.views = [{ state: 'frozen', ySplit: 1 }];

  const ws2 = wb.addWorksheet('汇总');
  ws2.columns = [{ header: '差异类型', width: 18 }, { header: '条数', width: 12 }, { header: '占比', width: 12 }];
  Object.entries(result.summary).forEach(([k, v]) => ws2.addRow([k, v, result.total ? (v / result.total * 100).toFixed(1) + '%' : '0%']));
  ws2.addRow(['合计', result.total, '100%']);

  const ws3 = wb.addWorksheet('口径提示');
  ws3.addRow(['提示']);
  result.notes.forEach(n => ws3.addRow([n]));
  if (result.duplicateInfo.length) {
    ws3.addRow([]);
    ws3.addRow(['同名账号处理']);
    result.duplicateInfo.forEach(d => ws3.addRow([`${d.name}：账号行 ${d.rows.join('/')}，默认取 ${d.chosen}`]));
  }
  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}

/* 后台任务入口：自动识别周期 -> 读取两份考勤表 -> 比对，带阶段进度 */
async function compareFiles(fileA, fileB, options = {}, onProgress) {
  const say = (p, t) => { if (typeof onProgress === 'function') { try { onProgress(p, t); } catch (_) {} } };
  say(3, '正在识别统计周期…');
  const detected = detectPeriod(fileA, fileB);
  const month = (options && options.month) || (detected && detected.month) || 10;
  const year = (options && options.year) || (detected && detected.year) || 2026;
  say(10, '正在读取考勤机导出表…');
  const machine = await parseMachine(fileA);
  say(45, '正在读取人工统计表…');
  const manual = await parseManual(fileB, month);
  say(76, '正在按姓名和日期逐日比对…');
  const result = compare(machine, manual, Object.assign({}, options || {}, { month, year }));
  result.period = { year, month, source: (detected && detected.source) || '手动指定' };
  say(97, '正在整理核对结果…');
  return result;
}

module.exports = { parseMachine, parseManual, compare, compareFiles, detectPeriod, exportReport, exportAnnotatedManual, normalizeName, parseMachineCell, parseManualMark };
