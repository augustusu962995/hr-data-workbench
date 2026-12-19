// 站点同步表格 ↔ 云文档导出表 差异比对引擎（通用 xlsx / xls / csv）
const ExcelJS = require('exceljs');
const fs = require('fs');
const { loadWorkbook, decodeText } = require('./excelload');

function cellText(cell) {
  if (!cell) return '';
  const v = cell.value;
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'object') {
    if (Array.isArray(v)) return v.map(x => x.text || '').join('');
    if (v.text !== undefined) return String(v.text);
    if (v.result !== undefined) return String(v.result);
    return '';
  }
  return String(v);
}

function norm(v) {
  let raw = v;
  if (raw && typeof raw === 'object' && !(raw instanceof Date) && 'value' in raw) raw = raw.value;
  if (raw && typeof raw === 'object' && raw.result !== undefined) raw = raw.result;
  let s = raw instanceof Date ? raw.toISOString().slice(0, 10) : String(raw == null ? '' : raw);
  s = s.replace(/\s+/g, ' ').trim();
  if (/^\d+\.0$/.test(s)) s = s.slice(0, -2);
  return s;
}

function parseCSV(text) {
  const rows = [];
  let row = [], field = '', quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') { field += '"'; i++; }
      else if (ch === '"') quoted = false;
      else field += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === ',' || ch === '\t') { row.push(field); field = ''; }
    else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else if (ch !== '\r') field += ch;
  }
  if (field || row.length) { row.push(field); rows.push(row); }
  return rows;
}

async function readTable(file) {
  const ext = String(file).toLowerCase().split('.').pop();
  if (ext === 'csv' || ext === 'txt' || ext === 'tsv') {
    // 编码交给统一解码：GBK/GB18030、UTF-16LE/BE、UTF-8 BOM 都能正确解出中文
    const text = String(decodeText(fs.readFileSync(file)) || '').replace(/^\uFEFF/, '');
    const rows = parseCSV(text);
    return { sheet: 'CSV', rows: rows.map(r => r.map(v => String(v).trim())) };
  }
  const wb = await loadWorkbook(file);
  // 多 sheet 文件取实际有数据最多的一张（常见“1月~12月”模板，首张往往是空模板）
  function extract(ws) {
    const rows = [];
    ws.eachRow({ includeEmpty: false }, row => {
      const vals = [];
      for (let c = 1; c <= row.cellCount; c++) vals.push(norm(row.getCell(c)));
      if (vals.some(v => String(v).trim())) rows.push(vals);
    });
    return rows;
  }
  const first = wb.worksheets[0];
  let best = { sheet: first.name, rows: extract(first) };
  for (const candidate of wb.worksheets) {
    if (candidate === first) continue;   // 首张表已经读过，不重复解析
    const rows = extract(candidate);
    if (rows.length > best.rows.length) best = { sheet: candidate.name, rows };
  }
  return best;
}

function detectHeader(rows) {
  for (let i = 0; i < Math.min(rows.length, 12); i++) {
    const cells = rows[i].filter(x => x && String(x).trim());
    if (cells.length >= 2 && cells.filter(x => !/^\d+(\.\d+)?$/.test(String(x))).length >= 2) return i;
  }
  return 0;
}

function buildRecords(table, headerIndex, keyIndex, ignoreColumns) {
  const header = (table.rows[headerIndex] || []).map((h, i) => String(h || `列${i + 1}`).trim() || `列${i + 1}`);
  const rec = new Map();
  const dup = {};
  let count = 0;
  const ignore = new Set(ignoreColumns || []);
  for (let i = headerIndex + 1; i < table.rows.length; i++) {
    const raw = table.rows[i] || [];
    if (!raw.some(v => v && String(v).trim())) continue;
    let key = norm(raw[keyIndex]);
    if (!key) continue;
    const n = (dup[key] || 0) + 1;
    dup[key] = n;
    if (n > 1) key = `${key}#${n}`;
    const obj = {};
    header.forEach((h, c) => { if (!ignore.has(h) && c !== keyIndex) obj[h] = norm(raw[c]); });
    rec.set(key, { key, fields: obj, row: i + 1 });
    count++;
  }
  return { header, records: rec, count };
}

async function compare(fileA, fileB, options = {}, onProgress) {
  const say = (p, t) => { if (typeof onProgress === 'function') { try { onProgress(p, t); } catch (_) {} } };
  say(3, '正在读取两份表格…');
  const [tableA, tableB] = await Promise.all([readTable(fileA), readTable(fileB)]);
  say(32, '读取完成，正在按主键对齐记录…');
  const headerA = options.headerA != null ? Number(options.headerA) : detectHeader(tableA.rows);
  const headerB = options.headerB != null ? Number(options.headerB) : detectHeader(tableB.rows);
  const hRowA = tableA.rows[headerA] || [];
  const hRowB = tableB.rows[headerB] || [];
  const keyA = options.keyA != null ? Number(options.keyA) : 0;
  const keyB = options.keyB != null ? Number(options.keyB) : 0;
  const A = buildRecords(tableA, headerA, keyA, options.ignoreColumns);
  const B = buildRecords(tableB, headerB, keyB, options.ignoreColumns);

  const fieldDiffs = [];
  const onlyA = [], onlyB = [];
  const commonKeys = [...A.records.keys()].filter(k => B.records.has(k));
  const normField = s => String(s || '').replace(/[\s,，]/g, '').toLowerCase();
  const keyList = [...A.records.keys()];
  const step = Math.max(1, Math.floor(keyList.length / 60));
  let ki = 0;
  for (const key of keyList) {
    ki++;
    if (ki === 1 || ki % step === 0) say(36 + Math.round((ki / Math.max(1, keyList.length)) * 56), `正在逐行比对（${ki}/${keyList.length}）…`);
    if (!B.records.has(key)) { const ra = A.records.get(key); onlyA.push({ key, row: ra.row, fields: ra.fields }); continue; }
    const ra = A.records.get(key), rb = B.records.get(key);
    const fields = [...new Set([...Object.keys(ra.fields), ...Object.keys(rb.fields)])];
    for (const f of fields) {
      const va = ra.fields[f] == null ? '' : String(ra.fields[f]);
      const vb = rb.fields[f] == null ? '' : String(rb.fields[f]);
      if (normField(va) !== normField(vb)) {
        fieldDiffs.push({ key, field: f, aValue: va, bValue: vb, rowA: ra.row, rowB: rb.row });
      }
    }
  }
  for (const key of B.records.keys()) if (!A.records.has(key)) { const rb = B.records.get(key); onlyB.push({ key, row: rb.row, fields: rb.fields }); }

  say(96, '正在汇总差异结果…');
  return {
    ok: true,
    meta: {
      fileA, fileB,
      sheetA: tableA.sheet, sheetB: tableB.sheet,
      headerA: headerA + 1, headerB: headerB + 1,
      keyA: (hRowA[keyA] || `列${keyA + 1}`), keyB: (hRowB[keyB] || `列${keyB + 1}`),
      rowsA: A.count, rowsB: B.count,
      headersA: A.header, headersB: B.header
    },
    total: fieldDiffs.length + onlyA.length + onlyB.length,
    summary: { 字段不一致: fieldDiffs.length, 仅在站点表: onlyA.length, 仅在云文档: onlyB.length },
    fieldDiffs, onlyA, onlyB,
    identicalRows: commonKeys.length - new Set(fieldDiffs.map(d => d.key)).size
  };
}

async function exportReport(result, outputPath) {
  const wb = new ExcelJS.Workbook();
  const style = ws => {
    ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A73E8' } };
    ws.views = [{ state: 'frozen', ySplit: 1 }];
  };
  let ws = wb.addWorksheet('字段差异');
  ws.columns = [{ header: '主键', width: 20 }, { header: '字段', width: 20 }, { header: '站点表值', width: 30 }, { header: '云文档值', width: 30 }, { header: '站点行号', width: 12 }, { header: '云文档行号', width: 12 }];
  result.fieldDiffs.forEach(d => ws.addRow([d.key, d.field, d.aValue, d.bValue, d.rowA, d.rowB]));
  style(ws);
  const extraCols = headers => [...(headers || [])].map(h => ({ header: String(h), width: 18 }));
  ws = wb.addWorksheet('仅在站点表');
  ws.columns = [{ header: '主键', width: 24 }, { header: '行号', width: 10 }, ...extraCols(result.meta.headersA)];
  result.onlyA.forEach(d => ws.addRow([d.key, d.row, ...(result.meta.headersA || []).map(h => (d.fields && d.fields[h]) != null ? d.fields[h] : '')]));
  style(ws);
  ws = wb.addWorksheet('仅在云文档');
  ws.columns = [{ header: '主键', width: 24 }, { header: '行号', width: 10 }, ...extraCols(result.meta.headersB)];
  result.onlyB.forEach(d => ws.addRow([d.key, d.row, ...(result.meta.headersB || []).map(h => (d.fields && d.fields[h]) != null ? d.fields[h] : '')]));
  style(ws);
  ws = wb.addWorksheet('汇总');
  ws.columns = [{ header: '项目', width: 20 }, { header: '数值', width: 14 }];
  Object.entries(result.summary).forEach(([k, v]) => ws.addRow([k, v]));
  ws.addRow(['完全一致行数', result.identicalRows]);
  style(ws);
  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}

module.exports = { compare, exportReport, readTable, detectHeader };
