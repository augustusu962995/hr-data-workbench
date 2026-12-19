// 工作簿逐格对比：按 sheet 名配对，逐个单元格比对值
// 与「站点综合对比」不同，这里不做任何语义识别，只回答「两张表哪里不一样」
const ExcelJS = require('exceljs');
const path = require('path');
const { loadWorkbook } = require('./excelload');
const { cityFromFileName } = require('./citydict');

function cellText(cell) {
  if (!cell) return '';
  const v = cell.value;
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (Array.isArray(v)) return v.map(x => (x && x.text) || '').join('');
  if (typeof v === 'object') {
    if (v.text !== undefined) return String(v.text);
    if (v.richText) return v.richText.map(x => x.text).join('');
    if (v.result !== undefined) return String(v.result);
    return '';
  }
  return String(v);
}

function norm(v) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
}

function addrKey(addr) {
  const m = /^([A-Z]+)(\d+)$/.exec(String(addr || '').toUpperCase());
  return m ? { row: Number(m[2]), col: m[1] } : { row: 1e9, col: String(addr || '') };
}

function addrSort(a, b) {
  const x = addrKey(a), y = addrKey(b);
  if (x.row !== y.row) return x.row - y.row;
  if (typeof x.col === 'string' || typeof y.col === 'string') return String(x.col).localeCompare(String(y.col));
  return x.col.length - y.col.length || x.col.localeCompare(y.col);
}

function collect(ws) {
  const cells = new Map();
  for (let r = 1; r <= ws.rowCount; r++) {
    ws.getRow(r).eachCell({ includeEmpty: false }, (c, i) => {
      const t = cellText(c);
      if (t !== '') cells.set(c.address || `${String.fromCharCode(64 + i)}${r}`, t);
    });
  }
  return cells;
}

function isAux(name) {
  return /^(wpsreserved|cellimg)/i.test(String(name || ''));
}

async function compare(fileA, fileB, onProgress) {
  const say = (p, t) => { if (typeof onProgress === 'function') { try { onProgress(p, t); } catch (_) {} } };
  say(3, '正在读取两份工作簿…');
  const [a, b] = await Promise.all([loadWorkbook(fileA), loadWorkbook(fileB)]);
  say(20, '读取完成，正在配对工作表…');
  const sheetsB = new Map(b.worksheets.filter(w => !isAux(w.name)).map(w => [w.name, w]));
  const diffs = [];
  const sheets = [];
  const usedB = new Set();
  // 同名 sheet 优先；剩下的按「文件名城市」再配一次
  // 例：九江-小象超市薪资体系1.xlsx 的「薪资方案」 ↔ 南昌表里的「九江薪资方案」
  const cityA = cityFromFileName(fileA);
  const cityB = cityFromFileName(fileB);
  const fallbackPairs = (leftCity, rightSheets) => {
    const out = new Map();
    if (!leftCity || leftCity.length < 2) return out;
    const reserved = new Set(usedB);
    for (const ws of a.worksheets.filter(w => !isAux(w.name))) {
      if (sheetsB.has(ws.name)) continue;
      const hit = rightSheets.find(w => !reserved.has(w.name) && w.name.includes(leftCity));
      if (hit) { out.set(ws.name, hit.name); reserved.add(hit.name); }
    }
    return out;
  };
  const byCity = fallbackPairs(cityA, b.worksheets.filter(w => !isAux(w.name)));

  const listA = a.worksheets.filter(w => !isAux(w.name));
  for (let si = 0; si < listA.length; si++) {
    const wa = listA[si];
    say(22 + Math.round((si / Math.max(1, listA.length)) * 68), `正在逐格比对工作表「${wa.name}」（${si + 1}/${listA.length}）…`);
    const targetName = sheetsB.has(wa.name) ? wa.name : byCity.get(wa.name);
    const wb = targetName ? sheetsB.get(targetName) : null;
    if (!wb) {
      sheets.push({ name: wa.name, state: 'onlyA', cellsA: collect(wa).size, cellsB: 0, changed: 0, onlyA: 0, onlyB: 0 });
      continue;
    }
    usedB.add(wb.name);
    const ca = collect(wa), cb = collect(wb);
    const all = [...new Set([...ca.keys(), ...cb.keys()])].sort(addrSort);
    let changed = 0, onlyA = 0, onlyB = 0;
    for (const addr of all) {
      const va = ca.has(addr) ? ca.get(addr) : '';
      const vb = cb.has(addr) ? cb.get(addr) : '';
      if (ca.has(addr) && cb.has(addr)) {
        if (norm(va) === norm(vb)) continue;
        changed++;
        diffs.push({ sheet: wa.name, cell: addr, a: va, b: vb, state: 'changed' });
      } else if (ca.has(addr)) {
        onlyA++;
        diffs.push({ sheet: wa.name, cell: addr, a: va, b: '', state: 'onlyA' });
      } else {
        onlyB++;
        diffs.push({ sheet: wa.name, cell: addr, a: '', b: vb, state: 'onlyB' });
      }
    }
    sheets.push({ name: wa.name + (targetName !== wa.name ? ` → ${targetName}` : ''), state: 'both', cellsA: ca.size, cellsB: cb.size, changed, onlyA, onlyB });
  }

  const unmatchedB = b.worksheets.filter(w => !isAux(w.name) && !usedB.has(w.name)).map(w => ({ name: w.name, cells: collect(w).size }));
  const summary = {
    工作表配对: sheets.filter(s => s.state === 'both').length,
    单元格不同: diffs.filter(d => d.state === 'changed').length,
    仅在表A: diffs.filter(d => d.state === 'onlyA').length,
    仅在表B: diffs.filter(d => d.state === 'onlyB').length,
    仅在表A的工作表: sheets.filter(s => s.state === 'onlyA').length,
    仅在表B的工作表: unmatchedB.length
  };

  say(95, '正在汇总差异结果…');
  return { ok: true, meta: { fileA, fileB, sheetA: a.worksheets.length, sheetB: b.worksheets.length }, summary, sheets, diffs, unmatchedB };
}

async function exportReport(result, outputPath) {
  const wb = new ExcelJS.Workbook();
  const style = ws => {
    ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0071E3' } };
    ws.views = [{ state: 'frozen', ySplit: 1 }];
  };
  const ws = wb.addWorksheet('单元格差异');
  ws.columns = [
    { header: '工作表', width: 26 }, { header: '单元格', width: 12 }, { header: '状态', width: 12 },
    { header: '表A', width: 46 }, { header: '表B', width: 46 }
  ];
  const LABEL = { changed: '值不同', onlyA: '仅表A有', onlyB: '仅表B有' };
  (result.diffs || []).forEach(d => ws.addRow([d.sheet, d.cell, LABEL[d.state] || d.state, d.a, d.b]));
  style(ws);

  const ws2 = wb.addWorksheet('工作表汇总');
  ws2.columns = [
    { header: '工作表', width: 30 }, { header: '状态', width: 14 },
    { header: '表A单元格', width: 14 }, { header: '表B单元格', width: 14 },
    { header: '值不同', width: 12 }, { header: '仅表A', width: 12 }, { header: '仅表B', width: 12 }
  ];
  (result.sheets || []).forEach(s => ws2.addRow([s.name, s.state === 'both' ? '已配对' : '仅表A有', s.cellsA, s.cellsB, s.changed, s.onlyA, s.onlyB]));
  (result.unmatchedB || []).forEach(s => ws2.addRow([s.name, '仅表B有', 0, s.cells, 0, 0, 0]));
  style(ws2);

  await wb.xlsx.writeFile(outputPath);
  return { ok: true, path: outputPath };
}


/* ---------------- 文字摘要对比 ----------------
   把每行整理成「项目：金额：备注」这种短句，再按行比对。
   适合「一个项目一行」的薪资方案表：布局不同、单元格位置不同也能对上。 */
function rowLines(ws) {
  const out = [];
  for (let r = 1; r <= ws.rowCount; r++) {
    const cells = [];
    ws.getRow(r).eachCell({ includeEmpty: false }, (c, i) => {
      const t = norm(cellText(c));
      if (t) cells.push(t);
    });
    if (cells.length) out.push({ row: r, text: cells.join('：') });
  }
  return out;
}

function lcsOps(A, B) {
  const n = A.length, m = B.length;
  const dp = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      dp[i][j] = A[i].text === B[j].text ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    }
  }
  const ops = [];
  let i = 0, j = 0;
  while (i < n && j < m) {
    if (A[i].text === B[j].text) { i++; j++; }
    else if (dp[i + 1][j] >= dp[i][j + 1]) ops.push({ state: 'onlyA', a: A[i++] });
    else ops.push({ state: 'onlyB', b: B[j++] });
  }
  while (i < n) ops.push({ state: 'onlyA', a: A[i++] });
  while (j < m) ops.push({ state: 'onlyB', b: B[j++] });
  // 相邻的「仅A有」「仅B有」合并为「值不同」，读数更直观
  const out = [];
  for (const op of ops) {
    const last = out[out.length - 1];
    if (op.state === 'onlyA' && last && last.state === 'onlyB') {
      out[out.length - 1] = { state: 'changed', a: op.a, b: last.b };
    } else if (op.state === 'onlyB' && last && last.state === 'onlyA') {
      out[out.length - 1] = { state: 'changed', a: last.a, b: op.b };
    } else out.push(op);
  }
  // 同一「项目名」的行即使金额/说明变了也配成一组，别当成新增+删除
  const keyOf = x => {
    if (!x || !x.text) return '';
    const p = String(x.text).split('：').map(v => v.trim()).filter(Boolean);
    // 第一格常是整段说明（「底薪加补助奖励3900元+重量津贴」），项目名在第二格
    return p.length > 1 && p[0].length > 12 ? p[1] : (p[0] || '');
  };
  for (let i = 0; i < out.length; i++) {
    if (out[i].state !== 'onlyA' || !out[i].a) continue;
    const k = keyOf(out[i].a);
    if (!k) continue;
    const j = out.findIndex((z, idx) => idx !== i && z.state === 'onlyB' && z.b && keyOf(z.b) === k);
    if (j < 0) continue;
    out[i] = { state: 'changed', a: out[i].a, b: out[j].b };
    out.splice(j, 1);
    i--;
  }
  return out;
}

async function compareText(fileA, fileB, onProgress) {
  const say = (p, t) => { if (typeof onProgress === 'function') { try { onProgress(p, t); } catch (_) {} } };
  say(3, '正在读取两份工作簿…');
  const [a, b] = await Promise.all([loadWorkbook(fileA), loadWorkbook(fileB)]);
  say(20, '读取完成，正在配对工作表…');
  const sheetsB = new Map(b.worksheets.filter(w => !isAux(w.name)).map(w => [w.name, w]));
  const usedB = new Set();
  const cityA = cityFromFileName(fileA);
  const byCity = new Map();
  const reserved = new Set(usedB);
  for (const wa of a.worksheets.filter(w => !isAux(w.name))) {
    if (sheetsB.has(wa.name)) continue;
    const hit = b.worksheets.find(w => !isAux(w.name) && !reserved.has(w.name) && cityA.length >= 2 && w.name.includes(cityA));
    if (hit) { byCity.set(wa.name, hit.name); reserved.add(hit.name); }
  }

  const diffs = [];
  const sheets = [];
  const listA = a.worksheets.filter(w => !isAux(w.name));
  for (let si = 0; si < listA.length; si++) {
    const wa = listA[si];
    say(22 + Math.round((si / Math.max(1, listA.length)) * 68), `正在比对工作表「${wa.name}」（${si + 1}/${listA.length}）…`);
    const target = sheetsB.has(wa.name) ? wa.name : byCity.get(wa.name);
    const wb = target ? sheetsB.get(target) : null;
    if (!wb) {
      sheets.push({ name: wa.name, state: 'onlyA', cellsA: rowLines(wa).length, cellsB: 0, changed: 0, onlyA: 0, onlyB: 0 });
      continue;
    }
    usedB.add(wb.name);
    const la = rowLines(wa), lb = rowLines(wb);
    const ops = lcsOps(la, lb);
    let changed = 0, onlyA = 0, onlyB = 0;
    for (const op of ops) {
      if (op.state === 'changed') changed++;
      else if (op.state === 'onlyA') onlyA++;
      else onlyB++;
      diffs.push({
        sheet: wa.name + (target !== wa.name ? ` → ${target}` : ''),
        cell: op.a && op.b ? `行${op.a.row} / 行${op.b.row}` : (op.a ? `行${op.a.row}` : `行${op.b.row}`),
        a: op.a ? op.a.text : '', b: op.b ? op.b.text : '', state: op.state
      });
    }
    sheets.push({ name: wa.name + (target !== wa.name ? ` → ${target}` : ''), state: 'both', cellsA: la.length, cellsB: lb.length, changed, onlyA, onlyB });
  }
  const unmatchedB = b.worksheets.filter(w => !isAux(w.name) && !usedB.has(w.name)).map(w => ({ name: w.name, cells: rowLines(w).length }));
  const summary = {
    工作表配对: sheets.filter(s => s.state === 'both').length,
    单元格不同: diffs.filter(d => d.state === 'changed').length,
    仅在表A: diffs.filter(d => d.state === 'onlyA').length,
    仅在表B: diffs.filter(d => d.state === 'onlyB').length,
    仅在表A的工作表: sheets.filter(s => s.state === 'onlyA').length,
    仅在表B的工作表: unmatchedB.length
  };
  say(95, '正在汇总差异结果…');
  return { ok: true, meta: { fileA, fileB, mode: 'text' }, summary, sheets, diffs, unmatchedB };
}

module.exports = { compare, compareText, exportReport };
