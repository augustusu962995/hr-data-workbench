// 每月专员薪资表拆分：按专员姓名把工资表 + 回款明细拆成一人一个工作簿
'use strict';
const fs = require('fs');
const path = require('path');
const { loadWorkbook, scanFormulaGaps } = require('./excelload');

function val(c) {
  if (!c) return '';
  const v = c.value;
  if (v === null || v === undefined) return '';
  if (v instanceof Date) {
    const p = n => String(n).padStart(2, '0');
    return `${v.getFullYear()}-${p(v.getMonth() + 1)}-${p(v.getDate())}`;
  }
  if (typeof v === 'object') {
    if (v.richText) return v.richText.map(x => x.text).join('');
    if (v.text !== undefined) return String(v.text);
    if (v.result !== undefined) return String(v.result);
    return '';
  }
  return String(v);
}
function norm(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
function nameNorm(s) { return String(s == null ? '' : s).replace(/\s+/g, '').trim(); }

function rowTextCells(ws, r) {
  const cells = [];
  ws.getRow(r).eachCell({ includeEmpty: true }, (c, i) => { if (i <= 60) cells[i - 1] = norm(val(c)); });
  return cells;
}
// 双行表头：上一行是合并单元格的分组名（或纵向合并的列名），本行是具体列名；
// 按列优先取本行，本行为空（被纵向合并）时沿用上一行的文字
function combineHeaderCells(top, bottom) {
  const n = Math.max(top.length, bottom.length);
  const out = [];
  for (let i = 0; i < n; i++) out[i] = (bottom[i] || '').trim() || (top[i] || '').trim();
  return out;
}
function findHeaderRow(ws, maxRows, test) {
  const max = Math.min(maxRows || 10, ws.rowCount);
  let prev = null, prevRow = 0;
  for (let r = 1; r <= max; r++) {
    const cells = rowTextCells(ws, r);
    if (test(cells)) return { row: r, cells, headerStartRow: r };
    // 单行凑不齐关键字时，把上一行和本行合起来再试（如「姓名」在上行纵向合并、「应发/基本工资」在下行）
    if (prev && r === prevRow + 1 && test(prev.concat(cells))) {
      return { row: r, cells: combineHeaderCells(prev, cells), headerStartRow: r - 1 };
    }
    prev = cells; prevRow = r;
  }
  return null;
}

function detectSheets(wb) {
  let salary = null, detail = null;
  for (const ws of wb.worksheets) {
    if (!salary) {
      // 工资表的特征：有「姓名」，并且有应发/实发/底薪/基本工资/职位等至少两个工资字段。
      // 详细明细表也有「姓名」「有单出勤天数」，不能因为「出勤」两个字就把明细表当工资表。
      const h = findHeaderRow(ws, 12, cs => {
        if (cs.includes('姓名') === false) return false;
        const hints = cs.filter(x => /^(职位|岗位)$|应发|实发|底薪|基本工资|出勤工资|工龄奖/.test(x)).length;
        return hints >= 2;
      });
      if (h) salary = { ws, headerRow: h.row, headers: h.cells };
    }
    if (!detail) {
      const h = findHeaderRow(ws, 6, cs => cs.some(x => /招聘专员|^专员$|专员$/.test(x)) && cs.some(x => /姓名|骑手|提成|达标/.test(x)));
      if (h) detail = { ws, headerRow: h.row, headers: h.cells };
    }
  }
  return { salary, detail };
}

function idxOf(cells, res, exclude) {
  for (let i = 0; i < cells.length; i++) {
    const t = cells[i] || '';
    if (exclude && exclude.some(re => re.test(t))) continue;
    if (res.some(re => re.test(t))) return i;
  }
  return -1;
}

async function analyze(file) {
  const wb = await loadWorkbook(file);
  const { salary, detail } = detectSheets(wb);
  if (!salary && !detail) {
    return { ok: false, error: '没找到工资表或骑手明细：工资表前 12 行需有「姓名」以及「出勤 / 应发 / 底薪」表头；单独的明细表需有「招聘专员」列' };
  }

  // 公式单元格没有缓存结果（WPS 导出常见）：金额列读出来是空的，要提示用户在源表重算保存
  const formulaScan = scanFormulaGaps([salary && salary.ws, detail && detail.ws].filter(Boolean));
  const detailNameIdx = detail ? idxOf(detail.headers, [/^招聘专员$/, /招聘专员/, /^专员$/, /专员/], [/属性|提成/]) : -1;
  const people = [];
  let dataStart = 0, dataEnd = 0, blankRows = [];
  let collectMonths = null;   // 文件名里没写月份时，用「收集月份」列里最多的月份

  if (salary) {
    const nameIdx = idxOf(salary.headers, [/^姓名$/, /姓名/]);
    const seen = new Set();
    dataStart = salary.headerRow + 1;
    dataEnd = dataStart - 1;
    let stopped = false;
    salary.ws.eachRow({ includeEmpty: false }, (row, r) => {
      if (stopped || r < dataStart) return;
      const first = norm(val(row.getCell(1)));
      const n = norm(val(row.getCell(nameIdx + 1)));
      if (/合计|总计/.test(first) || /合计|总计/.test(n)) { stopped = true; return; }
      if (!n) return;
      if (/^合计|^总计/.test(n)) { stopped = true; return; }
      dataEnd = r;
      people.push({ name: n, salaryRow: r, detailCount: 0 });
      seen.add(nameNorm(n));
    });
    if (!people.length) return { ok: false, error: '工资表里没有读到专员姓名行' };

    if (detail) {
      const counts = new Map();
      detail.ws.eachRow({ includeEmpty: false }, (row, r) => {
        if (r <= detail.headerRow) return;
        const n = norm(val(row.getCell(detailNameIdx + 1)));
        if (n) counts.set(nameNorm(n), (counts.get(nameNorm(n)) || 0) + 1);
      });
      for (const p of people) p.detailCount = counts.get(nameNorm(p.name)) || 0;
    }
  } else {
    // 纯明细表（如「11月骑手达标明细」）：没有工资表，直接按「招聘专员」列拆成一人一份
    if (!detail || detailNameIdx < 0) return { ok: false, error: '明细表里没找到「招聘专员」列' };
    const counts = new Map();
    const order = [];
    collectMonths = new Map();
    const monthCol = (detail.headers || []).findIndex(h => String(h || '').replace(/\s+/g, '') === '收集月份');
    // 借用开源拆分工具的做法：拆分依据（招聘专员）为空的行不能悄悄丢掉，单独留存为异常记录
    blankRows = [];
    detail.ws.eachRow({ includeEmpty: false }, (row, r) => {
      if (r <= detail.headerRow) return;
      if (monthCol >= 0) {
        const mm = norm(val(row.getCell(monthCol + 1))).match(/(\d{1,2})\s*月/);
        if (mm) collectMonths.set(Number(mm[1]), (collectMonths.get(Number(mm[1])) || 0) + 1);
      }
      const n = norm(val(row.getCell(detailNameIdx + 1)));
      if (!n) {
        let hasData = false;
        row.eachCell({ includeEmpty: false }, c => { if (norm(val(c))) hasData = true; });
        if (hasData) blankRows.push(r);
        return;
      }
      const k = nameNorm(n);
      if (!counts.has(k)) { counts.set(k, { name: n, count: 0 }); order.push(k); }
      counts.get(k).count++;
    });
    if (!order.length) return { ok: false, error: '明细表里没有读到专员姓名' };
    for (const k of order) people.push({ name: counts.get(k).name, salaryRow: 0, detailCount: counts.get(k).count });
  }

  // 标题里的月份与组名
  const headWs = (salary || detail).ws;
  const title = norm(val(headWs.getRow(1).getCell(1))) || '';
  const mm = title.match(/(\d{1,2})\s*月/) || path.basename(file).match(/(\d{1,2})\s*月/);
  let month = mm ? Number(mm[1]) : 0;
  if (!month && collectMonths && collectMonths.size) {
    // 取出现最多的月份；一样多时取较新的月份
    month = [...collectMonths.entries()].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0][0];
  }
  const base = path.basename(file, path.extname(file));
  const group = salary
    ? (String(salary.ws.name || '').replace(/工资表$/, '') || '')
    : (base.split(/[-—]/).pop() || '').trim();
  return {
    ok: true, file, mode: salary ? 'salary' : 'detail', month, group, title,
    salarySheet: salary ? salary.ws.name : '', detailSheet: detail ? detail.ws.name : '',
    dataStart, dataEnd,
    detailCount: people.reduce((s, p) => s + (p.detailCount || 0), 0),
    blankRows,
    formulaGaps: formulaScan.missing,
    formulaTotal: formulaScan.total,
    people
  };
}

function unmergeIntersect(ws, rowSet) {
  const merges = ws._merges || {};
  for (const key of Object.keys(merges)) {
    const m = merges[key];
    if (!m) continue;
    if (rowSet.has(m.top) || rowSet.has(m.bottom)) {
      try { ws.unmergeCells(m.range || key); } catch (_) { /* ignore */ }
    }
  }
}

function trimUndefinedTail(ws) {
  const rows = ws && ws._rows;
  if (!Array.isArray(rows)) return;
  while (rows.length && !rows[rows.length - 1]) rows.pop();
}

function removeRows(ws, rows) {
  if (!rows.length) return;
  const sorted = [...new Set(rows)].filter(r => r > 0).sort((a, b) => a - b);
  if (!sorted.length) return;
  unmergeIntersect(ws, new Set(sorted));
  // 逐行 spliceRows 每删一行都会把下方所有行上移复制一次，上万行的大表会退化成 O(n²)
  //（实测 5000 行拆 10 人要 60 秒）。把连续待删行合并成区间，自下而上整块删除。
  // ExcelJS 的 spliceRows 有两个坑必须绕开：
  //   1) 区间触到表尾时（nKeep > nEnd）整批删除是空操作 → 表尾区间逐行删；
  //   2) 删完行后 _rows 末尾残留 undefined 占位、长度不变，后续批量删除会错位 →
  //      每次删除后把末尾 undefined 清掉，让 _rows.length 始终等于真实行数。
  const blocks = [];
  let start = sorted[0], end = sorted[0];
  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i] === end + 1) end = sorted[i];
    else { blocks.push([start, end]); start = sorted[i]; end = sorted[i]; }
  }
  blocks.push([start, end]);
  for (let i = blocks.length - 1; i >= 0; i--) {
    const [a, b] = blocks[i];
    trimUndefinedTail(ws);
    let lastRow = 0;
    try { lastRow = ws.rowCount; } catch (_) { lastRow = b; }
    if (b >= lastRow) {
      for (let r = b; r >= a; r--) {
        try { ws.spliceRows(r, 1); } catch (_) {}
        trimUndefinedTail(ws);
      }
    } else {
      const count = b - a + 1;
      try { ws.spliceRows(a, count); } catch (_) {}
      // ExcelJS 批量删 Count 行后只把下方行上移，若下方行数少于待删行数，尾部会残留旧行占位；
      // 按真实剩余行数把末尾多出来的槽位清空再裁掉
      const rowsArr = ws && ws._rows;
      if (Array.isArray(rowsArr)) {
        const newLen = Math.max(0, lastRow - count);
        for (let idx = newLen; idx < rowsArr.length; idx++) rowsArr[idx] = undefined;
      }
      trimUndefinedTail(ws);
    }
  }
}

// 把保留的行一次性压缩到表头下方：按顺序把源行内容（值/行高/行样式/单元格样式）复制到目标行，
// 再把行数组截断到保留行数。比逐块 spliceRows 少几个数量级的搬移，纯明细大表拆分靠它提速。
function copyRowContent(ws, srcNum, dstNum) {
  if (srcNum === dstNum) return;
  const src = ws.getRow(srcNum);
  const dst = ws.getRow(dstNum);
  dst.values = src.values;
  dst.style = src.style;
  dst.height = src.height;
  dst.hidden = !!src.hidden;
  src.eachCell({ includeEmpty: true }, (cell, colNumber) => {
    dst.getCell(colNumber).style = cell.style;
  });
}

function compactRows(ws, keepRows) {
  const keep = [...new Set(keepRows)].filter(r => r > 0).sort((a, b) => a - b);
  for (let i = 0; i < keep.length; i++) {
    const dst = i + 1, src = keep[i];
    if (dst !== src) copyRowContent(ws, src, dst);
  }
  if (Array.isArray(ws._rows)) ws._rows.length = keep.length;
}

function safeFileName(s) { return String(s).replace(/[\\/:*?"<>|]/g, '_').trim(); }

// 单表明细的输出文件名里用哪一类，按原文件名判断
function detailKindLabel(file) {
  const base = path.basename(String(file || ''), path.extname(String(file || '')));
  if (/前端核对/.test(base)) return '前端核对达标及骑手属性';
  if (/结算提成|结算个数/.test(base)) return '骑手达标明细及结算提成';
  return '骑手达标明细';
}

/**
 * 说明行去重：
 * 源表底部的说明常把同一段文字复制到整行十几个单元格里，甚至连续重复多行。
 * 拆出来的表只需要看到一遍：同行的重复清掉，已出现过的整行删掉，
 * 只留一段的行横向合并回原来的宽度，避免文字挤在窄列里换行。
 */
function collapseRepeatedNotes(ws, fromRow) {
  const seen = new Set();
  const del = [];
  const spans = new Map();   // 原行号 -> { from, to, text }
  for (let r = fromRow; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const cells = [];
    row.eachCell({ includeEmpty: false }, (c, i) => {
      const t = norm(val(c));
      if (t) cells.push({ col: i, cell: c, text: t });
    });
    if (!cells.length) continue;
    const firstByText = new Map();
    for (const x of cells) if (!firstByText.has(x.text)) firstByText.set(x.text, x);
    let kept = 0, keptCol = 0, keptText = '', lastCol = 0;
    for (const x of firstByText.values()) {
      if (seen.has(x.text)) { x.cell.value = null; continue; }
      seen.add(x.text);
      kept++; keptCol = x.col; keptText = x.text;
      lastCol = Math.max(lastCol, cells[cells.length - 1].col);
    }
    // 清掉同行里重复的副本
    for (const x of cells) if (firstByText.get(x.text) !== x) x.cell.value = null;
    if (!kept) { del.push(r); continue; }       // 整行都是前面已经出现过的说明
    if (kept === 1 && lastCol > keptCol) spans.set(r, { from: keptCol, to: lastCol, text: keptText });
  }
  if (del.length) removeRows(ws, del);
  // 删除行后行号变了，按前面删掉的行数换算新行号再合并
  for (const [oldRow, sp] of spans) {
    const r = oldRow - del.filter(d => d < oldRow).length;
    try {
      ws.mergeCells(r, sp.from, r, sp.to);
      const c = ws.getRow(r).getCell(sp.from);
      c.alignment = Object.assign({}, c.alignment, { horizontal: 'left', vertical: 'top', wrapText: true });
      // 估算换行后需要的行高：中文按 2 个字符宽计，列宽单位约等于 1 个西文字符
      const visual = [...sp.text].reduce((n, ch) => n + (ch.charCodeAt(0) > 255 ? 2 : 1), 0);
      let w = 0;
      for (let col = sp.from; col <= sp.to; col++) {
        const cw = ws.getColumn(col).width;
        w += (cw && cw > 0 ? cw : 8.43);
      }
      const lines = Math.max(1, Math.ceil(visual / Math.max(20, w)));
      const need = lines * 15 + 6;
      if (!ws.getRow(r).height || ws.getRow(r).height < need) ws.getRow(r).height = need;
    } catch (_) { /* 合并失败就保持单格，不影响内容 */ }
  }
}

async function split(file, opts = {}, onProgress) {
  const report = typeof onProgress === 'function' ? onProgress : (opts && typeof opts.onProgress === 'function' ? opts.onProgress : null);
  const say = (percent, text) => { if (report) { try { report(percent, text); } catch (_) {} } };
  say(2, '正在读取表格结构，识别专员名单…');
  const info = await analyze(file);
  if (!info.ok) return info;
  say(15, `已识别 ${info.people.length} 位专员，开始拆分成一人一份…`);
  const desktop = opts.desktopDir || path.join(require('os').homedir(), 'Desktop');
  const base = path.basename(file, path.extname(file));
  const folderName = `薪资拆分_${base}`;
  const folder = path.join(desktop, folderName);
  fs.mkdirSync(folder, { recursive: true });
  // 先写到临时目录，全部生成成功后再替换旧文件：
  // 中途出错不会把文件夹里已有的成果清空；旧文件被 WPS/Excel 打开占用时只跳过那一份并报告
  const stage = path.join(folder, `.staging_${Date.now()}`);
  fs.mkdirSync(stage, { recursive: true });

  const wb0 = await loadWorkbook(file);
  const { salary, detail } = detectSheets(wb0);
  const salaryHeaders = salary ? salary.headers : [];
  const detailHeaders = detail ? detail.headers : [];
  const detailNameIdx = detail ? idxOf(detailHeaders, [/^招聘专员$/, /招聘专员/, /^专员$/, /专员/], [/属性|提成/]) : -1;
  const rightNameIdx = detail ? idxOf(detailHeaders, [/^专员$/, /专员/], [/属性|提成|提成金额/]) : -1;
  const salaryNameIdx = idxOf(salaryHeaders, [/^姓名$/, /姓名/]);
  const monthLabel = info.month ? `${info.month}月` : '';
  const files = [];
  const warnings = [];   // 完整性校验提示：拆出的条数与源表统计不一致时绝不悄悄交付
  if (info.formulaGaps > 0) {
    warnings.push(`源表有 ${info.formulaGaps} 个公式单元格没有计算结果（常见于 WPS 导出后未重算），相关金额可能为空；请先在源表重新计算并保存后再拆分`);
  }

  const totalPeople = Math.max(1, info.people.length);
  for (let pi = 0; pi < info.people.length; pi++) {
    const p = info.people[pi];
    say(16 + Math.round((pi / totalPeople) * 70), `正在拆分 ${p.name}（${pi + 1}/${info.people.length}）…`);
    const wb = await loadWorkbook(file);
    const { salary: sal, detail: det } = detectSheets(wb);

    // 纯明细表：只保留表头 + 该专员的行，原表格式与日期格式保留
    if (info.mode === 'detail') {
      const dWs = det.ws;
      const key = nameNorm(p.name);
      // 必须按行号逐行判断（不能用 eachRow 只遍历非空行）：
      // 源表表头下方若夹着整行空白（比如导表时多出的空行），那些行不属于任何人，
      // 只遍历有值的行会让它们躲过删除，拆出来就出现表头下空几行的现象。
      const keepRows = [];
      for (let r = 1; r <= det.headerRow; r++) keepRows.push(r);
      for (let r = det.headerRow + 1; r <= dWs.rowCount; r++) {
        const n = nameNorm(val(dWs.getRow(r).getCell(detailNameIdx + 1)));
        if (n === key) keepRows.push(r);
      }
      const dataMerges = Object.keys(dWs._merges || {}).map(k => dWs._merges[k]).filter(m => m && m.bottom > det.headerRow);
      if (!dataMerges.length) {
        // 数据区没有合并单元格：整表压缩一次完成（大表拆分从分钟级降到秒级）
        compactRows(dWs, keepRows);
      } else {
        // 数据区有合并单元格时仍走删行逻辑（合并区需要随删行 unmerge）
        const keepSet = new Set(keepRows);
        const delRows = [];
        for (let r = det.headerRow + 1; r <= dWs.rowCount; r++) if (!keepSet.has(r)) delRows.push(r);
        removeRows(dWs, delRows);
      }
      // 完整性校验：拆出的明细条数必须等于分析阶段统计的条数
      const actualRows = Math.max(0, dWs.rowCount - det.headerRow);
      if (actualRows !== p.detailCount) {
        warnings.push(`「${p.name}」明细条数与源表不一致：源表 ${p.detailCount} 条，拆出 ${actualRows} 条`);
      }
      if (actualRows > p.detailCount) {
        // 多出来说明有行没被清理干净，中止拆分（临时目录丢弃，原有成果不动），绝不把错表交出去
        try { fs.rmSync(stage, { recursive: true, force: true }); } catch (_) {}
        return { ok: false, error: `拆分校验失败：「${p.name}」应保留 ${p.detailCount} 行，实际残留 ${actualRows} 行，已中止，原文件未改动` };
      }
      const outName = safeFileName(`${p.name}${monthLabel ? '_' + monthLabel : ''}${detailKindLabel(file)}.xlsx`);
      const outPath = path.join(stage, outName);
      await wb.xlsx.writeFile(outPath);
      files.push({ name: p.name, file: outName, path: outPath, detailCount: p.detailCount });
      continue;
    }

    // 工资表：保留标题+表头、该专员的行、以及合计行之后的说明；删掉其他专员与合计行
    const sWs = sal.ws;
    const keep = new Set([p.salaryRow]);
    const delSalary = [];
    for (let r = sal.headerRow + 1; r <= info.dataEnd; r++) if (!keep.has(r)) delSalary.push(r);
    // 合计行及空行（dataEnd 之后到说明之前）
    let notesStart = sWs.rowCount + 1;
    for (let r = info.dataEnd + 1; r <= sWs.rowCount; r++) {
      const row = sWs.getRow(r);
      const texts = [];
      row.eachCell({ includeEmpty: false }, c => { const t = norm(val(c)); if (t) texts.push(t); });
      if (!texts.length) continue;
      if (/^合计|^总计/.test(texts[0])) continue;   // 合计行不要
      notesStart = r; break;
    }
    for (let r = info.dataEnd + 1; r < notesStart; r++) delSalary.push(r);
    removeRows(sWs, delSalary);
    // 去掉合计行：delSalary 已包含 dataEnd+1..notesStart-1（合计行在 dataEnd+1）
    // 说明行每格都复制了同一段文字、还重复好几行 → 只留一份
    collapseRepeatedNotes(sWs, sal.headerRow + 2);
    // 标题加上专员名，方便本人一眼看到（只有第 1 行确实是标题行时才改；表头在第 1 行时别把列名改掉）
    if (sal.headerRow > 1) {
      try {
        const a1 = sWs.getRow(1).getCell(1);
        a1.value = `${val(a1)}（${p.name}）`;
      } catch (_) {}
    }

    // 明细表：左侧回款明细 + 右侧「专员提成」小表，两张表按行错位，要分别只留本人行
    if (det && detailNameIdx >= 0) {
      const dWs = det.ws;
      const key = nameNorm(p.name);
      const mainCols = Math.max(detailHeaders.filter(Boolean).length, detailNameIdx + 1);
      // 找右侧提成表：表头行里出现「专员」的那一列
      let right = null;
      for (let r = 1; r <= Math.min(4, dWs.rowCount) && !right; r++) {
        dWs.getRow(r).eachCell({ includeEmpty: false }, (c, i) => {
          if (!right && i > mainCols && norm(val(c)) === '专员') right = { nameCol: i, headerRow: r };
        });
      }
      const delDetail = [];
      for (let r = det.headerRow + 1; r <= dWs.rowCount; r++) {
        const row = dWs.getRow(r);
        const left = nameNorm(val(row.getCell(detailNameIdx + 1)));
        const rightName = right ? nameNorm(val(row.getCell(right.nameCol))) : '';
        const isRightHeader = right && r === right.headerRow;
        if (left === key || rightName === key || isRightHeader) continue;
        delDetail.push(r);
      }
      removeRows(dWs, delDetail);
      // 清掉交叉残留：本人左表行右侧别挂着别人的提成；本人提成行左侧别带出别人的回款
      for (let r = det.headerRow + 1; r <= dWs.rowCount; r++) {
        const row = dWs.getRow(r);
        const left = nameNorm(val(row.getCell(detailNameIdx + 1)));
        const rightName = right ? nameNorm(val(row.getCell(right.nameCol))) : '';
        const isRightHeader = right && r === right.headerRow;
        // 右侧提成小表的表头行（专员/达达兼职…）恰好和左侧第一位的数据共用一行：
        // 表头行只代表右侧列，左侧该是谁的数据还得按姓名判断，不能整行清空
        // （杜文欣的「北京 王鑫」那条就是被这里误清掉的）
        if (left !== key) {
          for (let c = 1; c <= mainCols; c++) { try { row.getCell(c).value = null; } catch (_) {} }
        }
        if (right && !isRightHeader && rightName !== key) {
          for (let c = right.nameCol; c <= dWs.columnCount; c++) { try { row.getCell(c).value = null; } catch (_) {} }
        }
      }
    }

    const outName = safeFileName(`${p.name}${monthLabel ? '_' + monthLabel : ''}工资及明细.xlsx`);
    const outPath = path.join(stage, outName);
    await wb.xlsx.writeFile(outPath);
    files.push({ name: p.name, file: outName, path: outPath, detailCount: p.detailCount });
  }

  say(88, '各专员的表格已生成，正在写入桌面文件夹…');
  // 拆分明细时，未填招聘专员的行单独留档（附带原始行号，方便回原表核对）
  if (info.mode === 'detail' && info.blankRows && info.blankRows.length) {
    try {
      const wbEx = await loadWorkbook(file);
      const { detail: detEx } = detectSheets(wbEx);
      const wsEx = detEx.ws;
      const keep = new Set(info.blankRows);
      const delEx = [];
      // 同样按行号全遍历，连同夹在中间的空白行一起删掉
      for (let r = detEx.headerRow + 1; r <= wsEx.rowCount; r++) {
        if (!keep.has(r)) delEx.push(r);
      }
      removeRows(wsEx, delEx);
      const colNum = wsEx.columnCount || 20;
      wsEx.getRow(detEx.headerRow).getCell(colNum + 1).value = '原表行号';
      info.blankRows.slice().sort((a, b) => a - b).forEach((rowNum, i) => {
        wsEx.getRow(detEx.headerRow + 1 + i).getCell(colNum + 1).value = rowNum;
      });
      const exName = safeFileName(`异常记录_未填招聘专员${monthLabel ? '_' + monthLabel : ''}.xlsx`);
      const exPath = path.join(stage, exName);
      await wbEx.xlsx.writeFile(exPath);
      files.push({ name: '异常记录（未填招聘专员）', file: exName, path: exPath, detailCount: info.blankRows.length });
    } catch (_) { /* 异常记录写不出来不影响正常拆分 */ }
  }

  // 替换到正式目录；被占用的旧文件无法覆盖，保留旧版并单独报告
  const locked = [];
  const written = [];
  const expected = new Set(files.map(f => f.file));
  for (const it of files) {
    const target = path.join(folder, it.file);
    try {
      fs.renameSync(it.path, target);
      it.path = target;
      written.push(it);
    } catch (e) {
      if (['EBUSY', 'EPERM', 'EACCES'].includes(e.code)) {
        locked.push({ name: it.name, file: it.file });
        try { fs.unlinkSync(it.path); } catch (_) {}
      } else {
        try { fs.rmSync(stage, { recursive: true, force: true }); } catch (_) {}
        throw e;
      }
    }
  }
  // 清掉目录里不属于本次拆分的旧 xlsx（~$ 锁文件不动；被占用的删不掉就留着）
  for (const f of fs.readdirSync(folder)) {
    if (!/\.xlsx$/i.test(f) || /^~\$/.test(f) || expected.has(f)) continue;
    try { fs.unlinkSync(path.join(folder, f)); } catch (_) {}
  }
  try { fs.rmSync(stage, { recursive: true, force: true }); } catch (_) {}
  say(100, '拆分完成');

  return {
    ok: true, folder, count: written.length, total: files.length, locked,
    month: info.month, group: info.group, warnings,
    files: written.map(x => ({ name: x.name, file: x.file, path: x.path, detailCount: x.detailCount }))
  };
}

module.exports = { analyze, split };
