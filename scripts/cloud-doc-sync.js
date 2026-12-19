#!/usr/bin/env node
/**
 * 把金山文档 read_file 返回的 markdown 表格转成本地 xlsx。
 * 用法：node scripts/cloud-doc-sync.js <input.md> <output.xlsx>
 * 只按 "## sheet名" 分工作表、按 "| ... |" 拆行列，保留单元格原文（<br/> 还原成换行）。
 */
const fs = require('fs');
const ExcelJS = require('exceljs');

function unescape(s) {
  return String(s == null ? '' : s)
    .replace(/\\u003c/gi, '<')
    .replace(/\\u003e/gi, '>')
    .replace(/\\u0026/gi, '&')
    .replace(/<br\s*\/?>/gi, '\n')
    .trim();
}

function splitRow(line) {
  let s = line.trim();
  if (s.startsWith('|')) s = s.slice(1);
  if (s.endsWith('|')) s = s.slice(0, -1);
  return s.split('|').map(unescape);
}

function isSeparator(line) {
  // 整行只能由 |、空格、冒号、横线组成；不能只看开头，
  // 否则「|  | 张三 | 昌平区:XX路1-1 |」这种数据行会被误跳过
  return /^[\s|:\-]+$/.test(line) && /-/.test(line);
}

function main() {
  const [src, dst] = process.argv.slice(2);
  if (!src || !dst) throw new Error('用法：node scripts/cloud-doc-sync.js <input.md> <output.xlsx>');
  const text = fs.readFileSync(src, 'utf8');
  const wb = new ExcelJS.Workbook();
  let ws = null, row = 0;
  for (const raw of text.split(/\r?\n/)) {
    const line = raw.trim();
    const m = line.match(/^##\s+(.+)$/);
    if (m) {
      ws = wb.addWorksheet(m[1].replace(/[\\/:*?[\]]/g, '_').slice(0, 31) || 'Sheet');
      row = 0;
      continue;
    }
    if (!ws || !line.startsWith('|') || isSeparator(line)) continue;
    const cells = splitRow(line);
    row++;
    cells.forEach((v, i) => { if (v !== '') ws.getCell(row, i + 1).value = v; });
  }
  if (!wb.worksheets.length) throw new Error('markdown 里没有找到 "## 工作表名" 和表格');
  fs.mkdirSync(require('path').dirname(dst), { recursive: true });
  return wb.xlsx.writeFile(dst).then(() => {
    console.log(`已同步 ${wb.worksheets.length} 个工作表 → ${dst}`);
  });
}

main().catch(e => { console.error('同步失败：' + e.message); process.exit(1); });
