// 统一的工作簿读取入口
// 支持的输入：
//   .xlsx / .xlsm     Excel 2007+（ZIP/OOXML）
//   .xls              Excel 97-2004（BIFF8，OLE 容器）
//   .csv / .tsv/.txt  纯文本表格（自动识别 UTF-8 / UTF-16 / GB18030 与 Tab/分号分隔）
//   系统导出的「假 xls」  HTML 表格 / SpreadsheetML 2003（先经 SheetJS 转成 xlsx 内存流）
// 读前清洗：
//   WPS 导出的 sheet 常带整列条件格式/筛选，dimension 与空样式行一直到第 1048576 行，
//   筛选范围甚至是 A1:U1048404，还带 workbook.xml 里的 _FilterDatabase 定义名；
//   直接交给 ExcelJS 会为 100 万行建对象（2GB+ 内存 / OOM）。先裁 XML 再读。
// 错误提示：
//   文件不存在、被占用、空文件、已加密、损坏/不是表格、无工作表，统一转成中文可操作提示。
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

function pad2(n) { return String(n).padStart(2, '0'); }
function baseName(file) { return path.basename(String(file || '')); }

class WorkbookLoadError extends Error {
  constructor(message) {
    super(message);
    this.name = 'WorkbookLoadError';
    this.userFacing = true;
  }
}
function fail(message) { throw new WorkbookLoadError(message); }

/* ---------------- 文件类型嗅探 ---------------- */

function isOleBuffer(buf) {
  return !!buf && buf.length >= 8 &&
    buf[0] === 0xd0 && buf[1] === 0xcf && buf[2] === 0x11 && buf[3] === 0xe0 &&
    buf[4] === 0xa1 && buf[5] === 0xb1 && buf[6] === 0x1a && buf[7] === 0xe1;
}
function isZipBuffer(buf) {
  return !!buf && buf.length >= 4 && buf[0] === 0x50 && buf[1] === 0x4b &&
    ((buf[2] === 0x03 && buf[3] === 0x04) || (buf[2] === 0x05 && buf[3] === 0x06) || (buf[2] === 0x07 && buf[3] === 0x08));
}
// 老式 OLE 容器里出现 EncryptedPackage / EncryptionInfo 说明是加密的 xlsx（不是老 xls）
function isEncryptedOle(buf) {
  if (!isOleBuffer(buf)) return false;
  try {
    const ascii = buf.toString('latin1');
    if (/EncryptedPackage|EncryptionInfo/.test(ascii)) return true;
    const u16 = buf.toString('utf16le');
    return /EncryptedPackage|EncryptionInfo/.test(u16);
  } catch (_) { return false; }
}
function isMarkupBuffer(buf) {
  if (!buf || !buf.length) return false;
  let i = 0;
  // 跳过 BOM 与空白
  if (buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) i = 3;
  while (i < buf.length && (buf[i] === 0x20 || buf[i] === 0x09 || buf[i] === 0x0a || buf[i] === 0x0d)) i++;
  return i < buf.length && buf[i] === 0x3c; // '<'
}

function isCsv(file) {
  return /\.(csv|tsv|txt)$/i.test(String(file || ''));
}
function isLegacyXls(file) {
  try {
    const fd = fs.openSync(file, 'r');
    const buf = Buffer.alloc(8);
    fs.readSync(fd, buf, 0, 8, 0);
    fs.closeSync(fd);
    return buf[0] === 0xd0 && buf[1] === 0xcf && buf[2] === 0x11 && buf[3] === 0xe0;
  } catch (_) {
    return /\.xls$/i.test(String(file || ''));
  }
}

/* ---------------- 文本解码（CSV / HTML / XML 表格） ---------------- */

function decodeTextBuffer(buf) {
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) {
    return buf.slice(2).toString('utf16le');
  }
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) {
    const swapped = Buffer.from(buf.slice(2));
    if (swapped.length % 2 === 1) return swapped.slice(0, swapped.length - 1).swap16().toString('utf16le');
    return swapped.swap16().toString('utf16le');
  }
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    return buf.slice(3).toString('utf8');
  }
  const asUtf8 = buf.toString('utf8');
  if (!asUtf8.includes('\ufffd')) return asUtf8;
  // 出现替换字符说明不是 UTF-8：Excel / WPS 导出的中文 CSV 多半是 GBK/GB18030
  try {
    return new TextDecoder('gb18030').decode(buf);
  } catch (_) {
    try {
      return new TextDecoder('gbk').decode(buf);
    } catch (_2) { return null; }
  }
}

function normalizeDateCells(wb) {
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    if (!ws) continue;
    for (const addr of Object.keys(ws)) {
      if (addr.charAt(0) === '!') continue;
      const cell = ws[addr];
      if (!cell || !(cell.v instanceof Date)) continue;
      // cellDates 生成的是本地零点的 Date，按本地日期取值，避免时区偏移「差一天」
      cell.t = 's';
      cell.v = `${cell.v.getFullYear()}-${pad2(cell.v.getMonth() + 1)}-${pad2(cell.v.getDate())}`;
      delete cell.w;
      delete cell.z;
    }
  }
}

let _XLSX = null;
function sheetjs() {
  if (!_XLSX) _XLSX = require('xlsx');
  return _XLSX;
}

// CSV / TSV / 导出的 TXT：按 BOM/编码解码后交给 SheetJS（自动识别 , ; Tab）
function csvToXlsxBuffer(buf) {
  const XLSX = sheetjs();
  if (!buf || !buf.length) fail('文件是空的（0 字节），没有可读取的内容');
  const text = decodeTextBuffer(buf);
  let wb;
  if (text != null) {
    wb = XLSX.read(text, { type: 'string', cellDates: true, raw: false });
  } else {
    wb = XLSX.read(buf, { type: 'buffer', cellDates: true, raw: false, codepage: 936 });
  }
  normalizeDateCells(wb);
  if (!wb.SheetNames || !wb.SheetNames.length) fail('文本表格里没有识别到任何列或行');
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

// Excel 97-2004（BIFF）通过 SheetJS 转成 xlsx 内存流
function legacyXlsToXlsxBuffer(buf) {
  const XLSX = sheetjs();
  let wb;
  try {
    wb = XLSX.read(buf, { type: 'buffer', cellDates: true, cellNF: false });
  } catch (e) {
    const msg = String((e && e.message) || e);
    if (/password|encrypt/i.test(msg)) fail('表格已设置密码保护，请先在 WPS / Excel 里取消密码后再试');
    fail(`老式 .xls 表格解析失败（${msg}）。请用 WPS / Excel 打开后另存为 .xlsx 再试`);
  }
  normalizeDateCells(wb);
  if (!wb.SheetNames || !wb.SheetNames.length) fail('老式 .xls 表格里没有读到工作表，文件可能已损坏或带有密码保护');
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

// 某些系统导出的「假 .xls / .xml」实际是 HTML 表格或 SpreadsheetML 2003
function markupToXlsxBuffer(buf) {
  const XLSX = sheetjs();
  const text = decodeTextBuffer(buf);
  if (text == null) fail('无法识别该文本编码，请用 WPS / Excel 打开后另存为 .xlsx');
  let wb;
  try {
    wb = XLSX.read(text, { type: 'string', cellDates: true, raw: false });
  } catch (e) {
    fail('文件看起来像网页/XML 格式的表格，但没能解析出来。请用 WPS / Excel 打开后另存为 .xlsx 再试');
  }
  normalizeDateCells(wb);
  if (!wb.SheetNames || !wb.SheetNames.some(n => wb.Sheets[n] && Object.keys(wb.Sheets[n]).some(k => k.charAt(0) !== '!'))) {
    fail('文件是网页/XML 格式的表格，但没有读到数据。请用 WPS / Excel 打开后另存为 .xlsx 再试');
  }
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

/* ---------------- WPS 超长筛选区清洗 ---------------- */

// 有内容单元格：内联字符串 / 非空 <v> / 任意 <f> 公式。空 <v></v> 不算数据。
const DATA_CELL_RE = /<is\b[^>]*>[\s\S]*?<\/is>|<v\b[^>]*>\s*[^<\s][^<]*<\/v>|<f\b[^>]*>/;
const ROW_RE = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;

function sanitizeWorksheetXml(xml) {
  let changed = false;
  let lastDataRow = 0;
  ROW_RE.lastIndex = 0;
  let m;
  while ((m = ROW_RE.exec(xml))) {
    const rm = /\br="(\d+)"/.exec(m[1] || '');
    if (!rm) continue;
    const body = m[2] || '';
    if (body && DATA_CELL_RE.test(body)) lastDataRow = Math.max(lastDataRow, Number(rm[1]));
  }
  if (!lastDataRow) return xml;

  // 删掉最后一个有值的行之后的所有空样式行
  ROW_RE.lastIndex = 0;
  const out = xml.replace(ROW_RE, (all, attrs, body) => {
    const rm = /\br="(\d+)"/.exec(attrs || '');
    if (!rm) return all;
    return Number(rm[1]) > lastDataRow ? '' : all;
  });
  if (out !== xml) changed = true;

  // dimension 收到实际行
  let xml2 = out.replace(/(<dimension\b[^>]*?\bref=")([A-Z]+\d+):([A-Z]+)\d+("[^>]*>)/, (all, pre, start, rightCol, post) => {
    changed = true;
    return `${pre}${start}:${rightCol}${lastDataRow}${post}`;
  });
  // autoFilter 的 ref 也收到实际行（否则 ExcelJS 会按 100 万行展开）
  xml2 = xml2.replace(/(<autoFilter\b[^>]*?\bref=")([A-Z]+\d+):([A-Z]+)\d+("[^>]*>)/, (all, pre, start, rightCol, post) => {
    changed = true;
    return `${pre}${start}:${rightCol}${lastDataRow}${post}`;
  });
  return changed ? xml2 : xml;
}

async function sanitizeXlsxBuffer(buffer) {
  try {
    if (!isZipBuffer(buffer)) return buffer;
    const JSZip = require('jszip');
    const zip = await JSZip.loadAsync(buffer);
    const names = Object.keys(zip.files).filter(n => /^xl\/worksheets\/[^/]+\.xml$/i.test(n));
    let changed = false;
    for (const name of names) {
      const xml = await zip.files[name].async('string');
      const fixed = sanitizeWorksheetXml(xml);
      if (fixed !== xml) { zip.file(name, fixed); changed = true; }
    }
    // WPS 会把筛选范围写进 workbook.xml 的 _FilterDatabase 定义名（Sheet1!$A$1:$U$1048404），
    // ExcelJS 读到它会真的按 104 万行展开筛选区，直接吃掉 2GB 内存；删掉即可，工作表里的 autoFilter 已保留
    if (zip.files['xl/workbook.xml']) {
      const wbXml = await zip.files['xl/workbook.xml'].async('string');
      const fixedWb = wbXml.replace(/<definedName\b[^>]*name="(?:_xlnm\.)?_FilterDatabase"[^>]*(?:\/>|>[\s\S]*?<\/definedName>)/g, '');
      if (fixedWb !== wbXml) { zip.file('xl/workbook.xml', fixedWb); changed = true; }
    }
    if (!changed) return buffer;
    return await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  } catch (_) {
    return buffer;
  }
}

/* ---------------- 预处理结果缓存 ----------------
   拆分时源表会被 loadWorkbook 反复读取（每个专员一次，10 人就是 10 次），
   每次都重新读盘 + 解压/压缩 ZIP + SheetJS 转换纯属浪费。按「路径+修改时间+大小」
   缓存清洗后的 xlsx 内存流，文件一变缓存自动失效；Worker 线程之间互不共享，安全。 */
const preparedCache = new Map();
const CACHE_MAX_ENTRIES = 3;
const CACHE_MAX_TOTAL = 192 * 1024 * 1024;
const CACHE_MAX_SINGLE = 128 * 1024 * 1024;

function cacheGet(key) {
  if (!preparedCache.has(key)) return null;
  const hit = preparedCache.get(key);
  // 重新插入实现 LRU
  preparedCache.delete(key);
  preparedCache.set(key, hit);
  return hit.buf;
}
function cacheSet(key, buf) {
  if (!buf || buf.length > CACHE_MAX_SINGLE) return;
  if (preparedCache.has(key)) preparedCache.delete(key);
  preparedCache.set(key, { buf });
  let total = 0;
  for (const v of preparedCache.values()) total += v.buf.length;
  while (preparedCache.size > CACHE_MAX_ENTRIES || total > CACHE_MAX_TOTAL) {
    const oldest = preparedCache.keys().next().value;
    if (oldest === undefined || (preparedCache.size === 1 && oldest === key)) break;
    total -= preparedCache.get(oldest).buf.length;
    preparedCache.delete(oldest);
  }
}

/** 把任意输入文件转成「已清洗的 xlsx buffer」（带缓存） */
async function prepareXlsxBuffer(file, st) {
  const abs = path.resolve(file);
  const key = `${abs}|${st.mtimeMs}|${st.size}`;
  const cached = cacheGet(key);
  if (cached) return cached;

  let raw;
  try {
    raw = fs.readFileSync(file);
  } catch (e) {
    if (e.code === 'EBUSY' || e.code === 'EPERM' || e.code === 'EACCES') {
      fail(`文件正被其他程序占用或没有读取权限：${baseName(file)}，请先关闭 WPS / Excel 后重试`);
    }
    fail(`无法读取文件：${baseName(file)}（${e.code || e.message}）`);
  }

  let out;
  try {
    if (isCsv(file)) {
      out = await sanitizeXlsxBuffer(csvToXlsxBuffer(raw));
    } else if (isEncryptedOle(raw)) {
      fail('表格已设置密码保护，请先在 WPS / Excel 里取消密码后再试');
    } else if (isOleBuffer(raw)) {
      out = await sanitizeXlsxBuffer(legacyXlsToXlsxBuffer(raw));
    } else if (isZipBuffer(raw)) {
      out = await sanitizeXlsxBuffer(raw);
    } else if (isMarkupBuffer(raw)) {
      out = await sanitizeXlsxBuffer(markupToXlsxBuffer(raw));
    } else {
      // 未知格式：仍交给 ExcelJS 尝试，失败时给出可理解的中文错误
      out = await sanitizeXlsxBuffer(raw);
    }
  } catch (e) {
    if (e instanceof WorkbookLoadError) throw e;
    fail(`读取表格失败：${baseName(file)}（${(e && e.message) || e}）`);
  }
  cacheSet(key, out);
  return out;
}

function explainLoadError(file, e) {
  const name = baseName(file);
  const msg = String((e && e.message) || e);
  if (/password|encrypt/i.test(msg)) return '表格已设置密码保护，请先在 WPS / Excel 里取消密码后再试';
  if (/central directory|zip|end of central|invalid|corrupt|signature/i.test(msg)) {
    return `文件不是有效的 Excel 表格，或者已经损坏：${name}。请用 WPS / Excel 打开确认，另存为 .xlsx 后重试`;
  }
  if (/not supported|unsupported|unknown/i.test(msg)) {
    return `暂不支持这种表格格式：${name}。请另存为 .xlsx 后再试`;
  }
  return `读取表格失败：${name}（${msg}）`;
}

/** 读工作簿，自动兼容 .xlsx / .xlsm / .xls / .csv / 网页或 XML 导出的「假 xls」 */
async function loadWorkbook(file) {
  const f = String(file || '');
  if (!f) fail('没有传入文件路径');
  let st;
  try {
    st = fs.statSync(f);
  } catch (e) {
    if (e.code === 'ENOENT') fail(`找不到文件：${baseName(f)}（可能已被移动或删除）`);
    fail(`无法访问文件：${baseName(f)}（${e.code || e.message}）`);
  }
  if (!st.isFile()) fail(`这不是一个文件：${baseName(f)}`);
  if (st.size === 0) fail(`文件是空的（0 字节）：${baseName(f)}`);

  const buffer = await prepareXlsxBuffer(f, st);
  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.load(buffer);
  } catch (e) {
    fail(explainLoadError(f, e));
  }
  if (!wb.worksheets || !wb.worksheets.length) {
    fail(`没有读到任何工作表：${baseName(f)}。文件可能是空表或仅含图表/图表页，请用 WPS / Excel 打开确认`);
  }
  return wb;
}

/** 扫描公式单元格的缓存结果：WPS 导出的表偶尔只有公式没有计算结果（<f> 无 <v>），
 *  读到的是空值；返回 { total, missing, samples } 供调用方提示用户先在源表重算保存。 */
function scanFormulaGaps(worksheetsOrWb) {
  const list = Array.isArray(worksheetsOrWb)
    ? worksheetsOrWb
    : (worksheetsOrWb && worksheetsOrWb.worksheets) || [];
  let total = 0, missing = 0;
  const samples = [];
  for (const ws of list) {
    if (!ws) continue;
    ws.eachRow({ includeEmpty: false }, (row, r) => {
      row.eachCell({ includeEmpty: false }, (c, ci) => {
        const v = c.value;
        if (v && typeof v === 'object' && !Array.isArray(v) && v.formula) {
          total++;
          if (v.result === undefined || v.result === null || v.result === '') {
            missing++;
            if (samples.length < 3) samples.push({ sheet: ws.name, row: r, col: ci });
          }
        }
      });
    });
  }
  return { total, missing, samples };
}

module.exports = { loadWorkbook, isLegacyXls, isCsv, sanitizeXlsxBuffer, sanitizeWorksheetXml, scanFormulaGaps, decodeText: decodeTextBuffer, WorkbookLoadError };
