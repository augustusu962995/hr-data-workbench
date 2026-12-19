// 表格读取器（core/excelload.js）回归测试：格式兼容、WPS 清洗、缓存、友好报错
// 运行：node scripts/test-parser.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const ExcelJS = require('exceljs');
const { loadWorkbook, sanitizeWorksheetXml } = require('../core/excelload');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}
function cellv(ws, r, c) { return ws.getRow(r).getCell(c).value; }

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'parser_test_'));
  try {
    // 1. 正常 xlsx
    {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.addRow(['序号', '姓名', '城市']);
      ws.addRow([1, '张三', '重庆']);
      ws.addRow([2, '李四', '九江']);
      const f = path.join(tmp, 'normal.xlsx');
      await wb.xlsx.writeFile(f);
      const wb2 = await loadWorkbook(f);
      ok(wb2.worksheets.length === 1 && wb2.worksheets[0].rowCount === 3 && cellv(wb2.worksheets[0], 2, 2) === '张三', 'normal xlsx load');
    }

    // 2. sanitizeWorksheetXml：空 <v></v> 不算数据；大 dimension/autoFilter 收缩；空样式行裁掉
    {
      const xml = '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + '<dimension ref="A1:U1048576"/>'
        + '<sheetData>'
        + '<row r="1"><c r="A1" t="inlineStr"><is><t>姓名</t></is></c></row>'
        + '<row r="2"><c r="A2"><v>1</v></c></row>'
        + '<row r="3"><c r="A3"><v></v></c></row>'
        + '<row r="4" s="1" customFormat="1"/>'
        + '<row r="100"><c r="A100" s="2"/></row>'
        + '</sheetData><autoFilter ref="A1:U1048404"/></worksheet>';
      const out = sanitizeWorksheetXml(xml);
      ok(!out.includes('r="4"') && !out.includes('r="100"'), 'sanitize drops trailing empty rows');
      ok(out.includes('<dimension ref="A1:U2"/>') && out.includes('<autoFilter ref="A1:U2"/>'), 'sanitize shrinks dimension & autoFilter to row 2 (empty <v></v> ignored)');
      ok(out.includes('r="1"') && out.includes('r="2"') && !out.includes('r="3"'), 'sanitize keeps row1/2 and drops <v></v> row 3');
    }

    // 3. 缓存：同一文件重复读，内容改后按 mtime 失效
    {
      const f = path.join(tmp, 'cache.xlsx');
      const mk = async (name) => { const wb = new ExcelJS.Workbook(); const ws = wb.addWorksheet('S'); ws.addRow(['姓名']); ws.addRow([name]); await wb.xlsx.writeFile(f); };
      await mk('甲');
      const a = await loadWorkbook(f);
      ok(cellv(a.worksheets[0], 2, 1) === '甲', 'cache first read');
      await new Promise(r => setTimeout(r, 30));
      await mk('乙');
      const t = new Date(Date.now() + 2000); fs.utimesSync(f, t, t);
      const b = await loadWorkbook(f);
      ok(cellv(b.worksheets[0], 2, 1) === '乙', 'cache invalidates after file change');
    }

    // 4. CSV：GBK + UTF-16LE + Tab / 分号分隔
    {
      const gbk = path.join(tmp, 'gbk.csv');
      const gbkText = Buffer.from([0xd0, 0xf2, 0xba, 0xc5, 0x2c, 0xd0, 0xd5, 0xc3, 0xfb, 0x2c, 0xb3, 0xc7, 0xca, 0xd0, 0x0a,
        0x31, 0x2c, 0xd5, 0xc5, 0xc8, 0xfd, 0x2c, 0xd6, 0xd8, 0xc7, 0xec, 0x0a]); // 序号,姓名,城市\n1,张三,重庆\n（GBK 字节）
      fs.writeFileSync(gbk, gbkText);
      const wb1 = await loadWorkbook(gbk);
      ok(wb1.worksheets[0].rowCount === 2 && cellv(wb1.worksheets[0], 2, 2) === '张三' && cellv(wb1.worksheets[0], 2, 3) === '重庆', 'CSV GBK decoding');

      const u16 = path.join(tmp, 'u16.csv');
      fs.writeFileSync(u16, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('序号\t姓名\r\n1\t李四\r\n', 'utf16le')]));
      const wb2 = await loadWorkbook(u16);
      ok(wb2.worksheets[0].rowCount === 2 && cellv(wb2.worksheets[0], 2, 1) === 1 && cellv(wb2.worksheets[0], 2, 2) === '李四', 'CSV UTF-16LE + TSV tab');

      const semi = path.join(tmp, 'semi.csv');
      fs.writeFileSync(semi, '姓名;城市\n王五;天津\n', 'utf8');
      const wb3 = await loadWorkbook(semi);
      ok(wb3.worksheets[0].rowCount === 2 && cellv(wb3.worksheets[0], 2, 2) === '天津', 'CSV semicolon delimiter');
    }

    // 5. 假 xls（HTML 表格）
    {
      const html = '<html><body><table><tr><th>姓名</th><th>城市</th></tr><tr><td>赵六</td><td>北京</td></tr></table></body></html>';
      const f = path.join(tmp, 'export.xls');
      fs.writeFileSync(f, html, 'utf8');
      const wb = await loadWorkbook(f);
      ok(wb.worksheets.length >= 1 && cellv(wb.worksheets[0], 1, 1) === '姓名' && cellv(wb.worksheets[0], 2, 2) === '北京', 'HTML fake-xls parsing');
    }

    // 6. 加密 OLE 容器（xlsx 加密码）
    {
      const enc = Buffer.alloc(4096);
      Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(enc, 0);
      Buffer.from('EncryptedPackage', 'utf16le').copy(enc, 512);
      const f = path.join(tmp, 'locked.xlsx');
      fs.writeFileSync(f, enc);
      let msg = '';
      try { await loadWorkbook(f); } catch (e) { msg = e.message; }
      ok(/密码/.test(msg), 'encrypted xlsx detected with friendly message');
    }

    // 7. 损坏 / 空 / 不存在文件
    {
      const bad = path.join(tmp, 'bad.xlsx');
      fs.writeFileSync(bad, 'this is definitely not an excel file');
      let msg = '';
      try { await loadWorkbook(bad); } catch (e) { msg = e.message; }
      ok(/不是有效|损坏|读取表格失败|密码/.test(msg), 'corrupt file friendly error');

      const empty = path.join(tmp, 'empty.xlsx');
      fs.writeFileSync(empty, Buffer.alloc(0));
      msg = '';
      try { await loadWorkbook(empty); } catch (e) { msg = e.message; }
      ok(/文件是空的/.test(msg), 'empty file friendly error');

      msg = '';
      try { await loadWorkbook(path.join(tmp, 'nope.xlsx')); } catch (e) { msg = e.message; }
      ok(/找不到文件/.test(msg), 'missing file friendly error');
    }

    // 8. 真实 11 月表（存在才测）
    {
      const real = 'C:/Users/Administrator/Desktop/11月骑手达标明 细（渌源达+派珩+冠兴+准点达+专员）-王海洋.xlsx';
      if (fs.existsSync(real)) {
        const w1 = await loadWorkbook(real);
        const w2 = await loadWorkbook(real);
        ok(w1.worksheets[0].rowCount === 115 && w2.worksheets[0].rowCount === 115 && w2.worksheets[0].getRow(2).getCell(3).value === '杜文欣', 'real month table double load');
      } else {
        console.log('  SKIP real month table (file not found)');
      }
    }
  } finally {
    try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
  }
  console.log(`\nPARSER RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
