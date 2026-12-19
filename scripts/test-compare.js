// 对比引擎回归：GBK CSV 解码、字段差异 / 工作簿逐格差异计数、大表对比性能预算
// 运行：node scripts/test-compare.js
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const ExcelJS = require('exceljs');
const { compare: tableCompare, readTable } = require('../core/tablediff');
const { compare: wbCompare } = require('../core/workbookdiff');

let pass = 0, failCount = 0;
function ok(cond, name, extra) {
  if (cond) { pass++; console.log('  PASS', name); }
  else { failCount++; console.log('  FAIL', name, extra === undefined ? '' : JSON.stringify(extra)); }
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'cmp_test_'));
  try {
    // 1. GBK 编码 CSV 读取不乱码
    {
      // “序号,姓名\r\n1,张三\r\n” 的 GBK 字节
      const gbk = Buffer.from([0xd0, 0xf2, 0xba, 0xc5, 0x2c, 0xd0, 0xd5, 0xc3, 0xfb, 0x0d, 0x0a, 0x31, 0x2c, 0xd5, 0xc5, 0xc8, 0xfd, 0x0d, 0x0a]);
      const f = path.join(tmp, 'gbk.csv');
      fs.writeFileSync(f, gbk);
      const t = await readTable(f);
      ok(t.rows[0][0] === '序号' && t.rows[0][1] === '姓名' && t.rows[1][1] === '张三', 'tablediff reads GBK CSV correctly', t.rows);
    }

    // 2. 生成 4000 行两张表：A 与 B 每 100 行第 12 列不同（共 40 处）
    const N = 4000, DIFF = 40;
    const mk = async (file, mutate) => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.addRow(['序号', '主管', '招聘专员', '专员属性', '城市', '主体', '责任人', '门店编号', '门店名称', '骑手ID', '姓名', '达标金额']);
      for (let i = 0; i < N; i++) {
        ws.addRow([i + 1, '王海洋', '专员' + (i % 10), '小象', '北京', '渌源达', '自营', 'SJ' + (i % 50), '站点' + (i % 50), 1000000 + i, '骑手' + i, (mutate && i % 100 === 0) ? 1 : 0]);
      }
      await wb.xlsx.writeFile(file);
    };
    const a = path.join(tmp, 'A.xlsx'), b = path.join(tmp, 'B.xlsx');
    await mk(a, false); await mk(b, true);

    let t0 = Date.now();
    const rt = await tableCompare(a, b, {});
    const tTable = Date.now() - t0;
    ok(rt.ok && rt.total === DIFF && rt.summary['字段不一致'] === DIFF, 'tablediff finds 40 field diffs', { total: rt.total, summary: rt.summary });

    t0 = Date.now();
    const rw = await wbCompare(a, b);
    const tWb = Date.now() - t0;
    ok(rw.ok && rw.summary['单元格不同'] === DIFF && rw.summary['工作表配对'] === 1, 'workbookdiff finds 40 changed cells', rw.summary);

    console.log(`  ${N} 行对比耗时：tablediff ${tTable}ms / workbookdiff ${tWb}ms`);
    ok(tTable <= 20000, 'tablediff performance budget (<= 20s)', tTable);
    ok(tWb <= 20000, 'workbookdiff performance budget (<= 20s)', tWb);

    // 3. 工作簿逐格对比：按文件名城市兜底配对（薪资方案 → 九江薪资方案）
    {
      const fam = path.join(tmp, '九江-小象超市薪资体系1.xlsx');
      const wb = new ExcelJS.Workbook(); const ws = wb.addWorksheet('薪资方案');
      ws.addRow(['站名', 'A']); ws.addRow(['九江一店', '1']); await wb.xlsx.writeFile(fam);
      const fbm = path.join(tmp, '南昌-小象超市薪资体系.xlsx');
      const wb2 = new ExcelJS.Workbook(); const ws2 = wb2.addWorksheet('九江薪资方案');
      ws2.addRow(['站名', 'A']); ws2.addRow(['九江一店', '2']); await wb2.xlsx.writeFile(fbm);
      const r = await wbCompare(fam, fbm);
      ok(r.ok && r.summary['工作表配对'] === 1 && r.summary['单元格不同'] === 1 && /薪资方案 → 九江薪资方案/.test((r.sheets || []).map(x => x.name).join('|')), 'workbookdiff city fallback pairs sheets', { summary: r.summary, sheets: r.sheets });
    }

    // 4. 站点对比：城市级政策表（执行城市：太原全部站点）与站点自查表可比对、不误判成多站点
    {
      const { compare: siteCompare } = require('../core/sitediff');
      const fa = path.join(tmp, '太原站点薪资自查.xlsx');
      const wb = new ExcelJS.Workbook(); const ws = wb.addWorksheet('站点');
      ws.addRow(['区域', '站点名称', '站点地址', '单价政策', '政策', '站长', '住宿']);
      ws.addRow(['太原', '太原一店', '小店区某路1号', '3元/单，1001-1500单部分 4元/单', '首月免车电', '张三 13800000000', '免费']);
      await wb.xlsx.writeFile(fa);
      const fb = path.join(tmp, '云文档-站点信息表.xlsx');
      const wb2 = new ExcelJS.Workbook(); const ws2 = wb2.addWorksheet('太原薪资方案');
      ws2.addRow(['执行城市：太原全部站点']);
      ws2.addRow(['名称', '类别', '计算', '单量', '单价']);
      ws2.addRow(['基础单价', '薪资', '按单', '', '3元/单']);
      ws2.addRow(['重量补贴', '补贴', '按单', '1001-1500单', '4元/单']);
      await wb2.xlsx.writeFile(fb);
      const r = await siteCompare(fa, fb);
      ok(r.ok && r.summary['站点总数'] === 1 && r.summary['已匹配'] === 1 && r.summary['完全一致'] === 1 && r.rows[0].cloud && r.rows[0].cloud.name === '太原', 'sitediff city-policy sheet matches single city site', { summary: r.summary, cloud: r.rows && r.rows[0] && r.rows[0].cloud && r.rows[0].cloud.name });
    }
  } finally {
    try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {}
  }
  console.log(`\nCOMPARE RESULT pass=${pass} fail=${failCount}`);
  process.exit(failCount ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); process.exit(2); });
