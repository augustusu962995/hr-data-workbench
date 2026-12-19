// 发布前总回归：城市词典 + 读取器 + 薪资拆分 + 真实站点表对比基线
// 用法：
//   node scripts/test-regress.js                 跑全部用例（真实表不存在时自动 SKIP）
//   node scripts/test-regress.js --update-baseline   重新生成站点对比基线（仅在确认输出变化符合预期时用）
'use strict';
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { spawnSync } = require('child_process');

const ROOT = path.join(__dirname, '..');
const SITE_DIR = 'C:/Users/Administrator/Desktop/站收回';
const BASELINE_FILE = path.join(__dirname, 'regress-baseline.json');
const UPDATE = process.argv.includes('--update-baseline');

const SITEDIFF_PAIRS = [
  ['九江-小象超市薪资体系1.xlsx', '商圈薪资政策.xlsx'],
  ['前置仓药房骑士薪资方案-北京(1).xlsx', '北京站点信息表DD24.7.18.xlsx'],
  ['商圈薪资政策.xlsx', '北京站点信息表DD24.7.18.xlsx'],
  ['南昌小象超市薪资体系.xlsx', '南昌-小象超市薪资体系.xlsx'],
  ['九江-小象超市薪资体系1.xlsx', '北京站点信息表DD24.7.18.xlsx']
];

let failed = 0;

function runSuite(name, script) {
  console.log(`\n===== ${name} =====`);
  const r = spawnSync(process.execPath, [path.join(__dirname, script)], { stdio: 'inherit', cwd: ROOT });
  if (r.status !== 0) { failed++; console.log(`  [${name}] 失败`); }
}

function digest(result) {
  // 不包含 meta（里面有绝对路径），只对内容做摘要
  const payload = {
    summary: result && result.summary || null,
    rows: result && result.rows || [],
    globalPolicy: result && result.globalPolicy || null,
    policyCombo: result && result.policyCombo || null,
    unmatchedCloud: result && result.unmatchedCloud || []
  };
  return crypto.createHash('sha256').update(JSON.stringify(payload)).digest('hex');
}

(async () => {
  runSuite('城市词典', 'test-citydict.js');
  runSuite('表格读取器', 'test-parser.js');
  runSuite('薪资拆分', 'test-split.js');
  runSuite('大表拆分性能基准', 'test-perf.js');
  runSuite('对比引擎', 'test-compare.js');
  runSuite('考勤核对', 'test-attendance.js');
  runSuite('入职漏斗统计', 'test-funnel.js');
  runSuite('漏斗 OCR 文本解析', 'test-ocr-text.js');
  runSuite('漏斗桥接服务', 'test-bridge.js');
  runSuite('在线更新器', 'test-updater.js');
  runSuite('异常输入演练', 'test-errors.js');

  console.log('\n===== 真实站点表对比基线 =====');
  if (!fs.existsSync(SITE_DIR)) {
    console.log('  SKIP  站收回目录不存在');
  } else {
    let baseline = { sitediff: [] };
    if (!UPDATE && fs.existsSync(BASELINE_FILE)) {
      try { baseline = JSON.parse(fs.readFileSync(BASELINE_FILE, 'utf8')); } catch (_) { baseline = { sitediff: [] }; }
    }
    const { compare } = require('../core/sitediff');
    const next = [];
    for (const [a, b] of SITEDIFF_PAIRS) {
      const fa = path.join(SITE_DIR, a), fb = path.join(SITE_DIR, b);
      if (!fs.existsSync(fa) || !fs.existsSync(fb)) { console.log(`  SKIP  ${a} VS ${b}（文件不存在）`); continue; }
      let r;
      try { r = await compare(fa, fb); } catch (e) { r = { ok: false, error: e.message }; }
      const h = digest(r);
      next.push({ a, b, sha256: h });
      if (UPDATE) { console.log(`  BASE  ${a} VS ${b} -> ${h.slice(0, 12)}…`); continue; }
      const old = (baseline.sitediff || []).find(x => x.a === a && x.b === b);
      if (!old) { console.log(`  NEW   ${a} VS ${b}（无旧基线，先跑 --update-baseline 记录）`); failed++; continue; }
      if (old.sha256 === h) console.log(`  PASS  ${a} VS ${b}`);
      else { failed++; console.log(`  FAIL  ${a} VS ${b} 结果与基线不一致（旧 ${old.sha256.slice(0, 12)}… 新 ${h.slice(0, 12)}…）`); }
    }
    if (UPDATE) {
      // 保留已有基线里本轮缺文件而未计算的条目
      const keep = (baseline.sitediff || []).filter(x => !next.some(n => n.a === x.a && n.b === x.b));
      fs.writeFileSync(BASELINE_FILE, JSON.stringify({ note: '真实站点表对比结果摘要（不含路径 meta）；样本在 桌面/站收回', sitediff: next.concat(keep) }, null, 2) + '\n', 'utf8');
      console.log(`  基线已写入 ${BASELINE_FILE}`);
    }
  }

  console.log(failed ? `\nREGRESS FAIL (${failed} 项失败)` : '\nREGRESS ALL PASS');
  process.exit(failed ? 1 : 0);
})().catch(e => { console.error('REGRESS CRASH', e); process.exit(2); });
