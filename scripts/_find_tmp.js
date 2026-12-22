const XLSX = require('xlsx'), fs = require('fs'), path = require('path');
const roots = ['C:/Users/Administrator/Desktop/站收回', 'C:/Users/Administrator/Desktop/薪资', 'C:/Users/Administrator/Desktop'];
const seen = new Set();
const hits = [];
function walk(dir, depth) {
  let list = [];
  try { list = fs.readdirSync(dir, { withFileTypes: true }); } catch (_) { return; }
  for (const d of list) {
    const p = path.join(dir, d.name);
    if (d.isDirectory()) { if (depth > 0 && !/node_modules|dist|薪资拆分_/.test(d.name)) walk(p, depth - 1); continue; }
    if (!/\.(xlsx|xlsm|xls)$/i.test(d.name) || /^~\$/.test(d.name)) continue;
    if (seen.has(p)) continue; seen.add(p);
    let st; try { st = fs.statSync(p); } catch (_) { continue; }
    if (st.size > 30 * 1024 * 1024) continue;
    try {
      const wb = XLSX.readFile(p);
      let found = false;
      for (const sn of wb.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: false, defval: '' });
        for (let r = 0; r < Math.min(rows.length, 3000); r++) {
          const s = (rows[r] || []).join(' | ');
          if (s.includes('山姆会员商店') || s.includes('盛宁家园') || s.includes('金鸡鸣园')) { hits.push(p + ' | sheet=' + sn + ' | r=' + (r + 1) + ' | ' + s.slice(0, 160)); found = true; break; }
        }
        if (found) break;
      }
    } catch (e) {}
  }
}
roots.forEach(r => walk(r, 1));
console.log(hits.join('\n') || 'NOT FOUND');
