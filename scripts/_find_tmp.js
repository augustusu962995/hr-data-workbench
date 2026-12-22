const XLSX = require('xlsx'), fs = require('fs'), path = require('path');
const roots = ['C:/Users/Administrator/Desktop/站收回', 'C:/Users/Administrator/Desktop/薪资', 'C:/Users/Administrator/Desktop'];
const hits = [];
for (const root of roots) {
  for (const f of fs.readdirSync(root)) {
    if (!/\.(xlsx|xls)$/i.test(f) || /^~\$/.test(f)) continue;
    const p = path.join(root, f);
    try {
      const st = fs.statSync(p);
      if (st.size > 60 * 1024 * 1024) continue;
      const wb = XLSX.readFile(p, { cellDates: false });
      let found = false;
      for (const sn of wb.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: false, defval: '' });
        for (let r = 0; r < Math.min(rows.length, 4000) && !found; r++) {
          for (const v of rows[r] || []) {
            if (String(v).includes('山姆会员商店（河北）') || String(v).includes('山姆会员商店(河北)')) { found = true; break; }
          }
          if (found) { hits.push(p + ' | sheet=' + sn + ' | row=' + (r + 1)); break; }
        }
        if (found) break;
      }
    } catch (e) { /* ignore */ }
  }
}
console.log(hits.join('\n') || 'NOT FOUND');
