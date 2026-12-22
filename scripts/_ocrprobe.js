const path = require('path');
const appDir = process.argv[2];
const img = process.argv[3];
const ocr = require(path.join(appDir, 'core/ocr.js'));
(async () => {
  const t0 = Date.now();
  try {
    const r = await ocr.recognize(img);
    console.log(JSON.stringify({ ok: r.ok, err: r.error, rows: (r.rows || []).length, ms: Date.now() - t0, warnings: r.warnings }));
  } catch (e) {
    console.log('THROW', e && e.message);
  }
  try { await ocr.terminate(); } catch (_) {}
  process.exit(0);
})();
