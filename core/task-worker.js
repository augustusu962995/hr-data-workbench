// 后台工作线程：把耗时的 Excel 读取 / 比对 / 拆分放到独立线程，主进程保持响应
'use strict';
const { parentPort, workerData } = require('worker_threads');

(async () => {
  const { moduleName, method, args } = workerData || {};
  let finished = false;
  try {
    const mod = require('./' + moduleName + '.js');
    const fn = mod && mod[method];
    if (typeof fn !== 'function') throw new Error('后台任务不存在：' + moduleName + '.' + method);
    const progress = (percent, text) => {
      if (finished) return;
      const p = Math.max(0, Math.min(100, Number(percent) || 0));
      parentPort.postMessage({ type: 'progress', percent: p, text: text == null ? '' : String(text) });
    };
    const result = await fn(...(Array.isArray(args) ? args : []), progress);
    finished = true;
    parentPort.postMessage({ type: 'result', result });
  } catch (e) {
    finished = true;
    parentPort.postMessage({ type: 'error', error: (e && e.message) || String(e), stack: e && e.stack });
  }
})();
