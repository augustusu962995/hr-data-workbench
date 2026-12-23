/* 人事数据核对工作台 · 渲染层 */
const $ = id => document.getElementById(id);
const appApi = window.api;

const state = {
  att: { fileA: null, fileB: null, result: null, filter: '全部', search: '', review: 'all', view: 'group', checked: {} },
  tbl: { fileA: null, fileB: null, result: null, tab: 'fieldDiffs', mode: 'site', siteResult: null, onlyBad: false, detailKey: null },
  split: { file: null, result: null },
  fn: { file: null, rows: [], ocr: null, snapshots: [], base: null, target: null }
};

function toast(msg, isError) {
  const bar = $('snackbar');
  bar.textContent = msg;
  bar.className = 'snackbar show' + (isError ? ' error' : '');
  clearTimeout(bar._timer);
  bar._timer = setTimeout(() => { bar.className = 'snackbar'; }, 3200);
}

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function loading(btn, on) { btn.classList.toggle('loading', on); btn.disabled = on; }

/* ---------------- 后台任务进度条 ---------------- */
const taskProgress = {
  active: false, scope: '', lastPct: 0, hideTimer: null,
  start(scope, title, text) {
    clearTimeout(this.hideTimer);
    this.active = true; this.scope = scope || ''; this.lastPct = 0;
    const el = $('taskProgress'); if (!el) return;
    el.classList.remove('hidden', 'done');
    $('taskProgressTitle').textContent = title || '正在处理…';
    $('taskProgressPercent').textContent = '0%';
    $('taskProgressBar').style.width = '0%';
    $('taskProgressText').textContent = text || '';
  },
  update(p) {
    if (!this.active || !p) return;
    if (p.scope && this.scope && p.scope !== this.scope) return;
    const pct = Math.max(0, Math.min(100, Number(p.percent) || 0));
    if (pct > 0 && pct < this.lastPct) return;      // 进度只往前走
    this.lastPct = Math.max(this.lastPct, pct);
    const el = $('taskProgress'); if (!el) return;
    $('taskProgressPercent').textContent = Math.round(this.lastPct) + '%';
    $('taskProgressBar').style.width = this.lastPct + '%';
    if (p.text) $('taskProgressText').textContent = p.text;
  },
  finish(text) {
    if (!this.active) return;
    this.active = false; this.lastPct = 100;
    const el = $('taskProgress');
    if (el) {
      el.classList.add('done');
      $('taskProgressPercent').textContent = '100%';
      $('taskProgressBar').style.width = '100%';
      if (text) $('taskProgressText').textContent = text;
      clearTimeout(this.hideTimer);
      this.hideTimer = setTimeout(() => el.classList.add('hidden'), 1100);
    }
  },
  fail() {
    this.active = false;
    clearTimeout(this.hideTimer);
    const el = $('taskProgress'); if (el) el.classList.add('hidden');
  }
};
if (appApi && appApi.onTaskProgress) appApi.onTaskProgress(p => taskProgress.update(p));

// 金额区间写法：住宿「600-800」就写 600-800，不能只留 600
function amtText(i) {
  if (!i) return '';
  const a = Number(i.amount), b = Number(i.amountMax);
  return (Number.isFinite(b) && b > a) ? `${a}-${b}` : String(a);
}

function statCards(items) {
  return items.map(x => `<div class="stat ${x.cls || ''}"><div class="lab">${esc(x.lab)}</div><div class="val mono">${esc(x.val)}</div><div class="foot">${esc(x.foot || '')}</div></div>`).join('');
}

function tableHTML(cols, rows) {
  if (!rows.length) return '<div class="empty">没有符合条件的记录</div>';
  return '<thead><tr>' + cols.map(c => `<th>${esc(c)}</th>`).join('') + '</tr></thead><tbody>' +
    rows.map(r => '<tr>' + r.map(c => `<td>${c == null ? '' : c}</td>`).join('') + '</tr>').join('') + '</tbody>';
}

async function pickFile(kind) {
  const r = await appApi.openFile(kind);
  if (!r || !r.ok) { if (r && !r.canceled) toast(r.error || '无法打开文件', true); return null; }
  if (!r.path) { toast('未能获取文件路径，请改用点击选择文件', true); return null; }
  return r;
}

const DROP_EXT = {
  excel: /\.(xlsx|xlsm|xls|csv|tsv|txt)$/i,
  image: /\.(png|jpe?g|bmp|webp)$/i
};
function bindDropzone(id, kind, onPick) {
  const el = $(id);
  el.addEventListener('click', () => pickFile(kind).then(f => { if (f) onPick(f); }));
  el.addEventListener('dragover', e => { e.preventDefault(); el.classList.add('dragover'); });
  el.addEventListener('dragleave', () => el.classList.remove('dragover'));
  el.addEventListener('drop', e => {
    e.preventDefault(); el.classList.remove('dragover');
    const f = e.dataTransfer.files && e.dataTransfer.files[0];
    let p = null;
    if (f) {
      try { p = appApi.getPathForFile ? appApi.getPathForFile(f) : (f.path || null); } catch (_) { p = null; }
    }
    if (p) {
      // 拖错类型的文件当场提示，不要让用户等到点「开始」才报错
      const re = DROP_EXT[kind];
      if (re && !re.test(f.name || p)) {
        toast(kind === 'image' ? '请拖入图片文件（png / jpg / bmp / webp）' : '请拖入表格文件（xlsx / xls / xlsm / csv / tsv）', true);
        return;
      }
      onPick({ path: p, name: f.name });
    } else pickFile(kind).then(x => { if (x) onPick(x); });
  });
}

function setFileLabel(id, file) {
  const el = $(id);
  el.textContent = file ? file.name : '点击选择或拖入文件';
  el.classList.toggle('filled', !!file);
}

/* ---------------- 导航 ---------------- */
const PAGES = {
  home: ['工作台总览', '三项核对任务，一个入口完成'],
  attendance: ['考勤差异核对', '考勤机导出表 vs 人工统计表 · 迟到 / 早退 / 未打卡 / 请假'],
  table: ['表格差异比对', '站点同步表 vs 云文档导出表 · 主键对齐逐字段核对'],
  split: ['薪资拆分', '按专员姓名拆成一人一份「工资 + 明细」，放到桌面文件夹'],
  funnel: ['截图识别与入职率', '本地 OCR 取数 · 快照留存 · 入职率横向对比'],
  help: ['使用说明', '每一步怎么做，都写在这里']
};
function goto(page) {
  document.querySelectorAll('.nav-item').forEach(b => b.classList.toggle('active', b.dataset.page === page));
  document.querySelectorAll('.page').forEach(p => p.classList.toggle('active', p.id === 'page-' + page));
  $('pageTitle').textContent = PAGES[page][0];
  $('pageSubtitle').textContent = PAGES[page][1];
  document.querySelector('.content').scrollTop = 0;
  if (page === 'funnel' && typeof loadFunnelWeb === 'function') loadFunnelWeb();
}
document.addEventListener('click', e => {
  const t = e.target.closest('[data-goto]');
  if (t) goto(t.dataset.goto);
});
document.querySelectorAll('.nav-item').forEach(b => b.addEventListener('click', () => goto(b.dataset.page)));

/* ---------------- 考勤核对 ---------------- */
let detectedPeriod = null;  // 自动识别的统计周期 {year, month, source}
async function autoDetectPeriod() {
  if (!state.att.fileA || !state.att.fileB) return;
  try {
    const p = await appApi.attendanceDetectPeriod(state.att.fileA.path, state.att.fileB.path);
    if (p && p.ok && p.month) {
      detectedPeriod = p;
      $('attMonth').value = p.month;
      $('attPeriodHint').textContent = `已自动识别：${p.year}年${p.month}月（来源：${p.source}）`;
    }
  } catch (_) {}
}
function afterPickAtt(which, f) {
  state.att[which] = f;
  setFileLabel(which === 'fileA' ? 'attFileA' : 'attFileB', f);
  autoDetectPeriod();
}
bindDropzone('attDropA', 'excel', f => afterPickAtt('fileA', f));
bindDropzone('attDropB', 'excel', f => afterPickAtt('fileB', f));

const DIFF_CLS = { '迟到': 'late', '早退': 'early', '未打卡': 'missing', '请假': 'leave' };

/* 把一组日期（如 2026-10-01..07）压成区间文本：10-01 ~ 10-07 / 10-09 */
function compactDates(dates) {
  const days = [...new Set(dates.map(d => String(d).slice(-2)))].sort((a, b) => Number(a) - Number(b));
  if (!days.length) return '';
  const segs = [];
  let start = days[0], prev = days[0];
  for (let i = 1; i < days.length; i++) {
    if (Number(days[i]) === Number(prev) + 1) { prev = days[i]; continue; }
    segs.push(start === prev ? start : `${start} ~ ${prev}`);
    start = prev = days[i];
  }
  segs.push(start === prev ? start : `${start} ~ ${prev}`);
  return segs.join('、');
}

/* 按 姓名 + 差异类型 + 原因(说明) 归组 */
function groupDiffs(diffs) {
  const map = new Map();
  for (const d of diffs) {
    const reason = d.note || '（无说明）';
    const key = `${d.name}|${d.type}|${reason}`;
    if (!map.has(key)) map.set(key, { key, name: d.name, type: d.type, reason, items: [] });
    map.get(key).items.push(d);
  }
  return [...map.values()].map(g => {
    g.items.sort((a, b) => String(a.date).localeCompare(String(b.date)));
    g.range = compactDates(g.items.map(x => x.date));
    return g;
  });
}

/* 取某分组的稳定 id（检查状态用） */
function groupId(g) { return `${g.name}|${g.type}|${g.reason}`; }

function loadChecked() {
  const p = detectedPeriod || {};
  const key = `hr_workbench_att_checked_${p.year || 'y'}_${p.month || 'm'}`;
  try { return JSON.parse(localStorage.getItem(key) || '{}'); }
  catch (_) { return {}; }
}
function saveChecked() {
  const p = detectedPeriod || {};
  const key = `hr_workbench_att_checked_${p.year || 'y'}_${p.month || 'm'}`;
  try { localStorage.setItem(key, JSON.stringify(state.att.checked)); } catch (_) {}
}

function renderAttendance() {
  const r = state.att.result;
  if (!r || !r.ok) return;
  $('attResult').classList.remove('hidden');
  const counts = r.summary || {};
  $('attStats').innerHTML = statCards([
    { lab: '差异总计', val: r.total, foot: `匹配 ${r.matchedPeople} 人`, cls: 'warn' },
    { lab: '未打卡', val: counts['未打卡'] || 0, foot: '旷工 / 缺卡' },
    { lab: '请假', val: counts['请假'] || 0, foot: '假别 / 天数口径' },
    { lab: '迟到', val: counts['迟到'] || 0, foot: '人工表未记录' },
    { lab: '早退', val: counts['早退'] || 0, foot: '人工表未记录' }
  ]);
  $('attMeta').textContent = `识别：考勤机 ${r.machine.sheet}（${r.machine.people}人 / ${r.machine.days}天）· 人工表 ${r.manual.sheet}（${r.manual.people}人 / ${r.manual.days}天）`;

  const types = ['全部', '迟到', '早退', '未打卡', '请假'];
  $('attFilters').innerHTML = types.map(t => {
    const n = t === '全部' ? r.total : (counts[t] || 0);
    return `<button class="chip ${state.att.filter === t ? 'active' : ''}" data-att-filter="${t}">${t} · ${n}</button>`;
  }).join('');
  document.querySelectorAll('[data-att-filter]').forEach(b => b.addEventListener('click', () => {
    state.att.filter = b.dataset.attFilter; renderAttendance();
  }));
  document.querySelectorAll('[data-att-review]').forEach(b => b.addEventListener('click', () => {
    state.att.review = b.dataset.attReview; renderAttendance();
  }));
  document.querySelectorAll('[data-att-view]').forEach(b => b.addEventListener('click', () => {
    state.att.view = b.dataset.attView; renderAttendance();
  }));

  // 先按类型 / 姓名过滤原始差异
  let rows = r.diffs;
  if (state.att.filter !== '全部') rows = rows.filter(d => d.type === state.att.filter);
  if (state.att.search) rows = rows.filter(d => d.name.includes(state.att.search));

  // 视图切换
  const isGroup = state.att.view === 'group';
  $('attGroupView').classList.toggle('hidden', !isGroup);
  $('attListView').classList.toggle('hidden', isGroup);
  document.querySelectorAll('[data-att-view]').forEach(b => b.classList.toggle('active', b.dataset.attView === state.att.view));
  document.querySelectorAll('[data-att-review]').forEach(b => b.classList.toggle('active', b.dataset.attReview === state.att.review));

  if (isGroup) renderAttendanceGroups(rows);
  else {
    $('attTable').innerHTML = tableHTML(['姓名', '日期', '差异类型', '考勤机值', '人工统计值', '说明'], rows.map(d => [
      esc(d.name), esc(d.date), `<span class="badge ${DIFF_CLS[d.type] || ''}">${esc(d.type)}</span>`,
      esc(d.aValue), esc(d.bValue), esc(d.note)
    ]));
  }
  $('attTableFoot').textContent = isGroup
    ? `显示 ${rows.length} 条差异 · 归为 ${groupDiffs(rows).length} 组（连续日期已合并）`
    : `显示 ${rows.length} / ${r.total} 条差异`;

  const notes = (r.notes || []).slice();
  (r.duplicateInfo || []).forEach(d => notes.unshift(`${d.name}：检测到同名账号（第 ${d.rows.join(' / ')} 行），默认取第 ${d.chosen} 行`));
  $('attNotesCard').classList.toggle('hidden', notes.length === 0);
  $('attNotes').innerHTML = notes.map(n => `<li>${esc(n)}</li>`).join('');
}

function renderAttendanceGroups(rows) {
  const groups = groupDiffs(rows);
  const allGroups = groupDiffs(state.att.result.diffs);

  // 核对进度基于全部组
  const totalG = allGroups.length;
  const checkedG = allGroups.filter(g => state.att.checked[groupId(g)]).length;
  $('attReviewLabel').textContent = `核对进度：${checkedG} / ${totalG} 组已核对`;
  $('attReviewFill').style.width = (totalG ? (checkedG / totalG * 100) : 0) + '%';

  // 按核对状态筛选
  let shown = groups;
  if (state.att.review === 'unchecked') shown = groups.filter(g => !state.att.checked[groupId(g)]);
  else if (state.att.review === 'checked') shown = groups.filter(g => state.att.checked[groupId(g)]);

  if (!shown.length) {
    $('attGroupView').innerHTML = '<div class="empty">没有符合条件的差异组</div>';
    return;
  }

  $('attGroupView').innerHTML = shown.map(g => {
    const gid = groupId(g);
    const isChecked = !!state.att.checked[gid];
    const aVals = [...new Set(g.items.map(x => x.aValue))];
    const bVals = [...new Set(g.items.map(x => x.bValue))];
    const av = aVals.length === 1 ? aVals[0] : `${aVals[0]} 等 ${aVals.length} 种`;
    const bv = bVals.length === 1 ? bVals[0] : `${bVals[0]} 等 ${bVals.length} 种`;
    const detailRows = g.items.map(x => `<tr><td>${esc(x.date)}</td><td>${esc(x.aValue)}</td><td>${esc(x.bValue)}</td></tr>`).join('');
    return `<div class="dgroup ${isChecked ? 'checked' : ''}" data-gid="${esc(gid)}">
      <div class="dgroup-head">
        <label class="check-wrap" title="标记此组已核对">
          <input type="checkbox" class="dgroup-check" data-gid="${esc(gid)}" ${isChecked ? 'checked' : ''}>
          <span class="check-mark"></span>
        </label>
        <div class="dgroup-main">
          <div class="dgroup-line1">
            <span class="dgroup-name">${esc(g.name)}</span>
            <span class="badge ${DIFF_CLS[g.type] || ''}">${esc(g.type)}</span>
            <span class="dgroup-count">${g.items.length} 条</span>
            ${isChecked ? '<span class="badge up">已核对</span>' : ''}
          </div>
          <div class="dgroup-reason">${esc(g.reason)}</div>
          <div class="dgroup-compare"><span class="cmp-a">考勤机：${esc(av)}</span><span class="cmp-arrow">→</span><span class="cmp-b">人工：${esc(bv)}</span></div>
        </div>
        <div class="dgroup-side">
          <span class="dgroup-range">${esc(g.range)}</span>
          <button class="dgroup-toggle" data-toggle="${esc(gid)}" title="展开每天的明细">明细 ▾</button>
        </div>
      </div>
      <div class="dgroup-detail hidden">
        <table class="detail-table"><thead><tr><th>日期</th><th>考勤机值</th><th>人工统计值</th></tr></thead><tbody>${detailRows}</tbody></table>
      </div>
    </div>`;
  }).join('');

  $('attGroupView').querySelectorAll('.dgroup-check').forEach(cb => cb.addEventListener('change', e => {
    const gid = e.target.dataset.gid;
    if (e.target.checked) state.att.checked[gid] = true;
    else delete state.att.checked[gid];
    saveChecked();
    renderAttendance();
  }));
  $('attGroupView').querySelectorAll('.dgroup-toggle').forEach(btn => btn.addEventListener('click', e => {
    const card = e.target.closest('.dgroup');
    const detail = card.querySelector('.dgroup-detail');
    const hidden = detail.classList.toggle('hidden');
    e.target.textContent = hidden ? '明细 ▾' : '收起 ▴';
  }));
}

function hasPath(f) { return !!(f && f.path); }
$('attRun').addEventListener('click', async () => {
  if (!hasPath(state.att.fileA) || !hasPath(state.att.fileB)) { toast('请先选择两份考勤表', true); return; }
  const btn = $('attRun'); loading(btn, true);
  taskProgress.start('attendance', '正在核对考勤…', '正在读取两份考勤表…');
  const month = Number($('attMonth').value) || (detectedPeriod && detectedPeriod.month) || 10;
  const year = (detectedPeriod && detectedPeriod.year) || 2026;
  const r = await appApi.attendanceCompare(state.att.fileA.path, state.att.fileB.path, { month, year }).catch(e => ({ ok: false, error: e.message }));
  loading(btn, false);
  if (!r || !r.ok) { taskProgress.fail(); toast('核对失败：' + (r && r.error || '未知错误'), true); return; }
  taskProgress.finish(`核对完成，共 ${r.total} 条差异`);
  state.att.result = r; state.att.filter = '全部';
  if (r.period) {
    detectedPeriod = r.period;
    $('attPeriodHint').textContent = `统计周期：${r.period.year}年${r.period.month}月（${r.period.source}）`;
  }
  state.att.checked = loadChecked();
  const groups = groupDiffs(r.diffs);
  toast(`核对完成：${r.period ? r.period.year + '年' + r.period.month + '月 · ' : ''}${r.total} 条差异归为 ${groups.length} 组`);
  renderAttendance();
});
$('attResetCheck').addEventListener('click', () => {
  if (!Object.keys(state.att.checked).length) { toast('当前没有已核对的组'); return; }
  state.att.checked = {}; saveChecked(); renderAttendance(); toast('已清除所有核对勾选');
});
$('attSearch').addEventListener('input', e => { state.att.search = e.target.value.trim(); renderAttendance(); });
$('attExport').addEventListener('click', async () => {
  if (!state.att.result) return;
  const p = state.att.result && state.att.result.period;
  const ym = p ? `${p.year}年${p.month}月` : `${$('attMonth').value}月`;
  const btn = $('attExport'); loading(btn, true);
  let r = null;
  try { r = await appApi.attendanceExport(state.att.result, `考勤差异报告_${ym}.xlsx`); }
  catch (e) { r = { ok: false, error: (e && e.message) || '导出失败' }; }
  loading(btn, false);
  if (r && r.ok) toast('已导出：' + r.path); else if (r && !r.canceled) toast((r && r.error) || '导出失败', true);
});
$('attExportAnnotated').addEventListener('click', async () => {
  if (!state.att.result || !hasPath(state.att.fileB)) { toast('请先完成核对', true); return; }
  const p = state.att.result.period;
  const ym = p ? `${p.year}年${p.month}月` : `${$('attMonth').value}月`;
  const btn = $('attExportAnnotated'); loading(btn, true);
  let r = null;
  try { r = await appApi.attendanceExportAnnotated(state.att.result, state.att.fileB.path, `人工统计表_${ym}_已标注差异.xlsx`); }
  catch (e) { r = { ok: false, error: (e && e.message) || '导出失败' }; }
  loading(btn, false);
  if (r && r.ok) {
    const other = r.skipped ? `，另有 ${r.skipped} 条无法定位到人工表格子` : '';
    const warn = r.markedOk === false ? '（注意：标色自检未通过，请核对文件）' : '';
    toast(`已导出：${r.path}（仅 ${r.marked} 个差异格标红并加批注${other}）${warn}`, r.markedOk === false);
  }
  else if (r && !r.canceled) toast((r && r.error) || '导出失败', true);
});

/* ---------------- 表格差异 ---------------- */
bindDropzone('tblDropA', 'excel', f => { state.tbl.fileA = f; setFileLabel('tblFileA', f); });
bindDropzone('tblDropB', 'excel', f => { state.tbl.fileB = f; setFileLabel('tblFileB', f); });
const useCloud = which => async () => {
  let r = null;
  try { r = await appApi.cloudDocCache(which); }
  catch (e) { r = { ok: false, error: (e && e.message) || '云文档缓存不可用' }; }
  if (!r || !r.ok) { toast((r && r.error) || '云文档缓存不可用', true); return; }
  state.tbl.fileB = { path: r.path, name: (which === 'dd' ? 'DD站点信息表' : 'XX站点信息表') + '（自动同步）' };
  setFileLabel('tblFileB', state.tbl.fileB);
  const updatedText = new Date(r.mtime).toLocaleString('zh-CN');
  const checkedText = r.checkedAt ? new Date(r.checkedAt).toLocaleString('zh-CN') : '';
  $('tblCloudHint').textContent = checkedText && checkedText !== updatedText
    ? `云端最近核对：${checkedText} · 文件更新：${updatedText}（云端未变化）`
    : `云端最近核对：${checkedText || updatedText}`;
  toast('已使用云文档缓存，无需手动下载');
};
$('tblUseCloudXX').addEventListener('click', useCloud('xx'));
$('tblUseCloudDD').addEventListener('click', useCloud('dd'));
$('tblRefreshCloud').addEventListener('click', async () => {
  const b = $('tblRefreshCloud'); loading(b, true);
  const r = await appApi.cloudSync().catch(e => ({ ok: false, error: e.message }));
  loading(b, false);
  if (!r || !r.ok) { toast('云端刷新失败：' + ((r && r.error) || '未知错误'), true); return; }
  const results = r.results || [];
  const bits = results.map(x => `${x.name}：${x.ok ? (x.skipped ? '未变化' : '已更新') : '失败（' + (x.error || '网络异常') + '）'}`).join('；');
  const anyFail = results.some(x => !x.ok);
  const nowText = new Date().toLocaleString('zh-CN');
  const changed = results.filter(x => x.ok && !x.skipped).map(x => x.name);
  $('tblCloudHint').textContent = `云端最近核对：${nowText}` + (changed.length ? ` · 已更新：${changed.join('、')}` : ' · 云端文件无变化');
  toast(bits || '云端刷新完成', anyFail);
});
if (window.appApi && appApi.onCloudSync) {
  appApi.onCloudSync(r => {
    const bits = (r.results || []).map(x => x.ok ? (x.skipped ? '' : x.name + ' 已更新') : x.name + ' 失败').filter(Boolean).join('；');
    if (bits) $('tblCloudHint').textContent = `云端最近核对：${new Date().toLocaleString('zh-CN')} · ` + bits;
  });
}

/* 站点综合对比：每站一行四个结论，点行看明细 */
const SITE_STATE_CLASS = {
  same: 'ok', near: 'mute', contain: 'mute', diff: 'bad',
  missing: 'warn', cloudEmpty: 'warn', siteEmpty: 'warn', noPair: 'mute', bothEmpty: 'mute', skip: 'mute', order: 'warn'
};
const SITE_STATE_TEXT = {
  same: '一致', near: '表述不同', contain: '部分一致', diff: '不一致',
  missing: '未写金额', cloudEmpty: '云文档缺项', siteEmpty: '站点表未写',
  noPair: '未匹配', bothEmpty: '均未写', skip: '未核对地址', order: '按序配对·待确认'
};
// 站长单独一套文案：换人 / 增减比「不一致」更直观
const STAFF_TEXT = {
  same: '一致', moreCloud: '云端多写', lessCloud: '云端少写', mixed: '有增有减',
  phone: '电话不同', rename: '名字不同', extraPhone: '多写号码', diff: '换人',
  siteEmpty: '站点未写', cloudEmpty: '云端未写', bothEmpty: '均未写', noPair: '未配对',
  // 格子里有字、但抽不出「姓名/电话」——不能写成「未写」，否则看的人以为云文档空着
  siteUnparsed: '站点表待核', cloudUnparsed: '云文档待核', bothUnparsed: '两侧待核'
};
const STAFF_CLASS = {
  same: 'ok', moreCloud: 'warn', lessCloud: 'warn', mixed: 'warn',
  phone: 'warn', rename: 'warn', extraPhone: 'warn', diff: 'bad',
  siteEmpty: 'warn', cloudEmpty: 'warn', bothEmpty: 'mute', noPair: 'mute',
  siteUnparsed: 'warn', cloudUnparsed: 'warn', bothUnparsed: 'warn'
};

function stateBadge(st) {
  const cls = SITE_STATE_CLASS[st] || 'mute';
  return `<span class="site-state ${cls}">${esc(SITE_STATE_TEXT[st] || st)}</span>`;
}

// 状态标签 + 下面的关键数字，方便直接判断"金额对不对得上"
function stateCell(st, sub) {
  return `<div class="site-cell">${stateBadge(st)}${sub ? `<div class="site-sub">${sub}</div>` : ''}</div>`;
}

function priceRange(list) {
  if (!list || !list.length) return '—';
  const arr = list.slice().sort((a, b) => a - b);
  return arr.length === 1 ? arr[0] : `${arr[0]}~${arr[arr.length - 1]}`;
}

// 政策列：徽章之外再挂两个小标记「三免一 ✓/✗、保底 ✓/✗」（前=站点表，后=云文档），
// 光看「政策 一致/不一致」看不出到底缺哪一项，这条是给人扫表用的
function policyCell(x) {
  const pm = x.policyMark || {};
  const st = (x.checks.find(c => c.key === 'policy') || {}).state;
  if (!pm.items || !pm.items.length) return stateBadge(st);
  // 只挂「有一边写了」的项，两边都没有的不占地方
  const chipsHtml = pm.items.filter(it => it.a || it.b).map(it =>
    `<span class="pol-chip" title="${esc(it.key)}：站点表 ${it.a ? '写了' : '没写'}｜云文档 ${it.b ? '写了' : '没写'}">` +
    `${esc(it.short)}<b class="${it.a ? 'yes' : 'no'}">${it.a ? '✓' : '✗'}</b><i class="pol-sep">/</i><b class="${it.b ? 'yes' : 'no'}">${it.b ? '✓' : '✗'}</b></span>`).join('');
  const miss = (pm.missCloud || []);
  const sub = miss.length
    ? `<div class="site-sub-line bad">云文档缺 ${esc(miss.map(k => (pm.items.find(i => i.key === k) || {}).short || k).join('、'))}</div>`
    : '';
  // 有组合标记就不挂「表述不同」这种模糊徽章，免得跟具体缺项抢注意力
  return `<div class="site-cell"><div class="pol-chips">${chipsHtml}</div>${sub}</div>`;
}

function renderSiteDiff() {
  const r = state.tbl.siteResult;
  if (!r || !r.ok) return;
  $('tblResult').classList.add('hidden');
  $('siteResult').classList.remove('hidden');
  const s = r.summary;
  const staffBad = (s.站长多写 || 0) + (s.站长少写 || 0) + (s.站长电话不同 || 0) + (s.站长多号 || 0);
  $('siteStats').innerHTML = statCards([
    { lab: '站点总数', val: s.站点总数, foot: `云文档 ${s.云文档行数} 行` },
    { lab: '已配对', val: s.已匹配, foot: '按站名自动配对', cls: 'good' },
    { lab: '单价/补贴冲突', val: s.有差异, foot: `另有 ${s.待确认} 站需核对`, cls: 'warn' },
    { lab: '站长换人', val: s.站长换人 || 0, foot: `站长一致 ${s.站长一致 || 0} 站`, cls: 'warn' },
    { lab: '站长/电话待核', val: staffBad, foot: `多写 ${s.站长多写 || 0} · 少写 ${s.站长少写 || 0} · 电话 ${s.站长电话不同 || 0}`, cls: 'warn' },
    { lab: '政策缺项', val: s.政策缺项站 || 0, foot: '云文档漏写通用政策', cls: 'warn' },
    { lab: '未配对', val: s.未匹配, foot: '云文档没有该站', cls: 'warn' }
  ]);

  let list = r.rows.filter(x => x.cloud);
  if (state.tbl.onlyBad) list = list.filter(x => x.badCount > 0);
  if (state.tbl.onlyStaff) list = list.filter(x => x.staffCmp && x.staffCmp.state !== 'same');
  if (state.tbl.onlyPolicy) list = list.filter(x => x.policyMark && (x.policyMark.missCloud || []).length);
  const cols = ['站点表', '云文档', '站点名称', '站点位置', '单价', '首月单价', '补贴合计', '政策（✓/✗=站/云）', '站长', '结论'];
  // 列表里的复制按钮：不用滚到详情就能复制站长信息去改云文档
  const rowCopy = {};
  let rowSeq = 0;
  const rows = list.map(x => {
    const get = k => (x.checks.find(c => c.key === k) || {}).state;
    const uc = x.unitCmp || {};
    let unitSub;
    if (uc.reason === 'tier') {
      // 单价数字一样但档位边界不同 → 同样单量到手的钱不同，必须点名哪个边界
      unitSub = `档位不同<br><b>${esc(uc.brief || '档位覆盖不一致')}</b>`;
    } else if (get('unit') === 'cloudEmpty') {
      unitSub = `站点表 <b>${esc(priceRange(x.subsidy.units))}</b>`;
    } else if (get('unit') === 'missing') {
      unitSub = `<b>${esc(priceRange(x.subsidy.units))}</b> ↔ ${esc(priceRange(x.cloudUnit))}`;
    } else {
      unitSub = `<b>${esc(priceRange(x.subsidy.units))}</b> ↔ ${esc(priceRange(x.cloudUnit))}`;
      if (uc.wage) unitSub += `<br>${esc(uc.wage)}`;
    }
    const cm = x.subsidyCmp || {};
    const diffSub = (cm.valDiff || []).filter(d => !d.perOrder);   // 浮动补贴的差异在下面单独逐条写
    const missItems = cm.onlyA || [];
    let subSub;
    if (diffSub.length) {
      subSub = `<b>${x.subsidy.fixedTotal}元</b> ↔ ${x.cloudSubsidy.fixedTotal}元<br>` +
        diffSub.map(d => `${esc(d.key)} <b>${d.a}</b>↔<b>${d.b}</b>`).join('、');
    } else if (missItems.length) {
      const dedKeys = (x.subsidy.deductions || []).map(i => i.key);
      const oth = missItems.filter(k => !dedKeys.includes(k));   // 应扣项在下面单独一行说
      subSub = `站点表 <b>${x.subsidy.fixedTotal}元</b>`;
      if (oth.length) subSub += `<br>云文档缺 ${esc(oth.join('、'))}`;
    } else if (get('subsidy') === 'siteEmpty') {
      subSub = `云文档 <b>${x.cloudSubsidy.fixedTotal}元</b>`;
    } else if (!x.subsidy.fixed.length && !x.cloudSubsidy.fixed.length) {
      subSub = '无固定补贴（只有应扣）';
    } else {
      subSub = `<b>${x.subsidy.fixed.length ? x.subsidy.fixedTotal + '元' : '未写'}</b> ↔ ${x.cloudSubsidy.fixed.length ? x.cloudSubsidy.fixedTotal + '元' : '未写'}`;
    }
    // 每单浮动补贴（重量/距离）按「多少公里多少钱、多重加多少钱」逐条标出
    const pc = x.perCmp || { hard: [], soft: [], missing: [] };
    const perBits = (x.subsidy.perOrder || [])
      .filter(i => i.ruleBrief || i.amount)
      .map(i => {
        const cb = (x.cloudSubsidy.perOrder || []).find(z => z.key === i.key);
        const cbText = cb ? (cb.ruleBrief || (cb.amount ? cb.amount + '元' : '未写')) : '云文档未写';
        const isHard = (pc.hard || []).some(h => h.key === i.key);
        const own = i.ruleBrief || (i.amount + '元');
        const same = !!cb && (cb.ruleBrief === i.ruleBrief) && (cb.amount === i.amount);
        const body = same ? `<b>${esc(own)}</b>` : `<b>${esc(own)}</b> ↔ ${esc(cbText)}`;
        return `<div class="site-sub-line${isHard ? ' bad' : ''}">${esc(i.key.replace('补贴', ''))} ${body}</div>`;
      }).join('');
    if (perBits) subSub += perBits;
    // 车电/住宿是每月应扣，不算补贴，单独标一行；住宿常写「600-800」，合计也按区间给
    if ((x.subsidy.deductions || []).length) {
      const cloudDed = (x.cloudSubsidy && x.cloudSubsidy.deductions) || [];
      subSub += `<div class="site-sub-line mute">应扣 ${esc(x.subsidy.deductions.map(i => i.key + ' ' + amtText(i)).join(' + '))} = ${x.subsidy.deductText}元` +
        (!cloudDed.length ? '（云文档未写）' : '') + '</div>';
    }
    // 站长：姓名单独一行、电话单独一行，差异原因直接写在下面（多几人/少几人/哪个号变了）
    const st = x.staffCmp || { a: [], b: [], state: 'bothEmpty' };
    const nm = list => (list || []).map(p => `${p.name || ''}${p.phone ? ' ' + p.phone : ''}`.trim()).filter(Boolean).join('／') || '—';
    // 原文兜底：格子里有字但抽不出人时，显示原文而不是「—」
    const aTxt = nm(st.a) !== '—' ? nm(st.a) : (st.rawA ? `（原文）${st.rawA}` : '—');
    const bTxt = nm(st.b) !== '—' ? nm(st.b) : (st.rawB ? `（原文）${st.rawB}` : '—');
    let staffSub = aTxt === bTxt ? esc(aTxt) : `${esc(aTxt)} ↔ ${esc(bTxt)}`;
    if (st.state !== 'same' && st.note) staffSub += `<div class="site-sub-line ${st.state === 'diff' ? 'bad' : 'warn'}">${esc(st.note)}</div>`;
    if (st.swapWith) staffSub += `<div class="site-sub-line bad">疑似与「${esc(st.swapWith)}」对调</div>`;
    // 不一致的行给个复制按钮：默认复制站点表（核对以站点表为准），没写才退回云文档
    let staffCopyId = '';
    if (st.state !== 'same') {
      const copyTxt = aTxt !== '—' ? aTxt : (bTxt !== '—' ? bTxt : '');
      if (copyTxt) { staffCopyId = 'r' + (++rowSeq); rowCopy[staffCopyId] = copyTxt; }
    }
    const staffCell = `<div class="site-cell"><div class="staff-top">` +
      `<span class="site-state ${STAFF_CLASS[st.state] || 'mute'}">${esc(STAFF_TEXT[st.state] || st.state)}</span>` +
      (staffCopyId ? `<button class="copy-mini row-copy" data-copy-id="${staffCopyId}" data-label="复制" title="复制站点表这一站站长+电话（按这个改云文档）">复制</button>` : '') +
      `</div><div class="site-sub">${staffSub}</div></div>`;
    return [
      `<span class="mono">${esc(x.site.name)}</span>`,
      esc(x.cloud.name),
      stateBadge(get('name')), stateBadge(get('addr')),
      stateCell(get('unit'), unitSub),
      stateCell(get('first'), `<b>${esc((x.firstCmp || {}).a || '—')}</b> ↔ ${esc((x.firstCmp || {}).b || '—')}`),
      stateCell(get('subsidy'), subSub), policyCell(x), staffCell,
      `<strong style="color:${x.verdictLevel === 'bad' ? 'var(--error)' : x.verdictLevel === 'warn' ? 'var(--warning)' : x.verdictLevel === 'ok' ? 'var(--success)' : 'var(--ink-3)'}">${esc(x.verdict)}</strong>`
    ].map((c, i) => i === 0 ? c : c);
  });
  $('siteTable').innerHTML = rows.length
    ? '<thead><tr>' + cols.map(c => `<th>${esc(c)}</th>`).join('') + '</tr></thead><tbody>' +
      list.map((x, i) => `<tr data-site="${x.site.sheet}:${x.site.row}"${state.tbl.detailKey === x.site.sheet + ':' + x.site.row ? ' class="selected"' : ''}>` +
        rows[i].map(c => `<td>${c}</td>`).join('') + '</tr>').join('') + '</tbody>'
    : '<div class="empty">没有符合条件的站点</div>';
  const badN = list.filter(x => x.badCount > 0).length;
  const missN = list.filter(x => ((x.subsidyCmp && x.subsidyCmp.onlyA) || []).length > 0).length;
  const staffN = list.filter(x => x.staffCmp && x.staffCmp.state === 'diff').length;
  const gpN = ((r.globalPolicy || []).length);
  const staffPhoneN = s.站长电话不同 || list.filter(x => x.staffCmp && (x.staffCmp.phoneDiff || []).length).length;
  const staffExtraN = s.站长多写 || 0;
  const staffMorePh = s.站长多号 || 0;
  const policyMissN = ((r.rows || []).filter(x => x.cloud && x.policyMark && (x.policyMark.missCloud || []).length)).length;
  $('siteFoot').textContent = `共 ${list.length} 个站点 · ${badN} 个单价/补贴金额冲突 · ${missN} 个云文档缺补贴项 · 站长：一致 ${s.站长一致 || 0}、换人 ${staffN}、云端多写 ${staffExtraN}、多写号码 ${staffMorePh}、电话不同 ${staffPhoneN} · ${gpN} 项全站通用政策（其中 ${policyMissN} 站云文档缺项）· 政策列标记读法：✓/✗ = 站点表/云文档 · 点击任意一行查看两侧原文`;

  $('siteTable').querySelectorAll('tr[data-site]').forEach(tr => {
    tr.addEventListener('click', () => {
      const key = tr.dataset.site;
      state.tbl.detailKey = state.tbl.detailKey === key ? null : key;
      renderSiteDiff();
      if (state.tbl.detailKey) $('siteDetailCard').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    });
  });
  bindCopyButtons($('siteTable'), rowCopy);
  renderSiteGlobal();
  renderSiteDetail();
}

// 复制按钮：文本放闭包里，避免把整段话塞进 HTML 属性
function bindCopyButtons(root, map) {
  root.querySelectorAll('[data-copy-id]').forEach(btn => {
    btn.addEventListener('click', async e => {
      e.stopPropagation();
      const text = map[btn.dataset.copyId];
      if (text == null) return;
      let ok = false;
      try { const r = await appApi.copyText(text); ok = !!(r && r.ok); } catch (_) { ok = false; }
      if (!ok) { toast('复制失败，可手动选中文字', true); return; }
      const old = btn.dataset.label || '复制';
      btn.textContent = '已复制';
      btn.classList.add('copied');
      clearTimeout(btn._t);
      btn._t = setTimeout(() => { btn.textContent = old; btn.classList.remove('copied'); }, 1400);
    });
  });
}

// 全站通用政策：既要知道有哪几项，也要一眼看出「哪些站没有」
const GLOBAL_LEVEL = { all: '全站通用', most: '多数站点', half: '约半数' };

function renderSiteGlobal() {
  const r = state.tbl.siteResult;
  const card = $('siteGlobalCard');
  const list = (r && r.globalPolicy) || [];
  if (!list.length) { card.classList.add('hidden'); return; }
  card.classList.remove('hidden');

  const total = Math.max(...list.map(g => g.total || 0), 0);
  $('siteGlobalHint').textContent =
    `共 ${total} 站 · ${list.length} 项政策 · 先看上面原文整句的分组，再看逐项缺哪些站`;

  const copyMap = {};
  let seq = 0;
  const copyBtn = (text, tip) => {
    const id = 'gl' + (++seq);
    copyMap[id] = text;
    return `<button class="copy-mini" data-copy-id="${id}" data-label="复制名单" title="${esc(tip)}">复制名单</button>`;
  };
  const chips = names => names.map(n => `<span class="miss-chip">${esc(n)}</span>`).join('');
  // 一侧的覆盖情况：有/没有，缺的站点全量可查
  const sideBlock = (label, have, miss, t) => {
    if (!miss.length) return `<div class="miss-line ok"><b>${label}</b> ${have}/${t} 站全都有</div>`;
    const names = miss.map(m => m.name);
    const btn = copyBtn(`${label}没写（${miss.length} 站）：${names.join('、')}`, `复制${label}缺的站点名单`);
    if (!have) {
      return `<div class="miss-line bad"><b>${label}</b> 整表都没写（0/${t}）${btn}</div>`;
    }
    const body = `<span class="miss-list">${chips(names)}</span>`;
    const wrap = miss.length <= 8 ? body
      : `<details class="miss-fold"><summary>展开这 ${miss.length} 站名单</summary>${body}</details>`;
    return `<div class="miss-line ${miss.length > have ? 'bad' : 'warn'}">` +
      `<b>${label}</b> ${have}/${t} 站有，<em class="miss-num">${miss.length} 站没有</em>${btn}${wrap}</div>`;
  };
  // 「怎么写的」：只在一项对应多种写法时才显示，避免每张卡都堆字
  const variantLine = g => {
    const sk = Object.keys(g.siteVariants || {}), ck = Object.keys(g.cloudVariants || {});
    if (sk.length + ck.length <= 1) return '';
    const fmt = v => Object.entries(v || {}).map(([k, n]) => `${k} ${n} 站`).join('、') || '未写';
    return `<div class="global-sub">写法：站点表 ${esc(fmt(g.siteVariants))} ｜ 云文档 ${esc(fmt(g.cloudVariants))}</div>`;
  };
  // 原句摘录：整句原文（带括号说明），让人确认「站点表那句 首月车电住宿三免一，前七天保底300」云文档有没有
  const sampleLine = g => {
    const one = arr => (arr || [])[0] || '';
    const a = one(g.siteRaw) || one(g.siteSamples);
    const b = one(g.cloudRaw) || one(g.cloudSamples);
    if (!a && !b) return '';
    const clip = s => (s.length > 60 ? s.slice(0, 60) + '…' : s);
    return `<div class="global-samples">` +
      (a ? `<span>站点表原文：<i>${esc(clip(a))}</i></span>` : '') +
      (b ? `<span>云文档原文：<i>${esc(clip(b))}</i></span>` : '') +
      `</div>`;
  };

  // 组合卡：原文常一句里写两件事，逐项看会漏掉「只给了三免一、没给保底」这种半截情况
  const comboBlock = () => {
    const cb = r.policyCombo;
    if (!cb) return '';
    const rowsDef = [
      { k: 'both', lab: '两项都写全', cls: 'ok' },
      { k: 'onlyCar', lab: '只有三免一／首月免（缺七天保底）', cls: 'warn' },
      { k: 'onlyKeep', lab: '只有七天保底（缺三免一）', cls: 'warn' },
      { k: 'none', lab: '两项都没写', cls: 'bad' }
    ];
    const cellOf = (arr, side, lab) => {
      if (!arr.length) return `<div class="combo-cell mute"><b>0</b> 站</div>`;
      const names = arr.map(x => x.name);
      const btn = copyBtn(`${lab}（${names.length} 站）：${names.join('、')}`, '复制这份名单');
      const chipsHtml = `<span class="miss-list">${chips(names)}</span>`;
      const body = names.length <= 5 ? chipsHtml
        : `<details class="miss-fold"><summary>看这 ${names.length} 站名单</summary>${chipsHtml}</details>`;
      return `<div class="combo-cell ${lab.includes('站点表') ? 'side-a' : 'side-b'}"><b>${arr.length}</b> 站 ${btn}${body}</div>`;
    };
    const allTxt = cb.allSite
      ? `站点表 ${cb.total}/${cb.total} 全站都写了`
      : `不是全站：站点表 ${cb.site.both.length}/${cb.total} 站写全`;
    return `<div class="combo">
      <div class="combo-head">
        <span class="combo-tag">原文</span>
        <span class="combo-text">${esc(cb.rawText || '（两侧都没写出整句）')}</span>
        <span class="global-badge ${cb.allSite ? 'ok' : 'bad'}">${esc(allTxt)}</span>
      </div>
      <div class="combo-sub">这一句里其实有两件事：<b>车电住宿优惠</b>（三免一／首月免）和<b>七天保底</b>。下表按「这两件一起给了没有」分四类点名，云文档缺的可以直接按「政策补写」导出。` +
      (cb.rawCloud && cb.rawCloud !== cb.rawText
        ? `<br>云文档写的是：<i class="combo-raw">${esc(cb.rawCloud.length > 80 ? cb.rawCloud.slice(0, 80) + '…' : cb.rawCloud)}</i>`
        : (cb.rawCloud ? '' : '<br>云文档没把这两件写成一句（多半拆开写了或整段没写）。')) +
      `</div>
      <div class="combo-table">
        <div class="combo-tr combo-th"><span>情况</span><span>站点表</span><span>云文档</span></div>
        ${rowsDef.map(d => {
      const a = cb.site[d.k] || [], b = cb.cloud[d.k] || [];
      const zero = !a.length && !b.length;
      return `<div class="combo-tr${zero ? ' zero' : ''}">
            <span class="combo-lab ${d.cls}">${esc(d.lab)}</span>
            ${cellOf(a, 'site', `站点表·${d.lab}`)}
            ${cellOf(b, 'cloud', `云文档·${d.lab}`)}
          </div>`;
    }).join('')}
      </div>
      <div class="combo-tip">云文档漏写 <b>${cb.miss.any} 站</b>（站点表有、云文档缺）：只缺保底 ${cb.miss.keepOnly} 站 · 只缺三免一 ${cb.miss.carOnly} 站 · 两项都缺 ${cb.miss.both} 站。导出「云文档修订清单」→「政策补写」页，每站一句，复制粘贴即可。</div>
    </div>`;
  };

  $('siteGlobalBody').innerHTML = comboBlock() +
    list.map((g, i) => {
    const lv = GLOBAL_LEVEL[g.level] || '多数站点';
    const cls = g.level === 'all' ? 'ok' : g.level === 'half' ? 'warn' : 'mute';
    // 一边写、一边几乎没写：徽章直接点出是哪边缺，比笼统写「全站通用」实在
    const badge = g.gapSide
      ? `<span class="global-badge warn">${g.gapSide === 'cloud' ? '云文档缺得多' : '站点表缺得多'}</span>`
      : `<span class="global-badge ${cls}">${lv}</span>`;
    const verdict = (g.allSite && g.allCloud)
      ? '所有站点两侧都写了'
      : `站点表 ${g.siteCount}/${g.total}${g.allSite ? '（全站）' : `（缺 ${g.total - g.siteCount}）`} · 云文档 ${g.cloudCount}/${g.total}${g.allCloud ? '（全站）' : `（缺 ${g.total - g.cloudCount}）`}`;
    return `<div class="global-row lv-${g.level}">
      <div class="global-head">
        <span class="global-idx">${i + 1}</span>
        <span class="global-key">${esc(g.label || g.key)}</span>
        ${badge}
        <span class="global-count mono">站点表 ${g.siteCount}/${g.total} · 云文档 ${g.cloudCount}/${g.total}</span>
      </div>
      <div class="global-verdict ${g.allSite && g.allCloud ? 'ok' : 'warn'}">${esc(verdict)}</div>
      ${variantLine(g)}
      ${sampleLine(g)}
      ${sideBlock('站点表', g.siteCount, g.missSite || [], g.total)}
      ${sideBlock('云文档', g.cloudCount, g.missCloud || [], g.total)}
    </div>`;
  }).join('');
  bindCopyButtons($('siteGlobalBody'), copyMap);
}

function renderSiteDetail() {
  const r = state.tbl.siteResult;
  const card = $('siteDetailCard');
  if (!r || !state.tbl.detailKey) { card.classList.add('hidden'); return; }
  const x = r.rows.find(y => y.site.sheet + ':' + y.site.row === state.tbl.detailKey);
  if (!x) { card.classList.add('hidden'); return; }
  card.classList.remove('hidden');
  $('siteDetailTitle').textContent = `${x.site.name} · 两侧原文对照`;

  const detailCopy = {};
  let detailSeq = 0;
  // 每一行两侧都挂复制按钮：核对的人不用选中文本，直接复制去改云文档
  const line = (label, a, b, st, copy) => {
    const mark = st && !['same', 'skip', 'order', 'bothEmpty', 'cloudEmpty', 'siteEmpty', 'bothUnparsed'].includes(st) ? ' diff-mark' : '';
    const cv = copy || {};
    const textOf = which => {
      if (cv[which]) return String(cv[which]);
      const v = which === 'a' ? a : b;
      const t = v == null ? '' : String(v).trim();
      return t && t !== '—' ? t : '';
    };
    const btn = which => {
      const txt = textOf(which);
      if (!txt) return '';
      const id = 'd' + (++detailSeq);
      detailCopy[id] = txt;
      const lab = which === 'a' ? '复制站点表' : '复制云文档';
      return `<button class="copy-mini cell-copy" data-copy-id="${id}" data-label="复制" title="${lab}这一格">复制</button>`;
    };
    return `<div class="site-detail-row"><div>${esc(label)}</div>` +
      `<div class="side-a${mark}${textOf('a') ? ' has-copy' : ''}"><span class="cell-text">${esc(a || '—')}</span>${btn('a')}</div>` +
      `<div class="${mark.trim()}${textOf('b') ? ' has-copy' : ''}"><span class="cell-text">${esc(b || '—')}</span>${btn('b')}</div></div>`;
  };
  const sub = x.subsidy;
  // 固定项与每单浮动分开写，浮动项后面带上计价单位，方便直接对「多少钱一公里/一公斤」
  const perUnit = i => (i.key === '距离补贴' ? '/公里' : i.key === '重量补贴' ? '/公斤' : '/单');
  const subTextOf = sb => {
    if (!sb.items.length) return '（未写补贴金额）';
    const parts = [];
    parts.push((sb.fixed || []).length
      ? sb.fixed.map(i => i.key === '冲单奖励' && i.note
        ? `${i.key}：${i.note}`
        : `${i.key} ${amtText(i)}元`).join('\n') + `\n补贴合计 ${sb.fixedTotal} 元`
      : '（无固定补贴）');
    // 车电/住宿是要从工资里扣的钱，单独一段，别和补贴加在一起
    if ((sb.deductions || []).length) {
      parts.push('应扣费用\n' + sb.deductions.map(i => `${i.key} ${amtText(i)}元`).join('\n') +
        `\n扣费合计 ${sb.deductText || sb.deductTotal} 元`);
    }
    if ((sb.perOrder || []).length) {
      parts.push(`每单浮动：${sb.perOrder.map(i => `${i.key.replace('补贴', '')} ${i.amount}元${perUnit(i)}`).join('、')}`);
    }
    return parts.join('\n\n');
  };
  const subText = sub.items.length ? subTextOf(sub) : '（站点表未写补贴金额）';
  const cloudSubText = x.cloudSubsidy.items.length ? subTextOf(x.cloudSubsidy) : '（云文档未写具体金额）';
  const pd = x.policyDetail || {};
  const featText = f => Object.keys(f || {}).map(k => `${k}：${f[k]}`).join('\n') || '';
  let policyExtra = '';
  if (pd.onlyA && pd.onlyA.length) policyExtra += `<div class="site-detail-note">站点表多写：${esc(pd.onlyA.join('、'))}</div>`;
  if (pd.onlyB && pd.onlyB.length) policyExtra += `<div class="site-detail-note">云文档多写：${esc(pd.onlyB.join('、'))}</div>`;
  if (pd.valDiff && pd.valDiff.length) policyExtra += `<div class="site-detail-note">数值不同：${esc(pd.valDiff.map(k => `${k}（${pd.fa[k]} vs ${pd.fb[k]}）`).join('、'))}</div>`;

  const ck = k => (x.checks.find(c => c.key === k) || {}).state;
  const uc = x.unitCmp || {};
  const pc = x.perCmp || { hard: [], soft: [], missing: [] };
  const perState = k => {
    if ((pc.hard || []).some(z => z.key === k)) return 'diff';
    if ((pc.soft || []).some(z => z.key === k)) return 'near';
    if ((pc.missing || []).some(z => z.key === k)) return 'missing';
    return 'same';
  };
  const unitTextA = uc.a || (sub.units.join(' / ') + (sub.units.length ? ' 元/单' : ''));
  const unitTextB = uc.b || ((x.cloudUnit || []).join(' / ') + (x.cloudUnit && x.cloudUnit.length ? ' 元/单' : ''));
  const st = x.staffCmp || { a: [], b: [], onlyA: [], onlyB: [], phoneDiff: [], state: 'bothEmpty' };
  const staffText = list => (list || []).map(p => p.name + (p.phone ? ' ' + p.phone : '')).filter(Boolean).join('\n') || '—';
  // 有字却抽不出人时，把原文照抄出来，别让人误以为云文档空着
  const staffSide = (list, raw) => {
    const t = (list || []).map(p => (p.name || '') + (p.phone ? ' ' + p.phone : '')).filter(Boolean).join('\n');
    if (t) return t;
    return raw ? `（原文）${raw}` : '—';
  };
  // 通用政策：两项各自「站点表有没有 / 云文档有没有」，缺的那项直接给出要补的整句
  const policyMarkRow = () => {
    const pm = x.policyMark || {};
    if (!pm.items || !pm.items.length) return '';
    const chipsHtml = pm.items.filter(it => it.a || it.b).map(it =>
      `<span class="pol-chip big" title="${esc(it.key)}：站点表 ${it.a ? '写了' : '没写'}｜云文档 ${it.b ? '写了' : '没写'}">` +
      `${esc(it.short)} <b class="${it.a ? 'yes' : 'no'}">${it.a ? '✓' : '✗'}</b>` +
      `<i class="pol-sep">/</i><b class="${it.b ? 'yes' : 'no'}">${it.b ? '✓' : '✗'}</b></span>`).join('');
    const missKeys = (pm.missCloud || []).map(k => (pm.items.find(i => i.key === k) || {}).short || k);
    let note = '<div class="site-detail-note ok">两项政策两侧都写了</div>';
    if (missKeys.length) {
      const id = 'd' + (++detailSeq);
      const txt = pm.suggest || missKeys.join('、');
      detailCopy[id] = txt;
      note = `<div class="site-detail-note diff-mark">云文档缺「${esc(missKeys.join('、'))}」` +
        `<button class="copy-mini pol-copy" data-copy-id="${id}" data-label="复制补写" title="复制这句补到云文档">复制补写</button>` +
        `<div class="pol-suggest">补：${esc(txt)}</div></div>`;
    } else if ((pm.missSite || []).length) {
      note = `<div class="site-detail-note">站点表没写「${esc(pm.missSite.join('、'))}」，云文档有，确认是否保留</div>`;
    }
    return `<div class="site-detail-row"><div>通用政策</div><div class="span2">` +
      `<div class="pol-chips">${chipsHtml}</div>${note}` +
      `<div class="site-detail-note mute">标记读法：前一个 ✓/✗ 是站点表，后一个是云文档</div></div></div>`;
  };
  $('siteDetailBody').innerHTML =
    '<div class="site-detail-grid">' +
    '<div class="site-detail-row head"><div>对比项</div><div class="side-a">站点自查表（' + esc(x.site.sheet + ' 第' + x.site.row + '行') + '）</div><div>云文档（' + esc(x.cloud ? '第' + x.cloud.row + '行' : '—') + '）</div></div>' +
    line('站点名称', x.site.name, x.cloud ? x.cloud.name : '', ck('name')) +
    line('站长 · 电话', staffSide(st.a, st.rawA), staffSide(st.b, st.rawB), ck('staff')) +
    ((st.issues || []).length
      ? `<div class="site-detail-row"><div>站长核对</div><div class="span2">` +
        `<span class="site-state ${STAFF_CLASS[st.state] || 'mute'}">${esc(STAFF_TEXT[st.state] || st.state)}</span>` +
        (st.issues || []).map(t => `<div class="site-detail-note${st.state === 'diff' ? ' diff-mark' : ''}">· ${esc(t)}</div>`).join('') +
        '</div></div>'
      : '') +
    line('站点位置', x.site.address, x.cloud ? x.cloud.address : '', ck('addr')) +
    line('单价阶梯', unitTextA, unitTextB, ck('unit')) +
    line('首月单价', (x.firstCmp || {}).a, (x.firstCmp || {}).b, ck('first')) +
    line('补贴构成', subText, cloudSubText, ck('subsidy')) +
    line('补贴与扣费汇总', x.paragraph || '（站点表没写出可用补贴）', x.cloudParagraph || '（云文档没写出可用补贴）', ck('subsidy'),
      { a: x.paragraph, b: x.cloudParagraph }) +
    line('重量规则', x.subsidy.weightText || '—', (x.cloudSubsidy && x.cloudSubsidy.weightText) || '—', perState('重量补贴')) +
    line('距离规则', x.subsidy.distText || '—', (x.cloudSubsidy && x.cloudSubsidy.distText) || '—', perState('距离补贴')) +
    line('政策要素', featText(pd.fa), featText(pd.fb), ck('policy')) +
    policyMarkRow() +
    line('政策原文', x.site.policy || x.site.other || '', x.cloud ? (x.cloud.policy || x.cloud.unitText) : '', '') +
    '</div>' +
    (() => {
      const cm = x.subsidyCmp || {};
      const bits = [];
      if (uc.reason === 'tier') {
        bits.push(`<div class="site-detail-note diff-mark">单价阶梯不一致：${esc(uc.brief || '两表档位覆盖不同')}` +
          (uc.wage ? `；${esc(uc.wage)}` : '') + '</div>');
      } else if (uc.reason === 'price') {
        bits.push(`<div class="site-detail-note diff-mark">单价金额不一致：站点表 ${esc(unitTextA || '未写')}，云文档 ${esc(unitTextB || '未写')}` +
          (uc.wage ? `；${esc(uc.wage)}` : '') + '</div>');
      }
      // 站长差异已经在上面「站长核对」独立一行里逐条写了，这里不再重复
      (pc.hard || []).forEach(h => bits.push(`<div class="site-detail-note diff-mark">${esc(h.key)}规则不一致：${esc(h.aText || '')} ↔ ${esc(h.bText || '')}</div>`));
      (pc.soft || []).forEach(h => bits.push(`<div class="site-detail-note">${esc(h.key)}写法不同（金额按各自规则执行）：${esc(h.aText || '')} ↔ ${esc(h.bText || '')}</div>`));
      (pc.missing || []).forEach(h => bits.push(`<div class="site-detail-note">${h.side === 'cloud' ? '云文档未写' : '站点表未写'}${esc(h.key)}：${esc(h.text || '')}</div>`));
      const fixedDiff = (cm.valDiff || []).filter(d => !d.perOrder);
      if (fixedDiff.length) bits.push(`<div class="site-detail-note diff-mark">补贴金额冲突：${esc(fixedDiff.map(d => `${d.key} 站点表${d.aText || d.a + '元'} / 云文档${d.bText || d.b + '元'}`).join('；'))}</div>`);
      if (cm.onlyA && cm.onlyA.length) {
        // 车电/住宿是应扣，不是补贴，分开说，免得看的人以为是漏了福利
        const dedKeys = (x.subsidy.deductions || []).map(i => i.key);
        const ded = cm.onlyA.filter(k => dedKeys.includes(k));
        const oth = cm.onlyA.filter(k => !dedKeys.includes(k));
        if (oth.length) bits.push(`<div class="site-detail-note">云文档未写补贴：${esc(oth.join('、'))}</div>`);
        if (ded.length) bits.push(`<div class="site-detail-note diff-mark">云文档未写应扣费用：${esc(ded.join('、'))}</div>`);
      }
      return bits.join('');
    })() + policyExtra +
    `<div class="site-detail-note">配对方式：${esc(x.matchBy || '未匹配')} ｜ 站点表原值：${esc(x.site.contact || '—')} ｜ 云文档原值：${esc((x.cloud && x.cloud.contact) || '—')}</div>`;
  bindCopyButtons($('siteDetailBody'), detailCopy);
}

$('siteDetailClose').addEventListener('click', () => { state.tbl.detailKey = null; renderSiteDiff(); });
$('siteDetailClose2').addEventListener('click', () => { state.tbl.detailKey = null; renderSiteDiff(); });
$('siteOnlyBad').addEventListener('change', e => { state.tbl.onlyBad = e.target.checked; renderSiteDiff(); });
$('siteOnlyStaff').addEventListener('change', e => { state.tbl.onlyStaff = e.target.checked; renderSiteDiff(); });
$('siteOnlyPolicy').addEventListener('change', e => { state.tbl.onlyPolicy = e.target.checked; renderSiteDiff(); });
$('siteExport').addEventListener('click', async () => {
  if (!state.tbl.siteResult) return;
  const r = await appApi.siteExport(state.tbl.siteResult, '站点综合对比.xlsx');
  if (r && r.ok) toast('已导出：' + r.path); else if (r && !r.canceled) toast(r.error || '导出失败', true);
});
$('siteExportCloudFix').addEventListener('click', async () => {
  if (!state.tbl.siteResult) { toast('先跑一次站点对比', true); return; }
  const r = await appApi.siteExportCloudFix(state.tbl.siteResult, '云文档修订清单.xlsx');
  if (r && r.ok) toast(`已导出：${r.path}（${r.sites} 个站、${r.fixes} 处待改）`);
  else if (r && !r.canceled) toast(r.error || '导出失败', true);
});

function applyTblMode() {
  document.querySelectorAll('[data-field-mode]').forEach(el => {
    el.style.display = state.tbl.mode === 'field' ? '' : 'none';
  });
  if (state.tbl.mode === 'site') {
    $('tblResult').classList.add('hidden');
    if (state.tbl.siteResult) $('siteResult').classList.remove('hidden');
  } else {
    $('siteResult').classList.add('hidden');
    if (state.tbl.result) $('tblResult').classList.remove('hidden');
  }
}
$('tblMode').addEventListener('change', e => {
  state.tbl.mode = e.target.value;
  applyTblMode();
});
applyTblMode();

function renderWorkbookDiff(r) {
  if (!r || !r.ok) return;
  const LABEL = { changed: '值不同', onlyA: '仅表A有', onlyB: '仅表B有' };
  const cols = ['工作表', '单元格', '状态', '表A', '表B'];
  const rows = (r.diffs || []).map(d => [
    esc(d.sheet), `<span class="mono">${esc(d.cell)}</span>`,
    `<span class="site-state ${d.state === 'changed' ? 'bad' : 'warn'}">${LABEL[d.state] || esc(d.state)}</span>`,
    esc(d.a), esc(d.b)
  ]);
  $('tblTable').innerHTML = tableHTML(cols, rows);
  const s = r.summary || {};
  $('tblTableFoot').textContent = `共 ${(r.sheets || []).filter(x => x.state === 'both').length} 个工作表配对 · ${s.单元格不同 || 0} 处值不同 · ${s.仅在表A || 0} 处仅表A有 · ${s.仅在表B || 0} 处仅表B有 · 表A另有 ${s.仅在表A的工作表 || 0} 个表、表B另有 ${s.仅在表B的工作表 || 0} 个表未配对`;
  $('siteResult').classList.add('hidden');
  $('tblResult').classList.remove('hidden');
}

function renderTableDiff() {
  const r = state.tbl.result;
  if (!r || !r.ok) return;
  $('siteResult').classList.add('hidden');
  $('tblResult').classList.remove('hidden');
  const s = r.summary || {};
  $('tblStats').innerHTML = statCards([
    { lab: '差异总计', val: r.total, foot: `A ${r.meta.rowsA} 行 / B ${r.meta.rowsB} 行`, cls: 'warn' },
    { lab: '字段不一致', val: s['字段不一致'] || 0, foot: '同主键不同值' },
    { lab: '仅在站点表', val: s['仅在站点表'] || 0, foot: '云文档缺失' },
    { lab: '仅在云文档', val: s['仅在云文档'] || 0, foot: '站点表缺失' },
    { lab: '完全一致行', val: r.identicalRows, foot: '按主键匹配', cls: 'good' }
  ]);
  $('tblMeta').textContent = `主键：${r.meta.keyA} ↔ ${r.meta.keyB} · 表头第 ${r.meta.headerA} / ${r.meta.headerB} 行`;
  const tabs = [['fieldDiffs', '字段差异', s['字段不一致'] || 0], ['onlyA', '仅在站点表', s['仅在站点表'] || 0], ['onlyB', '仅在云文档', s['仅在云文档'] || 0]];
  $('tblTabs').innerHTML = tabs.map(t => `<button class="chip ${state.tbl.tab === t[0] ? 'active' : ''}" data-tbl-tab="${t[0]}">${t[1]} · ${t[2]}</button>`).join('');
  document.querySelectorAll('[data-tbl-tab]').forEach(b => b.addEventListener('click', () => { state.tbl.tab = b.dataset.tblTab; renderTableDiff(); }));
  let rows = [], cols = [];
  if (state.tbl.tab === 'fieldDiffs') {
    cols = ['主键', '字段', '站点表值', '云文档值', '站点行', '云文档行'];
    rows = r.fieldDiffs.map(d => [esc(d.key), esc(d.field), esc(d.aValue), esc(d.bValue), d.rowA, d.rowB]);
  } else {
    // 「仅在站点表 / 仅在云文档」带出整行内容，直接照着改
    const isA = state.tbl.tab === 'onlyA';
    const list = isA ? r.onlyA : r.onlyB;
    const headers = (isA ? r.meta.headersA : r.meta.headersB) || [];
    const side = isA ? '站点表' : '云文档';
    // 只保留至少有一行有值的列，避免空列占宽
    const used = headers.filter(h => list.some(d => d.fields && String(d.fields[h] || '').trim()));
    cols = ['主键', `${side}行号`, ...used];
    rows = list.map(d => [esc(d.key), d.row, ...used.map(h => esc((d.fields && d.fields[h]) || ''))]);
  }
  $('tblTable').innerHTML = tableHTML(cols, rows);
  $('tblTableFoot').textContent = `共 ${rows.length} 条记录`;
}

$('tblRun').addEventListener('click', async () => {
  if (!hasPath(state.tbl.fileA) || !hasPath(state.tbl.fileB)) { toast('请先选择两份表格', true); return; }
  const btn = $('tblRun'); loading(btn, true);
  const mode = state.tbl.mode;
  const title = mode === 'site' ? '正在做站点综合对比…'
    : mode === 'text' ? '正在做文字摘要对比…'
      : mode === 'workbook' ? '正在做工作簿逐格对比…' : '正在做逐字段对比…';
  taskProgress.start('compare', title, '正在读取两份表格…');
  try {
    if (mode === 'text' || mode === 'workbook') {
      const r = mode === 'text'
        ? await appApi.workbookTextCompare(state.tbl.fileA.path, state.tbl.fileB.path)
        : await appApi.workbookCompare(state.tbl.fileA.path, state.tbl.fileB.path);
      loading(btn, false);
      if (!r || !r.ok) { taskProgress.fail(); toast('比对失败：' + (r && r.error || '未知错误'), true); return; }
      state.tbl.workbookResult = r;
      state.tbl.result = null;
      renderWorkbookDiff(r);
      taskProgress.finish(`比对完成：${r.summary.单元格不同} 处值不同，${r.summary.仅在表A + r.summary.仅在表B} 处单边多出`);
      toast(`${mode === 'text' ? '文字摘要对比' : '工作簿逐格对比'}完成：${r.summary.单元格不同} 处值不同，${r.summary.仅在表A + r.summary.仅在表B} 处单边多出`);
      return;
    }
    if (mode === 'site') {
      const r = await appApi.siteCompare(state.tbl.fileA.path, state.tbl.fileB.path, {});
      loading(btn, false);
      if (!r || !r.ok) { taskProgress.fail(); toast('比对失败：' + (r && r.error || '未知错误'), true); return; }
      state.tbl.siteResult = r;
      state.tbl.detailKey = null;
      renderSiteDiff();
      taskProgress.finish(`对比完成：${r.summary.已匹配} 个站点配对，${r.summary.存在差异} 个需核对`);
      if (r.meta && r.meta.orderPaired) {
        toast(`站名没有对上，已按顺序临时配对 ${r.meta.orderPaired} 组，请先确认是否同一站点；项目差异已列出`);
      } else if (!r.summary.已匹配) {
        const a = (r.rows || []).slice(0, 3).map(x => x.site && x.site.name).filter(Boolean).join('、');
        const b = (r.unmatchedCloud || []).slice(0, 3).map(x => x.name).filter(Boolean).join('、');
        toast(`站点对比完成，但没有对上任何站点：站点表 ${r.summary.站点总数} 个（如 ${a || '—'}），云文档 ${r.summary.云文档行数} 个（如 ${b || '—'}）。请确认两份表是同一批站点`, true);
      } else {
        toast(`站点综合对比完成：${r.summary.已匹配} 个站点配对，${r.summary.存在差异} 个需核对`);
      }
      return;
    }
    const options = {
      headerA: Math.max(0, Number($('tblHeaderA').value) - 1),
      headerB: Math.max(0, Number($('tblHeaderB').value) - 1),
      keyA: Math.max(0, Number($('tblKeyA').value)),
      keyB: Math.max(0, Number($('tblKeyB').value))
    };
    const r = await appApi.tableCompare(state.tbl.fileA.path, state.tbl.fileB.path, options);
    loading(btn, false);
    if (!r || !r.ok) { taskProgress.fail(); toast('比对失败：' + (r && r.error || '未知错误'), true); return; }
    state.tbl.result = r; state.tbl.tab = 'fieldDiffs'; renderTableDiff();
    taskProgress.finish(`比对完成，共 ${r.total} 处差异`);
    toast(`比对完成，共 ${r.total} 处差异`);
  } catch (e) {
    loading(btn, false);
    taskProgress.fail();
    toast('比对失败：' + (e && e.message || '未知错误'), true);
  }
});
$('tblExport').addEventListener('click', async () => {
  if (state.tbl.workbookResult) {
    const r = await appApi.workbookExport(state.tbl.workbookResult, '工作簿逐格对比.xlsx');
    if (r && r.ok) toast('已导出：' + r.path); else if (r && !r.canceled) toast(r.error, true);
    return;
  }
  if (!state.tbl.result) return;
  const r = await appApi.tableExport(state.tbl.result, '表格差异报告.xlsx');
  if (r && r.ok) toast('已导出：' + r.path); else if (r && !r.canceled) toast(r.error, true);
});

/* ---------------- 薪资拆分 ---------------- */
bindDropzone('splitDrop', 'excel', f => {
  state.split.file = f;
  setFileLabel('splitFile', f);
  $('splitResultCard').classList.add('hidden');
});
$('splitRun').addEventListener('click', async () => {
  if (!hasPath(state.split.file)) { toast('请先选择月度薪资表', true); return; }
  const btn = $('splitRun'); loading(btn, true);
  taskProgress.start('split', '正在按专员拆分…', '正在读取表格结构…');
  const r = await appApi.salarySplit(state.split.file.path).catch(e => ({ ok: false, error: e.message }));
  loading(btn, false);
  if (!r || !r.ok) { taskProgress.fail(); toast('拆分失败：' + ((r && r.error) || '未知错误'), true); return; }
  const lockedTmp = r.locked || [];
  taskProgress.finish(lockedTmp.length
    ? `已拆出 ${r.count} 份，${lockedTmp.length} 份因文件被占用未更新`
    : `已拆出 ${r.count} 份，已放到桌面文件夹`);
  state.split.result = r;
  $('splitResultCard').classList.remove('hidden');
  const locked = r.locked || [];
  const warnings = r.warnings || [];
  $('splitResultTitle').textContent = locked.length ? `已拆出 ${r.count} 份，有 ${locked.length} 份未能更新` : `已拆出 ${r.count} 份`;
  $('splitResultSub').textContent = `${r.group || ''}${r.month ? ' · ' + r.month + '月' : ''} · ${r.folder}`
    + (locked.length ? ` · 以下文件正在 WPS / Excel 中打开，关闭后重新拆分即可：${locked.map(x => x.name).join('、')}` : '')
    + (warnings.length ? ` · 校验提示：${warnings.join('；')}` : '');
  $('splitList').innerHTML = (r.files || []).map(x =>
    `<li>${esc(x.file)} <span class="muted">（明细 ${x.detailCount} 条）</span></li>`).join('');
  if (locked.length) toast(`有 ${locked.length} 份文件正被 WPS / Excel 占用，未能更新：${locked.map(x => x.name).join('、')}。关闭后重新拆分即可`, true);
  else if (warnings.length) toast(`已拆出 ${r.count} 份，但有校验提示：${warnings.join('；')}`, true);
  else toast(`已按专员拆出 ${r.count} 份，放在桌面「${r.folder.split(/[\\/]/).pop()}」`);
});
$('splitOpenFolder').addEventListener('click', async () => {
  const r = state.split.result;
  if (!r || !r.folder) return;
  const x = await appApi.openPath(r.folder);
  if (x && x.ok === false) toast(x.error || '打不开文件夹', true);
});

/* ---------------- 入职漏斗（嵌入完整网页版） ---------------- */
let funnelUrl = '';
let funnelLoaded = false;
async function loadFunnelWeb() {
  if (funnelLoaded) return;
  const frame = $('fnFrame');
  if (!frame.getAttribute('src')) {
    try {
      const r = await appApi.funnelWebUrl();
      if (r && r.ok && r.url) {
        funnelUrl = r.url;
        frame.src = r.url;
        funnelLoaded = true;
        frame.addEventListener('load', () => { $('fnFrameLoading').classList.add('hidden'); });
      } else {
        $('fnFrameLoading').textContent = '分析器服务未就绪，请重启软件后重试';
      }
    } catch (e) {
      $('fnFrameLoading').textContent = '加载失败：' + (e.message || e);
    }
  }
}
$('fnOpenExternal').addEventListener('click', () => { if (funnelUrl) appApi.openExternal(funnelUrl); });

/* ---------------- 在线更新 ---------------- */
const updState = {
  info: null, config: null, localVersion: '', checking: false, downloading: false,
  percent: 0, speed: 0, lastAt: 0, lastBytes: 0, phase: '', error: ''
};

function fmtBytes(n) {
  const v = Number(n) || 0;
  if (v >= 1048576) return (v / 1048576).toFixed(v >= 104857600 ? 0 : 1) + ' MB';
  if (v >= 1024) return (v / 1024).toFixed(0) + ' KB';
  return v ? v + ' B' : '—';
}

function fmtSpeed(bps) {
  const v = Number(bps) || 0;
  if (v < 1024) return '';
  if (v < 1048576) return (v / 1024).toFixed(0) + ' KB/s';
  return (v / 1048576).toFixed(1) + ' MB/s';
}

function fmtEta(sec) {
  if (!isFinite(sec) || sec <= 0) return '';
  if (sec < 60) return Math.ceil(sec) + ' 秒';
  const m = Math.floor(sec / 60);
  const s = Math.round(sec % 60);
  return m + ' 分' + (s ? s + ' 秒' : '');
}

/** 进度同时更新弹窗和顶部更新条（关掉弹窗也看得到） */
function setUpdateProgress(percent, label, extra) {
  const p = Math.max(0, Math.min(100, Math.round(Number(percent) || 0)));
  updState.percent = p;
  const bar = $('umBar');
  if (bar) bar.style.width = p + '%';
  const pct = $('umPercent');
  if (pct) pct.textContent = p + '%';
  if (label) {
    const l = $('umLabel');
    if (l) l.textContent = label;
  }
  const d = $('umDetail');
  if (d) d.textContent = extra || '';

  const ub = $('ubBar');
  if (ub) ub.style.width = p + '%';
  const wrap = $('ubProgressWrap');
  if (wrap) wrap.classList.toggle('hidden', !updState.downloading);
  const barBox = $('umBarBox');
  const running = updState.downloading && p < 100;
  if (barBox) barBox.classList.toggle('running', running);
  if (wrap) wrap.classList.toggle('running', running);
}

function renderUpdateBanner(info) {
  const banner = $('updateBanner');
  const btn = $('versionText');
  const has = !!(info && info.hasUpdate);
  if (btn) btn.classList.toggle('has-update', has);
  if (!banner) return;
  if (!has) { banner.classList.add('hidden'); return; }
  const latest = info.latest || {};
  $('ubTitle').textContent = '发现新版本 v' + latest.version;
  const bits = [];
  if (latest.date) bits.push(latest.date + ' 发布');
  if (latest.size) bits.push(fmtBytes(latest.size));
  if (latest.notes && latest.notes.length) bits.push(latest.notes[0]);
  $('ubSub').textContent = bits.join(' · ');
  $('ubNow').textContent = updState.downloading ? '查看进度' : '立即更新';
  banner.classList.remove('hidden');
}

function openUpdateModal() {
  $('updateModal').classList.remove('hidden');
}

function closeUpdateModal(force) {
  if (updState.downloading && !force) {
    // 下载途中关掉弹窗不算中断：进度条挂在顶部更新条上，随时点「查看进度」回来
    $('updateModal').classList.add('hidden');
    toast('已转入后台下载，顶部更新条可以看到进度');
    return;
  }
  $('updateModal').classList.add('hidden');
}

function fillUpdateModal(info) {
  const latest = (info && info.latest) || {};
  $('umLocal').textContent = 'v' + ((info && info.local && info.local.version) || updState.localVersion || '');
  $('umLatest').textContent = latest.version ? 'v' + latest.version : '—';
  const ul = $('umNotes');
  ul.innerHTML = '';
  const notes = latest.notes && latest.notes.length ? latest.notes : ['本次更新包含功能优化与问题修复。'];
  notes.forEach(t => {
    const li = document.createElement('li');
    li.textContent = t;
    ul.appendChild(li);
  });
  $('umNotesWrap').classList.remove('hidden');
  $('umProgressWrap').classList.add('hidden');
  setUpdateProgress(0, '');
  $('umStart').disabled = !(info && info.hasUpdate);
  $('umStart').textContent = '立即更新';
  $('umPage').disabled = !(latest.page || (info && info.page));
  const sizeText = latest.size ? `（${fmtBytes(latest.size)}，下载完成后自动开始安装）` : '';
  $('umSub').textContent = info && info.hasUpdate
    ? '发现新版本，更新不影响本地数据' + sizeText
    : '当前已是最新版本';
}

async function checkUpdate(opts) {
  opts = opts || {};
  if (updState.checking) return;
  updState.checking = true;
  const btn = $('versionText');
  if (btn) btn.disabled = true;

  if (opts.showModal) {
    openUpdateModal();
    $('umTitle').textContent = '检查更新';
    $('umSub').textContent = '正在连接更新服务器…';
    $('umNotesWrap').classList.add('hidden');
    $('umProgressWrap').classList.add('hidden');
    $('umStart').disabled = true;
  }

  let r = null;
  try { r = await appApi.updateCheck(); } catch (e) { r = { ok: false, error: e.message || String(e) }; }
  updState.checking = false;
  if (btn) btn.disabled = false;

  if (!r || !r.ok) {
    if (opts.silent) return;
    if (r && r.configured === false) {
      $('updateModal').classList.add('hidden');
      toast('当前版本未启用在线更新');
      return;
    }
    if (opts.showModal) {
      openUpdateModal();
      $('umTitle').textContent = '检查更新';
      $('umSub').textContent = '检查失败：' + ((r && r.error) || '网络异常');
      $('umNotesWrap').classList.add('hidden');
      $('umStart').disabled = true;
    }
    if (!opts.silent) toast('检查更新失败：' + ((r && r.error) || '网络异常'), true);
    return;
  }

  updState.info = r;
  renderUpdateBanner(r);

  if (opts.showModal) {
    openUpdateModal();
    $('umTitle').textContent = r.hasUpdate ? '发现新版本' : '已是最新版本';
    fillUpdateModal(r);
    $('umProgressWrap').classList.add('hidden');
  } else if (r.hasUpdate && !opts.silent) {
    openUpdateModal();
    $('umTitle').textContent = '发现新版本';
    fillUpdateModal(r);
  } else if (!r.hasUpdate && !opts.silent) {
    toast('当前已是最新版本 v' + ((r.local && r.local.version) || ''));
  }
}

/** 把一条进度对象画到界面（事件推送和轮询快照共用同一套渲染） */
function applyProgress(p) {
  if (!p) return;
  updState.phase = p.phase || '';
  if (p.phase === 'download' && p.total && p.received != null) {
    const now = Date.now();
    if (!updState.lastAt) {
      updState.lastAt = now; updState.lastBytes = p.received;
    } else if (now - updState.lastAt >= 400) {
      const inst = (p.received - updState.lastBytes) / ((now - updState.lastAt) / 1000);
      updState.speed = updState.speed ? updState.speed * 0.55 + inst * 0.45 : inst;
      updState.lastAt = now; updState.lastBytes = p.received;
    }
  }
  const bits = [];
  if (p.phase === 'download' && p.total) {
    bits.push(`${fmtBytes(p.received)} / ${fmtBytes(p.total)}`);
    const sp = fmtSpeed(updState.speed);
    if (sp) bits.push(sp);
    if (updState.speed > 0) {
      const eta = fmtEta((p.total - p.received) / updState.speed);
      if (eta) bits.push('剩余 ' + eta);
    }
  }
  if (p.phase === 'download' && $('umSub') && /正在连接/.test($('umSub').textContent)) {
    $('umSub').textContent = '正在下载安装包，完成后会自动安装，请保持网络连接';
  }
  setUpdateProgress(p.percent, p.label, bits.join('  ·  '));
  if (updState.downloading && $('ubSub')) {
    $('ubSub').textContent = `${p.label || '正在下载'}  ${Math.round(Number(p.percent) || 0)}%`;
  }
}

async function startUpdate() {
  if (updState.downloading) return;
  const info = updState.info;
  if (!info || !info.hasUpdate) { toast('当前没有可用的更新', true); return; }
  updState.downloading = true;
  updState.speed = 0; updState.lastAt = 0; updState.lastBytes = 0; updState.error = '';
  openUpdateModal();
  $('umTitle').textContent = '正在更新';
  $('umSub').textContent = '正在连接更新服务器…';
  $('umNotesWrap').classList.add('hidden');
  $('umProgressWrap').classList.remove('hidden');
  $('umStart').disabled = true;
  $('umStart').textContent = '下载中…';
  $('umCancel').disabled = true;
  $('ubNow').textContent = '查看进度';
  setUpdateProgress(0, '正在连接更新服务器…', '');

  // 事件推送 + 300ms 轮询双保险：任何一个通道丢了，进度条都不会卡着不动
  let lastPct = -1;
  const poll = setInterval(async () => {
    if (!updState.downloading) return;
    try {
      const s = await appApi.updateProgressSnapshot();
      const p = s && s.ok && s.progress;
      if (p && p.percent !== lastPct) { lastPct = p.percent; applyProgress(p); }
    } catch (_) {}
  }, 300);

  let r = null;
  try { r = await appApi.updateDownload(); } catch (e) { r = { ok: false, error: e.message || String(e) }; }
  clearInterval(poll);

  if (!r || !r.ok) {
    updState.downloading = false;
    updState.error = (r && r.error) || '下载失败';
    $('umCancel').disabled = false;
    $('umStart').disabled = false;
    $('umStart').textContent = '重试';
    $('umTitle').textContent = '更新失败';
    $('umSub').textContent = '可以重试，或直接在发布页手动下载安装包';
    $('umProgressWrap').classList.remove('hidden');
    setUpdateProgress(updState.percent, '下载失败', updState.error);
    $('ubNow').textContent = '重试更新';
    toast(updState.error, true);
    return;
  }

  $('umTitle').textContent = '安装新版本';
  setUpdateProgress(100, '校验通过，正在启动安装程序…', '');
  $('umSub').textContent = '软件将自动关闭并安装新版本，安装完成后会自动打开';
  $('umStart').disabled = true;
  $('umStart').textContent = '安装中…';
  const ir = await appApi.updateInstall(r.path);
  if (!ir || !ir.ok) {
    updState.downloading = false;
    $('umCancel').disabled = false;
    $('umStart').disabled = false;
    $('umStart').textContent = '重新安装';
    $('umTitle').textContent = '安装未启动';
    $('umSub').textContent = '安装包已下载完成，可以点「打开发布页」手动下载安装';
    setUpdateProgress(100, '无法启动安装程序', (ir && ir.error) || '');
    toast((ir && ir.error) || '无法启动安装程序', true);
  }
}

if (window.appApi) {
  appApi.onUpdateAvailable(info => { updState.info = info; renderUpdateBanner(info); });
  appApi.onUpdateProgress(p => applyProgress(p));
  appApi.updateConfig().then(r => {
    if (r && r.ok) { updState.config = r.config; updState.localVersion = r.version || ''; }
  }).catch(() => {});
}

$('versionText').addEventListener('click', () => checkUpdate({ showModal: true }));
$('ubNow').addEventListener('click', () => {
  if (updState.downloading) { openUpdateModal(); return; }   // 下载中：只把窗口叫回来，别重置进度
  openUpdateModal();
  fillUpdateModal(updState.info);
  $('umTitle').textContent = '发现新版本';
  startUpdate();
});
$('ubNotes').addEventListener('click', () => {
  openUpdateModal();
  if (updState.downloading) return;
  fillUpdateModal(updState.info);
  $('umTitle').textContent = '发现新版本';
});
$('ubLater').addEventListener('click', () => { $('updateBanner').classList.add('hidden'); });
$('umClose').addEventListener('click', () => closeUpdateModal());
$('umCancel').addEventListener('click', () => closeUpdateModal());
$('umStart').addEventListener('click', () => startUpdate());
$('umPage').addEventListener('click', () => {
  const url = (updState.info && (updState.info.latest.page || updState.info.page)) || (updState.config && updState.config.page);
  if (url) appApi.openExternal(url); else toast('暂无发布页地址', true);
});
$('updateModal').addEventListener('click', e => { if (e.target === $('updateModal')) closeUpdateModal(); });
document.addEventListener('keydown', e => { if (e.key === 'Escape') closeUpdateModal(); });

/* ---------------- 初始化 ---------------- */
(async () => {
  const info = await appApi.appInfo();
  if (info && info.ok) {
    $('versionText').textContent = 'v' + info.version;
    updState.localVersion = info.version;
  }
  checkUpdate({ silent: true });
})();
