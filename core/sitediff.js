// 站点综合对比引擎
// 站点自查表（如「12月北京缺口-达达」）↔ 云文档（如「DD站点信息表」）按
// 名称 / 位置 / 单价 / 补贴合计 / 政策 五项做语义对比，每站一行给结论。
//
// 兼容两类真实表格：
//   A 站点自查表：表头常有 区域|门店名称|单价政策|补贴后综合单价|履约补贴|车电|站点地址
//   B 云文档：多 sheet（京/津/深圳…），表头 品牌|站长|指引|地址|薪资|政策|住宿|保险，
//     且**没有独立站名列**，站名藏在「地址」列首行（形如 `海淀：五彩城8号仓`）。
const ExcelJS = require('exceljs');
const { loadWorkbook } = require('./excelload');
const { stripCityNoise, parseCityLabel, cityFromFileName } = require('./citydict');
const path = require('path');

/* ---------------- 基础文本处理 ---------------- */
function cellText(cell) {
  if (!cell) return '';
  const v = cell.value;
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'object') {
    if (Array.isArray(v)) return v.map(x => (x && x.text) || '').join('');
    if (v.text !== undefined) return String(v.text);
    if (v.richText) return v.richText.map(x => x.text).join('');
    if (v.result !== undefined) return String(v.result);
    if (v.formula) return '';
    return '';
  }
  return String(v);
}

function normText(s) {
  let t = String(s == null ? '' : s);
  t = t.replace(/[\uFF01-\uFF5E]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
  t = t.replace(/\u3000/g, ' ');
  t = t.replace(/[：:，,。.、；;！!？?“”"'‘’（）()【】\[\]<>《》\/\\|~—\-_+*]/g, '');
  t = t.replace(/\s+/g, '');
  return t.toLowerCase();
}

function readCell(ws, r, c) {
  const cell = ws.getRow(r).getCell(c);
  try {
    if (cell && cell.isMerged && cell.master && cell.master !== cell) return cellText(cell.master);
  } catch (_) { /* 忽略 */ }
  return cellText(cell);
}

/* ---------------- 表头识别 ---------------- */
// 一个列索引只能分配给一个语义字段，先特殊后通用
const COL_RULES = [
  { key: 'gap', re: [/缺口/, /需求/] },
  { key: 'priceAfter', re: [/补贴后/] },
  { key: 'unit', re: [/单价政策/, /基础单价/, /^单价$/, /单价/, /薪资/, /价格/], exclude: [/补贴后/] },
  { key: 'carElec', re: [/车电/] },
  { key: 'perf', re: [/履约/, /准时/] },
  { key: 'weight', re: [/重量/] },
  { key: 'dist', re: [/距离/] },
  { key: 'keep', re: [/留存/] },
  { key: 'full', re: [/全勤/] },
  { key: 'dorm', re: [/住宿/, /宿舍/] },
  { key: 'ins', re: [/保险/] },
  { key: 'other', re: [/其他奖励/, /其他/] },
  { key: 'policy', re: [/^政策$/, /政策/, /激励/] },
  { key: 'name', re: [/门店名称/, /站点名称/, /站名/, /门店/, /站点名/, /^名称$/, /^站点$/] },
  { key: 'area', re: [/^区域$/, /区域/, /城市/] },
  { key: 'address', re: [/站点地址/, /门店地址/, /详细地址/, /^地址$/, /地址/, /位置/, /地点/] },
  // 云文档与站点表的站长列都叫「站长」，里面是「姓名+手机号」（可能一行多个）
  { key: 'contact', re: [/站长/, /联系人/, /负责人/, /店长/, /^姓名$/] },
  { key: 'phone', re: [/手机/, /电话/, /联系方式/] }
];

function headerLooksLikeHeader(vals) {
  const joined = vals.filter(Boolean).join('|');
  if (!joined) return false;
  const hasAddr = /地址|位置|地点|详细地址/.test(joined);
  const hasPrice = /单价|薪资|价格|车电|补贴|政策|提成/.test(joined);
  // 泛化的「名称」不算站点名：薪资明细表里它写的是项目名（基础单价/处罚项）
  const hasName = /站点|门店|站名/.test(joined);
  if (hasAddr && hasPrice) return true;
  // 有些自查表只有「站点名称 / 门店名称」，不写地址：站名足以配对，地址空缺不影响比对
  if (!hasAddr && hasName && hasPrice) return true;
  return false;
}

/**
 * 读一行表头 + 可能的第二行表头（缺口表前两行都是表头，第二行更完整）
 */
function readHeader(ws, rowIdx) {
  const grab = r => {
    const vals = [];
    ws.getRow(r).eachCell({ includeEmpty: true }, (c, i) => { vals[i - 1] = cellText(c).trim(); });
    return vals;
  };
  const first = grab(rowIdx);
  // 下一行是否也是表头：至少 3 个单元格与方法字段名重合
  const nextRaw = rowIdx + 1 <= ws.rowCount ? grab(rowIdx + 1) : [];
  let nextHits = 0;
  for (const v of nextRaw) {
    if (!v || v.length > 12) continue;
    if (COL_RULES.some(r => r.re.some(p => p.test(v)))) nextHits++;
  }
  const merged = nextHits >= 3 ? nextRaw : [];
  const width = Math.max(first.length, merged.length);
  const header = [];
  for (let i = 0; i < width; i++) header[i] = (merged[i] || first[i] || '').trim();
  return { header, dataStart: merged.length ? rowIdx + 2 : rowIdx + 1 };
}

function mapColumns(header) {
  const used = new Set();
  const map = {};
  for (const rule of COL_RULES) {
    if (map[rule.key] !== undefined) continue;
    for (let i = 0; i < header.length; i++) {
      if (used.has(i)) continue;
      const h = header[i];
      if (!h) continue;
      if (rule.exclude && rule.exclude.some(p => p.test(h))) continue;
      if (rule.re.some(p => p.test(h))) { map[rule.key] = i; used.add(i); break; }
    }
  }
  return map;
}

/* ---------------- 地址单元格拆分 ---------------- */
// 云文档地址形如：「海淀：五彩城8号仓\n清河中街68号清河万象汇东区B1」
// 站点表地址形如：「莲花池西里26号院1号楼」（无区域前缀）
function parseAddrCell(raw) {
  const lines = String(raw || '').split(/[\n\r]+/).map(s => s.trim()).filter(Boolean);
  const first = lines[0] || '';
  const m = first.match(/^([\u4e00-\u9fa5]{2,4})\s*[：:]\s*(.+)$/);
  if (m) {
    return {
      area: m[1],
      label: m[2].trim(),
      detail: (lines[1] || m[2]).trim()
    };
  }
  return { area: '', label: first, detail: (lines[1] || first).trim() };
}

/* ---------------- 通用工作簿解析 ---------------- */
function findHeaderRow(ws, maxRows) {
  for (let r = 1; r <= Math.min(maxRows || 8, ws.rowCount); r++) {
    const v = [];
    ws.getRow(r).eachCell({ includeEmpty: true }, (c, i) => { if (i <= 60) v[i - 1] = cellText(c).trim(); });
    if (headerLooksLikeHeader(v)) return r - 1;
  }
  return -1;
}

function parseWorkbookSheets(wb) {
  const out = [];
  for (const ws of wb.worksheets) {
    const name = String(ws.name || '').trim();
    if (/^(wpsreserved|cellimg)/i.test(name)) continue;
    if (ws.rowCount < 2) continue;
    // 前 8 行找表头
    let headerRow = -1;
    let vals = [];
    for (let r = 1; r <= Math.min(20, ws.rowCount); r++) {
      const v = [];
      ws.getRow(r).eachCell({ includeEmpty: true }, (c, i) => { if (i <= 60) v[i - 1] = cellText(c).trim(); });
      if (headerLooksLikeHeader(v)) { headerRow = r; vals = v; break; }
    }
    if (headerRow < 0) continue;   // 首页/奖励等无表头的 sheet 自动跳过

    const { header, dataStart } = readHeader(ws, headerRow);
    const map = mapColumns(header);
    // 没有地址列时，只要有站名列也能比对（配对是按站名算的，地址只用于展示）
    if (map.address === undefined && map.name === undefined) continue;

    // 表头没写名字、但整列写着「首月免车电/七天保底」这类说明的列，
    // 之前整列被丢掉，导致通用政策读不出来 → 收进 extra 一起做文本扫描
    const usedIdx = new Set(Object.values(map));
    const extraCols = [];
    for (let ci = 0; ci < header.length; ci++) {
      if (usedIdx.has(ci)) continue;
      const hdr = String(header[ci] || '').trim();
      if (hdr.length > 12) continue;
      let filled = 0;
      for (let r = dataStart; r <= Math.min(ws.rowCount, dataStart + 400); r++) {
        if (readCell(ws, r, ci + 1).trim()) { filled++; if (filled >= 3) break; }
      }
      if (filled >= 3) extraCols.push({ idx: ci, header: hdr });
    }

    let n = 0;
    let lastAddr = '';       // 地址列纵向合并时，后续行读到的是空值，沿用上一行
    let lastArea = '';
    for (let r = dataStart; r <= ws.rowCount; r++) {
      const get = k => (map[k] !== undefined ? readCell(ws, r, map[k] + 1).trim() : '');
      const addrCell = get('address');
      const nameCol = get('name');
      const unitText = get('unit');
      const priceAfter = get('priceAfter');
      const policy = get('policy');
      if (!addrCell && !nameCol && !unitText) continue;
      if (addrCell) lastAddr = addrCell;
      const rawAddr = addrCell || lastAddr;
      // 第一列常写「九江」「南昌\n胡超」这类城市/区域标记，不是站名，
      // 但云文档里确实靠它区分城市，留作别名参与配对
      const aliasCell = readCell(ws, r, 1).trim().split(/[\n\r]+/)[0].trim();
      const alias = aliasCell && aliasCell.length <= 10 && /[\u4e00-\u9fa5]/.test(aliasCell) ? aliasCell : '';

      const parsed = parseAddrCell(rawAddr);
      let name = nameCol;
      let area = get('area');
      if (area) lastArea = area; else area = lastArea;   // 区域列也常是合并单元格
      // 站名回退顺序：名称列 → 地址首行冒号后的标签 → 地址首行
      if (!name) name = parsed.label;
      if (!area) area = parsed.area;
      name = name.replace(/\s+/g, ' ').trim();
      if (!name || name.length > 40) {
        if (!rawAddr && !unitText) continue;
      }
      // 没有站名列、地址也没解析出中文名（只剩「3.5」这种数字）→ 不是站点行
      if (!nameCol && !/[\u4e00-\u9fa5]/.test(name)) continue;

      // 无表头列里的说明文字（很多站的「首月免车电」「七天保底」就写在这儿）
      const extra = extraCols
        .map(c => readCell(ws, r, c.idx + 1).trim())
        .filter(t => t && !/^=/.test(t))
        .join(' ｜ ');

      out.push({
        sheet: ws.name,
        row: r,
        headerRow,
        header,
        cols: Object.assign({}, map),
        area: area || '',
        alias,
        name,
        address: parsed.detail || rawAddr || name,
        addressRaw: rawAddr,
        unitText,
        priceAfter,
        policy,
        extra,
        dorm: get('dorm'),
        ins: get('ins'),
        perf: get('perf'),
        weight: get('weight'),
        dist: get('dist'),
        keep: get('keep'),
        full: get('full'),
        carElec: get('carElec'),
        other: get('other'),
        gap: get('gap'),
        contact: get('contact'),
        phone: get('phone')
      });
      n++;
    }
    if (n) out.push({ __sheetDone: ws.name, count: n });
  }
  const realSites = out.filter(x => !x.__sheetDone);
  if (realSites.length === 1 && wb.worksheets.length > 1) {
    const site = realSites[0];
    const used = new Set([site.sheet]);
    for (const ws of wb.worksheets) {
      if (used.has(ws.name) || AUX_SHEET.test(ws.name)) continue;
      const { parts, text } = sheetBlob(ws);
      if (!text) continue;
      site.policy = [site.policy, text].filter(Boolean).join(' ｜ ');
      site.extra = [site.extra, parts.join(' ')].filter(Boolean).join(' ｜ ');
      // 地址 / 联系人表：按表头找列，取第一行数据
      const headerRow = findHeaderRow(ws, 8);
      if (headerRow >= 0) {
        const hRow = ws.getRow(headerRow + 1), dRow = ws.getRow(headerRow + 2);
        const h = [];
        hRow.eachCell({ includeEmpty: false }, (c, i) => h[i - 1] = normText(cellText(c)));
        const addrIdx = h.findIndex(x => /地址|位置/.test(x || ''));
        const nameIdx = h.findIndex(x => /负责人|站长|站点联系人|联系人/.test(x || ''));
        const phoneIdx = h.findIndex(x => /手机号|联系方式|电话/.test(x || ''));
        if (addrIdx >= 0 && !site.address) {
          const v = normText(cellText(dRow.getCell(addrIdx + 1)));
          if (v) { site.address = v; site.addressRaw = v; }
        }
        if (nameIdx >= 0 && !site.contact) site.contact = normText(cellText(dRow.getCell(nameIdx + 1)));
        if (phoneIdx >= 0 && !site.phone) site.phone = normText(cellText(dRow.getCell(phoneIdx + 1)));
      }
      // 单价片段：从整段文字里重新抽带「元/单」和档位边界的部分
      const priceBits = [];
      for (const p of parts) {
        const m = p.match(/(?:\d+(?:[-–—−－~～至到]\d+)?\s*单(?:部分|以上|以下|以上部分)?\s*)?\d+(?:\.\d+)?\s*元\s*\/\s*单/g);
        if (m) priceBits.push(...m);
        // 「单价：0-1000单  3.5元 / 1001-1500单  4元」这种写法把「元/单」省了
        const re = /(\d{1,5}(?:[-–—−]\d{1,5})?\s*单(?:以上)?)\s+(\d+(?:\.\d+)?)\s*元/g;
        let mm;
        while ((mm = re.exec(p))) priceBits.push(`${mm[1]}部分 ${mm[2]}元/单`);
      }
      // 原表「价格」列常写「2000有效出勤15天，每天25单」这种招聘口径，
      // 不是单价档位，别跟真正的「元/单」片段混在一起
      const baseBits = String(site.unitText || '').split('、').map(x => x.trim()).filter(x => /元\s*\/\s*单/.test(x));
      if (priceBits.length) site.unitText = [...baseBits, ...new Set(priceBits)].filter(Boolean).join('、');
    }
  }
  return out.filter(x => !x.__sheetDone);
}

/* ---------------- 一个 sheet = 一个站点的表 ----------------
   有些「薪资体系自查表」不写地址列，也没有表头行：
   每个 sheet 的标签就是站点名（如「金鹏路 荷风路 飞燕路」「福州路」），
   表内是「说明 / 构成 / 结算价格 / 备注」这种纵向明细。
   这类表没有地址可核，就只比对表里真正写了的项目（单价 / 补贴 / 政策）。 */
const AUX_SHEET = /^(首页|说明|奖励|福利|前期筹备|装备|扣罚|目录|汇总|总计|位置[，,]?\s*信息|站点信息|sheet\d*|wpsreserved|cellimg)/i;
const GENERIC_SHEET = /^(薪资方案|薪资标准|方案|标准|sheet\d+)$/i;

function sheetBlob(ws) {
  const parts = [];
  for (let r = 1; r <= Math.min(ws.rowCount, 300); r++) {
    const cells = [];
    ws.getRow(r).eachCell({ includeEmpty: false }, (c, i) => {
      if (i > 20) return;
      const t = String(cellText(c) || '').trim();
      if (t && !/^=/.test(t)) cells.push(t);
    });
    // 一行的「项目名 + 金额」必须留在同一段，拆开就抽不出补贴金额了
    if (cells.length) parts.push(cells.join(' '));
  }
  // 同一句备注常在每个 sheet 里重复好几遍，去重后再给下游读，避免夸大金额
  const unique = [...new Set(parts)];
  return { parts: unique, text: unique.join(' ｜ ') };
}

// sheet 名常写成「九江薪资方案」「南昌福州路薪资方案」：
// 去掉方案后缀与文件名里的城市前缀，留下真正的站点名（九江、福州路）
function cleanSheetSiteName(raw, city) {
  let n = String(raw || '').trim().replace(/(薪资方案|薪资标准|薪资体系|方案|标准)$/, '').trim();
  if (city && n.startsWith(city) && n.length > city.length) n = n.slice(city.length).trim();
  return n || String(raw || '').trim();
}

function parseSheetsAsSites(wb, file) {
  const city = cityFromFileName(file);
  const out = [];
  for (const ws of wb.worksheets) {
    const name = String(ws.name || '').trim();
    if (!name || AUX_SHEET.test(name) || ws.rowCount < 2) continue;
    const { parts, text: blob } = sheetBlob(ws);
    if (!blob) continue;
    // 单价单独抽出来：整段文字里混着「重量补贴」等词会让单价解析器在半路截断，
    // 只保留「…单部分X元/单」这类片段，阶梯边界和单价都在
    const priceBits = [];
    for (const p of parts) {
      const m = p.match(/(?:\d+(?:[-–—−－~～至到]\d+)?\s*单(?:以上部分|以下部分|部分|以上|以下)?\s*)?\d+(?:\.\d+)?\s*元\s*\/\s*单/g);
      if (m) priceBits.push(...m);
    }
    // sheet 名可能一次写好几个站点，如「金鹏路 荷风路 飞燕路」；
    // 每一段都是地名时拆成多个站点，共用这张表的薪资明细
    const rawName = GENERIC_SHEET.test(name) ? city : name;
    const cleaned = cleanSheetSiteName(rawName, city);
    const tokens = cleaned.split(/\s+|[、,，\/]+/).map(t => cleanSheetSiteName(t, city)).filter(Boolean);
    // 顿号/逗号明确分隔时，即使没写「路」也按多个站点拆（如「荷风、飞燕、金鹏」）
    const explicitSep = /[、,，\/]/.test(cleaned);
    const several = tokens.length > 1 && (explicitSep
      ? tokens.every(t => /^[\u4e00-\u9fa5]{2,6}$/.test(t))
      : tokens.every(t => /路|街|巷|站|仓|店|区|号|中心|市场/.test(t)));
    const siteNames = several ? tokens : [cleaned];
    for (const siteName of siteNames) {
      out.push({
        sheet: name, row: 1, headerRow: 1, header: [], cols: {},
        area: '', alias: '', name: siteName,
        address: '', addressRaw: '',
        unitText: priceBits.length ? [...new Set(priceBits)].join('、') : '', priceAfter: '', policy: blob, extra: '',
        dorm: '', ins: '', perf: '', weight: '', dist: '', keep: '', full: '',
        carElec: '', other: '', gap: '', contact: '', phone: '',
        __sheetMode: true
      });
    }
  }
  // 一个站点拆在多个 sheet 里（如「12月」价格 +「联系地址」+「骑手政策」）：
  // 只认了带表头的那张表会漏掉单价/首月/地址，把其余 sheet 的文字并到这唯一的站点上
  return out;
}

// 只在「确实像站点表」时启用上面的兜底：普通薪资表 / 成本表不会被误当站点
function looksLikeSheetSiteTable(wb, file) {
  const base = path.basename(String(file || ''), path.extname(String(file || '')));
  if (/站点|薪资体系|薪资标准/.test(base)) return true;
  return wb.worksheets.some(w => {
    const n = String(w.name || '').trim();
    if (!n || AUX_SHEET.test(n)) return false;
    // 「账号」里的「号」不是站点；财务 / 人事类 sheet 一律不按站点处理
    if (/^(成本|达标|账号|社保|考勤|工资|入职|招聘|周报|月报|统计)/i.test(n)) return false;
    // 一个 sheet 名用顿号/逗号列了好几个站（「国宾，津塘，国泰…」）
    if (/[、,，]/.test(n)) {
      const names = n.split(/[、,，]/).map(x => x.trim()).filter(Boolean);
      if (names.length >= 2 && names.every(x => /^[\u4e00-\u9fa5]{2,6}$/.test(x))) return true;
    }
    return /路|街|巷|仓|站|店|区|广场|中心|超市|市场|门店/.test(n);
  });
}

// 城市级政策表：开头写「执行城市：太原全部站点」，整张表是这一个城市的通用薪资方案，
// 表里一行行是「名称 / 类别 / 计算 / 单量 / 单价」，不能当成一间间站点
function readCityPolicy(wb) {
  let city = '';
  let hitSheet = null;
  for (const ws of wb.worksheets) {
    for (let r = 1; r <= Math.min(8, ws.rowCount); r++) {
      ws.getRow(r).eachCell({ includeEmpty: false }, (c) => {
        const t = String(cellText(c) || '');
        const m = t.match(/(?:执行城市|适用城市|城市)[：:]\s*(.+)$/);
        if (m && !city) {
          // 看冒号后的完整内容，交给统一城市词典校验：
          // 「太原」「太原市全部站点」是城市级；「重庆-小象超市」「北京大悦城」不是
          const parsedCity = parseCityLabel(m[1]);
          if (!parsedCity) return;
          city = parsedCity;
          hitSheet = ws;
        }
      });
    }
    if (city) break;
  }
  if (!city || !hitSheet) return null;
  const { parts, text } = sheetBlob(hitSheet);
  const priceBits = [];
  for (const p of parts) {
    const m = p.match(/(?:\d+(?:[-–—−－~～至到]\d+)?\s*单(?:部分|以上|以下|以上部分)?\s*)?\d+(?:\.\d+)?\s*元\s*\/\s*单/g);
    if (m) priceBits.push(...m);
  }
  return [{
    sheet: hitSheet.name, row: 1, headerRow: 1, header: [], cols: {},
    area: city, alias: city, name: city, address: '', addressRaw: '',
    unitText: priceBits.length ? [...new Set(priceBits)].join('、') : '',
    priceAfter: '', policy: text, extra: '',
    dorm: '', ins: '', perf: '', weight: '', dist: '', keep: '', full: '',
    carElec: '', other: '', gap: '', contact: '', phone: '',
    __cityPolicy: true
  }];
}

async function readSites(file) {
  const wb = await loadWorkbook(file);
  const citySite = readCityPolicy(wb);
  if (citySite) return citySite;
  const normal = parseWorkbookSheets(wb);
  if (normal.length) return normal;
  if (looksLikeSheetSiteTable(wb, file)) {
    const bySheet = parseSheetsAsSites(wb, file);
    if (bySheet.length) return bySheet;
  }
  return normal;
}

/* ---------------- 单价抽取 ---------------- */
// 薪资单元格往往是「单价 + 一堆补贴」混写，必须先切出「单价段」，
// 否则会把「39kg+按6元/单」「7km+按2元/单」这类补贴当成单价档位。
const SUBSIDY_BOUNDARY = /(履约补贴|准时激励|准时补贴|重量补贴|重物补贴|距离补贴|远距离补贴|留存奖励|留存补贴|全勤奖|全勤奖励|满勤奖|满勤奖励|保底|车电|住宿|保险|押金|福利待遇|福利|要求|月度固定|平台信息费|装备|补贴)/;

function unitSegment(text) {
  const t = String(text || '');
  const m = t.match(SUBSIDY_BOUNDARY);
  if (m && m.index > 0) {
    const seg = t.slice(0, m.index);
    if (/\d/.test(seg)) return seg;
  }
  return t;
}

// 支持：4.4 / 3.8元/单 / 单价:4.15 / 单价4.6/单 / 基础单价：4.6元/单 /
//       0-400单6、401-1200单7、1200单以上8 / 前400单6元，1201单8元 /
//       0-1200单区间内：4.50元/单
function extractUnitPrices(text) {
  const t = unitSegment(text);
  const out = [];
  const push = v => {
    const n = Number(v);
    if (Number.isFinite(n) && n > 0.5 && n < 30) out.push(n);
  };
  let re = /([+＋]?)\s*(\d+(?:\.\d+)?)\s*元\s*\/?\s*单/g, m;
  while ((m = re.exec(t))) {
    // 「基础单价+0.6元/单」是往上加的档位，不是基础单价
    if (m[1]) continue;
    push(m[2]);
  }

  re = /(?:基础)?单价[^0-9+＋]{0,4}?(\d+(?:\.\d+)?)/g;
  while ((m = re.exec(t))) push(m[1]);

  // 阶梯档位：「…400单6元」「…1200单以上8」「…单区间内：4.50」
  re = /(\d+)\s*单\s*(?:以上)?\s*(?:区间内)?\s*[:：]?\s*(\d+(?:\.\d+)?)\s*(?:元|、|，|,|；|;|\s|$)/g;
  while ((m = re.exec(t))) push(m[2]);

  const plain = String(text || '').trim();
  if (/^\d+(?:\.\d+)?$/.test(plain)) push(plain);

  return [...new Set(out)].sort((a, b) => a - b);
}

// 首月单价：桌面薪资表写「新人首月按照4元/单结算」，云文档写「首月4.3」，
// 两种写法都要抽出来，否则首月差 0.3 元会完全漏掉
function extractFirstMonth(text) {
  const t = String(text || '').replace(/\s+/g, ' ');
  let m = t.match(/新人首月(?:按照)?\s*(\d+(?:\.\d+)?)\s*元\s*\/?\s*单/);
  if (!m) m = t.match(/首月(?:按照)?\s*(\d+(?:\.\d+)?)\s*元\s*\/?\s*单/);
  if (!m) m = t.match(/首月\s*(\d+(?:\.\d+)?)(?!\s*元)/);
  if (!m) m = t.match(/首月[^0-9]{0,6}(\d+(?:\.\d+)?)/);
  return m ? Number(m[1]) : null;
}

/* ---------------- 单价阶梯抽取 ----------------
   单价不只是「一个数」，多数站点是「到多少单给多少钱」的阶梯。
   两张表单价数字一样但阶梯边界不同（0-500 单 vs 0-400 单），
   骑手跑同样的单量拿到的钱是不一样的，必须单独比。
   支持写法：
     0-400单6、401-1200单7、1200单以上8
     500单以内6.2元，500单以上7元
     1000单以下3.9元/单，1001-2000单4.4元/单，2901以上5.9元/单
     0-900单6.5元 / 900单通提7元/单
     前400单6元，1201单8元
     1001-16005元/单   ←「1600 单 5 元」粘成一串，需要拆
*/
const TIER_RULES = [
  { re: /前\s*(\d{1,5})\s*单/g, kind: 'upto' },
  // 0-400单 / 1001–1500 单 / 1401-1800以上单（写法不规范也认）
  { re: /(\d{1,5})\s*[-–—−－~～至到]\s*(\d{1,5}(?:\.\d+)?)\s*单?\s*(?:以上|以下|以内)?\s*单?/g, kind: 'range' },
  { re: /(\d{1,5})\s*单?\s*(?:以内|以下|之内)\s*单?/g, kind: 'upto' },
  { re: /(\d{1,5})\s*单?\s*(?:及以上|以上)\s*单?/g, kind: 'from' },
  { re: /(?:超过|超出)\s*(\d{1,5})\s*单/g, kind: 'from' },
  { re: /(\d{1,5})\s*单\s*通提/g, kind: 'from' },
  { re: /(\d{2,5})\s*单/g, kind: 'bare' }
];

// 紧跟在档位边界后的价格（只认 0.5~30 元，避免把「冲单奖 1500 单」的 1500 当单价）
// 允许中间夹「，区间内：」「以上部分」这类连接词，真实表格里写法很随意
function priceAt(t, from) {
  const tail = t.slice(from, from + 26);
  const m = tail.match(
    /^\s*(?:[，,、：:/]\s*)?(?:区间内|区间|范围内|部分|之间|档|的)?\s*(?:[，,、：:]\s*)?(\d+(?:\.\d+)?)\s*(?:元|块)?/
  );
  if (!m) return null;
  const v = Number(m[1]);
  if (!Number.isFinite(v) || v <= 0.5 || v >= 30) return null;
  return { price: v, end: from + m[0].length };
}

// 「1001-16005元」上界与单价粘连：把尾部 1~4 位拆出来当单价
function splitGluedRange(raw) {
  for (let k = 1; k <= 4; k++) {
    const right = raw.slice(raw.length - k);
    const left = raw.slice(0, raw.length - k).replace(/\.$/, '');
    if (!/^\d+(?:\.\d)?$/.test(right)) continue;
    const L = Number(left), R = Number(right);
    if (!Number.isFinite(L) || !Number.isFinite(R)) continue;
    if (L >= 100 && L % 100 === 0 && R > 0.5 && R < 30) return { hi: L, price: R };
  }
  return null;
}

function extractPriceTiers(text) {
  const t = unitSegment(text);
  if (!t) return [];
  const tiers = [];
  let i = 0, guard = 0;
  while (i < t.length && guard++ < 40) {
    // 同一位置上多条规则都能命中时，取最长的那条（「1000单以下」优先于裸「1000单」）
    let best = null;
    for (const rule of TIER_RULES) {
      rule.re.lastIndex = i;
      const m = rule.re.exec(t);
      if (!m) continue;
      const idx = m.index, len = m[0].length;
      if (!best || idx < best.idx || (idx === best.idx && len > best.len)) {
        best = { idx, len, m, kind: rule.kind };
      }
    }
    if (!best) break;
    const end = best.idx + best.len;

    let lo = null, hi = null;
    if (best.kind === 'upto') { lo = 1; hi = Number(best.m[1]); }
    else if (best.kind === 'range') { lo = Number(best.m[1]); hi = Number(best.m[2]); }
    else if (best.kind === 'from') {
      // 「以上/通提」的起点看上一档结尾：上一档到 1200 就说「1200单以上」＝1201 起；
      // 上一档到 2900 却说「2901以上」＝2901 起。两种写法都要对得上。
      const n = Number(best.m[1]);
      const prev = tiers.length ? tiers[tiers.length - 1].hi : null;
      lo = (prev !== null && prev === n) ? n + 1 : n;
      hi = null;
    }
    else { lo = Number(best.m[1]); hi = null; }                                  // 裸「1201单8元」= 1201 起

    let p = priceAt(t, end);
    if (!p && best.kind === 'range') {
      const fix = splitGluedRange(best.m[2]);
      if (fix) { hi = fix.hi; p = { price: fix.price, end }; }
    }
    if (!p) { i = end; continue; }          // 没有配套单价的「档位」是噪声

    lo = lo <= 0 ? 1 : lo;
    if (hi !== null && hi < lo) { i = Math.max(end, p.end); continue; }
    tiers.push({ lo, hi, price: p.price });
    i = Math.max(end, p.end);
  }

  // 按起点排序、同起点只留第一条
  tiers.sort((a, b) => a.lo - b.lo);
  const out = [];
  for (const x of tiers) if (!out.some(y => y.lo === x.lo)) out.push(x);
  return out;
}

function tierSig(tiers) {
  return (tiers || []).map(t => `${t.lo}-${t.hi === null ? '∞' : t.hi}@${t.price}`).join('|');
}

function tierPriceSeq(tiers) {
  return (tiers || []).map(t => t.price).join(',');
}

// 展示用：「0-400单6元，401-1200单7元，1201单以上8元」（内部 lo=1，对外按习惯写 0）
const tierLo = lo => (lo === 1 ? 0 : lo);
function tierText(tiers) {
  return (tiers || []).map(t =>
    (t.hi === null ? `${tierLo(t.lo)}单以上` : `${tierLo(t.lo)}-${t.hi}单`) + `${t.price}元`).join('，');
}

// 按单量算到手金额（全量按档位单价计，即「通提」口径）
function tierSalary(tiers, n) {
  if (!tiers || !tiers.length) return null;
  for (const t of tiers) {
    if (n >= t.lo && (t.hi === null || n <= t.hi)) return Math.round(n * t.price * 100) / 100;
  }
  return null;
}

// 边界差异摘要：「0-500单 ↔ 0-400单」
function tierBoundBrief(a, b) {
  const A = a || [], B = b || [];
  const n = Math.max(A.length, B.length);
  const bits = [];
  for (let i = 0; i < n && bits.length < 3; i++) {
    const x = A[i], y = B[i];
    const fmt = t => (t.hi === null ? `${tierLo(t.lo)}单以上` : `${tierLo(t.lo)}-${t.hi}单`);
    const fx = x ? fmt(x) : '无此档';
    const fy = y ? fmt(y) : '无此档';
    if (fx !== fy) bits.push(`${fx} ↔ ${fy}`);
  }
  return bits.join('；');
}

// 阶梯不一致时，按差异边界算一单量下的工资差，直接说明「钱差多少」
function tierWageNote(a, b, diffs) {
  const list = diffs && diffs.length ? diffs.filter(d => d.sa !== null && d.sb !== null) : [];
  if (!list.length) return '';
  // 取最接近 800 单/月 的样本，比「401 单」这种边界值更贴近真实月单量
  const sorted = list.slice().sort((x, y) => Math.abs(x.n - 800) - Math.abs(y.n - 800));
  const d = sorted[0];
  return `按 ${d.n} 单/月试算：站点表 ${d.sa} 元，云文档 ${d.sb} 元，差 ${Math.round(Math.abs(d.sa - d.sb) * 100) / 100} 元`;
}

// 阶梯取样点：标准月单量 + 各档边界前后一位，覆盖所有「换档」位置
function tierSamplePoints(a, b) {
  const pts = new Set([400, 500, 600, 800, 900, 1000, 1200, 1500, 1800, 2000]);
  for (let n = 50; n <= 3000; n += 50) pts.add(n);
  [...(a || []), ...(b || [])].forEach(t => {
    [t.lo, t.hi].forEach(v => {
      if (v === null || v === undefined) return;
      pts.add(v); pts.add(v + 1); if (v > 1) pts.add(v - 1);
    });
  });
  return [...pts].filter(n => n > 0).sort((x, y) => x - y);
}

// 真实的判定标准：同一单量下两张表算出来的钱是否一样
// shared：两边都有定义且金额不同；hole：只有一边定义了（另一张表这一档没写）
function tierPayCompare(a, b) {
  const A = a || [], B = b || [];
  const shared = [], hole = [];
  for (const n of tierSamplePoints(A, B)) {
    const sa = tierSalary(A, n), sb = tierSalary(B, n);
    if (sa === null && sb === null) continue;
    if (sa === null || sb === null) { hole.push({ n, sa, sb }); continue; }
    if (Math.abs(sa - sb) >= 0.01) shared.push({ n, sa, sb });
  }
  const oneVsMany = Math.min(A.length, B.length) === 1 && Math.max(A.length, B.length) >= 2;
  if (shared.length) {
    return { state: 'diff', reason: tierPriceSeq(A) === tierPriceSeq(B) ? 'tier' : 'price', diffs: shared };
  }
  if (hole.length && !oneVsMany) {
    return { state: 'diff', reason: 'tier', diffs: hole };
  }
  return { state: 'same', reason: '', diffs: [] };
}

/* ---------------- 补贴项抽取 ---------------- */
// 金额类取值要避开「单量」：如住宿列里写着「1200单冲单奖200」，1200 不是租金
function moneyAmount(text, min, max) {  const lo = min === undefined ? 50 : min;
  const hi = max === undefined ? 80000 : max;
  const t = String(text || '').trim();
  if (!t) return null;
  const pick = n => (Number.isFinite(n) && n >= lo && n <= hi ? n : null);
  if (/^\d+(?:\.\d+)?$/.test(t)) return pick(Number(t));
  const range = t.match(/(\d{2,6})\s*[-~～]\s*(\d{2,6})/);
  if (range) {
    const n = pick(Number(range[1]));
    if (n !== null) return n;
  }
  // 必须以数字开头且后面不跟「单」，避免「1200单冲单奖200」里回溯出 120
  const head = t.match(/^(\d{2,6})(?!\s*单)/);
  if (head) {
    const n = pick(Number(head[1]));
    if (n !== null) return n;
  }
  // 文字前缀后紧跟金额，如「宿舍 750」
  const after = t.match(/^[^\d]{1,8}?(\d{2,6})(?!\s*单)/);
  if (after) return pick(Number(after[1]));
  return null;
}

function escapeRe(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

/* 「600-800」「600~800」「600元-800元」这类是区间，不能只取第一个数：
   住宿费本来就是 600 到 800，只写 600 会把每月应扣算少一截。 */
function moneyRange(text, min, max) {
  const lo = min === undefined ? 50 : min;
  const hi = max === undefined ? 80000 : max;
  const t = String(text || '').trim();
  if (!t) return null;
  const ok = n => Number.isFinite(n) && n >= lo && n <= hi;
  const r = t.match(/(\d{2,6})\s*(?:元)?\s*[-~～至到]\s*(\d{2,6})/);
  if (r) {
    const a = Number(r[1]), b = Number(r[2]);
    if (ok(a) && ok(b) && b > a) return { min: a, max: b };
  }
  const one = moneyAmount(t, lo, hi);
  return one === null ? null : { min: one, max: one };
}

// 单项金额的显示文本：「600-800」/「600」
function amtText(item) {
  if (!item) return '';
  const a = Number(item.amount);
  const b = Number(item.amountMax);
  return (Number.isFinite(b) && b > a) ? `${a}-${b}` : String(a);
}
// 合计的显示文本：min/max 相同时只写一个数
function sumText(min, max) {
  const a = Number(min) || 0, b = Number(max) || 0;
  return b > a ? `${a}-${b}` : String(a);
}

// 括号里多是附加条件（「（28天900单）」「（首月可发放…）」），去掉以免把条件数字当金额
function stripParen(text) {
  return String(text || '').replace(/[（(][^）)]{0,80}[）)]/g, ' ');
}

function findMoney(text, keys, lo, hi) {
  const t = stripParen(text);
  if (!t) return null;
  // 长关键字优先：「全勤奖励：400」不能被「全勤奖」跨到隔壁的「留存奖励：500」
  const sorted = keys.slice().sort((a, b) => b.length - a.length);
  for (const k of sorted) {
    // 紧邻写法：全勤奖励：400 / 全勤奖300 / 留存奖励 500
    let re = new RegExp(escapeRe(k) + '[：:\\s]*?(\\d{2,6})(?!\\s*[单天])', 'g');
    let m;
    while ((m = re.exec(t))) {
      const n = Number(m[1]);
      if (n >= lo && n <= hi) return n;
    }
    // 中间夹少量文字，但不跨标点/冒号：全勤奖发放 300
    re = new RegExp(escapeRe(k) + '[^0-9，,；;。！!：:]{1,3}(\\d{2,6})(?!\\s*[单天])', 'g');
    while ((m = re.exec(t))) {
      const n = Number(m[1]);
      if (n >= lo && n <= hi) return n;
    }
    // 「全勤奖26天有效出勤：200元」：26天是门槛不是金额，跳过它再取 200
    re = new RegExp(escapeRe(k) + '(?:\\d+(?=天)|[^0-9，,；;。！!]){1,12}(\\d{2,6})(?!\\s*[单天])', 'g');
    while ((m = re.exec(t))) {
      const n = Number(m[1]);
      if (n >= lo && n <= hi) return n;
    }
    const re2 = new RegExp('(\\d{2,6})(?!\\s*[单天])\\s*(?:元\\s*)?' + escapeRe(k));
    const m2 = t.match(re2);
    if (m2) {
      const n = Number(m2[1]);
      if (n >= lo && n <= hi) return n;
    }
  }
  return null;
}

// 每单浮动补贴：优先取「+0.2元」这种加法写法，避免把「10kg」「3公里」当金额
/* ---------------- 重量/距离补贴规则抽取 ----------------
   「多少公里多少钱、多重加多少钱」是骑手工资的另一个大头，只记一个数字说明不了问题：
   3km 以上每公里 0.4 元 和每公里 1 元，差的是每一单的钱。
   真实写法很杂：每kg+0.5元 / +0.5元/kg / 1km+1.2元 / 每公里加1元 /
   ≥39kg统一15元/单 / 30kg封顶 / 最高6元封顶 / 超一公里加0.8元
*/
// 「…0.2元10kg以上每kg+0.2」这类没有标点的连写，在单位词/补贴关键词前断开；
// 但「1km+0.4元」的 1km 是计价单位（每公里），不能当新一段的起点
const SEG_CUT = /(?=(?:(?<![0-9\-–—−－~～至到])\d+(?:\.\d+)?\s*(?:kg|KG|Kg|公斤|千克|千米|公里|km|KM)(?!\s*[+＋]))|(?=(?:不超时|准时激励|准时补贴|履约补贴|重物补贴|重量补贴|距离补贴|远距离补贴)))/;

const UNIT_WORD = { km: '(?:公里|千米|km|KM|Km|kM)', kg: '(?:kg|KG|Kg|kG|公斤|千克)' };
const UNIT_DISP = { km: { short: 'km', cn: '公里' }, kg: { short: 'kg', cn: '公斤' } };
const SHORT_WORD = { km: '(?:km|KM|Km|kM)', kg: '(?:kg|KG|Kg|kG)' };

function normMoneyText(text) {
  return String(text || '')
    .replace(/＋/g, '+').replace(/＞/g, '>').replace(/≥/g, '>=')
    .replace(/／/g, '/').replace(/块/g, '元')
    // 「…+0.2元 重量补贴:10kg以上…」两个补贴挤在一句里，先在标签前断开
    .replace(/(履约补贴|准时补贴|重量补贴|重物补贴|超重补贴|远距离补贴|距离补贴|夜班补贴|留存奖励|留存补贴|全勤奖励|全勤补贴|高低温补贴|平台服务费|保险费|保底)\s*[:：]?/g, '，$1 ');
}

function parseBracketRules(text, kind) {
  const t = normMoneyText(text);
  if (!t) return null;
  const U = UNIT_WORD[kind], S = SHORT_WORD[kind], u = UNIT_DISP[kind];
  if (!new RegExp(U).test(t)) return null;

  const rules = [];
  const cur = () => (rules.length ? rules[rules.length - 1] : (rules.push({}), rules[0]));
  // 先只留与本维度相关的短句，避免整段薪资里的其它金额干扰
  const clauses = t.split(/[，,；;。！!、\n\r]+/)
    .flatMap(x => String(x).split(SEG_CUT))
    .map(s => s.trim()).filter(Boolean).filter(c =>
      new RegExp(U).test(c) || /封顶|最高|最多/.test(c) ||
      /每\s*(?:超|加|增)?\s*[一二三四五六七八九十]?\s*(?:公里|公斤)/.test(c)
    );
  // 多个金额更可能是「3公里内6元/外7元」这类区间价，规则化不可靠 → 交回原文展示
  const moneyCount = ((clauses.join('，')).match(/\d+(?:\.\d+)?\s*元/g) || []).length;
  if (!clauses.length || moneyCount > 2) return null;

  for (const c of clauses) {
    let touched = false;

    // 封顶：30kg封顶 / 最高39kg / 最高6元封顶 / 5元封顶
    let m = c.match(new RegExp(`(\\d+(?:\\.\\d+)?)\\s*${U}\\s*封顶`));
    if (m) { cur().capUnit = Number(m[1]); touched = true; }
    m = c.match(/(?:最高|最多)\s*(?:\D{0,4}?)(\d+(?:\.\d+)?)\s*元/) || c.match(/(\d+(?:\.\d+)?)\s*元\s*封顶/);
    if (m) { cur().capMoney = Number(m[1]); touched = true; }

    // 起点：10kg以上 / ＞3km / 超3km / 基础配送距离3公里 / 10kg起（排除「30kg封顶」）
    let fromVal = null, toVal = null;
    // 「10公斤-20公斤、每公斤+0.18」先认区间
    // 「10-20公斤」与「10公斤-20公斤」两种写法都认
    m = c.match(new RegExp(`(\\d+(?:\\.\\d+)?)\\s*[-–—~～至到]\\s*(\\d+(?:\\.\\d+)?)\\s*${U}`))
      || c.match(new RegExp(`(\\d+(?:\\.\\d+)?)\\s*${U}\\s*[-–—~～至到]\\s*(\\d+(?:\\.\\d+)?)`));
    if (m) { fromVal = Number(m[1]); toVal = Number(m[2]); }
    if (fromVal === null) {
      // 带「以上/以下/起」的最可靠，优先认
      m = c.match(new RegExp(`(\\d+(?:\\.\\d+)?)\\s*${U}\\s*(?:及以上|以上|以下|以内|之内|之内|起)`));
      if (m) fromVal = Number(m[1]);
    }
    if (fromVal === null) {
      m = c.match(new RegExp(`(?:>=|>|超过|超出|超|满|基础[^0-9]{0,6})\\s*(\\d+(?:\\.\\d+)?)\\s*${U}(?!\\s*封顶)`));
      if (m && !/封顶/.test(m[0])) fromVal = Number(m[1]);
    }
    if (fromVal === null) {
      // 「39kg+按6元/单」「7km+统一2元/单」= 从 39kg 起统一价，起点就是这个数
      m = c.match(new RegExp(`(\\d+(?:\\.\\d+)?)\\s*${U}\\s*[+＋]\\s*(?:按|统一|一律)`));
      if (m) fromVal = Number(m[1]);
    }
    if (fromVal === null) {
      // 裸数字：但「1km+0.4元」的 1 是计价单位（每公里），不是起点，必须排除
      m = c.match(new RegExp(`(\\d+(?:\\.\\d+)?)\\s*${U}(?!\\s*[+＋])(?!\\s*封顶)`));
      if (m && Number(m[1]) > 1 && !/封顶/.test(m[0])) fromVal = Number(m[1]);
    }
    if (fromVal !== null) {
      const last = rules[rules.length - 1];
      if (!last || last.from !== fromVal || last.to !== toVal) {
        rules.push({ from: fromVal, to: toVal }); touched = true;
      }
    }

    // 每单位加价：+0.5元/kg / 每kg+0.5元 / 1km+1.2元 / 每公里加1元 / 每公里 0.5（省了元）
    let per = null;
    m = c.match(new RegExp(`(\\d+(?:\\.\\d+)?)\\s*元\\s*\\/\\s*${U}`));
    if (m) per = Number(m[1]);
    if (per === null) {
      m = c.match(new RegExp(`每\\s*(?:超\\s*)?(?:${u.cn}|${S})\\s*(?:增收|增加|加收|补贴|加|增|补|收)?\\s*\\+?\\s*(\\d+(?:\\.\\d+)?)(?![\\d.]*\\s*(?:单|天|元\\s*\\/\\s*单))`));
      if (m && Number(m[1]) > 0 && Number(m[1]) < 60) per = Number(m[1]);
    }
    if (per === null) {
      m = c.match(new RegExp(`1\\s*${U}\\s*\\+\\s*(\\d+(?:\\.\\d+)?)\\s*元`));
      if (m) per = Number(m[1]);
    }
    if (per === null) {
      // 超一公里加0.8元 / 每超一公斤加0.2元
      m = c.match(/每?\s*超\s*[一二三四五六七八九十]?\s*(?:公里|公斤)\s*(?:加|增收|增加|补)?\s*(\d+(?:\.\d+)?)\s*元/);
      if (m) per = Number(m[1]);
    }
    if (per !== null) { cur().per = per; touched = true; }

    // 统一价 / 按 X 元一单 / 每单补贴 X 元（「20KG以上订单每单补贴2元」这种不按公斤算的）
    m = c.match(/(?:按|统一|一律)\s*(\d+(?:\.\d+)?)\s*元\s*\/?\s*单/) || c.match(/(\d+(?:\.\d+)?)\s*元\s*\/\s*单/);
    if (!m && per === null) m = c.match(/每\s*单\s*(?:补贴|奖励|加|补)?\s*(\d+(?:\.\d+)?)\s*元/);
    if (m && per === null) {
      const amount = Number(m[1]);
      const lastR = rules[rules.length - 1];
      if (lastR && (lastR.per || lastR.flat)) rules.push({ flat: amount });
      else cur().flat = amount;
      touched = true;
    }

    if (touched && rules.length === 0) rules.push({});
  }

  const clean = rules.filter(r => r.per || r.flat);
  if (!clean.length) return null;
  return clean.map(r => ({
    from: r.from === undefined ? null : r.from,
    to: r.to === undefined ? null : r.to,
    per: r.per === undefined ? null : r.per,
    flat: r.flat === undefined ? null : r.flat,
    capUnit: r.capUnit === undefined ? null : r.capUnit,
    capMoney: r.capMoney === undefined ? null : r.capMoney
  }));
}

// 规则没解析出来时，退回到原文里跟本单位相关的那一小段，别整段糊上来
function rawHint(src, kind) {
  const t = String(src || '').trim();
  if (!t) return '';
  const U = UNIT_WORD[kind];
  const parts = t.split(/[，,；;。\n\r]+/).map(x => x.trim()).filter(Boolean);
  const withMoney = parts.filter(x => new RegExp(U).test(x) && /\d+(?:\.\d+)?\s*(?:元|块)/.test(x));
  const withUnit = parts.filter(x => new RegExp(U).test(x));
  const seg = withMoney[0] || withUnit[0];
  const out = (seg || t).replace(/\s+/g, ' ').trim();
  return out.length > 46 ? out.slice(0, 46) + '…' : out;
}

function bracketRuleText(rules, kind) {
  if (!rules || !rules.length) return '';
  const u = UNIT_DISP[kind];
  return rules.map(r => {
    const head = r.from ? (r.to ? `${r.from}-${r.to}${u.short}` : `${r.from}${u.short}以上`) : '';
    const body = r.per ? `每${u.cn}+${r.per}元` : (r.flat ? `统一${r.flat}元/单` : '');
    let tail = '';
    if (r.capMoney) tail = `，满${r.capMoney}元封顶`;
    else if (r.capUnit) tail = `，${r.capUnit}${u.short}封顶`;
    return [head, body].filter(Boolean).join(' ') + tail;
  }).filter(Boolean).join('；');
}

// 紧凑写法，给表格单元格用：10kg+ 0.5元/kg
function bracketRuleBrief(rules, kind) {
  if (!rules || !rules.length) return '';
  const u = UNIT_DISP[kind];
  return rules.map(r => {
    const head = r.from ? (r.to ? `${r.from}-${r.to}${u.short}` : `${r.from}${u.short}+`) : '';
    const body = r.per ? `${r.per}元/${u.short}` : (r.flat ? `${r.flat}元/单` : '');
    const cap = r.capMoney ? `(封顶${r.capMoney}元)` : (r.capUnit ? `(${r.capUnit}${u.short}封顶)` : '');
    return [head, body].filter(Boolean).join(' ') + cap;
  }).filter(Boolean).join('；');
}

function bracketSig(rules) {
  return (rules || []).map(r => `${r.from}-${r.to === undefined ? '' : r.to}|${r.per}|${r.flat}|${r.capUnit}|${r.capMoney}`).join('/');
}

function perOrderAmount(text) {
  const t = String(text || '');
  if (!t || /^\s*无\s*$/.test(t)) return null;
  // 「基础单价：4.25元/单（含准时履约补贴）」是单价里已包含，不是每单再 +4.25
  if (/(?:基础|保底)?单价[^0-9]{0,6}\d/.test(t) && !/[+＋]|额外|另加|增收/.test(t)) return null;
  const plus = t.match(/[+＋]\s*(\d+(?:\.\d+)?)/);
  if (plus) {
    const n = Number(plus[1]);
    if (Number.isFinite(n) && n > 0 && n < 30) return n;
  }
  const per = t.match(/(\d+(?:\.\d+)?)\s*元\s*\/\s*(?:单|kg|公斤|公里|km)/i);
  if (per) {
    const n = Number(per[1]);
    if (Number.isFinite(n) && n > 0 && n < 30) return n;
  }
  return null;
}

function collectSubsidy(site, refMonth) {
  const items = [];
  // amountMax 只在「600-800」这种区间时才有值，合计、显示都要按区间给
  const add = (key, amount, cat, note, amountMax) => {
    if (amount === null || amount === undefined || !Number.isFinite(amount) || amount <= 0) return;
    if (items.some(x => x.key === key)) return;
    const mx = (Number.isFinite(amountMax) && amountMax > amount) ? amountMax : null;
    items.push({ key, amount, amountMax: mx, cat, note: note || '' });
  };

  // 先把各列文本切成短段，再逐段找关键词，避免「300全勤」跨字段吃到隔壁的「车电699」
  const segments = [];
  const pushSeg = t => {
    if (!t) return;
    String(t).split(/[｜\n\r；;。]+/).forEach(x => {
      String(x).split(SEG_CUT).forEach(sub => {
        const s = sub.trim();
        if (s) segments.push(s);
      });
    });
  };
  // 薪资/政策正文优先（信息最全），其次独立列，避免住宿列里顺手写的「全勤奖300」抢先
  [site.unitText, site.policy, site.extra, site.other, site.perf, site.weight, site.dist,
    site.full, site.keep, site.carElec, site.dorm].forEach(pushSeg);

  const find = (keys, lo, hi, skip) => {
    for (const seg of segments) {
      if (skip && skip.test(seg)) continue;
      const v = findMoney(seg, keys, lo, hi);
      if (v !== null) return v;
    }
    return null;
  };

  // 车电、住宿是每月要从工资里扣的钱，不是给骑手的补贴 —— 单独归「扣费」，
  // 不再并进「固定项合计」，否则 699+600 会被当成 1299 元补贴加进去，越算越离谱。
  // 这两项常常写成区间（住宿「600-800」），区间要整段保留，只取第一个数会少算。
  const colRange = (text, keys, lo, hi) => {
    const r = moneyRange(text, lo, hi);
    if (r) return r;
    const v = find(keys, lo, hi);
    return v === null ? null : { min: v, max: v };
  };
  const carRng = colRange(site.carElec, ['车电'], 100, 5000);
  add('车电', carRng && carRng.min, '扣费', site.carElec, carRng && carRng.max);
  const dormRng = colRange(site.dorm, ['住宿费', '住宿', '宿舍'], 200, 8000);
  add('住宿', dormRng && dormRng.min, '扣费', site.dorm, dormRng && dormRng.max);
  // 全勤/留存可能共用一列（「留存奖励+全勤奖励」），必须按内容关键词取，不能盲取列值
  add('全勤', find(['全勤奖', '全勤奖励', '全勤', '满勤奖', '满勤'], 50, 5000), '奖励', site.full);
  add('留存', find(['留存奖励', '留存补贴', '留存'], 50, 5000), '奖励', site.keep);
  // 「前七天保底」是新人试用期政策，不是月度保底，不能算进固定补贴里
  add('保底', find(['保底'], 50, 5000, /[7七]\s*天|首月|前\s*\d+\s*天/), '奖励', '');
  // 薪资方案表里常见的固定补贴：高温/季节、工龄、出勤、车辆、话费。
  // 之前只认全勤/留存/车电/住宿，这些整列被忽略，补贴合计自然偏小。
  const EXTRA_FIXED = [
    ['高温补贴', ['高温补贴', '高低温补贴', '季节补贴', '低温补贴']],
    ['工龄补贴', ['工龄补贴', '工龄奖']],
    ['出勤补贴', ['出勤补贴', '出勤奖']],
    ['车辆补助', ['车辆补助', '车辆补贴', '车补']],
    ['话费补助', ['话费补助', '话费补贴', '话补']]
  ];
  for (const [key, keys] of EXTRA_FIXED) {
    const v = find(keys, 20, 5000);
    if (v !== null) add(key, v, '奖励', '');
  }
  // 冲单阶梯奖励：几档写在同一个项目里，别拆成「冲单奖励1200单」「冲单奖励1500单」好几行
  const chargeRewards = [];
  for (const seg of segments) {
    const m = seg.match(/(\d{3,5})\s*单\s+(\d{2,5})(?!\s*元)/);
    if (m && /冲单|奖励|单量/.test(seg)) {
      const threshold = Number(m[1]), money = Number(m[2]);
      if (!chargeRewards.some(x => x[0] === threshold)) chargeRewards.push([threshold, money]);
    }
  }
  if (chargeRewards.length) {
    chargeRewards.sort((x, y) => x[0] - y[0]);
    const detail = chargeRewards.map(([t, v]) => `${t}单${v}`).join('，');
    add('冲单奖励', chargeRewards.reduce((s, x) => s + x[1], 0), '奖励', detail);
  }

  const pickPer = (colVal, keyRe) => {
    const fromCol = perOrderAmount(colVal);
    if (fromCol) return fromCol;
    const seg = segments.find(s => keyRe.test(s));
    return seg ? perOrderAmount(seg) : null;
  };
  // 重量/距离这类「多少公里多少钱、多重加多少钱」的规则，单独抽出来，
  // 光有一个数字看不出「3km 起还是 5km 起、每公里 0.4 还是 1 元」
  const bracketOf = (kind, colVal, keyRe) => {
    const cands = [];
    if (colVal) cands.push(colVal);
    segments.filter(s => keyRe.test(s)).forEach(s => cands.push(s));
    // 薪资正文里常常只写「10kg以上每kg+0.5元」而不带「重量补贴」四个字，按单位再兜一遍
    const unitRe = kind === 'kg' ? /kg|公斤|千克/i : /公里|km|千米/i;
    segments.filter(s => unitRe.test(s)).forEach(s => cands.push(s));
    for (const c of cands) {
      const r = parseBracketRules(c, kind);
      if (r) return { rules: r, src: String(c).trim() };
    }
    return { rules: null, src: String(colVal || cands[0] || '').trim() };
  };
  const wr = bracketOf('kg', site.weight, /重量|重物|超重/);
  const dr = bracketOf('km', site.dist, /距离|远距离|配送距离/);

  const perf = pickPer(site.perf, /履约|准时|不超时/);
  let wt = pickPer(site.weight, /重量|重物/);
  let ds = pickPer(site.dist, /距离|远距离/);
  if (wt === null && wr.rules) wt = wr.rules[0].per || wr.rules[0].flat;
  if (ds === null && dr.rules) ds = dr.rules[0].per || dr.rules[0].flat;
  if (perf) items.push({ key: '履约补贴', amount: perf, cat: '每单', note: site.perf || '' });
  if (wt) items.push({
    key: '重量补贴', amount: wt, cat: '每单', note: site.weight || '',
    rules: wr.rules, ruleText: bracketRuleText(wr.rules, 'kg'), ruleBrief: bracketRuleBrief(wr.rules, 'kg'), ruleSrc: wr.src
  });
  if (ds) items.push({
    key: '距离补贴', amount: ds, cat: '每单', note: site.dist || '',
    rules: dr.rules, ruleText: bracketRuleText(dr.rules, 'km'), ruleBrief: bracketRuleBrief(dr.rules, 'km'), ruleSrc: dr.src
  });

  // fixed 只放「加钱」的项；车电/住宿属于每月应扣，单独一组，别混进补贴合计
  const fixed = items.filter(x => x.cat === '固定' || x.cat === '奖励');
  const deductions = items.filter(x => x.cat === '扣费');
  const perOrder = items.filter(x => x.cat === '每单');
  // 站点表写「单价政策暂停」= 这个站当前不接单，不能当成没写单价、更不能乱抽个数字
  const unitPaused = /(?:单价|价格|薪资|基础价)[^。；\n｜]{0,8}(?:暂停|停发|取消|暂缓|待定)/.test(
    [site.unitText, site.policy].filter(Boolean).join(' ｜')
  );
  return {
    unitPaused,
    items,
    fixed,
    deductions,
    perOrder,
    fixedTotal: fixed.reduce((a, b) => a + b.amount, 0),
    // 扣费按区间合计：住宿 600-800 + 车电 699 = 1299-1499，不能只报 1299
    deductTotal: deductions.reduce((a, b) => a + b.amount, 0),
    deductTotalMax: deductions.reduce((a, b) => a + (b.amountMax || b.amount), 0),
    deductText: sumText(deductions.reduce((a, b) => a + b.amount, 0),
      deductions.reduce((a, b) => a + (b.amountMax || b.amount), 0)),
    perOrderTotal: perOrder.reduce((a, b) => a + b.amount, 0),
    units: (() => {
      // 站点表常把「单价4.4 + 一堆补贴」糊在一个单元格，逐段试，取第一段能抽出单价的
      const cands = [...segments, unitSegment(site.unitText)];
      for (const c of cands) {
        const v = extractUnitPrices(c);
        if (v.length) return v;
      }
      return [];
    })(),
    tiers: (() => {
      const cands = [...segments, unitSegment(site.unitText)];
      for (const c of cands) {
        const v = extractPriceTiers(c);
        if (v.length) return v;
      }
      return [];
    })(),
    weightRules: wr.rules,
    weightText: bracketRuleText(wr.rules, 'kg') || rawHint(wr.src, 'kg'),
    weightBrief: bracketRuleBrief(wr.rules, 'kg'),
    distRules: dr.rules,
    distText: bracketRuleText(dr.rules, 'km') || rawHint(dr.src, 'km'),
    distBrief: bracketRuleBrief(dr.rules, 'km'),
    priceAfter: site.priceAfter ? Number(site.priceAfter) : null,
    season: refMonth >= 11 || refMonth <= 2 ? '冬季' : '夏季'
  };
}

/* ---------------- 补贴逐项比对 ---------------- */
function rangeOf(text) {
  const m = String(text || '').match(/(\d{2,6})\s*[-~～]\s*(\d{2,6})/);
  return m ? [Number(m[1]), Number(m[2])] : null;
}

// 一项金额的区间：自己带 amountMax 优先，否则看原文里是不是写了「600-800」
function rangeOfItem(i) {
  if (!i) return null;
  if (Number(i.amountMax) > Number(i.amount)) return [i.amount, i.amountMax];
  return rangeOf(i.note);
}

// 比对时把「补贴」和「应扣」都算进来：车电/住宿对不上同样是到手工资差
const billableOf = sb => ((sb && sb.fixed) || []).concat((sb && sb.deductions) || []);

function subsidyCompare(a, b) {
  const A = new Map(billableOf(a).map(x => [x.key, x]));
  const B = new Map(billableOf(b).map(x => [x.key, x]));
  if (!A.size && !B.size) return { state: 'bothEmpty', overlap: [], onlyA: [], onlyB: [], valDiff: [] };
  if (!A.size) return { state: 'siteEmpty', overlap: [], onlyA: [], onlyB: [...B.keys()], valDiff: [] };
  if (!B.size) return { state: 'cloudEmpty', overlap: [], onlyA: [...A.keys()], onlyB: [], valDiff: [] };

  const onlyA = [...A.keys()].filter(k => !B.has(k));
  const onlyB = [...B.keys()].filter(k => !A.has(k));
  const overlap = [];
  const valDiff = [];
  for (const k of A.keys()) {
    if (!B.has(k)) continue;
    const x = A.get(k), y = B.get(k);
    let same = x.amount === y.amount;
    // 冲单奖励这种「门槛+金额」清单，总额相同但档位不同也要算差异
    if (same && x.key === '冲单奖励' && x.note && y.note && x.note !== y.note) {
      same = false;
      valDiff.push({ key: k, a: x.amount, b: y.amount, aText: x.note, bText: y.note });
      continue;
    }
    if (!same) {
      // 区间「600-800」vs 具体值「750」、两个区间有交集 → 都算一致
      const rx = rangeOfItem(x), ry = rangeOfItem(y);
      if (rx && y.amount >= rx[0] && y.amount <= rx[1]) same = true;
      if (!same && ry && x.amount >= ry[0] && x.amount <= ry[1]) same = true;
      if (!same && rx && ry && Math.max(rx[0], ry[0]) <= Math.min(rx[1], ry[1])) same = true;
    }
    if (same) overlap.push(k);
    else valDiff.push({ key: k, a: x.amount, b: y.amount, aText: amtText(x), bText: amtText(y) });
  }
  let state;
  if (valDiff.length) state = 'diff';           // 同名项金额对不上，才是真冲突
  else if (overlap.length) state = onlyA.length ? 'cloudEmpty' : 'same';
  else state = 'near';                          // 两边写的项目完全不重合，无从比较
  return { state, overlap, onlyA, onlyB, valDiff };
}

/* ---------------- 重量/距离补贴规则比对 ----------------
   每公里多少钱、每公斤多少钱对不上，是实打实的工资差 → 判红；
   只是起点/封顶写法不同 → 只做提示，避免满屏红。
*/
function perOrderCompare(a, b) {
  const KEYS = ['重量补贴', '距离补贴'];
  const hard = [], soft = [], missing = [];
  for (const k of KEYS) {
    const x = (a.items || []).find(i => i.key === k);
    const y = (b.items || []).find(i => i.key === k);
    if (!x && !y) continue;
    if (x && !y) { missing.push({ key: k, side: 'cloud', text: x.ruleText || x.ruleBrief || '' }); continue; }
    if (!x && y) { missing.push({ key: k, side: 'site', text: y.ruleText || y.ruleBrief || '' }); continue; }
    const xr = x.rules, yr = y.rules;
    if (xr && yr) {
      if (bracketSig(xr) === bracketSig(yr)) continue;
      const perX = xr[0].per, perY = yr[0].per;
      if (perX !== null && perX !== undefined && perY !== null && perY !== undefined && Math.abs(perX - perY) > 0.001) {
        hard.push({ key: k, a: perX, b: perY, aText: x.ruleText, bText: y.ruleText });
      } else {
        soft.push({ key: k, aText: x.ruleText, bText: y.ruleText });
      }
    } else if (Math.abs((x.amount || 0) - (y.amount || 0)) > 0.001) {
      soft.push({ key: k, aText: x.ruleText || `${x.amount}元`, bText: y.ruleText || `${y.amount}元` });
    }
  }
  return { hard, soft, missing };
}

/* ---------------- 配对 ---------------- */
const BRAND_NOISE = /(七鲜|山姆|盒马|小象|超市|会员商店|会员店|便利店|连锁|配送站|前置仓|快招|站点|渌源达|冠兴|派珩|准点达|美团|闪购|秒送)/g;
// 城市前缀噪音由 core/citydict.js 统一提供（核心 13 城全局剥离 + 其余城市前缀剥离）

function siteKey(name) {
  let t = String(name || '');
  const paren = (t.match(/[（(]([^）)]*)[）)]/g) || []).map(s => s.replace(/[（）()]/g, '')).join('');
  t = t.replace(/[（(][^）)]*[）)]/g, '');
  const noMatch = String(name || '').match(/(\d+)\s*号仓/);
  const no = noMatch ? noMatch[1] : '';
  let body = stripCityNoise(t.replace(BRAND_NOISE, ' ')).replace(/[^\u4e00-\u9fa5A-Za-z0-9]/g, '');
  body = (body + paren).replace(/号仓|仓|店|站/g, '');
  // 仓号已单独提取（no），正文里的数字全部去掉，避免「大族广场2」和「大族2」比不中
  body = body.replace(/\d+/g, '');
  return { body, no, raw: normText(name) };
}

function bigrams(s) {
  const out = new Set();
  for (let i = 0; i < s.length - 1; i++) out.add(s.slice(i, i + 2));
  if (s.length === 1) out.add(s);
  return out;
}

function bigramSim(a, b) {
  if (!a || !b) return 0;
  if (a === b) return 1;
  const A = bigrams(a), B = bigrams(b);
  let inter = 0;
  for (const x of A) if (B.has(x)) inter++;
  return inter / (A.size + B.size - inter || 1);
}

function charCover(small, big) {
  if (!small || !big) return 0;
  const B = new Set(big.split(''));
  const S = new Set(small.split(''));
  let inter = 0;
  for (const ch of S) if (B.has(ch)) inter++;
  return inter / S.size;
}

// 省/自治区/直辖市这类大区域名：单独出现在站名主体里（如「山姆会员商店（河北）」只剩「河北」）时
// 不能拿去做包含/字覆盖模糊匹配，否则会命中「瑞幸咖啡（银河北路发展大厦店）」里的「河北路」
const REGION_ONLY = new Set(['河北', '河南', '山东', '山西', '江苏', '浙江', '安徽', '福建', '江西', '湖北', '湖南', '广东', '广西', '海南', '四川', '贵州', '云南', '西藏', '陕西', '甘肃', '青海', '宁夏', '新疆', '内蒙古', '辽宁', '吉林', '黑龙江', '台湾', '香港', '澳门']);

// 配对用的站名候选：云文档常把「区域: 店名」拆成 area=红桥、name=山姆(装备先交)，
// 站点表则写成「山姆会员商店（红桥）」「天津-山姆会员店（红桥仓）」这类，站名里分散带着区域/店名。
// 只看 name 会两边都对不上（山姆被品牌噪音剥离后只剩「河北」或空），因此把「区域 + 店名」「去掉备注括号的店名」
// 也作为候选名参与配对，取最高分。仅当站名本身不含区域时才拼，避免重复前缀。
function pairNameVariants(site) {
  if (!site) return [];
  const raw = String(site.name || '');
  const name = normText(raw);
  const bare = normText(raw.replace(/[（(][^）)]*[）)]/g, ''));
  const out = [];
  const add = t => { const v = String(t || '').trim(); if (v && !out.includes(v)) out.push(v); };
  add(name);
  if (bare && bare !== name) add(bare);
  const area = normText(site.area || '');
  if (area && name && !name.includes(area)) {
    const areas = [area];
    const short = area.replace(/(?:区|县|市)$/, '');
    if (short && short !== area) areas.push(short);
    for (const a of areas) {
      add(a + name);
      if (bare) add(a + bare);
    }
  }
  return out;
}

// 单个「站名键 vs 站名键」的相似度打分（已剥离城市/品牌/仓号）
function pairKeyScore(ka, kb) {
  if (!ka.body || !kb.body) return 0;
  const regionRisk = REGION_ONLY.has(ka.body) || REGION_ONLY.has(kb.body);
  if (ka.body === kb.body) return 1;
  if (regionRisk) {
    // 一侧只剩省/大区名（如「河北」）：只按二字组相似度算，不做包含/字覆盖，避免「河北」蹭上「银河北路」
    return bigramSim(ka.body, kb.body);
  }
  if (ka.body.includes(kb.body) || kb.body.includes(ka.body)) {
    const shorter = Math.min(ka.body.length, kb.body.length);
    const longer = Math.max(ka.body.length, kb.body.length);
    // 短名被长名包含也要长度相差不大才算：两个字的名字塞进 9 个字的长名里多半是巧合
    // （shorter 已是长度数值，不能写 shorter.length，之前写成 .length 得到 NaN，比例限制从未生效）
    if (shorter >= 2 && longer <= shorter * 4) return 0.82 + Math.min(0.12, shorter * 0.03);
    return bigramSim(ka.body, kb.body);
  }
  // 缩写/别字：「奥莱」对「首创奥特莱斯」这类，短名的字全落在长名里也算同一站
  const shorter = ka.body.length <= kb.body.length ? ka.body : kb.body;
  const longer = ka.body.length <= kb.body.length ? kb.body : ka.body;
  if (shorter.length >= 2 && longer.length <= shorter.length * 5 && charCover(shorter, longer) >= 0.99) return 0.8;
  return bigramSim(ka.body, kb.body);
}

// 泛称（「商圈」这类从 sheet 名/占位行来的名字）不是具体站点，不能参与模糊配对
const GENERIC_SITE_NAMES = new Set(['商圈', '站点', '门店', '汇总', '说明', '站点名称', '工作表', '全部']);
// 商圈表里的餐饮连锁门店：一边有连锁品牌、另一边没有任何相同品牌，就不是同一站（避免「肯德基咸水沽店」配到「咸水沽站」）
const CHAIN_BRANDS = ['肯德基', '麦当劳', '瑞幸', '星巴克', '必胜客', '汉堡王', '华莱士', '德克士', '蜜雪冰城', '喜茶', '奈雪', '茶百道', '古茗', '沪上阿姨', '霸王茶姬', '库迪', '幸运咖', '塔斯汀'];
function chainBrandsOf(name) {
  const t = normText(name || '');
  return CHAIN_BRANDS.filter(b => t.includes(b));
}

// 前置仓/驻店品牌：七鲜、山姆、盒马这类。云文档把 0 号仓写成「白堤路七鲜」，站点表写「白堤路0号仓」，
// 所以「0号仓」本身也算七鲜品牌（用户口径：0号仓对应的就是七鲜）。
const STORE_BRANDS = ['七鲜', '山姆', '盒马', '小象', '大润发', '沃尔玛', '永辉', '物美', '美团', '京东'];
function storeBrandsOf(name) {
  const t = normText(name || '');
  const out = STORE_BRANDS.filter(b => t.includes(b));
  if (/0号仓/.test(t) && !out.includes('七鲜')) out.push('七鲜');
  return out;
}

function longestCommonSubstr(a, b) {
  if (!a || !b) return 0;
  const n = a.length, m = b.length;
  let prev = new Array(m + 1).fill(0), cur = new Array(m + 1).fill(0), best = 0;
  for (let i = 1; i <= n; i++) {
    for (let j = 1; j <= m; j++) {
      if (a[i - 1] === b[j - 1]) { cur[j] = prev[j - 1] + 1; if (cur[j] > best) best = cur[j]; }
      else cur[j] = 0;
    }
    [prev, cur] = [cur, prev];
    cur.fill(0);
  }
  return best;
}

function pairScore(site, cloud) {
  // 一边的站名等于另一边的城市/区域标记（如「九江薪资方案」↔ 云文档第一列「九江」）→ 直接认作同一站
  const sa = normText(site.alias || ''), ca = normText(cloud.alias || '');
  const na = normText(site.name || ''), nb = normText(cloud.name || '');
  if (na && GENERIC_SITE_NAMES.has(na)) return 0;
  if (nb && GENERIC_SITE_NAMES.has(nb)) return 0;
  const ba = chainBrandsOf(site.name || ''), bb = chainBrandsOf(cloud.name || '');
  if (ba.length && !ba.some(b => bb.includes(b))) return 0;
  if (bb.length && !bb.some(b => ba.includes(b))) return 0;
  if ((na && ca && na === ca) || (nb && sa && nb === sa) || (sa && ca && sa === ca && (na === nb))) return 0.95;

  const va = pairNameVariants(site), vb = pairNameVariants(cloud);
  let best = 0, bka = null, bkb = null;
  for (const x of va) {
    const ka = siteKey(x);
    if (!ka.body) continue;
    for (const y of vb) {
      const kb = siteKey(y);
      if (!kb.body) continue;
      // 仓号明确不同 → 不是同一个站
      if (ka.no && kb.no && ka.no !== kb.no) continue;
      const sc = pairKeyScore(ka, kb);
      if (sc > best) { best = sc; bka = ka; bkb = kb; }
    }
  }
  // 同品牌仓名的容错：「天白堤0号仓」↔「白堤路七鲜」（0号仓=七鲜，源表多打了一个「天」字），
  // 品牌一致且地址关键词有一半以上重合时认作同一站；分数 0.6 左右，不会抢走真正同名/同仓号的匹配
  if (best < 0.5) {
    const brandA = storeBrandsOf(site.name), brandB = storeBrandsOf(cloud.name);
    if (brandA.length && brandB.length && brandA.some(b => brandB.includes(b))) {
      const kfa = siteKey(site.name), kfb = siteKey(cloud.name);
      const noConflict = !(kfa.no && kfb.no && kfa.no !== kfb.no);
      const minLen = Math.min(kfa.body.length, kfb.body.length);
      const common = longestCommonSubstr(kfa.body, kfb.body);
      if (noConflict && minLen >= 3 && common >= 2 && common / minLen >= 0.5) {
        best = 0.6 + Math.min(0.1, (common / minLen) * 0.1);
      }
    }
  }
  if (!bka || !bkb) return best >= 0.5 ? best : 0;
  if (best <= 0) return 0;
  let s = best;
  // 一边有仓号、另一边没写：可能是「本店」对「某号仓」，降权避免抢走真正的同仓号站。
  // 「0号仓」是七鲜门店的写法（不是编号仓），不参与这条降权；它与 1~9 号仓的区分靠上面的仓号冲突判断
  const noPenalty = (bka.no && bka.no !== '0' && !bkb.no) || (bkb.no && bkb.no !== '0' && !bka.no);
  if (noPenalty) s *= 0.7;
  // 区域一致略加分（两份表区域常不一致，只加分不扣分）
  if (site.area && cloud.area && normText(site.area).slice(0, 2) === normText(cloud.area).slice(0, 2)) s += 0.05;
  return Math.min(1, s);
}

function matchAll(sites, clouds, threshold) {
  const th = typeof threshold === 'number' ? threshold : 0.5;
  const pairs = [];
  for (let i = 0; i < sites.length; i++) {
    for (let j = 0; j < clouds.length; j++) {
      const s = pairScore(sites[i], clouds[j]);
      if (s >= th) pairs.push({ i, j, s });
    }
  }
  pairs.sort((a, b) => b.s - a.s);
  const usedI = new Set(), usedJ = new Set();
  const map = new Map();
  for (const p of pairs) {
    if (usedI.has(p.i) || usedJ.has(p.j)) continue;
    usedI.add(p.i); usedJ.add(p.j);
    map.set(p.i, { cloud: clouds[p.j], score: p.s });
  }
  return map;
}

/* ---------------- 地址比对 ---------------- */
function addrCore(addr, siteName) {
  let t = normText(addr);
  t = t.replace(/^.*?(?:省|自治区)?(?:[\u4e00-\u9fa5]{2,4}市)/, '');
  // 去掉开头的区县名：「海淀区东北旺西路58号」→「东北旺西路58号」，两边写法常一边带一边不带
  t = t.replace(/^[\u4e00-\u9fa5]{2,4}(?:区|县)/, '');
  if (siteName) {
    const sn = normText(siteName);
    if (sn) t = t.split(sn).join('');
  }
  return t;
}

function addrMarks(addr) {
  const t = normText(addr);
  const dist = (t.match(/^[\u4e00-\u9fa5]{1,3}(?:区|县)/) || [])[0] || (t.match(/([\u4e00-\u9fa5]{2,3}(?:区|县))/) || [])[1] || '';
  const nums = (t.match(/\d+(?=号|幢|栋|号楼|室|层)/g) || []).sort().join(',');
  return { dist, nums };
}

function addrCompare(a, b, siteName) {
  const ca = addrCore(a, siteName), cb = addrCore(b, siteName);
  if (!ca || !cb) return { state: 'missing', score: 0 };
  if (ca === cb) return { state: 'same', score: 1 };
  const short = ca.length <= cb.length ? ca : cb;
  const long = ca.length <= cb.length ? cb : ca;
  if (short.length >= 4 && long.includes(short)) return { state: 'same', score: 1 };
  const ma = addrMarks(a), mb = addrMarks(b);
  if (ma.dist && ma.dist === mb.dist && ma.nums && ma.nums === mb.nums) return { state: 'same', score: 0.95 };
  const lcs = lcsLen(ca, cb);
  const score = lcs / Math.max(ca.length, cb.length);
  // 两份表的地址粒度本就不同（一边门牌号、一边地标名），能抽出区县且明显冲突才算不一致，
  // 其余一律记为「表述不同」，交给人看原文判断，避免大面积误红。
  if (ma.dist && mb.dist && ma.dist !== mb.dist) return { state: 'diff', score };
  return { state: 'near', score };
}

function lcsLen(a, b) {
  const n = a.length, m = b.length;
  if (!n || !m) return 0;
  if (n * m > 40000) {
    const setB = new Set(b.split(''));
    let k = 0;
    for (const ch of a) if (setB.has(ch)) k++;
    return k;
  }
  let prev = new Array(m + 1).fill(0), cur = new Array(m + 1).fill(0);
  for (let i = 1; i <= n; i++) {
    for (let j = 1; j <= m; j++) {
      cur[j] = a[i - 1] === b[j - 1] ? prev[j - 1] + 1 : Math.max(prev[j], cur[j - 1]);
    }
    [prev, cur] = [cur, prev];
    cur.fill(0);
  }
  return prev[m];
}

/* ---------------- 政策比对（按要素） ---------------- */
const POLICY_KEYS = [
  { key: '保底', kw: ['保底'] },
  { key: '满勤奖', kw: ['满勤奖', '满勤'] },
  { key: '全勤', kw: ['全勤奖', '全勤奖励', '全勤'] },
  { key: '留存', kw: ['留存奖励', '留存补贴', '留存'] },
  { key: '车电', kw: ['车电'] },
  { key: '住宿', kw: ['住宿补贴', '住宿费', '住宿'] },
  { key: '高低温补贴', kw: ['高温补贴', '低温补贴', '高低温补贴', '高低温补'] }
];

function policyFeatures(text) {
  const t = stripParen(text);
  const f = {};
  for (const k of POLICY_KEYS) {
    const n = findMoney(t, k.kw, 30, 20000);
    if (n !== null) f[k.key] = n + '元';
  }
  if (/满三免一/.test(t)) f['满三免一'] = '有';
  if (/首月免车电住|免车电住|三免一/.test(t)) f['免车电住'] = '有';
  const settle = t.match(/(周结|月结|日结|半月结)/);
  if (settle) f['结算方式'] = settle[1];
  return f;
}

function policyCompare(a, b) {
  const fa = policyFeatures(a), fb = policyFeatures(b);
  const ka = Object.keys(fa), kb = Object.keys(fb);
  if (!ka.length && !kb.length) return { state: 'bothEmpty', score: 1, fa, fb };
  const onlyA = ka.filter(k => !(k in fb));
  const onlyB = kb.filter(k => !(k in fa));
  const valDiff = ka.filter(k => k in fb && fa[k] !== fb[k]);
  if (!onlyA.length && !onlyB.length && !valDiff.length) return { state: 'same', score: 1, fa, fb };
  if (!valDiff.length) return { state: 'near', score: 0.8, fa, fb, onlyA, onlyB };
  const score = 1 - valDiff.length / Math.max(ka.length, kb.length);
  return { state: 'diff', score, fa, fb, onlyA, onlyB, valDiff };
}

/* ---------------- 站长姓名 / 电话 ----------------
   真实写法：「邹武阳15724758704\n朱新胜13696674xxx」「郭宏涛 15709200910」
   「高鹏132 1206 7588」也有只写名字的。一个单元格常塞多个人。
*/
// 站点表常把「站点联系人」和「手机号」拆成两列，只读联系人就只有姓名没有电话。
// 这里把独立的号码列并回联系人，已有的不重复拼。
function staffSource(contact, phone) {
  const c = String(contact || '').replace(/\u00a0/g, ' ').trim();
  const rawP = String(phone || '').replace(/\u00a0/g, ' ').trim();
  if (!rawP) return c;
  const nums = rawP.match(/1[3-9]\d{9}/g) || [];
  if (!nums.length) return c || rawP;
  const digitsC = c.replace(/\D/g, '');
  const miss = nums.filter(n => !digitsC.includes(n));
  if (!miss.length) return c;
  if (!c) return miss.join('、');
  const people = parseStaff(c);
  if (people.length > 1 && people.length === miss.length) {
    return people.map((p, i) => `${p.name} ${p.phone || miss[i]}`).join('、');
  }
  return c + ' ' + miss.join('、');
}

/* 一个格子里可能写：张三13800000000 / 张三/13800000000 / 张三、李四138… / 张三 138…
   注意「姓名/电话」用斜杠分隔时不能先按斜杠切，否则姓名和电话会被切成两条，
   变成「有姓名没电话」+「有电话没姓名」，后面就永远比不出电话对不对。
   做法：先整体把「姓名+紧邻的号码」配对抽出来，剩下的孤立号码/孤立姓名再各自补。 */
function parseStaff(text) {
  let raw = String(text || '').replace(/[\u00a0\u3000]/g, ' ');
  if (!raw.trim()) return [];
  // 「132 1206 7588」这种号码被空格断开，先拼回去（只拼数字之间的空格/连字符）
  raw = raw.replace(/(\d)[\s\-]+(?=\d)/g, '$1');
  // 去掉标签词，避免「站长：」被当成姓名
  raw = raw.replace(/(手机号码|手机号|联系方式|联系人|负责人|站长|店长|电话|手机)\s*[:：]?/g, ' ');

  const out = [];
  const push = (name, phone) => {
    let n = String(name || '').replace(/[^\u4e00-\u9fa5]/g, '');
    n = n.replace(/^(暂代|代理|代管|新任|现任|原)+/, '');
    if (n.length > 4) n = n.slice(0, 4);   // 名字后面粘连备注时截断
    const p = String(phone || '');
    if (!n && !p) return;
    // 同一个人先出现「姓名 号码」、后又出现孤立号码时合并，别算成两个人
    const dup = p
      ? (out.find(x => x.phone === p) || (n ? out.find(x => x.name === n && !x.phone) : null))
      : out.find(x => x.name === n);
    if (dup) { if (!dup.name && n) dup.name = n; if (!dup.phone && p) dup.phone = p; return; }
    out.push({ name: n, phone: p });
  };

  // 1) 姓名紧挨号码（兼容 张三138…、张三/138…、张三 138…、张三、138…）
  let work = raw.replace(/([\u4e00-\u9fa5]{1,4})[\s\/|｜·、,，;；]*?(1[3-9]\d{9})/g, (m, n, p) => { push(n, p); return ' '; });
  // 2) 只剩号码的（原文没写名字）
  work = work.replace(/1[3-9]\d{9}/g, p => { push('', p); return ' '; });
  // 3) 只剩名字的（原文没留电话）
  // 注意：占位词必须排除，否则「见备注」「店长待定」会被当成一个人名 → 误判成换人
  for (const n of work.match(/[\u4e00-\u9fa5]{1,6}/g) || []) {
    if (/^(无|暂无|未写|未填|未定|待定|待补|待招|待确认|待核实|空|同上|见上|见备注|见表格|见附件|详见|详询|咨询|略|未知|没有人|暂无联系人|无联系人|联系人待定|店长待定|测试|联系|稍后|后续)$/.test(n)) continue;
    if (/(离职|已走|空缺|待招|不干|见备注|详见|待定|未填)/.test(n)) continue;
    push(n, '');
  }
  return out;
}

// 同姓同长度、只差一个字，多半是同名错字/俗称（潘丛丛 ↔ 潘从从），不算换人
function nameMatch(a, b) {
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (a.length === b.length && (a[0] === b[0] || a.slice(1) === b.slice(1))) return 0.9;
  return 0;
}

/* 站长比对要给三个答案：有没有写、人对不对（多了/少了/换人）、电话对不对。
   state 直接对应这三种情况，界面上就不用再猜「有变动」到底指什么：
   same 一致 / moreCloud 云文档多人 / lessCloud 云文档少人 / mixed 人数有增减
   phone 电话不同 / rename 姓名写法不同 / diff 换人 / siteEmpty / cloudEmpty / bothEmpty */
function staffCompare(a, b) {
  const A = parseStaff(a), B = parseStaff(b);
  // 原文留着：解析不出人但格子里明明有字时，界面要显示原文，不能笼统写「未写」
  const rawA = String(a == null ? '' : a).replace(/\s+/g, ' ').trim();
  const rawB = String(b == null ? '' : b).replace(/\s+/g, ' ').trim();
  const clipRaw = t => (t.length > 30 ? t.slice(0, 30) + '…' : t);
  const r = {
    a: A, b: B, rawA, rawB, countA: A.length, countB: B.length, delta: B.length - A.length,
    onlyA: [], onlyB: [], same: [], phoneDiff: [], spellDiff: [], phoneExtra: [], issues: [], note: '', state: 'same'
  };
  if (!A.length && !B.length) {
    if (rawA || rawB) {
      r.state = 'bothUnparsed';
      r.note = `两侧都有字但没识别出姓名/电话`;
      r.issues.push(`站点表原文：${clipRaw(rawA || '（空）')}`);
      r.issues.push(`云文档原文：${clipRaw(rawB || '（空）')}`);
    } else { r.state = 'bothEmpty'; r.note = '两侧都没写站长'; }
    return r;
  }
  if (!A.length) {
    // 有字 ≠ 没写：可能是「见备注」「店长待定」「写的是地址」等，解析不出人
    r.state = rawA ? 'siteUnparsed' : 'siteEmpty'; r.onlyB = B.slice();
    r.note = rawA
      ? `站点表格子里有字但没识别出人：${clipRaw(rawA)}`
      : `站点表没写，云文档写了 ${B.length} 人`;
    r.issues.push(rawA
      ? `站点表原文「${clipRaw(rawA)}」没解析出姓名/电话；云文档有：${B.map(p => `${p.name || '未写名'} ${p.phone}`).join('、')}`
      : `站点表未写站长，云文档有：${B.map(p => `${p.name || '未写名'} ${p.phone}`.trim()).join('、')}`);
    return r;
  }
  if (!B.length) {
    r.state = rawB ? 'cloudUnparsed' : 'cloudEmpty'; r.onlyA = A.slice();
    r.note = rawB
      ? `云文档格子里有字但没识别出人：${clipRaw(rawB)}`
      : `云文档没写，站点表写了 ${A.length} 人`;
    r.issues.push(rawB
      ? `云文档原文「${clipRaw(rawB)}」没解析出姓名/电话；站点表有：${A.map(p => `${p.name || '未写名'} ${p.phone}`).join('、')}`
      : `云文档未写站长，站点表有：${A.map(p => `${p.name || '未写名'} ${p.phone}`.trim()).join('、')}`);
    return r;
  }

  // 先按姓名配对（完全同名 1 分，同姓同长度只差一字 0.9 分）
  const usedB = new Set();
  const pairs = [];
  for (let i = 0; i < A.length; i++) {
    let best = -1, bestScore = 0;
    for (let j = 0; j < B.length; j++) {
      if (usedB.has(j)) continue;
      const sc = nameMatch(A[i].name, B[j].name);
      if (sc > bestScore) { best = j; bestScore = sc; }
    }
    if (best >= 0) { usedB.add(best); pairs.push({ i, j: best, score: bestScore }); }
  }
  // 姓名一个都对不上、但号码一模一样的 → 同一人换了个写法，不算换人
  const matchedA = new Set(pairs.map(p => p.i));
  for (let i = 0; i < A.length; i++) {
    if (matchedA.has(i) || !A[i].phone) continue;
    const j = B.findIndex((q, k) => !usedB.has(k) && q.phone === A[i].phone);
    if (j >= 0) { usedB.add(j); pairs.push({ i, j, score: 0.5, samePhone: true }); matchedA.add(i); }
  }

  for (const p of pairs) {
    const x = A[p.i], y = B[p.j];
    const samePhone = !!x.phone && x.phone === y.phone;
    if (p.score === 1) {
      r.same.push(x.name);
      if (x.phone && y.phone && !samePhone) r.phoneDiff.push({ name: x.name, a: x.phone, b: y.phone });
    } else {
      r.spellDiff.push({ a: x.name || '（未写名）', b: y.name || '（未写名）', samePhone, pa: x.phone, pb: y.phone });
    }
  }
  r.onlyA = A.filter((_, i) => !pairs.some(p => p.i === i));
  r.onlyB = B.filter((_, j) => !usedB.has(j));

  // 云文档常把同一个人的第二个号码单独写一行（没有名字），
  // 这不是「多一个人」，而是「同一人写了多个号」，单独说明，别误报人数
  r.phoneExtra = [];
  const anonKeep = [];
  for (const p of r.onlyB) {
    if (p.name) { anonKeep.push(p); continue; }
    const owner = pairs.find(pr => A[pr.i].phone && A[pr.i].phone === p.phone);
    if (owner) {
      const x = A[owner.i], y = B[owner.j];
      r.phoneExtra.push({ name: x.name || y.name, main: y.phone, extra: p.phone });
      r.phoneDiff = r.phoneDiff.filter(d => !(d.name === x.name && d.b === y.phone));
    } else anonKeep.push(p);
  }
  r.onlyB = anonKeep;

  const nm = p => (p.name || '未写名') + (p.phone ? ` ${p.phone}` : '');
  const namedB = r.onlyB.filter(p => p.name);
  const namedA = r.onlyA.filter(p => p.name);
  const anonB = r.onlyB.filter(p => !p.name);
  const anonA = r.onlyA.filter(p => !p.name);

  // 一个都对不上 = 整体换人（不用再说多了少了，直接说换人更准）
  if (!r.same.length && !r.spellDiff.length) {
    r.state = 'diff';
    r.issues.push(`换人：站点表 ${A.map(nm).join('、')} ↔ 云文档 ${B.map(nm).join('、')}`);
    if (r.countA !== r.countB) r.issues.push(`人数也不同（站点表 ${r.countA} 人、云文档 ${r.countB} 人）`);
    r.note = `换人${r.countA !== r.countB ? `，人数 ${r.countA}↔${r.countB}` : ''}`;
    return r;
  }

  if (namedB.length) r.issues.push(`云文档多 ${namedB.length} 人：${namedB.map(nm).join('、')}（站点表里没有）`);
  if (namedA.length) r.issues.push(`云文档少 ${namedA.length} 人：${namedA.map(nm).join('、')}（站点表有）`);
  if (anonB.length) r.issues.push(`云文档还多写了 ${anonB.length} 个号码：${anonB.map(p => p.phone).join('、')}（没写是谁）`);
  if (anonA.length) r.issues.push(`站点表另有号码：${anonA.map(p => p.phone).join('、')}（云文档没写）`);
  for (const d of r.phoneDiff) r.issues.push(`电话不同：${d.name} ${d.a} ↔ ${d.b}`);
  for (const d of r.spellDiff) {
    r.issues.push(d.samePhone
      ? `姓名不同但同一个号：${d.a} ↔ ${d.b}（${d.pb || d.pa}）`
      : `姓名写法不同：${d.a} ↔ ${d.b}`);
  }
  for (const d of r.phoneExtra) r.issues.push(`${d.name} 云文档写了两个号：${d.main}、${d.extra}`);

  const bits = [];
  if (namedB.length) bits.push(`云文档多 ${namedB.length} 人`);
  if (namedA.length) bits.push(`云文档少 ${namedA.length} 人`);
  if (anonB.length) bits.push(`云文档多写 ${anonB.length} 个号码`);
  if (r.phoneDiff.length) bits.push(`电话不同 ${r.phoneDiff.length} 人`);
  if (r.spellDiff.length) bits.push(`姓名写法不同 ${r.spellDiff.length} 人`);
  if (r.phoneExtra.length) bits.push(`同人多号 ${r.phoneExtra.length} 人`);

  if (namedB.length && namedA.length) r.state = 'mixed';
  else if (namedB.length) r.state = 'moreCloud';
  else if (namedA.length) r.state = 'lessCloud';
  else if (r.phoneDiff.length) r.state = 'phone';
  else if (anonB.length) r.state = 'extraPhone';
  else if (r.spellDiff.length) r.state = 'rename';
  else if (r.phoneExtra.length) r.state = 'extraPhone';
  else r.state = 'same';
  // 多了少了 + 电话变了同时存在 → 归到 mixed，别把电话问题藏起来
  if (r.state !== 'mixed' && (namedA.length || namedB.length) && (r.phoneDiff.length || r.spellDiff.length)) r.state = 'mixed';
  r.note = bits.join('，') || '一致';
  return r;
}

/* ---------------- 全站通用政策 ----------------
   「首月免车电」「首月免车住」「前七天保底」这类一般全表都写，
   个别站点没写或写法不同才是要看的，所以先统计覆盖率再判定。
*/
/* 云文档里政策常常是一句话连着写，例如
     「首月车电住宿三免一，前七天保底300（首月可发放）」
   这句话里其实是两项政策：车电住宿优惠 + 七天保底。
   所以统计按「政策项」来，不按标点拆句；每项下面附上两侧原句，
   一眼能确认「云文档这句话对上了没有」，也不会把同一件事报两遍。 */
const POLICY_DEFS = [
  // 车电/住宿优惠有三种写法，都算同一项；分写法只是为了显示「怎么写法的」
  { key: '车电住宿优惠', subs: ['首月免车电', '首月免住宿', '满三免一'] },
  { key: '七天保底', subs: ['七天保底'] },
  { key: '无服务费', subs: ['无服务费'] }
];
const GLOBAL_KEYS = POLICY_DEFS.map(d => d.key);

// 逐句扫，返回 Map<子项, [原句…]>：既知道有没有，也知道原文怎么写的
function globalPolicyDetail(text) {
  const hits = new Map();
  // 原句给人读，去掉「1.」「3：」这种编号和半个括号
  const clean = s => String(s).replace(/^\s*(?:\d{1,2}|[①②③④⑤])[.、．)：:）]\s*/, '')
    .replace(/[（(][^）)]*$/, '').trim();
  const add = (sub, clause) => {
    const txt = clean(clause);
    if (!txt) return;
    const arr = hits.get(sub) || [];
    if (!arr.includes(txt)) arr.push(txt);
    hits.set(sub, arr);
  };
  const t = String(text || '');
  const clauses = t.split(/[，,；;。！!\n\r｜|]+/).map(s => s.trim()).filter(Boolean);
  for (const c of clauses) {
    // 「首月车电住宿三免一」是干满三个月免一个月，不是首月免费，别混为一谈
    const sanMian = /三\s*免\s*一|3\s*免\s*1/.test(c);
    if (!sanMian && !/(不享受|不提供|不含|没有|无)\s*首月/.test(c) &&
      /首月|第一个月|入职当月/.test(c) && /免|免费/.test(c)) {
      if (/车电|电车|车辆|车子|车/.test(c)) add('首月免车电', c);
      if (/住宿|宿舍|住宿费|住/.test(c)) add('首月免住宿', c);
    }
    if (/(?:前\s*)?[7七]\s*天\s*保底|保底\s*[7七]\s*天/.test(c)) add('七天保底', c);
    if (sanMian) add('满三免一', c);
    if (/无服务费|不收服务费|服务费\s*[:：]?\s*0/.test(c)) add('无服务费', c);
  }
  return hits;
}

function globalPolicyHits(text) {
  return [...globalPolicyDetail(text).keys()];
}

// 命中某一政策项（「首月免车电 / 首月免住宿 / 满三免一」任一种写法都算「车电住宿优惠」）
function hasPolicy(gmap, key) {
  const def = POLICY_DEFS.find(d => d.key === key);
  if (!def) return gmap.has ? gmap.has(key) : false;
  if (gmap.has) return def.subs.some(k => gmap.has(k));
  return def.subs.some(k => (gmap || []).includes(k));
}

/* ---------------- 政策整句（原文） ----------------
   逐项统计只回答「有没有这一项」，回答不了「原文那一整句写没写全」。
   云文档常把两件事写在一句里：
     「首月车电住宿三免一，前七天保底300（首月可发放，三月内提交离职扣回）」
   所以这里按「句」切（只切 。；换行，不切逗号），把整句原样留给核对人员看，
   括号里的补充说明（首月可发放、三月内离职扣回）也一起保留。
*/
const POLICY_SENT_RE = /三\s*免\s*一|3\s*免\s*1|保底|服务费|首月|第一个月|入职当月|满\s*[3三]\s*个月/;
function policySentences(text) {
  return String(text || '')
    // 站点表是多列拼起来的（列间用 ｜），所以 ｜ 也当分隔符；括号内的顿号逗号不动
    .split(/[。；;！!\n\r｜|]+/)
    .map(s => s.replace(/\s+/g, ' ').trim())
    // 去掉「3：」「1.」「①」这类编号
    .map(s => s.replace(/^(?:\d{1,2}|[①②③④⑤⑥⑦⑧⑨⑩])[.、．)：:）]\s*/, ''))
    .map(s => s.replace(/^[；,，、\s]+|[；,，、\s]+$/g, ''))
    .filter(s => s.length > 2 && POLICY_SENT_RE.test(s));
}

// 按逗号切小句，但括号里的逗号不切（「前七天保底300（首月可发放，三月内提交离职扣回）」要留整段）
function splitClauses(s) {
  const out = [];
  let cur = '', depth = 0;
  for (const ch of String(s || '')) {
    if (ch === '（' || ch === '(') depth++;
    else if (ch === '）' || ch === ')') depth = Math.max(0, depth - 1);
    if ((ch === '，' || ch === ',') && depth === 0) { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  if (cur) out.push(cur);
  return out.map(x => x.trim()).filter(Boolean);
}

// 从整句里挑出「说这件事」的那一句，用于「云文档该补什么」
function sentenceOf(sentences, re) {
  return (sentences || []).filter(s => re.test(s));
}

/* ---------------- 站点端补贴汇总成一段话 ----------------
   云文档是一整段话，站点表是一列一个字段；对读前先把站点端也捏成同样的一段话。
*/
const PARA_ORDER = ['履约补贴', '重量补贴', '距离补贴', '全勤', '留存', '保底', '车电', '住宿'];

function subsidyParagraph(sub) {
  const bits = [];
  const t = (sub && sub.tiers) || [];
  if (sub && sub.unitPaused) bits.push('单价 暂停');
  else if (t.length) bits.push(`单价 ${tierText(t)}`);
  else if (sub && sub.units && sub.units.length) bits.push(`单价 ${sub.units.join('/')} 元/单`);

  const items = ((sub && sub.items) || []).slice()
    .sort((a, b) => (PARA_ORDER.indexOf(a.key) + 1 || 99) - (PARA_ORDER.indexOf(b.key) + 1 || 99));
  for (const i of items) {
    if (i.cat === '每单') {
      bits.push(`${i.key} ${i.ruleText || (i.amount + ' 元/单')}`);
    } else if (i.cat === '扣费') {
      // 车电/住宿是每月从工资里扣的，标「扣」字，避免被当成补贴加进去；区间照原样写
      bits.push(`${i.key} ${amtText(i)} 元（扣）`);
    } else {
      bits.push(`${i.key} ${amtText(i)} 元`);
    }
  }
  return bits.join('；');
}

/* ---------------- 逐站政策标记 ----------------
   每一项给出「站点表有没有 / 云文档有没有」，并算出「云文档该补哪一句」，
   这样列表里能直接看标记，修订清单里能直接复制粘贴。
*/
const POLICY_SHORT = {
  '车电住宿优惠': '三免一',
  '七天保底': '保底',
  '无服务费': '服务费'
};
const POLICY_CLAUSE_RE_OF = {
  '车电住宿优惠': /三\s*免\s*一|3\s*免\s*1|首月|第一个月|入职当月|满\s*[3三]\s*个月/,
  '七天保底': /保底/,
  '无服务费': /服务费/
};

function policyClauseOf(gmap, key) {
  const def = POLICY_DEFS.find(d => d.key === key);
  const subs = def ? def.subs : [key];
  for (const k of subs) {
    const arr = gmap && gmap.get ? gmap.get(k) : null;
    if (arr && arr.length) return arr[0];
  }
  return '';
}

function policyMarkOf(gSite, gCloud, s, c) {
  const siteSent = policySentences([siteText(s), s.unitText].filter(Boolean).join('；'));
  const cloudSent = c ? policySentences([siteText(c), c.unitText].filter(Boolean).join('；')) : [];
  const items = POLICY_DEFS.map(def => {
    const a = hasPolicy(gSite, def.key);
    const b = !!c && hasPolicy(gCloud, def.key);
    return {
      key: def.key,
      short: POLICY_SHORT[def.key] || def.key,
      a, b,
      state: a && b ? 'both' : a ? 'onlySite' : b ? 'onlyCloud' : 'none'
    };
  });
  const missCloud = items.filter(i => i.a && !i.b).map(i => i.key);
  const missSite = items.filter(i => !i.a && i.b).map(i => i.key);
  // 云文档要补的原文：只补缺的那一小句（不然整句粘过去会和已有的重复）
  // 两项都缺 → 整句原样；只缺一项 → 从句子里挑出说这件事的那一小句（括号说明跟着它走）
  const pick = keys => {
    const out = [];
    const push = t => { const s = String(t || '').trim(); if (s && !out.includes(s)) out.push(s); };
    // 云文档已经写了的那几项，这次不要再补一遍（否则会把已有的保底重复写进去）
    const done = items.filter(i => i.b).map(i => POLICY_CLAUSE_RE_OF[i.key]).filter(Boolean);
    for (const k of keys) {
      const clauseRe = POLICY_CLAUSE_RE_OF[k] || POLICY_SENT_RE;
      let hit = false;
      for (const sent of siteSent) {
        if (!clauseRe.test(sent)) continue;
        const parts = splitClauses(sent);
        // 判断「这一小句讲的是哪件事」只看括号前的主句，
        // 否则「前七天保底300（首月可发放…）」会被误当成「首月免」而漏掉
        const headOf = x => String(x).split(/[（(]/)[0];
        const keep = parts.filter(x => clauseRe.test(headOf(x)) && !done.some(re => re.test(headOf(x))));
        if (keep.length) { keep.forEach(push); hit = true; }
        else if (parts.length === 1) { push(sent); hit = true; }
      }
      if (!hit) {
        const fb = policyClauseOf(gSite, k);
        if (fb) push(fb);
      }
    }
    return out.join('；');
  };
  return {
    items,
    missCloud,
    missSite,
    suggest: missCloud.length ? pick(missCloud) : '',
    siteRaw: siteSent,
    cloudRaw: cloudSent,
    carDorm: { a: items[0].a, b: items[0].b },
    keep7: { a: items[1].a, b: items[1].b }
  };
}

/* ---------------- 主比对 ---------------- */
function siteText(site) {
  return [site.policy, site.extra, site.dorm, site.ins, site.other, site.perf, site.weight, site.dist, site.full, site.keep, site.carElec]
    .filter(Boolean).join(' ｜ ');
}

/**
 * 解析失败时给一句「到底看到了什么」，比只报「没解析到站点」有用得多。
 * 输出示例：该文件的工作表为「南昌小象超市薪资体系」，首个表头是「岗位 / 薪资 / 备注」。
 */
async function describeFile(file) {
  try {
    const wb = await loadWorkbook(file);
    const sheets = wb.worksheets.filter(w => !/^(wpsreserved|cellimg)/i.test(String(w.name || '')));
    let head = '';
    for (const ws of sheets) {
      for (let r = 1; r <= Math.min(8, ws.rowCount); r++) {
        const vals = [];
        ws.getRow(r).eachCell({ includeEmpty: false }, (c, i) => { if (i <= 10) vals.push(cellText(c).trim()); });
        const filled = vals.filter(Boolean);
        if (filled.length >= 3) { head = `「${ws.name}」的表头是「${filled.slice(0, 5).join(' / ')}」`; break; }
      }
      if (head) break;
    }
    return `该文件的工作表为「${sheets.map(w => w.name).slice(0, 4).join('、')}」${head ? '，' + head : ''}。`;
  } catch (_) {
    return '';
  }
}

async function safeReadSites(file) {
  try { return { rows: await readSites(file) }; }
  catch (e) { return { err: (e && e.message) || String(e) }; }
}

async function compare(fileA, fileB, options = {}, onProgress) {
  const say = (p, t) => { if (typeof onProgress === 'function') { try { onProgress(p, t); } catch (_) {} } };
  say(3, '正在读取站点表与云文档，解析站点…');
  const [ra, rb] = await Promise.all([safeReadSites(fileA), safeReadSites(fileB)]);
  // 文件本身读不出来（损坏、改了后缀、.et 之类）时，直接说清楚，别报「没解析到站点」
  if (ra.err) throw new Error('读取站点自查表失败：文件可能不是有效的 Excel / CSV。' + ra.err);
  if (rb.err) throw new Error('读取云文档失败：文件可能不是有效的 Excel / CSV。' + rb.err);
  const sites = ra.rows, clouds = rb.rows;
  const refMonth = Number(options.month) || (new Date().getMonth() + 1);

  if (!sites.length) {
    const diag = await describeFile(fileA);
    // 左边为空、右边却有站点：多半是两份表放反了，直接点出来，比只说「没解析到」有用
    const hint = clouds.length
      ? `右侧能解析出 ${clouds.length} 个站点，两份表可能放反了。`
      : '这份文件看起来不是站点信息表。';
    throw new Error('站点自查表里没解析到任何站点（需含「地址」与「单价/薪资」表头）。'
      + (diag ? ' ' + diag : '') + ' ' + hint);
  }
  if (!clouds.length) {
    const diag = await describeFile(fileB);
    const hint = sites.length
      ? `左侧能解析出 ${sites.length} 个站点，请把云文档导出表放在右侧。`
      : '这份文件里没有地址列。';
    throw new Error('云文档里没解析到任何站点：需要「地址」列或「站点名称」列。'
      + (diag ? ' ' + diag : '') + ' ' + hint);
  }

  say(20, `读取完成：站点表 ${sites.length} 个站点，云文档 ${clouds.length} 行，正在配对…`);
  const threshold = Number(options.threshold) || 0.5;
  const matched = matchAll(sites, clouds, threshold);
  // 站名一个都没对上时，按顺序临时配对：先让人看到「已有项目」的差异，
  // 同时在结果里明确标注是临时配对，由核对者确认是不是同一站点
  let orderPaired = 0;
  if (!matched.size && sites.length && clouds.length) {
    const n = Math.min(sites.length, clouds.length);
    for (let i = 0; i < n; i++) matched.set(i, { cloud: clouds[i], score: 0, order: true });
    orderPaired = n;
  }
  const usedCloud = new Set([...matched.values()].map(m => m.cloud.row + '@' + m.cloud.sheet));

  say(30, `已配对 ${matched.size} 组，正在逐站核对单价、首月、补贴与政策…`);
  const rows = [];
  for (let i = 0; i < sites.length; i++) {
    const s = sites[i];
    say(32 + Math.round((i / Math.max(1, sites.length)) * 50), `正在核对 ${s.name || '站点'}（${i + 1}/${sites.length}）…`);
    const hit = matched.get(i) || null;
    const c = hit ? hit.cloud : null;
    const sub = collectSubsidy(s, refMonth);
    const cloudSub = c ? collectSubsidy(c, refMonth) : { items: [], fixed: [], deductions: [], perOrder: [], fixedTotal: 0, deductTotal: 0, deductTotalMax: 0, deductText: '0', perOrderTotal: 0, units: [] };

    // 首月政策单列核对：只看首月单价数字，不跟阶梯单价混在一起
    const firstText = a => [a && a.policy, a && a.unitText, a && a.extra].filter(Boolean).join(' ｜ ');
    const fA = extractFirstMonth(firstText(s));
    const fB = c ? extractFirstMonth(firstText(c)) : null;
    const firstState = !c ? 'noPair'
      : (fA === null && fB === null) ? 'bothEmpty'
        : (fA === null || fB === null) ? 'missing'
          : (Math.abs(fA - fB) < 0.005) ? 'same' : 'diff';
    const firstCmp = {
      state: firstState,
      a: fA === null ? '' : fA + ' 元/单',
      b: fB === null ? '' : fB + ' 元/单'
    };

    // 名称：配对本身已证明是同一站，名称写法差异只作为提示
    const nameCmp = !c ? { state: 'noPair', score: 0 }
      : (hit && hit.order) ? { state: 'order', score: 0 }
        : (normText(s.name) === normText(c.name) ? { state: 'same', score: 1 }
          : (hit.score >= 0.9 ? { state: 'same', score: hit.score } : { state: 'near', score: hit.score }));

    // 有一侧没写地址（例如「一个 sheet 一个站点」的薪资体系表）：跳过地址核对，
    // 只比表里真正写了的项目，别把「未写地址」算成差异
    const addrCmp = !c ? { state: 'noPair', score: 0 }
      : (!s.address || !c.address) ? { state: 'skip', score: 0 }
        : addrCompare(s.address, c.address, s.name);

    // 单价：先比阶梯（边界+单价），两边都没阶梯才退回比单值数组。
    // 阶梯边界不同＝同单量到手工资不同，即使单价数字一样也算硬冲突。
    const unitA = sub.units, unitB = cloudSub.units;
    const tA = sub.tiers, tB = cloudSub.tiers;
    const within = (one, arr) => arr.length > 1 && one >= Math.min(...arr) - 0.05 && one <= Math.max(...arr) + 0.05;
    let unitState, unitReason = '', unitPayDiffs = [];
    if (!c) unitState = 'noPair';
    else if (sub.unitPaused) { unitState = 'diff'; unitReason = 'paused'; }
    else if (tA.length && tB.length) {
      // 都写了阶梯：按「同一单量算出来的钱」比，比字符串比对更接近事实
      const tp = tierPayCompare(tA, tB);
      unitState = tp.state;
      unitReason = tp.reason;
      unitPayDiffs = tp.diffs;
    }
    else if (!unitA.length || !unitB.length) unitState = 'missing';
    else if (JSON.stringify(unitA) === JSON.stringify(unitB)) unitState = 'same';
    else if (unitA.length === 1 && within(unitA[0], unitB)) unitState = 'near';
    else if (unitB.length === 1 && within(unitB[0], unitA)) unitState = 'near';
    else { unitState = 'diff'; unitReason = 'price'; }

    const unitCmp = {
      state: unitState,
      reason: unitReason,                       // tier=档位不同 / price=单价不同 / paused=站点暂停 / ''=相同
      a: sub.unitPaused ? '暂停' : tierText(tA),
      b: tierText(tB),
      brief: unitReason === 'paused' ? '站点表写「单价政策暂停」'
        : unitReason === 'tier' ? tierBoundBrief(tA, tB) : '',
      wage: unitReason === 'tier' ? tierWageNote(tA, tB, unitPayDiffs) : '',
      tierA: tA, tierB: tB
    };

    // 补贴：逐项比（同名项金额不同才算不一致；云文档漏写的项单独提示）
    const subCmp = c ? subsidyCompare(sub, cloudSub)
      : { state: 'noPair', overlap: [], onlyA: [], onlyB: [], valDiff: [] };
    const perCmp = c ? perOrderCompare(sub, cloudSub) : { hard: [], soft: [], missing: [] };
    if (perCmp.hard.length) {
      subCmp.valDiff = (subCmp.valDiff || []).concat(
        perCmp.hard.map(h => ({ key: h.key, a: h.a, b: h.b, perOrder: true }))
      );
      subCmp.state = 'diff';
    }
    const subState = subCmp.state;

    const policyCmp = c ? policyCompare(siteText(s), siteText(c)) : { state: 'noPair', score: 0 };

    // 站长：谁在管这个站、电话对不对、有没有换人
    const staffCmp = c ? staffCompare(staffSource(s.contact, s.phone), staffSource(c.contact, c.phone))
      : { state: 'noPair', a: [], b: [], onlyA: [], onlyB: [], same: [], phoneDiff: [] };
    // 空的时候把行号带出来：核对的人能直接翻到那一行确认是「真没写」还是「配错行」
    if (c && staffCmp.state === 'cloudEmpty') staffCmp.note = `云文档第 ${c.row} 行站长格为空，站点表写了 ${staffCmp.a.length} 人`;
    if (c && staffCmp.state === 'siteEmpty') staffCmp.note = `站点表第 ${s.row} 行站长格为空，云文档写了 ${staffCmp.b.length} 人`;

    // 通用政策命中（是否「全站通用」在最后统一判定）；同时留原句，界面上给人看
    const gSite = globalPolicyDetail([siteText(s), s.unitText].filter(Boolean).join(' ｜'));
    const gCloud = c ? globalPolicyDetail([siteText(c), c.unitText].filter(Boolean).join(' ｜')) : new Map();

    // 站长结论直接用比对结果里算好的 note（云文档多 2 人 / 电话不同 1 人 这种），
    // 不再用笼统的「有变动」——「多了还是少了还是变了」要能一眼看出来
    const STAFF_VERDICT = {
      diff: '站长换人', moreCloud: '云文档多写站长', lessCloud: '云文档少写站长',
      mixed: '站长人数有增减', phone: '站长电话不一致', rename: '站长姓名写法不同',
      extraPhone: '站长号码多写',
      siteEmpty: '站点表未写站长', cloudEmpty: '云文档未写站长', bothEmpty: '两侧都没写站长',
      siteUnparsed: '站点表有字未识别出人', cloudUnparsed: '云文档有字未识别出人', bothUnparsed: '两侧有字未识别出人'
    };
    const staffNote = c ? (STAFF_VERDICT[staffCmp.state] || '') : '';

    const checks = [
      { key: 'name', label: '站点名称', state: nameCmp.state, score: nameCmp.score },
      { key: 'addr', label: '站点位置', state: addrCmp.state, score: addrCmp.score },
      { key: 'unit', label: '单价', state: unitState, score: unitState === 'same' ? 1 : 0, reason: unitReason },
      { key: 'first', label: '首月单价', state: firstState, score: firstState === 'same' ? 1 : 0 },
      { key: 'subsidy', label: '补贴合计', state: subState, score: subState === 'same' ? 1 : 0 },
      { key: 'policy', label: '政策', state: policyCmp.state, score: policyCmp.score },
      { key: 'staff', label: '站长', state: staffCmp.state === 'same' ? 'same' : ['siteEmpty', 'cloudEmpty', 'bothEmpty', 'siteUnparsed', 'cloudUnparsed', 'bothUnparsed'].includes(staffCmp.state) ? staffCmp.state : 'near', score: staffCmp.state === 'same' ? 1 : 0 }
    ];
    // 只有「单价/补贴金额明确冲突」算硬差异；一边没写、表述不同都只提示，不判红
    const HARD_KEYS = ['unit', 'first', 'subsidy'];
    const hard = checks.filter(x => HARD_KEYS.includes(x.key) && x.state === 'diff').length;
    const softKeys = checks.filter(x => !HARD_KEYS.includes(x.key) && x.key !== 'staff' && !['same', 'skip', 'order', 'bothEmpty'].includes(x.state));
    const missSoft = checks.filter(x => HARD_KEYS.includes(x.key) && ['missing', 'cloudEmpty', 'siteEmpty'].includes(x.state));
    const missSubsidy = (subCmp.onlyA ? subCmp.onlyA.length : 0) +
      perCmp.missing.filter(m => m.side === 'cloud').length;
    let verdict, verdictLevel;
    if (!c) { verdict = '未匹配'; verdictLevel = 'none'; }
    else if (hard > 0) {
      if (hard === 1 && unitReason === 'paused') verdict = '站点单价暂停';
      else if (hard === 1 && firstState === 'diff') verdict = '首月单价不一致';
      else if (hard === 1 && unitState === 'diff' && unitReason === 'tier') verdict = '单价阶梯不一致';
      else if (hard === 1 && perCmp.hard.length) verdict = `${perCmp.hard[0].key}不一致`;
      else verdict = `${hard} 项不一致`;
      verdictLevel = 'bad';
    }
    else if (missSubsidy > 0) { verdict = `云文档缺 ${missSubsidy} 项补贴`; verdictLevel = 'warn'; }
    else if (missSoft.length) { verdict = `有 ${missSoft.length} 项未写`; verdictLevel = 'warn'; }
    else if (staffNote) { verdict = staffNote; verdictLevel = 'warn'; }
    else if (softKeys.length) { verdict = `${softKeys.length} 项表述不同`; verdictLevel = 'warn'; }
    else { verdict = '一致'; verdictLevel = 'ok'; }

    rows.push({
      site: {
        sheet: s.sheet, row: s.row, name: s.name, area: s.area,
        address: s.address, unitText: s.unitText, priceAfter: s.priceAfter,
        policy: s.policy, dorm: s.dorm, ins: s.ins, other: s.other,
        perf: s.perf, weight: s.weight, dist: s.dist,
        full: s.full, keep: s.keep, carElec: s.carElec,
        gap: s.gap, contact: s.contact, phone: s.phone, extra: s.extra
      },
      cloud: c ? {
        sheet: c.sheet, row: c.row, name: c.name + (c.alias && !String(c.name || '').includes(c.alias) ? `（${c.alias}）` : ''), area: c.area, alias: c.alias,
        headerRow: c.headerRow, header: c.header, cols: c.cols,
        address: c.address, unitText: c.unitText, policy: c.policy,
        dorm: c.dorm, ins: c.ins, perf: c.perf, weight: c.weight, dist: c.dist,
        carElec: c.carElec, full: c.full, keep: c.keep, other: c.other,
        contact: c.contact, phone: c.phone, extra: c.extra
      } : null,
      matchBy: c ? (hit.score >= 0.99 ? '名称精确' : hit.score >= 0.8 ? '名称包含' : '名称相似 ' + Math.round(hit.score * 100) + '%') : '',
      subsidy: sub,
      cloudSubsidy: cloudSub,
      subsidyCmp: subCmp,
      perCmp,
      cloudUnit: unitB,
      unitCmp,
      firstCmp,
      staffCmp,
      // 站点端把各列捏成一段话，方便和云文档那段话直接对读
      paragraph: subsidyParagraph(sub),
      cloudParagraph: subsidyParagraph(cloudSub),
      global: {
        site: [...gSite.keys()], cloud: [...gCloud.keys()],
        siteClause: Object.fromEntries(gSite), cloudClause: Object.fromEntries(gCloud)
      },
      // 原句整句 + 两项组合标记：核对人员要的是「这站原文写全了没有、云文档缺哪一句」
      policyRaw: {
        site: policySentences([siteText(s), s.unitText].filter(Boolean).join('；')),
        cloud: c ? policySentences([siteText(c), c.unitText].filter(Boolean).join('；')) : []
      },
      policyMark: policyMarkOf(gSite, gCloud, s, c),
      policyDetail: policyCmp,
      checks,
      badCount: hard,
      softCount: softKeys.length,
      verdict,
      verdictLevel
    });
  }

  // 全站通用政策：过半站点都写 = 「针对所有站点」，不再逐行提示；
  // 个别站点没写/写法不同，单独列出来点名。
  // 一个「政策项」可能对应原文里的几种写法（车电住宿：首月免车电 / 首月免住宿 / 满三免一），
  // 命中任一写法就算这一项有，分写法只用来展示「两边是怎么写的」。
  const paired = rows.filter(r => r.cloud);
  const globalPolicy = [];
  for (const def of POLICY_DEFS) {
    if (!paired.length) break;
    const has = (r, side) => def.subs.some(k => (r.global[side] || []).includes(k));
    const inSite = paired.filter(r => has(r, 'site'));
    const inCloud = paired.filter(r => has(r, 'cloud'));
    const siteRate = inSite.length / paired.length;
    const cloudRate = inCloud.length / paired.length;
    if (Math.max(siteRate, cloudRate) < 0.5) continue;
    const base = siteRate >= cloudRate ? 'site' : 'cloud';
    const baseCount = base === 'site' ? inSite.length : inCloud.length;
    // 一边整表都没写 → 属于「整体漏了」，不要刷 45 条例外
    const absentSide = cloudRate === 0 ? 'cloud' : siteRate === 0 ? 'site' : '';
    // 两侧各自「没写」的站点名单：界面要能直接答「哪些站没有」
    const missOf = side => paired
      .filter(r => !has(r, side))
      .map(r => ({ name: r.site.name, row: r.site.row, cloudName: r.cloud.name, cloudRow: r.cloud.row }));

    const outliers = absentSide ? []
      : paired
        .filter(r => !has(r, base))
        .map(r => ({ name: r.site.name, row: r.site.row, cloudName: r.cloud.name, cloudRow: r.cloud.row }));

    // 写法分布 + 原句样本：界面上写「云文档：首月车电住宿三免一，前七天保底300」这种
    const variantsOf = side => {
      const out = {};
      def.subs.forEach(k => {
        const n = paired.filter(r => (r.global[side] || []).includes(k)).length;
        if (n) out[k] = n;
      });
      return out;
    };
    const samplesOf = side => {
      const bag = [];
      for (const r of paired) {
        const m = (r.global[side + 'Clause'] || {});
        for (const k of def.subs) {
          for (const s of (m[k] || [])) {
            const txt = String(s).trim();
            if (txt && !bag.includes(txt)) bag.push(txt);
          }
        }
        if (bag.length >= 3) break;
      }
      return bag.slice(0, 3);
    };

    // 整句原文：括号里的补充说明（首月可发放 / 三月内离职扣回）一并留着
    const rawOf = side => {
      const bag = [];
      for (const r of paired) {
        for (const s of ((r.policyRaw && r.policyRaw[side]) || [])) {
          if (s && !bag.includes(s)) bag.push(s);
        }
        if (bag.length >= 3) break;
      }
      return bag.slice(0, 3);
    };

    globalPolicy.push({
      key: def.key,
      label: def.label || def.key,
      siteCount: inSite.length,
      cloudCount: inCloud.length,
      siteRate, cloudRate,
      base, baseCount,
      total: paired.length,
      allSite: siteRate >= 0.999,
      allCloud: cloudRate >= 0.999,
      level: baseCount / paired.length >= 0.85 ? 'all' : baseCount / paired.length >= 0.6 ? 'most' : 'half',
      // 两侧覆盖率差得多（>=30 个百分点）→ 说明有一边基本没写，别只挂「全站通用」让人误会
      gapSide: Math.abs(siteRate - cloudRate) >= 0.3 ? (base === 'site' ? 'cloud' : 'site') : '',
      absentSide,
      outliers,
      siteVariants: variantsOf('site'),
      cloudVariants: variantsOf('cloud'),
      siteSamples: samplesOf('site'),
      cloudSamples: samplesOf('cloud'),
      siteRaw: rawOf('site'),
      cloudRaw: rawOf('cloud'),
      missSite: missOf('site'),
      missCloud: missOf('cloud'),
      text: `${base === 'site' ? '站点表' : '云文档'} ${baseCount}/${paired.length} 站都写`
    });
  }

  /* 两项组合：原文常写成一句「首月车电住宿三免一，前七天保底300」，
     逐项看会漏掉「只给了三免一、没给保底」这种情况，所以再按组合分四类点名。 */
  const comboBuckets = side => {
    const out = { both: [], onlyCar: [], onlyKeep: [], none: [] };
    for (const r of paired) {
      const car = hasPolicy(r.global[side], '车电住宿优惠');
      const keep = hasPolicy(r.global[side], '七天保底');
      const k = car && keep ? 'both' : car ? 'onlyCar' : keep ? 'onlyKeep' : 'none';
      out[k].push({
        name: r.site.name, row: r.site.row,
        cloudName: r.cloud.name, cloudRow: r.cloud.row,
        text: ((r.policyRaw && r.policyRaw[side]) || []).join('；')
      });
    }
    return out;
  };
  let policyCombo = null;
  if (paired.length) {
    const pickRaw = side => {
      const cnt = new Map();
      for (const r of paired) {
        for (const s of ((r.policyRaw && r.policyRaw[side]) || [])) {
          if (!/三\s*免\s*一|3\s*免\s*1/.test(s)) continue;
          if (!/[7七]\s*天\s*保底|保底/.test(s)) continue;   // 要整句同时含两项才是「原文那句」
          cnt.set(s, (cnt.get(s) || 0) + 1);
        }
      }
      const arr = [...cnt.entries()].sort((a, b) => b[1] - a[1]);
      return arr.length ? arr[0][0] : '';
    };
    const siteB = comboBuckets('site');
    const cloudB = comboBuckets('cloud');
    // 云文档漏写统计（按项目分）：只缺保底 / 只缺三免一 / 两项都缺
    let carOnly = 0, keepOnly = 0, both = 0;
    for (const r of paired) {
      const mc = (r.policyMark && r.policyMark.missCloud) || [];
      if (!mc.length) continue;
      const car = mc.includes('车电住宿优惠'), keep = mc.includes('七天保底');
      if (car && keep) both++; else if (keep) keepOnly++; else if (car) carOnly++;
    }
    policyCombo = {
      key: '车电住宿优惠+七天保底',
      label: '车电住宿优惠 + 七天保底',
      total: paired.length,
      // 最典型的整句原文，界面顶部直接展示，核对人员照着读就知道在核什么
      rawText: pickRaw('site') || pickRaw('cloud'),
      rawSite: pickRaw('site'),
      rawCloud: pickRaw('cloud'),
      site: siteB,
      cloud: cloudB,
      allSite: siteB.both.length === paired.length,
      allCloud: cloudB.both.length === paired.length,
      miss: { any: carOnly + keepOnly + both, carOnly, keepOnly, both }
    };
  }

  const unmatchedCloud = clouds
    .filter(c => !usedCloud.has(c.row + '@' + c.sheet))
    .map(c => ({ sheet: c.sheet, row: c.row, name: c.name, area: c.area, address: c.address }));

  // 两个站的站长互相对调（A 的站长跑到 B 的云文档、B 的跑到 A）→ 单看每一行都像「换人」，
  // 其实多半是云文档把两行写串了，这里直接点出来
  for (let i = 0; i < rows.length; i++) {
    const x = rows[i];
    if (!x.cloud || !x.staffCmp || x.staffCmp.state === 'same') continue;
    for (let j = i + 1; j < rows.length; j++) {
      const y = rows[j];
      if (!y.cloud || !y.staffCmp || y.staffCmp.state === 'same') continue;
      const nx = new Set(x.staffCmp.a.map(p => p.name).filter(Boolean));
      const ny = new Set(y.staffCmp.a.map(p => p.name).filter(Boolean));
      const cx = new Set(x.staffCmp.b.map(p => p.name).filter(Boolean));
      const cy = new Set(y.staffCmp.b.map(p => p.name).filter(Boolean));
      if (!nx.size || !ny.size || !cx.size || !cy.size) continue;
      const incl = (a, b) => [...a].every(n => b.has(n));
      if (incl(nx, cy) && incl(ny, cx)) {
        x.staffCmp.swapWith = y.site.name;
        y.staffCmp.swapWith = x.site.name;
        x.staffCmp.issues.push(`疑似与「${y.site.name}」对调：两站站长正好互换`);
        y.staffCmp.issues.push(`疑似与「${x.site.name}」对调：两站站长正好互换`);
      }
    }
  }

  say(86, '逐站核对完成，正在汇总政策与差异统计…');
  const staffRows = rows.filter(r => r.cloud && r.staffCmp);
  const has = (...st) => staffRows.filter(r => st.includes(r.staffCmp.state)).length;
  // 多写/少写只在「至少认出一个同名站长」的站里算，整体换人的站不参与（否则每站都会被算成多写+少写）
  const staffMatched = staffRows.filter(r => !['diff', 'siteEmpty', 'cloudEmpty', 'bothEmpty', 'siteUnparsed', 'cloudUnparsed', 'bothUnparsed'].includes(r.staffCmp.state));
  const summary = {
    站点总数: sites.length,
    云文档行数: clouds.length,
    已匹配: rows.filter(r => r.cloud).length,
    未匹配: rows.filter(r => !r.cloud).length,
    完全一致: rows.filter(r => r.cloud && r.badCount === 0 && r.softCount === 0).length,
    有差异: rows.filter(r => r.cloud && r.badCount > 0).length,
    待确认: rows.filter(r => r.cloud && r.badCount === 0 && r.softCount > 0).length,
    云文档多余行: unmatchedCloud.length,
    按序配对: orderPaired,
    站长一致: has('same'),
    站长换人: has('diff'),
    站长多写: staffMatched.filter(r => r.staffCmp.onlyB.some(p => p.name)).length,
    站长少写: staffMatched.filter(r => r.staffCmp.onlyA.some(p => p.name)).length,
    站长多号: staffMatched.filter(r => r.staffCmp.onlyB.some(p => !p.name) || (r.staffCmp.phoneExtra || []).length).length,
    站长电话不同: staffMatched.filter(r => (r.staffCmp.phoneDiff || []).length).length,
    站长未写: has('siteEmpty', 'cloudEmpty', 'bothEmpty'),
    站长待核原文: has('siteUnparsed', 'cloudUnparsed', 'bothUnparsed'),
    站长待核: staffRows.filter(r => !['same', 'diff'].includes(r.staffCmp.state)).length,
    通用政策: globalPolicy.length,
    政策例外站: globalPolicy.reduce((a, g) => a + g.outliers.length, 0),
    政策缺项站: rows.filter(r => r.cloud && r.policyMark && r.policyMark.missCloud.length).length
  };
  summary['存在差异'] = summary['有差异'];      // 兼容旧界面字段名
  summary['需核对'] = summary['有差异'] + summary['待确认'];

  say(96, '正在生成对比结果…');
  return {
    ok: true,
    meta: { fileA, fileB, month: refMonth, season: refMonth >= 11 || refMonth <= 2 ? '冬季' : '夏季', orderPaired },
    summary,
    rows,
    globalPolicy,
    policyCombo,
    unmatchedCloud
  };
}

/* ---------------- 导出 ---------------- */
const STAFF_STATE = {
  same: '一致', moreCloud: '云文档多人', lessCloud: '云文档少人', mixed: '人数有增减',
  phone: '电话不同', rename: '姓名不同', extraPhone: '多写号码', diff: '换人',
  siteEmpty: '站点表未写', cloudEmpty: '云文档未写', bothEmpty: '均未写', noPair: '未配对',
  siteUnparsed: '站点表有字未识别', cloudUnparsed: '云文档有字未识别', bothUnparsed: '两侧都有字未识别'
};
const STATE_TEXT = {
  same: '一致', near: '相近', contain: '部分一致', diff: '不一致',
  missing: '未写', cloudEmpty: '云文档未写', siteEmpty: '站点表未写',
  noPair: '未匹配', bothEmpty: '均未写'
};

// 一行字说明这个站两项政策在两边各有没有：
// 「站点表 三免一/首月免✓ 七天保底✓｜云文档 三免一/首月免✓ 七天保底✗｜缺：七天保底」
function policyCellOf(r) {
  const pm = r.policyMark;
  if (!pm || !pm.items || !pm.items.length) return '';
  const car = pm.items[0], keep = pm.items[1];
  const one = (side) => `${car.short}${car[side] ? '✓' : '✗'} ${keep.short}${keep[side] ? '✓' : '✗'}`;
  const miss = (pm.missCloud || []).length ? `｜缺：${pm.missCloud.map(k => POLICY_SHORT[k] || k).join('、')}` : '';
  return `站点表 ${one('a')}｜${r.cloud ? '云文档 ' + one('b') : '云文档未配对'}${miss}`;
}

async function exportReport(result, outputPath) {
  const wb = new ExcelJS.Workbook();
  wb.creator = '人事数据核对工作台';
  const setStyle = (cell, patch) => { cell.style = Object.assign({}, cell.style, patch); };
  const head = ws => {
    for (let c = 1; c <= ws.columnCount; c++) {
      setStyle(ws.getRow(1).getCell(c), {
        font: { bold: true, color: { argb: 'FFFFFFFF' } },
        fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A73E8' } }
      });
    }
    ws.views = [{ state: 'frozen', ySplit: 1 }];
  };

  const ws = wb.addWorksheet('站点综合对比');
  ws.columns = [
    { header: '站点表名称', width: 30 }, { header: '云文档名称', width: 22 },
    { header: '站点名称', width: 10 }, { header: '站点位置', width: 10 },     { header: '单价', width: 12 },
    { header: '阶梯差异', width: 30 },
    { header: '补贴合计', width: 10 }, { header: '政策', width: 10 }, { header: '结论', width: 16 },
    { header: '站点表位置', width: 20 }, { header: '云文档位置', width: 22 },
    { header: '单价对照', width: 46 }, { header: '补贴构成', width: 44 },
    { header: '站点端补贴汇总', width: 58 }, { header: '云文档补贴汇总', width: 58 },
    { header: '重量补贴规则', width: 42 }, { header: '距离补贴规则', width: 38 },
    { header: '站长（站点表）', width: 20 }, { header: '站长（云文档）', width: 22 }, { header: '站长核对', width: 12 },
    { header: '全站政策（三免一/七天保底）', width: 34 }, { header: '云文档政策待补', width: 46 }
  ];
  for (const r of result.rows) {
    const get = k => (r.checks.find(x => x.key === k) || {}).state;
    const compose = r.subsidy.fixed.map(x => `${x.key}${amtText(x)}`).join('+') || '—';
    const deductCompose = (r.subsidy.deductions || []).map(x => `${x.key}${amtText(x)}`).join('+');
    const composeText = `${compose}${r.subsidy.fixed.length ? ' = ' + r.subsidy.fixedTotal + '元' : ''}` +
      (deductCompose ? `｜扣费 ${deductCompose} = ${r.subsidy.deductText}元` : '');
    const uc = r.unitCmp || {};
    const ladder = [`站点表：${uc.a || r.subsidy.units.join('/') || '未写'}`, `云文档：${uc.b || r.cloudUnit.join('/') || '未写'}`].join('\n');
    const tierNote = uc.reason === 'tier'
      ? [uc.brief, uc.wage].filter(Boolean).join('；')
      : (uc.reason === 'price' ? (uc.wage || '单价金额不同') : '');
    const row = ws.addRow([
      r.site.name, r.cloud ? r.cloud.name : '—',
      STATE_TEXT[get('name')] || '', STATE_TEXT[get('addr')] || '',
      STATE_TEXT[get('unit')] || '', tierNote,
      STATE_TEXT[get('subsidy')] || '',
      STATE_TEXT[get('policy')] || '', r.verdict,
      `${r.site.sheet}!第${r.site.row}行`, r.cloud ? `${r.cloud.sheet}!第${r.cloud.row}行` : '—',
      ladder,
      composeText,
      r.paragraph || '（站点表没写出可用补贴）',
      r.cloudParagraph || '（云文档没写出可用补贴）',
      [`站点表：${r.subsidy.weightText || '未写'}`, `云文档：${(r.cloudSubsidy && r.cloudSubsidy.weightText) || '未写'}`].join('\n'),
      [`站点表：${r.subsidy.distText || '未写'}`, `云文档：${(r.cloudSubsidy && r.cloudSubsidy.distText) || '未写'}`].join('\n'),
      (r.staffCmp ? r.staffCmp.a : []).map(p => p.name + (p.phone ? ' ' + p.phone : '')).join('\n') || '—',
      r.cloud ? ((r.staffCmp ? r.staffCmp.b : []).map(p => p.name + (p.phone ? ' ' + p.phone : '')).join('\n') || '—') : '—',
      (r.staffCmp && r.staffCmp.state === 'same' ? '一致'
        : (r.staffCmp && (r.staffCmp.note || STAFF_STATE[r.staffCmp.state])) || '') +
        (r.staffCmp && r.staffCmp.swapWith ? `（疑似与「${r.staffCmp.swapWith}」对调）` : ''),
      policyCellOf(r),
      (r.policyMark && (r.policyMark.missCloud || []).length)
        ? r.policyMark.suggest || (r.policyMark.missCloud || []).join('、')
        : ''
    ]);
    [12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22].forEach(c => { row.getCell(c).alignment = { wrapText: true, vertical: 'top' }; });
    if (r.policyMark && (r.policyMark.missCloud || []).length) {
      setStyle(row.getCell(21), { font: { color: { argb: 'FFC5221F' }, bold: true } });
      setStyle(row.getCell(22), { font: { color: { argb: 'FF0B6B2F' } } });
    }
    const staffState = (r.staffCmp || {}).state;
    if (staffState === 'diff') setStyle(row.getCell(20), { font: { color: { argb: 'FFC5221F' }, bold: true }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFCDD2' } } });
    else if (staffState === 'same') setStyle(row.getCell(20), { font: { color: { argb: 'FF137333' } } });
    else if (staffState) setStyle(row.getCell(20), { font: { color: { argb: 'FFB06000' }, bold: true } });
    if (tierNote) row.getCell(6).alignment = { wrapText: true, vertical: 'top' };
    for (let c = 3; c <= 8; c++) {
      const v = row.getCell(c).value;
      if (v === '不一致') setStyle(row.getCell(c), { font: { color: { argb: 'FFC5221F' }, bold: true }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFCDD2' } } });
      else if (v === '相近' || v === '未写' || v === '云文档未写' || v === '站点表未写') setStyle(row.getCell(c), { font: { color: { argb: 'FFB06000' } } });
      else if (v === '一致') setStyle(row.getCell(c), { font: { color: { argb: 'FF137333' } } });
    }
    if (tierNote) setStyle(row.getCell(6), { font: { color: { argb: 'FFC5221F' } } });
    if (r.verdictLevel === 'ok') setStyle(row.getCell(9), { font: { color: { argb: 'FF137333' }, bold: true } });
    else if (r.verdictLevel === 'warn') setStyle(row.getCell(9), { font: { color: { argb: 'FFB06000' }, bold: true } });
    else if (r.verdictLevel === 'bad') setStyle(row.getCell(9), { font: { color: { argb: 'FFC5221F' }, bold: true } });
    else setStyle(row.getCell(9), { font: { color: { argb: 'FF80868B' } } });
  }
  head(ws);

  const ws2 = wb.addWorksheet('逐项明细');
  ws2.columns = [
    { header: '站点', width: 26 }, { header: '对比项', width: 10 }, { header: '结果', width: 11 },
    { header: '相似度', width: 9 }, { header: '站点表内容', width: 60 }, { header: '云文档内容', width: 60 }
  ];
  for (const r of result.rows) {
    const pairs = [
      ['站点名称', r.checks[0], r.site.name, r.cloud ? r.cloud.name : '—'],
      ['站点位置', r.checks[1], r.site.address, r.cloud ? r.cloud.address : '—'],
      ['单价阶梯', r.checks[2],
        (r.unitCmp && r.unitCmp.a) || (r.subsidy.units.join(' / ') + ' 元/单'),
        (r.unitCmp && r.unitCmp.b) || (r.cloudUnit.join(' / ') + ' 元/单')],
      ['补贴合计', r.checks[3],
        r.subsidy.items.map(x => `${x.key}${amtText(x)}${x.cat === '扣费' ? '(扣)' : ''}`).join(' + ') +
          (r.subsidy.fixed.length ? ' = ' + r.subsidy.fixedTotal : '') +
          (r.subsidy.deductTotal ? '，应扣 ' + r.subsidy.deductText : ''),
        r.cloudSubsidy.items.map(x => `${x.key}${amtText(x)}${x.cat === '扣费' ? '(扣)' : ''}`).join(' + ') +
          (r.cloudSubsidy.fixed.length ? ' = ' + r.cloudSubsidy.fixedTotal : '云文档未写金额') +
          (r.cloudSubsidy.deductTotal ? '，应扣 ' + (r.cloudSubsidy.deductText || r.cloudSubsidy.deductTotal) : '')],
      ['补贴汇总', { state: (r.checks.find(c => c.key === 'subsidy') || {}).state, score: 0 },
        r.paragraph || '（空）', r.cloudParagraph || '（空）'],
      ['政策', r.checks[4], siteText(r.site), r.cloud ? siteText(r.cloud) : '—'],
      ['站长', r.checks.find(c => c.key === 'staff') || { state: 'bothEmpty', score: 0 },
        (r.staffCmp.a || []).map(p => p.name + (p.phone ? ' ' + p.phone : '')).join(' / ') || '—',
        (r.staffCmp.b || []).map(p => p.name + (p.phone ? ' ' + p.phone : '')).join(' / ') || '—']
    ];
    for (const [label, ck, a, b] of pairs) {
      const row = ws2.addRow([r.site.name, label, STATE_TEXT[ck.state] || ck.state, Math.round((ck.score || 0) * 100) + '%', a, b]);
      if (ck.state === 'diff') setStyle(row.getCell(3), { font: { color: { argb: 'FFC5221F' }, bold: true } });
    }
  }
  head(ws2);

  const ws3 = wb.addWorksheet('未匹配');
  ws3.columns = [{ header: '类型', width: 18 }, { header: '名称', width: 26 }, { header: '区域', width: 10 }, { header: '位置', width: 14 }, { header: '地址', width: 56 }];
  result.rows.filter(r => !r.cloud).forEach(r => ws3.addRow(['站点表有、云文档无', r.site.name, r.site.area, `${r.site.sheet}!第${r.site.row}行`, r.site.address]));
  result.unmatchedCloud.forEach(p => ws3.addRow(['云文档有、站点表无', p.name, p.area, `${p.sheet}!第${p.row}行`, p.address]));
  head(ws3);

  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}

/* ---------------- 云文档修订清单 ----------------
 * 把「站点表 vs 云文档」的差异翻译成「云文档该改成什么」：
 * 每条 = 一个可以就地替换的字段，带上工作表 / 行号 / 目标列，方便在云文档里定位后直接粘贴。
 */
function colLetter(index0) {
  let s = '';
  let n = index0 + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function numText(n) {
  if (n === null || n === undefined || n === '') return '';
  const v = Number(n);
  if (!isFinite(v)) return String(n);
  return String(Math.round(v * 100) / 100);
}

function unitsText(units) {
  const arr = (units || []).filter(u => u !== null && u !== undefined);
  if (!arr.length) return '';
  return `${arr.join(' / ')} 元/单`;
}

function staffLine(list) {
  return (list || []).map(p => `${p.name}${p.phone ? ' ' + p.phone : ''}`).join('、');
}

function buildCloudFixes(result) {
  const fixes = [];
  const paras = [];
  for (const row of result.rows || []) {
    const c = row.cloud;
    if (!c) continue;
    const cols = c.cols || {};
    const header = c.header || [];
    const colName = key => {
      const i = cols[key];
      if (i === undefined || i === null) return '';
      const t = String(header[i] || '').trim();
      return `${t || key}（${colLetter(i)}列）`;
    };
    const unitTarget = colName('unit') || '薪资';
    const policyTarget = colName('policy') || colName('other') || '政策';
    const staffTarget = colName('contact') || '站长';
    // 补贴类的落点：住宿/保险/车电各自有列就写回自己的列，其余都算在薪资列
    const targetFor = key => {
      if (/免车|免住|保底|满三|服务费|结算/.test(key)) return policyTarget;
      if (/住宿|宿舍/.test(key)) return colName('dorm') || policyTarget;
      if (/保险/.test(key)) return colName('ins') || policyTarget;
      if (/车电/.test(key)) return colName('carElec') || policyTarget;
      if (/全勤|留存|冲单|奖励|补贴/.test(key)) return unitTarget;
      return policyTarget;
    };
    const base = { site: row.site.name, cloudName: c.name || '', sheet: c.sheet, row: c.row };
    const add = (field, target, current, suggest, note) => {
      const s = String(suggest || '').trim();
      const n = String(note || '').trim();
      if (!s && !n) return;
      fixes.push(Object.assign({}, base, {
        field,
        target,
        current: String(current || '—'),
        suggest: s || '（只提示，不必改）',
        note: n
      }));
    };

    const subA = row.subsidy || {};
    const subB = row.cloudSubsidy || {};
    const unit = row.unitCmp || {};
    const perCmp = row.perCmp || { hard: [], soft: [], missing: [] };
    const subCmp = row.subsidyCmp || {};
    const pd = row.policyDetail || {};
    const st = row.staffCmp || {};
    let touchedUnit = false;

    // 1) 单价
    if (unit.state === 'diff' || unit.state === 'near') {
      if (unit.reason === 'paused') {
        touchedUnit = true;
        add('单价状态', unitTarget, unitsText(subB.units) || '—', '单价政策已暂停（站点表标注「单价政策暂停」），建议云文档同步标注暂停', '站点表写着暂停/取消');
      } else if (unit.reason === 'tier') {
        touchedUnit = true;
        add('单价阶梯', unitTarget,
          (unit.tierB && unit.tierB.length ? tierText(unit.tierB) : unitsText(subB.units)) || '—',
          `单价阶梯：${tierText(unit.tierA)}`,
          [unit.brief, unit.wage].filter(Boolean).join('；'));
      } else {
        touchedUnit = true;
        add('单价', unitTarget, unitsText(subB.units) || '云文档未写',
          `单价 ${unitsText(subA.units)}`,
          `站点表 ${unitsText(subA.units) || '—'}，云文档 ${unitsText(subB.units) || '—'}`);
      }
    }

    // 2) 固定补贴（全勤 / 留存 / 保底…）
    // 住宿/车电/保险 在云文档里常是自由文本（「宿舍免费」「干满3个月免租」），
    // 不能因为金额对不上就报「未写」，只在那一列为空、或两边都写了数字且不同时才提示
    const SOFT_COL = /住宿|宿舍|车电|保险/;
    const colKeyOf = key => (/住宿|宿舍/.test(key) ? 'dorm' : /车电/.test(key) ? 'carElec' : /保险/.test(key) ? 'ins' : '');
    const colTextOf = key => {
      const ck = colKeyOf(key);
      return ck ? String(c[ck] || '') : '';
    };
    const hasSoftCol = key => {
      const ck = colKeyOf(key);
      return !!(ck && cols[ck] !== undefined && cols[ck] !== null);
    };
    const moneyIn = t => {
      const m = String(t || '').match(/(\d+(?:\.\d+)?)/);
      return m ? Number(m[1]) : null;
    };
    // 站点表这几列的原文（住宿常写「600-800」「免费」这类区间/文字，不能只留一个数）
    const rawSoft = key => (/住宿|宿舍/.test(key) ? String(row.site.dorm || '')
      : /车电/.test(key) ? String(row.site.carElec || '')
        : /保险/.test(key) ? String(row.site.ins || '') : '');
    // 云文档那一列传的到底是不是这件事（住宿列有时被拿去写全勤/冲单奖）
    const mentionSoft = (key, t) => {
      if (/住宿|宿舍/.test(key)) return /住宿|宿舍|包住|住补/.test(t);
      if (/车电/.test(key)) return /车电|车租|车辆/.test(t);
      if (/保险/.test(key)) return /保险/.test(t);
      return false;
    };
    const clip = (t, n = 60) => {
      const s = String(t || '').replace(/\s+/g, ' ').trim();
      return s.length > n ? s.slice(0, n) + '…' : s;
    };

    for (const key of subCmp.onlyA || []) {
      const item = (subA.fixed || []).concat(subA.deductions || [], subA.items || []).find(x => x.key === key);
      if (SOFT_COL.test(key)) {
        if (!hasSoftCol(key)) continue;              // 云文档根本没这一列，写了也无处放
        const ct = colTextOf(key);
        if (mentionSoft(key, ct)) continue;          // 那一列已经在讲这件事，属表述差异
        const hasOther = !!ct.trim();
        add(hasOther ? `${key}（追加）` : key, targetFor(key), hasOther ? clip(ct) : '云文档未写',
          `${key}：${rawSoft(key) || (item ? amtText(item) + ' 元' : '')}`,
          hasOther ? '云文档这一列写的是别的内容，建议追加到末尾，不要整格覆盖' : '站点表写了，云文档这一列没写');
        continue;
      }
      const tg = targetFor(key);
      if (tg === unitTarget) touchedUnit = true;
      add(key, tg, '云文档未写', `${key} ${item ? amtText(item) : ''} 元`, '站点表有这项、云文档没写');
    }
    for (const d of subCmp.valDiff || []) {
      if (d.perOrder) continue;
      if (SOFT_COL.test(d.key)) {
        if (!hasSoftCol(d.key)) continue;
        const ct = colTextOf(d.key);
        const cn = moneyIn(ct);
        if (cn !== null && Math.abs(cn - Number(d.a)) < 0.001) continue;
        add(d.key, targetFor(d.key), ct.trim() ? clip(ct) : '云文档未写',
          `${d.key}：${rawSoft(d.key) || numText(d.a) + ' 元'}`,
          '金额/写法不一致，按站点表填');
        continue;
      }
      const tg = targetFor(d.key);
      if (tg === unitTarget) touchedUnit = true;
      add(d.key, tg, `${d.key} ${d.bText || numText(d.b)} 元`, `${d.key} ${d.aText || numText(d.a)} 元`, '金额对不上');
    }
    for (const key of subCmp.onlyB || []) {
      if (SOFT_COL.test(key)) continue;
      const item = (subB.fixed || []).concat(subB.deductions || [], subB.items || []).find(x => x.key === key);
      add(key, targetFor(key), `${key} ${item ? amtText(item) : ''} 元`, '',
        '只有云文档写了这项，站点表没有，确认是否保留');
    }

    // 3) 每单补贴：重量 / 距离（起点、封顶、单价）
    for (const h of perCmp.hard || []) {
      touchedUnit = true;
      add(h.key, unitTarget, h.bText || '云文档未写', h.aText || '', `每单单价不同：站点表 ${h.a}，云文档 ${h.b}`);
    }
    for (const h of perCmp.soft || []) {
      touchedUnit = true;
      add(h.key, unitTarget, h.bText || '云文档未写', h.aText || '', '只差起点或封顶，按站点表补齐');
    }
    for (const m of perCmp.missing || []) {
      if (m.side !== 'cloud') continue;
      touchedUnit = true;
      add(m.key, unitTarget, '云文档未写', `${m.key}：${m.text || ''}`, '云文档缺这项补贴');
    }

    // 4) 政策类（保底 / 免车电住 / 结算方式…）
    if (pd.state === 'diff') {
      for (const key of pd.onlyA || []) {
        add(`政策·${key}`, targetFor(key), '云文档未写', `${key}：${pd.fa[key]}`, '站点表有、云文档没写');
      }
      for (const key of pd.valDiff || []) {
        add(`政策·${key}`, targetFor(key), `${key}：${pd.fb[key]}`, `${key}：${pd.fa[key]}`, '数值对不上');
      }
      for (const key of pd.onlyB || []) {
        add(`政策·${key}`, targetFor(key), `${key}：${pd.fb[key]}`, '',
          `云文档独有「${key}：${pd.fb[key]}」，站点表没有，请人工确认是否保留`);
      }
    }

    // 4.5) 全站通用政策漏写：云文档那一格常常整段没提「前七天保底」，
    //      站点表写了就照原文补一句（整句带括号说明，直接粘贴）
    const pm = row.policyMark || {};
    if ((pm.missCloud || []).length) {
      const shortOf = k => (POLICY_SHORT[k] || k);
      const missTxt = (pm.missCloud || []).map(shortOf).join('、');
      fixes.push(Object.assign({}, base, {
        field: '全站政策（补写）',
        target: policyTarget,
        current: (pm.cloudRaw || []).join('；') || '云文档未写',
        suggest: pm.suggest || missTxt,
        note: `云文档缺「${missTxt}」；站点表整句如上，追加到这一格末尾即可（别整格覆盖，原有内容要留）`,
        miss: missTxt
      }));
    }


    // 5) 站长：换人直接给名字；只是多写/电话不同就给「只保留谁」，避免把电话一起删掉
    const cloudPhoneOf = name => {
      const p = (st.b || []).find(x => x.name === name);
      return (p && p.phone) || '';
    };
    // 站点表没写电话时，沿用云文档同一个人的电话，别在建议里把它删了
    const keepLine = (st.a || []).map(p => `${p.name}${p.phone ? ' ' + p.phone : (cloudPhoneOf(p.name) ? ' ' + cloudPhoneOf(p.name) : '')}`).join('、');
    const aLine = keepLine || staffLine(st.a);
    const bLine = staffLine(st.b);
    if (st.state === 'diff' && aLine) {
      const noPhone = (st.a || []).every(p => !p.phone);
      add('站长（换人）', staffTarget, bLine || '云文档未写', aLine,
        (noPhone ? '站点表没写电话，改名后请补电话' : '站长换人，按站点表改') +
          (st.swapWith ? `；疑似与「${st.swapWith}」对调，先确认是不是两行写串了` : ''));
      paras.push({ site: row.site.name, sheet: c.sheet, row: c.row, target: staffTarget, text: aLine, note: noPhone ? '站长（站点表未写电话）' : '站长 + 电话' });
    } else if (['cloudUnparsed', 'siteUnparsed', 'bothUnparsed'].includes(st.state)) {
      // 格子里有字，但抽不出「姓名+手机号」——不能按「未写」处理，要人去看原文
      add('站长（原文待核）', staffTarget,
        `云文档原文：${st.rawB || '（空）'}`,
        `站点表：${aLine || '（空）'}`,
        '有一侧格子里有字但没识别出「姓名+手机号」，人工确认后按站点表改；若是「见备注/待定」这类占位词，可直接按站点表填');
    } else if (st.state && !['same', 'diff'].includes(st.state)) {
      const nmList = list => (list || []).map(p => `${p.name}${p.phone ? ' ' + p.phone : ''}`.trim()).join('、');
      for (const d of st.spellDiff || []) {
        const ph = cloudPhoneOf(d.b);
        add('站长（写法）', staffTarget, bLine, `${d.a}${ph ? ' ' + ph : ''}`,
          d.samePhone
            ? `姓名不同、电话相同：云文档写「${d.b}」，站点表写「${d.a}」，确认是否同一人`
            : `同名写法不同：云文档写「${d.b}」，站点表写「${d.a}」`);
      }
      if ((st.onlyB || []).filter(p => p.name).length) {
        add('站长（多写）', staffTarget, bLine, aLine ? `只保留 ${aLine}` : '清空（站点表未写站长）',
          `云文档多写了 ${nmList(st.onlyB.filter(p => p.name))}，站点表里没有；只留站点表有的那个人，电话别一起删`);
      }
      if ((st.onlyB || []).filter(p => !p.name).length) {
        add('站长（多写号码）', staffTarget, bLine, aLine ? `只保留 ${aLine}` : bLine,
          `云文档多写了号码 ${st.onlyB.filter(p => !p.name).map(p => p.phone).join('、')}（没写名字），确认是不是同一个人的备用号`);
      }
      for (const d of st.phoneExtra || []) {
        add(`站长（同人多号）·${d.name}`, staffTarget, bLine, `只保留 ${aLine}`,
          `云文档把 ${d.name} 写成两个号（${d.main}、${d.extra}），站点表只写 ${d.main}，确认留哪个`);
      }
      if ((st.onlyA || []).length) {
        add('站长（漏写）', staffTarget, bLine || '云文档未写', aLine,
          `站点表有 ${nmList(st.onlyA)}，云文档没写`);
      }
      for (const d of st.phoneDiff || []) {
        add(`站长电话·${d.name}`, staffTarget, `云文档电话 ${d.b || ''}`,
          d.a ? `${d.name} ${d.a}` : '', d.a ? '电话不一致' : '站点表没写电话，需人工确认');
      }
    }

    // 6) 整格替换：薪资列按站点表重写成一段话，改起来最省事
    if (touchedUnit && row.paragraph) {
      paras.push({
        site: row.site.name, sheet: c.sheet, row: c.row, target: unitTarget,
        text: row.paragraph, note: '由站点表各列合并生成，整格覆盖不会漏项'
      });
    }
  }
  return { fixes, paras };
}

async function exportCloudFix(result, outputPath) {
  const { fixes, paras } = buildCloudFixes(result);
  const wb = new ExcelJS.Workbook();
  wb.creator = '人事数据核对工作台';
  const paintHead = ws => {
    for (let c = 1; c <= ws.columnCount; c++) {
      const cell = ws.getRow(1).getCell(c);
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A73E8' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    }
  };

  const ws = wb.addWorksheet('修订清单');
  ws.columns = [
    { header: '序号', key: 'i', width: 6 },
    { header: '站点名称', key: 'site', width: 30 },
    { header: '云文档站名', key: 'cloudName', width: 22 },
    { header: '工作表', key: 'sheet', width: 10 },
    { header: '行号', key: 'row', width: 7 },
    { header: '目标列', key: 'target', width: 18 },
    { header: '字段', key: 'field', width: 14 },
    { header: '云文档现值', key: 'current', width: 44 },
    { header: '建议改为', key: 'suggest', width: 48 },
    { header: '说明', key: 'note', width: 32 },
    { header: '已改', key: 'done', width: 7 }
  ];
  fixes.forEach((f, i) => {
    const r = ws.addRow(Object.assign({ i: i + 1, done: '' }, f));
    for (const c of [8, 9, 10]) r.getCell(c).alignment = { wrapText: true, vertical: 'top' };
    r.getCell(9).font = { color: { argb: 'FF0B6B2F' } };
  });
  ws.views = [{ state: 'frozen', ySplit: 1, xSplit: 2 }];
  if (fixes.length) ws.autoFilter = { from: 'A1', to: 'K1' };
  paintHead(ws);

  const ws2 = wb.addWorksheet('整格替换');
  ws2.columns = [
    { header: '站点名称', key: 'site', width: 30 },
    { header: '工作表', key: 'sheet', width: 10 },
    { header: '行号', key: 'row', width: 7 },
    { header: '目标列', key: 'target', width: 18 },
    { header: '整格替换为（复制这段粘贴）', key: 'text', width: 80 },
    { header: '说明', key: 'note', width: 34 }
  ];
  paras.forEach(p => {
    const r = ws2.addRow(p);
    r.getCell(5).alignment = { wrapText: true, vertical: 'top' };
  });
  ws2.views = [{ state: 'frozen', ySplit: 1 }];
  paintHead(ws2);

  // 政策补写：只列「云文档缺哪一项、该补哪一句」，一列一段话，复制粘贴就完事
  const policyFixes = fixes.filter(f => f.field === '全站政策（补写）');
  const ws4 = wb.addWorksheet('政策补写');
  ws4.columns = [
    { header: '序号', key: 'i', width: 6 },
    { header: '站点名称', key: 'site', width: 30 },
    { header: '工作表', key: 'sheet', width: 10 },
    { header: '行号', key: 'row', width: 7 },
    { header: '政策列', key: 'target', width: 18 },
    { header: '云文档缺哪项', key: 'miss', width: 20 },
    { header: '云文档现值', key: 'current', width: 50 },
    { header: '要补的一句（复制粘贴）', key: 'suggest', width: 60 },
    { header: '已改', key: 'done', width: 7 }
  ];
  policyFixes.forEach((f, i) => {
    const r = ws4.addRow({
      i: i + 1, site: f.site, sheet: f.sheet, row: f.row, target: f.target,
      miss: f.miss, current: f.current, suggest: f.suggest, done: ''
    });
    [7, 8].forEach(c => r.getCell(c).alignment = { wrapText: true, vertical: 'top' });
    r.getCell(6).font = { color: { argb: 'FFC5221F' }, bold: true };
    r.getCell(8).font = { color: { argb: 'FF0B6B2F' } };
  });
  ws4.views = [{ state: 'frozen', ySplit: 1 }];
  if (policyFixes.length) ws4.autoFilter = { from: 'A1', to: 'I1' };
  paintHead(ws4);

  const ws3 = wb.addWorksheet('怎么用');
  ws3.columns = [{ header: '步骤', width: 6 }, { header: '做法', width: 96 }];
  [
    ['1', '先看「修订清单」：每行是一条要改的地方，工作表 + 行号 + 目标列（列字母）能在云文档里直接定位。'],
    ['2', '「建议改为」这一列就是要粘贴进去的内容；改完在「已改」列打个勾，避免漏改。'],
    ['3', '同一格的改动可能有多条（薪资列既要改单价、又要补重量补贴），这时用「整格替换」页：整段复制覆盖原单元格，一次改全不漏项。'],
    ['4', '「政策补写」页专治整句漏项：云文档只写了「首月车电住宿三免一」、漏掉「前七天保底300」时，这里按站列出「缺哪项 + 要补的那一句」，复制到政策列末尾即可。'],
    ['5', '「云文档现值 / 建议改为」都留了原文，方便对比；有争议的项先别改，回站点表确认。'],
    ['6', '只做了「云文档 → 站点表」的方向：站点表是准的。若站点表本身写错了，请先修站点表再重新核对。']
  ].forEach(([a, b]) => ws3.addRow([a, b]));
  ws3.getColumn(2).alignment = { wrapText: true };
  paintHead(ws3);

  await wb.xlsx.writeFile(outputPath);
  const sites = new Set(fixes.map(f => f.site));
  return { ok: true, path: outputPath, fixes: fixes.length, sites: sites.size, paras: paras.length, policy: policyFixes.length };
}

module.exports = {
  compare, exportReport, exportCloudFix, buildCloudFixes, readSites, collectSubsidy,
  extractUnitPrices, extractPriceTiers, tierText, tierSalary, tierSig, tierWageNote, tierPayCompare,
  parseBracketRules, bracketRuleText, bracketRuleBrief, bracketSig,
  parseStaff, staffCompare, globalPolicyHits, subsidyParagraph, GLOBAL_KEYS,
  amtText, sumText, moneyRange,
  parseAddrCell, siteKey, pairScore,
  addrCompare, policyFeatures, normText
};
