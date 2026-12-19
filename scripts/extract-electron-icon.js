/**
 * 从 electron.exe 的 PE 资源里把自带的图标原样抽出来，输出标准多尺寸 .ico
 * 用法：node scripts/extract-electron-icon.js [源exe] [输出ico]
 */
const fs = require('fs');
const path = require('path');

const SRC = process.argv[2] || path.join(__dirname, '..', 'node_modules', 'electron', 'dist', 'electron.exe');
const OUT = process.argv[3] || path.join(__dirname, '..', 'assets', 'app.ico');

const buf = fs.readFileSync(SRC);

// ---- 基本 PE 定位 ----
const peOff = buf.readUInt32LE(0x3c);
if (buf.readUInt32LE(peOff) !== 0x00004550) throw new Error('不是有效 PE 文件');
const coffOff = peOff + 4;
const numSections = buf.readUInt16LE(coffOff + 2);
const optSize = buf.readUInt16LE(coffOff + 16);
const optOff = coffOff + 20;
const magic = buf.readUInt16LE(optOff);
const isPe32Plus = magic === 0x20b;
// 数据目录起始：PE32 为 +96，PE32+ 为 +112
const dirOff = optOff + (isPe32Plus ? 112 : 96);
const rsrcRva = buf.readUInt32LE(dirOff + 2 * 8); // index 2 = 资源表
const rsrcSize = buf.readUInt32LE(dirOff + 2 * 8 + 4);
if (!rsrcRva) throw new Error('没有资源表');

// ---- 节表：RVA -> 文件偏移 ----
const sections = [];
const secOff = optOff + optSize;
for (let i = 0; i < numSections; i++) {
  const o = secOff + i * 40;
  sections.push({
    name: buf.toString('ascii', o, o + 8).replace(/\0+$/, ''),
    vsize: buf.readUInt32LE(o + 8),
    vaddr: buf.readUInt32LE(o + 12),
    rsize: buf.readUInt32LE(o + 16),
    raddr: buf.readUInt32LE(o + 20)
  });
}
function rva2off(rva) {
  for (const s of sections) {
    if (rva >= s.vaddr && rva < s.vaddr + Math.max(s.vsize, s.rsize)) {
      return rva - s.vaddr + s.raddr;
    }
  }
  throw new Error('RVA 找不到节: 0x' + rva.toString(16));
}

// ---- 资源目录遍历 ----
function readDir(dirRva) {
  const base = rva2off(dirRva);
  const named = buf.readUInt16LE(base + 12);
  const ids = buf.readUInt16LE(base + 14);
  const out = [];
  for (let i = 0; i < named + ids; i++) {
    const e = base + 16 + i * 8;
    const nameField = buf.readUInt32LE(e);
    const dataField = buf.readUInt32LE(e + 4);
    const name = (nameField & 0x80000000) ? null : nameField;
    const isDir = !!(dataField & 0x80000000);
    const target = dataField & 0x7fffffff;
    out.push({ name, isDir, target });
  }
  return out;
}
// 读取某个资源条目（名字/ID + 语言），返回 {size, offset}
function readEntryData(dirRva, typeId, nameId) {
  const lv1 = readDir(dirRva).find(x => x.name === typeId && x.isDir);
  if (!lv1) return null;
  const lv2 = readDir(rsrcRva + lv1.target).find(x => x.name === nameId && x.isDir);
  if (!lv2) return null;
  const lv3 = readDir(rsrcRva + lv2.target);
  if (!lv3.length) return null;
  const d = rva2off(rsrcRva + lv3[0].target);
  const dataRva = buf.readUInt32LE(d);
  const dataSize = buf.readUInt32LE(d + 4);
  return { size: dataSize, offset: rva2off(dataRva) };
}

const RT_ICON = 3, RT_GROUP_ICON = 14;

// 找 group icon（通常是 1 / 101 / 32512 之类，遍历取第一个）
const groups = readDir(rsrcRva).filter(x => x.name === RT_GROUP_ICON && x.isDir);
if (!groups.length) throw new Error('没有 RT_GROUP_ICON 资源');
const groupNames = readDir(rsrcRva + groups[0].target).map(x => x.name).filter(n => n !== null);
console.log('可用 group icon 资源:', groupNames.join(', '));

const g = readEntryData(rsrcRva, RT_GROUP_ICON, groupNames[0]);
const grp = buf.slice(g.offset, g.offset + g.size);
const count = grp.readUInt16LE(4);
console.log('图标数量:', count);

const entries = [];
for (let i = 0; i < count; i++) {
  const o = 6 + i * 14;
  entries.push({
    w: grp.readUInt8(o),
    h: grp.readUInt8(o + 1),
    colors: grp.readUInt8(o + 2),
    planes: grp.readUInt16LE(o + 4),
    bpp: grp.readUInt16LE(o + 6),
    bytes: grp.readUInt32LE(o + 8),
    id: grp.readUInt16LE(o + 12)
  });
}

// ---- 组装 ICO ----
const blobs = entries.map(e => {
  const d = readEntryData(rsrcRva, RT_ICON, e.id);
  if (!d) throw new Error('缺 RT_ICON #' + e.id);
  return buf.slice(d.offset, d.offset + d.size);
});

const header = Buffer.alloc(6);
header.writeUInt16LE(0, 0);          // reserved
header.writeUInt16LE(1, 2);          // type = icon
header.writeUInt16LE(count, 4);

const dir = Buffer.alloc(count * 16);
let dataOff = 6 + count * 16;
blobs.forEach((b, i) => {
  const e = entries[i], o = i * 16;
  dir.writeUInt8(e.w === 256 ? 0 : e.w, o);       // 0 表示 256
  dir.writeUInt8(e.h === 256 ? 0 : e.h, o + 1);
  dir.writeUInt8(e.colors, o + 2);
  dir.writeUInt8(0, o + 3);                        // reserved
  dir.writeUInt16LE(e.planes, o + 4);
  dir.writeUInt16LE(e.bpp, o + 6);
  dir.writeUInt32LE(b.length, o + 8);
  dir.writeUInt32LE(dataOff, o + 12);
  dataOff += b.length;
});

fs.mkdirSync(path.dirname(OUT), { recursive: true });
fs.writeFileSync(OUT, Buffer.concat([header, dir, ...blobs]));

console.log('已写出', OUT, fs.statSync(OUT).size, '字节');
console.log('内含尺寸:', entries.map(e => (e.w || 256) + 'x' + (e.h || 256) + '/' + e.bpp + 'bpp').join(', '));
