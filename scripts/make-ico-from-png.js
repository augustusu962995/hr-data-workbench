/**
 * 用抽取出来的 Electron 正版图标，组装成完整的 Windows ICO。
 * 原始的 16/32/48/256 帧直接沿用（像素级原样），
 * 中间尺寸 24/64/96/128 由 256 预乘 alpha 面积平均缩放生成，避免 Explorer 各视图被系统粗暴拉伸。
 */
const fs = require('fs');
const path = require('path');
const { PNG } = require('pngjs');

const SRC_ICO = path.join(__dirname, '..', '_icons', 'electron-orig.ico');
const OUT_ICO = path.join(__dirname, '..', 'assets', 'app.ico');
const OUT_PNG = path.join(__dirname, '..', 'src', 'logo.png');

// ---- 拆原始 ICO ----
const ico = fs.readFileSync(SRC_ICO);
const n = ico.readUInt16LE(4);
const frames = new Map(); // size -> {data, png:boolean}
let big256 = null;
for (let i = 0; i < n; i++) {
  const o = 6 + i * 16;
  const w = ico[o] || 256;
  const sz = ico.readUInt32LE(o + 8);
  const off = ico.readUInt32LE(o + 12);
  const data = ico.slice(off, off + sz);
  const isPng = data[0] === 0x89 && data[1] === 0x50;
  frames.set(w, { data, png: isPng });
  if (w === 256 && isPng) big256 = PNG.sync.read(data);
}
if (!big256) throw new Error('源 ICO 里没有 256 的 PNG 帧');

// ---- 预乘 alpha 的面积平均缩放 ----
function scale(src, size) {
  const S = src.width;
  const out = Buffer.alloc(size * size * 4);
  const ratio = S / size;
  for (let y = 0; y < size; y++) {
    const y0 = y * ratio, y1 = y0 + ratio;
    const iy0 = Math.floor(y0), iy1 = Math.min(S, Math.ceil(y1));
    for (let x = 0; x < size; x++) {
      const x0 = x * ratio, x1 = x0 + ratio;
      const ix0 = Math.floor(x0), ix1 = Math.min(S, Math.ceil(x1));
      let r = 0, g = 0, b = 0, a = 0, wsum = 0;
      for (let sy = iy0; sy < iy1; sy++) {
        const wy = Math.min(y1, sy + 1) - Math.max(y0, sy);
        if (wy <= 0) continue;
        for (let sx = ix0; sx < ix1; sx++) {
          const wx = Math.min(x1, sx + 1) - Math.max(x0, sx);
          if (wx <= 0) continue;
          const w = wy * wx;
          const p = (sy * S + sx) * 4;
          const al = src.data[p + 3] / 255;
          r += src.data[p] * al * w;
          g += src.data[p + 1] * al * w;
          b += src.data[p + 2] * al * w;
          a += al * w;
          wsum += w;
        }
      }
      const d = (y * size + x) * 4;
      if (a > 1e-6) {
        out[d] = Math.round(Math.min(255, r / a));
        out[d + 1] = Math.round(Math.min(255, g / a));
        out[d + 2] = Math.round(Math.min(255, b / a));
        out[d + 3] = Math.round(Math.min(255, a / wsum * 255));
      }
    }
  }
  return out;
}

// ---- 32bpp BMP(DIB) 封装 ----
function dib(size, rgba) {
  const header = Buffer.alloc(40);
  header.writeUInt32LE(40, 0);
  header.writeInt32LE(size, 4);
  header.writeInt32LE(size * 2, 8);
  header.writeUInt16LE(1, 12);
  header.writeUInt16LE(32, 14);
  header.writeUInt32LE(size * size * 4, 20);
  const px = Buffer.alloc(size * size * 4);
  for (let y = 0; y < size; y++) {
    const src = (size - 1 - y) * size * 4;
    const dst = y * size * 4;
    for (let x = 0; x < size; x++) {
      const s = src + x * 4, d = dst + x * 4;
      px[d] = rgba[s + 2]; px[d + 1] = rgba[s + 1]; px[d + 2] = rgba[s]; px[d + 3] = rgba[s + 3];
    }
  }
  const stride = ((size + 31) >> 5) * 4;
  return Buffer.concat([header, px, Buffer.alloc(stride * size)]);
}

// ---- 组装：原始帧照用，中间尺寸自算 ----
const plan = [16, 24, 32, 48, 64, 96, 128, 256];
const imgs = plan.map(s => {
  const f = frames.get(s);
  if (f) return f.data;
  const rgba = scale(big256, s);
  if (s >= 256) {
    const png = new PNG({ width: s, height: s });
    png.data = Buffer.from(rgba);
    return PNG.sync.write(png);
  }
  return dib(s, rgba);
});

const head = Buffer.alloc(6);
head.writeUInt16LE(0, 0); head.writeUInt16LE(1, 2); head.writeUInt16LE(plan.length, 4);
let off = 6 + 16 * plan.length;
const dir = Buffer.alloc(16 * plan.length);
plan.forEach((s, i) => {
  const o = i * 16;
  dir[o] = s >= 256 ? 0 : s;
  dir[o + 1] = s >= 256 ? 0 : s;
  dir.writeUInt16LE(1, o + 4);
  dir.writeUInt16LE(32, o + 6);
  dir.writeUInt32LE(imgs[i].length, o + 8);
  dir.writeUInt32LE(off, o + 12);
  off += imgs[i].length;
});
const out = Buffer.concat([head, dir, ...imgs]);

fs.mkdirSync(path.dirname(OUT_ICO), { recursive: true });
fs.writeFileSync(OUT_ICO, out);
// 侧栏用同一个 256 帧，保证与图标完全一致
fs.writeFileSync(OUT_PNG, PNG.sync.write(big256));

console.log('assets/app.ico', out.length, '字节 | 尺寸', plan.join('/'));
console.log('src/logo.png', fs.statSync(OUT_PNG).size, '字节 | 256x256');
// 预览
plan.forEach(s => {
  const f = frames.get(s);
  const rgba = f ? null : scale(big256, s);
  const png = new PNG({ width: s, height: s });
  if (f) {
    // 原始 BMP 帧：直接解码比对着色更省事，这里只对自算的尺寸出预览
    return;
  }
  png.data = Buffer.from(rgba);
  fs.writeFileSync(path.join(__dirname, '..', '_icons', `new_${s}.png`), PNG.sync.write(png));
});
