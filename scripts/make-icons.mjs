// 앱 아이콘(PNG)을 외부 도구 없이 만든다: 파란 바탕에 흰 문서 모양.
import { deflateSync } from 'node:zlib';
import { writeFileSync } from 'node:fs';

const crcTable = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
const crc = (buf) => {
  let c = 0xffffffff;
  for (const b of buf) c = crcTable[(c ^ b) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
};
const chunk = (type, data) => {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const body = Buffer.concat([Buffer.from(type), data]);
  const sum = Buffer.alloc(4);
  sum.writeUInt32BE(crc(body));
  return Buffer.concat([len, body, sum]);
};

function icon(size, maskable) {
  const px = Buffer.alloc(size * size * 4);
  const brand = [0x1f, 0x4f, 0xd8];
  const radius = maskable ? 0 : size * 0.22;
  const inset = maskable ? 0.3 : 0.24; // 문서 모양의 좌우 여백 비율
  const left = size * inset, right = size * (1 - inset);
  const top = size * (inset - 0.06), bottom = size * (1 - inset + 0.06);
  const fold = (right - left) * 0.3;
  const inRound = (x, y) => {
    const dx = Math.max(radius - x, x - (size - 1 - radius), 0);
    const dy = Math.max(radius - y, y - (size - 1 - radius), 0);
    return dx * dx + dy * dy <= radius * radius;
  };
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const i = (y * size + x) * 4;
      if (!inRound(x, y)) continue;
      let c = brand;
      const inPage = x >= left && x <= right && y >= top && y <= bottom;
      const cut = x - (right - fold) > y - top; // 오른쪽 위 접힌 모서리
      if (inPage && !cut) {
        c = [255, 255, 255];
        const rel = (y - top) / (bottom - top);
        const lineW = (right - left) * 0.62;
        for (const at of [0.42, 0.56, 0.7]) {
          if (Math.abs(rel - at) < 0.028 && x > left + (right - left) * 0.19 && x < left + (right - left) * 0.19 + (at === 0.7 ? lineW * 0.6 : lineW)) c = brand;
        }
      }
      px[i] = c[0]; px[i + 1] = c[1]; px[i + 2] = c[2]; px[i + 3] = 255;
    }
  }
  const raw = Buffer.alloc((size * 4 + 1) * size);
  for (let y = 0; y < size; y++) px.copy(raw, y * (size * 4 + 1) + 1, y * size * 4, (y + 1) * size * 4);
  const head = Buffer.alloc(13);
  head.writeUInt32BE(size, 0); head.writeUInt32BE(size, 4);
  head[8] = 8; head[9] = 6;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', head), chunk('IDAT', deflateSync(raw)), chunk('IEND', Buffer.alloc(0)),
  ]);
}

writeFileSync('public/icons/icon-192.png', icon(192, false));
writeFileSync('public/icons/icon-512.png', icon(512, false));
writeFileSync('public/icons/icon-maskable-512.png', icon(512, true));
console.log('icons written');
