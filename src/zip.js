// 최소 ZIP 리더/라이터. 변경하지 않는 파트는 압축 바이트 그대로 복사한다(재압축 없음).
import { enc, dec, AppError } from './util.js';

let CRC;
export function crc32(u8) {
  if (!CRC) {
    CRC = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      CRC[n] = c >>> 0;
    }
  }
  let c = 0xffffffff;
  for (let i = 0; i < u8.length; i++) c = CRC[(c ^ u8[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

export function readZip(buf) {
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  let e = buf.length - 22;
  while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new AppError('XLSX(ZIP) 파일 구조를 읽을 수 없습니다.');
  const total = dv.getUint16(e + 10, true);
  const cd = dv.getUint32(e + 16, true);
  if (total === 0xffff || cd === 0xffffffff) throw new AppError('ZIP64 형식은 지원하지 않습니다.');
  const entries = new Map();
  let p = cd;
  for (let i = 0; i < total; i++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new AppError('ZIP 중앙 디렉터리가 손상되었습니다.');
    const flags = dv.getUint16(p + 8, true), method = dv.getUint16(p + 10, true);
    const time = dv.getUint16(p + 12, true), date = dv.getUint16(p + 14, true);
    const crc = dv.getUint32(p + 16, true), csize = dv.getUint32(p + 20, true), usize = dv.getUint32(p + 24, true);
    const nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
    const lho = dv.getUint32(p + 42, true);
    const name = dec.decode(buf.subarray(p + 46, p + 46 + nl));
    const lnl = dv.getUint16(lho + 26, true), lel = dv.getUint16(lho + 28, true);
    const start = lho + 30 + lnl + lel;
    if (csize === 0xffffffff || usize === 0xffffffff) throw new AppError('ZIP64 형식은 지원하지 않습니다.');
    entries.set(name, { name, flags: flags & 0x0800, method, time, date, crc, csize, usize, data: buf.subarray(start, start + csize) });
    p += 46 + nl + el + cl;
  }
  return entries;
}

const pipe = async (data, stream) =>
  new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(stream)).arrayBuffer());

export async function inflateEntry(e) {
  if (e.method === 0) return e.data;
  if (e.method !== 8) throw new AppError('지원하지 않는 ZIP 압축 방식입니다.');
  return pipe(e.data, new DecompressionStream('deflate-raw'));
}
export const entryText = async e => dec.decode(await inflateEntry(e));

export async function makeEntry(name, bytes, like) {
  const u8 = typeof bytes === 'string' ? enc.encode(bytes) : bytes;
  const data = await pipe(u8, new CompressionStream('deflate-raw'));
  return { name, flags: 0x0800, method: 8, time: like?.time ?? 0, date: like?.date ?? 0x21,
    crc: crc32(u8), csize: data.length, usize: u8.length, data };
}

export function writeZip(entries) {
  const list = [...entries];
  const names = list.map(e => enc.encode(e.name));
  let size = 22;
  list.forEach((e, i) => { size += 30 + names[i].length + e.csize + 46 + names[i].length; });
  const out = new Uint8Array(size);
  const dv = new DataView(out.buffer);
  let p = 0;
  const offsets = [];
  list.forEach((e, i) => {
    offsets.push(p);
    dv.setUint32(p, 0x04034b50, true); dv.setUint16(p + 4, 20, true);
    dv.setUint16(p + 6, 0x0800, true); dv.setUint16(p + 8, e.method, true);
    dv.setUint16(p + 10, e.time, true); dv.setUint16(p + 12, e.date, true);
    dv.setUint32(p + 14, e.crc, true); dv.setUint32(p + 18, e.csize, true); dv.setUint32(p + 22, e.usize, true);
    dv.setUint16(p + 26, names[i].length, true); dv.setUint16(p + 28, 0, true);
    out.set(names[i], p + 30); p += 30 + names[i].length;
    out.set(e.data, p); p += e.csize;
  });
  const cd = p;
  list.forEach((e, i) => {
    dv.setUint32(p, 0x02014b50, true); dv.setUint16(p + 4, 20, true); dv.setUint16(p + 6, 20, true);
    dv.setUint16(p + 8, 0x0800, true); dv.setUint16(p + 10, e.method, true);
    dv.setUint16(p + 12, e.time, true); dv.setUint16(p + 14, e.date, true);
    dv.setUint32(p + 16, e.crc, true); dv.setUint32(p + 20, e.csize, true); dv.setUint32(p + 24, e.usize, true);
    dv.setUint16(p + 28, names[i].length, true); dv.setUint32(p + 42, offsets[i], true);
    out.set(names[i], p + 46); p += 46 + names[i].length;
  });
  dv.setUint32(p, 0x06054b50, true);
  dv.setUint16(p + 8, list.length, true); dv.setUint16(p + 10, list.length, true);
  dv.setUint32(p + 12, p - cd, true); dv.setUint32(p + 16, cd, true);
  return out;
}
