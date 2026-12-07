// 공용 유틸 — DOM 없이 브라우저/Node 양쪽에서 동작
export const enc = new TextEncoder();
export const dec = new TextDecoder('utf-8');

export class AppError extends Error {}

export const esc = s => String(s)
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const unesc = s => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n))
  .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
  .replace(/&amp;/g, '&');
// XML 1.0에서 허용되지 않는 제어문자 제거
export const xmlSafe = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, '');

export const colNum = letters => [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
export function colLetter(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
export function parseRef(ref) {
  const m = /^([A-Z]{1,3})(\d+)$/.exec(ref);
  return m ? { col: colNum(m[1]), row: +m[2] } : null;
}

export function attrs(tag) {
  const out = {};
  for (const m of tag.matchAll(/([\w:.-]+)\s*=\s*"([^"]*)"/g)) out[m[1]] = unesc(m[2]);
  return out;
}

// 공백·특수문자 제거 + 소문자 (비교용 키)
export const squash = s => String(s ?? '').normalize('NFKC').replace(/[\s ]+/g, '').toLowerCase();

export const mode = arr => {
  const c = new Map();
  for (const v of arr) c.set(v, (c.get(v) || 0) + 1);
  let best, n = 0;
  for (const [v, k] of c) if (k > n) { best = v; n = k; }
  return { value: best, count: n, total: arr.length };
};

// Excel 날짜 일련번호 <-> JS
export function toSerial(y, m, d, hh = 0, mi = 0, ss = 0) {
  const days = Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  return days + (hh * 3600 + mi * 60 + ss) / 86400;
}
export function fromSerial(n) {
  const ms = Math.round(n * 86400000) + Date.UTC(1899, 11, 30);
  const d = new Date(ms);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(),
    hh: d.getUTCHours(), mi: d.getUTCMinutes(), ss: d.getUTCSeconds() };
}
// 문자열 날짜를 해석: 2026-11-27 09:29:00 / 2026.11.26 / 11/27/2026 / 11월27일(연도는 기준 연도 사용)
export function parseDateText(text, refYear) {
  const t = String(text ?? '').trim();
  let m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/.exec(t);
  if (m) return toSerial(+m[1], +m[2], +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(t);
  if (m) return toSerial(+m[3], +m[1], +m[2]);
  m = /^(\d{1,2})\s*월\s*(\d{1,2})\s*일/.exec(t);
  if (m && refYear) return toSerial(refYear, +m[1], +m[2]);
  return null;
}
export const pad2 = n => String(n).padStart(2, '0');
export const ymd = ({ y, m, d }) => `${y}-${pad2(m)}-${pad2(d)}`;

export async function sha256Hex(u8) {
  const h = await crypto.subtle.digest('SHA-256', u8);
  return [...new Uint8Array(h)].map(b => b.toString(16).padStart(2, '0')).join('');
}
