// CSV 파서: BOM, 따옴표, 줄바꿈, 엑셀 텍스트 수식(="값") 처리. 인코딩 자동 판별(UTF-8 → EUC-KR).
export function decodeCsv(u8) {
  try { return new TextDecoder('utf-8', { fatal: true }).decode(u8).replace(/^﻿/, ''); }
  catch { return new TextDecoder('euc-kr').decode(u8); }
}

export function parseCsv(text) {
  const rows = [];
  let row = [], field = '', inQ = false, fresh = true;
  const pushField = () => { row.push(field); field = ''; fresh = true; };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQ) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else inQ = false;
      } else field += ch;
      continue;
    }
    if (fresh && ch === '"') { inQ = true; fresh = false; continue; }
    if (fresh && ch === '=' && text[i + 1] === '"') { inQ = true; fresh = false; i++; continue; }
    if (ch === ',') { pushField(); continue; }
    if (ch === '\r') continue;
    if (ch === '\n') { pushField(); rows.push(row); row = []; continue; }
    fresh = false;
    field += ch;
  }
  if (field !== '' || row.length) { pushField(); rows.push(row); }
  return rows.filter(r => r.some(c => c.trim() !== ''));
}
