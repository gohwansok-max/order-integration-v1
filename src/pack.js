// 공장 택배실용 포장리스트 XLSX. 송장 그룹(invoiceGroups 결과)과 같은 그룹 순서·같은 상품명1 문구를 쓴다.
// 양식 근거: Drive의 '포장리스트_20261127.xlsx'를 텍스트로 읽어 확인한 구성(번호·받는사람·상품명·주소 + 제품별 합계표).
// 셀 서식·병합·인쇄 설정은 확인하지 못했으므로 '근사 양식'이다. 실제 양식과 셀 단위 대조 전에는 실사용 검증 통과로 표시하지 않는다.
import { makeSheets } from './invoice.js';
import { fromSerial } from './util.js';

export const PACK_SHEET = '포장리스트';
export const PACK_COLS = ['상품명', '온라인', '쿠팡', '위탁사', '공구', '합계', '낱개(알)'];
export const PACK_FORMAT_NOTE = '근사 양식: 11/27 포장리스트를 텍스트로만 확인했고 셀 서식·병합·인쇄 설정은 확인하지 못함. 실제 양식과 셀 단위 대조 전.';
export const itemKey = detail => String(detail).replace(/^\[[^\]]+\]/, '');
const WEEK = ['일', '월', '화', '수', '목', '금', '토'];

// 품목별 합계(공장 기준: 태그 없는 표준 품목명, 박스/벌크는 상세상품명이 달라 별도 집계)
export function itemTotals(invoices) {
  const m = new Map();
  for (const v of invoices) for (const r of v.rows) {
    const k = itemKey(r.상세상품);
    const t = m.get(k) || { item: k, 온라인: 0, 쿠팡: 0, 위탁사: 0, 공구: 0, qty: 0, pcs: 0, bulk: /^벌크-/.test(k) };
    const col = r.채널 === '온라인' ? (/쿠팡/.test(r.구매처 || '') ? '쿠팡' : '온라인') : r.채널;
    t[col] += r.수량; t.qty += r.수량; t.pcs += r.수량 * r.units;
    m.set(k, t);
  }
  return [...m.values()].sort((a, b) => a.bulk - b.bulk || a.item.localeCompare(b.item, 'ko'));
}

// "[A]블랙2 벌크-50헤이즐넛1" → [{tag,name,qty}]. 해석이 안 되면 ok=false.
export function parseProductText(text) {
  const items = [];
  let ok = true;
  for (const tok of String(text || '').split(/\s+/).filter(Boolean)) {
    const m = /^(\[[^\]]+\])?(.+?)(\d+)$/.exec(tok);
    if (!m) { ok = false; continue; }
    items.push({ tag: m[1] || '', name: m[2], qty: +m[3] });
  }
  return { items, ok };
}

export async function makePackingXlsx(invoiceResult, meta) {
  const invs = invoiceResult.invoices;
  const d = fromSerial(meta.outDate);
  const wd = WEEK[new Date(Date.UTC(d.y, d.m - 1, d.d)).getUTCDay()];
  const totals = itemTotals(invs);
  const L = invs.map((v, i) => [i + 1, v.recipient, v.product, v.addr]);
  const R = [PACK_COLS];
  for (const t of totals) R.push([t.item, t.온라인, t.쿠팡, t.위탁사, t.공구, t.qty, t.pcs]);
  const sum = k => totals.reduce((a, t) => a + t[k], 0);
  R.push(['총합계', sum('온라인'), sum('쿠팡'), sum('위탁사'), sum('공구'), sum('qty'), sum('pcs')]);
  R.push(['총 송장 수', invs.length]);
  R.push([]);
  R.push(['※ 출고 예정 건 기준(운송장번호 미부여)']);
  R.push([`※ ${PACK_FORMAT_NOTE}`]);
  const rows = [[`${d.m}월 ${d.d}일 (${wd})`, '', '', '포장리스트', '', `회차 ${meta.fp8 || ''}`],
    ['번호', '받는사람', '상품명', '주소', '', '포장리스트 제품별 합계표']];
  const n = Math.max(L.length, R.length);
  for (let k = 0; k < n; k++) rows.push([...(L[k] || ['', '', '', '']), '', ...(R[k] || [])]);
  return makeSheets([{ name: PACK_SHEET, rows, widths: [6, 14, 44, 56, 3, 16, 9, 9, 9, 9, 9, 10] }]);
}
