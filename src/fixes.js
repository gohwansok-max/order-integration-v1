import { toSerial } from './util.js';
// 화면에서 바로 고치기: 엑셀을 열지 않고 비어 있거나 틀린 값을 앱 안에서 입력한다.
// 입력값은 decisions.fix 에만 저장하고(원본 파일 객체는 바꾸지 않음), 변환·최종 검증 직전에 사본에만 적용한다.
//  decisions.fix[보류ID]       = { qty?: 수량, pay?: 판매가(총 결제금액, 원), price?: 개당 단가(원) }
//  decisions.fix['fee|구매처'] = { rate: 수수료율(0~1) }
// 같은 사본을 변환(buildPlan)과 최종 검증(runFinal)이 함께 쓰므로 두 결과가 서로 어긋나지 않는다.

export const feeKey = route => `fee|${route}`;
const pos = v => Number.isFinite(v) && v > 0;

// 보류 사유 → 바로 고칠 수 있는 입력 종류. 없으면 null.
export function fixKind(hold) {
  const r = String(hold?.reason || '');
  if (hold?.kind !== 'row') return null;
  if (/수량이 0이거나 숫자가 아님/.test(r)) return { type: 'qty', label: '수량', unit: '개', hint: '주문서에 적힌 수량을 숫자로 입력' };
  if (/판매가\(총 실결제금액\)를 알 수 없음/.test(r)) return { type: 'pay', label: '결제금액', unit: '원', hint: '이 주문의 총 결제금액(원)을 입력' };
  if (/정산 단가 이력이 없음/.test(r)) return { type: 'price', label: '개당 단가', unit: '원', hint: '거래처와 정한 1개(1박스) 단가(원)를 입력' };
  const m = /수수료율을 학습하지 못한 구매처: (.*)$/.exec(r);
  if (m) return { type: 'fee', label: '수수료율', unit: '%', hint: '이 판매처의 수수료율을 % 로 입력(예: 6)', route: m[1] === '(비어 있음)' ? '' : m[1] };
  return null;
}

// 입력값 검사(잘못된 값은 이유를 돌려준다)
export function checkFix(kind, raw) {
  const v = Number(String(raw).replace(/[,\s원%개]/g, ''));
  if (String(raw).trim() === '' || !Number.isFinite(v)) return { ok: false, msg: '숫자만 입력하세요.' };
  if (kind.type === 'qty') return v >= 1 && Number.isInteger(v) && v <= 100000 ? { ok: true, value: v } : { ok: false, msg: '수량은 1 이상의 정수여야 해요.' };
  if (kind.type === 'fee') return v > 0 && v < 50 ? { ok: true, value: v / 100 } : { ok: false, msg: '수수료율은 0보다 크고 50 미만(%)으로 입력하세요. 예: 6' };
  return v >= 1 && v <= 100000000 ? { ok: true, value: Math.round(v) } : { ok: false, msg: '1원 이상의 금액을 입력하세요.' };
}

export function setFix(decisions, hold, kind, value) {
  decisions.fix ??= {};
  if (kind.type === 'fee') { decisions.fix[feeKey(kind.route)] = { rate: value }; return; }
  decisions.fix[hold.id] = { ...(decisions.fix[hold.id] || {}), [kind.type]: value };
}

export function clearFix(decisions, id) { if (decisions.fix) delete decisions.fix[id]; }

// 사본 만들기: 파일 행(수량·결제금액·단가 힌트)과 학습 수수료율에만 입력값을 얹는다.
export function applyFixes(learn, files, decisions, outDate) {
  const fx = decisions?.fix || {};
  let applied = 0, L = learn;
  // 2단계에서 직접 고친 기준(발주DB 학습값 위에 덮어쓰기): 거래처·온라인 품목의 제품명·입수·단가, 구매처 수수료율
  const ed = decisions?.dbEdit;
  if (ed && (Object.keys(ed.vendor || {}).length || Object.keys(ed.online || {}).length || Object.keys(ed.fee || {}).length)) {
    const patch = (entries, edits) => {
      const m = new Map(entries);
      for (const [k, pt] of Object.entries(edits || {})) { const e = m.get(k); if (e) { m.set(k, { ...e, ...pt, _edited: true, _orig: { product: e.product, units: e.units, price: e.price } }); applied++; } }
      return m;
    };
    const vendors = new Map(learn.vendors);
    for (const [norm, edits] of Object.entries(ed.vendor || {})) { const v = vendors.get(norm); if (v) vendors.set(norm, { ...v, entries: patch(v.entries, edits) }); }
    const fees = new Map(learn.online.fees);
    for (const [route, rate] of Object.entries(ed.fee || {})) if (rate > 0) { fees.set(route, rate); applied++; }
    L = { ...learn, vendors, online: { ...learn.online, entries: patch(learn.online.entries, ed.online), fees } };
  }
  // 행사 기간·할인가(위탁사·공구): 발주일이 기간 안이면 해당 품목 단가를 행사가로 덮어쓴다
  const pv = promoList(decisions).filter(p => p.scope === 'vendor' && promoActive(p, outDate));
  if (pv.length) {
    const vendors = new Map(L.vendors);
    for (const p of pv) {
      const v = vendors.get(p.owner), e = v?.entries.get(p.key); if (!e) continue;
      const m = new Map(v.entries); m.set(p.key, { ...e, price: p.price, _promo: p.label, _orig: e._orig || { product: e.product, units: e.units, price: e.price } });
      vendors.set(p.owner, { ...v, entries: m }); applied++;
    }
    L = { ...L, vendors };
  }
  const fees = Object.entries(fx).filter(([k, v]) => k.startsWith('fee|') && pos(v?.rate));
  if (fees.length) {
    const m = new Map(L.online.fees);
    for (const [k, v] of fees) { m.set(k.slice(4), v.rate); applied++; }
    L = { ...L, online: { ...L.online, fees: m } };
  }
  if (!Object.keys(fx).length) return { learn: L, files, applied };
  const out = files.map(f => {
    const id8 = f.hash.slice(0, 8);
    let touched = false;
    const rows = f.rows.map(r => {
      const a = fx[`${id8}:${r.src.sheet ?? ''}:${r.src.row}`]; // 보류 ID와 같은 규칙(시트가 없으면 'hash::행')
      if (!a) return r;
      const n = { ...r, warnings: [...(r.warnings || [])] };
      if (pos(a.qty)) { n.qty = a.qty; n.warnings.push(`수량 ${a.qty}개는 화면에서 직접 입력한 값`); }
      if (pos(a.pay)) { n.pay = a.pay; if (!(n.gross > 0)) n.gross = a.pay; n.warnings.push(`결제금액 ${a.pay}원은 화면에서 직접 입력한 값`); }
      if (pos(a.price)) { n.priceHint = a.price; n.warnings.push(`단가 ${a.price}원은 화면에서 직접 입력한 값`); }
      touched = true; applied++;
      return n;
    });
    return touched ? { ...f, rows } : f;
  });
  return { learn: L, files: out, applied };
}

// ── 2단계 기준 수정(발주DB 학습값 덮어쓰기) ─────────────────────────
//  decisions.dbEdit = { vendor: { 거래처norm: { 품목key: { product?, units?, price? } } }, online: { 품목key: {...} }, fee: { 구매처: 수수료율 } }
export function checkDbEdit(raw) {
  const out = {};
  if (raw.product != null && String(raw.product).trim() !== '') out.product = String(raw.product).trim();
  if (raw.units != null && String(raw.units).trim() !== '') {
    const u = Number(String(raw.units).replace(/[,\s]/g, ''));
    if (!Number.isInteger(u) || u < 1 || u > 100000) return { ok: false, msg: '입수는 1 이상의 정수로 입력하세요.' };
    out.units = u;
  }
  if (raw.price != null && String(raw.price).trim() !== '') {
    const p = Number(String(raw.price).replace(/[,\s원]/g, ''));
    if (!Number.isFinite(p) || p < 1 || p > 100000000) return { ok: false, msg: '단가는 1원 이상의 숫자로 입력하세요.' };
    out.price = Math.round(p);
  }
  return Object.keys(out).length ? { ok: true, patch: out } : { ok: false, msg: '바꿀 값을 입력하세요.' };
}
export function setDbEdit(decisions, scope, key, patch, vendorNorm) {
  const ed = (decisions.dbEdit ??= { vendor: {}, online: {}, fee: {} });
  if (scope === 'vendor') { ed.vendor[vendorNorm] ??= {}; ed.vendor[vendorNorm][key] = { ...(ed.vendor[vendorNorm][key] || {}), ...patch }; }
  else ed.online[key] = { ...(ed.online[key] || {}), ...patch };
}
export function clearDbEdit(decisions, scope, key, vendorNorm) {
  const ed = decisions.dbEdit; if (!ed) return;
  if (scope === 'vendor') { if (ed.vendor[vendorNorm]) { delete ed.vendor[vendorNorm][key]; if (!Object.keys(ed.vendor[vendorNorm]).length) delete ed.vendor[vendorNorm]; } }
  else if (scope === 'fee') delete ed.fee[key];
  else delete ed.online[key];
}
export function setFeeEdit(decisions, route, rate) { (decisions.dbEdit ??= { vendor: {}, online: {}, fee: {} }).fee[route] = rate; }
export function countDbEdits(decisions) {
  const ed = decisions?.dbEdit; if (!ed) return 0;
  return Object.values(ed.vendor || {}).reduce((a, m) => a + Object.keys(m).length, 0) + Object.keys(ed.online || {}).length + Object.keys(ed.fee || {}).length;
}

// ── 행사·프로모션(기간 + 할인가) ────────────────────────────────────
//  decisions.promo = [{ id, scope:'vendor'|'online', owner(거래처norm | 온라인 구매처), key(품목 키), from, to('YYYY-MM-DD'), price(개당), label }]
export const promoList = d => (Array.isArray(d?.promo) ? d.promo : []);
const iso = s => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ''); return m ? toSerial(+m[1], +m[2], +m[3]) : null; };
export const promoActive = (p, serial) => { const a = iso(p.from), b = iso(p.to); return serial != null && a != null && b != null && serial >= a && serial <= b; };
export function checkPromo(raw) {
  const price = Math.round(Number(raw.price));
  if (!raw.key) return { ok: false, msg: '품목을 고르세요' };
  if (!(price > 0)) return { ok: false, msg: '할인가는 1원 이상 숫자로 입력하세요' };
  const a = iso(raw.from), b = iso(raw.to);
  if (a == null || b == null) return { ok: false, msg: '시작일·종료일을 모두 입력하세요' };
  if (a > b) return { ok: false, msg: '종료일이 시작일보다 빨라요' };
  return { ok: true, promo: { scope: raw.scope, owner: raw.owner || '', key: raw.key, from: raw.from, to: raw.to, price, label: String(raw.label || '행사').trim() || '행사' } };
}
export function addPromo(decisions, p) { (decisions.promo ??= []).push({ ...p, id: `p${Date.now().toString(36)}${Math.random().toString(36).slice(2, 5)}` }); }
export function removePromo(decisions, id) { decisions.promo = promoList(decisions).filter(p => p.id !== id); }
