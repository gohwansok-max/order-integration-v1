// 투입 파일 분류·파싱. 파일명만 믿지 않고 시트 구조·헤더를 확인한다. 알 수 없는 양식은 자동 분류하지 않는다.
import { openXlsx, readGrid, idText } from './xlsx.js';
import { decodeCsv, parseCsv } from './csv.js';
import { squash, parseDateText, sha256Hex, toSerial } from './util.js';
import { findVendor, normVendor } from './learn.js';
import { SETTINGS } from './settings.js';

const unEsc = s => String(s ?? '').replace(/\\([\[\]~()])/g, '$1').trim();
const phoneFix = (v, warns) => {
  const r = idText(v, { minDigits: 0 });
  let t = r.text;
  if (v && v.kind === 'number' && /^\d{9,10}$/.test(t) && !t.startsWith('0')) { t = '0' + t; warns.push('연락처 앞자리 0 복원'); }
  return t;
};
const zipFix = (v, warns) => {
  const r = idText(v, { minDigits: 5 });
  let t = r.text;
  if (r.warn) warns.push('우편번호 앞자리 0 복원');
  else if (/^\d{4}$/.test(t)) { t = '0' + t; warns.push('우편번호 4자리 → 앞자리 0 보정(확인 권장)'); }
  return t;
};
const num = v => (v && v.kind === 'number' ? v.num : (v && v.text && /^-?[\d,.]+$/.test(v.text.trim()) ? Number(v.text.replace(/,/g, '')) : null));
const txt = v => (v ? String(v.text ?? '').trim() : '');

// 헤더 별칭 → 논리 필드
const ALIAS = {
  cafe24: {
    paidAt: ['결제일시(입금확인일)', '주문일시'], route: ['주문경로'], name: ['상품명(한국어쇼핑몰)', '주문상품명', '상품명'],
    option: ['상품옵션', '옵션+판매가'], qty: ['수량'], gross: ['상품구매금액'], pay: ['총실결제금액(최초정보)(krw)', '품목별결제금액'],
    buyer: ['주문자명'], buyerPhone: ['주문자휴대전화'], recipient: ['수령인'], phone: ['수령인휴대전화'],
    zip: ['수령인우편번호'], addr: ['수령인주소(전체)'], memo: ['배송메시지'], orderNo: ['주문번호'], itemNo: ['품목별주문번호'],
  },
  supply: {
    date: ['발주서업로드일자', '주문일'], name: ['상품명', '품명'], option: ['고객선택옵션', '상품옵션(확인필수)', '옵션'], qty: ['주문수량'],
    price: ['매입가'], ship: ['공급사배송비'], recipient: ['수령인명', '받는고객'], phone: ['수령인연락처', '받는핸드폰'], zip: ['우편번호'], addr: ['주소', '받는주소'],
    memo: ['배송시요청사항'], orderNo: ['주문번호'], itemNo: ['주문상품고유번호'], gift: ['사은품'], giftQty: ['사은품수량'], extra: ['추가구성상품'],
    courier: ['택배사**'], invoice: ['배송번호'],
  },
  template: {
    no: ['번호'], orderNo: ['주문번호'], date: ['주문일'], name: ['통일상품명'], qty: ['수량'], units: ['입수'], price: ['정산단가(원)'],
    amount: ['정산금액(원)'], ship: ['배송비(원)'], recipient: ['수취인'], phone: ['연락처'], zip: ['우편번호'], addr: ['주소'],
    memo: ['배송메세지'], courier: ['택배사'], invoice: ['송장번호'], note: ['비고'],
  },
  lotte: {
    name: ['상품명1'], qty: ['수량'], recipient: ['받는사람'], phone: ['전화번호1', '전화번호2'], zip: ['우편번호'], addr: ['주소'],
    memo: ['배송메시지'], note: ['특기사항'], senderName: ['보내는사람(지정)'],
  },
};
const REQUIRED = {
  cafe24: ['paidAt', 'name', 'qty', 'recipient', 'addr', 'orderNo'],
  supply: ['name', 'qty', 'recipient', 'addr'],
  template: ['name', 'qty', 'recipient', 'addr', 'orderNo'],
  lotte: ['name', 'qty', 'recipient', 'addr'],
};
const sq = s => squash(String(s ?? '').replace(/\*/g, '*'));

// rowsArr: [[cell…]] (cell = {text,…}) 에서 헤더 행 찾기
function findHeader(grid, kind, maxScan = 20) {
  const alias = ALIAS[kind], need = REQUIRED[kind];
  const rows = [...grid.keys()].sort((a, b) => a - b).filter(r => r <= maxScan);
  for (const r of rows) {
    const row = grid.get(r);
    const byName = new Map();
    for (const [col, v] of row) { const k = sq(v.text); if (k && !byName.has(k)) byName.set(k, col); }
    const map = {};
    for (const [field, names] of Object.entries(alias)) {
      for (const n of names) if (byName.has(sq(n))) { map[field] = byName.get(sq(n)); break; }
    }
    if (need.every(f => map[f] !== undefined)) return { row: r, map, names: [...byName.keys()] };
  }
  return null;
}

const isInvoiceSample = names => names.includes(sq('운임구분')) || names.includes(sq('수량(A타입)')) || names.includes(sq('상품상세1'));

/** 파일 하나를 읽어 {kind, ...} 반환. 실패해도 예외를 던지지 않고 kind:'unknown'|'error'로 돌려준다. */
export async function readInput(file, ctx = {}) {
  const { name, bytes } = file;
  const out = { name, size: bytes.length, hash: await sha256Hex(bytes), kind: 'unknown', warnings: [], rows: [], yearRef: ctx.yearRef };
  try {
    if (/\.csv$/i.test(name)) return await readCsv(out, bytes);
    if (/\.xlsx$/i.test(name) || (bytes[0] === 0x50 && bytes[1] === 0x4b)) return await readXlsxFile(out, bytes, ctx);
    out.reason = '지원하지 않는 파일 형식(csv/xlsx만 지원)';
  } catch (e) {
    out.kind = 'error'; out.reason = `파일을 읽을 수 없음: ${e.message}`;
  }
  return out;
}

async function readCsv(out, bytes) {
  const rows = parseCsv(decodeCsv(bytes));
  const grid = new Map();
  rows.slice(0, 400).forEach((r, i) => grid.set(i + 1, new Map(r.map((t, c) => [c + 1, { text: t.trim(), kind: 'text' }]))));
  const h = findHeader(grid, 'cafe24');
  if (!h) { out.reason = 'CSV 헤더가 카페24 주문 양식(주문번호·수령인·수령인 주소(전체) 등)과 일치하지 않음'; return out; }
  out.kind = 'cafe24';
  const all = new Map(rows.map((r, i) => [i + 1, new Map(r.map((t, c) => [c + 1, { text: t.trim(), kind: 'text' }]))]));
  parseCafe24(out, all, h);
  return out;
}

function parseCafe24(out, grid, h) {
  const m = h.map;
  const get = (row, f) => (m[f] === undefined ? null : row.get(m[f]) || null);
  for (const [r, row] of grid) {
    if (r <= h.row) continue;
    const w = [];
    const name = unEsc(txt(get(row, 'name')));
    if (!name && !txt(get(row, 'orderNo'))) continue;
    const pay = num(get(row, 'pay')), gross = num(get(row, 'gross'));
    const paid = parseDateText(txt(get(row, 'paidAt')));
    out.rows.push({
      src: { row: r }, orderNo: txt(get(row, 'orderNo')), itemNo: txt(get(row, 'itemNo')), date: paid,
      route: txt(get(row, 'route')), name, option: unEsc(txt(get(row, 'option'))), qty: num(get(row, 'qty')),
      gross, pay, buyer: txt(get(row, 'buyer')), buyerPhone: txt(get(row, 'buyerPhone')),
      recipient: txt(get(row, 'recipient')), phone: txt(get(row, 'phone')), zip: normZip(txt(get(row, 'zip')), w), addr: txt(get(row, 'addr')),
      memo: txt(get(row, 'memo')), warnings: w,
    });
  }
  out.rowCount = out.rows.length;
  out.check = fileCheck(out);
}
const normZip = (t, warns) => {
  if (/^\d{4}$/.test(t)) { warns.push('우편번호 4자리 → 앞자리 0 보정(확인 권장)'); return '0' + t; }
  return t;
};

// 분류 실패 진단: 개인정보가 섞이지 않도록 '양식에 정의된 열 이름'과 찾았는지 여부만 돌려준다(시트 셀 원문은 쓰지 않음).
const FIELD_LABEL = { paidAt: '결제일시', name: '상품명', qty: '수량', recipient: '받는 사람', addr: '주소', orderNo: '주문번호', phone: '연락처' };
function diagnoseSheet(grid) {
  let best = null;
  const rows = [...grid.keys()].sort((a, b) => a - b).filter(r => r <= 20);
  for (const kind of ['template', 'supply', 'lotte']) {
    for (const r of rows) {
      const byName = new Set([...grid.get(r).values()].map(v => sq(v.text)).filter(Boolean));
      const matched = [], missing = [];
      for (const f of REQUIRED[kind]) {
        const hit = ALIAS[kind][f].find(n => byName.has(sq(n)));
        hit ? matched.push(hit) : missing.push({ label: FIELD_LABEL[f] || f, expected: ALIAS[kind][f] });
      }
      if (matched.length < 2) continue; // 헤더 행으로 볼 수 없는 행(데이터일 수 있음)은 쓰지 않는다
      if (!best || missing.length < best.missing.length || (missing.length === best.missing.length && matched.length > best.matched.length)) best = { kind, row: r, matched, missing };
    }
  }
  return best;
}
const KIND_LABEL = { template: '통일 상품명 템플릿', supply: '공급사 포맷', lotte: '롯데 포맷' };

async function readXlsxFile(out, bytes, ctx) {
  const book = await openXlsx(bytes);
  const names = book.sheets.map(s => s.name);
  if (names.includes('발주DB') && names.includes('상품마스터')) { out.kind = 'base'; out.sheets = names; return out; }
  const found = [], diag = [];
  for (const sh of book.sheets) {
    if (sh.state !== 'visible') { diag.push(`시트 '${sh.name}': 숨겨진 시트라 건너뜀`); continue; }
    let grid;
    try { grid = await readGrid(book, sh.name, { maxRows: 5000 }); } catch { diag.push(`시트 '${sh.name}': 읽지 못함`); continue; }
    if (!grid.size) { diag.push(`시트 '${sh.name}': 비어 있음`); continue; }
    // 송장 양식 샘플(롯데 B-type)은 먼저 판별
    const sample = [...grid.entries()].filter(([r]) => r <= 5).find(([, row]) => {
      const set = new Set([...row.values()].map(v => sq(v.text)));
      return set.has(sq('보내는사람(지정)')) && (set.has(sq('운임구분')) || set.has(sq('상품상세1')) || set.has(sq('수량(A타입)')));
    });
    if (sample) { found.push({ sh, grid, kind: 'invoice-sample', h: { row: sample[0], names: [], map: {} } }); continue; }
    const probe = kind => ({ kind, h: findHeader(grid, kind) });
    // 우선순위: 송장 샘플 → 통일 상품명 템플릿 → 공급사 포맷 → 롯데(지정송하인) 포맷
    const t = probe('template');
    if (t.h) { found.push({ sh, grid, kind: 'template', h: t.h }); continue; }
    const s = probe('supply');
    if (s.h) { found.push({ sh, grid, kind: 'supply', h: s.h }); continue; }
    const l = probe('lotte');
    if (l.h) {
      found.push({ sh, grid, kind: isInvoiceSample(l.h.names) ? 'invoice-sample' : 'lotte', h: l.h });
      continue;
    }
    const d = diagnoseSheet(grid);
    diag.push(d ? `시트 '${sh.name}': ${KIND_LABEL[d.kind]}과 가장 비슷함(${d.row}행) — 없는 열: ${d.missing.map(m => `${m.label}(${m.expected.join(' 또는 ')})`).join(', ') || '없음'}`
      : `시트 '${sh.name}': 앞쪽 20행 안에서 양식의 열 이름(상품명·수량·수령인·주소 등)을 찾지 못함`);
    // 헤더가 양식과 비슷하지만 필수열이 빠진 경우 사유 기록
    const first = grid.get([...grid.keys()].sort((a, b) => a - b)[0]);
    if (first && [...first.values()].some(v => /수취인|수령인|받는사람/.test(v.text))) out.warnings.push(`시트 '${sh.name}': 수취인 열은 있으나 필수 열(상품명·수량·주소 등)이 부족해 건너뜀`);
  }
  if (!found.length) { out.reason = '알려진 발주서 양식(통일 상품명 템플릿 / 공급사 포맷 / 롯데 포맷)과 시트·헤더가 일치하지 않음'; out.diag = diag; return out; }
  if (found.some(f => f.kind === 'invoice-sample')) {
    out.kind = 'invoice-sample';
    out.sender = senderFromSample(found.find(f => f.kind === 'invoice-sample'));
    return out;
  }
  const kinds = new Set(found.map(f => f.kind));
  if (kinds.size > 1) { out.reason = `한 파일에 서로 다른 양식(${[...kinds].join(', ')})이 섞여 있어 자동 분류하지 않음`; return out; }
  out.kind = 'vendor'; out.format = found[0].kind;
  out.sheetsRead = found.map(f => f.sh.name);
  out.sheetsSkipped = names.filter(n => !out.sheetsRead.includes(n));
  const vendorNames = new Set();
  for (const f of found) {
    if (f.kind === 'template') vendorNames.add(vendorFromSheet(f.grid, f.h.row));
    parseVendorSheet(out, f);
  }
  vendorNames.delete(''); vendorNames.delete(null);
  out.sheetVendor = [...vendorNames][0] || null;
  if (vendorNames.size > 1) out.warnings.push('시트별 거래처명이 다름: ' + [...vendorNames].join(', '));
  out.rowCount = out.rows.length;
  out.check = fileCheck(out);
  void ctx;
  return out;
}

function vendorFromSheet(grid, headerRow) {
  for (let r = 1; r < headerRow; r++) {
    const row = grid.get(r); if (!row) continue;
    const cells = [...row.entries()].sort((a, b) => a[0] - b[0]).map(([, v]) => v.text.trim());
    const i = cells.findIndex(t => t === '위탁사' || t === '공구' || t === '공구사');
    if (i >= 0) { const nx = cells.slice(i + 1).find(t => t && !/^발주일$/.test(t)); return nx || ''; }
  }
  return '';
}

function senderFromSample(f) {
  const m = f.h.map, rows = [...f.grid.entries()].sort((a, b) => a[0] - b[0]).filter(([r]) => r > f.h.row);
  const nameCol = f.grid.get(f.h.row);
  const find = label => { for (const [c, v] of nameCol) if (sq(v.text) === sq(label)) return c; return null; };
  const cN = find('보내는사람(지정)'), cP = find('전화번호1(지정)'), cZ = find('우편번호(지정)'), cA = find('주소(지정)');
  const first = rows.find(([, r]) => cN && r.get(cN)?.text);
  if (!first) return null;
  const row = first[1];
  void m;
  return { name: txt(row.get(cN)), phone: cP ? txt(row.get(cP)) : '', zip: cZ ? txt(row.get(cZ)) : '', addr: cA ? txt(row.get(cA)) : '' };
}

function parseVendorSheet(out, f) {
  const m = f.h.map, grid = f.grid, kind = f.kind;
  const get = (row, k) => (m[k] === undefined ? null : row.get(m[k]) || null);
  const yearRef = out.yearRef;
  for (const [r, row] of [...grid.entries()].sort((a, b) => a[0] - b[0])) {
    if (r <= f.h.row) continue;
    const w = [];
    const name = unEsc(txt(get(row, 'name')));
    if (!name) {
      // 품명은 비었는데 받는 사람·주소·수량이 있으면 주문 행이 빠진 것일 수 있어 기록한다(합계·빈 줄은 제외)
      const looks = [txt(get(row, 'recipient')), txt(get(row, 'addr')), txt(get(row, 'qty'))].filter(Boolean).length;
      if (looks >= 2 && !/합계|총계|소계/.test(txt(get(row, 'no')) + txt(get(row, 'recipient')))) (out.skippedRows ??= []).push({ sheet: f.sh.name, row: r });
      continue;
    }
    if (kind === 'template') {
      const no = get(row, 'no');
      if (no && no.kind === 'text' && /합계|총|계/.test(no.text)) continue; // 합계 행
      if (!/^\d+$/.test(txt(no) || '') && !(no && no.kind === 'number')) {
        if (!txt(get(row, 'recipient'))) continue;
      }
    }
    const qty = num(get(row, 'qty'));
    const ur = get(row, 'units');
    let unitsHint = ur && ur.kind === 'number' ? ur.num : null;
    if (ur && ur.kind === 'error') w.push('입수 셀이 오류값(#NAME? 등) — 무시하고 발주DB 입수 사용');
    const rec = {
      src: { sheet: f.sh.name, row: r }, name, option: unEsc(txt(get(row, 'option'))), qty, unitsHint,
      priceHint: num(get(row, 'price')) ?? (kind === 'supply' ? num(get(row, 'price')) : null),
      ship: num(get(row, 'ship')), recipient: txt(get(row, 'recipient')), phone: phoneFix(get(row, 'phone'), w),
      zip: zipFix(get(row, 'zip'), w), addr: txt(get(row, 'addr')), memo: txt(get(row, 'memo')),
      orderNo: idText(get(row, 'orderNo')).text, itemNo: idText(get(row, 'itemNo')).text, note: txt(get(row, 'note')),
      date: dateOf(get(row, 'date'), yearRef), courier: txt(get(row, 'courier')), invoice: idText(get(row, 'invoice')).text, warnings: w,
    };
    if (kind === 'supply') {
      const g = txt(get(row, 'gift')), gq = num(get(row, 'giftQty')), ex = txt(get(row, 'extra'));
      if ((g && (gq === null || gq > 0)) || ex) rec.giftOrExtra = [g && `사은품: ${g}`, ex && `추가구성: ${ex}`].filter(Boolean).join(' / ');
    }
    if (kind === 'lotte') {
      const recipient = txt(get(row, 'recipient'));
      if (!recipient) continue;
    }
    out.rows.push(rec);
  }
}

function dateOf(v, yearRef) {
  if (!v) return null;
  if (v.kind === 'number' && v.date) return Math.floor(v.num);
  if (v.kind === 'number' && v.num > 30000 && v.num < 80000) return Math.floor(v.num);
  return parseDateText(txt(v), yearRef);
}

export function channelOf(vendorName) {
  const n = normVendor(vendorName);
  return SETTINGS.gonggu.some(g => n.includes(normVendor(g))) ? '공구' : '위탁사';
}

/** 거래처 식별: 파일명 + 시트 문구. 서로 다르면 충돌. */
export function identifyVendor(parsed, vendors) {
  const base = parsed.name.replace(/\.[^.]+$/, '');
  const a = findVendor(vendors, base).vendor;
  const b = parsed.sheetVendor ? findVendor(vendors, parsed.sheetVendor).vendor : null;
  if (a && b && a.norm !== b.norm) return { vendor: null, conflict: `파일명(${a.name})과 시트 안 거래처(${b.name})가 다름` };
  if (parsed.sheetVendor && !b) return { vendor: a || null, note: `시트 거래처 '${parsed.sheetVendor}'는 발주DB에 이력 없음` , unknownSheetVendor: parsed.sheetVendor };
  return { vendor: b || a || null, via: b ? '시트' : a ? '파일명' : null };
}

export { toSerial };

// 업로드 직후 파일 점검: 행 수 대조, 같은 줄 중복, 수량 이상. 개인정보는 쓰지 않고 시트명·행 번호·개수만 돌려준다.
export function fileCheck(p) {
  const items = [];
  const sk = p.skippedRows || [];
  if (sk.length) items.push({ level: 'bad', code: 'skipped', text: `품명이 비어 읽지 못한 행 ${sk.length}건(받는 사람·주소·수량은 있음): ${sk.slice(0, 8).map(x => `${x.sheet ? x.sheet + ' ' : ''}${x.row}행`).join(', ')}${sk.length > 8 ? ' …' : ''} — 원본 엑셀에서 품명을 확인하세요` });
  const seen = new Map();
  for (const r of p.rows) {
    const key = [r.orderNo, r.itemNo, r.name, r.option, r.recipient, r.addr, r.orderNo ? '' : r.qty].join('\u0001');
    (seen.get(key) || seen.set(key, []).get(key)).push(r);
  }
  const dups = [...seen.values()].filter(a => a.length > 1);
  if (dups.length) items.push({ level: 'warn', code: 'dup', text: `같은 주문번호·품명·받는 사람·주소가 반복된 줄 ${dups.length}묶음(${dups.reduce((a, x) => a + x.length, 0)}행): ${dups.slice(0, 4).map(a => a.map(x => `${x.src.sheet ? x.src.sheet + ' ' : ''}${x.src.row}행`).join('·')).join(', ')} — 진짜 2건이 아니라면 하나를 빼야 해요` });
  const odd = p.rows.filter(r => r.qty == null || !(r.qty > 0) || !Number.isInteger(r.qty) || r.qty > 1000);
  if (odd.length) items.push({ level: 'bad', code: 'qty', text: `수량이 비었거나 0·소수·1000 초과인 행 ${odd.length}건: ${odd.slice(0, 8).map(x => `${x.src.sheet ? x.src.sheet + ' ' : ''}${x.src.row}행`).join(', ')}${odd.length > 8 ? ' …' : ''}` });
  return { read: p.rows.length, items };
}
