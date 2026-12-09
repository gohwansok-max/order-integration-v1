// 신제품·구성 직접 지정: 발주DB에 없는 품목을 화면에서 추가하고, 한 줄에 들어 있는 세트(예: 블랙20+헤이즐넛20+디카페인20)를
// 구성 품목 수만큼 칸으로 나눠 각각 지정한다. 입력은 decisions.newItems / decisions.multi 에만 저장한다(원본 파일·학습 결과는 바꾸지 않음).
//  decisions.newItems[key] = { key, sans, product, units, bulk, price|null }
//  decisions.multi[보류ID]  = [{ key, mult }, ...]   (각 칸이 한 줄: 수량 = 주문 수량 × mult)
import { squash } from './util.js';

// "구성=블랙20+ 헤이즐넛20 + 디카페인20" → [{name:'블랙', n:20}, ...]. 숫자가 없으면 n=null.
export function parseComposition(text) {
  const raw = String(text ?? '');
  const body = raw.includes('=') ? raw.split('=').slice(1).join('=') : raw;
  const parts = body.split(/\s*[+＋]\s*/).map(s => s.trim()).filter(Boolean);
  const out = [];
  for (const p of parts) {
    const m = /^([가-힣A-Za-z][가-힣A-Za-z\s]*?)\s*(\d+)\s*(?:개|알|입)?$/.exec(p);
    if (m) out.push({ name: m[1].replace(/\s+/g, ''), n: +m[2], text: p });
    else if (/^[가-힣A-Za-z][가-힣A-Za-z\s]*$/.test(p)) out.push({ name: p.replace(/\s+/g, ''), n: null, text: p });
  }
  return out.length >= 2 ? out : [];
}

// 구성 한 칸에 대한 신규 품목 초안(사용자가 고칠 수 있음)
export function suggestItem(comp, { bulk, known = [] } = {}) {
  const sans = bulk ? `벌크-${comp.n ?? ''}${comp.name}` : `${comp.name}${comp.n ? comp.n + '개입' : ''}`;
  const near = known.find(e => e.core && squash(e.core) === squash(comp.name));
  return { sans, product: near?.product || comp.name, units: comp.n ?? '', bulk: !!bulk, price: '' };
}

// 입력 검사. existing: 이미 있는 key 집합(중복 방지)
export function checkNewItem(raw, existing = new Set()) {
  const sans = String(raw.sans ?? '').replace(/\s+/g, '');
  if (!sans) return { ok: false, msg: '상세상품명을 입력하세요. 예: 벌크-20블랙' };
  if (/[\[\]<>&"]/.test(sans) || sans.length > 40) return { ok: false, msg: '상세상품명에 쓸 수 없는 문자가 있거나 너무 깁니다. ([ ] < > & " 제외, 40자 이하)' };
  const product = String(raw.product ?? '').trim();
  if (!product) return { ok: false, msg: '제품명을 입력하세요. 목록에서 고르면 기존 제품명과 같아져요.' };
  const units = Number(String(raw.units).replace(/[,\s]/g, ''));
  if (!Number.isInteger(units) || units < 1 || units > 100000) return { ok: false, msg: '입수(낱개 수)는 1 이상의 정수로 입력하세요.' };
  const priceStr = String(raw.price ?? '').replace(/[,\s원]/g, '');
  let price = null;
  if (priceStr !== '') { price = Number(priceStr); if (!Number.isFinite(price) || price < 1) return { ok: false, msg: '단가는 1원 이상으로 입력하세요(모르면 비워 두세요).' }; price = Math.round(price); }
  const key = squash(sans);
  if (existing.has(key)) return { ok: false, msg: `'${sans}'는 이미 있는 품목입니다. 목록에서 고르세요.` };
  const bulk = /^벌크-?/.test(sans); // 박스/벌크는 이름으로 판단(벌크-로 시작하면 벌크)
  return { ok: true, item: { key, sans, product, units, bulk, price } };
}

// 신규 품목 → 발주DB 항목과 같은 모양(수동 지정에서 그대로 쓸 수 있게)
export function toEntry(item, tag = '') {
  const core = item.bulk ? item.sans.replace(/^벌크-?\d*/, '') : item.sans.replace(/\d+개입$/, '');
  return { detail: tag ? `[${tag}]${item.sans}` : item.sans, sans: item.sans, key: item.key, count: 0, product: item.product,
    units: item.units, price: item.price, bulk: item.bulk, core, irregular: false, _new: true };
}

// 결정에 따른 품목 찾기: 발주DB(거래처 → 온라인) → 직접 추가한 신규 품목
export function lookupEntry(key, index, fallback, dec) {
  const e = index.catalog.get(key) || fallback?.catalog.get(key);
  if (e) return e;
  const n = dec?.newItems?.[key];
  return n ? toEntry(n) : null;
}

// 구성 지정(칸별 품목·배수)이 모두 채워졌는지
export function multiReady(slots) {
  return Array.isArray(slots) && slots.length >= 2 && slots.every(s => s && s.key && Number.isInteger(s.mult) && s.mult >= 1);
}
