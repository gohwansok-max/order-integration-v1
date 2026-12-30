// 상품명(자유 문구) → 발주DB에서 학습한 상세상품 매칭.
// 정확히 하나로 확정될 때만 변환하고, 세트·사은품·복수 품목·입수 충돌은 보류한다. 없는 태그·품목은 만들지 않는다.
import { squash } from './util.js';
import { stripTag } from './learn.js';
import { SETTINGS } from './settings.js';

const clean = s => String(s ?? '').replace(/\\([\[\]~()])/g, '$1');

// 핵심어(정규식은 squash된 문자열에 적용). 순서 = 긴 것/구체적인 것 먼저.
const CORES = [
  ['블랙쇼핑백', /블랙쇼핑백/],
  ['쇼핑백', /쇼핑백/],
  ['터닝뷰티abc', /터닝뷰티/],
  ['터닝워터', /터닝워터/],
  ['디카페인', /디카페인/],
  ['더블샷', /더블샷/],
  ['슈가프리', /슈가프리/],
  ['대추차', /대추차|꿀대추/],
  ['생강차', /생강차|꿀생강/],
  ['유자차', /유자차|꿀유자/],
  ['헤이즐넛', /헤이즐넛|헤이즐럿/],
  ['바닐라', /바닐라/],
  ['카라멜', /카라멜|마키아또|마끼야또|미끼야또/],
  ['스위트', /스위트|스윗/],
  ['블랙', /블랙/],
];
const LINE = new Set(['슈가프리', '더블샷', '디카페인']); // 제품 라인: 맛 단어보다 우선
const FLAVOR = new Set(['블랙', '헤이즐넛', '바닐라', '카라멜', '스위트']);
const TEA = new Set(['대추차', '생강차', '유자차']);
const GIFT = /사은품|증정|샘플|서비스상품|1\+1|2\+1/;

export function features(raw) {
  const text = squash(clean(raw));
  const hits = [];
  for (const [core, re] of CORES) {
    if (!re.test(text)) continue;
    // '블랙'이 '블랙쇼핑백'의 일부일 때 중복 계산 방지
    if (core === '쇼핑백' && hits.includes('블랙쇼핑백')) continue;
    if (core === '블랙' && hits.includes('블랙쇼핑백') && !/블랙(?!쇼핑백)/.test(text)) continue;
    hits.push(core);
  }
  const counts = [...text.matchAll(/(\d+)(?:개입|개|입|ea)(?!\w*ml)/gi)].map(m => +m[1]);
  const bulkN = (/벌크-?(\d+)/.exec(text) || [])[1];
  return { text, cores: hits, counts, bulk: /벌크/.test(text), bulkN: bulkN ? +bulkN : null,
    gift: GIFT.test(text), plus: /\+/.test(text), lactic: /유산균/.test(text) };
}

// catalog: Map(key → entry) 학습된 상세상품 목록. units/bulk/core는 learn.js의 entry 필드.
export function buildIndex(catalog) {
  const byCore = new Map();
  for (const e of catalog.values()) {
    const k = squash(e.core || e.product || '');
    if (!byCore.has(k)) byCore.set(k, []);
    byCore.get(k).push(e);
  }
  return { catalog, byCore };
}

const exact = (index, s) => index.catalog.get(squash(stripTag(clean(s))));

/**
 * @param {{name?:string, option?:string, unitsHint?:number|null}} q
 * @returns {{ok:true, lines:{entry:object, mult:number}[], notes:string[]} | {ok:false, reason:string, suggest?:object}}
 */
export function resolveItem(q, index, fallbackIndex) {
  const name = clean(q.name), option = clean(q.option);
  const optVal = option.includes('=') ? option.split('=').slice(1).join('=') : option;

  // 1) 상품명 자체가 상세상품과 정확히 일치
  const direct = exact(index, name);
  if (direct) return conflictCheck({ ok: true, lines: [{ entry: direct, mult: 1 }], notes: [] }, q);

  // 2) 옵션이 '상세상품+상세상품' 형태로 정확히 열거된 경우(세트를 옵션이 풀어 쓴 경우)
  const tokens = optVal.split(/[+,]/).map(s => s.trim()).filter(Boolean);
  if (tokens.length) {
    const found = tokens.map(t => exact(index, t));
    if (found.every(Boolean)) {
      return { ok: true, lines: found.map(entry => ({ entry, mult: 1 })), notes: tokens.length > 1 ? ['옵션 열거 기준으로 분리'] : [] };
    }
  }

  // 3) 특징 추출
  let f = features(`${name} ${option}`);
  // 상품명이 '맛A / 맛B …' 선택지 나열이고 옵션 값이 그중 하나(맛 1개)만 가리키면, 선택된 옵션 값만 기준으로 판단
  if (/[\/／,，]/.test(name) && f.cores.length > 1) {
    const fo = features(optVal);
    if (fo.cores.length === 1) f = { ...fo, bulk: fo.bulk || f.bulk, bulkN: fo.bulkN ?? f.bulkN };
  }
  if (f.gift) return { ok: false, reason: '사은품/증정/샘플 문구 포함 — 구성 확인 필요' };
  let cores = f.cores.filter(c => c !== '블랙쇼핑백' && c !== '쇼핑백');
  const bag = f.cores.filter(c => c === '블랙쇼핑백' || c === '쇼핑백');
  if (bag.length && cores.length) return { ok: false, reason: '상품과 쇼핑백이 함께 표기됨 — 세트/구성 확인 필요' };
  if (bag.length) cores = bag.slice(0, 1);
  if (!cores.length) return { ok: false, reason: '품목명을 인식할 수 없음(학습된 품목과 일치 없음)' };

  const notes = [];
  if (f.lactic && cores.includes('디카페인')) notes.push('"유산균" 표기를 디카페인 품목으로 해석');
  const lines = cores.filter(c => LINE.has(c)), flav = cores.filter(c => FLAVOR.has(c)), tea = cores.filter(c => TEA.has(c));
  let core;
  if (lines.length === 1 && !tea.length && (!cores.includes('터닝워터'))) core = lines[0];
  else if (lines.length > 1) return { ok: false, reason: `복수 품목 표기(${lines.join('+')}) — 세트 여부 확인 필요` };
  else if (tea.length === 1 && !flav.length && !lines.length) core = tea[0];
  else if (tea.length > 1) return { ok: false, reason: `세트/복수 품목(${tea.join('+')}) — 옵션에 상세상품 열거 필요` };
  else if (flav.length === 1 && !tea.length) core = flav[0];
  else if (cores.length === 1) core = cores[0];
  else return { ok: false, reason: `복수 품목 표기(${cores.join('+')}) — 확인 필요` };
  if (f.plus && cores.length > 1) return { ok: false, reason: '세트(+) 표기 — 확인 필요' };

  // 4) 입수 결정: 힌트(파일의 입수 열) > 문구 속 N개입(가장 큰 값) > 벌크-N
  const counts = [...f.counts];
  if (f.bulkN) counts.push(f.bulkN);
  // 파일의 입수 열이 '문구 속 개수 × 주문수량'(주문 총 개수)이면 입수 열은 총량이므로 문구의 개수를 한 박스 입수로 본다(예: 디카페인 10ea × 2 = 20).
  const textNs = [...f.counts, ...(f.bulkN ? [f.bulkN] : [])];
  const uh = q.unitsHint && q.qty > 0 && textNs.some(n => n !== q.unitsHint && n * q.qty === q.unitsHint) ? null : q.unitsHint;
  if (uh) counts.unshift(uh);
  const N = counts.length ? (uh || Math.max(...counts)) : null;

  const key = squash(core);
  const sameCore = (index.byCore.get(key) || []);
  const bulks = sameCore.filter(e => e.bulk && !e.irregular && e.units);
  const boxes = sameCore.filter(e => !e.bulk && !e.irregular);
  const boxN = N == null ? [] : boxes.filter(e => e.units === N);
  const bulkN = N == null ? [] : bulks.filter(e => e.units === N);

  let pick = null;
  if (f.bulk || (N && !boxN.length && bulkN.length)) {
    if (N && bulkN.length === 1) pick = bulkN[0];
    else if (!N) return { ok: false, reason: `벌크 표기이나 수량(알)을 알 수 없음(${core})` };
    else if (!bulkN.length) return withSuggest({ ok: false, reason: `벌크-${N}${core} 상세상품이 학습 목록에 없음` }, fallbackIndex, core, N, true);
  } else if (N) {
    if (boxN.length === 1) pick = boxN[0];
    else if (bulkN.length === 1 && !boxN.length) pick = bulkN[0];
    else if (N === 1 && boxes.length === 1) pick = boxes[0];
    else if (!boxN.length) {
      // 입수 환산 규칙(설정): N개 표기 = base개입 × (N/base) 박스. 파일의 입수 열(unitsHint)이 있으면 N과 같을 때만 적용.
      const pr = (SETTINGS.packRules || []).find(x => x.core === core && x.count === N && (!uh || uh === N));
      const base = pr ? boxes.filter(e => e.units === pr.base) : [];
      if (pr && base.length === 1) {
        const m = pr.count / pr.base;
        return { ok: true, lines: [{ entry: base[0], mult: m }], notes: [...notes, `입수 환산(${pr.why}): ${N}개 = ${pr.base}개입 × ${m}박스, 주문수량 × ${m}`] };
      }
      return withSuggest({ ok: false, reason: `${core} ${N}개입에 해당하는 상세상품이 학습 목록에 없음` }, fallbackIndex, core, N, false);
    }
  } else if (boxes.length === 1) {
    pick = boxes[0];
  } else if (boxes.length > 1) {
    return { ok: false, reason: `${core}: 입수 구분 문구가 없음(${boxes.map(e => e.sans).join(' / ')} 중 확인)` };
  }
  if (!pick) return withSuggest({ ok: false, reason: `${core}: 이 목록에 해당 상세상품이 없음` }, fallbackIndex, core, N, false);
  return conflictCheck({ ok: true, lines: [{ entry: pick, mult: 1 }], notes }, q);
}

function conflictCheck(res, q) {
  const e = res.lines[0].entry;
  // 상품명에 적힌 벌크 개수(벌크-50터닝워터의 50)가 발주DB 입수와 같으면, 파일의 입수 열 값이 달라도 상품명을 믿고 변환한다.
  // 파일의 입수 열이 '주문수량 × DB 입수'(주문 총 개수)와 같으면 불일치가 아니다(예: 블랙 2박스, 파일 60 / DB 30).
  if (q.qty > 0 && q.unitsHint && e.units && q.unitsHint === q.qty * e.units) return res;
  const nameBulkN = (/벌크-?(\d+)/.exec(squash(clean(q.name || ''))) || [])[1];
  if (e.bulk && nameBulkN && +nameBulkN === e.units) return res;
  if (q.unitsHint && e.units && q.unitsHint !== e.units && res.lines.length === 1) {
    return { ok: false, reason: `입수 불일치: 파일 ${q.unitsHint} / 발주DB ${e.units} (${e.sans})` };
  }
  return res;
}

function withSuggest(res, fb, core, N, bulk) {
  if (!fb) return res;
  const cands = fb.byCore.get(squash(core)) || [];
  const e = cands.find(x => !x.irregular && !!x.bulk === !!bulk && (N == null || x.units === N));
  if (e) res.suggest = { sans: e.sans, product: e.product, units: e.units, core: e.core, bulk: e.bulk };
  return res;
}
