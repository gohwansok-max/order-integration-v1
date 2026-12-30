// 파싱된 파일 + 학습 결과 → 탭별 입력 행, 보류, 경고, 집계, 송장 그룹.
import { MAX_EXTEND } from './extend.js';
import { squash, fromSerial, mode } from './util.js';
import { multiReady, lookupEntry } from './newitems.js';
import { promoList, promoActive } from './fixes.js';
import { buildIndex, resolveItem, features } from './match.js';
import { identifyVendor, channelOf } from './parse.js';
import { weekFor, CHANNELS } from './learn.js';
import { SETTINGS } from './settings.js';

const COURIERS = ['롯데택배', '우체국', 'CJ대한통운', '한진택배', '직접배송'];

export function prepareLearn(learn) {
  // 온라인: 학습 목록 + (없는 것은 상품마스터의 태그 없는 상세상품으로 보강; 단가 없음)
  const onlineCat = new Map(learn.online.entries);
  const masterCat = new Map();
  for (const m of learn.master.values()) {
    if (/^\[/.test(m.detail) || m.irregular) continue;
    if (!onlineCat.has(m.key ?? squash(m.detail))) {
      masterCat.set(squash(m.detail), { detail: m.detail, sans: m.detail, key: squash(m.detail), count: 0,
        product: learn.productName(m.detail) || (m.bulk ? `벌크-${m.core}` : m.detail), units: m.units ?? (m.bulk ? m.units : null),
        price: null, bulk: m.bulk, core: m.core, irregular: m.irregular, fromMaster: true });
    }
  }
  const merged = new Map([...onlineCat, ...masterCat]);
  const idx = {
    online: buildIndex(merged),
    onlineLearned: buildIndex(onlineCat),
    vendors: new Map([...learn.vendors].map(([k, v]) => [k, buildIndex(v.entries)])),
  };
  return idx;
}

const hold = (h, list) => { list.push(h); return h; };
const dateSerial = s => (s == null ? null : Math.floor(s));

/**
 * @param learn   learnWorkbook 결과
 * @param files   readInput 결과 배열
 * @param opt     {outDate:number(serial), week?:{month,week}, decisions:{vendor:{hash:vendorNorm}, manual:{holdId:key}, accept:{holdId:true}, skipFile:{hash:true}}}
 */
export function buildPlan(learn, files, opt) {
  const idx = prepareLearn(learn);
  const dec = opt.decisions || { vendor: {}, manual: {}, accept: {}, skipFile: {} };
  const out = { rows: { 온라인: [], 위탁사: [], 공구: [] }, holds: [], excluded: [], warnings: [], fileStats: [], seenHash: new Map(), orderSeen: new Map() };
  const wk = opt.week || weekFor(opt.outDate, learn.weekAnchors);
  out.week = wk;
  const outYmd = fromSerial(opt.outDate);
  out.month = `${outYmd.m}월`;
  let idn = 0;

  for (const f of files) {
    const st = { name: f.name, hash: f.hash, kind: f.kind, read: f.rows?.length ?? 0, converted: 0, held: 0, status: 'ok', note: '', vendor: null, channel: null };
    out.fileStats.push(st);
    if (f.kind === 'base') { st.status = 'base'; st.note = '기준 발주통합(읽기 전용)'; continue; }
    if (f.kind === 'invoice-sample') { st.status = 'sample'; st.note = '송장 양식 샘플(송하인 정보만 사용)'; continue; }
    if (f.kind === 'error' || f.kind === 'unknown') { st.status = 'unclassified'; st.note = f.reason || '분류 불가'; st.diag = f.diag || null; st.read = null; continue; }
    if (out.seenHash.has(f.hash)) { st.status = 'duplicate'; st.note = `내용이 같은 파일(${out.seenHash.get(f.hash)})이 이미 있어 집계에서 제외`; out.warnings.push(`중복 파일: ${f.name} = ${out.seenHash.get(f.hash)}`); continue; }
    out.seenHash.set(f.hash, f.name);
    if (dec.skipFile?.[f.hash]) {
      // 제외는 사유를 남겨야 추적된다(사유 없으면 최종 검증에서 실패 처리)
      const why = typeof dec.skipFile[f.hash] === 'string' ? dec.skipFile[f.hash].trim() : '';
      st.status = 'skipped'; st.skipReason = why; st.note = `사용자가 제외함${why ? ` — 사유: ${why}` : ' — 사유 미기재'}`;
      st.excluded = f.rows?.length ?? 0;
      for (const r of f.rows || []) out.excluded.push({ id: `${f.hash.slice(0, 8)}:${r.src.sheet ?? ''}:${r.src.row}`, file: f.name, src: r.src, channel: null, item: r.name, option: r.option, qty: r.qty, reason: why, holdReason: '파일 제외' });
      continue;
    }
    for (const w of f.warnings) out.warnings.push(`${f.name}: ${w}`);

    if (f.kind === 'cafe24') { st.channel = '온라인'; doCafe24(f, st); continue; }

    // 거래처 파일
    let vendor = null;
    if (dec.vendor?.[f.hash]) vendor = learn.vendors.get(dec.vendor[f.hash]) || null;
    else {
      const id = identifyVendor(f, learn.vendors);
      if (id.conflict) { st.status = 'held-file'; st.note = id.conflict; holdFile(f, st, id.conflict); continue; }
      if (id.unknownSheetVendor && !id.vendor) { st.status = 'held-file'; st.note = id.note; holdFile(f, st, id.note); continue; }
      vendor = id.vendor;
    }
    if (!vendor) { st.status = 'held-file'; st.note = '거래처를 확정할 수 없음(파일명·시트에 발주DB 거래처가 없음) — 거래처를 직접 선택하세요'; holdFile(f, st, st.note); continue; }
    st.vendor = vendor.name; st.channel = channelOf(vendor.name);
    doVendor(f, st, vendor);
  }

  function holdFile(f, st, reason) {
    for (const r of f.rows) holdRow(f, st, null, r, reason, { kind: 'file' });
  }
  function holdRow(f, st, ch, r, reason, extra = {}) {
    const id = `${f.hash.slice(0, 8)}:${r.src.sheet ?? ''}:${r.src.row}`;
    // 사용자가 사유를 남겨 제외한 행은 보류가 아니라 '제외(사유)'로 추적한다.
    const why = String(dec.excludeRow?.[id] ?? '').trim();
    if (why) {
      st.excluded = (st.excluded || 0) + 1;
      out.excluded.push({ id, file: f.name, src: r.src, channel: ch, item: r.name, option: r.option, qty: r.qty, reason: why, holdReason: reason });
      return null;
    }
    st.held++;
    return hold({ id, file: f.name, fileHash: f.hash, src: r.src, channel: ch,
      item: r.name, option: r.option, qty: r.qty, orderNo: r.orderNo, reason, kind: 'row', ...extra }, out.holds);
  }
  function noteOrder(no, f) {
    if (!no) return;
    const k = `${no}`;
    if (out.orderSeen.has(k) && out.orderSeen.get(k) !== f.hash) out.warnings.push(`주문번호 중복(파일 간): ${k}`);
    else out.orderSeen.set(k, f.hash);
  }

  function resolve(f, r, index, fallback, holdId) {
    // 구성 직접 지정(한 줄을 여러 품목으로 나눔). 발주DB에 없는 신규 품목도 직접 추가해 고를 수 있다.
    const slots = dec.multi?.[holdId];
    if (multiReady(slots)) {
      const lines = slots.map(sl => ({ entry: lookupEntry(sl.key, index, fallback, dec), mult: sl.mult }));
      if (lines.every(l => l.entry)) return { ok: true, lines, notes: [`구성 직접 지정(${lines.length}품목)`, ...lines.filter(l => l.entry._new).map(l => `신규 품목 직접 추가: ${l.entry.sans}`)] };
    }
    const manualKey = dec.manual?.[holdId];
    if (manualKey) {
      const e = lookupEntry(manualKey, index, fallback, dec);
      if (e) return { ok: true, lines: [{ entry: e, mult: 1 }], notes: ['수동 지정', ...(e._new ? [`신규 품목 직접 추가: ${e.sans}`] : [])] };
    }
    const res = resolveItem({ name: r.name, option: r.option, unitsHint: r.unitsHint, qty: r.qty }, index, fallback);
    if (!res.ok && res.suggest && dec.accept?.[holdId]) {
      const e = [...(fallback?.catalog.values() || [])].find(x => x.sans === res.suggest.sans);
      if (e) return { ok: true, lines: [{ entry: e, mult: 1 }], notes: ['제안 승인'] };
    }
    // 담당자가 구성품별로 줄을 나눠 '마켓 자체 품목 코드'에 품목을 적어 둔 행: 자동으로는 세트·복수 품목이라 보류되지만
    // 코드가 학습된 품목 하나로 확정되고 그 품목이 이 줄의 상품명·옵션에 있는 구성품이면 코드를 따른다.
    if (!res.ok && r.codeDistinct && r.itemCode) {
      const c = resolveItem({ name: r.itemCode, option: '' }, index, fallback);
      if (c.ok && c.lines.length === 1) {
        const coreOf = features(r.itemCode).cores[0], rowCores = features(`${r.name} ${r.option}`).cores;
        if (coreOf && rowCores.includes(coreOf)) return { ok: true, lines: c.lines, notes: [`품목 코드 '${r.itemCode}' 기준(줄을 미리 나눈 주문)`], viaCode: true };
      }
    }
    return res;
  }

  // 카페24 '총 실결제금액'은 주문 단위 값이라 다품목 주문에서는 모든 품목 행에 같은 값이 반복된다.
  // 같은 주문번호 행이 2개 이상이면 주문 결제액을 품목에 나눠 담는다(품목 합 = 주문 결제액).
  // 가중치: 발주DB의 '구매처·품목별 개당 판매가' 이력 최빈값 × 수량(수작업 정산과 같은 기준). 이력이 없는 품목이 있으면 상품구매금액 비율.
  function orderShares(f, rows) {
    const g = new Map();
    for (const r of rows) if (r.orderNo) (g.get(r.orderNo) || g.set(r.orderNo, []).get(r.orderNo)).push(r);
    const share = new Map(), basis = new Map();
    const histWeight = r => {
      const res = resolve(f, r, idx.online, null, `${f.hash.slice(0, 8)}::${r.src.row}`);
      if (!res.ok) return null;
      let w = 0;
      for (const l of res.lines) {
        const u = learn.online.unitSales.get(`${r.route}|${l.entry.key}`);
        if (!(u > 0)) return null;
        w += u * r.qty * l.mult;
      }
      return w;
    };
    for (const list of g.values()) {
      if (list.length < 2) continue;
      if (list.every(r => r.preSplit)) continue; // 줄마다 결제금액이 이미 나눠 적힌 주문은 다시 나누지 않는다
      const pay = list[0].pay;
      if (new Set(list.map(r => r.pay)).size !== 1 || !(pay > 0)) continue;
      let w = list.map(histWeight), how = '개당 판매가 이력';
      if (w.some(x => !(x > 0))) { w = list.map(r => r.gross); how = '상품구매금액'; }
      if (w.some(x => !(x > 0))) continue;
      const wsum = w.reduce((x, y) => x + y, 0);
      let used = 0;
      list.forEach((r, i) => {
        const v = i === list.length - 1 ? pay - used : Math.round(pay * w[i] / wsum);
        used += v; share.set(r, v); basis.set(r, how);
      });
    }
    return { share, basis };
  }

  function doCafe24(f, st) {
    const fees = learn.online.fees;
    const { share: shares, basis: shareBasis } = orderShares(f, f.rows);
    for (const r of f.rows) {
      const holdId = `${f.hash.slice(0, 8)}::${r.src.row}`;
      noteOrder(r.orderNo && r.itemNo ? r.itemNo : null, f);
      if (!(r.qty > 0)) { holdRow(f, st, '온라인', r, '수량이 0이거나 숫자가 아님'); continue; }
      const res = resolve(f, r, idx.online, null, holdId);
      if (!res.ok) { holdRow(f, st, '온라인', r, res.reason, { suggest: res.suggest }); continue; }
      const fee = fees.get(r.route) ?? SETTINGS.feeDefaults?.[r.route];
      if (fee === undefined) { holdRow(f, st, '온라인', r, `수수료율을 학습하지 못한 구매처: ${r.route || '(비어 있음)'}`); continue; }
      const sale = shares.has(r) ? shares.get(r) : r.pay > 0 ? r.pay : r.gross > 0 ? r.gross : null;
      if (sale == null && r.route !== '자사몰') { holdRow(f, st, '온라인', r, '판매가(총 실결제금액)를 알 수 없음'); continue; }
      const weights = res.lines.map(l => l.entry.price || 1);
      const wsum = weights.reduce((a, b) => a + b, 0);
      let bad = null;
      const rows = res.lines.map((l, i) => {
        const e = l.entry, qty = r.qty * l.mult;
        if (!e.units) { bad = `입수를 알 수 없음(${e.sans})`; return null; }
        // 사용자가 입력한 행사가(구매처·품목별 개당 판매가). 카페24 CSV에는 행사·쿠폰 정보가 없어 사람이 알려 준다.
        const pr = promoList(dec).find(p => p.scope === 'online' && p.owner === r.route && p.key === e.key && promoActive(p, dateSerial(r.date) ?? opt.outDate));
        const evIn = pr ? { unit: pr.price, label: pr.label } : dec.eventPrice?.[`${r.route}|${e.key}`];
        const ev = evIn && evIn.unit > 0 ? { unit: Math.round(evIn.unit), label: String(evIn.label || '행사가').trim() } : null;
        return {
          채널: '온라인', 월: out.month, 주: wk.week, 발주일: opt.outDate, 주문일: dateSerial(r.date) ?? opt.outDate, '유,무상': '유상',
          구매처: r.route, 상세구매처: r.route, 제품명: e.product, 상세상품: e.detail, 수량: qty, units: e.units,
          판매가: ev ? ev.unit * qty : sale == null ? null : (res.lines.length > 1 ? Math.round(sale * weights[i] / wsum) : sale), fee, 행사: ev ? ev.label : '',
          _event: ev ? { unit: ev.unit, label: ev.label, paidSale: sale == null ? null : (res.lines.length > 1 ? Math.round(sale * weights[i] / wsum) : sale) } : null,
          구매자명: r.buyer, 구매자연락처: r.buyerPhone, 수취인명: r.recipient, '수취인 연락처': r.phone, 우편번호: r.zip, 주소: r.addr,
          배송메세지: r.memo, 택배사: SETTINGS.defaultCourier, 주문고유번호: r.orderNo, 품목번호: r.itemNo,
          _src: { file: f.name, row: r.src.row }, _notes: [...res.notes, ...res.lines.filter(l => l.entry._edited).map(l => `기준 수정(화면): ${l.entry.sans}`), ...r.warnings, ...(ev ? [`행사가 적용(${ev.label}): 개당 ${ev.unit}원 (사용자 입력)`] : []), ...(shares.has(r) ? [`다품목 주문: 주문 결제액 ${r.pay}원을 ${shareBasis.get(r)} 비율로 배분`] : [])],
          _orig: { name: r.name, option: r.option, qty: r.qty, sale, orderPay: r.pay, split: shares.has(r) }, _mult: l.mult,
        };
      });
      if (bad) { holdRow(f, st, '온라인', r, bad); continue; }
      for (const row of rows) { out.rows.온라인.push(row); st.converted++; }
      if (res.lines.length > 1) st.converted -= res.lines.length - 1;
      for (const w of r.warnings) out.warnings.push(`${f.name} ${r.src.row}행: ${w}`);
    }
  }

  function doVendor(f, st, vendor) {
    const ch = st.channel;
    const index = idx.vendors.get(vendor.norm);
    for (const r of f.rows) {
      const holdId = `${f.hash.slice(0, 8)}:${r.src.sheet ?? ''}:${r.src.row}`;
      noteOrder(r.orderNo, f);
      if (!(r.qty > 0)) { holdRow(f, st, ch, r, '수량이 0이거나 숫자가 아님'); continue; }
      if (r.giftOrExtra) { holdRow(f, st, ch, r, `사은품/추가구성 포함(${r.giftOrExtra}) — 구성 확인 필요`); continue; }
      const res = resolve(f, r, index, idx.online, holdId);
      if (!res.ok) { holdRow(f, st, ch, r, res.reason, { suggest: res.suggest }); continue; }
      // 수량 배수 규칙(설정): 구성을 화면에서 직접 나눈 행(multi)에는 적용하지 않는다
      const rule = dec.multi?.[holdId] ? null : (SETTINGS.qtyRules || []).find(x => squash(vendor.name).includes(squash(x.vendor)) && squash(r.name).includes(squash(x.name)));
      if (rule && res.lines.length === 1) {
        res.lines = res.lines.map(l => ({ ...l, mult: l.mult * rule.mult }));
        res.notes = [...res.notes, `수량 ×${rule.mult}(${rule.why}): 주문수량 ${r.qty} → ${r.qty * rule.mult}`];
      }
      let bad = null;
      const made = res.lines.map(l => {
        const e = l.entry, qty = r.qty * l.mult;
        if (!e.units) { bad = `입수를 알 수 없음(${e.sans})`; return null; }
        const own = index.catalog.has(e.key);
        let price = own || e._new ? e.price : null;
        const notes = [...res.notes, ...r.warnings, ...(e._edited ? [`기준 수정(화면): ${e.sans}`] : []), ...(e._promo ? [`행사가 적용(${e._promo}): 단가 ${e.price}원 (사용자 입력 기간)`] : [])];
        const accepted = !own;
        const detail = /^\[/.test(e.detail) ? e.detail : (vendor.tag ? `[${vendor.tag}]${e.sans}` : e.sans);
        if (price == null) {
          if (r.priceHint > 0) { price = r.priceHint; notes.push('DB 단가 없음 → 파일 단가 사용'); }
          else { bad = `정산 단가 이력이 없음(${e.sans})`; return null; }
        } else if (r.priceHint > 0 && r.priceHint !== price && res.lines.length === 1) {
          notes.push(`파일 단가 ${r.priceHint} ≠ 발주DB 단가 ${price}(발주DB 값 사용)`);
        }
        if (accepted && !e._new && !dec.manual?.[holdId] && !dec.multi?.[holdId]) notes.push('이 거래처 이력에 없는 품목(승인됨)');
        return {
          채널: ch, 월: out.month, 주: wk.week, 발주일: opt.outDate, 주문일: dateSerial(r.date) ?? dateSerial(f.defaultDate) ?? opt.outDate, '유,무상': '유상',
          구매처: vendor.name, 상세구매처: vendor.name, 제품명: e.product, 상세상품: detail, 수량: qty, units: e.units, price,
          배송비: r.ship > 0 ? r.ship : null, 비고: r.note || '',
          수취인명: r.recipient, '수취인 연락처': r.phone, 우편번호: r.zip, 주소: r.addr, 배송메세지: r.memo,
          택배사: COURIERS.includes(r.courier) ? r.courier : (vendor.courier || SETTINGS.defaultCourier), 주문고유번호: r.orderNo,
          _src: { file: f.name, row: r.src.row, sheet: r.src.sheet }, _notes: notes,
          _orig: { name: r.name, option: r.option, qty: r.qty, priceHint: r.priceHint }, _mult: l.mult, _priceSrc: e._new && e.price != null ? 'user' : own && e.price != null ? 'db' : 'file',
        };
      });
      if (bad) { holdRow(f, st, ch, r, bad); continue; }
      for (const row of made) out.rows[ch].push(row);
      st.converted += 1;
      for (const w of r.warnings) out.warnings.push(`${f.name} ${r.src.sheet ? r.src.sheet + ' ' : ''}${r.src.row}행: ${w}`);
    }
  }

  splitShipping(out, learn);

  // 입력 영역 용량 초과분은 보류
  for (const ch of CHANNELS) {
    const tab = learn.tabs[ch];
    const list = out.rows[ch];
    const canExtend = tab.extend?.ok !== false;
    const cap = canExtend ? tab.capacity + MAX_EXTEND : tab.capacity;
    out.extension ??= {};
    if (list.length > tab.capacity && canExtend && list.length <= cap) {
      out.extension[ch] = { need: list.length - tab.capacity, from: tab.below };
    }
    if (list.length > cap) {
      const why = canExtend ? `확장 상한(${MAX_EXTEND}행) 초과` : `행 확장 불가: ${tab.extend.blockers.slice(0, 3).join(' / ')}`;
      const extra = list.splice(cap);
      for (const e of extra) hold({ id: `cap:${ch}:${e._src.file}:${e._src.row}`, file: e._src.file, channel: ch, src: e._src,
        item: e.상세상품, qty: e.수량, reason: `입력 영역 용량 초과(${ch} 탭 ${tab.capacity}행) — ${why}. 하단 작업 영역 보호를 위해 쓰지 않음`, kind: 'capacity' }, out.holds);
      out.extension[ch] = { blocked: true, reason: why, held: extra.length };
    }
  }
  out.stats = summarize(out, learn);
  out.invoice = invoiceGroups(out, opt);
  // 읽지 못해 빠진 파일(분류 불가·읽기 실패·거래처 미확정)이 있으면 정상본으로 내보낼 수 없다.
  out.unread = out.fileStats.filter(x => ['unclassified', 'held-file'].includes(x.status)).map(x => ({ name: x.name, status: x.status, note: x.note }));
  out.review = out.holds.length > 0 || out.unread.length > 0;
  return out;
}

// 합포장 주문의 배송비 분리: 같은 구매처·주소 행들의 실결제 합(주문 단위로 한 번씩)이 기준 이하이면
// 상품가에 배송비가 포함된 것이므로 그룹의 첫 줄 판매가에서 배송비를 빼 '배송비' 열에 적는다.
function splitShipping(out, learn) {
  const rule = SETTINGS.shipRule;
  if (!rule || !learn.tabs.온라인?.cols?.has('배송비')) { if (rule && out.rows.온라인.length) out.warnings.push('온라인 탭에 배송비 열이 없어 배송비를 분리하지 않음'); return; }
  const key = r => [r.구매처, squash(r.주소)].join('|'); // 주소가 같으면 합포(수취인이 달라도). 구매처가 다르면 별도 결제라 묶지 않는다
  const groups = new Map();
  for (const r of out.rows.온라인) (groups.get(key(r)) || groups.set(key(r), []).get(key(r))).push(r);
  let n = 0;
  for (const list of groups.values()) {
    if (list.some(r => r._event || r.판매가 == null)) continue; // 행사가 입력 행·판매가 불명 행은 건드리지 않는다
    const srcs = new Map();
    for (const r of list) srcs.set(`${r._src.file}|${r._src.row}`, (srcs.get(`${r._src.file}|${r._src.row}`) || 0) + r.판매가);
    const total = [...srcs.values()].reduce((a, b) => a + b, 0);
    if (!(total > 0 && total <= rule.threshold)) continue;
    const first = list[0];
    if (!(first.판매가 > rule.fee)) { out.warnings.push(`배송비 분리 불가(판매가 ${first.판매가}원 ≤ 배송비 ${rule.fee}원): ${first._src.file} ${first._src.row}행`); continue; }
    first.판매가 -= rule.fee; first.배송비 = rule.fee; n++;
    first._notes.push(`합포 주문 합계 ${total}원 ≤ ${rule.threshold}원 → 상품가에 포함된 배송비 ${rule.fee}원 분리(상품금액 ${first.판매가}원)`);
  }
  if (n) out.warnings.push(`배송비 분리: 온라인 ${n}건(합포 합계 ${rule.threshold}원 이하 → ${rule.fee}원)`);
}

function summarize(out, learn) {
  const perChannel = {}, perItem = {};
  for (const ch of CHANNELS) {
    perChannel[ch] = { rows: out.rows[ch].length, qty: 0, pcs: 0 };
    for (const r of out.rows[ch]) {
      perChannel[ch].qty += r.수량; perChannel[ch].pcs += r.수량 * r.units;
      const k = `${ch}|${r.상세상품}`;
      perItem[k] ??= { channel: ch, detail: r.상세상품, qty: 0, pcs: 0, rows: 0 };
      perItem[k].qty += r.수량; perItem[k].pcs += r.수량 * r.units; perItem[k].rows++;
    }
  }
  const holdByChannel = {};
  for (const h of out.holds) holdByChannel[h.channel || '미분류'] = (holdByChannel[h.channel || '미분류'] || 0) + 1;
  void learn;
  return { perChannel, perItem: Object.values(perItem).sort((a, b) => a.channel.localeCompare(b.channel) || b.pcs - a.pcs), holdByChannel };
}

// ── 송장(포장) 그룹 ─────────────────────────────────────────
// 규칙(승인된 것):
//  · 출고 확정(보류 아님) + 롯데택배 건만 대상. 직접배송·타 택배·해제한 채널·이미 출고한 건은 이유와 함께 따로 집계.
//  · 같은 채널에서 수취인·연락처·전체 주소가 모두 같고 같은 주문번호(있을 때)면 한 송장.
//  · 합포장(mergeSamePerson)을 켜도 같은 채널 + 수취인 + 연락처 + 전체 주소가 모두 같을 때만 묶는다. 채널이 다르면 항상 별도.
//  · 주문번호가 빈 행은 절대 '같은 주문'으로 보지 않는다(행마다 별도). 합포장을 켠 경우에만 수취 정보로 묶는다.
//  · 수취인·연락처·주소가 비었거나 배송 요청이 서로 충돌하면 묶지 않고 담당자 확인 목록으로 보낸다.
export const rowKey = r => `${r._src.file}|${r._src.sheet ?? ''}|${r._src.row}|${r.상세상품}`;
export const itemKeyOf = detail => String(detail).replace(/^\[[^\]]+\]/, '');
const digitsOf = s => String(s ?? '').replace(/\D/g, '');
const personOf = r => `${squash(r.수취인명)}|${digitsOf(r['수취인 연락처'])}|${squash(r.주소)}`;
const missingOf = r => [!squash(r.수취인명) && '수취인', !digitsOf(r['수취인 연락처']) && '연락처', !squash(r.주소) && '주소'].filter(Boolean);

export function invoiceGroups(out, opt = {}) {
  const include = new Set(opt.invoiceChannels || CHANNELS);
  const shipped = opt.shipped || new Set();
  const ack = opt.packAck || {};
  const excluded = { courier: {}, channelOff: 0, shipped: 0 };
  const eligible = [];
  for (const ch of CHANNELS) {
    for (const r of out.rows[ch]) {
      if (!include.has(ch)) { excluded.channelOff++; continue; }
      if (shipped.has(rowKey(r))) { excluded.shipped++; continue; }
      if (r.택배사 !== '롯데택배') { const k = r.택배사 || '(미지정)'; excluded.courier[k] = (excluded.courier[k] || 0) + 1; continue; }
      eligible.push(r);
    }
  }
  const skippedCourier = Object.values(excluded.courier).reduce((a, b) => a + b, 0);

  // 합포장 후보 묶음의 배송 요청 충돌 검사
  const memoSets = new Map();
  for (const r of eligible) {
    if (missingOf(r).length) continue;
    const k = `${r.채널}|${personOf(r)}`;
    if (!memoSets.has(k)) memoSets.set(k, new Set());
    const m = squash(r.배송메세지);
    if (m) memoSets.get(k).add(m);
  }

  const groups = new Map();
  for (const r of eligible) {
    const ch = r.채널, rk = rowKey(r), person = personOf(r), miss = missingOf(r);
    const order = String(r.주문고유번호 || '').trim();
    let key, reason = null;
    if (miss.length) { key = `solo|${rk}`; reason = `필수 정보 없음(${miss.join('·')})`; }
    else if (opt.mergeSamePerson) {
      if ((memoSets.get(`${ch}|${person}`)?.size || 0) > 1) { key = `solo|${rk}`; reason = '같은 수취 정보인데 배송 요청이 서로 다름'; }
      else key = `${ch}|${person}`;
    } else key = `${ch}|${person}|${order || `행:${rk}`}`;
    if (!groups.has(key)) groups.set(key, { key, ch, person: `${ch}|${person}`, blankOrder: !order, orderNos: [], rows: [], reasons: new Set() });
    const g = groups.get(key);
    g.rows.push(r); if (order && !g.orderNos.includes(order)) g.orderNos.push(order);
    if (reason) g.reasons.add(reason);
    if (order) g.blankOrder = false;
  }
  const list = [...groups.values()];
  // 주문번호 없이 같은 수취 정보 행이 여러 송장으로 나뉜 경우(합포장 꺼짐): 자동 병합하지 않고 담당자 확인으로 안내
  const perPerson = new Map();
  for (const g of list) perPerson.set(g.person, (perPerson.get(g.person) || 0) + 1);
  for (const g of list) if (g.blankOrder && !opt.mergeSamePerson && !g.reasons.size && (perPerson.get(g.person) || 0) > 1) g.reasons.add('주문번호 없음 + 같은 수취 정보 행이 여러 개(합포장 여부 확인)');

  const invoices = list.map((g, i) => {
    const first = g.rows[0];
    const items = new Map();
    for (const r of g.rows) {
      const it = items.get(r.상세상품) || { detail: r.상세상품, qty: 0, pcs: 0 };
      it.qty += r.수량; it.pcs += r.수량 * r.units; items.set(r.상세상품, it);
    }
    const parts = [...items.values()].map((it, k) => {
      const tag = (/^\[[^\]]+\]/.exec(it.detail) || [''])[0];
      return `${k === 0 ? tag : ''}${itemKeyOf(it.detail)}${it.qty}`;
    });
    const memos = [...new Set(g.rows.map(r => String(r.배송메세지 || '').trim()).filter(Boolean))];
    const confirmId = `${g.ch}:${rowKey(first)}`;
    const reasons = [...g.reasons];
    return { n: i + 1, id: confirmId, channel: g.ch, orderNo: g.orderNos[0] || '', orderNos: g.orderNos, recipient: first.수취인명, phone: first['수취인 연락처'], zip: first.우편번호, addr: first.주소,
      product: parts.join(' '), memo: memos[0] || '', lines: g.rows.length, items: [...items.values()], rows: g.rows,
      confirm: reasons, acked: reasons.length > 0 && !!ack[confirmId] };
  });
  const candidates = [...perPerson.values()].filter(n => n > 1).length;
  const crossChannel = (() => { const m = new Map(); for (const g of list) { const k = g.person.split('|').slice(1).join('|'); (m.get(k) || m.set(k, new Set()).get(k)).add(g.ch); } return [...m.values()].filter(x => x.size > 1).length; })();
  return { invoices, candidates, crossChannel, skippedCourier, excluded, count: invoices.length,
    confirm: invoices.filter(v => v.confirm.length && !v.acked) };
}

export { mode };
