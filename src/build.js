// 파싱된 파일 + 학습 결과 → 탭별 입력 행, 보류, 경고, 집계, 송장 그룹.
import { squash, fromSerial, mode } from './util.js';
import { buildIndex, resolveItem } from './match.js';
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
  const out = { rows: { 온라인: [], 위탁사: [], 공구: [] }, holds: [], warnings: [], fileStats: [], seenHash: new Map(), orderSeen: new Map() };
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
    if (f.kind === 'error' || f.kind === 'unknown') { st.status = 'unclassified'; st.note = f.reason || '분류 불가'; st.read = null; continue; }
    if (out.seenHash.has(f.hash)) { st.status = 'duplicate'; st.note = `내용이 같은 파일(${out.seenHash.get(f.hash)})이 이미 있어 집계에서 제외`; out.warnings.push(`중복 파일: ${f.name} = ${out.seenHash.get(f.hash)}`); continue; }
    out.seenHash.set(f.hash, f.name);
    if (dec.skipFile?.[f.hash]) { st.status = 'skipped'; st.note = '사용자가 제외함'; continue; }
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
    st.held = f.rows.length;
    for (const r of f.rows) hold({ id: `${f.hash.slice(0, 8)}:${r.src.sheet ?? ''}:${r.src.row}`, file: f.name, fileHash: f.hash, src: r.src, channel: null,
      item: r.name, option: r.option, qty: r.qty, reason, kind: 'file' }, out.holds);
  }
  function holdRow(f, st, ch, r, reason, extra = {}) {
    st.held++;
    return hold({ id: `${f.hash.slice(0, 8)}:${r.src.sheet ?? ''}:${r.src.row}`, file: f.name, fileHash: f.hash, src: r.src, channel: ch,
      item: r.name, option: r.option, qty: r.qty, reason, kind: 'row', ...extra }, out.holds);
  }
  function noteOrder(no, f) {
    if (!no) return;
    const k = `${no}`;
    if (out.orderSeen.has(k) && out.orderSeen.get(k) !== f.hash) out.warnings.push(`주문번호 중복(파일 간): ${k}`);
    else out.orderSeen.set(k, f.hash);
  }

  function resolve(f, r, index, fallback, holdId) {
    const manualKey = dec.manual?.[holdId];
    if (manualKey) {
      const e = index.catalog.get(manualKey) || fallback?.catalog.get(manualKey);
      if (e) return { ok: true, lines: [{ entry: e, mult: 1 }], notes: ['수동 지정'] };
    }
    const res = resolveItem({ name: r.name, option: r.option, unitsHint: r.unitsHint }, index, fallback);
    if (!res.ok && res.suggest && dec.accept?.[holdId]) {
      const e = [...(fallback?.catalog.values() || [])].find(x => x.sans === res.suggest.sans);
      if (e) return { ok: true, lines: [{ entry: e, mult: 1 }], notes: ['제안 승인'] };
    }
    return res;
  }

  function doCafe24(f, st) {
    const fees = learn.online.fees;
    for (const r of f.rows) {
      const holdId = `${f.hash.slice(0, 8)}::${r.src.row}`;
      noteOrder(r.orderNo && r.itemNo ? r.itemNo : null, f);
      if (!(r.qty > 0)) { holdRow(f, st, '온라인', r, '수량이 0이거나 숫자가 아님'); continue; }
      const res = resolve(f, r, idx.online, null, holdId);
      if (!res.ok) { holdRow(f, st, '온라인', r, res.reason, { suggest: res.suggest }); continue; }
      const fee = fees.get(r.route);
      if (fee === undefined) { holdRow(f, st, '온라인', r, `수수료율을 학습하지 못한 구매처: ${r.route || '(비어 있음)'}`); continue; }
      const sale = r.pay > 0 ? r.pay : r.gross > 0 ? r.gross : null;
      if (sale == null && r.route !== '자사몰') { holdRow(f, st, '온라인', r, '판매가(총 실결제금액)를 알 수 없음'); continue; }
      const weights = res.lines.map(l => l.entry.price || 1);
      const wsum = weights.reduce((a, b) => a + b, 0);
      let bad = null;
      const rows = res.lines.map((l, i) => {
        const e = l.entry, qty = r.qty * l.mult;
        if (!e.units) { bad = `입수를 알 수 없음(${e.sans})`; return null; }
        return {
          채널: '온라인', 월: out.month, 주: wk.week, 발주일: opt.outDate, 주문일: dateSerial(r.date) ?? opt.outDate, '유,무상': '유상',
          구매처: r.route, 상세구매처: r.route, 제품명: e.product, 상세상품: e.detail, 수량: qty, units: e.units,
          판매가: sale == null ? null : (res.lines.length > 1 ? Math.round(sale * weights[i] / wsum) : sale), fee,
          구매자명: r.buyer, 구매자연락처: r.buyerPhone, 수취인명: r.recipient, '수취인 연락처': r.phone, 우편번호: r.zip, 주소: r.addr,
          배송메세지: r.memo, 택배사: SETTINGS.defaultCourier, 주문고유번호: r.orderNo, 품목번호: r.itemNo,
          _src: { file: f.name, row: r.src.row }, _notes: [...res.notes, ...r.warnings],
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
      let bad = null;
      const made = res.lines.map(l => {
        const e = l.entry, qty = r.qty * l.mult;
        if (!e.units) { bad = `입수를 알 수 없음(${e.sans})`; return null; }
        const own = index.catalog.has(e.key);
        let price = own ? e.price : null;
        const notes = [...res.notes, ...r.warnings];
        const accepted = !own;
        const detail = /^\[/.test(e.detail) ? e.detail : (vendor.tag ? `[${vendor.tag}]${e.sans}` : e.sans);
        if (price == null) {
          if (r.priceHint > 0) { price = r.priceHint; notes.push('DB 단가 없음 → 파일 단가 사용'); }
          else { bad = `정산 단가 이력이 없음(${e.sans})`; return null; }
        } else if (r.priceHint > 0 && r.priceHint !== price && res.lines.length === 1) {
          notes.push(`파일 단가 ${r.priceHint} ≠ 발주DB 단가 ${price}(발주DB 값 사용)`);
        }
        if (accepted && !dec.manual?.[holdId]) notes.push('이 거래처 이력에 없는 품목(승인됨)');
        return {
          채널: ch, 월: out.month, 주: wk.week, 발주일: opt.outDate, 주문일: dateSerial(r.date) ?? dateSerial(f.defaultDate) ?? opt.outDate, '유,무상': '유상',
          구매처: vendor.name, 상세구매처: vendor.name, 제품명: e.product, 상세상품: detail, 수량: qty, units: e.units, price,
          배송비: r.ship > 0 ? r.ship : null, 비고: r.note || '',
          수취인명: r.recipient, '수취인 연락처': r.phone, 우편번호: r.zip, 주소: r.addr, 배송메세지: r.memo,
          택배사: COURIERS.includes(r.courier) ? r.courier : (vendor.courier || SETTINGS.defaultCourier), 주문고유번호: r.orderNo,
          _src: { file: f.name, row: r.src.row, sheet: r.src.sheet }, _notes: notes,
        };
      });
      if (bad) { holdRow(f, st, ch, r, bad); continue; }
      for (const row of made) out.rows[ch].push(row);
      st.converted += 1;
      for (const w of r.warnings) out.warnings.push(`${f.name} ${r.src.sheet ? r.src.sheet + ' ' : ''}${r.src.row}행: ${w}`);
    }
  }

  // 입력 영역 용량 초과분은 보류
  for (const ch of CHANNELS) {
    const cap = learn.tabs[ch].capacity;
    const list = out.rows[ch];
    if (list.length > cap) {
      const extra = list.splice(cap);
      for (const e of extra) hold({ id: `cap:${ch}:${e._src.file}:${e._src.row}`, file: e._src.file, channel: ch, src: e._src,
        item: e.상세상품, qty: e.수량, reason: `입력 영역 용량 초과(${ch} 탭 ${cap}행) — 하단 작업 영역 보호`, kind: 'capacity' }, out.holds);
    }
  }
  out.stats = summarize(out, learn);
  out.invoice = invoiceGroups(out, opt);
  // 읽지 못해 빠진 파일(분류 불가·읽기 실패·거래처 미확정)이 있으면 정상본으로 내보낼 수 없다.
  out.unread = out.fileStats.filter(x => ['unclassified', 'held-file'].includes(x.status)).map(x => ({ name: x.name, status: x.status, note: x.note }));
  out.review = out.holds.length > 0 || out.unread.length > 0;
  return out;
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

// 송장 그룹: 같은 주문번호+수령인(+주소)이면 한 건. 주문번호가 다른데 수령인·주소가 같으면 합포장 후보로만 표시.
export function invoiceGroups(out, opt = {}) {
  const include = new Set(opt.invoiceChannels || CHANNELS);
  const groups = new Map(), skipped = { courier: 0 };
  for (const ch of CHANNELS) {
    if (!include.has(ch)) continue;
    for (const r of out.rows[ch]) {
      if (r.택배사 !== '롯데택배') { skipped.courier++; continue; }
      const person = squash(`${r.수취인명}|${r['수취인 연락처']}|${r.주소}`);
      // 채널이 다르면 같은 수취 정보여도 항상 별도 송장
      const key = opt.mergeSamePerson ? `${ch}|${person}` : `${ch}|${person}|${r.주문고유번호 || ''}`;
      if (!groups.has(key)) groups.set(key, { person: `${ch}|${person}`, orderNos: new Set(), rows: [] });
      const g = groups.get(key); g.rows.push(r); if (r.주문고유번호) g.orderNos.add(r.주문고유번호);
    }
  }
  const list = [...groups.values()];
  const byPerson = new Map();
  for (const g of list) byPerson.set(g.person, (byPerson.get(g.person) || 0) + 1);
  const candidates = [...byPerson.values()].filter(n => n > 1).length;
  const invoices = list.map(g => {
    const first = g.rows[0];
    const parts = g.rows.map((r, i) => {
      const bare = r.상세상품.replace(/^\[[^\]]+\]/, '');
      const tag = (/^\[[^\]]+\]/.exec(r.상세상품) || [''])[0];
      return `${i === 0 ? tag : ''}${bare}${r.수량}`;
    });
    return { orderNo: [...g.orderNos][0] || '', recipient: first.수취인명, phone: first['수취인 연락처'], zip: first.우편번호, addr: first.주소,
      product: parts.join(' '), memo: first.배송메세지 || '', lines: g.rows.length };
  });
  return { invoices, candidates, skippedCourier: skipped.courier, count: invoices.length };
}

export { mode };
