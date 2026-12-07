// 기준 발주통합 XLSX(발주DB·상품마스터·입력 3탭)에서 거래처·품목·단가·양식을 자동 학습한다.
import { openXlsx, sharedStrings, styleFormats, scanRows, cellValue, splitSheet, rowCells } from './xlsx.js';
import { analyzeExtension } from './extend.js';
import { AppError, mode, squash, fromSerial } from './util.js';

export const CHANNELS = ['온라인', '위탁사', '공구'];
const REQUIRED_SHEETS = ['발주DB', '상품마스터', ...CHANNELS];
const TAG_RE = /^\[([^\]]+)\]\s*/;
export const stripTag = s => String(s ?? '').replace(TAG_RE, '').trim();
export const tagOf = s => (TAG_RE.exec(String(s ?? '')) || [])[1] || null;
export const normVendor = s => squash(s).replace(/주식회사|\(주\)|㈜|유한회사|\(유\)/g, '');

// 상세상품(태그 제거본) → 벌크 여부/입수/핵심명
export function parseDetail(sans) {
  const s = String(sans ?? '').replace(/\s+/g, '');
  let bulk = false, units = null, core = s, m = /^벌크-?(\d+)?(.*)$/.exec(s);
  if (m) { bulk = true; units = m[1] ? +m[1] : null; core = m[2]; }
  else if ((m = /^(.*?)(\d+)개입$/.exec(s))) { core = m[1]; units = +m[2]; }
  return { bulk, units, core, irregular: !core || /[,+()/\d]/.test(core) };
}

const tick = () => new Promise(r => setTimeout(r, 0));

function headerMap(cells, ss) {
  const names = new Map();
  for (const c of cells) {
    const v = cellValue(c, ss);
    if (v.kind !== 'text') continue;
    const name = v.text.trim();
    if (!name) continue;
    if (!names.has(name)) names.set(name, c.col); else if (!names.has(name + '#2')) names.set(name + '#2', c.col);
  }
  return names;
}

export async function learnWorkbook(u8, progress = () => {}) {
  progress('open', '기준 발주통합 열기');
  const book = await openXlsx(u8);
  for (const n of REQUIRED_SHEETS) {
    if (!book.sheet(n)) throw new AppError(`기준 파일에 '${n}' 시트가 없습니다. 발주통합 파일이 맞는지 확인하세요.`);
  }
  await tick();
  progress('strings', '공유 문자열·서식 읽기');
  const ss = await sharedStrings(book);
  const fmts = await styleFormats(book);
  await tick();

  // ── 상품마스터 ─────────────────────────────
  progress('master', '상품마스터 읽기');
  const master = new Map(); // squash(sans) → {detail, units, count, status, ...parse}
  {
    const xml = await book.text(book.sheet('상품마스터').path);
    let cols = null;
    scanRows(xml, (r, cells) => {
      if (!cols) {
        if (r > 5) return;
        const h = headerMap(cells, ss);
        if (h.has('상세상품') && h.has('입수')) cols = { d: h.get('상세상품'), u: h.get('입수'), c: h.get('관측건수'), s: h.get('상태') };
        return;
      }
      const by = new Map(cells.map(c => [c.col, c]));
      const d = cellValue(by.get(cols.d), ss);
      if (d.kind !== 'text' || !d.text.trim()) return;
      const u = cellValue(by.get(cols.u), ss);
      const detail = d.text.trim();
      master.set(squash(detail), { detail, units: u.kind === 'number' ? u.num : null,
        count: cols.c ? (cellValue(by.get(cols.c), ss).num || 0) : 0,
        status: cols.s ? cellValue(by.get(cols.s), ss).text : '', ...parseDetail(detail) });
    });
    if (!cols) throw new AppError('상품마스터에서 상세상품/입수 헤더를 찾을 수 없습니다.');
    book.cache.delete(book.sheet('상품마스터').path);
  }
  await tick();

  // ── 발주DB ────────────────────────────────
  progress('db', '발주DB 읽는 중 (큰 시트라 수 초 걸립니다)');
  const dbPath = book.sheet('발주DB').path;
  const dbXml = await book.text(dbPath);
  const recs = [];
  let C = null;
  scanRows(dbXml, (r, cells) => {
    if (!C) {
      if (r > 6) return;
      const h = headerMap(cells, ss);
      if (h.has('상세상품') && h.has('구매처') && h.has('스토어')) C = h;
      return;
    }
    const by = new Map(cells.map(c => [c.col, c]));
    const get = name => cellValue(by.get(C.get(name)), ss);
    const store = get('스토어').text;
    if (!CHANNELS.includes(store)) return;
    const detail = get('상세상품').text.trim();
    if (!detail) return;
    const num = name => { const v = get(name); return v.kind === 'number' ? v.num : null; };
    recs.push({ store, vendor: get('구매처').text.trim(), product: get('제품명').text.trim(), detail,
      qty: num('수량'), pcs: num('수량(알)'), settle: num('정산가'), sale: num('판매가'),
      date: num('발주일'), month: get('월').text, week: get('주').text, courier: get('택배사').text.trim() });
  });
  book.cache.delete(dbPath);
  if (!C) throw new AppError('발주DB에서 헤더(스토어·구매처·상세상품)를 찾을 수 없습니다.');
  await tick();

  progress('learn', `발주DB ${recs.length.toLocaleString()}행에서 거래처·품목·단가 학습`);
  const vendors = new Map();   // normVendor → vendor info
  const online = { entries: new Map(), fees: new Map(), unitSales: new Map(), courier: null };
  const productBySans = new Map();
  const weekAnchors = new Map();
  const ensureEntry = (map, detail) => {
    const k = squash(stripTag(detail));
    if (!map.has(k)) map.set(k, { variants: new Map(), products: [], units: [], prices: [], count: 0 });
    return map.get(k);
  };
  for (const x of recs) {
    const sans = stripTag(x.detail);
    if (x.product) (productBySans.get(squash(sans)) ?? productBySans.set(squash(sans), []).get(squash(sans))).push(x.product);
    if (x.date && x.week) weekAnchors.set(x.date, { month: x.month, week: x.week });
    const e = x.store === '온라인' ? ensureEntry(online.entries, x.detail) : null;
    let entry = e;
    if (x.store !== '온라인') {
      if (!x.vendor) continue;
      const key = normVendor(x.vendor);
      if (!vendors.has(key)) vendors.set(key, { name: x.vendor, norm: key, stores: [], tags: [], entries: new Map(), courier: [] });
      const v = vendors.get(key);
      v.stores.push(x.store); v.tags.push(tagOf(x.detail)); if (x.courier) v.courier.push(x.courier);
      entry = ensureEntry(v.entries, x.detail);
    }
    entry.count++;
    entry.variants.set(x.detail, (entry.variants.get(x.detail) || 0) + 1);
    if (x.product) entry.products.push(x.product);
    if (x.qty > 0 && x.pcs > 0) entry.units.push(Math.round(x.pcs / x.qty));
    if (x.qty > 0 && x.settle > 0) entry.prices.push(Math.round(x.settle / x.qty));
    if (x.store === '온라인' && x.vendor && x.qty > 0 && x.sale > 0) {
      const uk = `${x.vendor}|${squash(stripTag(x.detail))}`;
      (online.unitSales.get(uk) ?? online.unitSales.set(uk, []).get(uk)).push(Math.round(x.sale / x.qty));
    }
    if (x.store === '온라인' && x.vendor && x.sale > 0 && x.settle > 0) {
      (online.fees.get(x.vendor) ?? online.fees.set(x.vendor, []).get(x.vendor)).push(Math.round((1 - x.settle / x.sale) * 1000) / 1000);
    }
  }
  const globalUnits = new Map();
  for (const x of recs) if (x.qty > 0 && x.pcs > 0) {
    const k = squash(stripTag(x.detail));
    (globalUnits.get(k) ?? globalUnits.set(k, []).get(k)).push(Math.round(x.pcs / x.qty));
  }
  const finishEntries = (map, tag) => {
    const out = new Map();
    for (const [k, e] of map) {
      const sans = stripTag([...e.variants].sort((a, b) => b[1] - a[1])[0][0]);
      const p = parseDetail(sans);
      const m = master.get(k);
      const g = globalUnits.get(k);
      const units = m?.units ?? (p.bulk && p.units ? p.units : null) ?? (g ? mode(g).value : null) ?? mode(e.units).value ?? null;
      out.set(k, { detail: tag ? `[${tag}]${sans}` : sans, sans, key: k, count: e.count, product: mode(e.products).value || '',
        units, price: e.prices.length ? mode(e.prices.slice(-12)).value : null,
        bulk: p.bulk, core: p.core, irregular: p.irregular });
    }
    return out;
  };
  online.entries = finishEntries(online.entries);
  const feeRates = new Map();
  for (const [k, arr] of online.fees) feeRates.set(k, mode(arr.slice(-200)).value);
  online.fees = feeRates;
  // 구매처·품목별 '개당 판매가' 이력 최빈값(최근 40건). 다품목 주문의 결제액 배분 가중치로만 쓴다.
  for (const [k, arr] of online.unitSales) online.unitSales.set(k, mode(arr.slice(-40)).value);
  const vendorList = new Map();
  for (const [k, v] of vendors) {
    const store = mode(v.stores).value;
    const tag = mode(v.tags.filter(Boolean)).value || null;
    vendorList.set(k, { name: v.name, norm: k, channel: store, tag,
      entries: finishEntries(v.entries, tag), courier: mode(v.courier).value || null, rows: v.stores.length });
  }
  const productName = sans => mode(productBySans.get(squash(sans)) || []).value || null;
  const courier = mode(recs.map(r => r.courier).filter(Boolean)).value || '롯데택배';
  await tick();

  // ── 입력 3탭 구조 ───────────────────────────
  progress('tabs', '온라인·위탁사·공구 탭 구조 확인');
  const tabs = {};
  for (const name of CHANNELS) tabs[name] = await readTab(book, name, ss, fmts);
  // 입력 영역 아래에 내용이 있으면(=용량 한계) 행 확장이 안전한지 미리 분석
  for (const name of CHANNELS) {
    const t = tabs[name];
    t.below = Number.isFinite(t.capacity) ? t.dataStart - 1 + t.capacity + 1 : null;
    t.extend = t.below == null ? { ok: true, blockers: [], refs: {} } : await analyzeExtension(book, t, t.below);
  }

  // 현재 탭에 있는 날짜→주차 기록도 앵커로 사용
  for (const name of CHANNELS) for (const a of tabs[name].anchors) weekAnchors.set(a.date, { month: a.month, week: a.week });

  return { book, master, vendors: vendorList, online, feeRates, courier, tabs, productName,
    weekAnchors, stats: { dbRows: recs.length, vendors: vendorList.size, onlineDetails: online.entries.size, masterDetails: master.size } };
}

async function readTab(book, name, ss, fmts) {
  const sh = book.sheet(name);
  const xml = await book.text(sh.path);
  const { rows } = splitSheet(xml);
  let header = null, cols = null;
  for (const row of rows) {
    if (row.r > 8) break;
    const cells = rowCells(row.inner);
    const h = headerMap(cells.map(c => ({ ...c, v: c.v })), ss);
    if (h.has('상세상품') && h.has('제품명') && h.has('수량')) { header = row.r; cols = h; break; }
  }
  if (!cols) throw new AppError(`'${name}' 탭에서 헤더(제품명·상세상품·수량)를 찾을 수 없습니다.`);
  const tab0 = h => h + 1;
  const styleVotes = new Map(), anchors = [];
  const dcol = cols.get('상세상품'), scol = cols.get('스토어');
  // 입력 영역 = 헤더 다음 행부터 '스토어' 열이 탭 이름인 연속 구간. 그 아래(요약표 등)는 건드리지 않는다.
  let last = header, existing = 0;
  const byRow = new Map(rows.map(r => [r.r, r]));
  for (let r = header + 1; byRow.has(r); r++) {
    const cells = rowCells(byRow.get(r).inner);
    const sc = cells.find(c => c.col === scol);
    if (!sc || cellValue({ ...sc, f: !!sc.f }, ss).text.trim() !== name) break;
    last = r; existing++;
    const by = new Map(cells.map(c => [c.col, c]));
    for (const c of cells) if (c.s !== null) (styleVotes.get(c.col) ?? styleVotes.set(c.col, []).get(c.col)).push(c.s);
    const dcell = by.get(cols.get('발주일')), wcell = by.get(cols.get('주')), mcell = by.get(cols.get('월'));
    if (dcell && wcell && mcell && dcell.t === 'n') {
      anchors.push({ date: Math.floor(+dcell.v), week: cellValue(wcell, ss).text, month: cellValue(mcell, ss).text });
    }
  }
  // 영역 아래에서 '실제 내용'이 있는 첫 행(요약표 등)까지가 확장 가능한 용량.
  // 미리 채워진 수식 칸(오류값·공유 수식 자식)은 내용으로 보지 않는다.
  const isContent = c => (!c.f && (c.v !== '' || c.is)) || (c.f && c.f.text && c.t !== 'e' && c.f.attrs.t !== 'shared' && c.v !== '' && c.v !== '0');
  let limit = Infinity, sharedMax = last;
  for (const row of rows) {
    if (row.r >= tab0(header) && row.r <= last) {
      for (const m of row.inner.matchAll(/<f\b[^>]*t="shared"[^>]*ref="[A-Z]+\d+:[A-Z]+(\d+)"/g)) sharedMax = Math.max(sharedMax, +m[1]);
    }
  }
  for (const row of rows) {
    if (row.r <= Math.max(last, sharedMax)) continue;
    if (rowCells(row.inner).some(isContent)) { limit = row.r - 1; break; }
  }
  const styles = new Map([...styleVotes].map(([c, a]) => [c, mode(a).value]));
  const col = n => cols.get(n);
  const need = ['스토어', '월', '주', '발주일', '주문일', '구매처', '제품명', '상세상품', '수량', '수량(알)', '수취인명', '수취인 연락처', '우편번호', '주소'];
  const miss = need.filter(n => !cols.has(n));
  if (miss.length) throw new AppError(`'${name}' 탭 헤더에 필요한 열이 없습니다: ${miss.join(', ')}`);
  return { name, path: sh.path, header, dataStart: header + 1, areaEnd: last, sharedMax, capacity: limit - header, cols, col, styles, existing, anchors,
    lastCol: Math.max(...cols.values()) };
}

// 월/주차: 같은 발주일 기록이 있으면 그대로, 없으면 가장 가까운 앞선 기록에 월요일 기준 증분을 더한다.
export function weekFor(serial, anchors) {
  const day = Math.floor(serial);
  const { y, m, d } = fromSerial(day);
  if (anchors.has(day)) return { ...anchors.get(day), source: '발주DB/탭 기록' };
  const mondayIndex = k => Math.floor((k - 2) / 7); // 월요일 시작 주 번호
  let best = null;
  for (const [k, a] of anchors) {
    const kk = fromSerial(k);
    if (kk.y === y && kk.m === m && k <= day && (!best || k > best.k)) best = { k, ...a };
  }
  const monthStr = `${m}월`;
  if (best) {
    const w = (parseInt(best.week) || 1) + (mondayIndex(day) - mondayIndex(best.k));
    return { month: monthStr, week: `${w}주차`, source: '직전 기록 기준 계산' };
  }
  const first = Math.floor(new Date(Date.UTC(y, m - 1, 1)).getTime() / 86400000) + 25569;
  const w = mondayIndex(day) - mondayIndex(first) + 1;
  return { month: monthStr, week: `${w}주차`, source: '월요일 시작 주 계산(확인 필요)' };
}

// 거래처 식별(파일명·시트 문구에서). 정확히 하나로 확정될 때만 반환.
export function findVendor(vendors, ...texts) {
  const hits = new Map();
  for (const t of texts) {
    const n = normVendor(t || '');
    if (!n) continue;
    for (const v of vendors.values()) {
      if (v.norm.length < 2) continue;
      if (n.includes(v.norm)) hits.set(v.norm, Math.max(hits.get(v.norm) || 0, v.norm.length));
    }
  }
  const ranked = [...hits].sort((a, b) => b[1] - a[1]);
  if (!ranked.length) return { vendor: null, candidates: [] };
  // 한 거래처명이 다른 거래처명을 포함하는 경우(긴 쪽 우선)
  const top = ranked.filter(([k]) => !ranked.some(([o]) => o !== k && o.includes(k)));
  return { vendor: top.length === 1 ? vendors.get(top[0][0]) : null, candidates: top.map(([k]) => vendors.get(k)) };
}
