// 출고 전 최종 검증: 화면 내부 집계가 아니라 '실제로 내보낼 XLSX 3개'를 다시 읽어 원본·발주DB 기준과 대조한다.
//   원본(카페24 CSV·위탁사/공구 XLSX) → 발주통합 3개 탭 → 롯데 B-type → 포장리스트
// 결과: 통과(pass) / 확인 필요(review) / 실패(fail). 통과가 아니면 출고용 다운로드를 막는다.
// '통과'의 의미 = 출고 예정 건(운송장번호 미부여)의 내부 대조 통과. 실자료(11/27 수작업본 등) 대조·롯데 접수 검증은 아니다.
import { openXlsx, readGrid } from './xlsx.js';
import { B_TYPE_HEADERS } from './invoice.js';
import { itemKey, itemTotals, parseProductText, PACK_SHEET, PACK_FORMAT_NOTE } from './pack.js';
import { CHANNELS } from './learn.js';
import { channelOf } from './parse.js';
import { squash } from './util.js';
import { rowKey } from './build.js';

export const STEP = { files: '1단계 파일 투입', convert: '3단계 분류·변환 확인', holds: '4단계 보류 처리', export: '5단계 발주통합 만들기', invoice: '6단계 송장 출력용 엑셀' };
const RANK = { pass: 0, review: 1, fail: 2 };
const digits = s => String(s ?? '').replace(/\D/g, '');
const ID_FIELDS = ['수취인 연락처', '우편번호', '주문고유번호', '품목번호', '구매자연락처'];
const TEXT_FIELDS = ['월', '주', '유,무상', '구매처', '상세구매처', '제품명', '상세상품', '구매자명', '구매자연락처', '수취인명', '수취인 연락처', '우편번호', '주소', '배송메세지', '택배사', '주문고유번호', '품목번호', '비고'];
const near = (a, b, tol = 0.5) => Number.isFinite(a) && Number.isFinite(b) && Math.abs(a - b) <= tol;
const srcId = (file, sheet, row) => `${file}|${sheet ?? ''}|${row}`;
const maskName = s => { const t = String(s ?? ''); return t ? t.slice(0, 1) + '*'.repeat(Math.max(0, t.length - 1)) : ''; };

export async function verifyBundle({ learn, plan, files, bytes, opt = {} }) {
  const approvals = opt.approvals || {};
  const checks = [];
  const C = (id, title, fix) => { const c = { id, title, fix, status: 'pass', items: [], counts: {} }; checks.push(c); return c; };
  const add = (c, level, msg, loc = {}) => {
    c.items.push({ level, msg, ...loc });
    if (level === 'fail') c.status = 'fail'; else if (level === 'review' && c.status !== 'fail') c.status = 'review';
  };
  const inv = plan.invoice;
  const invoices = inv.invoices;
  // plan.fileStats는 files와 같은 순서(한 파일당 하나). 내용이 같은 복사본이 원본을 가리지 않도록 순서로 짝짓는다.
  const fileAt = new Map(plan.fileStats.map((st, i) => [st, files[i]]));

  // ── 1. 입력 파일 분류·읽기 ─────────────────────────
  const c1 = C('files', '입력 파일 분류·읽기', STEP.files);
  let usable = 0;
  for (const st of plan.fileStats) {
    if (['base', 'sample'].includes(st.status)) continue;
    if (st.status === 'duplicate') { add(c1, 'info', `${st.name}: ${st.note}`, { file: st.name }); continue; }
    if (st.status === 'unclassified') add(c1, 'fail', `${st.name}: 읽지 못했거나 분류 불가 — ${st.note}`, { file: st.name });
    else if (st.status === 'held-file') add(c1, 'review', `${st.name}: 거래처 미확정 — ${st.note}`, { file: st.name });
    else if (st.status === 'skipped') { if (!st.skipReason) add(c1, 'fail', `${st.name}: 제외했지만 사유가 없음`, { file: st.name }); else add(c1, 'info', `${st.name}: 사유를 남기고 제외 — ${st.skipReason}`, { file: st.name }); }
    else usable++;
  }
  if (!usable) add(c1, 'fail', '처리할 발주 파일(카페24 CSV 또는 위탁사/공구 XLSX)이 없음');
  c1.counts = { files: plan.fileStats.filter(s => !['base', 'sample'].includes(s.status)).length, usable };

  // ── 2. 원본 행 추적: 변환 / 보류 / 사유 남긴 제외 ───────────
  const c2 = C('trace', '원본 행 추적(변환·보류·제외)', STEP.holds);
  const conv = new Map(), heldIds = new Map(), exclIds = new Map();
  plan.rows && CHANNELS.forEach(ch => plan.rows[ch].forEach((r, i) => {
    const id = srcId(r._src.file, r._src.sheet, r._src.row);
    (conv.get(id) || conv.set(id, []).get(id)).push({ ch, i, r });
  }));
  for (const h of plan.holds) heldIds.set(srcId(h.file, h.src?.sheet, h.src?.row), h);
  for (const x of plan.excluded || []) exclIds.set(srcId(x.file, x.src?.sheet, x.src?.row), x);
  const fileTable = [];
  const knownSrc = new Set();
  for (const st of plan.fileStats) {
    const f = fileAt.get(st);
    if (!f || !['cafe24', 'vendor'].includes(st.kind) || !['ok', 'held-file', 'skipped'].includes(st.status)) continue;
    const row = { name: st.name, channel: st.channel || '', vendor: st.vendor || '', read: f.rows.length, converted: 0, outRows: 0, held: 0, excluded: 0, status: st.status };
    for (const r of f.rows) {
      const id = srcId(f.name, r.src.sheet, r.src.row);
      knownSrc.add(id);
      const hits = [conv.has(id) && 'c', heldIds.has(id) && 'h', exclIds.has(id) && 'x'].filter(Boolean);
      if (hits.length === 0) { add(c2, 'fail', `${f.name} ${r.src.sheet ? r.src.sheet + ' ' : ''}${r.src.row}행: 변환·보류·제외 어디에도 없음(추적 불가)`, { file: f.name, sheet: r.src.sheet, row: r.src.row }); continue; }
      if (hits.length > 1) { add(c2, 'fail', `${f.name} ${r.src.row}행: 한 행이 ${hits.join('·')}에 중복 기록됨`, { file: f.name, row: r.src.row }); continue; }
      if (hits[0] === 'c') { row.converted++; row.outRows += conv.get(id).length; }
      else if (hits[0] === 'h') {
        row.held++;
        const h = heldIds.get(id);
        if (h.kind === 'capacity') add(c2, 'fail', `${f.name} ${r.src.row}행: 입력 영역 초과 — ${h.reason}`, { file: f.name, row: r.src.row, fix: STEP.export });
        else add(c2, 'review', `${f.name} ${r.src.sheet ? r.src.sheet + ' ' : ''}${r.src.row}행: 미해결 보류 — ${h.reason}`, { file: f.name, sheet: r.src.sheet, row: r.src.row, fix: STEP.holds });
      } else {
        row.excluded++;
        const x = exclIds.get(id);
        if (!x.reason) add(c2, 'fail', `${f.name} ${r.src.row}행: 제외했지만 사유가 없음`, { file: f.name, row: r.src.row, fix: STEP.holds });
      }
    }
    fileTable.push(row);
  }
  for (const [id, list] of conv) if (!knownSrc.has(id)) add(c2, 'fail', `발주통합 행의 원본을 찾을 수 없음(${list[0].r._src.file} ${list[0].r._src.row}행)`, { file: list[0].r._src.file, row: list[0].r._src.row });
  c2.counts = { sourceRows: fileTable.reduce((a, r) => a + r.read, 0), converted: fileTable.reduce((a, r) => a + r.converted, 0), outRows: fileTable.reduce((a, r) => a + r.outRows, 0),
    held: fileTable.reduce((a, r) => a + r.held, 0), excluded: fileTable.reduce((a, r) => a + r.excluded, 0) };

  // ── 3. 채널 분류 ─────────────────────────
  const c3 = C('channel', '채널 분류(온라인·위탁사·공구)', STEP.convert);
  const statByFile = new Map(plan.fileStats.map(s => [s.name, s]));
  for (const ch of CHANNELS) plan.rows[ch].forEach(r => {
    const st = statByFile.get(r._src.file);
    const expect = st?.kind === 'cafe24' ? '온라인' : st?.vendor ? channelOf(st.vendor) : null;
    if (!expect) add(c3, 'fail', `${r._src.file} ${r._src.row}행: 채널을 판정할 수 없음`, { file: r._src.file, row: r._src.row });
    else if (expect !== ch || r.채널 !== ch) add(c3, 'fail', `${r._src.file} ${r._src.row}행: 기대 채널 ${expect} ≠ 기록 ${ch}`, { file: r._src.file, row: r._src.row, fix: STEP.convert });
  });

  // ── 4. 발주통합 XLSX 재읽기 ─────────────────────────
  const c4 = C('workbook', '발주통합 3개 탭(내보낸 파일 재읽기)', STEP.export);
  const c7 = C('zeros', '앞자리 0 보존', STEP.export);
  const out = { 온라인: [], 위탁사: [], 공구: [] };
  let zeroTotal = 0, zeroLost = 0;
  try {
    const book = await openXlsx(bytes.workbook);
    for (const ch of CHANNELS) {
      const tab = learn.tabs[ch], list = plan.rows[ch];
      if (!book.sheet(ch)) { add(c4, 'fail', `내보낸 파일에 '${ch}' 시트가 없음`, { tab: ch, fix: STEP.export }); continue; }
      const g = await readGrid(book, ch, { maxRows: Math.max(tab.areaEnd, tab.dataStart + list.length) + 10 });
      const val = (rowNo, name) => { const c = tab.cols.get(name); return c ? g.get(rowNo)?.get(c) : undefined; };
      list.forEach((r, i) => {
        const rn = tab.dataStart + i;
        const loc = { file: r._src.file, sheet: r._src.sheet, row: r._src.row, tab: ch, tabRow: rn, fix: STEP.export };
        const o = { rn, ch, plan: r, text: {}, num: {} };
        const cmp = (name, planVal) => {
          const v = val(rn, name);
          const got = v ? (v.kind === 'text' ? v.text : v.kind === 'number' ? v.text : '') : '';
          o.text[name] = got;
          if (ID_FIELDS.includes(name) && v && v.kind === 'number') { add(c4, 'fail', `${ch} ${rn}행 ${name}: 숫자 셀로 저장됨(앞자리 0 유실 위험)`, loc); if (/^0\d/.test(String(planVal ?? ''))) zeroLost++; }
          if (String(planVal ?? '').trim() !== String(got).trim()) add(c4, 'fail', `${ch} ${rn}행 ${name}: 기대 '${planVal ?? ''}' ≠ 파일 '${got}'`, loc);
          if (ID_FIELDS.includes(name) && /^0\d/.test(String(planVal ?? ''))) { zeroTotal++; if (String(planVal) !== String(got)) zeroLost++; }
        };
        if (String(val(rn, '스토어')?.text ?? '') !== ch) add(c4, 'fail', `${ch} ${rn}행 스토어: '${val(rn, '스토어')?.text ?? ''}' ≠ '${ch}'`, loc);
        for (const name of TEXT_FIELDS) if (tab.cols.has(name)) cmp(name, name === '수취인 연락처' ? r['수취인 연락처'] : r[name]);
        const nums = [['발주일', r.발주일], ['주문일', r.주문일], ['수량', r.수량], ['수량(알)', r.수량 * r.units]];
        for (const [name, want] of nums) {
          if (!tab.cols.has(name)) continue;
          const v = val(rn, name); o.num[name] = v?.kind === 'number' ? v.num : null;
          if (want != null && !near(o.num[name], want, 0)) add(c4, 'fail', `${ch} ${rn}행 ${name}: 기대 ${want} ≠ 파일 ${v?.text ?? '(없음)'}`, loc);
        }
        for (const name of ['판매가', '정산가', '단가']) { const v = val(rn, name); o.num[name] = v?.kind === 'number' ? v.num : null; }
        out[ch].push(o);
      });
      // 입력 영역 뒤에 이전 데이터가 남지 않았는지
      const dcol = tab.cols.get('상세상품');
      for (let rn = tab.dataStart + list.length; rn <= Math.max(tab.areaEnd, tab.sharedMax || 0); rn++) {
        const v = g.get(rn)?.get(dcol);
        if (v && v.kind === 'text' && v.text) add(c4, 'fail', `${ch} ${rn}행: 입력 영역에 이전 데이터가 남아 있음('${v.text}')`, { tab: ch, tabRow: rn, fix: STEP.export });
      }
    }
  } catch (e) { add(c4, 'fail', `발주통합 파일을 다시 읽지 못함: ${e.message}`, { fix: STEP.export }); }
  c4.counts = Object.fromEntries(CHANNELS.map(ch => [ch, out[ch].length]));
  c7.counts = { zeroTotal, zeroLost };
  if (zeroLost) add(c7, 'fail', `앞자리 0이 있는 값 ${zeroTotal}개 중 ${zeroLost}개가 유실됨`);

  // ── 5. 정산가·단가 ─────────────────────────
  const c5 = C('settle', '정산가·단가(승인 기준과 대조)', STEP.convert);
  const settleDiffs = [];
  const bySrc = new Map();
  plan.fileStats.forEach((st, i) => { if (st.status === 'duplicate') return; const f = files[i]; for (const r of f?.rows || []) bySrc.set(srcId(f.name, r.src.sheet, r.src.row), r); });
  const feeSeen = new Map();
  let historyPriceRows = 0, filePriceDiff = 0, settleSum = { 온라인: 0, 위탁사: 0, 공구: 0 };
  const onlineGroups = new Map();
  for (const ch of CHANNELS) out[ch].forEach(o => {
    const r = o.plan, id = srcId(r._src.file, r._src.sheet, r._src.row);
    const loc = { file: r._src.file, sheet: r._src.sheet, row: r._src.row, tab: ch, tabRow: o.rn, fix: STEP.convert };
    const src = bySrc.get(id);
    if (o.num.정산가 != null) settleSum[ch] += o.num.정산가;
    if (ch === '온라인') {
      (onlineGroups.get(id) || onlineGroups.set(id, []).get(id)).push({ o, r, loc, src });
      const fee = learn.online.fees.get(r.구매처);
      if (fee === undefined) { add(c5, 'fail', `${ch} ${o.rn}행: 수수료율을 학습하지 못한 구매처 '${r.구매처}'`, loc); return; }
      feeSeen.set(r.구매처, fee);
      if (o.num.판매가 == null) { add(c5, 'review', `${ch} ${o.rn}행: 판매가 없음(자사몰 등) — 정산가 계산 불가`, loc); return; }
      if (!near(o.num.정산가, o.num.판매가 * (1 - fee))) { add(c5, 'fail', `${ch} ${o.rn}행 정산가: 판매가 ${o.num.판매가} × (1−${fee}) = ${(o.num.판매가 * (1 - fee)).toFixed(1)} ≠ 파일 ${o.num.정산가}`, loc); settleDiffs.push({ ...loc, item: r.상세상품, applied: o.num.정산가, expected: o.num.판매가 * (1 - fee), reason: '정산가 계산 불일치' }); }
      if (!near(o.num.단가, o.num.판매가 / r.수량)) add(c5, 'fail', `${ch} ${o.rn}행 단가: 기대 ${(o.num.판매가 / r.수량).toFixed(1)} ≠ 파일 ${o.num.단가}`, loc);
      return;
    }
    // 위탁사·공구: 정산가 = 수량 × 단가. 단가 근거 = 파일 단가 또는 발주DB 이력(최빈값)
    const applied = o.num.단가;
    if (r._priceSrc === 'user') {
      if (!near(o.num.정산가, r.수량 * applied)) { add(c5, 'fail', `${ch} ${o.rn}행 정산가: ${r.수량} × ${applied} ≠ 파일 ${o.num.정산가}`, loc); return; }
      if (!approvals.priceDiff) add(c5, 'review', `${ch} ${o.rn}행: 신규 품목 단가 ${applied}원은 화면에서 직접 입력한 값 — 단가 승인 필요`, loc);
      return;
    }
    if (!near(o.num.정산가, r.수량 * applied)) { add(c5, 'fail', `${ch} ${o.rn}행 정산가: ${r.수량} × ${applied} ≠ 파일 ${o.num.정산가}`, loc); settleDiffs.push({ ...loc, item: r.상세상품, applied: o.num.정산가, expected: r.수량 * applied, reason: '수량×단가 불일치' }); return; }
    const vendor = [...learn.vendors.values()].find(v => v.name === r.구매처);
    const entry = vendor?.entries.get(squash(itemKey(r.상세상품)));
    const hint = src?.priceHint > 0 ? src.priceHint : null;
    const dbUnit = entry?.price ?? null;
    if (hint != null) {
      if (hint === applied) return;
      if (r._orig.qty > 1 && hint === applied * r._orig.qty) { filePriceDiff++; settleDiffs.push({ ...loc, item: r.상세상품, applied, fileUnit: hint, dbUnit, reason: `파일 금액 ${hint}이 합계로 보임(단가×수량 ${applied}×${r._orig.qty})` }); if (!approvals.priceDiff) add(c5, 'review', `${ch} ${o.rn}행: 파일 금액 ${hint}이 합계로 보임 — 적용 단가 ${applied}`, loc); return; }
      filePriceDiff++;
      settleDiffs.push({ ...loc, item: r.상세상품, applied, fileUnit: hint, dbUnit, reason: `파일 단가 ${hint} ≠ 적용 단가 ${applied}(${dbUnit != null && dbUnit === applied ? '발주DB 이력 값' : '근거 불명확'})` });
      if (!approvals.priceDiff) add(c5, 'review', `${ch} ${o.rn}행: 파일 단가 ${hint} ≠ 적용 단가 ${applied}`, loc);
      return;
    }
    if (dbUnit != null && dbUnit === applied) { historyPriceRows++; return; }
    add(c5, 'fail', `${ch} ${o.rn}행: 적용 단가 ${applied}의 근거가 없음(파일 단가 없음, 발주DB 단가 ${dbUnit ?? '없음'})`, loc);
    settleDiffs.push({ ...loc, item: r.상세상품, applied, fileUnit: null, dbUnit, reason: '근거 불명확' });
  });
  // 카페24 '총 실결제금액'은 주문 단위 값이다. 같은 주문번호 행이 여러 개면 원본 값을 상품구매금액 비율로 나눈 금액이 기대값이고,
  // 같은 주문의 발주통합 판매가 합은 주문 결제액과 같아야 한다(품목마다 주문 전체 금액이 반복되면 실패).
  const ordRows = new Map();
  plan.fileStats.forEach((st, i) => { if (st.status === 'duplicate') return; const f = files[i]; if (f?.kind !== 'cafe24') return;
    for (const r of f.rows || []) if (r.orderNo) { const k = `${f.name}|${r.orderNo}`; (ordRows.get(k) || ordRows.set(k, []).get(k)).push(r); } });
  const orderSum = new Map();
  let evRows = 0, evPaid = 0, evSale = 0; const evOrders = new Set();
  for (const [id, list] of onlineGroups) {
    const src = list[0].src; if (!src) continue;
    const fileName = list[0].r._src.file;
    if (list.some(x => x.r._event)) {
      evRows += list.length; evPaid += list.reduce((a, x) => a + (x.r._event?.paidSale ?? 0), 0); evSale += list.reduce((a, x) => a + (x.o.num.판매가 ?? 0), 0);
      if (list.some(x => x.r._event && !(x.o.num.판매가 > 0 && Math.abs(x.o.num.판매가 - x.r._event.unit * x.r.수량) < 1))) add(c5, 'fail', `${fileName} ${list[0].r._src.row}행: 행사가 ${list[0].r._event.unit} × 수량 ≠ 발주통합 판매가`, list[0].loc);
      const ok3 = src?.orderNo ? `${fileName}|${src.orderNo}` : null; if (ok3) evOrders.add(ok3);
      continue;
    }
    const sib = src.orderNo ? ordRows.get(`${fileName}|${src.orderNo}`) : null;
    const multi = sib && sib.length > 1 && new Set(sib.map(r => r.pay)).size === 1 && src.pay > 0 && sib.every(r => r.gross > 0);
    const sum = list.reduce((a, x) => a + (x.o.num.판매가 ?? 0), 0);
    if (multi) {
      // 품목별 몫은 개당 판매가 이력 또는 상품구매금액 비율로 정해지므로 값 자체를 재계산하지 않고,
      // 한 품목에 주문 전체 금액이 반복되지 않았는지와 주문 전체 합계가 결제액과 같은지를 확인한다.
      if (sum >= src.pay && sib.length > 1) add(c5, 'fail', `${fileName} ${src.src.row}행: 다품목 주문 결제액 ${src.pay} 전체가 한 품목에 반영됨(주문당 배분 필요)`, list[0].loc);
      const ok2 = `${fileName}|${src.orderNo}`; orderSum.set(ok2, (orderSum.get(ok2) || 0) + sum);
      continue;
    }
    const sale = src.pay > 0 ? src.pay : src.gross > 0 ? src.gross : null;
    if (sale == null) continue;
    if (Math.abs(sum - sale) > list.length) add(c5, 'fail', `${list[0].r._src.file} ${list[0].r._src.row}행: 원본 총 실결제금액 ${sale} ≠ 발주통합 판매가 합 ${sum}`, list[0].loc);
  }
  if (evRows) add(c5, 'info', `사용자 입력 행사가 적용 ${evRows}행: 카페24 실결제 기준 ${evPaid.toLocaleString('ko-KR')}원 → 행사가 기준 ${evSale.toLocaleString('ko-KR')}원(근거는 사용자 입력, 대조 대상 아님)`);
  for (const [k, sum] of orderSum) {
    if (evOrders.has(k)) continue;
    const sib = ordRows.get(k);
    if (Math.abs(sum - sib[0].pay) > sib.length + 1) add(c5, 'fail', `${k.split('|')[0]} 주문 ${k.split('|')[1]}: 품목별 판매가 합 ${sum} ≠ 주문 결제액 ${sib[0].pay}`, { file: k.split('|')[0], fix: STEP.convert });
  }
  if (historyPriceRows && !approvals.settlement) add(c5, 'review', `파일에 단가가 없어 발주DB 이력 단가(최빈값)로 정산한 행 ${historyPriceRows}건 — 정산 기준 승인 필요`, { fix: STEP.export });
  if (feeSeen.size && !approvals.settlement) add(c5, 'review', `온라인 수수료율은 발주DB 학습값을 사용: ${[...feeSeen].map(([k, v]) => `${k} ${(v * 100).toFixed(1)}%`).join(', ')} — 정산 기준 승인 필요`, { fix: STEP.export });
  if (approvals.settlement && (historyPriceRows || feeSeen.size)) add(c5, 'info', `승인된 기준 적용: 이력 단가 ${historyPriceRows}건, 학습 수수료율 ${feeSeen.size}종, 비교 허용오차 ±0.5원`);
  c5.counts = { historyPriceRows, filePriceDiff, settleSum };

  // ── 6. 품목 식별(표준 제품명·박스/벌크·입수·수량) ───────────
  const c6 = C('items', '품목 식별(표준 제품명·[알파벳]·박스/벌크·입수·수량)', STEP.convert);
  const masterByKey = new Map([...learn.master.values()].map(m => [squash(m.detail), m]));
  let boxRows = 0, bulkRows = 0;
  for (const ch of CHANNELS) out[ch].forEach(o => {
    const r = o.plan;
    const loc = { file: r._src.file, sheet: r._src.sheet, row: r._src.row, tab: ch, tabRow: o.rn, fix: STEP.convert };
    const detail = o.text.상세상품 ?? r.상세상품, sans = itemKey(detail), key = squash(sans);
    const bulk = /^벌크-/.test(sans);
    bulk ? bulkRows++ : boxRows++;
    let entry = null;
    if (ch === '온라인') entry = learn.online.entries.get(key) || masterByKey.get(key);
    else {
      const vendor = [...learn.vendors.values()].find(v => v.name === r.구매처);
      const tag = (/^\[([^\]]+)\]/.exec(detail) || [])[1] || '';
      if (!vendor) add(c6, 'fail', `${ch} ${o.rn}행: 거래처 '${r.구매처}'를 발주DB에서 찾을 수 없음`, loc);
      else if ((vendor.tag || '') !== tag) add(c6, 'fail', `${ch} ${o.rn}행: 상세상품 태그 [${tag}] ≠ 거래처 태그 [${vendor.tag || ''}]`, loc);
      entry = vendor?.entries.get(key) || learn.online.entries.get(key) || masterByKey.get(key);
    }
    if (ch === '온라인' && /^\[/.test(detail)) add(c6, 'fail', `${ch} ${o.rn}행: 온라인 상세상품에 위탁사 태그가 붙음('${detail}')`, loc);
    if (!entry && opt.newItems?.[key]) {
      // 화면에서 직접 추가한 신규 품목: 입력한 입수·제품명과 파일 값이 같은지만 확인한다.
      const ni = opt.newItems[key];
      if (ni.units !== r.units) add(c6, 'fail', `${ch} ${o.rn}행: 입수 ${r.units} ≠ 직접 추가한 신규 품목 입수 ${ni.units}`, loc);
      if (o.text.제품명 !== ni.product) add(c6, 'fail', `${ch} ${o.rn}행: 제품명 '${o.text.제품명}' ≠ 직접 추가한 신규 품목 제품명 '${ni.product}'`, loc);
      const srcRow2 = bySrc.get(srcId(r._src.file, r._src.sheet, r._src.row));
      if (srcRow2 && o.num.수량 !== srcRow2.qty * r._mult) add(c6, 'fail', `${ch} ${o.rn}행: 판매 단위 수량 ${o.num.수량} ≠ 원본 수량 ${srcRow2.qty}×${r._mult}`, loc);
      add(c6, 'info', `${ch} ${o.rn}행: 화면에서 직접 추가한 신규 품목 '${sans}'(입수 ${ni.units}) — 발주DB에 정식 등록 권장`, loc);
      return;
    }
    if (!entry) { add(c6, 'review', `${ch} ${o.rn}행: '${sans}'가 발주DB 품목 목록에 없음(승인된 신규 품목?)`, loc); return; }
    if (entry.units && entry.units !== r.units) add(c6, 'fail', `${ch} ${o.rn}행: 입수 ${r.units} ≠ 발주DB 입수 ${entry.units}`, loc);
    if (entry.bulk != null && !!entry.bulk !== bulk) add(c6, 'fail', `${ch} ${o.rn}행: 박스/벌크 구분 불일치(상세상품 '${sans}')`, loc);
    const std = entry.product || learn.productName(sans);
    if (std && o.text.제품명 !== std) add(c6, 'fail', `${ch} ${o.rn}행: 표준 제품명 '${o.text.제품명}' ≠ 발주DB '${std}'`, loc);
    const box = /(\d+)개입/.exec(sans), bl = /^벌크-(\d+)/.exec(sans);
    if (!bulk && box && +box[1] !== r.units) add(c6, 'fail', `${ch} ${o.rn}행: 상품명의 ${box[1]}개입 ≠ 입수 ${r.units}`, loc);
    if (bulk && bl && +bl[1] !== r.units) add(c6, 'fail', `${ch} ${o.rn}행: 벌크-${bl[1]} ≠ 입수 ${r.units}`, loc);
    const srcRow = bySrc.get(srcId(r._src.file, r._src.sheet, r._src.row));
    if (srcRow && o.num.수량 !== srcRow.qty * r._mult) add(c6, 'fail', `${ch} ${o.rn}행: 판매 단위 수량 ${o.num.수량} ≠ 원본 수량 ${srcRow.qty}×${r._mult}`, loc);
  });
  c6.counts = { boxRows, bulkRows };

  // ── 8. B-type 대상 구분 ─────────────────────────
  const c8 = C('scope', '출고 대상 구분(롯데택배 확정 / 보류 / 직접배송·타 택배)', STEP.invoice);
  const totalRows = CHANNELS.reduce((a, ch) => a + plan.rows[ch].length, 0);
  const ex = inv.excluded;
  const eligibleRows = invoices.reduce((a, v) => a + v.rows.length, 0);
  const courierN = Object.values(ex.courier).reduce((a, b) => a + b, 0);
  if (eligibleRows + courierN + ex.channelOff + ex.shipped !== totalRows) add(c8, 'fail', `발주통합 ${totalRows}행 ≠ 송장 대상 ${eligibleRows} + 타 택배 ${courierN} + 채널 제외 ${ex.channelOff} + 이미 출고 ${ex.shipped}`);
  if (ex.channelOff) add(c8, 'review', `송장 대상 채널에서 해제된 행 ${ex.channelOff}건 — 이 채널은 B-type·포장리스트에 없음`, { fix: STEP.invoice });
  for (const [k, n] of Object.entries(ex.courier)) add(c8, 'info', `${k} ${n}행: 롯데택배 아님 — B-type 제외`);
  if (ex.shipped) add(c8, 'info', `이미 출고한 회차 ${ex.shipped}행은 이번 B-type·포장리스트에서 제외`);
  if (plan.holds.length) add(c8, 'info', `보류 ${plan.holds.length}건은 발주통합·B-type·포장리스트에 포함되지 않음`);
  c8.counts = { totalRows, eligibleRows, courier: ex.courier, channelOff: ex.channelOff, shipped: ex.shipped, holds: plan.holds.length };

  // ── 9. 송장(포장) 그룹: 규칙 검증 + 발주통합 재읽기 값으로 독립 재그룹 ─────────
  const c9 = C('groups', '송장 그룹(채널·수취 정보·주문번호 규칙)', STEP.invoice);
  const seen = new Map();
  for (const v of invoices) {
    for (const r of v.rows) seen.set(rowKey(r), (seen.get(rowKey(r)) || 0) + 1);
    if (new Set(v.rows.map(r => r.채널)).size > 1) add(c9, 'fail', `송장 ${v.n}: 서로 다른 채널이 한 송장으로 묶임`, { fix: STEP.invoice });
    if (v.rows.length > 1) {
      const persons = new Set(v.rows.map(r => `${squash(r.수취인명)}|${digits(r['수취인 연락처'])}|${squash(r.주소)}`));
      if (persons.size > 1) add(c9, 'fail', `송장 ${v.n}: 수취인·연락처·전체 주소가 다른 행이 묶임`, { fix: STEP.invoice });
      const orders = new Set(v.rows.map(r => String(r.주문고유번호 || '')));
      if (!opt.mergeSamePerson && orders.size > 1) add(c9, 'fail', `송장 ${v.n}: 합포장이 꺼져 있는데 서로 다른 주문이 묶임`, { fix: STEP.invoice });
      if (!opt.mergeSamePerson && v.rows.some(r => !String(r.주문고유번호 || '').trim())) add(c9, 'fail', `송장 ${v.n}: 주문번호가 빈 행이 자동으로 한 주문처럼 묶임`, { fix: STEP.invoice });
    }
    const qty = v.rows.reduce((a, r) => a + r.수량, 0), iq = v.items.reduce((a, it) => a + it.qty, 0);
    if (qty !== iq) add(c9, 'fail', `송장 ${v.n}: 품목 수량 합 ${iq} ≠ 원주문 수량 합 ${qty}`);
    if (v.confirm.length && !v.acked) add(c9, 'review', `송장 ${v.n}(${v.channel}, ${maskName(v.recipient)}, ${v.rows[0]._src.file} ${v.rows[0]._src.row}행): ${v.confirm.join(' / ')} — 담당자 확인`, { file: v.rows[0]._src.file, row: v.rows[0]._src.row, fix: STEP.invoice });
  }
  for (const ch of CHANNELS) plan.rows[ch].forEach(r => {
    const k = rowKey(r);
    const inScope = (opt.invoiceChannels || CHANNELS).includes(ch) && r.택배사 === '롯데택배' && !(opt.shipped || new Set()).has(k);
    const n = seen.get(k) || 0;
    if (inScope && n !== 1) add(c9, 'fail', `${r._src.file} ${r._src.row}행(${r.상세상품}): 송장에 ${n}번 들어감(정확히 1번이어야 함)`, { file: r._src.file, row: r._src.row });
    if (!inScope && n) add(c9, 'fail', `${r._src.file} ${r._src.row}행: 출고 대상이 아닌데 송장에 포함됨`, { file: r._src.file, row: r._src.row });
  });
  // 독립 재그룹(재읽기한 발주통합 값 기준)
  const wbElig = [];
  for (const ch of CHANNELS) out[ch].forEach(o => {
    if (!(opt.invoiceChannels || CHANNELS).includes(ch) || o.text.택배사 !== '롯데택배' || (opt.shipped || new Set()).has(rowKey(o.plan))) return;
    wbElig.push({ ch, who: o.text.수취인명, phone: o.text['수취인 연락처'], zip: o.text.우편번호, addr: o.text.주소, memo: o.text.배송메세지, detail: o.text.상세상품,
      qty: o.num.수량, pcs: o.num['수량(알)'], order: o.text.주문고유번호 || '', route: o.text.구매처, rk: rowKey(o.plan) });
  });
  const reGroups = regroup(wbElig, !!opt.mergeSamePerson);
  const sig = (ch, who, phone, zip, addr, product) => [ch, who, digits(phone), zip, squash(addr), product].join('¦');
  const sigPlan = invoices.map(v => sig(v.channel, v.recipient, v.phone, v.zip, v.addr, v.product)).sort();
  const sigRe = reGroups.map(g => sig(g.ch, g.who, g.phone, g.zip, g.addr, g.product)).sort();
  if (reGroups.length !== invoices.length) add(c9, 'fail', `재읽기한 발주통합으로 다시 묶은 송장 ${reGroups.length}건 ≠ 계산된 송장 ${invoices.length}건`, { fix: STEP.invoice });
  else if (sigPlan.join('\n') !== sigRe.join('\n')) add(c9, 'fail', '재읽기한 발주통합으로 다시 묶은 송장 내용이 계산된 송장과 다름', { fix: STEP.invoice });
  c9.counts = { groups: invoices.length, regrouped: reGroups.length, confirmPending: inv.confirm.length, candidates: inv.candidates, crossChannel: inv.crossChannel };

  // ── 10. B-type 재읽기 ─────────────────────────
  const c10 = C('btype', '롯데 B-type XLSX(내보낸 파일 재읽기)', STEP.invoice);
  const btItems = new Map(), btRows = [];
  try {
    const bk = await openXlsx(bytes.invoice);
    const name = bk.sheets[0].name;
    const g = await readGrid(bk, name);
    B_TYPE_HEADERS.forEach((h, i) => { if ((g.get(1)?.get(i + 1)?.text ?? '') !== h) add(c10, 'fail', `헤더 ${i + 1}열: 기대 '${h}' ≠ '${g.get(1)?.get(i + 1)?.text ?? ''}'`, { fix: STEP.invoice }); });
    const dataRows = [...g.keys()].filter(r => r > 1).sort((a, b) => a - b);
    if (dataRows.length !== invoices.length) add(c10, 'fail', `B-type 데이터 행 ${dataRows.length}건 ≠ 송장 그룹 ${invoices.length}건`, { fix: STEP.invoice });
    const sender = opt.sender || {};
    invoices.forEach((v, i) => {
      const rn = i + 2, cv = c => g.get(rn)?.get(c);
      const t = c => { const x = cv(c); return x ? String(x.text ?? '').trim() : ''; };
      const loc = { file: v.rows[0]._src.file, row: v.rows[0]._src.row, tab: 'B-type', tabRow: rn, fix: STEP.invoice };
      const want = [[1, v.orderNo, '주문번호'], [7, v.recipient, '받는사람'], [8, v.phone, '전화번호1'], [10, v.zip, '우편번호'], [11, v.addr, '주소'], [12, v.product, '상품명1'], [15, v.memo, '배송메시지']];
      for (const [c, w, label] of want) if (t(c) !== String(w ?? '').trim()) add(c10, 'fail', `B-type ${rn}행 ${label}: 기대 '${w ?? ''}' ≠ 파일 '${t(c)}'`, loc);
      for (const c of [8, 10]) if (cv(c)?.kind === 'number') add(c10, 'fail', `B-type ${rn}행 ${B_TYPE_HEADERS[c - 1]}: 숫자 셀(앞자리 0 유실 위험)`, loc);
      if (t(2) !== String(sender.name ?? '').trim()) add(c10, 'fail', `B-type ${rn}행 보내는사람: 기대 '${sender.name ?? ''}' ≠ '${t(2)}'`, loc);
      if (t(18)) add(c10, 'info', `B-type ${rn}행: 운송장번호가 이미 있음`);
      const p = parseProductText(t(12));
      if (!p.ok) add(c10, 'review', `B-type ${rn}행 상품명1을 품목·수량으로 해석하지 못함('${t(12)}')`, loc);
      for (const it of p.items) btItems.set(it.name, (btItems.get(it.name) || 0) + it.qty);
      btRows.push({ rn, product: t(12), recipient: t(7), addr: t(11) });
    });
    if (!String(sender.name ?? '').trim()) add(c10, 'fail', '보내는사람(송하인)이 비어 있음', { fix: STEP.invoice });
    if (!String(sender.phone ?? '').trim()) add(c10, 'review', '송하인 전화번호가 비어 있음', { fix: STEP.invoice });
  } catch (e) { add(c10, 'fail', `B-type 파일을 다시 읽지 못함: ${e.message}`, { fix: STEP.invoice }); }
  c10.counts = { rows: btRows.length };

  // ── 11. 포장리스트 재읽기 ─────────────────────────
  const c11 = C('packing', '포장리스트(내보낸 파일 재읽기)', STEP.invoice);
  const pkItems = new Map(), pkRowItems = new Map();
  let pkInvoices = null, pkRows = 0;
  try {
    const pk = await openXlsx(bytes.packing);
    const g = await readGrid(pk, PACK_SHEET);
    const T = (r, c) => String(g.get(r)?.get(c)?.text ?? '').trim();
    if (T(2, 1) !== '번호' || T(2, 2) !== '받는사람' || T(2, 3) !== '상품명' || T(2, 4) !== '주소') add(c11, 'fail', '왼쪽 표 헤더(번호·받는사람·상품명·주소)가 다름', { fix: STEP.invoice });
    const fp8 = (/회차\s*(\S+)/.exec(T(1, 6)) || [])[1] || '';
    if (opt.fp8 && fp8 !== opt.fp8) add(c11, 'fail', `회차 코드 불일치: 포장리스트 '${fp8}' ≠ 이번 회차 '${opt.fp8}'(다른 회차 파일이 섞였을 수 있음)`, { fix: STEP.invoice });
    const lefts = [];
    for (const r of [...g.keys()].filter(x => x >= 3).sort((a, b) => a - b)) {
      const no = g.get(r)?.get(1);
      if (no && no.kind === 'number' && T(r, 4)) lefts.push({ r, no: no.num, who: T(r, 2), product: T(r, 3), addr: T(r, 4) });
    }
    pkRows = lefts.length;
    if (lefts.length !== btRows.length) add(c11, 'fail', `포장리스트 송장 행 ${lefts.length}건 ≠ B-type 데이터 행 ${btRows.length}건`, { fix: STEP.invoice });
    lefts.forEach((l, i) => {
      const b = btRows[i], v = invoices[i];
      if (l.no !== i + 1) add(c11, 'fail', `포장리스트 ${l.r}행 번호 ${l.no} ≠ ${i + 1}`, { tab: PACK_SHEET, tabRow: l.r });
      if (b && (l.product !== b.product || l.who !== b.recipient || l.addr !== b.addr)) add(c11, 'fail', `포장리스트 ${l.r}행이 B-type ${b.rn}행과 다름(받는사람·상품명·주소)`, { file: v?.rows[0]._src.file, row: v?.rows[0]._src.row, tab: PACK_SHEET, tabRow: l.r, fix: STEP.invoice });
      const p = parseProductText(l.product);
      for (const it of p.items) pkRowItems.set(it.name, (pkRowItems.get(it.name) || 0) + it.qty);
    });
    // 제품별 합계표
    let head = null, totalRow = null, cntRow = null;
    for (const r of [...g.keys()].sort((a, b) => a - b)) {
      if (r >= 3 && T(r, 6) === '상품명' && head == null) head = r;
      else if (head != null && T(r, 6) === '총합계') totalRow = r;
      else if (T(r, 6) === '총 송장 수') cntRow = r;
    }
    if (head == null || totalRow == null) add(c11, 'fail', '제품별 합계표를 찾지 못함', { fix: STEP.invoice });
    else {
      const num = (r, c) => g.get(r)?.get(c)?.kind === 'number' ? g.get(r).get(c).num : 0;
      const rowTotals = { 온라인: 0, 쿠팡: 0, 위탁사: 0, 공구: 0, qty: 0, pcs: 0 };
      for (let r = head + 1; r < totalRow; r++) {
        const item = T(r, 6); if (!item) continue;
        const [a, b2, c, d, q, pcs] = [7, 8, 9, 10, 11, 12].map(x => num(r, x));
        if (a + b2 + c + d !== q) add(c11, 'fail', `합계표 '${item}': 채널별 합 ${a + b2 + c + d} ≠ 합계 ${q}`, { tab: PACK_SHEET, tabRow: r });
        pkItems.set(item, { qty: q, pcs, ch: { 온라인: a, 쿠팡: b2, 위탁사: c, 공구: d } });
        rowTotals.온라인 += a; rowTotals.쿠팡 += b2; rowTotals.위탁사 += c; rowTotals.공구 += d; rowTotals.qty += q; rowTotals.pcs += pcs;
      }
      for (const [k, c] of [['온라인', 7], ['쿠팡', 8], ['위탁사', 9], ['공구', 10], ['qty', 11], ['pcs', 12]]) if (num(totalRow, c) !== rowTotals[k]) add(c11, 'fail', `합계표 총합계(${k}) ${num(totalRow, c)} ≠ 품목 합 ${rowTotals[k]}`, { tab: PACK_SHEET, tabRow: totalRow, fix: STEP.invoice });
    }
    if (cntRow == null) add(c11, 'fail', '총 송장 수 표시가 없음', { fix: STEP.invoice });
    else {
      pkInvoices = g.get(cntRow)?.get(7)?.num ?? null;
      if (pkInvoices !== btRows.length) add(c11, 'fail', `포장리스트 총 송장 수 ${pkInvoices} ≠ B-type 데이터 행 ${btRows.length}건`, { fix: STEP.invoice });
    }
  } catch (e) { add(c11, 'fail', `포장리스트를 다시 읽지 못함: ${e.message}`, { fix: STEP.invoice }); }
  add(c11, 'info', `양식 ${PACK_FORMAT_NOTE}`);
  c11.counts = { rows: pkRows, invoices: pkInvoices };

  // ── 12. 품목별 출고 수량 4중 대조 ─────────────────────────
  const c12 = C('totals', '품목별 출고 수량(발주통합 ↔ B-type ↔ 포장리스트)', STEP.invoice);
  const tPlan = new Map(itemTotals(invoices).map(t => [t.item, t]));
  const tWb = new Map();
  for (const x of wbElig) { const k = itemKey(x.detail); const t = tWb.get(k) || { qty: 0, pcs: 0 }; t.qty += x.qty; t.pcs += x.pcs; tWb.set(k, t); }
  const allItems = [...new Set([...tPlan.keys(), ...tWb.keys(), ...btItems.keys(), ...pkItems.keys(), ...pkRowItems.keys()])].sort((a, b) => a.localeCompare(b, 'ko'));
  const itemRows = [];
  for (const k of allItems) {
    const row = { item: k, plan: tPlan.get(k)?.qty ?? 0, workbook: tWb.get(k)?.qty ?? 0, btype: btItems.get(k) ?? 0, packingRows: pkRowItems.get(k) ?? 0, packing: pkItems.get(k)?.qty ?? 0,
      pcsPlan: tPlan.get(k)?.pcs ?? 0, pcsWorkbook: tWb.get(k)?.pcs ?? 0, pcsPacking: pkItems.get(k)?.pcs ?? 0 };
    row.ok = row.plan === row.workbook && row.workbook === row.btype && row.btype === row.packing && row.packing === row.packingRows && row.pcsPlan === row.pcsWorkbook && row.pcsWorkbook === row.pcsPacking;
    if (!row.ok) add(c12, 'fail', `${k}: 계산 ${row.plan} / 발주통합 ${row.workbook} / B-type ${row.btype} / 포장리스트 상품명 ${row.packingRows} · 합계표 ${row.packing} (낱개 ${row.pcsPlan}/${row.pcsWorkbook}/${row.pcsPacking})`, { fix: STEP.invoice });
    itemRows.push(row);
  }
  if (!itemRows.length && invoices.length) add(c12, 'fail', '송장은 있는데 품목 합계가 비어 있음');
  c12.counts = { items: itemRows.length };

  // 개요
  const result = {
    status: checks.reduce((s, c) => (RANK[c.status] > RANK[s] ? c.status : s), 'pass'),
    kind: '출고 예정 건 검증(운송장번호 미부여)',
    realDataVerified: false,
    realDataNote: '11/27 수작업본·기존 B-type·포장리스트와의 실자료 대조, 롯데 업로드 접수 검증은 이 검증에 포함되지 않음',
    packFormatNote: PACK_FORMAT_NOTE,
    checks, fileTable, itemRows, settleDiffs,
    counts: {
      channels: Object.fromEntries(CHANNELS.map(ch => [ch, { rows: plan.rows[ch].length, qty: plan.rows[ch].reduce((a, r) => a + r.수량, 0), settle: settleSum[ch] }])),
      invoices: invoices.length, eligibleRows, holds: plan.holds.length, excluded: (plan.excluded || []).length, courier: ex.courier, shipped: ex.shipped,
    },
    crosswalk: invoices.flatMap(v => v.rows.map(r => ({ invoice: v.n, channel: v.channel, orderNo: r.주문고유번호 || '', file: r._src.file, sheet: r._src.sheet || '', row: r._src.row,
      detail: r.상세상품, qty: r.수량, recipient: maskName(v.recipient), invoiceOrderNos: v.orderNos.join(', '), merged: v.rows.length > 1 }))),
  };
  return result;
}

// 재읽기한 발주통합 값만으로 다시 묶는 독립 구현(build.invoiceGroups와 별개로 같은 승인 규칙을 적용)
function regroup(rows, merge) {
  const person = x => `${squash(x.who)}|${digits(x.phone)}|${squash(x.addr)}`;
  const miss = x => !squash(x.who) || !digits(x.phone) || !squash(x.addr);
  const memos = new Map();
  for (const x of rows) { if (miss(x)) continue; const k = `${x.ch}|${person(x)}`; if (!memos.has(k)) memos.set(k, new Set()); if (squash(x.memo)) memos.get(k).add(squash(x.memo)); }
  const groups = new Map();
  for (const x of rows) {
    let key;
    if (miss(x)) key = `solo|${x.rk}`;
    else if (merge) key = (memos.get(`${x.ch}|${person(x)}`)?.size || 0) > 1 ? `solo|${x.rk}` : `${x.ch}|${person(x)}`;
    else key = `${x.ch}|${person(x)}|${String(x.order).trim() || `행:${x.rk}`}`;
    if (!groups.has(key)) groups.set(key, { ch: x.ch, who: x.who, phone: x.phone, zip: x.zip, addr: x.addr, items: new Map() });
    const g = groups.get(key);
    g.items.set(x.detail, (g.items.get(x.detail) || 0) + x.qty);
  }
  return [...groups.values()].map(g => ({ ...g, product: [...g.items].map(([d, q], i) => `${i === 0 ? (/^\[[^\]]+\]/.exec(d) || [''])[0] : ''}${itemKey(d)}${q}`).join(' ') }));
}
