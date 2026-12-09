// 출고 전 최종 검증 회귀 테스트(가상 예제만 사용). 실행: node tests/final.mjs  (먼저 python3 tests/make_examples.py)
// 내보낸 XLSX 바이트를 다시 읽어 대조하는 verify.js가 정상/오류/변조 케이스를 올바르게 판정하는지 확인한다.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { learnWorkbook } from '../src/learn.js';
import { readInput } from '../src/parse.js';
import { buildPlan } from '../src/build.js';
import { runFinal, makeFingerprint } from '../src/final.js';
import { verifyBundle } from '../src/verify.js';
import { makeInvoiceXlsx } from '../src/invoice.js';
import { makePackingXlsx } from '../src/pack.js';
import { readZip, entryText } from '../src/zip.js';
import { toSerial, squash } from '../src/util.js';
import { SETTINGS } from '../src/settings.js';
import { parseComposition, suggestItem, checkNewItem } from '../src/newitems.js';
import { checkPromo, addPromo, promoActive } from '../src/fixes.js';
import { checkDbEdit, setDbEdit, setFeeEdit, countDbEdits } from '../src/fixes.js';
import { applyFixes, fixKind, checkFix, setFix } from '../src/fixes.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const EX = path.join(here, '..', 'examples');
const load = n => ({ name: n, bytes: new Uint8Array(fs.readFileSync(path.join(EX, n))) });
SETTINGS.gonggu = ['가상공구사'];

let pass = 0, fail = 0;
const t = async (name, fn) => { try { await fn(); pass++; console.log(`  ✓ ${name}`); } catch (e) { fail++; console.log(`  ✗ ${name}\n      ${e.message}`); } };
const ok = (c, m) => { if (!c) throw new Error(m); };
const eq = (a, b, m = '') => { if (JSON.stringify(a) !== JSON.stringify(b)) throw new Error(`${m} 기대=${JSON.stringify(b)} 실제=${JSON.stringify(a)}`); };

const learn = await learnWorkbook(load('가상_발주통합.xlsx').bytes);
const P = {};
for (const n of fs.readdirSync(EX)) P[n] = await readInput(load(n), { yearRef: 2026 });
const OUT_DATE = toSerial(2026, 12, 7);
const SENDER = { name: '가상송하인(유)', phone: '010-0000-0000', zip: '12345', addr: '가상주소' };
const APPROVED = { settlement: true, priceDiff: true };
const CLEAN = ['가상_카페24.csv', '가상업체A_발주서_261207.xlsx', '가상업체B_코엔에프유한회사_20261207.xlsx', '가상공구사_코엔에프_20261207.xlsx', '가상_B-type샘플.xlsx'];

// 파일 사본(내용 변경 → 해시도 달라짐). 같은 이름의 수정본 교체나 행 변조를 흉내 낸다.
const edit = (f, fn, tag = 'x') => ({ ...f, hash: `${f.hash}${tag}`, rows: f.rows.map(r => { const c = { ...r, src: { ...r.src } }; fn(c); return c; }) });

async function round(files, { decisions, ctx = {}, lrn = learn } = {}) {
  const d = decisions || { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {} };
  const opt = { outDate: OUT_DATE, decisions: d, invoiceChannels: ['온라인', '위탁사', '공구'], mergeSamePerson: false, shipped: new Set(), packAck: {}, ...ctx };
  const plan = buildPlan(lrn, files, opt);
  const F = await runFinal({ learn: lrn, plan, files, ctx: { ...opt, sender: SENDER, approvals: APPROVED, ...ctx } });
  return { plan, F, R: F.result, opt };
}
// 보류를 모두 사유와 함께 제외해 '검토 끝난' 정상 상태를 만든다(제외 사유 추적 자체도 검증됨).
async function cleanDecisions(files) {
  const d = { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {} };
  const p0 = buildPlan(learn, files, { outDate: OUT_DATE, decisions: d });
  for (const h of p0.holds) d.excludeRow[h.id] = '가상 테스트: 보류 건을 사유와 함께 제외';
  return d;
}
const chk = (R, id) => R.checks.find(c => c.id === id);
const clean = CLEAN.map(n => P[n]);
const dClean = await cleanDecisions(clean);
const base = await round(clean, { decisions: dClean });

console.log('정상 흐름');
await t('정상 3채널: 같은 회차 세 파일이 재읽기 대조를 모두 통과', () => {
  for (const c of base.R.checks) ok(c.status === 'pass', `${c.title}: ${c.status} ${c.items.filter(i => i.level !== 'info').map(i => i.msg).join(' | ')}`);
  eq(base.R.status, 'pass');
  eq(base.R.counts.channels.온라인.rows > 0 && base.R.counts.channels.위탁사.rows > 0 && base.R.counts.channels.공구.rows > 0, true);
});
await t('원본 행 추적: 변환 + 보류 + 사유 남긴 제외 = 원본 유효 행, 한 행이 여러 품목이면 발주통합 행이 더 많음', () => {
  const tr = chk(base.R, 'trace').counts;
  eq(tr.converted + tr.held + tr.excluded, tr.sourceRows);
  ok(tr.excluded > 0 && tr.held === 0, '사유를 남겨 제외한 행이 추적되어야 함');
  const cafe = base.R.fileTable.find(r => r.name === '가상_카페24.csv');
  ok(cafe.outRows > cafe.converted, '옵션 열거(대추차+생강차)는 한 원본 행이 두 행으로 나뉨');
});
await t('B-type 행 수 = 송장 그룹 수 = 포장리스트 송장 수(발주통합 행 수와 비교하지 않음)', () => {
  eq(chk(base.R, 'btype').counts.rows, base.plan.invoice.count); eq(chk(base.R, 'packing').counts.invoices, base.plan.invoice.count);
  ok(base.plan.invoice.count < base.R.counts.eligibleRows, '합쳐진 송장이 있어 행 수와 달라야 함');
});
await t('품목별 수량: 계산·발주통합·B-type·포장리스트(상품명/합계표) 모두 일치', () => {
  ok(base.R.itemRows.length > 5, '품목 수'); ok(base.R.itemRows.every(r => r.ok), JSON.stringify(base.R.itemRows.filter(r => !r.ok)));
});
await t('앞자리 0 보존 확인 건수가 있고 유실 0', () => { const z = chk(base.R, 'zeros').counts; ok(z.zeroTotal > 0, '앞자리 0 값이 있어야 함'); eq(z.zeroLost, 0); });
await t('정산가: 파일 단가가 있으면 파일=적용 단가로 통과, 온라인은 판매가×(1−수수료율)', () => {
  const s = chk(base.R, 'settle'); eq(s.status, 'pass');
  ok(base.R.counts.channels.온라인.settle > 0 && base.R.counts.channels.위탁사.settle > 0, '채널별 정산가 합');
});
await t('실자료 검증은 하지 않았다는 표시가 결과에 항상 있음(실사용 검증 통과로 표시하지 않음)', () => {
  eq(base.R.realDataVerified, false); ok(/실자료/.test(base.R.realDataNote), '문구'); ok(/근사 양식/.test(base.R.packFormatNote), '포장리스트 양식 표시'); ok(/출고 예정/.test(base.R.kind), '출고 예정 건 표시');
});
await t('대조표·결과에 받는사람 전체 이름이 남지 않음(마스킹)', async () => {
  ok(base.R.crosswalk.length > 0 && base.R.crosswalk.every(x => !/가상수취\d/.test(x.recipient)), '마스킹');
  const z = readZip(base.F.bytes.report); let txt = '';
  for (const [, e] of z) txt += await entryText(e);
  ok(!/가상수취\d/.test(txt), '대조표에 원문 이름이 있음');
  ok(/송장 대조표/.test(txt) && /불일치·확인목록/.test(txt), '시트 구성');
});

console.log('회차·입력 변경');
await t('같은 입력·결정·설정이면 회차 코드가 같고, 승인·송하인·합포장·결정·파일이 바뀌면 달라짐', async () => {
  const f = (c = {}) => makeFingerprint(clean, { decisions: dClean, outDate: OUT_DATE, invoiceChannels: ['온라인', '위탁사', '공구'], mergeSamePerson: false, approvals: APPROVED, packAck: {}, shipped: new Set(), sender: SENDER, ...c });
  const a = await f(); eq(a, await f()); eq(a, base.F.fingerprint);
  for (const [k, c] of Object.entries({ 승인: { approvals: {} }, 송하인: { sender: { ...SENDER, phone: '' } }, 합포장: { mergeSamePerson: true }, 결정: { decisions: { ...dClean, excludeRow: {} } }, 채널: { invoiceChannels: ['온라인'] } })) ok((await f(c)) !== a, `${k} 변경이 회차 코드에 반영되어야 함`);
  ok((await makeFingerprint([...clean, P['가상업체A_발송장.xlsx']], { decisions: dClean, outDate: OUT_DATE, invoiceChannels: [], approvals: APPROVED, sender: SENDER })) !== a, '파일 추가');
});
await t('늦은 메일 파일 추가: 새 회차로 다시 만들고, 이전 회차 바이트는 새 계획과 맞지 않아 통과하지 못함', async () => {
  const files2 = [...clean, P['가상업체A_발송장.xlsx']];
  const d2 = await cleanDecisions(files2);
  const r2 = await round(files2, { decisions: d2 });
  ok(r2.F.fingerprint !== base.F.fingerprint, '회차 코드'); eq(r2.R.status, 'pass'); ok(r2.plan.invoice.count > base.plan.invoice.count, '송장 증가');
  const stale = await verifyBundle({ learn, plan: r2.plan, files: files2, bytes: base.F.bytes, opt: { approvals: APPROVED, mergeSamePerson: false, invoiceChannels: ['온라인', '위탁사', '공구'], shipped: new Set(), sender: SENDER, fp8: r2.F.fp8 } });
  eq(stale.status, 'fail', '이전 회차 파일로 새 회차를 통과시킬 수 없음');
});
await t('수정본 교체: 수량이 바뀐 같은 이름 파일 → 새 회차에서 수량이 반영되어 통과, 이전 파일은 불일치', async () => {
  const mod = edit(P['가상업체B_코엔에프유한회사_20261207.xlsx'], r => { if (r.src.row === 2) r.qty += 2; }, 'v2');
  const files2 = clean.map(f => (f.name === mod.name ? mod : f));
  const r2 = await round(files2, { decisions: await cleanDecisions(files2) });
  eq(r2.R.status, 'pass'); ok(r2.F.fingerprint !== base.F.fingerprint, '회차 코드');
  const sum = R => R.itemRows.reduce((a, r) => a + r.plan, 0);
  eq(sum(r2.R), sum(base.R) + 2);
  const stale = await verifyBundle({ learn, plan: r2.plan, files: files2, bytes: base.F.bytes, opt: { approvals: APPROVED, invoiceChannels: ['온라인', '위탁사', '공구'], shipped: new Set(), sender: SENDER, fp8: r2.F.fp8 } });
  eq(stale.status, 'fail');
});
await t('이미 출고한 회차는 제외하고 추가분만 새 회차로 처리(전체 재처리 없음)', async () => {
  const shipped = new Set(base.plan.invoice.invoices.flatMap(v => v.rows.map(r => `${r._src.file}|${r._src.sheet ?? ''}|${r._src.row}|${r.상세상품}`)));
  const files2 = [...clean, P['가상업체A_발송장.xlsx']];
  const r2 = await round(files2, { decisions: await cleanDecisions(files2), ctx: { shipped } });
  eq(r2.R.status, 'pass'); ok(r2.plan.invoice.excluded.shipped > 0, '이미 출고 집계'); eq(r2.plan.invoice.count, 1);
  eq(r2.R.counts.shipped, r2.plan.invoice.excluded.shipped);
});

console.log('막아야 하는 경우');
await t('미분류·읽기 실패 파일이 있으면 통과할 수 없음(빠진 파일을 0건으로 처리하지 않음)', async () => {
  const r = await round([...clean, P['가상_알수없는양식.xlsx']], { decisions: dClean });
  eq(r.R.status, 'fail'); eq(chk(r.R, 'files').status, 'fail');
  ok(chk(r.R, 'files').items.some(i => i.level === 'fail' && /가상_알수없는양식/.test(i.msg)), '파일명 표시');
  const bad = { ...P['가상_카페24.csv'], hash: 'broken', kind: 'error', reason: '가상 읽기 오류', rows: [] };
  eq((await round([...clean.slice(1), bad], { decisions: dClean })).R.status, 'fail');
});
await t('미해결 보류가 있으면 확인 필요(미검토 보류), 사유 없는 제외는 실패', async () => {
  const r = await round(clean);
  eq(r.R.status, 'review'); ok(chk(r.R, 'trace').items.some(i => i.level === 'review' && /미해결 보류/.test(i.msg)), '보류 안내');
  const d = await cleanDecisions(clean); const first = Object.keys(d.excludeRow)[0]; d.excludeRow[first] = '   ';
  eq((await round(clean, { decisions: d })).plan.holds.length >= 1, true);
  const d2 = { ...d, excludeRow: { ...d.excludeRow }, skipFile: { [P['가상공구사_코엔에프_20261207.xlsx'].hash]: true } };
  eq((await round(clean, { decisions: d2 })).R.status, 'fail', '사유 없는 파일 제외');
});
await t('입력 영역 초과는 실패(하단 작업 영역 보호)', async () => {
  const small = { ...learn, tabs: { ...learn.tabs, 온라인: { ...learn.tabs.온라인, capacity: 1, extend: { ok: false, blockers: ['병합 셀(가상)'], refs: {} } } } };
  const r = await round(clean, { decisions: dClean, lrn: small });
  eq(r.R.status, 'fail'); ok(chk(r.R, 'trace').items.some(i => /입력 영역 초과/.test(i.msg)), '사유');
});
await t('입력 영역 행 확장 후에도 최종 검증이 확장된 발주통합 파일을 다시 읽어 통과', async () => {
  const cafe = P['가상_카페24.csv'];
  const many = { ...cafe, rows: Array.from({ length: 4 }, (_, i) => cafe.rows.map(r => ({ ...r, orderNo: `${r.orderNo}-E${i}`, itemNo: `${r.itemNo}-E${i}` }))).flat() };
  const files = clean.map(f => (f === cafe ? many : f));
  const r = await round(files, { decisions: await cleanDecisions(files) });
  const need = r.plan.extension?.온라인?.need;
  ok(need > 0, '행 확장 필요: ' + JSON.stringify(r.plan.extension));
  eq(r.F.exportReport.tabs.온라인.extended, need);
  ok(chk(r.R, 'workbook').status !== 'fail', '확장된 발주통합 재읽기: ' + chk(r.R, 'workbook').items.map(i => i.msg).join(' / '));
  ok(chk(r.R, 'trace').status !== 'fail', '원본 행 추적 유지');
});
await t('다품목 주문: 주문 결제액을 상품구매금액 비율로 배분한 판매가는 최종 검증(정산)을 통과', async () => {
  const cafe = P['가상_카페24.csv'];
  const a = cafe.rows.find(r => r.name === '유자차'), b = cafe.rows.find(r => r.name !== '유자차' && r.route === a.route);
  const rows = [{ ...a, orderNo: 'V-M', itemNo: 'V-M-01', pay: 30000, gross: 20000, qty: 1 }, { ...b, orderNo: 'V-M', itemNo: 'V-M-02', pay: 30000, gross: 40000, qty: 1 }];
  const files = clean.map(f => (f === cafe ? { ...cafe, rows } : f));
  const r = await round(files, { decisions: await cleanDecisions(files) });
  ok(chk(r.R, 'settle').status !== 'fail', '정상 배분은 통과: ' + chk(r.R, 'settle').items.map(i => i.msg).join(' / '));
});
await t('행사가 입력은 최종 검증에서 사용자 입력 근거로 별도 표시되고 판매가·정산가 대조는 통과', async () => {
  const cafe = P['가상_카페24.csv'];
  const a = cafe.rows.find(r => r.name === '유자차');
  const files = clean.map(f => (f === cafe ? { ...cafe, rows: [{ ...a, orderNo: 'V-EV', itemNo: 'V-EV-01', pay: 24900, gross: 24900, qty: 1 }] } : f));
  const d = await cleanDecisions(files); d.eventPrice = { [`${a.route}|유자차`]: { unit: 21000, label: '블프' } };
  const r = await round(files, { decisions: d });
  ok(chk(r.R, 'settle').items.some(i => /사용자 입력 행사가 적용 1행/.test(i.msg)), '행사가 표시: ' + chk(r.R, 'settle').items.map(i => i.msg).join(' / '));
  ok(chk(r.R, 'settle').status !== 'fail', '정산 대조 통과');
  const r0 = await round(files, { decisions: await cleanDecisions(files) });
  ok(r.F.fingerprint !== r0.F.fingerprint, '행사가를 바꾸면 회차 코드가 달라짐');
});
await t('정산 기준 승인 전에는 확인 필요(이력 단가·학습 수수료율은 임의로 정답 처리하지 않음)', async () => {
  const plan = buildPlan(learn, clean, { outDate: OUT_DATE, decisions: dClean });
  const F = await runFinal({ learn, plan, files: clean, ctx: { decisions: dClean, outDate: OUT_DATE, invoiceChannels: ['온라인', '위탁사', '공구'], approvals: {}, sender: SENDER } });
  eq(F.result.status, 'review'); eq(chk(F.result, 'settle').status, 'review'); ok(chk(F.result, 'settle').items.some(i => /수수료율/.test(i.msg)), '수수료율 근거 표시');
});
await t('파일 단가가 적용 단가와 다르면 사유와 함께 확인 필요(과거 단가를 정답으로 보지 않음)', async () => {
  const f = P['가상업체A_발주서_261207.xlsx'];
  const mod = edit(f, r => { if (r.priceHint > 0) r.priceHint += 500; }, 'p');
  const files2 = clean.map(x => (x.name === f.name ? mod : x));
  const plan = buildPlan(learn, files2, { outDate: OUT_DATE, decisions: await cleanDecisions(files2) });
  const F = await runFinal({ learn, plan, files: files2, ctx: { decisions: await cleanDecisions(files2), outDate: OUT_DATE, invoiceChannels: ['온라인', '위탁사', '공구'], approvals: { settlement: true }, sender: SENDER } });
  eq(F.result.status, 'review'); ok(F.result.settleDiffs.some(d => /파일 단가 \d+ ≠ 적용 단가/.test(d.reason)), '차이 사유'); ok(F.result.settleDiffs.every(d => d.file && d.row), '파일·행 표시');
});

console.log('송장 묶음 규칙');
const orderOf = f => f.name.includes('업체A_발주서_261207');
await t('채널 간 합포장 금지: 같은 수취 정보의 온라인+위탁사는 합포장을 켜도 별도 송장', async () => {
  const cafe = edit(P['가상_카페24.csv'], r => { if (r.src.row === 2) Object.assign(r, { recipient: '가상동일', phone: '010-1111-2222', addr: '가상시 동일로 1 101동 101호', zip: '04000' }); }, 'c');
  const va = edit(P['가상업체A_발주서_261207.xlsx'], r => { if (r.src.row === 8) Object.assign(r, { recipient: '가상동일', phone: '010-1111-2222', addr: '가상시 동일로 1 101동 101호', zip: '04000', orderNo: 'Z-1' }); }, 'a');
  const files2 = clean.map(f => (f.name === cafe.name ? cafe : f.name === va.name ? va : f));
  const dd = await cleanDecisions(files2);
  const merged = await round(files2, { decisions: dd, ctx: { mergeSamePerson: true } });
  eq(merged.R.status, 'pass'); eq(merged.plan.invoice.crossChannel, 1);
  eq(merged.plan.invoice.invoices.filter(v => v.recipient === '가상동일').length, 2, '채널이 다르면 별도 송장');
});
await t('주문번호가 빈 주문: 합포장을 꺼도 자동으로 한 주문처럼 묶이지 않고 담당자 확인으로 안내', async () => {
  const va = edit(P['가상업체A_발주서_261207.xlsx'], r => { if ([8, 9].includes(r.src.row)) Object.assign(r, { recipient: '가상공란', phone: '010-3333-4444', addr: '가상시 공란로 2 202호', zip: '05000', orderNo: '' }); }, 'b');
  const files2 = clean.map(f => (f.name === va.name ? va : f));
  const dd = await cleanDecisions(files2);
  const off = await round(files2, { decisions: dd });
  eq(off.plan.invoice.invoices.filter(v => v.recipient === '가상공란').length, 2, '주문번호 공란 행은 각각 별도');
  eq(off.R.status, 'review'); ok(chk(off.R, 'groups').items.some(i => /주문번호 없음/.test(i.msg)), '확인 안내');
  const acked = await round(files2, { decisions: dd, ctx: { packAck: Object.fromEntries(off.plan.invoice.confirm.map(v => [v.id, true])) } });
  eq(acked.R.status, 'pass', '담당자가 확인하면 통과');
  const on = await round(files2, { decisions: dd, ctx: { mergeSamePerson: true } });
  eq(on.plan.invoice.invoices.filter(v => v.recipient === '가상공란').length, 1, '합포장을 켜면 같은 채널·수취 정보만 묶임');
  eq(on.plan.invoice.invoices.find(v => v.recipient === '가상공란').rows.length, 2, '두 원주문이 모두 추적됨'); eq(on.R.status, 'pass');
  ok(on.R.crosswalk.filter(x => x.merged).length >= 2, '대조표에 원주문·품목·수량 연결');
});
await t('필수 정보(연락처) 없음·배송 요청 충돌은 묶지 않고 담당자 확인', async () => {
  const same = { recipient: '가상충돌', phone: '010-5555-6666', addr: '가상시 충돌로 3 303호', zip: '06000' };
  const va = edit(P['가상업체A_발주서_261207.xlsx'], r => { if (r.src.row === 8) Object.assign(r, same, { orderNo: 'M-1', memo: '문 앞' }); if (r.src.row === 9) Object.assign(r, same, { orderNo: 'M-2', memo: '경비실' }); if (r.src.row === 10) Object.assign(r, { phone: '' }); }, 'm');
  const files2 = clean.map(f => (f.name === va.name ? va : f));
  const r = await round(files2, { decisions: await cleanDecisions(files2), ctx: { mergeSamePerson: true } });
  eq(r.plan.invoice.invoices.filter(v => v.recipient === '가상충돌').length, 2, '배송 요청이 다르면 묶지 않음');
  eq(r.R.status, 'review'); ok(r.plan.invoice.confirm.length >= 3, `확인 대상 ${r.plan.invoice.confirm.length}`);
  ok(chk(r.R, 'groups').items.some(i => /배송 요청/.test(i.msg)) && chk(r.R, 'groups').items.some(i => /필수 정보 없음/.test(i.msg)), '사유 표시');
});
await t('박스/벌크: 블랙 박스 2 + 벌크 1이 한 주문이면 송장 1장, 품목 수량은 2와 1로 따로 집계', async () => {
  const one = { recipient: '가상한상자', phone: '010-7777-8888', addr: '가상시 상자로 4 404호', zip: '07000', orderNo: 'BX-1' };
  const va = edit(P['가상업체A_발주서_261207.xlsx'], r => { if (r.src.row === 8) Object.assign(r, one, { qty: 2 }); if (r.src.row === 9) Object.assign(r, one, { qty: 1 }); }, 'bx');
  const files2 = clean.map(f => (f.name === va.name ? va : f));
  const r = await round(files2, { decisions: await cleanDecisions(files2) });
  eq(r.R.status, 'pass'); const invs = r.plan.invoice.invoices.filter(v => v.recipient === '가상한상자');
  eq(invs.length, 1); ok(/\[A\]블랙2 벌크-50블랙1/.test(invs[0].product), invs[0].product);
  const b = r.R.itemRows.find(x => x.item === '블랙'), v = r.R.itemRows.find(x => x.item === '벌크-50블랙');
  ok(b.btype >= 2 && v.btype >= 1 && b.packing === b.btype && v.packing === v.btype, JSON.stringify([b, v]));
});
await t('직접배송·타 택배는 B-type에서 빠지고 이유와 함께 별도 집계(행 수 합이 맞음)', async () => {
  const gg = edit(P['가상공구사_코엔에프_20261207.xlsx'], r => { if (r.src.row === 2) r.courier = '직접배송'; }, 'd');
  const files2 = clean.map(f => (f.name === gg.name ? gg : f));
  const r = await round(files2, { decisions: await cleanDecisions(files2) });
  eq(r.R.status, 'pass'); eq(r.plan.invoice.excluded.courier['직접배송'], 1);
  eq(chk(r.R, 'scope').counts.eligibleRows + 1, chk(base.R, 'scope').counts.eligibleRows);
  ok(chk(r.R, 'scope').items.some(i => /직접배송 1행/.test(i.msg)), '이유 표시');
});

console.log('변조·불일치 감지(내보낸 파일을 다시 읽어 판정)');
const verifyWith = (over = {}, plan = base.plan, bytes = base.F.bytes) => verifyBundle({ learn, plan, files: clean, bytes: { ...bytes, ...over },
  opt: { approvals: APPROVED, mergeSamePerson: false, invoiceChannels: ['온라인', '위탁사', '공구'], shipped: new Set(), sender: SENDER, fp8: base.F.fp8 } });
await t('B-type에 송장 한 건이 빠지면 실패(B-type 행 수·포장리스트 송장 수 불일치)', async () => {
  const bytes = await makeInvoiceXlsx(base.plan.invoice.invoices.slice(1), SENDER);
  const R = await verifyWith({ invoice: bytes });
  eq(R.status, 'fail'); eq(chk(R, 'btype').status, 'fail'); eq(chk(R, 'packing').status, 'fail');
  ok(chk(R, 'btype').items.some(i => i.level === 'fail' && i.fix), '수정할 단계 안내');
});
await t('포장리스트 품목 수량이 다르면 실패(상품명 합 ≠ 합계표/발주통합)', async () => {
  const tampered = { ...base.plan.invoice, invoices: base.plan.invoice.invoices.map((v, i) => (i ? v : { ...v, rows: v.rows.map((r, k) => (k ? r : { ...r, 수량: r.수량 + 3 })) })) };
  const R = await verifyWith({ packing: await makePackingXlsx(tampered, { outDate: OUT_DATE, fp8: base.F.fp8 }) });
  eq(R.status, 'fail'); eq(chk(R, 'totals').status, 'fail');
});
await t('포장리스트 총 송장 수 표시가 B-type과 다르면 실패 + 다른 회차 코드면 실패', async () => {
  const fewer = { ...base.plan.invoice, invoices: base.plan.invoice.invoices.slice(0, -1) };
  eq(chk(await verifyWith({ packing: await makePackingXlsx(fewer, { outDate: OUT_DATE, fp8: base.F.fp8 }) }), 'packing').status, 'fail');
  const R = await verifyWith({ packing: await makePackingXlsx(base.plan.invoice, { outDate: OUT_DATE, fp8: 'deadbeef' }) });
  ok(chk(R, 'packing').items.some(i => /회차 코드 불일치/.test(i.msg)), '회차 코드');
});
await t('발주통합 파일의 값이 계획과 다르면 실패(파일·행·탭 행 표시)', async () => {
  const clone = structuredClone(base.plan);
  const row = clone.rows.위탁사[0]; row.수량 += 1;
  const R = await verifyWith({}, clone);
  eq(R.status, 'fail'); const it = chk(R, 'workbook').items.find(i => i.level === 'fail');
  ok(it && it.file && it.row && it.tab === '위탁사' && it.tabRow && it.fix, JSON.stringify(it));
});
await t('송하인 이름 변조·헤더 변조도 실패', async () => {
  const R = await verifyBundle({ learn, plan: base.plan, files: clean, bytes: base.F.bytes, opt: { approvals: APPROVED, invoiceChannels: ['온라인', '위탁사', '공구'], shipped: new Set(), sender: { ...SENDER, name: '다른회사' }, fp8: base.F.fp8 } });
  eq(R.status, 'fail'); ok(chk(R, 'btype').items.some(i => /보내는사람/.test(i.msg)), '송하인');
});
await t('다른 설정(합포장)으로 만든 파일을 다른 계획에 끼워 넣으면 실패(같은 회차 파일만 통과)', async () => {
  const va = edit(P['가상업체A_발주서_261207.xlsx'], r => { if ([8, 9].includes(r.src.row)) Object.assign(r, { recipient: '가상공란', phone: '010-3333-4444', addr: '가상시 공란로 2 202호', zip: '05000', orderNo: '' }); }, 'b2');
  const files2 = clean.map(f => (f.name === va.name ? va : f));
  const dd = await cleanDecisions(files2);
  const off = await round(files2, { decisions: dd }), on = await round(files2, { decisions: dd, ctx: { mergeSamePerson: true } });
  ok(on.plan.invoice.count < off.plan.invoice.count, '합포장 켜짐/꺼짐의 송장 수가 달라야 함');
  const R = await verifyBundle({ learn, plan: on.plan, files: files2, bytes: off.F.bytes, opt: { approvals: APPROVED, mergeSamePerson: true, invoiceChannels: ['온라인', '위탁사', '공구'], shipped: new Set(), sender: SENDER, fp8: on.F.fp8 } });
  eq(R.status, 'fail');
});

console.log('\n화면에서 바로 고치기(엑셀 없이 값 입력)');
await t('수량 0 → 수량 입력으로 변환되고 최종 검증 수량 대조도 통과', async () => {
  const f = edit(P['가상_카페24.csv'], (r) => { if (r.src.row === 2) r.qty = 0; }, 'q');
  const d = { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {}, fix: {} };
  const p0 = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d });
  const h = p0.holds.find(x => x.src.row === 2); ok(h, '수량 0 보류 없음');
  const fk = fixKind(h); eq(fk.type, 'qty');
  ok(!checkFix(fk, 'abc').ok && !checkFix(fk, '0').ok && !checkFix(fk, '1.5').ok, '잘못된 값은 거부');
  const c = checkFix(fk, '3'); ok(c.ok, '3 허용'); setFix(d, h, fk, c.value);
  const E = applyFixes(learn, [f], d);
  ok(f.rows.find(r => r.src.row === 2).qty === 0, '원본 객체는 변경되지 않음');
  const plan = buildPlan(E.learn, E.files, { outDate: OUT_DATE, decisions: d, invoiceChannels: ['온라인', '위탁사', '공구'] });
  ok(!plan.holds.some(x => x.src.row === 2), '보류 해소');
  const rows = plan.rows.온라인.filter(r => r._src.row === 2); ok(rows.length && rows.every(r => r.수량 === 3 * r._mult), '수량 반영');
  const F = await runFinal({ learn: E.learn, plan, files: E.files, ctx: { decisions: d, outDate: OUT_DATE, invoiceChannels: ['온라인', '위탁사', '공구'], mergeSamePerson: false, sender: SENDER, approvals: APPROVED, packAck: {}, shipped: new Set() } });
  eq(chk(F.result, 'items').items.filter(i => i.level === 'fail').length, 0, '품목·수량 대조');
  ok(F.fingerprint !== (await runFinal({ learn, plan: buildPlan(learn, [f], { outDate: OUT_DATE, decisions: { ...d, fix: {} } }), files: [f], ctx: { decisions: { ...d, fix: {} }, outDate: OUT_DATE, sender: SENDER, approvals: APPROVED, invoiceChannels: [], packAck: {}, shipped: new Set() } })).fingerprint, '입력값이 바뀌면 회차 코드도 달라짐');
});
await t('처음 보는 판매처 → 수수료율 입력으로 변환(정산가 = 판매가×(1−수수료율))', async () => {
  const f = edit(P['가상_카페24.csv'], (r) => { if (r.src.row === 2) r.route = '새판매처가상'; }, 'f');
  const d = { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {}, fix: {} };
  const p0 = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d });
  const h = p0.holds.find(x => x.src.row === 2); ok(h && fixKind(h).type === 'fee' && fixKind(h).route === '새판매처가상', '수수료율 보류');
  ok(!checkFix(fixKind(h), '80').ok && !checkFix(fixKind(h), '0').ok, '비정상 수수료율 거부');
  setFix(d, h, fixKind(h), checkFix(fixKind(h), '7').value);
  const E = applyFixes(learn, [f], d);
  ok(!learn.online.fees.has('새판매처가상'), '원본 학습값은 변경되지 않음');
  const plan = buildPlan(E.learn, E.files, { outDate: OUT_DATE, decisions: d, invoiceChannels: ['온라인', '위탁사', '공구'] });
  const r = plan.rows.온라인.find(x => x._src.row === 2); ok(r && r.fee === 0.07, '수수료율 7% 반영');
  const F = await runFinal({ learn: E.learn, plan, files: E.files, ctx: { decisions: d, outDate: OUT_DATE, invoiceChannels: ['온라인', '위탁사', '공구'], mergeSamePerson: false, sender: SENDER, approvals: APPROVED, packAck: {}, shipped: new Set() } });
  eq(chk(F.result, 'settle').items.filter(i => i.level === 'fail').length, 0, '정산 대조');
});

console.log('\n신제품 추가 + 구성 나누기(세트 한 줄 → 3품목)');
await t('구성 문구 해석: 블랙20+헤이즐넛20 + 디카페인20 → 3칸, 이름 초안', () => {
  const c = parseComposition('구성=블랙20+ 헤이즐넛20 + 디카페인20');
  eq(c.map(x => [x.name, x.n]), [['블랙', 20], ['헤이즐넛', 20], ['디카페인', 20]]);
  eq(suggestItem(c[0], { bulk: true }).sans, '벌크-20블랙'); eq(suggestItem(c[1], { bulk: false }).sans, '헤이즐넛20개입');
  eq(parseComposition('유자차').length, 0, '구성이 아니면 빈 배열');
  ok(!checkNewItem({ sans: '', product: 'x', units: 20, bulk: true }).ok && !checkNewItem({ sans: '벌크-20블랙', product: 'x', units: 0, bulk: true }).ok, '잘못된 입력 거부');
  ok(checkNewItem({ sans: '블랙20개입', product: 'x', units: 20 }).item.bulk === false && checkNewItem({ sans: '벌크-20블랙', product: 'x', units: 20 }).item.bulk === true, '박스/벌크는 이름으로 판단');
  ok(!checkNewItem({ sans: '벌크-20블랙', product: 'x', units: 20, bulk: true }, new Set(['벌크-20블랙'])).ok, '중복 거부');
});
await t('신제품 3개를 화면에서 추가해 한 줄을 3줄로 나누면 변환되고 최종 검증(품목·정산)이 통과', async () => {
  const vf = P['가상업체A_발주서_261207.xlsx'];
  const f = edit(vf, r => { if (r.src.row === vf.rows[0].src.row) { r.name = '벌크 60개 아메리카노 블랙 + 헤이즐넛 + 디카페인 가상'; r.option = '구성=블랙20+헤이즐넛20 + 디카페인20'; r.qty = 1; r.priceHint = null; } }, 'n');
  const target = f.rows[0].src.row;
  const d = { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {}, fix: {}, newItems: {}, multi: {} };
  const p0 = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d });
  const h0 = p0.holds.find(x => x.src.row === target); ok(h0, '세트 보류가 생겨야 함');
  for (const [sans, price] of [['벌크-20블랙', 1000], ['벌크-20헤이즐넛', 1100], ['벌크-20디카페인', 1200]]) {
    const c = checkNewItem({ sans, product: sans.replace(/^벌크-\d+/, ''), units: 20, bulk: true, price }, new Set());
    ok(c.ok, c.msg); d.newItems[c.item.key] = c.item;
  }
  d.multi[h0.id] = Object.keys(d.newItems).map(key => ({ key, mult: 1 }));
  const plan = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d, invoiceChannels: ['온라인', '위탁사', '공구'] });
  ok(!plan.holds.some(x => x.src.row === target), '보류 해소');
  const got = ['온라인', '위탁사', '공구'].flatMap(ch => plan.rows[ch]).filter(r => r._src.row === target);
  eq(got.map(r => [r.수량, r.units, r.price]), [[1, 20, 1000], [1, 20, 1100], [1, 20, 1200]]);
  ok(got.every(r => r._notes.some(n => /신규 품목 직접 추가/.test(n)) && r._priceSrc === 'user'), '신규 품목·단가 출처 기록');
  const ctx = { decisions: d, outDate: OUT_DATE, invoiceChannels: ['온라인', '위탁사', '공구'], mergeSamePerson: false, sender: SENDER, approvals: APPROVED, packAck: {}, shipped: new Set() };
  const F = await runFinal({ learn, plan, files: [f], ctx });
  for (const id of ['items', 'settle', 'workbook', 'trace']) eq(chk(F.result, id).items.filter(i => i.level === 'fail').length, 0, id);
  const noApp = await runFinal({ learn, plan, files: [f], ctx: { ...ctx, approvals: { settlement: true, priceDiff: false } } });
  ok(chk(noApp.result, 'settle').items.some(i => i.level === 'review' && /직접 입력한 값/.test(i.msg)), '단가 승인 전에는 확인 필요');
});

console.log('\n2단계 기준 수정(행사 단가·입수·수수료율을 화면에서 고침)');
await t('거래처 품목 단가 수정 → 변환·정산·최종 검증에 같은 값 적용, 원본 학습값은 불변', async () => {
  const f = P['가상업체A_발주서_261207.xlsx'];
  const d0 = { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {}, fix: {}, newItems: {}, multi: {}, dbEdit: { vendor: {}, online: {}, fee: {} } };
  const p0 = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d0 });
  const row = ['온라인', '위탁사', '공구'].flatMap(ch => p0.rows[ch]).find(r => r.채널 !== '온라인' && r._priceSrc === 'db'); ok(row, '단가를 DB에서 가져온 위탁사 행');
  const v = [...learn.vendors.values()].find(x => x.name === row.구매처);
  const key = [...v.entries.keys()].find(k => v.entries.get(k).sans === row.상세상품.replace(/^\[[^\]]+\]/, '')); ok(key, '품목 키');
  ok(!checkDbEdit({ price: '-3' }).ok && !checkDbEdit({ units: '1.5' }).ok && !checkDbEdit({}).ok, '잘못된 값 거부');
  const c = checkDbEdit({ price: '777', product: row.제품명 }); ok(c.ok, c.msg);
  const d = JSON.parse(JSON.stringify(d0)); setDbEdit(d, 'vendor', key, c.patch, v.norm); eq(countDbEdits(d), 1);
  const before = v.entries.get(key).price;
  const E = applyFixes(learn, [f], d);
  eq(learn.vendors.get(v.norm).entries.get(key).price, before, '원본 학습값 불변');
  const plan = buildPlan(E.learn, E.files, { outDate: OUT_DATE, decisions: d, invoiceChannels: ['온라인', '위탁사', '공구'] });
  const got = ['위탁사', '공구'].flatMap(ch => plan.rows[ch]).filter(r => r._src.row === row._src.row && r.상세상품 === row.상세상품);
  ok(got.length && got.every(r => r.price === 777 && r._notes.some(n => /기준 수정\(화면\)/.test(n))), '수정 단가 777 반영 + 비고');
  const F = await runFinal({ learn: E.learn, plan, files: E.files, ctx: { decisions: d, outDate: OUT_DATE, invoiceChannels: ['온라인', '위탁사', '공구'], mergeSamePerson: false, sender: SENDER, approvals: APPROVED, packAck: {}, shipped: new Set() } });
  for (const id of ['items', 'settle', 'workbook']) eq(chk(F.result, id).items.filter(i => i.level === 'fail').length, 0, id);
});
await t('구매처 수수료율 수정 → 온라인 정산가에 반영', async () => {
  const f = P['가상_카페24.csv'];
  const d = { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {}, fix: {}, newItems: {}, multi: {}, dbEdit: { vendor: {}, online: {}, fee: {} } };
  const p0 = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d });
  const r0 = p0.rows.온라인[0]; setFeeEdit(d, r0.구매처, 0.123);
  const E = applyFixes(learn, [f], d);
  const plan = buildPlan(E.learn, E.files, { outDate: OUT_DATE, decisions: d, invoiceChannels: ['온라인', '위탁사', '공구'] });
  ok(plan.rows.온라인.filter(r => r.구매처 === r0.구매처).every(r => r.fee === 0.123), '수수료율 12.3% 반영');
  ok(learn.online.fees.get(r0.구매처) !== 0.123, '원본 학습값 불변');
});

console.log('\n행사·프로모션(기간 + 할인가)');
await t('위탁사 행사: 기간 안이면 행사 단가, 기간 밖이면 원래 단가', async () => {
  const f = P['가상업체A_발주서_261207.xlsx'];
  const d0 = { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {}, fix: {}, newItems: {}, multi: {}, dbEdit: { vendor: {}, online: {}, fee: {} }, promo: [] };
  const p0 = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d0 });
  const row = ['위탁사', '공구'].flatMap(ch => p0.rows[ch]).find(r => r._priceSrc === 'db'); ok(row, '단가 DB 행');
  const v = [...learn.vendors.values()].find(x => x.name === row.구매처);
  const key = [...v.entries.keys()].find(k => v.entries.get(k).sans === row.상세상품.replace(/^\[[^\]]+\]/, ''));
  ok(!checkPromo({ scope: 'vendor', owner: v.norm, key, from: '2026-12-10', to: '2026-12-01', price: 500 }).ok, '종료일<시작일 거부');
  ok(!checkPromo({ scope: 'vendor', owner: v.norm, key, from: '2026-12-01', to: '2026-12-31', price: 0 }).ok, '0원 거부');
  const d = d0; const c = checkPromo({ scope: 'vendor', owner: v.norm, key, from: '1900-01-01', to: '2999-12-31', price: 555, label: '블프' }); ok(c.ok, c.msg);
  addPromo(d, c.promo); ok(promoActive(d.promo[0], OUT_DATE), '기간 안');
  const E = applyFixes(learn, [f], d, OUT_DATE);
  const plan = buildPlan(E.learn, E.files, { outDate: OUT_DATE, decisions: d, invoiceChannels: ['온라인', '위탁사', '공구'] });
  const got = ['위탁사', '공구'].flatMap(ch => plan.rows[ch]).filter(r => r._src.row === row._src.row && r.상세상품 === row.상세상품);
  ok(got.length && got.every(r => r.price === 555 && r._notes.some(n => /행사가 적용\(블프\)/.test(n))), '행사 단가 555 + 비고');
  d.promo[0].from = d.promo[0].to = '2000-01-01';
  const E2 = applyFixes(learn, [f], d, OUT_DATE);
  eq(E2.learn.vendors.get(v.norm).entries.get(key).price, learn.vendors.get(v.norm).entries.get(key).price, '기간 밖이면 원래 단가');
});

console.log('\n수량 배수 규칙(거래처 품명 → 주문수량 × N)');
await t('규칙에 맞는 품명만 주문수량×2 로 변환, 수량(알)·검증 일관, 다른 품명은 그대로', async () => {
  const f = P['가상업체B_코엔에프유한회사_20261207.xlsx'];
  const d = await cleanDecisions([f]);
  const base = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d });
  const rows0 = ['위탁사', '공구'].flatMap(ch => base.rows[ch]).filter(r => r._src.file === f.name); ok(rows0.length >= 2, '변환 행');
  const target = f.rows.find(r => r.name && r.qty > 0); const vname = rows0[0].구매처;
  const saved = SETTINGS.qtyRules; SETTINGS.qtyRules = [{ vendor: vname.slice(0, 3), name: target.name, mult: 2, why: '2병 기본 구성' }];
  try {
    const plan = buildPlan(learn, [f], { outDate: OUT_DATE, decisions: d, invoiceChannels: ['온라인', '위탁사', '공구'] });
    const rows = ['위탁사', '공구'].flatMap(ch => plan.rows[ch]).filter(r => r._src.file === f.name);
    for (const r of rows) {
      const src = f.rows.find(x => x.src.row === r._src.row), hit = squash(src.name).includes(squash(target.name));
      eq(r.수량, src.qty * (hit ? 2 : 1), `원본 ${src.qty}`);
      if (hit) ok(r._notes.some(n => /수량 ×2\(2병 기본 구성\)/.test(n)), '비고');
    }
    const F = await runFinal({ learn, plan, files: [f], ctx: { decisions: d, outDate: OUT_DATE, invoiceChannels: ['온라인', '위탁사', '공구'], mergeSamePerson: false, sender: SENDER, approvals: APPROVED, packAck: {}, shipped: new Set() } });
    for (const id of ['items', 'settle', 'workbook']) eq(chk(F.result, id).items.filter(i => i.level === 'fail').length, 0, id);
  } finally { SETTINGS.qtyRules = saved; }
});

console.log(`\n결과: ${pass} 통과 / ${fail} 실패`);
process.exit(fail ? 1 : 0);
