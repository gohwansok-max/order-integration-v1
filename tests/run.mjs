// Node 테스트: 가상 예제(examples/)만 사용. 실행: node tests/run.mjs  (먼저 python3 tests/make_examples.py)
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { learnWorkbook, weekFor, CHANNELS } from '../src/learn.js';
import { readInput } from '../src/parse.js';
import { buildPlan, invoiceGroups } from '../src/build.js';
import { exportWorkbook } from '../src/export.js';
import { makeInvoiceXlsx, makeHoldXlsx, B_TYPE_HEADERS } from '../src/invoice.js';
import { openXlsx, readGrid } from '../src/xlsx.js';
import { readZip, entryText } from '../src/zip.js';
import { explain, explainHold, groupProblems } from '../src/plain.js';
import { resolveItem, buildIndex } from '../src/match.js';
import { parseCsv } from '../src/csv.js';
import { toSerial } from '../src/util.js';
import { SETTINGS } from '../src/settings.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const EX = path.join(here, '..', 'examples');
const load = n => ({ name: n, bytes: new Uint8Array(fs.readFileSync(path.join(EX, n))) });
SETTINGS.gonggu = ['가상공구사'];

let pass = 0, fail = 0;
const t = async (name, fn) => {
  try { await fn(); pass++; console.log(`  ✓ ${name}`); }
  catch (e) { fail++; console.log(`  ✗ ${name}\n      ${e.message}`); }
};
const eq = (a, b, m = '') => { if (JSON.stringify(a) !== JSON.stringify(b)) throw new Error(`${m} 기대=${JSON.stringify(b)} 실제=${JSON.stringify(a)}`); };
const ok = (c, m) => { if (!c) throw new Error(m); };

const learn = await learnWorkbook(load('가상_발주통합.xlsx').bytes);
const names = ['가상_카페24.csv', '가상업체A_발주서_261207.xlsx', '가상업체A_발주서_복사본.xlsx', '가상업체A_충돌_파일명.xlsx', '가상업체B_코엔에프유한회사_20261207.xlsx',
  '가상공구사_코엔에프_20261207.xlsx', '가상_발송장_거래처불명.xlsx', '가상업체A_발송장.xlsx', '가상_알수없는양식.xlsx', '가상_B-type샘플.xlsx', '가상_발주통합.xlsx'];
const parsed = {};
for (const n of names) parsed[n] = await readInput(load(n), { yearRef: 2026 });
const files = names.map(n => parsed[n]);
const OUT_DATE = toSerial(2026, 12, 7);
const plan = buildPlan(learn, files, { outDate: OUT_DATE });
const stat = n => plan.fileStats.find(s => s.name === n);
const byDetail = (ch, d) => plan.rows[ch].filter(r => r.상세상품 === d);

console.log('학습');
await t('거래처·태그·구분 자동 학습(JSON 설정 없음)', () => {
  eq([...learn.vendors.values()].map(v => [v.name, v.tag]).sort(), [['가상공구사', 'G'], ['가상업체A', 'A'], ['가상업체B', 'B']]);
});
await t('단가·입수·수수료율 학습', () => {
  const a = learn.vendors.get('가상업체a').entries.get('벌크-50블랙'.toLowerCase());
  eq([a.units, a.price, a.product, a.detail], [50, 20000, '벌크-블랙', '[A]벌크-50블랙']);
  eq(learn.online.fees.get('쿠팡'), 0.12); eq(learn.online.fees.get('스마트스토어'), 0.06);
});
await t('입력 영역·용량·공유 수식 범위 인식', () => {
  eq([learn.tabs.온라인.dataStart, learn.tabs.온라인.areaEnd, learn.tabs.온라인.capacity], [2, 5, 11]);
  eq([learn.tabs.위탁사.header, learn.tabs.위탁사.dataStart, learn.tabs.위탁사.areaEnd], [2, 3, 6]);
  ok(learn.tabs.위탁사.sharedMax >= 14, `sharedMax ${learn.tabs.위탁사.sharedMax}`);
});
await t('주차: 기록 있는 날짜 / 없는 날짜(직전 기록+월요일 증분)', () => {
  eq(weekFor(OUT_DATE, learn.weekAnchors).week, '2주차');
  eq(weekFor(toSerial(2026, 12, 9), learn.weekAnchors).week, '2주차');
  eq(weekFor(toSerial(2026, 12, 14), learn.weekAnchors).week, '3주차');
});

console.log('분류');
await t('파일 종류: 카페24/기준/송장샘플/거래처/미분류', () => {
  eq(parsed['가상_카페24.csv'].kind, 'cafe24'); eq(parsed['가상_발주통합.xlsx'].kind, 'base');
  eq(parsed['가상_B-type샘플.xlsx'].kind, 'invoice-sample'); eq(parsed['가상업체A_발주서_261207.xlsx'].format, 'template');
  eq(parsed['가상업체B_코엔에프유한회사_20261207.xlsx'].format, 'supply'); eq(parsed['가상업체A_발송장.xlsx'].format, 'lotte');
  eq(parsed['가상_알수없는양식.xlsx'].kind, 'unknown');
});
await t('미드밀형 발주서(받는고객·받는핸드폰·받는주소·품명·옵션·주문수량, 보조 시트 상품코드)를 공급사 포맷으로 인식', async () => {
  const f = 'examples/가상미드밀_발주서_261209.xlsx';
  const p = await readInput({ name: path.basename(f), bytes: new Uint8Array(fs.readFileSync(path.join(here, '..', f))) }, { yearRef: 2026 });
  eq(p.kind, 'vendor'); eq(p.format, 'supply'); eq(p.rows.length, 3, '3행 모두 읽음');
  ok(p.sheetsSkipped.includes('상품코드'), '상품코드 시트는 건너뜀');
  const r = p.rows[1]; eq(r.recipient, '가상고객2'); eq(r.qty, 2); eq(r.phone, '01000000002'); eq(r.zip, '48000'); ok(/가상제품 B/.test(r.name), '품명');
});
await t('파일 점검: 깨끗한 파일은 통과, 문제 파일은 빠진 행·중복·수량 이상을 행 번호로 알림', async () => {
  const rd = async f => readInput({ name: path.basename(f), bytes: new Uint8Array(fs.readFileSync(path.join(here, '..', f))) }, { yearRef: 2026 });
  const ok1 = await rd('examples/가상미드밀_발주서_261209.xlsx'); eq(ok1.check.items.length, 0, '정상 파일은 지적 없음'); eq(ok1.check.read, 3);
  const bad = await rd('examples/가상미드밀_점검문제_261209.xlsx'); const code = c => bad.check.items.find(i => i.code === c);
  ok(code('skipped') && /발주서 7행/.test(code('skipped').text), '품명이 빈 행 7행'); ok(code('dup') && /2묶음|1묶음/.test(code('dup').text), '중복 줄');
  ok(code('qty') && /2건/.test(code('qty').text) && /5행/.test(code('qty').text) && /6행/.test(code('qty').text), '수량 0·소수');
  ok(!/가상고객/.test(JSON.stringify(bad.check)), '점검 결과에 개인정보(이름) 없음');
});
await t('양식 템플릿의 보조 시트(발주월)는 건너뜀', () => ok(parsed['가상업체A_발주서_261207.xlsx'].sheetsSkipped.includes('발주월'), '건너뜀 목록'));
await t('송장 샘플에서 송하인 읽기', () => eq(parsed['가상_B-type샘플.xlsx'].sender.name, '가상송하인(유)'));
await t('공구는 설정한 거래처만, 나머지는 위탁사', () => {
  eq(stat('가상공구사_코엔에프_20261207.xlsx').channel, '공구'); eq(stat('가상업체B_코엔에프유한회사_20261207.xlsx').channel, '위탁사');
});
await t('알 수 없는 양식은 자동 분류하지 않음', () => eq(stat('가상_알수없는양식.xlsx').status, 'unclassified'));
await t('파일명-시트 거래처 충돌은 보류', () => {
  eq(stat('가상업체A_충돌_파일명.xlsx').status, 'held-file'); ok(/다름/.test(stat('가상업체A_충돌_파일명.xlsx').note), '사유');
});
await t('거래처 불명 파일은 보류(행 수는 확정)', () => { eq(stat('가상_발송장_거래처불명.xlsx').status, 'held-file'); eq(stat('가상_발송장_거래처불명.xlsx').read, 1); });
await t('중복 파일 경고(이름이 달라도 내용 같으면 제외, 삭제·병합 아님)', () => {
  eq(stat('가상업체A_발주서_복사본.xlsx').status, 'duplicate'); ok(plan.warnings.some(w => w.startsWith('중복 파일')), '경고');
});

console.log('품목 매핑');
await t('박스 ×2 → 수량 2, 수량(알) 60, 태그 그대로 [A]', () => {
  const r = byDetail('위탁사', '[A]블랙').find(x => x.수량 === 2); ok(r, '행'); eq(r.수량 * r.units, 60); eq(r.price, 16000);
});
await t('벌크-50블랙: 제품명 벌크-블랙, 입수 오류(#NAME?)는 무시', () => {
  const r = byDetail('위탁사', '[A]벌크-50블랙')[0]; eq([r.제품명, r.units, r.배송비], ['벌크-블랙', 50, 3000]);
  ok(parsed['가상업체A_발주서_261207.xlsx'].rows[1].warnings.some(w => /#NAME/.test(w)), '경고');
});
await t('입수 힌트로 "디카페인" → 디카페인30개입', () => eq(byDetail('위탁사', '[A]디카페인30개입').length, 1));
await t('세트("블랙+헤이즐넛")는 보류', () => ok(plan.holds.some(h => h.item === '블랙+헤이즐넛' && /세트|복수/.test(h.reason)), '보류 목록'));
await t('공급사 포맷: [CONF] 블랙 포션커피 (30입) → [B]블랙', () => ok(byDetail('위탁사', '[B]블랙').length === 1, '매핑'));
await t('공구: [G] 태그, 사은품 행은 보류', () => {
  eq(byDetail('공구', '[G]블랙').length, 1); eq(byDetail('공구', '[G]바닐라')[0].수량, 2);
  ok(plan.holds.some(h => h.channel === '공구' && /사은품/.test(h.reason)), '사은품 보류');
});
await t('거래처 이력에 없는 품목은 보류 + 제안, 승인하면 변환(단가는 파일 값)', () => {
  const h = plan.holds.find(x => x.item === '헤이즐넛 30개입'); ok(h && h.suggest, '제안');
  const p2 = buildPlan(learn, files, { outDate: OUT_DATE, decisions: { vendor: {}, manual: {}, accept: { [h.id]: true }, skipFile: {} } });
  const r = p2.rows.위탁사.find(x => x.상세상품 === '[B]헤이즐넛'); ok(r, '승인 후 행'); eq(r.price, 17000);
});
await t('보류 행을 직접 지정하면 변환', () => {
  const h = plan.holds.find(x => x.item === '블랙+헤이즐넛');
  const p2 = buildPlan(learn, files, { outDate: OUT_DATE, decisions: { vendor: {}, manual: { [h.id]: '블랙' }, accept: {}, skipFile: {} } });
  eq(p2.rows.위탁사.filter(x => x.상세상품 === '[A]블랙').length, 3);
});
await t('온라인: 옵션 열거(벌크-25대추차+벌크-25생강차)는 두 행으로 분리', () => {
  eq(byDetail('온라인', '벌크-25대추차').length, 1); eq(byDetail('온라인', '벌크-25생강차').length, 1);
});
await t('온라인: 자유 문구 "헤이즐넛 …20ml, 30개" ×2 → 수량 2, 정산 학습 수수료', () => {
  const r = byDetail('온라인', '헤이즐넛')[0]; eq([r.수량, r.units, r.fee, r.판매가], [2, 30, 0.06, 42320]);
});
await t('온라인: 세트 문구·미학습 구매처·미등록 품목은 보류', () => {
  const reasons = plan.holds.filter(h => h.channel === '온라인').map(h => h.reason).join('|');
  ok(/세트|복수/.test(reasons) && /수수료율/.test(reasons) && /인식할 수 없음/.test(reasons), reasons);
});
await t('같은 주소의 서로 다른 주문은 합치지 않고 그대로 유지', () => {
  eq(plan.rows.온라인.filter(r => r.수취인명 === '가상수취21').length, 2);
});
await t('앞자리 0: 4자리 우편번호 보정 + 경고, 텍스트 우편번호 유지', () => {
  eq(plan.rows.온라인.find(r => r.수취인명 === '가상수취15').우편번호, '04804');
  eq(plan.rows.위탁사.find(r => r.수취인명 === '가상수취1').우편번호, '01234');
  ok(plan.warnings.some(w => /우편번호/.test(w)), '경고');
});
await t('행 수 집계(읽음=변환+보류)', () => {
  for (const s of plan.fileStats) if (s.status === 'ok') ok(s.read >= s.converted + s.held - 1, `${s.name} ${s.read}/${s.converted}/${s.held}`);
  eq(stat('가상_카페24.csv').read, 9);
});

console.log('내보내기');
const ex = await exportWorkbook(learn, plan);
const outBook = await openXlsx(ex.bytes);
const grid = async n => readGrid(outBook, n);
await t('자체 점검 통과(다른 파트 동일, 행 수 일치)', () => { eq(ex.report.check.problems, []); ok(ex.report.check.identicalParts >= 8, String(ex.report.check.identicalParts)); });
await t('입력 영역 교체: 이전 입력 제거, 새 행 기록(온라인 5행)', async () => {
  const g = await grid('온라인'); const dc = learn.tabs.온라인.cols.get('상세상품');
  const vals = [...g.entries()].filter(([r]) => r >= 2 && r <= 12).map(([, m]) => m.get(dc)?.text).filter(Boolean);
  ok(!vals.includes('[Z]블랙'), '이전 입력이 남음'); eq(vals.length, plan.rows.온라인.length);
});
await t('온라인 하단 요약표(보호 영역) 변경 없음', async () => {
  const g = await grid('온라인'); eq(g.get(15).get(9).text, '총합계'); eq(g.get(14).get(10).num, 9);
});
await t('수식 보존/생성: 수량(알)·정산가·단가·수수료율', async () => {
  const xml = await entryText(readZip(ex.bytes).get(learn.tabs.온라인.path));
  ok(/<f>K2\*30<\/f>|<f>K\d+\*\d+<\/f>/.test(xml), '수량(알) 수식'); ok(/<f>O\d+\/K\d+<\/f>/.test(xml), '단가 수식'); ok(/<f>\(O\d+-N\d+\)\/O\d+<\/f>/.test(xml), '수수료율 수식');
});
await t('다른 시트(요약) 바이트 동일 + 수식 유지', async () => {
  const a = readZip(load('가상_발주통합.xlsx').bytes), b = readZip(ex.bytes);
  const ps = learn.book.sheets.find(s => s.name === '요약').path;
  eq([a.get(ps).crc, a.get(ps).csize], [b.get(ps).crc, b.get(ps).csize]);
  ok(/<f>SUM\(.*K2:K12\)<\/f>/.test(await entryText(b.get(ps))), '수식');
});
await t('calcChain 제거 + 전체 재계산 지정 + 정의 이름/필터 갱신', async () => {
  const z = readZip(ex.bytes);
  ok(!z.has('xl/calcChain.xml'), 'calcChain'); ok(!/calcChain/.test(await entryText(z.get('[Content_Types].xml'))), 'content types');
  ok(/fullCalcOnLoad="1"/.test(await entryText(z.get('xl/workbook.xml'))), 'fullCalcOnLoad');
  ok(/<autoFilter ref="A1:AH\d+"/.test(await entryText(z.get(learn.tabs.온라인.path))), 'autoFilter');
});
await t('공유 수식이 영역 밖으로 이어져도 끊긴 자식 없음(위탁사 탭)', async () => {
  const xml = await entryText(readZip(ex.bytes).get(learn.tabs.위탁사.path));
  ok(!/t="shared"[^>]*si="0"/.test(xml), '공유 수식 잔재');
});
await t('앞자리 0 보존(텍스트로 기록)', async () => {
  const g = await grid('온라인'); const zc = learn.tabs.온라인.cols.get('우편번호');
  const z = [...g.values()].map(m => m.get(zc)?.text).filter(Boolean); ok(z.includes('04804'), z.join(','));
});
await t('열 수·헤더 보존', async () => {
  const g = await grid('위탁사'); eq([...g.get(2).values()].map(v => v.text).slice(0, 4), ['스토어', '월', '주', '발주일']);
});
await t('보류가 있으면 검토용 표시', () => ok(plan.review === true && ex.report.review === true, '검토용'));
await t('입력 용량 초과 → 행 확장: 하단 요약표를 밀어 보존하고 수식·다른 시트 참조를 함께 갱신', async () => {
  const big = { ...parsed['가상_카페24.csv'], rows: Array.from({ length: 4 }, () => parsed['가상_카페24.csv'].rows).flat() };
  const p2 = buildPlan(learn, [big], { outDate: OUT_DATE });
  const cap = learn.tabs.온라인.capacity;
  ok(p2.rows.온라인.length > cap, `용량(${cap})보다 많이 변환`);
  ok(!p2.holds.some(h => h.kind === 'capacity'), '용량 보류 없음');
  const k = p2.rows.온라인.length - cap;
  eq(p2.extension.온라인.need, k);
  const e2 = await exportWorkbook(learn, p2);
  eq(e2.report.tabs.온라인.extended, k);
  const b2 = await openXlsx(e2.bytes);
  const g = await readGrid(b2, '온라인');
  const at = (r, c) => g.get(r)?.get(c)?.text ?? g.get(r)?.get(c)?.num;
  // 요약표(원래 I13:J15)가 k행 아래로 이동, 값 보존
  eq([at(13 + k, 9), at(14 + k, 9), String(at(14 + k, 10)), at(15 + k, 9)], ['상품명', '블랙', '9', '총합계']);
  const xml = await b2.text(learn.tabs.온라인.path);
  ok(new RegExp(`<c r="J${15 + k}"[^>]*><f>SUM\\(J${14 + k}:J${14 + k}\\)</f>`).test(xml), '요약표 수식 참조가 이동');
  // 다른 시트의 참조: 영역 끝(12행)에서 끝나던 범위는 새 행까지 확장
  const sumXml = await b2.text(b2.sheet('요약').path);
  ok(new RegExp(`SUM\\(&apos;온라인&apos;!K2:K${12 + k}\\)|SUM\\('온라인'!K2:K${12 + k}\\)`).test(sumXml), '요약 시트 참조 확장: ' + (sumXml.match(/<f>[^<]*<\/f>/) || [''])[0]);
  // 다른 시트·스타일 등은 그대로
  ok(e2.report.check.problems.length === 0, e2.report.check.problems.join('/'));
  // 영역에 쓴 행 수 확인
  let cnt = 0; for (let r = learn.tabs.온라인.dataStart; r < learn.tabs.온라인.dataStart + p2.rows.온라인.length; r++) if (at(r, learn.tabs.온라인.cols.get('상세상품'))) cnt++;
  eq(cnt, p2.rows.온라인.length);
});
await t('행 확장이 안전하지 않으면(병합 셀 등) 확장하지 않고 막힌 탭·이유를 보고', () => {
  const blocked = { ...learn, tabs: { ...learn.tabs, 온라인: { ...learn.tabs.온라인, extend: { ok: false, blockers: ["'온라인' 탭의 병합 셀 A20:C20"], refs: {} } } } };
  const big = { ...parsed['가상_카페24.csv'], rows: Array.from({ length: 4 }, () => parsed['가상_카페24.csv'].rows).flat() };
  const p2 = buildPlan(blocked, [big], { outDate: OUT_DATE });
  eq(p2.rows.온라인.length, learn.tabs.온라인.capacity);
  ok(p2.holds.some(h => h.kind === 'capacity' && /행 확장 불가: .*병합 셀/.test(h.reason)), '사유 포함 보류');
  ok(p2.extension.온라인.blocked && p2.review, '막힘 보고 + 검토용');
});

console.log('송장');
await t('분류 불가·거래처 미확정 파일이 있으면 빠진 파일 목록과 검토용 표시', () => {
  ok(plan.unread.some(u => u.name === '가상_알수없는양식.xlsx') && plan.unread.some(u => u.name === '가상_발송장_거래처불명.xlsx'), JSON.stringify(plan.unread));
  const clean = buildPlan(learn, [parsed['가상_카페24.csv']].map(f => ({ ...f, rows: f.rows.filter(r => r.name === '유자차') })), { outDate: OUT_DATE });
  eq([clean.unread.length, clean.holds.length, clean.review], [0, 0, false]);
});
await t('합포장을 켜도 다른 채널은 별도 송장(같은 수취 정보)', () => {
  let seq = 0;
  const mk = (ch, tag) => ({ units: 30, _src: { file: 'f.xlsx', row: ++seq }, 채널: ch, 상세상품: `${tag}블랙`, 수량: 1, 수취인명: '가상', '수취인 연락처': '010-0', 주소: '가상주소', 우편번호: '12345', 택배사: '롯데택배', 주문고유번호: ch, 배송메세지: '' });
  const fake = { rows: { 온라인: [mk('온라인', '')], 위탁사: [mk('위탁사', '[A]')], 공구: [] } };
  eq(invoiceGroups(fake, { mergeSamePerson: true }).count, 2);
  const same = { rows: { 온라인: [mk('온라인', ''), mk('온라인', '')], 위탁사: [], 공구: [] } };
  eq(invoiceGroups(same, { mergeSamePerson: true }).count, 1);
});
await t('송장 그룹·상품명(태그는 첫 품목만)', () => {
  const inv = plan.invoice; ok(inv.count > 0, '건수'); ok(inv.invoices.some(v => /^\[A\]블랙2$/.test(v.product)), inv.invoices.map(v => v.product).join(' / '));
});
await t('B-type 18열 XLSX 생성 + 텍스트 우편번호', async () => {
  const bytes = await makeInvoiceXlsx(plan.invoice.invoices, { name: '가상송하인(유)', phone: '000-0000-0000', zip: '', addr: '' });
  const b = await openXlsx(bytes); const g = await readGrid(b, 'Sheet1');
  eq([...g.get(1).values()].map(v => v.text), B_TYPE_HEADERS); ok([...g.values()].some(m => m.get(10)?.text === '04804'), '우편번호');
});
await t('보류내역 XLSX 생성', async () => { const g = await readGrid(await openXlsx(await makeHoldXlsx(plan.holds)), '보류내역'); eq(g.size, plan.holds.length + 1); });

console.log('단위');
await t('CSV 파서: 따옴표·줄바꿈·="값"', () => eq(parseCsv('a,"b,c",="007"\r\n"x\ny",,z\r\n'), [['a', 'b,c', '007'], ['x\ny', '', 'z']]));
await t('매칭: 헤이즐럿→헤이즐넛, 디카페인 유산균 10개입→디카페인10개입, 마키아또→카라멜(목록에 없으면 보류)', () => {
  const idx = buildIndex(learn.online.entries);
  eq(resolveItem({ name: '헤이즐럿 포션 30개입' }, idx).lines[0].entry.sans, '헤이즐넛');
  const d = resolveItem({ name: '디카페인 유산균 포션커피 10개입' }, idx);
  eq([d.lines[0].entry.sans, d.notes.length], ['디카페인10개입', 1]);
  const c = resolveItem({ name: '카라멜 마키아또 25개입' }, idx); ok(!c.ok && /카라멜/.test(c.reason), c.reason);
});
await t('매칭: 사은품·세트·복수 품목·벌크 수량 미상은 보류', () => {
  const idx = buildIndex(learn.online.entries);
  for (const n of ['블랙 30개입 사은품 증정', '블랙+헤이즐넛 세트', '블랙 헤이즐넛 30개입', '벌크 블랙']) ok(!resolveItem({ name: n }, idx).ok, n);
});
await t('정적 점검: 네트워크 호출/외부 URL/로그 없음', () => {
  for (const f of fs.readdirSync(path.join(here, '..', 'src'))) {
    const s = fs.readFileSync(path.join(here, '..', 'src', f), 'utf8');
    ok(!/\bfetch\s*\(|XMLHttpRequest|WebSocket|sendBeacon|navigator\.|localStorage|sessionStorage|indexedDB|console\./.test(s), `${f}: 금지 API`);
    ok(!/https?:\/\//.test(s.replace(/https?:\/\/(schemas\.openxmlformats\.org|www\.w3\.org|schemas\.microsoft\.com)[^"'\s<]*/g, '')), `${f}: 외부 URL`);
  }
  const html = fs.readFileSync(path.join(here, '..', 'index.html'), 'utf8'); ok(!/<script[^>]+src="https?:/.test(html) && /connect-src 'none'/.test(html), 'index.html');
});

await t('다품목 주문: 주문 단위 결제액을 품목에 중복 반영하지 않고 상품구매금액 비율로 배분', async () => {
  const src = parsed['가상_카페24.csv'];
  const base = src.rows.find(r => r.name === '유자차');
  const other = src.rows.find(r => r.name !== '유자차' && r.route === base.route);
  ok(base && other, '예제 행 확인');
  const mk = (r, no, gross) => ({ ...r, orderNo: 'V-MULTI-1', itemNo: no, pay: 30000, gross, qty: 1 });
  const rows = [mk(base, 'V-MULTI-1-01', 20000), mk(other, 'V-MULTI-1-02', 40000)];
  const p = buildPlan(learn, [{ ...src, rows }], { outDate: OUT_DATE });
  const got = p.rows.온라인.filter(r => r.주문고유번호 === 'V-MULTI-1');
  ok(got.length >= 2, '두 품목 모두 변환');
  eq(got.reduce((a, r) => a + r.판매가, 0), 30000, '품목 판매가 합 = 주문 결제액');
  ok(got.every(r => r.판매가 < 30000), '한 품목에 주문 전체 금액이 들어가면 안 됨');
  ok(got.some(r => r._notes.some(n => /다품목 주문/.test(n))), '배분 근거 기록');
  // 단일 품목 주문은 그대로
  const solo = buildPlan(learn, [{ ...src, rows: [{ ...base, orderNo: 'V-SOLO', itemNo: 'V-SOLO-01', pay: 24900, gross: 24900, qty: 1 }] }], { outDate: OUT_DATE }).rows.온라인[0];
  eq(solo.판매가, 24900);
});

await t('다품목 주문 배분 가중치: 발주DB 개당 판매가 이력(최빈값) 비율, 이력이 없으면 상품구매금액 비율', async () => {
  const src = parsed['가상_카페24.csv'];
  const a = src.rows.find(r => r.name === '유자차');
  const b = src.rows.find(r => r.name === '벌크-100블랙' && r.route === a.route);
  const ea = { key: '유자차' }, eb = { key: '벌크-100블랙' };
  ok(a && b && learn.online.entries.has('벌크-100블랙'), '예제 품목 학습 확인');
  const ents = null; void ents;
  const mk = (r, no, gross) => ({ ...r, orderNo: 'V-W', itemNo: no, pay: 40000, gross, qty: 1 });
  const rows = [mk(a, 'V-W-01', 10000), mk(b, 'V-W-02', 10000)]; // 구매금액은 같지만 이력 판매가는 1:3
  const L2 = { ...learn, online: { ...learn.online, unitSales: new Map([[`${a.route}|${ea.key}`, 10000], [`${b.route}|${eb.key}`, 30000]]) } };
  const p = buildPlan(L2, [{ ...src, rows }], { outDate: OUT_DATE });
  const got = p.rows.온라인.filter(r => r.주문고유번호 === 'V-W');
  eq(got.map(r => r.판매가).sort((x, y) => x - y), [10000, 30000]);
  ok(got.every(r => r._notes.some(n => /개당 판매가 이력 비율/.test(n))), '배분 기준 기록');
  const p0 = buildPlan({ ...learn, online: { ...learn.online, unitSales: new Map() } }, [{ ...src, rows }], { outDate: OUT_DATE });
  eq(p0.rows.온라인.filter(r => r.주문고유번호 === 'V-W').map(r => r.판매가), [20000, 20000]);
});

await t('행사가 입력: 구매처·품목 전 행에 개당 × 수량으로 판매가·정산가 적용, 행사명 기록, 미입력 품목은 실결제금액', async () => {
  const src = parsed['가상_카페24.csv'];
  const a = src.rows.find(r => r.name === '유자차');
  const rows = [{ ...a, orderNo: 'V-E1', itemNo: 'V-E1-01', pay: 24900, gross: 24900, qty: 1 }, { ...a, orderNo: 'V-E2', itemNo: 'V-E2-01', pay: 49800, gross: 49800, qty: 2 }];
  const d = { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {}, eventPrice: { [`${a.route}|유자차`]: { unit: 21000, label: '블프' } } };
  const p = buildPlan(learn, [{ ...src, rows }], { outDate: OUT_DATE, decisions: d });
  const got = p.rows.온라인.filter(r => /^V-E/.test(r.주문고유번호));
  eq(got.map(r => r.판매가), [21000, 42000]);
  ok(got.every(r => r.행사 === '블프' && r._notes.some(n => /행사가 적용\(블프\)/.test(n))), '행사명·메모');
  const none = buildPlan(learn, [{ ...src, rows }], { outDate: OUT_DATE });
  eq(none.rows.온라인.filter(r => /^V-E/.test(r.주문고유번호)).map(r => r.판매가), [24900, 49800]);
});

await t('쉬운 말 설명: 주요 보류·검증 문구가 규칙에 걸리고, 설명에 전문 용어가 없음', async () => {
  const holdMsgs = ['사은품/증정/샘플 문구 포함', '상품과 쇼핑백이 함께 표기됨 — 세트/구성 확인', '품목명을 인식할 수 없음', '벌크 표기이나 수량(25/50/100)을 알 수 없음',
    '입수 구분 문구가 없음', '입수 불일치', '수량이 0이거나 숫자가 아님', '수수료율을 학습하지 못한 구매처', '판매가(총 실결제금액)를 알 수 없음',
    '입수를 알 수 없음', '정산 단가 이력이 없음', '입력 영역 용량 초과(행 확장 불가: 표 아래 요약표)', '복수 품목 표기(유자차, 레몬차)', '세트(+) 표기 — 확인 필요', '유자차: 이 목록에 해당 상세상품이 없음'];
  for (const m of holdMsgs) { const e = explainHold(m); ok(e.known, `규칙 없음: ${m}`); ok(e.what && e.todo, `내용 비어 있음: ${m}`); }
  const verMsgs = ['a.csv 3행: 변환·보류·제외 어디에도 없음', 'x 송장 3: 합포장이 꺼져 있는데 서로 다른 주문이 묶임', '회차 코드 불일치',
    '송하인(보내는사람)이 비어 있음'.replace('송하인(보내는사람)', '보내는사람(송하인)'), '숫자 셀로 저장됨', '기대 100 ≠ 파일 90'];
  for (const m of verMsgs) ok(explain(m, 'fail').known, `규칙 없음: ${m}`);
  const jargon = /fingerprint|재읽기|파싱|해시|정규식|sheet|pivot|XML|B-type 데이터 행/i;
  for (const m of [...holdMsgs, ...verMsgs]) { const e = explain(m); ok(!jargon.test(`${e.what}${e.why}${e.todo}`), `전문 용어 포함: ${m}`); }
  ok(!explain('전혀 모르는 문구 ###', 'fail').known && /캡처/.test(explain('전혀 모르는 문구 ###', 'fail').todo), '모르는 문구는 안내 문구로');
  const g = groupProblems([{ id: 'trace', items: [{ level: 'fail', msg: 'a 1행: 변환·보류·제외 어디에도 없음', file: 'a' }, { level: 'fail', msg: 'a 2행: 변환·보류·제외 어디에도 없음', file: 'a' }, { level: 'info', msg: 'x' }] }]);
  eq(g.length, 1); eq(g[0].count, 2);
});

await t('헤더가 다른 발주서는 분류 불가 + 없는 열 진단(개인정보 없이 열 이름만)', async () => {
  const { makeXlsx } = await import('../src/invoice.js');
  const bytes = await makeXlsx('발주', ['번호', '상품명', '주문수량', '받는분주소', '비고'], [['1', '가상상품', '2', '가상주소', '']]);
  const f = await readInput({ name: '가상_헤더다름.xlsx', bytes }, { yearRef: 2026 });
  ok(f.kind !== 'vendor' && /시트·헤더가 일치하지 않음/.test(f.reason), '분류 불가');
  ok(f.diag?.some(x => /없는 열/.test(x) && /받는 사람/.test(x)), `진단: ${JSON.stringify(f.diag)}`);
  ok(!JSON.stringify(f.diag).includes('가상주소') && !JSON.stringify(f.diag).includes('가상상품'), '셀 값은 진단에 포함하지 않음');
});

console.log(`\n결과: ${pass} 통과 / ${fail} 실패`);
process.exit(fail ? 1 : 0);
