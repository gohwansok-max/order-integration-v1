// 회사 PC 전용 점검: 실제 발주통합/카페24/발주서 파일을 '경로로 지정'해 구조 인식과 변환 집계만 출력한다.
// 셀 값(이름·주소·연락처 등)은 출력하지 않는다. 실제 파일은 저장소 밖에 두고 경로만 넘긴다.
// 사용: node tests/real_check.mjs <발주통합.xlsx> [카페24.csv 또는 발주서.xlsx ...] [--date=YYYY-MM-DD] [--bt=기존_B-type.xlsx] [--pack=기존_포장리스트.xlsx]
// --bt/--pack을 주면 같은 날 수작업으로 만든 파일과 송장 수·품목별 수량을 대조해 '차이만' 요약한다(이름·주소·연락처는 출력하지 않음).
// 주의: 이 대조는 가상 예제로만 테스트했다. 실제 파일에서의 동작은 회사 PC에서 처음 돌릴 때 확인된다(미확인).
import fs from 'node:fs';
import path from 'node:path';
import { learnWorkbook } from '../src/learn.js';
import { readInput } from '../src/parse.js';
import { buildPlan } from '../src/build.js';
import { exportWorkbook } from '../src/export.js';
import { toSerial } from '../src/util.js';
import { runFinal } from '../src/final.js';
import { openXlsx, readGrid } from '../src/xlsx.js';
import { parseProductText } from '../src/pack.js';
import { SETTINGS } from '../src/settings.js';
import { CHANNELS } from '../src/learn.js';

const args = process.argv.slice(2).filter(a => !a.startsWith('--'));
const flag = k => (process.argv.find(a => a.startsWith(`--${k}=`)) || '').slice(k.length + 3);
const dateArg = (process.argv.find(a => a.startsWith('--date=')) || '').slice(7) || new Date().toISOString().slice(0, 10);
if (!args.length) { console.log('사용: node tests/real_check.mjs <발주통합.xlsx> [입력 파일 ...] [--date=YYYY-MM-DD]'); process.exit(2); }
const [y, m, d] = dateArg.split('-').map(Number);
const read = p => ({ name: path.basename(p), bytes: new Uint8Array(fs.readFileSync(p)) });

const L = await learnWorkbook(read(args[0]).bytes);
console.log('학습:', JSON.stringify(L.stats));
console.log('거래처:', [...L.vendors.values()].map(v => `${v.name}[${v.tag || '-'}]/${v.channel}/${v.entries.size}종`).join(', '));
console.log('입력 영역:', JSON.stringify(Object.fromEntries(Object.entries(L.tabs).map(([k, t]) => [k, { 시작행: t.dataStart, 현재행수: t.existing, 용량: Number.isFinite(t.capacity) ? t.capacity : '무제한' }]))));
const files = [];
for (const p of args.slice(1)) files.push(await readInput(read(p), { yearRef: y }));
const plan = buildPlan(L, files, { outDate: toSerial(y, m, d) });
console.log('주차:', JSON.stringify(plan.week));
for (const s of plan.fileStats) console.log(`  파일 ${s.name} → ${s.kind}/${s.status} 채널=${s.channel || '-'} 거래처=${s.vendor || '-'} 읽음=${s.read} 변환=${s.converted} 보류=${s.held}${s.note ? ' (' + s.note + ')' : ''}`);
console.log('채널별:', JSON.stringify(plan.stats.perChannel));
const reasons = new Map(); for (const h of plan.holds) reasons.set(h.reason, (reasons.get(h.reason) || 0) + 1);
console.log('보류 사유:', [...reasons].map(([r, n]) => `${n}건 ${r}`).join(' | ') || '없음');
console.log('경고:', plan.warnings.length, '건');
const ex = await exportWorkbook(L, plan);
console.log('내보내기 자체 점검:', JSON.stringify(ex.report.check), '크기', ex.bytes.length);

// ── 출고 전 최종 검증(같은 회차 3개 파일 재읽기) ─────────────────────────
const sample = files.find(f => f.kind === 'invoice-sample');
const sender = { name: SETTINGS.senderName, phone: '', zip: '', addr: '', ...Object.fromEntries(Object.entries(sample?.sender || {}).filter(([, v]) => v)) };
const ctx = { decisions: {}, outDate: toSerial(y, m, d), invoiceChannels: [...CHANNELS], mergeSamePerson: false, approvals: {}, packAck: {}, shipped: new Set(), sender };
const F = await runFinal({ learn: L, plan, files, ctx });
const R = F.result;
console.log(`최종 검증: ${R.status} (${R.kind}) — 실자료 검증 아님`);
for (const c of R.checks) {
  const nf = c.items.filter(i => i.level === 'fail').length, nr = c.items.filter(i => i.level === 'review').length;
  console.log(`  [${c.status}] ${c.title}: 실패 ${nf} / 확인 필요 ${nr}`);
  for (const i of c.items.filter(i => i.level !== 'info').slice(0, 5)) console.log(`      - ${i.level} ${i.file || ''} ${i.row ?? ''}행 ${i.tab || ''} ${i.tabRow ?? ''} → ${i.fix || c.fix || ''}`);
}
console.log(`송장 ${R.counts.invoices}건, 출고 확정 행 ${R.counts.eligibleRows}, 보류 ${R.counts.holds}, 타 택배 ${JSON.stringify(R.counts.courier)}`);

const mineQty = new Map(R.itemRows.map(r => [r.item, r.plan]));
if (flag('bt')) {
  const bk = await openXlsx(read(flag('bt')).bytes);
  const g = await readGrid(bk, bk.sheets[0].name);
  console.log(`기존 B-type 데이터 행 ${[...g.keys()].filter(r => r > 1).length}건 ↔ 이번 송장 ${R.counts.invoices}건`);
}
if (flag('pack')) {
  const bk = await openXlsx(read(flag('pack')).bytes);
  const g = await readGrid(bk, bk.sheets[0].name);
  const cell = (r, c) => String(g.get(r)?.get(c)?.text ?? '').trim();
  let rows = 0; const theirs = new Map();
  for (const [r, row] of g) {
    const a = row.get(1), prod = cell(r, 3);
    if (a && a.kind === 'number' && prod) {
      rows++;
      for (const it of parseProductText(prod.replace(/사은품포션\d+/g, '')).items) theirs.set(it.name, (theirs.get(it.name) || 0) + it.qty);
    }
  }
  console.log(`기존 포장리스트 송장 행 ${rows}건 ↔ 이번 송장 ${R.counts.invoices}건 (기존 상품명의 '사은품포션'은 이번 출력에 없으므로 제외하고 비교)`);
  const diffs = [...new Set([...theirs.keys(), ...mineQty.keys()])].filter(k => (theirs.get(k) || 0) !== (mineQty.get(k) || 0)).sort();
  console.log(diffs.length ? `품목별 수량 차이 ${diffs.length}종:\n` + diffs.map(k => `  ${k}: 기존 ${theirs.get(k) || 0} / 이번 ${mineQty.get(k) || 0}`).join('\n') : '품목별 수량 차이 없음');
}
