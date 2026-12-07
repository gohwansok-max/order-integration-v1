// 회사 PC 전용 점검: 실제 발주통합/카페24/발주서 파일을 '경로로 지정'해 구조 인식과 변환 집계만 출력한다.
// 셀 값(이름·주소·연락처 등)은 출력하지 않는다. 실제 파일은 저장소 밖에 두고 경로만 넘긴다.
// 사용: node tests/real_check.mjs <발주통합.xlsx> [카페24.csv 또는 발주서.xlsx ...] [--date=YYYY-MM-DD]
import fs from 'node:fs';
import path from 'node:path';
import { learnWorkbook } from '../src/learn.js';
import { readInput } from '../src/parse.js';
import { buildPlan } from '../src/build.js';
import { exportWorkbook } from '../src/export.js';
import { toSerial } from '../src/util.js';

const args = process.argv.slice(2).filter(a => !a.startsWith('--'));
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
