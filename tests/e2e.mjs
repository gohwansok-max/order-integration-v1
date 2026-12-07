// 브라우저 e2e: GitHub Pages 하위 경로(/order-integration-v1/)로 서빙 → 파일 투입 → 단계 진행 → 다운로드.
// 검사: 파일 선택 이후 네트워크 요청 0건, 콘솔 메시지/페이지 오류 0건, 다운로드 파일 내용.
// 실행: node tests/e2e.mjs  (playwright 필요: 이 환경에는 사전 설치됨)
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';
import { openXlsx, readGrid } from '../src/xlsx.js';

const require = createRequire(import.meta.url);
const { chromium } = require('playwright');
const here = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(here, '..');
const PREFIX = '/order-integration-v1/';
const MIME = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8' };

const server = http.createServer((req, res) => {
  const u = decodeURIComponent(req.url.split('?')[0]);
  if (!u.startsWith(PREFIX)) { res.writeHead(404); return res.end(); }
  const rel = u.slice(PREFIX.length) || 'index.html';
  if (/^(examples|tests|\.git)/.test(rel)) { res.writeHead(404); return res.end(); } // 앱은 예제 폴더에 의존하지 않음
  const f = path.join(ROOT, rel);
  if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { res.writeHead(404); return res.end(); }
  res.writeHead(200, { 'content-type': MIME[path.extname(f)] || 'application/octet-stream' });
  fs.createReadStream(f).pipe(res);
});
await new Promise(r => server.listen(0, '127.0.0.1', r));
const base = `http://127.0.0.1:${server.address().port}${PREFIX}`;

let pass = 0, fail = 0;
const ok = (c, m) => { if (c) { pass++; console.log(`  ✓ ${m}`); } else { fail++; console.log(`  ✗ ${m}`); } };

const browser = await chromium.launch();
const ctx = await browser.newContext({ acceptDownloads: true });
const page = await ctx.newPage();
const consoleMsgs = [], errors = [], afterSelect = [];
let selected = false;
page.on('console', m => consoleMsgs.push(m.text()));
page.on('pageerror', e => errors.push(e.message));
page.on('request', r => { if (selected) afterSelect.push(r.url()); });

await page.goto(base);
ok(await page.locator('#steps li').count() === 6, '6단계 진행 표시');
ok((await page.title()).includes('발주통합'), '제목');

selected = true;
const EX = path.join(ROOT, 'examples');
const names = ['가상_발주통합.xlsx', '가상_카페24.csv', '가상업체A_발주서_261207.xlsx', '가상업체A_발주서_복사본.xlsx', '가상업체B_코엔에프유한회사_20261207.xlsx',
  '가상공구사_코엔에프_20261207.xlsx', '가상_알수없는양식.xlsx', '가상_B-type샘플.xlsx'];
// 한글 파일명은 경로 대신 메모리 버퍼로 전달(일부 환경에서 경로 방식이 비ASCII 이름을 무시함)
await page.setInputFiles('input[type=file]', names.map(n => ({ name: n, mimeType: 'application/octet-stream', buffer: fs.readFileSync(path.join(EX, n)) })));
await page.waitForSelector('#steps li.done:nth-child(2)', { timeout: 30000 });
ok(true, '발주DB 학습 완료 단계 표시');
ok(/분류·변환/.test(await page.locator('#steps li[aria-current=step]').innerText()), '자동으로 다음 단계(분류·변환 확인)로 이동');

// 단계 이동: 분류·변환 확인 화면
await page.locator('#steps li').nth(2).click();
const convText = await page.locator('#pane').innerText();
ok(/파일별/.test(convText) && /채널별/.test(convText) && /품목별 수량/.test(convText), '변환 확인: 파일별/채널별/품목별');
ok(/중복/.test(convText), '중복 파일 표시');
ok(/분류 불가/.test(convText), '분류 불가 표시');

// 보류 처리 화면
await page.locator('#steps li').nth(3).click();
ok(/보류 처리/.test(await page.locator('#pane').innerText()) && await page.locator('#pane table tbody tr').count() > 0, '보류 목록 표시');

// 내보내기
await page.locator('#steps li').nth(4).click();
const dlBtn = page.getByRole('button', { name: '발주통합 XLSX 다운로드' });
ok(await dlBtn.isDisabled() && /읽지 못해 결과에서 빠진 파일/.test(await page.locator('#pane').innerText()), '빠진 파일이 있으면 다운로드 차단 + 목록 표시');
await page.getByLabel(/검토용으로만 받겠습니다/).check();
const [dl] = await Promise.all([page.waitForEvent('download'), dlBtn.click()]);
ok(/검토용.*파일누락/.test(dl.suggestedFilename()), `보류가 있어 파일명에 검토용: ${dl.suggestedFilename()}`);
const out = path.join(ROOT, 'tests', '.out-e2e.xlsx');
await dl.saveAs(out);
const book = await openXlsx(new Uint8Array(fs.readFileSync(out)));
const g = await readGrid(book, '온라인');
ok(g.size > 1, '내보낸 파일의 온라인 탭에 행 기록');
fs.unlinkSync(out);
ok(/자체 점검 통과/.test(await page.locator('#pane').innerText()), '자체 점검 통과 메시지');

// 송장
await page.locator('#steps li').nth(5).click();
const [dl2] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: '송장 XLSX 다운로드' }).click()]);
ok(/송장_B-type/.test(dl2.suggestedFilename()), `송장 파일명: ${dl2.suggestedFilename()}`);
ok((await page.locator('input[type=text]').first().inputValue()) === '가상송하인(유)', '송장 샘플에서 송하인 자동 입력');

ok(afterSelect.length === 0, `파일 선택 이후 네트워크 요청 0건 (${afterSelect.join(', ') || '없음'})`);
ok(consoleMsgs.length === 0, `콘솔 메시지 0건 (${consoleMsgs.join(' | ') || '없음'})`);
ok(errors.length === 0, `페이지 오류 0건 (${errors.join(' | ') || '없음'})`);
const storage = await page.evaluate(() => [localStorage.length, sessionStorage.length]);
ok(storage[0] === 0 && storage[1] === 0, '브라우저 저장소에 아무것도 저장하지 않음');

await browser.close(); server.close();
console.log(`\n결과: ${pass} 통과 / ${fail} 실패`);
process.exit(fail ? 1 : 0);
