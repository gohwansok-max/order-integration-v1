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
ok(await page.locator('#steps li').count() === 7, '7단계 진행 표시(마지막: 출고 전 최종 검증)');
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

// 최종 검증: 분류 불가 파일·보류가 있으면 실패/확인 필요 → 출고용 다운로드 차단, 검토용만 허용
await page.locator('#steps li').nth(6).click();
await page.getByRole('button', { name: '최종 검증 실행' }).click();
await page.waitForFunction(() => /종합 판정/.test(document.querySelector('#pane').innerText), null, { timeout: 60000 });
const finalText = await page.locator('#pane').innerText();
ok(/종합 판정:\s*실패/.test(finalText) && /출고용 다운로드 차단/.test(finalText), '최종 검증 실패 표시 + 출고용 다운로드 차단');
ok(/읽지 못했거나 분류 불가/.test(finalText) && /가상_알수없는양식/.test(finalText), '불일치 목록에 파일명 표시');
ok(await page.getByRole('button', { name: '발주통합 XLSX', exact: true }).isDisabled() && await page.getByRole('button', { name: '송장 B-type XLSX' }).isDisabled(), '출고용 3개 파일 버튼 비활성');
await page.getByLabel(/검토용으로만 받겠습니다\(출고에 쓰지 않음\)/).check();
const [dl3] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: '포장리스트 XLSX' }).click()]);
ok(/포장리스트_\d{6}_검토용_파일누락\.xlsx/.test(dl3.suggestedFilename()), `검토용으로만 허용: ${dl3.suggestedFilename()}`);

ok(/어떻게 하면 되나요/.test(finalText) && /바로 고치기/.test(finalText), '최종 검증: 쉬운 말 설명 + 바로 고치기 표시');
await page.getByRole('button', { name: /단계로 이동해서 고치기/ }).first().click();
ok(await page.locator('#steps li[aria-current=step]').count() === 1 && !/종합 판정/.test(await page.locator('#pane').innerText()), '바로 고치기 버튼이 해당 단계로 이동');

ok(afterSelect.length === 0, `파일 선택 이후 네트워크 요청 0건 (${afterSelect.join(', ') || '없음'})`);
ok(consoleMsgs.length === 0, `콘솔 메시지 0건 (${consoleMsgs.join(' | ') || '없음'})`);
ok(errors.length === 0, `페이지 오류 0건 (${errors.join(' | ') || '없음'})`);
const storage = await page.evaluate(() => [localStorage.length, sessionStorage.length]);
ok(storage[0] === 0 && storage[1] === 0, '브라우저 저장소에 아무것도 저장하지 않음');

// ── 정상 흐름: 보류를 사유와 함께 제외 → 최종 검증 통과 → 출고용 3개 파일 → 설정 변경 시 즉시 무효 ─────────
{
  const page2 = await ctx.newPage();
  const msgs2 = [], errs2 = [], req2 = [];
  page2.on('console', m => msgs2.push(m.text())); page2.on('pageerror', e => errs2.push(e.message));
  await page2.goto(base);
  page2.on('request', r => req2.push(r.url()));
  const CLEAN = ['가상_발주통합.xlsx', '가상_카페24.csv', '가상업체A_발주서_261207.xlsx', '가상업체B_코엔에프유한회사_20261207.xlsx', '가상공구사_코엔에프_20261207.xlsx', '가상_B-type샘플.xlsx'];
  await page2.setInputFiles('input[type=file]', CLEAN.map(n => ({ name: n, mimeType: 'application/octet-stream', buffer: fs.readFileSync(path.join(EX, n)) })));
  await page2.waitForSelector('#steps li.done:nth-child(2)', { timeout: 30000 });
  await page2.locator('#steps li').nth(3).click();
  for (let guard = 0; guard < 30 && await page2.locator('#pane table tbody tr').count() > 0; guard++) {
    await page2.locator('#pane table tbody tr').first().locator('input[placeholder="제외 사유"]').fill('가상 테스트 제외');
    await page2.locator('#pane table tbody tr').first().getByRole('button', { name: '사유 남기고 제외' }).click();
  }
  ok(/보류 건이 없습니다/.test(await page2.locator('#pane').innerText()), '보류를 사유와 함께 제외 → 보류 0건');

  // 최종 검증 전에는 5·6단계 다운로드가 검토용 이름으로만 나온다
  await page2.locator('#steps li').nth(4).click();
  const [pre] = await Promise.all([page2.waitForEvent('download'), page2.getByRole('button', { name: '발주통합 XLSX 다운로드' }).click()]);
  ok(/발주통합_\d{6}_검토용\.xlsx/.test(pre.suggestedFilename()), `최종 검증 전 5단계 다운로드는 검토용: ${pre.suggestedFilename()}`);
  await page2.locator('#steps li').nth(5).click();
  const [pre2] = await Promise.all([page2.waitForEvent('download'), page2.getByRole('button', { name: '송장 XLSX 다운로드' }).click()]);
  ok(/송장_B-type_\d{6}_검토용\.xlsx/.test(pre2.suggestedFilename()), `최종 검증 전 6단계 B-type은 검토용: ${pre2.suggestedFilename()}`);

  await page2.locator('#steps li').nth(6).click();
  await page2.getByRole('button', { name: '최종 검증 실행' }).click();
  await page2.waitForFunction(() => /종합 판정/.test(document.querySelector('#pane').innerText), null, { timeout: 60000 });
  ok(/종합 판정:\s*확인 필요/.test(await page2.locator('#pane').innerText()), '정산 기준 승인 전에는 확인 필요');
  await page2.getByLabel(/정산 기준 승인/).check();
  await page2.getByLabel(/적용 단가를 인정함/).check();
  await page2.getByRole('button', { name: '최종 검증 실행' }).click();
  await page2.waitForFunction(() => /종합 판정:\s*통과/.test(document.querySelector('#pane').innerText), null, { timeout: 60000 });
  const passText = await page2.locator('#pane').innerText();
  ok(/출고용 다운로드\(같은 회차 3개 파일\)/.test(passText) && /근사 양식/.test(passText) && /실자료 대조와 롯데 업로드 접수는 확인하지 않았습니다/.test(passText), '통과 + 실자료 미확인 표시');
  const names = {};
  for (const [label, key] of [['발주통합 XLSX', 'wb'], ['송장 B-type XLSX', 'bt'], ['포장리스트 XLSX', 'pk']]) {
    const [d] = await Promise.all([page2.waitForEvent('download'), page2.getByRole('button', { name: label, exact: true }).click()]);
    names[key] = d.suggestedFilename();
    if (key === 'pk') { const f = path.join(ROOT, 'tests', '.out-pk.xlsx'); await d.saveAs(f); const bk = await openXlsx(new Uint8Array(fs.readFileSync(f))); const gg = await readGrid(bk, '포장리스트'); fs.unlinkSync(f);
      ok([...gg.values()].some(r => [...r.values()].some(c => c.text === '총 송장 수')), '포장리스트에 총 송장 수 표시'); }
  }
  ok(Object.values(names).every(n => !/검토용/.test(n)) && /^발주통합_\d{6}\.xlsx$/.test(names.wb) && /^송장_B-type_\d{6}\.xlsx$/.test(names.bt) && /^포장리스트_\d{6}\.xlsx$/.test(names.pk), `통과 시 출고용 이름: ${Object.values(names).join(', ')}`);

  // 합포장 설정을 바꾸면 통과 상태가 즉시 해제되고, 기존 단계 다운로드도 다시 검토용
  await page2.locator('#steps li').nth(5).click();
  await page2.getByLabel(/같은 수령인·주소는 한 송장으로 합포장/).check();
  await page2.locator('#steps li').nth(6).click();
  const t2 = await page2.locator('#pane').innerText();
  ok(!/종합 판정/.test(t2) && await page2.getByRole('button', { name: '최종 검증 실행' }).count() === 1, '설정 변경 시 이전 통과 즉시 해제');
  await page2.locator('#steps li').nth(5).click();
  const [post] = await Promise.all([page2.waitForEvent('download'), page2.getByRole('button', { name: '송장 XLSX 다운로드' }).click()]);
  ok(/검토용/.test(post.suggestedFilename()), `설정 변경 후 B-type 직접 다운로드는 다시 검토용: ${post.suggestedFilename()}`);
  ok(req2.length === 0 && msgs2.length === 0 && errs2.length === 0, `정상 흐름: 네트워크 0 / 콘솔 0 / 오류 0 (${req2.length}/${msgs2.length}/${errs2.length})`);
  const st2 = await page2.evaluate(() => [localStorage.length, sessionStorage.length]);
  ok(st2[0] === 0 && st2[1] === 0, '정상 흐름: 브라우저 저장소 비어 있음');
}

await browser.close(); server.close();
console.log(`\n결과: ${pass} 통과 / ${fail} 실패`);
process.exit(fail ? 1 : 0);
