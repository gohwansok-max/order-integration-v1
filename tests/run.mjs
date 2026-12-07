import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { createRequire } from 'node:module';
import { extname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const root = fileURLToPath(new URL('../', import.meta.url));
const prefix = '/발주통합-repository/';
const contentTypes = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css' };
const server = createServer(async (request, response) => {
  try {
    const path = decodeURIComponent(new URL(request.url, 'http://localhost').pathname);
    if (!path.startsWith(prefix)) throw new Error();
    const file = resolve(root, path.slice(prefix.length) + (path.endsWith('/') ? 'index.html' : ''));
    if (!file.startsWith(root)) throw new Error();
    const content = await readFile(file);
    response.writeHead(200, { 'Content-Type': (contentTypes[extname(file)] || 'application/octet-stream') });
    response.end(content);
  } catch {
    response.writeHead(404).end();
  }
});
await new Promise((resolve, reject) => {
  server.once('error', reject);
  server.listen(0, '127.0.0.1', resolve);
});

let browser;
try {
  const base = 'http://127.0.0.1:' + server.address().port + prefix;
  browser = await chromium.launch({ executablePath: process.env.CHROMIUM_PATH || undefined });
  const page = await browser.newPage({ acceptDownloads: true });
  await page.goto(base + 'tests/');
  await page.waitForFunction(() => /^(PASS|FAIL)/.test(document.querySelector('#result').textContent));
  assert.equal(await page.locator('#result').textContent(), 'PASS');
  console.log('PASS · 분류, 매핑, 행 검토, XLSX 입력 영역 및 파트 보존');

  await page.goto(base, { waitUntil: 'networkidle' });
  const requests = [], browserMessages = [];
  page.on('request', request => requests.push(request.method()));
  page.on('websocket', () => requests.push('WebSocket'));
  page.on('console', message => browserMessages.push(message.type()));
  page.on('pageerror', () => browserMessages.push('pageerror'));
  await page.evaluate(() => {
    window.testPolicyViolations = 0;
    document.addEventListener('securitypolicyviolation', () => window.testPolicyViolations++);
  });

  const example = name => resolve(root, 'examples', name);
  await page.locator('#config').setInputFiles(example('demo-config.json'));
  await page.locator('#template').setInputFiles(example('demo-template.xlsx'));
  await page.locator('#template-panel summary').click();
  await page.locator('#template-register').click();
  await page.waitForFunction(() => document.querySelector('#template-range').textContent.length > 0);
  assert.match(await page.locator('#template-range').textContent(), /온라인 3~18행/);
  await page.locator('#template-confirm').check();
  await page.locator('#template-register').click();
  await page.waitForFunction(() => !document.querySelector('#template-save').disabled);
  assert.match(await page.locator('#template-status').textContent(), /양식을 등록했습니다/);
  await page.locator('#cafe').setInputFiles(example('demo-cafe24.csv'));
  const dropFiles = await Promise.all(['demo-vendor.xlsx', 'demo-group.xlsx'].map(async name =>
    ({ name, bytes: [...await readFile(example(name))] })));
  await page.locator('#drop').evaluate((element, files) => {
    const dataTransfer = new DataTransfer();
    for (const { name, bytes } of files) dataTransfer.items.add(new File([Uint8Array.from(bytes)], name));
    element.dispatchEvent(new DragEvent('drop', { dataTransfer, bubbles: true, cancelable: true }));
  }, dropFiles);
  await page.locator('#run').click();
  await page.waitForFunction(() => !document.querySelector('#export').disabled);
  assert.match(await page.locator('#channels').textContent(), /온라인읽음 2행.*위탁사읽음 2행.*공구읽음 1행/);
  assert.match(await page.locator('#badge').textContent(), /가상 예제 · 검토 완료/);
  let downloaded = page.waitForEvent('download');
  await page.locator('#export').click();
  assert.equal((await downloaded).suggestedFilename(), '가상_발주통합.xlsx');

  const newProductCsv = (await readFile(example('demo-cafe24.csv'), 'utf8')).replace('B-30', 'B-30-NEW');
  await page.locator('#cafe').setInputFiles({
    name: 'demo-new-product.csv', mimeType: 'text/csv', buffer: Buffer.from(newProductCsv)
  });
  await page.locator('#run').click();
  await page.waitForFunction(() => !document.querySelector('#export').disabled);
  assert.match(await page.locator('#reports').textContent(), /일치하는 품목 매핑이 없습니다/);
  await page.locator('#db-panel summary').click();
  await page.locator('#db-load').click();
  await page.locator('#db-partner').selectOption('카페24');
  assert.match(await page.locator('#db-item option').textContent(), /블랙-30 \[A\]/);
  assert.equal(await page.locator('#db-code').inputValue(), 'B-30-NEW');
  assert.equal(await page.locator('#db-units').inputValue(), '30');
  await page.locator('#db-add').click();
  assert.match(await page.locator('#db-status').textContent(), /등록했습니다/);
  downloaded = page.waitForEvent('download');
  await page.locator('#db-save').click();
  const privateConfig = await downloaded;
  assert.equal(privateConfig.suggestedFilename(), '발주통합_회사전용설정.json');
  const saved = JSON.parse(await readFile(await privateConfig.path(), 'utf8'));
  assert.equal(saved.mappings.at(-1).detail, '블랙-30 [A]');
  assert.equal(saved.mappings.at(-1).match.code, 'B-30-NEW');
  await page.locator('#run').click();
  await page.waitForFunction(() => !document.querySelector('#export').disabled);
  assert.match(await page.locator('#badge').textContent(), /가상 예제 · 검토 완료/);
  console.log('PASS · 발주DB 거래처·품목 읽기, 검토 후 매핑 적용, 회사전용 설정 다운로드');

  await page.locator('#mail').setInputFiles([example('demo-vendor.xlsx'), example('demo-unknown.xlsx')]);
  await page.locator('#run').click();
  await page.waitForFunction(() => !document.querySelector('#export').disabled);
  assert.match(await page.locator('#badge').textContent(), /검토용/);
  assert.match(await page.locator('#reports').textContent(), /중복 파일 제외/);
  assert.match(await page.locator('#reports').textContent(), /등록된 시트·헤더 조합을 찾지 못했습니다/);
  downloaded = page.waitForEvent('download');
  await page.locator('#export').click();
  assert.equal((await downloaded).suggestedFilename(), '가상_발주통합_검토용.xlsx');

  await page.locator('#template').setInputFiles(example('demo-unknown.xlsx'));
  await page.locator('#run').click();
  await page.waitForFunction(() => document.querySelector('#badge').textContent.includes('다운로드 불가'));
  assert(await page.locator('#export').isDisabled());
  await page.locator('#clear').click();
  assert(await page.locator('#review').isHidden());
  assert.equal(await page.locator('#mail-list li').count(), 0);
  assert.deepEqual(requests, []);
  assert.deepEqual(browserMessages, []);
  assert.equal(await page.evaluate(() => window.testPolicyViolations), 0);
  assert.deepEqual(await page.evaluate(async () => [
    localStorage.length, sessionStorage.length, (await indexedDB.databases()).length, (await caches.keys()).length
  ]), [0, 0, 0, 0]);
  console.log('PASS · 저장소 하위 경로, 드롭, 정상/검토용 다운로드, 원본 불일치 차단, 네트워크 0건, 콘솔 0건, 영구 저장 0건');
} finally {
  await browser?.close();
  await new Promise(resolve => server.close(resolve));
}
