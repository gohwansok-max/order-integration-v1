// 화면: 스튜디오식 단계 진행(파일 투입 → 학습 → 변환 → 보류 처리 → 발주통합 → 송장). 서버 전송·저장 없음.
import { learnWorkbook, CHANNELS } from './learn.js';
import { readInput } from './parse.js';
import { VERSION, CHANGES } from './version.js';
import { buildPlan, rowKey } from './build.js';
import { runFinal, makeFingerprint } from './final.js';
import { exportWorkbook } from './export.js';
import { makeInvoiceXlsx, makeHoldXlsx } from './invoice.js';
import { toSerial, fromSerial, pad2, squash } from './util.js';
import { SETTINGS } from './settings.js';
import { features } from './match.js';
import { parseComposition, suggestItem, checkNewItem, toEntry, multiReady } from './newitems.js';
import { checkDbEdit, setDbEdit, clearDbEdit, setFeeEdit, countDbEdits } from './fixes.js';
import { applyFixes, fixKind, checkFix, setFix, clearFix, promoList, promoActive, checkPromo, addPromo, removePromo } from './fixes.js';
import { explain, explainHold, groupProblems, PLAIN_CHECK, STATUS_PLAIN } from './plain.js';

const $ = s => document.querySelector(s);
const h = (tag, props = {}, ...kids) => {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (k === 'class') el.className = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (v === true) el.setAttribute(k, '');
    else if (v !== false && v != null) el.setAttribute(k, v);
  }
  for (const kid of kids.flat()) if (kid != null && kid !== false) el.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
  return el;
};
const fmt = n => (n == null ? '' : Number(n).toLocaleString('ko-KR'));

const STEPS = [
  { id: 'files', title: '파일 투입', sub: '기준 발주통합 · 카페24 CSV · 메일 발주서' },
  { id: 'learn', title: '발주DB 학습', sub: '거래처·품목·단가·양식 자동 인식' },
  { id: 'convert', title: '분류·변환 확인', sub: '파일별/채널별/품목별 집계' },
  { id: 'holds', title: '보류 처리', sub: '확신할 수 없는 건만 확인' },
  { id: 'export', title: '발주통합 만들기', sub: '3개 탭 입력 영역 교체 후 저장' },
  { id: 'invoice', title: '송장 출력용 엑셀', sub: '롯데 B-type[지정송하인]' },
  { id: 'final', title: '출고 전 최종 검증', sub: '원본→발주통합→B-type→포장리스트 대조' },
];

const today = new Date();
const state = {
  step: 'files', busy: null,
  base: null, learn: null, learnError: null,
  files: [], plan: null,
  decisions: { vendor: {}, manual: {}, accept: {}, skipFile: {}, excludeRow: {}, fix: {}, newItems: {}, multi: {}, dbEdit: { vendor: {}, online: {}, fee: {} }, promo: [] },
  slots: {}, multiInfo: {}, newDraft: null, editing: null, openDb: new Set(),
  outDate: toSerial(today.getFullYear(), today.getMonth() + 1, today.getDate()),
  weekOverride: null,
  sender: { name: SETTINGS.senderName, phone: '1833-9450', zip: '', addr: '' }, // 지정송하인 전화번호 기본값(우편번호·주소는 비워 둠)
  invoiceChannels: [...CHANNELS], mergeSamePerson: false,
  exported: null, invoiceDone: false, allowPartial: false,
  approvals: { settlement: false, priceDiff: false }, packAck: {}, shipped: new Set(), final: null, finalError: null, allowReview: false,
};

const logEl = $('#log');
function log(msg, err = false) {
  const li = h('li', { class: err ? 'err' : '' }, `${pad2(new Date().getHours())}:${pad2(new Date().getMinutes())}:${pad2(new Date().getSeconds())} ${msg}`);
  logEl.prepend(li);
  while (logEl.children.length > 80) logEl.lastChild.remove();
}

// ── 상태 계산 ─────────────────────────────
function stepStatus() {
  const s = {};
  const hasFiles = state.files.length > 0;
  s.files = state.base && state.files.some(f => ['cafe24', 'vendor'].includes(f.parsed.kind)) ? 'done' : hasFiles ? 'warn' : 'todo';
  s.learn = state.busy === 'learn' ? 'busy' : state.learn ? 'done' : state.learnError ? 'warn' : 'todo';
  s.convert = state.plan ? 'done' : 'todo';
  s.holds = !state.plan ? 'todo' : state.plan.holds.length ? 'warn' : 'done';
  s.export = state.exported ? 'done' : 'todo';
  s.invoice = state.invoiceDone ? 'done' : 'todo';
  s.final = state.busy === 'final' ? 'busy' : !state.final ? 'todo' : state.final.result.status === 'pass' ? 'done' : 'warn';
  return s;
}
const reachable = id => {
  if (id === 'files') return true;
  if (id === 'learn') return !!state.base;
  return !!state.learn && !!state.plan;
};

function renderSteps() {
  const st = stepStatus();
  const ol = $('#steps'); ol.replaceChildren();
  STEPS.forEach((s, i) => {
    const cls = [st[s.id], reachable(s.id) ? '' : 'locked', state.busy === 'learn' && s.id === 'learn' ? 'busy' : ''].join(' ');
    const li = h('li', { class: cls, 'aria-current': state.step === s.id ? 'step' : null, onclick: () => { if (reachable(s.id)) { state.step = s.id; render(); } } },
      h('div', { class: 'dot' }, st[s.id] === 'done' ? '✓' : st[s.id] === 'warn' ? '!' : String(i + 1)),
      h('div', {}, h('b', {}, s.title), h('span', { class: 's' }, s.sub)));
    ol.append(li);
  });
}

// ── 파일 처리 ─────────────────────────────
async function addFiles(fileList) {
  for (const file of fileList) {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const parsed = await readInput({ name: file.name, bytes }, { yearRef: fromSerial(state.outDate).y });
    if (parsed.kind === 'base') {
      if (state.base && state.base.parsed.hash === parsed.hash) { log(`${file.name}: 이미 읽은 기준 파일`); continue; }
      state.base = { parsed, bytes };
      log(`기준 발주통합 인식: ${file.name}`);
      state.files = state.files.filter(f => f.parsed.kind !== 'base');
      state.files.push({ parsed });
      state.learn = null; state.plan = null; state.exported = null;
      await runLearn();
      continue;
    }
    state.files.push({ parsed });
    const label = { cafe24: '카페24 CSV', vendor: '거래처 발주서', 'invoice-sample': '송장 양식 샘플', unknown: '분류 불가', error: '읽기 실패' }[parsed.kind];
    log(`${file.name}: ${label}${parsed.rows?.length != null && parsed.kind !== 'invoice-sample' ? ` ${fmt(parsed.rows.length)}행` : ''}`, parsed.kind === 'error' || parsed.kind === 'unknown');
    if (parsed.kind === 'invoice-sample' && parsed.sender) {
      state.sender = { ...state.sender, ...Object.fromEntries(Object.entries(parsed.sender).filter(([, v]) => v)) };
      log('송장 샘플에서 송하인 정보를 읽음');
    }
  }
  rebuild();
  if (state.learn && state.plan) state.step = 'convert'; else if (state.base && !state.learn) state.step = 'learn';
  render();
}

function safeAdd(list) {
  addFiles(list).catch(e => { state.busy = null; log(`파일 처리 중 오류: ${e.message}`, true); render(); });
}

async function runLearn() {
  state.busy = 'learn'; state.learnError = null; state.step = 'learn'; render();
  try {
    state.learn = await learnWorkbook(state.base.bytes, (id, msg) => { log(msg); });
    const s = state.learn.stats;
    log(`학습 완료: 발주DB ${fmt(s.dbRows)}행, 거래처 ${s.vendors}곳, 온라인 상세상품 ${s.onlineDetails}종`);
  } catch (e) {
    state.learn = null; state.learnError = e.message; log(`학습 실패: ${e.message}`, true);
  }
  state.busy = null;
  rebuild();
}

// 화면에서 직접 입력한 값(decisions.fix)을 얹은 사본. 변환과 최종 검증이 항상 같은 사본을 쓴다.
const eff = () => applyFixes(state.learn, state.files.map(f => f.parsed), state.decisions, state.outDate);

function rebuild() {
  if (!state.learn) { state.plan = null; state.final = null; return; }
  try {
    const yr = fromSerial(state.outDate).y;
    void yr;
    const E = eff();
    state.plan = buildPlan(E.learn, E.files, {
      outDate: state.outDate, week: state.weekOverride, decisions: state.decisions,
      invoiceChannels: state.invoiceChannels, mergeSamePerson: state.mergeSamePerson, shipped: state.shipped, packAck: state.packAck,
    });
    // 입력·결정·설정이 바뀌면 이전 통과 상태는 즉시 무효. 세 파일은 다음 검증에서 같은 회차로 다시 만든다.
    state.exported = null; state.invoiceDone = false; state.allowPartial = false; state.final = null; state.finalError = null; state.allowReview = false;
  } catch (e) { state.plan = null; state.final = null; log(`변환 오류: ${e.message}`, true); }
}

// ── 다운로드 ─────────────────────────────
function download(bytes, name) {
  const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  const a = h('a', { href: url, download: name });
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}
const ymd6 = () => { const d = fromSerial(state.outDate); return `${String(d.y).slice(2)}${pad2(d.m)}${pad2(d.d)}`; };

// ── 화면 ─────────────────────────────
function render() {
  renderSteps();
  const pane = $('#pane'); pane.replaceChildren();
  ({ files: paneFiles, learn: paneLearn, convert: paneConvert, holds: paneHolds, export: paneExport, invoice: paneInvoice, final: paneFinal })[state.step](pane);
}

function dropzone() {
  const input = h('input', { type: 'file', multiple: true, accept: '.xlsx,.csv', hidden: true, onchange: e => { safeAdd([...e.target.files]); e.target.value = ''; } });
  const z = h('div', { class: 'drop', tabindex: 0 },
    h('div', {}, h('b', {}, '여기에 한꺼번에 끌어다 놓으세요'), h('div', { class: 'muted' }, '① 발주통합 XLSX(기준)  ② 카페24 CSV  ③ 메일 첨부 발주서 XLSX  ④ (선택) 롯데 B-type 송장 샘플')),
    h('button', { class: 'ghost', onclick: () => input.click() }, '파일 선택'), input);
  z.addEventListener('dragover', e => { e.preventDefault(); z.classList.add('over'); });
  z.addEventListener('dragleave', () => z.classList.remove('over'));
  z.addEventListener('drop', e => { e.preventDefault(); z.classList.remove('over'); safeAdd([...e.dataTransfer.files]); });
  return z;
}

const KIND = { base: ['기준 발주통합', 'ok'], cafe24: ['카페24 CSV', 'ok'], vendor: ['거래처 발주서', 'ok'], 'invoice-sample': ['송장 샘플', 'ok'], unknown: ['분류 불가', 'bad'], error: ['읽기 실패', 'bad'] };

// 업로드 직후 파일 점검 결과(행 수·중복·수량). 문제가 없으면 통과 한 줄.
function checkLines(p) {
  const c = p.check; if (!c) return [];
  if (!c.items.length) return [`✅ 파일 점검 통과: ${fmt(c.read)}행 읽음 · 빠진 행·중복·수량 이상 없음`];
  return [`🔎 파일 점검: ${fmt(c.read)}행 읽음`, ...c.items.map(i => `${i.level === 'bad' ? '❌' : '⚠'} ${i.text}`)];
}

function paneFiles(pane) {
  pane.append(h('div', { class: 'card' }, h('h2', {}, '1. 파일 투입'),
    h('p', { class: 'muted' }, '파일명만 믿지 않고 시트·헤더로 분류합니다. 알 수 없는 양식은 자동 분류하지 않고 표시합니다.'), dropzone()));
  if (!state.files.length) return;
  const rows = state.files.map((f, i) => {
    const p = f.parsed, k = KIND[p.kind] || KIND.unknown;
    const stat = state.plan?.fileStats.find(x => x.hash === p.hash);
    const cells = [h('td', {}, p.name), h('td', {}, h('span', { class: `tag ${k[1]}` }, k[0]), p.format ? h('span', { class: 'muted' }, ` (${p.format})`) : null),
      h('td', { class: 'n' }, p.rows ? fmt(p.rows.length) : '')];
    const detail = [];
    if (stat?.vendor) detail.push(`거래처 ${stat.vendor} → ${stat.channel}`);
    if (stat?.status === 'duplicate') detail.push('⚠ ' + stat.note);
    else if (stat?.status === 'held-file') detail.push('⚠ ' + stat.note);
    else if (p.reason) detail.push('⚠ ' + p.reason);
    if (p.sheetsSkipped?.length) detail.push(`건너뛴 시트: ${p.sheetsSkipped.join(', ')}`);
    if (p.check) detail.push(...checkLines(p));
    const td = h('td', {}, detail.map(d => h('div', {}, d)));
    if (stat?.status === 'held-file' && state.learn) {
      const sel = h('select', { onchange: e => { state.decisions.vendor[p.hash] = e.target.value; rebuild(); render(); } },
        h('option', { value: '' }, '거래처 직접 선택…'), ...[...state.learn.vendors.values()].map(v => h('option', { value: v.norm }, v.name)));
      td.append(sel);
    }
    let skip = null;
    if (['cafe24', 'vendor'].includes(p.kind) && state.plan) {
      const cur = state.decisions.skipFile[p.hash];
      if (cur !== undefined) skip = h('div', {}, `제외됨${typeof cur === 'string' && cur ? ` — ${cur}` : ' — 사유 없음(최종 검증 실패)'} `, h('button', { class: 'ghost', onclick: () => { delete state.decisions.skipFile[p.hash]; rebuild(); render(); } }, '제외 취소'));
      else { const why = h('input', { type: 'text', placeholder: '제외 사유', size: 12 }); skip = h('div', {}, why, h('button', { class: 'ghost', onclick: () => { const t = why.value.trim(); if (!t) { log('제외 사유를 입력하세요', true); return; } state.decisions.skipFile[p.hash] = t; rebuild(); render(); } }, '사유 남기고 제외')); }
    }
    return h('tr', {}, ...cells, td, h('td', {}, skip, p.kind === 'base' ? '' : h('button', { class: 'danger', onclick: () => { state.files.splice(i, 1); rebuild(); render(); } }, '목록에서 제거')));
  });
  pane.append(h('div', { class: 'card' }, h('div', { class: 'scroll' }, h('table', {},
    h('thead', {}, h('tr', {}, h('th', {}, '파일'), h('th', {}, '인식 결과'), h('th', { class: 'n' }, '행'), h('th', {}, '상세'), h('th', {}, ''))), h('tbody', {}, rows)))));
  if (state.base && !state.files.some(f => ['cafe24', 'vendor'].includes(f.parsed.kind))) pane.append(h('div', { class: 'note warn' }, '기준 파일은 읽었습니다. 카페24 CSV나 메일 발주서 XLSX를 더 끌어다 놓으세요.'));
  if (!state.base) pane.append(h('div', { class: 'note warn' }, '기준이 될 발주통합 XLSX(발주DB·상품마스터 시트 포함)가 아직 없습니다.'));
}

// ── 2단계: 거래처별 발주DB 내용 보기 + 기준 수정 ─────────────────────────
// 학습된 품목(제품명·입수·단가)과 구매처 수수료율을 화면에서 고칠 수 있다. 고친 값은 이번 작업에서만 쓰이고(원본 발주통합은 그대로),
// 변환·최종 검증이 같은 값을 쓴다. 결과 파일 비고에 "기준 수정(화면)"으로 남는다.
function dbEntryTable(entries, scope, vendorNorm) {
  const edited = k => (scope === 'vendor' ? state.decisions.dbEdit.vendor[vendorNorm]?.[k] : state.decisions.dbEdit.online[k]) || null;
  const rows = [...entries.values()].sort((a, b) => (a.product || '').localeCompare(b.product || '') || a.sans.localeCompare(b.sans)).map(e => {
    const ed = edited(e.key), id = `${scope}|${vendorNorm || ''}|${e.key}`, editing = state.editing === id;
    const val = (f, o) => ed?.[f] ?? o;
    const was = (f, o, unit = '') => (ed && ed[f] != null && ed[f] !== o ? h('div', { class: 'muted' }, `✏️ 원래 ${o ?? '없음'}${unit}`) : null);
    if (editing) {
      const ip = { product: h('input', { type: 'text', value: String(val('product', e.product) || ''), size: 14, 'aria-label': '제품명' }),
        units: h('input', { type: 'number', min: '1', value: String(val('units', e.units) ?? ''), 'aria-label': '입수' }),
        price: h('input', { type: 'number', min: '1', value: String(val('price', e.price) ?? ''), 'aria-label': '단가' }) };
      const msg = h('div', { class: 'muted' }, '고친 값은 이번 작업에서만 쓰여요(원본 발주통합은 그대로).');
      const row = h('tr', { class: 'editing' }, h('td', {}, ip.product), h('td', {}, e.detail), h('td', {}, e.bulk ? '벌크' : '박스'), h('td', {}, ip.units), h('td', {}, ip.price), h('td', { class: 'n' }, fmt(e.count)),
        h('td', {}, h('button', { onclick: () => {
          const c = checkDbEdit({ product: ip.product.value, units: ip.units.value, price: ip.price.value });
          if (!c.ok) { msg.textContent = c.msg; msg.className = 'note bad'; return; }
          const patch = {}; for (const [f, v] of Object.entries(c.patch)) if (v !== e[f]) patch[f] = v;
          if (Object.keys(patch).length) { setDbEdit(state.decisions, scope, e.key, patch, vendorNorm); log(`기준 수정: ${e.sans}`); } else if (ed) clearDbEdit(state.decisions, scope, e.key, vendorNorm);
          state.editing = null; rebuild(); render();
        } }, '저장'), ' ', h('button', { class: 'ghost', onclick: () => { state.editing = null; render(); } }, '취소'), msg));
      return row;
    }
    return h('tr', { class: ed ? 'edited' : '', 'data-q': `${e.product} ${e.detail}`.toLowerCase() }, h('td', {}, val('product', e.product), was('product', e.product)), h('td', {}, e.detail), h('td', {}, e.bulk ? '벌크' : '박스'),
      h('td', { class: 'n' }, val('units', e.units) ?? '-', was('units', e.units)), h('td', { class: 'n' }, val('price', e.price) != null ? fmt(val('price', e.price)) : '-', was('price', e.price, '원')),
      h('td', { class: 'n' }, fmt(e.count)),
      h('td', {}, h('button', { class: 'ghost', onclick: () => { state.editing = id; render(); } }, '✏️ 수정'), ed ? [' ', h('button', { class: 'ghost', onclick: () => { clearDbEdit(state.decisions, scope, e.key, vendorNorm); rebuild(); render(); } }, '되돌리기')] : null));
  });
  const q = h('input', { type: 'search', placeholder: '제품명·상세상품 검색', 'aria-label': '품목 검색', oninput: ev => { const t = ev.target.value.trim().toLowerCase(); for (const tr of tb.querySelectorAll('tr[data-q]')) tr.hidden = !!t && !tr.dataset.q.includes(t); } });
  const tb = h('tbody', {}, rows);
  return h('div', {}, q, h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['제품명(유형)', '상세상품', '구분', '입수', '단가(원)', '사용 횟수', '기준 수정'].map((t, i) => h('th', { class: i > 2 && i < 6 ? 'n' : '' }, t)))), tb)));
}

function feeTable(L) {
  const ed = state.decisions.dbEdit.fee;
  const rows = [...L.online.fees.entries()].sort().map(([route, rate]) => {
    const id = `fee|${route}`, cur = ed[route] ?? rate;
    if (state.editing === id) {
      const inp = h('input', { type: 'number', step: '0.1', min: '0', value: String(+(cur * 100).toFixed(2)), 'aria-label': '수수료율(%)' });
      const msg = h('span', { class: 'muted' }, ' % (예: 6)');
      return h('tr', {}, h('td', {}, route || '(비어 있음)'), h('td', {}, inp, msg), h('td', {}, h('button', { onclick: () => {
        const v = Number(inp.value);
        if (!(v > 0 && v < 50)) { msg.textContent = ' 0보다 크고 50 미만(%)으로 입력하세요'; msg.className = 'note bad'; return; }
        if (Math.abs(v / 100 - rate) < 1e-9) clearDbEdit(state.decisions, 'fee', route); else setFeeEdit(state.decisions, route, v / 100);
        state.editing = null; rebuild(); render();
      } }, '저장'), ' ', h('button', { class: 'ghost', onclick: () => { state.editing = null; render(); } }, '취소')));
    }
    return h('tr', { class: ed[route] != null ? 'edited' : '' }, h('td', {}, route || '(비어 있음)'), h('td', { class: 'n' }, `${(cur * 100).toFixed(1)}%`, ed[route] != null ? h('div', { class: 'muted' }, `✏️ 원래 ${(rate * 100).toFixed(1)}%`) : null),
      h('td', {}, h('button', { class: 'ghost', onclick: () => { state.editing = id; render(); } }, '✏️ 수정'), ed[route] != null ? [' ', h('button', { class: 'ghost', onclick: () => { clearDbEdit(state.decisions, 'fee', route); rebuild(); render(); } }, '되돌리기')] : null));
  });
  return h('table', {}, h('thead', {}, h('tr', {}, ...['구매처', '수수료율', '기준 수정'].map(t => h('th', {}, t)))), h('tbody', {}, rows));
}

function dbSection(title, summaryExtra, id, body) {
  return h('details', { class: 'dbsec', open: state.openDb.has(id), ontoggle: ev => { ev.target.open ? state.openDb.add(id) : state.openDb.delete(id); } },
    h('summary', {}, h('b', {}, title), summaryExtra ? h('span', { class: 'muted' }, ` ${summaryExtra}`) : null), body);
}

function paneLearn(pane) {
  const c = h('div', { class: 'card' }, h('h2', {}, '2. 발주DB 학습'));
  pane.append(c);
  if (state.busy === 'learn') { c.append(h('p', { class: 'muted' }, '큰 파일은 수 초~수십 초 걸립니다. 화면을 닫지 마세요.'), h('progress')); return; }
  if (state.learnError) { c.append(h('div', { class: 'note bad' }, state.learnError)); return; }
  const L = state.learn; if (!L) return;
  c.append(h('div', { class: 'grid2' },
    h('div', { class: 'stat' }, h('b', {}, fmt(L.stats.dbRows)), '발주DB 학습 행'),
    h('div', { class: 'stat' }, h('b', {}, String(L.stats.vendors)), '거래처'),
    h('div', { class: 'stat' }, h('b', {}, String(L.stats.onlineDetails)), '온라인 상세상품'),
    h('div', { class: 'stat' }, h('b', {}, String(L.feeRates.size)), '구매처 수수료율')));
  const nEdit = countDbEdits(state.decisions);
  if (nEdit) c.append(h('div', { class: 'note warn' }, `✏️ 화면에서 고친 기준 ${nEdit}건이 적용 중이에요(원본 발주통합은 그대로). `,
    h('button', { class: 'ghost', onclick: () => { state.decisions.dbEdit = { vendor: {}, online: {}, fee: {} }; state.editing = null; rebuild(); render(); } }, '모두 되돌리기')));
  c.append(h('p', { class: 'muted' }, '거래처를 누르면 그 거래처의 제품 유형·상세상품·입수·단가가 나와요. [✏️ 수정]으로 행사 단가 등 기준을 이번 작업에 한해 바꿀 수 있어요. 온라인 행사가(개당 판매가)는 3단계의 행사가 입력에서 넣어요.'));
  const gg = [...L.vendors.values()].map(v => ({ v, ch: SETTINGS.gonggu.some(g => v.norm.includes(g.replace(/\s/g, ''))) ? '공구' : '위탁사' }));
  c.append(promoCard(L));
  c.append(h('h3', {}, '거래처별 내용 (설정: 공구 = ' + SETTINGS.gonggu.join(', ') + ')'));
  for (const { v, ch } of gg) {
    const n = Object.keys(state.decisions.dbEdit.vendor[v.norm] || {}).length;
    c.append(dbSection(`${v.name}`, `· ${ch}${v.channel !== ch ? `(DB에는 ${v.channel})` : ''} · 태그 ${v.tag ? `[${v.tag}]` : '-'} · 품목 ${v.entries.size}종 · DB ${fmt(v.rows)}행${n ? ` · ✏️ 수정 ${n}건` : ''}`, `v|${v.norm}`, dbEntryTable(v.entries, 'vendor', v.norm)));
  }
  c.append(h('h3', {}, '온라인'));
  c.append(dbSection('온라인 상세상품', `· ${L.online.entries.size}종`, 'online', dbEntryTable(L.online.entries, 'online', '')));
  c.append(dbSection('구매처 수수료율', `· ${L.online.fees.size}곳`, 'fees', feeTable(L)));
  c.append(h('p', { class: 'muted' }, '입력 영역: ' + CHANNELS.map(ch => `${ch} ${L.tabs[ch].dataStart}행~ (현재 ${L.tabs[ch].existing}행, ${Number.isFinite(L.tabs[ch].capacity) ? `서식 ${L.tabs[ch].capacity}행, ${L.tabs[ch].extend?.ok ? '넘으면 하단 영역을 밀어 자동 확장' : '확장 불가 — ' + (L.tabs[ch].extend?.blockers?.[0] || '')}` : '제한 없음'})`).join(' · ')));
}

// 행사·프로모션: 품목을 드롭다운으로 고르고 기간과 할인가를 넣으면, 발주일(온라인은 주문일)이 기간 안일 때만 그 가격을 쓴다.
function promoCard(L) {
  const opts = [];
  for (const v of L.vendors.values()) for (const e of v.entries.values()) opts.push({ id: `vendor|${v.norm}|${e.key}`, scope: 'vendor', owner: v.norm, key: e.key, text: `[${v.name}] ${e.detail || e.sans} (단가 ${e.price == null ? '-' : fmt(e.price)}원)` });
  for (const e of L.online.entries.values()) opts.push({ id: `online||${e.key}`, scope: 'online', owner: '', key: e.key, text: `[온라인] ${e.detail || e.sans}` });
  const sel = h('select', { 'aria-label': '행사 품목' }, h('option', { value: '' }, '품목 선택(거래처 · 상세상품)'), ...opts.map(o => h('option', { value: o.id }, o.text)));
  const routes = [...L.online.fees.keys()].sort((a, b) => a.localeCompare(b, 'ko'));
  const route = h('select', { 'aria-label': '온라인 구매처' }, h('option', { value: '' }, '온라인 구매처 선택'), ...routes.map(r => h('option', { value: r }, r)));
  route.hidden = true; sel.onchange = () => { route.hidden = !sel.value.startsWith('online'); };
  const from = h('input', { type: 'date', 'aria-label': '시작일' }), to = h('input', { type: 'date', 'aria-label': '종료일' });
  const price = h('input', { type: 'number', min: '1', placeholder: '행사 단가(원)', size: 12 });
  const label = h('input', { type: 'text', placeholder: '행사명(예: 블프)', size: 14 });
  const msg = h('div', { class: 'muted' });
  const add = h('button', { onclick: () => {
    const o = opts.find(x => x.id === sel.value);
    const c = checkPromo({ scope: o?.scope, owner: o?.scope === 'online' ? route.value : o?.owner, key: o?.key, from: from.value, to: to.value, price: price.value, label: label.value });
    if (!c.ok) { msg.textContent = c.msg; msg.className = 'note bad'; return; }
    if (c.promo.scope === 'online' && !c.promo.owner) { msg.textContent = '온라인은 구매처도 고르세요'; msg.className = 'note bad'; return; }
    addPromo(state.decisions, c.promo); rebuild(); render();
  } }, '행사 추가');
  const list = promoList(state.decisions), now = state.outDate;
  const nameOf = p => { const o = opts.find(x => x.scope === p.scope && x.key === p.key && (p.scope === 'online' || x.owner === p.owner)); return (p.scope === 'online' ? `[온라인·${p.owner}] ` : '') + (o?.text.replace(/ \(단가.*$/, '') || p.key); };
  return h('div', { class: 'card' }, h('h3', {}, '🏷️ 행사·프로모션 (기간 + 할인가)'),
    h('p', { class: 'muted' }, '위탁사·공구는 발주일이, 온라인은 주문일이 기간 안이면 그 단가로 변환·정산합니다. 기간 밖이면 원래 기준 단가를 씁니다. 원본 발주통합·학습값은 바뀌지 않고, 이 화면의 입력은 이번 작업에만 적용돼요.'),
    h('div', { class: 'row' }, sel, route, from, h('span', {}, '~'), to, price, label, add), msg,
    list.length ? h('table', {}, h('thead', {}, h('tr', {}, ...['품목', '기간', '행사 단가', '행사명', '이번 발주일', ''].map(t => h('th', {}, t)))),
      h('tbody', {}, list.map(p => h('tr', {}, h('td', {}, nameOf(p)), h('td', {}, `${p.from} ~ ${p.to}`), h('td', { class: 'n' }, fmt(p.price)), h('td', {}, p.label),
        h('td', {}, p.scope === 'vendor' ? h('span', { class: `tag ${promoActive(p, now) ? 'ok' : 'warn'}` }, promoActive(p, now) ? '적용 중' : '기간 밖') : h('span', { class: 'muted' }, '주문일 기준')),
        h('td', {}, h('button', { class: 'ghost', onclick: () => { removePromo(state.decisions, p.id); rebuild(); render(); } }, '삭제')))))) : h('p', { class: 'muted' }, '등록된 행사 없음'));
}

function paneConvert(pane) {
  const P = state.plan;
  if (!P) { pane.append(h('div', { class: 'card' }, '변환할 파일이 없습니다.')); return; }
  const total = P.fileStats.filter(s => s.read != null && !['base', 'sample', 'duplicate'].includes(s.status));
  const read = total.reduce((a, s) => a + s.read, 0), conv = total.reduce((a, s) => a + s.converted, 0), held = total.reduce((a, s) => a + s.held, 0);
  pane.append(h('div', { class: 'card' }, h('h2', {}, '3. 분류·변환 확인'),
    h('div', { class: 'grid2' }, h('div', { class: 'stat' }, h('b', {}, fmt(read)), '읽은 행'), h('div', { class: 'stat' }, h('b', {}, fmt(conv)), '변환'),
      h('div', { class: 'stat' }, h('b', {}, fmt(held)), '보류')),
    h('p', { class: 'muted' }, `발주일 ${fromSerial(state.outDate).y}-${pad2(fromSerial(state.outDate).m)}-${pad2(fromSerial(state.outDate).d)} · ${P.week.month} ${P.week.week} (${P.week.source || '직접 지정'})`),
    h('h3', {}, '파일별'),
    h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['파일', '채널', '거래처', '읽음', '변환', '보류', '상태'].map(t => h('th', { class: ['읽음', '변환', '보류'].includes(t) ? 'n' : '' }, t)))),
      h('tbody', {}, P.fileStats.filter(s => !['base', 'sample'].includes(s.status)).map(s => h('tr', {}, h('td', {}, s.name), h('td', {}, s.channel || ''), h('td', {}, s.vendor || ''),
        h('td', { class: 'n' }, s.read == null ? '미확정' : fmt(s.read)), h('td', { class: 'n' }, fmt(s.converted)), h('td', { class: 'n' }, fmt(s.held)),
        h('td', {}, h('span', { class: `tag ${s.status === 'ok' ? 'ok' : 'warn'}` }, { ok: '정상', duplicate: '중복', 'held-file': '거래처 확인', unclassified: '분류 불가', skipped: '제외' }[s.status] || s.status), s.note ? h('div', { class: 'muted' }, s.note) : null, s.diag?.length ? h('ul', { class: 'muted' }, s.diag.map(t => h('li', {}, t))) : null, (() => { const pf = state.files.find(f => f.parsed.hash === s.hash)?.parsed; return pf?.check?.items.length ? h('ul', { class: 'muted' }, checkLines(pf).slice(1).map(t => h('li', {}, t))) : null; })()))))))));
  const chRows = CHANNELS.map(ch => h('tr', {}, h('td', {}, ch), h('td', { class: 'n' }, fmt(P.stats.perChannel[ch].rows)), h('td', { class: 'n' }, fmt(P.stats.perChannel[ch].qty)),
    h('td', { class: 'n' }, fmt(P.stats.perChannel[ch].pcs)), h('td', { class: 'n' }, fmt(P.holds.filter(x => x.channel === ch).length))));
  pane.append(h('div', { class: 'card' }, h('h3', {}, '채널별'), h('table', {}, h('thead', {}, h('tr', {}, ...['채널', '행', '수량', '수량(알)', '보류'].map((t, i) => h('th', { class: i ? 'n' : '' }, t)))), h('tbody', {}, chRows)),
    h('details', {}, h('summary', {}, `품목별 수량 (${P.stats.perItem.length}종)`),
      h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['채널', '상세상품', '행', '수량', '수량(알)'].map((t, i) => h('th', { class: i > 1 ? 'n' : '' }, t)))),
        h('tbody', {}, P.stats.perItem.map(i => h('tr', {}, h('td', {}, i.channel), h('td', {}, i.detail), h('td', { class: 'n' }, i.rows), h('td', { class: 'n' }, fmt(i.qty)), h('td', { class: 'n' }, fmt(i.pcs))))))))));
  if (P.warnings.length) pane.append(h('div', { class: 'card' }, h('h3', {}, `경고 ${P.warnings.length}건`), h('ul', {}, P.warnings.slice(0, 60).map(w => h('li', {}, w))),
    P.warnings.length > 60 ? h('p', { class: 'muted' }, `… 외 ${P.warnings.length - 60}건`) : null));
  pane.append(eventPriceCard());
  pane.append(h('div', { class: 'row' }, h('button', { onclick: () => { state.step = P.holds.length ? 'holds' : 'export'; render(); } }, P.holds.length ? `보류 ${P.holds.length}건 확인하기` : '발주통합 만들기로')));
}

// 행사가 입력: 카페24 CSV에는 행사·쿠폰 정보가 없어 사람이 구매처·품목별 개당 판매가를 알려 주면 그 값으로 판매가·정산가를 만든다.
function eventPriceCard() {
  const P = state.plan, ev = state.decisions.eventPrice ??= {};
  const items = new Map();
  for (const r of P.rows.온라인) {
    const key = `${r.구매처}|${squash(String(r.상세상품).replace(/^\[[^\]]+\]/, ''))}`;
    const it = items.get(key) || items.set(key, { key, route: r.구매처, detail: r.상세상품, rows: 0, paid: [] }).get(key);
    it.rows++; if (r._event) it.paid.push(r._event.paidSale / r.수량); else if (r.판매가 != null) it.paid.push(r.판매가 / r.수량);
  }
  const list = [...items.values()].sort((a, b) => a.route.localeCompare(b.route, 'ko') || a.detail.localeCompare(b.detail, 'ko'));
  const sel = h('select', {}, h('option', { value: '' }, '구매처 · 상세상품 선택'),
    ...list.map(i => h('option', { value: i.key }, `${i.route} · ${i.detail} (${i.rows}행${i.paid.length ? `, 현재 개당 ${fmt(Math.round(i.paid[0]))}원` : ''})`)));
  const price = h('input', { type: 'number', min: '1', placeholder: '행사 개당 판매가(원)', size: 14 });
  const label = h('input', { type: 'text', placeholder: '행사명(예: 블프, 소식쿠폰)', size: 16 });
  const add = h('button', { class: 'ghost', onclick: () => {
    const u = Math.round(Number(price.value));
    if (!sel.value || !(u > 0)) { log('품목과 행사 개당 판매가를 입력하세요', true); return; }
    ev[sel.value] = { unit: u, label: label.value.trim() || '행사가' }; rebuild(); render();
  } }, '행사가 적용');
  const applied = Object.entries(ev);
  return h('div', { class: 'card' }, h('h3', {}, '행사가 입력(온라인, 선택)'),
    h('p', { class: 'muted' }, '카페24 CSV에는 행사·쿠폰이 반영된 정산 기준이 없습니다. 구매처·품목별로 행사 개당 판매가를 입력하면 그 구매처의 해당 품목 전 행에 판매가 = 개당 × 수량, 정산가 = 판매가 × (1−수수료율)을 적용하고 `행사` 열에 행사명을 기록합니다. 입력 근거는 사용자이며 최종 검증에 별도 표시됩니다. 입력하지 않으면 카페24 실결제금액을 씁니다.'),
    h('div', { class: 'row' }, sel, price, label, add),
    applied.length ? h('table', {}, h('thead', {}, h('tr', {}, ...['구매처 · 품목', '개당 판매가', '행사명', ''].map(t => h('th', {}, t)))),
      h('tbody', {}, applied.map(([k, v]) => h('tr', {}, h('td', {}, k.replace('|', ' · ')), h('td', { class: 'n' }, fmt(v.unit)), h('td', {}, v.label),
        h('td', {}, h('button', { class: 'ghost', onclick: () => { delete ev[k]; rebuild(); render(); } }, '삭제')))))) : h('p', { class: 'muted' }, '적용된 행사가 없음'));
}

function catalogFor(hold) {
  const st = state.plan.fileStats.find(s => s.hash === hold.fileHash);
  if (hold.channel === '온라인') return [...state.learn.online.entries.values()];
  const v = st?.vendor && [...state.learn.vendors.values()].find(x => x.name === st.vendor);
  return v ? [...v.entries.values()] : [];
}

// 쉬운 말 설명 박스: 무슨 일 / 왜 문제 / 어떻게 하면 되는지 + 원문(접힘)
function plainBox(ex, raw) {
  return h('div', {}, h('div', {}, h('b', {}, ex.what)), ex.why ? h('div', { class: 'muted' }, ex.why) : null,
    h('div', {}, h('b', {}, '👉 '), ex.todo),
    raw ? h('details', {}, h('summary', { class: 'muted' }, '원문 보기'), h('div', { class: 'muted' }, raw)) : null);
}

// 바로 고치기 입력칸: 값을 넣고 [적용]을 누르면 엑셀 없이 이 화면에서 곧바로 반영된다.
function fixBox(x, fk, after) {
  const inp = h('input', { type: 'number', step: fk.type === 'fee' ? '0.1' : '1', min: '0', placeholder: `${fk.label}(${fk.unit})`, 'aria-label': `${fk.label} 입력` });
  const msg = h('div', { class: 'muted' }, fk.hint + (fk.type === 'fee' && fk.route ? ` — 대상: ${fk.route}` : ''));
  const btn = h('button', { onclick: () => {
    const c = checkFix(fk, inp.value);
    if (!c.ok) { msg.textContent = c.msg; msg.className = 'note bad'; return; }
    setFix(state.decisions, x, fk, c.value);
    log(`${fk.label} 직접 입력 적용`);
    rebuild(); render(); if (after) after();
  } }, '적용');
  return h('div', { class: 'fixbox' }, h('b', {}, '✏️ 바로 고치기 '), inp, ' ', btn, msg);
}

// 직접 입력한 값 목록(되돌리기). 입력 값은 파일에 저장되지 않고 이 화면에서만 적용된다.
function fixedCard() {
  const fx = state.decisions.fix || {};
  const ids = Object.keys(fx);
  if (!ids.length) return null;
  const name = k => k.startsWith('fee|') ? `수수료율 ${(fx[k].rate * 100).toFixed(1)}% — ${k.slice(4) || '(판매처 비어 있음)'}`
    : Object.entries(fx[k]).map(([a, v]) => `${{ qty: '수량', pay: '결제금액', price: '단가' }[a] || a} ${v}`).join(', ') + ` — 주문서 위치 ${k.split(':').pop()}행`;
  return h('div', { class: 'card' }, h('h3', {}, `✏️ 화면에서 직접 입력한 값 ${ids.length}건`),
    h('p', { class: 'muted' }, '원본 파일은 바뀌지 않아요. 잘못 넣었으면 되돌리기를 누르세요. 입력한 값은 결과 파일의 비고(메모)와 최종 검증의 "확인" 근거에 남아요.'),
    h('ul', {}, ids.map(k => h('li', {}, name(k), ' ', h('button', { class: 'ghost', onclick: () => { clearFix(state.decisions, k); rebuild(); render(); } }, '되돌리기')))));
}

// ── 구성 나누기(세트 한 줄 → 여러 품목) + 신제품 직접 추가 ───────────────
const newEntries = () => Object.values(state.decisions.newItems || {}).map(n => toEntry(n));
const allKeys = () => new Set([...state.learn.online.entries.keys(), ...[...state.learn.vendors.values()].flatMap(v => [...v.entries.keys()]), ...Object.keys(state.decisions.newItems || {})]);
const allProducts = () => [...new Set([...state.learn.online.entries.values(), ...[...state.learn.vendors.values()].flatMap(v => [...v.entries.values()]), ...newEntries()].map(e => e.product).filter(Boolean))].sort();

function compBox(x) {
  const comps = (() => { const a = parseComposition(x.option); return a.length ? a : parseComposition(x.item); })();
  const isSet = /복수 품목|세트|쇼핑백이 함께|옵션에 상세상품 열거|세트\(\+\)/.test(x.reason);
  if (!comps.length && !isSet) return null;
  const freshSlots = !state.slots[x.id];
  const slots = state.slots[x.id] ??= (comps.length ? comps : [{}, {}]).map(() => ({ key: '', mult: 1 }));
  const cat = [...catalogFor(x), ...newEntries()];
  const bulk = /벌크/.test(x.item || '');
  // 칸 이름(예: 블랙20)과 이름·수량이 같은 품목이 딱 하나면 자동으로 채움(여러 개거나 없으면 사용자가 고름)
  if (freshSlots && comps.length) {
    comps.forEach((c, i) => {
      if (!slots[i]) return;
      if (c.n == null) { // 수량 표기가 없는 칸(예: 꿀유자차): 칸 이름에 품목 이름(유자차)이 들어 있는 같은 종류 품목이 하나뿐이면 선택
        const cn = squash(c.name);
        const hs = cat.filter(e => !e._new && !e.irregular && !!e.bulk === bulk && e.core && cn.includes(squash(e.core)));
        if (hs.length === 1) slots[i].key = hs[0].key;
        return;
      }
      const want = squash(bulk ? `벌크-${c.n}${c.name}` : `${c.name}${c.n}개입`);
      const hit = cat.filter(e => !e._new && squash(e.sans || e.detail || '') === want);
      if (hit.length === 1) slots[i].key = hit[0].key;
    });
    if (multiReady(slots)) setTimeout(() => { if (state.slots[x.id] === slots) apply(); }, 0);
  }
  // 구성(칸 이름)이 없는 보류: 옵션 문구의 종류·개수(예: '헤이즐넛 (30개입)', '[벌크] 블랙 100개')와 맞는 품목이 하나면 칸 1에 미리 선택
  if (freshSlots && !comps.length && slots[0] && !slots[0].key) {
    const ov = String(x.option || ''); const fo = features(ov.includes('=') ? ov.split('=').slice(1).join('=') : ov);
    if (fo.cores.length === 1 && fo.counts.length) {
      const N = Math.max(...fo.counts), b = fo.bulk || bulk;
      const hs = cat.filter(e => !e._new && !e.irregular && !!e.bulk === b && e.units === N && squash(e.core || '') === squash(fo.cores[0]));
      if (hs.length === 1) slots[0].key = hs[0].key;
    }
  }
  const same = state.plan.holds.filter(y => y.kind === 'row' && y.id !== x.id && !(x.orderNo && y.orderNo === x.orderNo) && y.channel === x.channel && y.item === x.item && (y.option || '') === (x.option || '') && !state.decisions.multi[y.id]);
  const applyAll = state.applySame !== false;
  // 모든 칸을 고르면 자동 적용 → 이 보류는 목록에서 사라지고 '완료' 카드로 옮겨진다
  const apply = () => {
    if (!multiReady(slots)) return false;
    const targets = [x, ...(applyAll ? same : [])];
    for (const t of targets) {
      state.decisions.multi[t.id] = slots.map(sl => ({ key: sl.key, mult: sl.mult }));
      state.multiInfo[t.id] = { file: t.file, where: `${t.src?.sheet ? t.src.sheet + ' ' : ''}${t.src?.row ?? ''}행`, item: t.item, text: slots.map(sl => `${cat.find(e => e.key === sl.key)?.detail || sl.key}${sl.mult > 1 ? '×' + sl.mult : ''}`).join(' + ') };
    }
    log(`구성 직접 지정 ${slots.length}품목 적용 — ${targets.length}건 보류 해소`);
    rebuild(); render(); return true;
  };
  const rerender = () => { if (!apply()) render(); };
  // 드롭다운 정렬: 칸 이름(블랙20)이나 주문 문구와 비슷한 품목(이름·입수·벌크 여부)을 위로 올림(나머지는 원래 순서)
  const hint = squash(`${x.option || ''} ${x.item || ''}`);
  const hintNums = new Set(hint.match(/\d+/g) || []);
  const scoreOf = (e, c) => {
    const core = squash(e.core || '');
    const name = c ? squash(c.name) : '';
    let s = 0;
    if (core && name) { if (core === name) s += 100; else if (core.includes(name) || name.includes(core)) s += 50; }
    else if (core && hint.includes(core)) s += 40;
    if (c && c.n != null && e.units === c.n) s += 20;
    if (e.units && hintNums.has(String(e.units))) s += 10;
    if (!!e.bulk === bulk) s += 5;
    return s;
  };
  const sortedCat = i => cat.map((e, k) => ({ e, k, s: scoreOf(e, comps[i]) })).sort((p, q) => q.s - p.s || p.k - q.k).map(o => o.e);
  const rows = slots.map((sl, i) => {
    const sel = h('select', { 'aria-label': `구성 ${i + 1} 품목`, onchange: e => { sl.key = e.target.value; rerender(); } },
      h('option', { value: '' }, '품목 고르기…'), ...sortedCat(i).map(e => h('option', { value: e.key, selected: e.key === sl.key }, `${e._new ? '🆕 ' : ''}${e.detail}`)));
    const mult = h('input', { type: 'number', min: '1', step: '1', value: String(sl.mult), 'aria-label': `구성 ${i + 1} 배수`, onchange: e => { sl.mult = Math.max(1, Math.round(+e.target.value || 1)); rerender(); } });
    const draft = state.newDraft?.id === x.id && state.newDraft.slot === i ? newItemForm(x, i, slots, rerender) : null;
    return h('div', { class: 'compslot' }, h('b', {}, `칸 ${i + 1}`), comps[i] ? h('span', { class: 'muted' }, ` (${comps[i].text})`) : null, ' ', sel, ' ', h('span', { class: 'muted' }, '× '), mult,
      ' ', h('button', { class: 'ghost', onclick: () => { state.newDraft = { id: x.id, slot: i, ...suggestItem(comps[i] || { name: '' }, { bulk, known: cat }) }; rerender(); } }, '➕ 목록에 없는 새 품목 추가'), draft);
  });
  const chosen = slots.filter(sl => sl.key).length;
  return h('details', { open: true, class: 'fixbox' }, h('summary', {}, h('b', {}, `🧩 구성 나누기: ${slots.length}칸에 품목을 하나씩 고르세요`), h('span', { class: `tag ${chosen === slots.length ? 'ok' : 'warn'}` }, ` ${chosen}/${slots.length}칸 선택`)),
    h('div', { class: 'muted' }, '각 칸이 발주통합의 한 줄이 돼요. "× 숫자"는 주문 수량에 곱하는 개수예요(대부분 1, 바꾸려면 품목을 고르기 전에 먼저 입력). 모든 칸을 고르면 자동으로 적용되고 이 보류는 사라져요.'),
    same.length ? h('label', { class: 'muted' }, h('input', { type: 'checkbox', checked: applyAll, onchange: e => { state.applySame = e.target.checked; render(); } }), ` 상품·옵션이 같은 다른 보류 ${same.length}건에도 함께 적용`) : null,
    ...rows,
    h('div', { class: 'row' },
      h('button', { class: 'ghost', onclick: () => { slots.push({ key: '', mult: 1 }); render(); } }, '칸 추가'),
      slots.length > 2 ? h('button', { class: 'ghost', onclick: () => { slots.pop(); rerender(); } }, '칸 삭제') : null));
}

// 구성 지정이 끝나 보류에서 빠진 건 목록(확인·되돌리기)
function multiDoneCard() {
  const ids = Object.keys(state.decisions.multi).filter(id => state.multiInfo[id]);
  if (!ids.length) return null;
  return h('div', { class: 'card' }, h('h3', {}, `✅ 구성 지정 완료 ${ids.length}건 — 보류에서 빠졌어요`),
    h('ul', {}, ids.map(id => { const m = state.multiInfo[id]; return h('li', {}, `${m.file} ${m.where}: ${m.text} `, h('button', { class: 'ghost', onclick: () => { delete state.decisions.multi[id]; delete state.multiInfo[id]; log('구성 지정 되돌림'); rebuild(); render(); } }, '되돌리기')); })));
}

function newItemForm(x, slot, slots, done) {
  const d = state.newDraft;
  const f = {
    sans: h('input', { type: 'text', value: d.sans, size: 16, 'aria-label': '상세상품명' }),
    product: h('input', { type: 'text', value: d.product, size: 12, list: 'product-list', 'aria-label': '제품명' }),
    units: h('input', { type: 'number', min: '1', value: String(d.units), 'aria-label': '입수' }),
    price: h('input', { type: 'number', min: '1', value: String(d.price ?? ''), placeholder: '위탁사만(선택)', 'aria-label': '단가' }),
  };
  const msg = h('div', { class: 'muted' }, '발주DB에 없는 신제품이에요. 이름은 기존 품목처럼 "벌크-20블랙"(벌크) 또는 "블랙20개입"(박스)로 쓰세요. "벌크-"로 시작하면 벌크로 처리돼요.');
  const dl = h('datalist', { id: 'product-list' }, ...allProducts().map(p => h('option', { value: p })));
  return h('div', { class: 'newitem' }, dl, h('b', {}, '🆕 새 품목 추가 '),
    h('label', { class: 'f' }, '상세상품명', f.sans), h('label', { class: 'f' }, '제품명', f.product), h('label', { class: 'f' }, '입수(낱개)', f.units),
    h('label', { class: 'f' }, '단가(원)', f.price), msg,
    h('button', { onclick: () => {
      const c = checkNewItem({ sans: f.sans.value, product: f.product.value, units: f.units.value, price: f.price.value }, allKeys());
      if (!c.ok) { msg.textContent = c.msg; msg.className = 'note bad'; return; }
      state.decisions.newItems[c.item.key] = c.item; slots[slot].key = c.item.key; state.newDraft = null;
      log(`신규 품목 추가: ${c.item.sans}`); (done || render)();
    } }, '추가하고 이 칸에 넣기'), ' ', h('button', { class: 'ghost', onclick: () => { state.newDraft = null; render(); } }, '취소'));
}

// 직접 추가한 신규 품목 목록(삭제하면 이 품목을 쓰던 지정도 함께 풀림)
function newItemsCard() {
  const items = Object.values(state.decisions.newItems || {});
  if (!items.length) return null;
  const used = k => Object.values(state.decisions.multi).some(sl => sl.some(s => s.key === k)) || Object.values(state.decisions.manual).includes(k);
  return h('div', { class: 'card' }, h('h3', {}, `🆕 화면에서 추가한 신규 품목 ${items.length}건`),
    h('p', { class: 'muted' }, '발주DB 파일에는 저장되지 않아요. 이번 작업에서만 쓰이고, 결과 파일 비고에 "신규 품목 직접 추가"로 남아요. 발주DB에 정식 등록하면 다음부터 자동 인식돼요.'),
    h('ul', {}, items.map(n => h('li', {}, `${n.sans} · 제품명 ${n.product} · 입수 ${n.units} · ${n.bulk ? '벌크' : '박스'}${n.price ? ` · 단가 ${n.price}원` : ''}${used(n.key) ? ' (사용 중)' : ''} `,
      h('button', { class: 'ghost', onclick: () => {
        delete state.decisions.newItems[n.key];
        for (const [id, sl] of Object.entries(state.decisions.multi)) if (sl.some(s => s.key === n.key)) delete state.decisions.multi[id];
        for (const [id, k] of Object.entries(state.decisions.manual)) if (k === n.key) delete state.decisions.manual[id];
        for (const sl of Object.values(state.slots)) for (const s of sl) if (s.key === n.key) s.key = '';
        rebuild(); render();
      } }, '삭제')))));
}

// 보류 한 줄(상품명·옵션·수량·파일 입수)과 목록의 품목을 대조해 비슷한 순으로 정렬하고, 근거가 분명하면 best 로 돌려준다.
function rankCat(x, cat) {
  const f = features(`${x.item || ''} ${x.option || ''}`);
  const nums = [...f.counts, ...(f.bulkN ? [f.bulkN] : [])];
  const hint = Number(x.unitsHint) || null, qty = Number(x.qty) || 0;
  const scored = cat.map((e, k) => {
    let s = 0;
    if (e.core && f.cores.includes(e.core)) s += 100;
    if (!!e.bulk === !!f.bulk) s += 5; else s -= 20;
    if (e.units && nums.includes(e.units)) s += 30;
    if (hint && e.units && (hint === e.units || (qty > 0 && hint === qty * e.units))) s += 30;
    return { e, k, s };
  }).sort((p, q) => q.s - p.s || p.k - q.k);
  const top = scored[0], second = scored[1];
  const best = top && top.s >= 130 && (!second || second.s < top.s) && f.cores.length === 1 && !f.gift && !f.plus ? top.e : null;
  return { list: scored.map(o => o.e), best };
}

function paneHolds(pane) {
  const P = state.plan;
  pane.append(h('div', { class: 'card' }, h('h2', {}, '4. 보류 처리'),
    h('p', { class: 'muted' }, '세트·사은품·복수 품목·입수 충돌·이력 없는 품목은 자동 변환하지 않습니다. 직접 지정하거나 제안을 승인하면 즉시 반영됩니다.')));
  const fc = fixedCard(); if (fc) pane.append(fc);
  const nc = newItemsCard(); if (nc) pane.append(nc);
  const mc = multiDoneCard(); if (mc) pane.append(mc);
  if (!P.holds.length) { pane.append(h('div', { class: 'note ok' }, '✅ 보류 처리 완료 — 보류 건이 없습니다. 발주통합을 만들 수 있습니다.')); pane.append(h('button', { onclick: () => { state.step = 'export'; render(); } }, '다음: 발주통합 만들기')); return; }
  const rows = P.holds.map(x => {
    const act = h('td', {});
    if (x.kind === 'row' && state.learn) {
      const cat = [...catalogFor(x), ...newEntries()];
      const cb = compBox(x); if (cb) act.append(cb);
      const rk = rankCat(x, cat);
      if (cat.length) act.append(h('select', { onchange: e => { if (e.target.value) { state.decisions.manual[x.id] = e.target.value; rebuild(); render(); } } },
        h('option', { value: '' }, '품목 한 가지로 지정…'), ...rk.list.map(e => h('option', { value: e.key, selected: rk.best === e }, `${e._new ? '🆕 ' : ''}${e.detail}`))));
      // 상품·수량·입수가 목록의 품목 하나와 분명히 맞으면 자동으로 지정
      if (rk.best && !(state.autoPicked ??= {})[x.id] && !state.decisions.manual[x.id]) {
        state.autoPicked[x.id] = true;
        setTimeout(() => { state.decisions.manual[x.id] = rk.best.key; log(`품목 자동 지정: ${rk.best.detail} (상품·수량·입수 대조)`); rebuild(); render(); }, 0);
      }
      if (x.suggest) act.append(h('button', { class: 'ghost', onclick: () => { state.decisions.accept[x.id] = true; rebuild(); render(); } }, `제안 승인: ${x.suggest.sans}`));
    }
    const fk = fixKind(x);
    if (fk) act.append(fixBox(x, fk));
    if (x.kind !== 'capacity') {
      const why = h('input', { type: 'text', placeholder: '제외 사유', size: 12 });
      act.append(h('div', {}, why, h('button', { class: 'ghost', onclick: () => { const t = why.value.trim(); if (!t) { log('제외 사유를 입력하세요', true); return; } state.decisions.excludeRow[x.id] = t; rebuild(); render(); } }, '사유 남기고 제외')));
    }
    return h('tr', {}, h('td', {}, x.file), h('td', {}, x.channel || '-'), h('td', {}, `${x.src?.sheet ? x.src.sheet + ' ' : ''}${x.src?.row ?? ''}행`),
      h('td', {}, x.item, x.option ? h('div', { class: 'muted' }, x.option) : null), h('td', { class: 'n' }, x.qty ?? ''), h('td', { class: 'plain' }, plainBox(explainHold(x.reason), x.reason)), act);
  });
  pane.append(h('div', { class: 'card' }, h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['파일', '채널', '위치', '상품', '수량', '무슨 일인가요?', '처리'].map(t => h('th', {}, t)))), h('tbody', {}, rows))),
    h('div', { class: 'row' }, h('button', { class: 'ghost', onclick: async () => download(await makeHoldXlsx(P.holds), `보류내역_${ymd6()}.xlsx`) }, '보류내역 엑셀 받기'),
      h('button', { onclick: () => { state.step = 'export'; render(); } }, '보류는 두고 계속(검토용으로 저장)'))));
}

function paneExport(pane) {
  const P = state.plan, L = state.learn;
  const d = fromSerial(state.outDate);
  const dateInput = h('input', { type: 'date', value: `${d.y}-${pad2(d.m)}-${pad2(d.d)}`, onchange: e => { const m = /^(\d+)-(\d+)-(\d+)$/.exec(e.target.value); if (m) { state.outDate = toSerial(+m[1], +m[2], +m[3]); state.weekOverride = null; rebuild(); render(); } } });
  const weekInput = h('input', { type: 'text', value: P.week.week, size: 6, onchange: e => { state.weekOverride = { month: P.week.month, week: e.target.value.trim(), source: '직접 지정' }; rebuild(); render(); } });
  const card = h('div', { class: 'card' }, h('h2', {}, '5. 발주통합 만들기'),
    h('div', { class: 'row' }, h('label', { class: 'f' }, '발주일', dateInput), h('label', { class: 'f' }, `주차(${P.week.month})`, weekInput),
      h('span', { class: 'muted' }, `주차 근거: ${P.week.source || '직접 지정'} — 틀리면 직접 고치세요`)),
    h('div', { class: 'grid2' }, ...CHANNELS.map(ch => h('div', { class: 'stat' }, h('b', {}, fmt(P.rows[ch].length)), `${ch} 입력 행 (기존 ${L.tabs[ch].existing}행 교체)`))));
  if (P.unread.length) {
    card.append(h('div', { class: 'note bad' }, h('b', {}, `읽지 못해 결과에서 빠진 파일 ${P.unread.length}개 — 정상본으로는 받을 수 없습니다.`),
      h('ul', {}, P.unread.map(u => h('li', {}, `${u.name}: ${u.note}`)))));
    card.append(h('label', {}, h('input', { type: 'checkbox', checked: state.allowPartial, onchange: e => { state.allowPartial = e.target.checked; render(); } }),
      ' 위 파일이 빠진 것을 확인했고, 검토용으로만 받겠습니다'));
  }
  if (P.review) card.append(h('div', { class: 'note warn' }, `${P.holds.length ? `보류 ${P.holds.length}건` : ''}${P.holds.length && P.unread.length ? ', ' : ''}${P.unread.length ? `빠진 파일 ${P.unread.length}개` : ''}가 있어 파일명에 '검토용'이 붙습니다.`));
  card.append(h('div', { class: 'note warn' }, '이 화면에서 받는 파일은 검토용입니다. 출고용 파일은 7단계 "출고 전 최종 검증"을 통과해야 받을 수 있습니다.'));
  const btn = h('button', { disabled: P.unread.length > 0 && !state.allowPartial, onclick: async () => {
    btn.disabled = true; log('발주통합 파일 작성 중…');
    try {
      const ok = await releasedOk();
      const name = `발주통합_${ymd6()}${ok ? '' : '_검토용'}${P.unread.length ? '_파일누락' : ''}.xlsx`;
      const res = ok ? { bytes: state.final.bytes.workbook, report: state.final.exportReport } : await exportWorkbook(L, P);
      state.exported = res; download(res.bytes, name);
      log(`저장: ${name} (변경 없는 파트 ${res.report.check.identicalParts}/${res.report.check.totalParts - 1} 동일${res.report.check.problems.length ? ', 점검 문제 ' + res.report.check.problems.length : ''})`, !!res.report.check.problems.length);
    } catch (e) { log(`내보내기 실패: ${e.message}`, true); state.exportError = e.message; }
    btn.disabled = false; render();
  } }, '발주통합 XLSX 다운로드');
  card.append(h('div', { class: 'row' }, btn));
  if (state.exportError) card.append(h('div', { class: 'note bad' }, state.exportError));
  if (state.exported) {
    const r = state.exported.report;
    const ext = Object.entries(r.tabs || {}).filter(([, v]) => v.extended > 0);
    if (ext.length) card.append(h('div', { class: 'note warn' }, `행 확장 적용: ${ext.map(([ch, v]) => `${ch} 탭 +${v.extended}행`).join(', ')} — 하단 요약표·피벗·다른 시트 참조를 함께 이동했습니다. 피벗 테이블은 열 때 새로 고침되며, 엑셀 데스크톱에서 열어 요약표와 피벗을 확인하세요(미확인).`));
    card.append(h('div', { class: `note ${r.check.problems.length ? 'bad' : 'ok'}` }, r.check.problems.length ? '자체 점검 문제: ' + r.check.problems.join(' / ') : `자체 점검 통과 — 다른 시트 ${r.check.identicalParts}개 파트는 원본과 동일, 3개 탭 행 수 일치. 엑셀에서 열면 전체 재계산이 실행됩니다.`));
    card.append(h('p', { class: 'muted' }, '피벗/요약표는 갱신되지 않습니다. 엑셀에서 새로고침하세요. 원본 파일은 변경하지 않았습니다.'));
    card.append(h('button', { class: 'ghost', onclick: () => { state.step = 'invoice'; render(); } }, '다음: 송장 출력용 엑셀'));
  }
  pane.append(card);
}

function paneInvoice(pane) {
  const P = state.plan;
  const inv = P.invoice;
  const set = (k, v) => { state.sender[k] = v; state.final = null; };
  const card = h('div', { class: 'card' }, h('h2', {}, '6. 송장 출력용 엑셀 (롯데 B-type[지정송하인])'),
    h('p', { class: 'muted' }, '송하인 정보는 저장하지 않습니다. 송장 샘플 xlsx를 함께 끌어다 놓으면 자동으로 채워집니다.'),
    h('div', { class: 'grid2' },
      ...[['name', '보내는 사람'], ['phone', '전화번호'], ['zip', '우편번호'], ['addr', '주소']].map(([k, label]) =>
        h('label', { class: 'f' }, label, h('input', { type: 'text', value: state.sender[k] || '', oninput: e => set(k, e.target.value) })))),
    h('div', { class: 'row' }, ...CHANNELS.map(ch => h('label', {}, h('input', { type: 'checkbox', checked: state.invoiceChannels.includes(ch), onchange: e => {
      state.invoiceChannels = e.target.checked ? [...new Set([...state.invoiceChannels, ch])] : state.invoiceChannels.filter(c => c !== ch); rebuild(); render(); } }), ` ${ch}`)),
      h('label', {}, h('input', { type: 'checkbox', checked: state.mergeSamePerson, onchange: e => { state.mergeSamePerson = e.target.checked; rebuild(); render(); } }), ' 같은 수령인·주소는 한 송장으로 합포장')),
    h('div', { class: 'grid2' }, h('div', { class: 'stat' }, h('b', {}, fmt(inv.count)), '송장 건수'), h('div', { class: 'stat' }, h('b', {}, fmt(inv.candidates)), '합포장 후보(수령인 동일)'),
      h('div', { class: 'stat' }, h('b', {}, fmt(inv.skippedCourier)), '롯데택배 아님(제외)')));
  if (!state.sender.phone) card.append(h('div', { class: 'note warn' }, '송하인 전화번호가 비어 있습니다. 입력하거나 송장 샘플을 투입하세요.'));
  card.append(h('div', { class: 'note bad' }, P.review ? '검토용 상태입니다(보류·빠진 파일 있음). 이 송장 파일은 실제 출고에 쓰지 마세요.' : '최종 검증(7단계) 통과 전의 송장 파일은 검토용입니다. 실제 출고에 쓰지 마세요.'));
  if (inv.confirm.length || inv.invoices.some(v => v.acked)) card.append(confirmList(inv));
  card.append(h('div', { class: 'row' }, h('button', { disabled: !inv.count, onclick: async () => {
    const ok = await releasedOk();
    const bytes = ok ? state.final.bytes.invoice : await makeInvoiceXlsx(inv.invoices, state.sender);
    download(bytes, `송장_B-type_${ymd6()}${ok ? '' : '_검토용'}.xlsx`); state.invoiceDone = true; log(`송장 파일 저장: ${inv.count}건${ok ? '' : ' (검토용)'}`); render();
  } }, '송장 XLSX 다운로드'), h('button', { class: 'ghost', onclick: () => { state.step = 'final'; render(); } }, '다음: 출고 전 최종 검증')));
  const prev = inv.invoices.slice(0, 8);
  card.append(h('h3', {}, '미리보기(상위 8건, 이름은 마스킹)'),
    h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['받는사람', '우편번호', '상품명1'].map(t => h('th', {}, t)))),
      h('tbody', {}, prev.map(v => h('tr', {}, h('td', {}, v.recipient.slice(0, 1) + '*'.repeat(Math.max(0, v.recipient.length - 1))), h('td', {}, v.zip), h('td', {}, v.product)))))));
  pane.append(card);
}

// ── 출고 전 최종 검증 ─────────────────────────────
const ctxNow = () => ({ decisions: state.decisions, outDate: state.outDate, week: state.weekOverride, invoiceChannels: state.invoiceChannels, mergeSamePerson: state.mergeSamePerson,
  approvals: state.approvals, packAck: state.packAck, shipped: state.shipped, sender: state.sender });

// 통과한 검증이 지금 입력·결정·설정과 같은 회차인지 다시 확인(화면 상태만 믿지 않는다)
async function releasedOk() {
  const F = state.final;
  if (!F || F.result.status !== 'pass' || F.plan !== state.plan) return false;
  return (await makeFingerprint(state.files.map(f => f.parsed), ctxNow())) === F.fingerprint;
}

async function runFinalNow() {
  state.busy = 'final'; state.finalError = null; state.final = null; state.allowReview = false; render();
  try {
    const E = eff();
    const r = await runFinal({ learn: E.learn, plan: state.plan, files: E.files, ctx: ctxNow() });
    state.final = { ...r, plan: state.plan };
    log(`최종 검증: ${{ pass: '통과', review: '확인 필요', fail: '실패' }[r.result.status]} (송장 ${r.result.counts.invoices}건)`, r.result.status !== 'pass');
  } catch (e) { state.finalError = e.message; log(`최종 검증 오류: ${e.message}`, true); }
  state.busy = null; render();
}

function confirmList(inv) {
  const rows = inv.invoices.filter(v => v.confirm.length);
  return h('div', { class: 'note warn' }, h('b', {}, `담당자 확인 필요 송장 ${inv.confirm.length}건`),
    h('ul', {}, rows.map(v => h('li', {}, h('label', {}, h('input', { type: 'checkbox', checked: v.acked, onchange: e => { state.packAck[v.id] = e.target.checked; rebuild(); render(); } }),
      ` ${v.channel} · ${v.recipient.slice(0, 1)}${'*'.repeat(Math.max(0, v.recipient.length - 1))} · ${v.rows[0]._src.file} ${v.rows[0]._src.row}행 — ${v.confirm.join(' / ')} (확인함)`)))));
}

const TAG = { pass: ['통과', 'ok'], review: ['확인 필요', 'warn'], fail: ['실패', 'bad'] };
const tagOf = st => h('span', { class: `tag ${TAG[st][1]}` }, TAG[st][0]);

// 최종 검증 결과를 비전문가용으로 요약: 판정 한 줄 + 문제 종류별 "무슨 일 / 왜 / 어떻게"
function plainSummary(R) {
  const st = STATUS_PLAIN[R.status];
  const groups = groupProblems(R.checks);
  const head = R.status === 'pass' ? '모든 검사를 통과했어요. 출고용 파일을 받아도 됩니다.'
    : R.status === 'review' ? '사람이 확인해야 할 건이 있어요. 아래 내용을 보고 이상이 없으면 체크하세요.'
      : '맞지 않는 곳이 있어서 출고용 파일을 받을 수 없어요. 아래 "어떻게 하면 되나요?"를 따라 주세요.';
  return h('div', { class: `card note ${st.tone}` }, h('h2', {}, `${st.icon} ${st.label}`), h('p', {}, head),
    ...groups.map(g => h('div', { class: 'card' },
      h('h3', {}, `${g.level === 'fail' ? '❌' : '⚠️'} ${g.what}`, h('span', { class: 'muted' }, ` (${g.count}건)`)),
      g.why ? h('div', { class: 'muted' }, g.why) : null,
      h('div', {}, h('b', {}, '👉 어떻게 하면 되나요? '), g.todo),
      finalFix(g),
      g.examples.length ? h('details', {}, h('summary', { class: 'muted' }, `예시 보기(${g.examples.length}건)`),
        h('ul', {}, g.examples.map(e => h('li', { class: 'muted' }, `${e.place ? e.place + ' — ' : ''}${e.msg}`)))) : null)),
    h('p', { class: 'muted' }, '모르는 문구가 나오면 화면을 캡처해서 고환석 님께 알려 주세요. 아래 표는 자세한 내용(전문가용)입니다.'));
}

const STEP_IDS = { 1: 'files', 2: 'learn', 3: 'convert', 4: 'holds', 5: 'export', 6: 'invoice', 7: 'final' };
// 최종 검증 결과에서 바로 고칠 수 있는 항목에 [고치기] 입력/버튼을 붙인다. 고친 뒤 최종 검증을 자동으로 다시 돌린다.
function finalFix(g) {
  const redo = () => { state.final = null; runFinalNow(); };
  const box = (...kids) => h('div', { class: 'fixbox' }, h('b', {}, '✏️ 바로 고치기 '), ...kids);
  if (g.key === 'sender' || g.key === 'sender-phone') {
    const k = g.key === 'sender' ? 'name' : 'phone';
    const inp = h('input', { type: 'text', value: state.sender[k] || '', placeholder: k === 'name' ? '보내는 사람 이름' : '보내는 사람 전화번호(예: 010-1234-5678)', size: 24 });
    return box(inp, ' ', h('button', { onclick: () => { const v = inp.value.trim(); if (!v) { log('값을 입력하세요', true); return; } state.sender[k] = v; log('송하인 입력 적용'); rebuild(); render(); redo(); } }, '적용하고 다시 검증'));
  }
  if (g.key === 'invoice-confirm') {
    return box(h('button', { onclick: () => { for (const v of state.plan.invoice.invoices) if (v.confirm.length) state.packAck[v.id] = true; rebuild(); render(); redo(); } }, '목록을 눈으로 확인했어요 → 모두 확인함 체크'),
      h('span', { class: 'muted' }, ' 한 상자로 보내도 되는지 직접 보신 뒤에 누르세요.'));
  }
  if (g.key === 'approve-settle') return box(h('button', { onclick: () => { state.approvals.settlement = true; redo(); } }, '정산 기준 승인하고 다시 검증'));
  if (g.key === 'price-diff' || g.key === 'price-total') return box(h('button', { onclick: () => { state.approvals.priceDiff = true; redo(); } }, '단가 차이를 확인했어요 → 승인하고 다시 검증'));
  const m = /(\d)단계/.exec(g.fix || '');
  const to = m && STEP_IDS[m[1]];
  if (to && to !== 'final') return box(h('button', { class: 'ghost', onclick: () => { state.step = to; render(); } }, `${m[1]}단계로 이동해서 고치기`));
  return null;
}

function paneFinal(pane) {
  const P = state.plan, F = state.final;
  const card = h('div', { class: 'card' }, h('h2', {}, '7. 출고 전 최종 검증'),
    h('p', { class: 'muted' }, '화면 집계가 아니라 실제로 내보낼 발주통합·B-type·포장리스트 XLSX를 같은 회차로 만들어 다시 읽고, 원본·발주DB 기준과 대조합니다.'),
    h('div', { class: 'note warn' }, '출고 예정 건(운송장번호 미부여) 기준의 내부 대조입니다. 11/27 수작업본 등 실자료 대조와 롯데 업로드 접수는 확인하지 않았습니다. 포장리스트는 11/27 파일을 텍스트로만 확인한 근사 양식입니다.'));
  pane.append(card);
  if (P.unread.length || P.holds.length) card.append(h('div', { class: 'note bad' }, `읽지 못한 파일 ${P.unread.length}개, 보류 ${P.holds.length}건이 남아 있습니다. 검증은 실행되지만 통과할 수 없습니다.`));
  card.append(h('div', { class: 'row' },
    h('label', {}, h('input', { type: 'checkbox', checked: state.approvals.settlement, onchange: e => { state.approvals.settlement = e.target.checked; state.final = null; render(); } }),
      ' 정산 기준 승인: 파일에 단가가 없으면 발주DB 이력 단가(최빈값), 온라인은 학습 수수료율, 비교 허용오차 ±0.5원'),
    h('label', {}, h('input', { type: 'checkbox', checked: state.approvals.priceDiff, onchange: e => { state.approvals.priceDiff = e.target.checked; state.final = null; render(); } }),
      ' 파일 단가와 발주DB 단가가 다른 건을 확인했고 적용 단가를 인정함')));
  if (P.invoice.confirm.length) card.append(confirmList(P.invoice));
  card.append(h('div', { class: 'row' }, h('button', { disabled: state.busy === 'final', onclick: runFinalNow }, F ? '최종 검증 다시 실행' : '최종 검증 실행')));
  if (state.busy === 'final') card.append(h('progress'));
  if (state.finalError) card.append(h('div', { class: 'note bad' }, state.finalError));
  if (!F) { card.append(h('p', { class: 'muted' }, '입력 파일·보류 처리·합포장·송하인·승인 기준 중 하나라도 바뀌면 이전 통과는 즉시 해제되고, 세 파일을 같은 회차로 다시 만들어 검증합니다.')); return; }

  const R = F.result;
  pane.append(plainSummary(R));
  pane.append(h('div', { class: 'card' }, h('h3', {}, '종합 판정: ', tagOf(R.status), h('span', { class: 'muted' }, ` 회차 ${F.fp8} · ${R.kind}`)),
    h('div', { class: 'grid2' },
      h('div', { class: 'stat' }, h('b', {}, fmt(R.counts.invoices)), '송장(포장) 수'),
      h('div', { class: 'stat' }, h('b', {}, fmt(R.counts.eligibleRows)), '출고 확정 행(롯데택배)'),
      h('div', { class: 'stat' }, h('b', {}, fmt(R.counts.holds)), '보류(미포함)'),
      h('div', { class: 'stat' }, h('b', {}, fmt(Object.values(R.counts.courier).reduce((a, b) => a + b, 0))), '직접배송·타 택배(제외)')),
    h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['판정', '검증 항목', '실패', '확인 필요', '수정할 단계'].map(t => h('th', {}, t)))),
      h('tbody', {}, R.checks.map(c => h('tr', {}, h('td', {}, tagOf(c.status)), h('td', {}, PLAIN_CHECK[c.id]?.title || c.title), h('td', { class: 'n' }, c.items.filter(i => i.level === 'fail').length),
        h('td', { class: 'n' }, c.items.filter(i => i.level === 'review').length), h('td', {}, c.status === 'pass' ? '' : c.fix || ''))))))));

  const probs = R.checks.filter(c => c.items.some(i => i.level === 'fail' || i.level === 'review'));
  if (probs.length) pane.append(h('div', { class: 'card' }, h('h3', {}, '불일치·확인 목록(파일·행·수정할 단계)'),
    ...probs.map(c => h('details', { open: c.status === 'fail' }, h('summary', {}, tagOf(c.status), ` ${PLAIN_CHECK[c.id]?.title || c.title}`),
      h('ul', {}, c.items.filter(i => i.level !== 'info').slice(0, 100).map(i => h('li', {}, h('b', {}, i.level === 'fail' ? '실패 ' : '확인 '), explain(i.msg, i.level).what, h('span', { class: 'muted' }, ` (원문: ${i.msg})`), i.fix ? h('span', { class: 'muted' }, ` → ${i.fix}`) : null)),
        c.items.filter(i => i.level !== 'info').length > 100 ? h('li', { class: 'muted' }, `… 외 ${c.items.filter(i => i.level !== 'info').length - 100}건(대조표 파일에서 전체 확인)`) : null)))));

  pane.append(h('div', { class: 'card' }, h('h3', {}, '파일별 처리 건수'),
    h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['파일', '채널', '원본 유효 행', '변환(원본 행)', '발주통합 행', '보류', '사유 남긴 제외'].map((t, i) => h('th', { class: i > 1 ? 'n' : '' }, t)))),
      h('tbody', {}, R.fileTable.map(r => h('tr', {}, h('td', {}, r.name), h('td', {}, r.channel), h('td', { class: 'n' }, fmt(r.read)), h('td', { class: 'n' }, fmt(r.converted)),
        h('td', { class: 'n' }, fmt(r.outRows)), h('td', { class: 'n' }, fmt(r.held)), h('td', { class: 'n' }, fmt(r.excluded))))))),
    h('p', { class: 'muted' }, '주문 한 행이 여러 품목으로 나뉘면 "변환(원본 행)"보다 "발주통합 행"이 많을 수 있습니다. 행 수가 같아야 한다고 보지 않고 원본 행마다 변환·보류·제외 중 하나로 추적합니다.')));
  pane.append(h('div', { class: 'card' }, h('h3', {}, '채널별 처리'),
    h('table', {}, h('thead', {}, h('tr', {}, ...['채널', '발주통합 행', '수량', '정산가 합'].map((t, i) => h('th', { class: i ? 'n' : '' }, t)))),
      h('tbody', {}, CHANNELS.map(ch => h('tr', {}, h('td', {}, ch), h('td', { class: 'n' }, fmt(R.counts.channels[ch].rows)), h('td', { class: 'n' }, fmt(R.counts.channels[ch].qty)), h('td', { class: 'n' }, fmt(Math.round(R.counts.channels[ch].settle)))))))));
  pane.append(h('div', { class: 'card' }, h('h3', {}, `품목별 출고 수량 (${R.itemRows.length}종, 박스·벌크 별도)`),
    h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['품목', '계산', '발주통합', 'B-type', '포장 상품명', '포장 합계표', '일치'].map((t, i) => h('th', { class: i && i < 6 ? 'n' : '' }, t)))),
      h('tbody', {}, R.itemRows.map(r => h('tr', {}, h('td', {}, r.item), h('td', { class: 'n' }, r.plan), h('td', { class: 'n' }, r.workbook), h('td', { class: 'n' }, r.btype), h('td', { class: 'n' }, r.packingRows), h('td', { class: 'n' }, r.packing), h('td', {}, r.ok ? 'O' : 'X'))))))));
  if (R.settleDiffs.length) pane.append(h('div', { class: 'card' }, h('h3', {}, `정산가 근거 확인 ${R.settleDiffs.length}건`),
    h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['파일', '행', '품목', '적용', '파일 단가', 'DB 단가', '사유'].map(t => h('th', {}, t)))),
      h('tbody', {}, R.settleDiffs.slice(0, 100).map(d => h('tr', {}, h('td', {}, d.file), h('td', {}, `${d.row}행`), h('td', {}, d.item), h('td', { class: 'n' }, d.applied ?? ''), h('td', { class: 'n' }, d.fileUnit ?? ''), h('td', { class: 'n' }, d.dbUnit ?? ''), h('td', {}, d.reason))))))));

  const pass = R.status === 'pass';
  const dlCard = h('div', { class: 'card' }, h('h3', {}, pass ? '출고용 다운로드(같은 회차 3개 파일)' : '출고용 다운로드 차단'));
  if (!pass) dlCard.append(h('div', { class: 'note bad' }, '불일치·확인 필요·누락이 있어 출고용 파일은 받을 수 없습니다. 위 목록의 단계에서 고친 뒤 다시 검증하세요. 아래 체크 시 "검토용" 이름으로만 받을 수 있습니다.'),
    h('label', {}, h('input', { type: 'checkbox', checked: state.allowReview, onchange: e => { state.allowReview = e.target.checked; render(); } }), ' 검토용으로만 받겠습니다(출고에 쓰지 않음)'));
  const mk = (label, kind) => h('button', { disabled: !pass && !state.allowReview, onclick: async () => {
    const ok = await releasedOk();
    if (!ok && !state.allowReview) { log('최종 검증이 지금 상태와 맞지 않아 출고용 파일을 받을 수 없습니다. 다시 검증하세요.', true); return; }
    const suf = `${ok ? '' : '_검토용'}${P.unread.length ? '_파일누락' : ''}`;
    download(F.bytes[kind], { workbook: `발주통합_${ymd6()}${suf}.xlsx`, invoice: `송장_B-type_${ymd6()}${suf}.xlsx`, packing: `포장리스트_${ymd6()}${suf}.xlsx` }[kind]);
    log(`${label} 저장${ok ? '' : ' (검토용)'}`);
  } }, label);
  dlCard.append(h('div', { class: 'row' }, mk('발주통합 XLSX', 'workbook'), mk('송장 B-type XLSX', 'invoice'), mk('포장리스트 XLSX', 'packing'),
    h('button', { class: 'ghost', onclick: () => download(F.bytes.report, `최종검증_대조표_${ymd6()}.xlsx`) }, '검증 대조표 XLSX(마스킹)')));
  if (pass) dlCard.append(h('p', { class: 'muted' }, '대조표에는 원주문번호·품목·수량과 송장의 연결이 남습니다(받는사람은 마스킹). 이 파일은 PC에만 저장되며 어디에도 전송되지 않습니다.'),
    h('div', { class: 'row' }, h('button', { class: 'ghost', onclick: () => {
      for (const v of P.invoice.invoices) for (const r of v.rows) state.shipped.add(rowKey(r));
      log(`이 회차 ${P.invoice.count}건을 출고 완료로 표시(이 브라우저 탭 메모리에만 기록)`); rebuild(); render();
    } }, '이 회차를 출고 완료로 표시'),
      h('span', { class: 'muted' }, '표시 후 늦은 메일 파일을 추가하면 이미 출고한 행은 제외하고 추가분만 새 회차로 처리합니다. 전체를 다시 처리하지 않습니다.')));
  if (P.invoice.excluded.shipped) dlCard.append(h('p', { class: 'muted' }, `이미 출고한 ${P.invoice.excluded.shipped}행은 이번 회차 B-type·포장리스트에서 제외되었습니다.`));
  pane.append(dlCard);
}

render();
log('준비됨 — 파일을 끌어다 놓으세요');

// 버전 표시(상단 제목 옆). 마우스를 올리면 최근 변경 이력이 보인다.
{
  const el = document.getElementById('ver');
  if (el) { el.textContent = `${VERSION.no} · ${VERSION.date}`; el.title = CHANGES.map(c => `${c.no} ${c.date} ${c.note}`).join('\n'); }
  document.title = `발주통합 ${VERSION.no}`;
}
