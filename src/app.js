// 화면: 스튜디오식 단계 진행(파일 투입 → 학습 → 변환 → 보류 처리 → 발주통합 → 송장). 서버 전송·저장 없음.
import { learnWorkbook, CHANNELS } from './learn.js';
import { readInput } from './parse.js';
import { buildPlan } from './build.js';
import { exportWorkbook } from './export.js';
import { makeInvoiceXlsx, makeHoldXlsx } from './invoice.js';
import { toSerial, fromSerial, pad2 } from './util.js';
import { SETTINGS } from './settings.js';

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
];

const today = new Date();
const state = {
  step: 'files', busy: null,
  base: null, learn: null, learnError: null,
  files: [], plan: null,
  decisions: { vendor: {}, manual: {}, accept: {}, skipFile: {} },
  outDate: toSerial(today.getFullYear(), today.getMonth() + 1, today.getDate()),
  weekOverride: null,
  sender: { name: SETTINGS.senderName, phone: '', zip: '', addr: '' },
  invoiceChannels: [...CHANNELS], mergeSamePerson: false,
  exported: null, invoiceDone: false, allowPartial: false,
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

function rebuild() {
  if (!state.learn) { state.plan = null; return; }
  try {
    const yr = fromSerial(state.outDate).y;
    void yr;
    state.plan = buildPlan(state.learn, state.files.map(f => f.parsed), {
      outDate: state.outDate, week: state.weekOverride, decisions: state.decisions,
      invoiceChannels: state.invoiceChannels, mergeSamePerson: state.mergeSamePerson,
    });
    state.exported = null; state.invoiceDone = false; state.allowPartial = false;
  } catch (e) { state.plan = null; log(`변환 오류: ${e.message}`, true); }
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
  ({ files: paneFiles, learn: paneLearn, convert: paneConvert, holds: paneHolds, export: paneExport, invoice: paneInvoice })[state.step](pane);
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
    const td = h('td', {}, detail.map(d => h('div', {}, d)));
    if (stat?.status === 'held-file' && state.learn) {
      const sel = h('select', { onchange: e => { state.decisions.vendor[p.hash] = e.target.value; rebuild(); render(); } },
        h('option', { value: '' }, '거래처 직접 선택…'), ...[...state.learn.vendors.values()].map(v => h('option', { value: v.norm }, v.name)));
      td.append(sel);
    }
    return h('tr', {}, ...cells, td, h('td', {}, p.kind === 'base' ? '' : h('button', { class: 'danger', onclick: () => { state.files.splice(i, 1); rebuild(); render(); } }, '제거')));
  });
  pane.append(h('div', { class: 'card' }, h('div', { class: 'scroll' }, h('table', {},
    h('thead', {}, h('tr', {}, h('th', {}, '파일'), h('th', {}, '인식 결과'), h('th', { class: 'n' }, '행'), h('th', {}, '상세'), h('th', {}, ''))), h('tbody', {}, rows)))));
  if (state.base && !state.files.some(f => ['cafe24', 'vendor'].includes(f.parsed.kind))) pane.append(h('div', { class: 'note warn' }, '기준 파일은 읽었습니다. 카페24 CSV나 메일 발주서 XLSX를 더 끌어다 놓으세요.'));
  if (!state.base) pane.append(h('div', { class: 'note warn' }, '기준이 될 발주통합 XLSX(발주DB·상품마스터 시트 포함)가 아직 없습니다.'));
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
  const gg = [...L.vendors.values()].map(v => ({ v, ch: SETTINGS.gonggu.some(g => v.norm.includes(g.replace(/\s/g, ''))) ? '공구' : '위탁사' }));
  c.append(h('h3', {}, '거래처 구분 (설정: 공구 = ' + SETTINGS.gonggu.join(', ') + ')'),
    h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['거래처', '구분', '태그', '학습 품목', 'DB 행'].map(t => h('th', {}, t)))),
      h('tbody', {}, gg.map(({ v, ch }) => h('tr', {}, h('td', {}, v.name), h('td', {}, h('span', { class: `tag ${ch === '공구' ? 'warn' : ''}` }, ch), v.channel !== ch ? h('span', { class: 'muted' }, ` (DB에는 ${v.channel})`) : null),
        h('td', {}, v.tag ? `[${v.tag}]` : '-'), h('td', { class: 'n' }, v.entries.size), h('td', { class: 'n' }, fmt(v.rows))))))));
  c.append(h('p', { class: 'muted' }, '입력 영역: ' + CHANNELS.map(ch => `${ch} ${L.tabs[ch].dataStart}행~ (현재 ${L.tabs[ch].existing}행, 최대 ${Number.isFinite(L.tabs[ch].capacity) ? L.tabs[ch].capacity : '제한 없음'}행)`).join(' · ')));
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
        h('td', {}, h('span', { class: `tag ${s.status === 'ok' ? 'ok' : 'warn'}` }, { ok: '정상', duplicate: '중복', 'held-file': '거래처 확인', unclassified: '분류 불가', skipped: '제외' }[s.status] || s.status), s.note ? h('div', { class: 'muted' }, s.note) : null))))))));
  const chRows = CHANNELS.map(ch => h('tr', {}, h('td', {}, ch), h('td', { class: 'n' }, fmt(P.stats.perChannel[ch].rows)), h('td', { class: 'n' }, fmt(P.stats.perChannel[ch].qty)),
    h('td', { class: 'n' }, fmt(P.stats.perChannel[ch].pcs)), h('td', { class: 'n' }, fmt(P.holds.filter(x => x.channel === ch).length))));
  pane.append(h('div', { class: 'card' }, h('h3', {}, '채널별'), h('table', {}, h('thead', {}, h('tr', {}, ...['채널', '행', '수량', '수량(알)', '보류'].map((t, i) => h('th', { class: i ? 'n' : '' }, t)))), h('tbody', {}, chRows)),
    h('details', {}, h('summary', {}, `품목별 수량 (${P.stats.perItem.length}종)`),
      h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['채널', '상세상품', '행', '수량', '수량(알)'].map((t, i) => h('th', { class: i > 1 ? 'n' : '' }, t)))),
        h('tbody', {}, P.stats.perItem.map(i => h('tr', {}, h('td', {}, i.channel), h('td', {}, i.detail), h('td', { class: 'n' }, i.rows), h('td', { class: 'n' }, fmt(i.qty)), h('td', { class: 'n' }, fmt(i.pcs))))))))));
  if (P.warnings.length) pane.append(h('div', { class: 'card' }, h('h3', {}, `경고 ${P.warnings.length}건`), h('ul', {}, P.warnings.slice(0, 60).map(w => h('li', {}, w))),
    P.warnings.length > 60 ? h('p', { class: 'muted' }, `… 외 ${P.warnings.length - 60}건`) : null));
  pane.append(h('div', { class: 'row' }, h('button', { onclick: () => { state.step = P.holds.length ? 'holds' : 'export'; render(); } }, P.holds.length ? `보류 ${P.holds.length}건 확인하기` : '발주통합 만들기로')));
}

function catalogFor(hold) {
  const st = state.plan.fileStats.find(s => s.hash === hold.fileHash);
  if (hold.channel === '온라인') return [...state.learn.online.entries.values()];
  const v = st?.vendor && [...state.learn.vendors.values()].find(x => x.name === st.vendor);
  return v ? [...v.entries.values()] : [];
}

function paneHolds(pane) {
  const P = state.plan;
  pane.append(h('div', { class: 'card' }, h('h2', {}, '4. 보류 처리'),
    h('p', { class: 'muted' }, '세트·사은품·복수 품목·입수 충돌·이력 없는 품목은 자동 변환하지 않습니다. 직접 지정하거나 제안을 승인하면 즉시 반영됩니다.')));
  if (!P.holds.length) { pane.append(h('div', { class: 'note ok' }, '보류 건이 없습니다. 발주통합을 만들 수 있습니다.')); pane.append(h('button', { onclick: () => { state.step = 'export'; render(); } }, '다음: 발주통합 만들기')); return; }
  const rows = P.holds.map(x => {
    const act = h('td', {});
    if (x.kind === 'row' && state.learn) {
      const cat = catalogFor(x);
      if (cat.length) act.append(h('select', { onchange: e => { if (e.target.value) { state.decisions.manual[x.id] = e.target.value; rebuild(); render(); } } },
        h('option', { value: '' }, '품목 직접 지정…'), ...cat.map(e => h('option', { value: e.key }, e.detail))));
      if (x.suggest) act.append(h('button', { class: 'ghost', onclick: () => { state.decisions.accept[x.id] = true; rebuild(); render(); } }, `제안 승인: ${x.suggest.sans}`));
    }
    return h('tr', {}, h('td', {}, x.file), h('td', {}, x.channel || '-'), h('td', {}, `${x.src?.sheet ? x.src.sheet + ' ' : ''}${x.src?.row ?? ''}행`),
      h('td', {}, x.item, x.option ? h('div', { class: 'muted' }, x.option) : null), h('td', { class: 'n' }, x.qty ?? ''), h('td', {}, x.reason), act);
  });
  pane.append(h('div', { class: 'card' }, h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['파일', '채널', '위치', '상품', '수량', '사유', '처리'].map(t => h('th', {}, t)))), h('tbody', {}, rows))),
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
  const btn = h('button', { disabled: P.unread.length > 0 && !state.allowPartial, onclick: async () => {
    btn.disabled = true; log('발주통합 파일 작성 중…');
    try {
      const name = `발주통합_${ymd6()}${P.review ? '_검토용' : ''}${P.unread.length ? '_파일누락' : ''}.xlsx`;
      const res = await exportWorkbook(L, P);
      state.exported = res; download(res.bytes, name);
      log(`저장: ${name} (변경 없는 파트 ${res.report.check.identicalParts}/${res.report.check.totalParts - 1} 동일${res.report.check.problems.length ? ', 점검 문제 ' + res.report.check.problems.length : ''})`, !!res.report.check.problems.length);
    } catch (e) { log(`내보내기 실패: ${e.message}`, true); state.exportError = e.message; }
    btn.disabled = false; render();
  } }, '발주통합 XLSX 다운로드');
  card.append(h('div', { class: 'row' }, btn));
  if (state.exportError) card.append(h('div', { class: 'note bad' }, state.exportError));
  if (state.exported) {
    const r = state.exported.report;
    card.append(h('div', { class: `note ${r.check.problems.length ? 'bad' : 'ok'}` }, r.check.problems.length ? '자체 점검 문제: ' + r.check.problems.join(' / ') : `자체 점검 통과 — 다른 시트 ${r.check.identicalParts}개 파트는 원본과 동일, 3개 탭 행 수 일치. 엑셀에서 열면 전체 재계산이 실행됩니다.`));
    card.append(h('p', { class: 'muted' }, '피벗/요약표는 갱신되지 않습니다. 엑셀에서 새로고침하세요. 원본 파일은 변경하지 않았습니다.'));
    card.append(h('button', { class: 'ghost', onclick: () => { state.step = 'invoice'; render(); } }, '다음: 송장 출력용 엑셀'));
  }
  pane.append(card);
}

function paneInvoice(pane) {
  const P = state.plan;
  const inv = P.invoice;
  const set = (k, v) => { state.sender[k] = v; };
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
  if (P.review) card.append(h('div', { class: 'note bad' }, '검토용 상태입니다(보류·빠진 파일 있음). 이 송장 파일은 실제 출고에 쓰지 마세요.'));
  card.append(h('div', { class: 'row' }, h('button', { disabled: !inv.count, onclick: async () => {
    const bytes = await makeInvoiceXlsx(inv.invoices, state.sender);
    download(bytes, `송장_B-type_${ymd6()}.xlsx`); state.invoiceDone = true; log(`송장 파일 저장: ${inv.count}건`); render();
  } }, '송장 XLSX 다운로드')));
  const prev = inv.invoices.slice(0, 8);
  card.append(h('h3', {}, '미리보기(상위 8건, 이름은 마스킹)'),
    h('div', { class: 'scroll' }, h('table', {}, h('thead', {}, h('tr', {}, ...['받는사람', '우편번호', '상품명1'].map(t => h('th', {}, t)))),
      h('tbody', {}, prev.map(v => h('tr', {}, h('td', {}, v.recipient.slice(0, 1) + '*'.repeat(Math.max(0, v.recipient.length - 1))), h('td', {}, v.zip), h('td', {}, v.product)))))));
  pane.append(card);
}

render();
log('준비됨 — 파일을 끌어다 놓으세요');
