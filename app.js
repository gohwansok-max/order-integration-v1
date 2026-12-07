import { processOrders, safeReason, summarize, validateConfig, channels } from './engine.js';
import { exportWorkbook, fail, inspectTemplate, sha256 } from './workbook.js';

import { addDbMapping, readOrderDb } from './db.js';

const $ = id => document.getElementById(id);
const inputIds = ['config', 'template', 'cafe', 'ship-date', 'mail', 'db-file'];
let mail = [], active, output, busy = false, overrides = {};
let dbEntries = [], dbConfig, registeredConfig;
const status = message => { $('status').textContent = message; };

function append(parent, tag, text, className) {
  const element = document.createElement(tag);
  if (text !== undefined) element.textContent = text;
  if (className) element.className = className;
  parent.append(element);
  return element;
}

function invalidate() {
  active = undefined;
  output = undefined;
  overrides = {};
  $('review').hidden = true;
  $('export').disabled = true;
  $('reports').replaceChildren();
  $('totals').replaceChildren();
  $('channels').replaceChildren();
  status('파일을 확인한 뒤 주문 검토를 실행하세요.');
}

function setBusy(value) {
  busy = value;
  for (const id of [...inputIds, 'run', 'clear']) $(id).disabled = value;
  for (const button of $('mail-list').querySelectorAll('button')) button.disabled = value;
  $('template-register').disabled = value;
  $('template-confirm').disabled = value;
  $('template-save').disabled = value || !registeredConfig;
  $('db-load').disabled = value;
  for (const element of $('db-form').querySelectorAll('input, select, button')) element.disabled = value;
  $('db-save').disabled = value || !registeredConfig;
  $('db-add').disabled = value || !$('db-source').options.length;
  for (const element of $('reports').querySelectorAll('select, button')) element.disabled = value;
}

function renderMail() {
  const list = $('mail-list');
  list.replaceChildren();
  for (const [index, file] of mail.entries()) {
    const row = append(list, 'li', file.name);
    const button = append(row, 'button', '제거', 'secondary');
    button.setAttribute('aria-label', file.name + ' 제거');
    button.addEventListener('click', () => { mail.splice(index, 1); renderMail(); invalidate(); });
  }
}

function addMail(files) {
  const accepted = files.filter(file => /\.xlsx$/i.test(file.name));
  if (accepted.length) {
    mail.push(...accepted);
    renderMail();
    invalidate();
  }
  if (accepted.length !== files.length) status('메일 첨부에는 XLSX 파일만 추가할 수 있습니다.');
}

for (const id of inputIds.filter(id => id !== 'mail')) $(id).addEventListener('change', invalidate);
$('mail').addEventListener('change', event => {
  addMail([...event.target.files]);
  event.target.value = '';
});
document.addEventListener('dragover', event => event.preventDefault());
document.addEventListener('drop', event => event.preventDefault());
$('drop').addEventListener('dragover', event => {
  if (!busy) $('drop').classList.add('active');
});
$('drop').addEventListener('dragleave', event => {
  if (!$('drop').contains(event.relatedTarget)) $('drop').classList.remove('active');
});
$('drop').addEventListener('drop', event => {
  $('drop').classList.remove('active');
  if (!busy) addMail([...event.dataTransfer.files]);
});
$('clear').addEventListener('click', () => {
  for (const id of inputIds) $(id).value = '';
  mail = [];
  renderMail();
  invalidate();
  status('설정과 기준 파일, 주문 파일을 선택하세요.');
});

async function readConfig(file) {
  if (!file) fail('주문 양식 설정 JSON을 먼저 선택하세요.');
  if (file.size > 8 * 1024 * 1024) fail('설정은 8 MiB까지 지원합니다.');
  let parsed;
  try { parsed = JSON.parse(await file.text()); }
  catch { fail('설정 파일을 JSON으로 읽을 수 없습니다.'); }
  return validateConfig(parsed);
}

function resetDb() {
  dbEntries = [];
  dbConfig = undefined;
  registeredConfig = undefined;
  $('db-form').reset();
  for (const id of ['db-partner', 'db-item', 'db-source']) $(id).replaceChildren();
  $('db-form').hidden = true;
  $('db-save').disabled = true;
  $('template-save').disabled = true;
  $('db-status').textContent = '';
}

for (const id of ['config', 'template']) $(id).addEventListener('change', resetDb);
$('db-file').addEventListener('change', () => {
  $('db-form').hidden = true;
  $('db-status').textContent = '선택한 발주DB를 불러오세요.';
});
$('clear').addEventListener('click', resetDb);

function resetTemplatePreview() {
  $('template-confirm').checked = false;
  $('template-range').textContent = '';
  $('template-status').textContent = '';
}
for (const id of ['template', 'config', 'clear']) {
  $(id).addEventListener(id === 'clear' ? 'click' : 'change', resetTemplatePreview);
}

$('template-register').addEventListener('click', async () => {
  if (busy) return;
  setBusy(true);
  try {
    const file = $('template').files[0];
    if (!file || file.size > 32 * 1024 * 1024) fail('32 MiB 이하의 발주통합 XLSX를 선택하세요.');
    const config = registeredConfig || await readConfig($('config').files[0]);
    const hadRange = Boolean($('template-range').textContent);
    $('template-range').textContent = Object.entries(config.template.sheets).map(([name, area]) =>
      `${name} ${area.start}~${area.end}행 (${Object.values(area.columns).join(', ')}열)`).join(' · ');
    if (!hadRange || !$('template-confirm').checked) {
      $('template-confirm').checked = false;
      fail('표시된 입력 행과 열을 확인한 뒤 다시 등록하세요.');
    }
    const bytes = await file.arrayBuffer();
    const template = { ...config.template, sha256: await sha256(bytes), replaceOrders: true };
    await inspectTemplate(bytes, template);
    registeredConfig = dbConfig = { ...config, template };
    invalidate();
    $('template-status').textContent = '사용 중인 양식을 등록했습니다. 결과는 별도 XLSX로 내려받습니다.';
  } catch (error) {
    $('template-status').textContent = safeReason(error, '발주통합 양식을 등록할 수 없습니다.');
  } finally {
    setBusy(false);
  }
});

$('template-save').addEventListener('click', () => $('db-save').click());

function selectOptions(id, options) {
  const select = $(id);
  select.replaceChildren();
  for (const [value, label] of options) append(select, 'option', label).value = value;
}

function showDbMode() {
  const byCode = $('db-mode').value === 'code';
  $('db-code-field').hidden = !byCode;
  $('db-name-field').hidden = byCode;
  $('db-option-field').hidden = byCode;
}

function showDbItem() {
  const entry = dbEntries[$('db-item').value];
  const rules = (dbConfig?.sources || []).filter(rule => rule.partner === entry.partner &&
    (!channels.includes(entry.channel) || entry.channel === rule.channel));
  selectOptions('db-source', rules.map(rule => [rule.id, rule.channel + ' / ' + rule.id]));
  $('db-code').value = entry.code || '';
  $('db-name').value = entry.name || '';
  $('db-option').value = entry.option || '';
  $('db-mode').value = entry.code || (!entry.name && rules.some(rule => rule.columns.code)) ? 'code' : 'name';
  $('db-pack').value = { 박스: 'box', 벌크: 'bulk', box: 'box', bulk: 'bulk' }[entry.pack] || '';
  $('db-units').value = entry.units || '';
  showDbMode();
  $('db-add').disabled = !rules.length;
  $('db-status').textContent = rules.length ? '발주DB ' + entry.row + '행 · 원본 식별자와 입수를 확인하세요.' :
    '이 거래처와 연결된 주문 양식이 없습니다. 주문 양식 설정에 추가한 뒤 불러오세요.';
}

function showDbPartner() {
  selectOptions('db-item', dbEntries.flatMap((entry, index) => entry.partner === $('db-partner').value ?
    [[index, [entry.product, entry.detail, entry.pack, entry.units].filter(Boolean).join(' / ') + ' · ' + entry.row + '행']] : []));
  showDbItem();
}

$('db-partner').addEventListener('change', showDbPartner);
$('db-item').addEventListener('change', showDbItem);
$('db-mode').addEventListener('change', showDbMode);
$('db-load').addEventListener('click', async () => {
  if (busy) return;
  const file = $('db-file').files[0] || $('template').files[0];
  setBusy(true);
  $('db-form').hidden = true;
  $('db-status').textContent = '발주DB를 읽고 있습니다.';
  try {
    if (!file || file.size > 32 * 1024 * 1024) fail('32 MiB 이하의 발주통합 XLSX를 선택하세요.');
    const configFile = $('config').files[0];
    dbConfig = registeredConfig || (configFile ? await readConfig(configFile) : undefined);
    const { entries, skipped } = await readOrderDb(await file.arrayBuffer());
    if (!entries.length) fail('거래처·제품명·상세상품이 모두 있는 후보가 없습니다.');
    dbEntries = entries;
    const partners = [...new Set(entries.map(entry => entry.partner))].sort((a, b) => a.localeCompare(b, 'ko'));
    selectOptions('db-partner', partners.map(partner => [partner, partner]));
    showDbPartner();
    $('db-status').textContent = `거래처 ${partners.length}곳 · 품목 후보 ${entries.length}개` +
      (skipped ? ` · 필수 값 누락 ${skipped}행 제외` : '') +
      (dbConfig ? '. 적용할 주문 양식을 확인하세요.' : '. 등록하려면 주문 양식 설정을 선택하고 다시 불러오세요.');
    $('db-form').hidden = false;
  } catch (error) {
    $('db-status').textContent = safeReason(error, '발주DB를 읽을 수 없습니다.');
  } finally {
    setBusy(false);
  }
});

$('db-form').addEventListener('submit', event => {
  event.preventDefault();
  if (busy || !dbConfig || !$('db-source').value) return;
  try {
    const fields = ['source', 'mode', 'code', 'name', 'option', 'pack', 'units'];
    const values = Object.fromEntries(fields.map(field => [field, $('db-' + field).value]));
    const next = addDbMapping(dbConfig, dbEntries[$('db-item').value], values);
    if (next === dbConfig) {
      $('db-status').textContent = '이미 등록된 품목입니다.';
      return;
    }
    registeredConfig = dbConfig = next;
    $('db-save').disabled = false;
    $('template-save').disabled = false;
    invalidate();
    $('db-status').textContent = '등록했습니다. 다음 주문 검토부터 이 매핑을 적용합니다.';
  } catch (error) {
    $('db-status').textContent = safeReason(error, '품목을 등록할 수 없습니다.');
  }
});

$('db-save').addEventListener('click', () => {
  if (!busy && registeredConfig) {
    download(JSON.stringify(registeredConfig, null, 2), 'application/json', '발주통합_회사전용설정.json');
  }
});

function asInput(file, kind) {
  return { name: file.name, size: file.size, arrayBuffer: () => file.arrayBuffer(), kind };
}

const heldRows = report => report.holds.some(hold => hold.row === null) ?
  (report.read || 0) : report.holds.length;

const itemTable = (parent, items, showChannel) => {
  if (!items.length) { append(parent, 'p', '변환된 품목이 없습니다.'); return; }
  const table = append(parent, 'table');
  const header = append(append(table, 'thead'), 'tr');
  const labels = [...(showChannel ? ['채널', '거래처'] : []), '제품명', '상세상품', '수량', '수량(알)'];
  for (const label of labels) append(header, 'th', label).scope = 'col';
  const body = append(table, 'tbody');
  for (const item of items) {
    const row = append(body, 'tr');
    const values = [...(showChannel ? [item.channel, item.partner] : []), item.product, item.detail, item.quantity, item.pieces];
    for (const value of values) append(row, 'td', String(value));
  }
};

function render(result, files, config) {
  $('review').hidden = false;
  const channelList = $('channels');
  channelList.replaceChildren();
  for (const channel of channels) {
    const reports = result.reports.filter(report => report.channel === channel && !report.duplicate);
    const card = append(channelList, 'div', undefined, 'channel');
    append(card, 'strong', channel);
    const read = reports.reduce((total, report) => total + (report.read || 0), 0);
    const converted = reports.reduce((total, report) => total + report.converted, 0);
    const held = reports.reduce((total, report) => total + heldRows(report), 0);
    const blocked = reports.filter(report => report.holds.some(hold => hold.row === null)).length;
    append(card, 'p', `읽음 ${read}행 · 변환 ${converted}행 · 보류 ${held}행` + (blocked ? ` · 파일 보류 ${blocked}개` : ''));
  }
  $('reports').replaceChildren();
  const unassigned = result.reports.filter(report => !report.channel && report.holds.length).length;
  if (unassigned) append($('reports'), 'p', `채널 미확정 파일 ${unassigned}개`);
  for (const report of result.reports) {
    const details = append($('reports'), 'details', undefined, 'file-report');
    details.open = !!report.holds.length || report.duplicate;
    const held = heldRows(report);
    append(details, 'summary', files[report.number - 1].name + ' · ' +
      (report.duplicate ? '중복 파일 제외' :
        `${report.channel || '채널 미확정'}${report.partner ? ' / ' + report.partner : ''} · 읽음 ${report.read ?? '미확정'}${report.read === null ? '' : '행'} · 변환 ${report.converted}행 · 보류 ${held}행` +
        (report.holds.some(hold => hold.row === null) ? ' · 파일 보류' : '')));
    if (report.duplicate) append(details, 'p', '같은 내용의 파일을 이미 선택했습니다.');
    if (report.holds.length) {
      const list = append(details, 'ul');
      for (const hold of report.holds) append(list, 'li', (hold.row === null ? '파일' : hold.row + '행') + ' · ' + hold.reason);
    }
    if (report.choices.length) {
      const label = append(details, 'label', '검증된 시트·헤더와 일치하는 거래처 확인');
      const select = append(label, 'select');
      append(select, 'option', '거래처 선택').value = '';
      for (const choice of report.choices) append(select, 'option', choice.partner + ' / ' + choice.channel).value = choice.id;
      const button = append(details, 'button', '분류 확인 후 다시 검토', 'secondary');
      button.type = 'button';
      button.addEventListener('click', () => {
        if (!select.value || busy) return;
        overrides[report.number] = select.value;
        void review();
      });
    }
    if (report.items.length) itemTable(append(details, 'div', undefined, 'table-wrap'), summarize(report.items), false);
  }
  $('totals').replaceChildren();
  itemTable($('totals'), summarize(result.orders), true);
  $('badge').textContent = (config.mode === 'demo' ? '가상 예제 · ' : '') + (result.hasHolds ? '검토용' : '검토 완료');
  $('badge').classList.toggle('hold', result.hasHolds);
}

async function review() {
  if (busy) return;
  const configFile = $('config').files[0], templateFile = $('template').files[0], cafe = $('cafe').files[0];
  if (!configFile || !templateFile || (!cafe && !mail.length)) {
    status('설정과 기준 파일, 주문 파일을 선택하세요.');
    return;
  }
  active = undefined;
  output = undefined;
  $('export').disabled = true;
  $('review').hidden = true;
  setBusy(true);
  status('주문 파일과 기준 파일을 확인하고 있습니다.');
  try {
    if (templateFile.size > 32 * 1024 * 1024) fail('기준 파일은 32 MiB까지 지원합니다.');
    const config = registeredConfig || await readConfig(configFile);
    const files = [...(cafe ? [asInput(cafe, 'csv')] : []), ...mail.map(file => asInput(file, 'xlsx'))];
    const result = await processOrders(config, files, { overrides, shipDate: $('ship-date').value });
    render(result, files, config);
    const badge = $('badge');
    const note = $('export-note');
    note.textContent = '';
    try {
      if (result.orders.length) {
        output = await exportWorkbook(await templateFile.arrayBuffer(), config.template, result.orders);
        active = { demo: config.mode === 'demo', holds: result.hasHolds };
        $('export').disabled = false;
        note.textContent = result.hasHolds ? '변환된 행만 포함된 검토용 XLSX입니다. 보류분은 위에서 확인하세요.' : '';
        $('export').textContent = result.hasHolds ? '검토용 XLSX 다운로드' : 'XLSX 다운로드';
      } else {
        note.textContent = '내보낼 수 있는 변환 행이 없습니다.';
        badge.textContent = (config.mode === 'demo' ? '가상 예제 · ' : '') +
          (result.hasHolds ? '검토용 · ' : '') + '다운로드 불가';
        badge.classList.add('hold');
      }
    } catch (error) {
      note.textContent = safeReason(error, '기준 XLSX를 안전하게 편집할 수 없습니다.');
      badge.textContent = (result.hasHolds ? '검토용 · ' : '') + '다운로드 불가';
      badge.classList.add('hold');
    }
    const duplicates = result.reports.filter(report => report.duplicate).length;
    status(`변환 ${result.orders.length}행` + (duplicates ? ` · 중복 ${duplicates}개 제외` : '') +
      (result.hasHolds ? ' · 보류 사유를 확인하세요.' : ''));
  } catch (error) {
    status(safeReason(error, '처리 중 오류가 발생했습니다. 설정과 파일을 확인하세요.'));
  } finally {
    setBusy(false);
  }
}
$('run').addEventListener('click', review);

$('export').addEventListener('click', () => {
  if (!active || !output || busy) return;
  download(output, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    (active.demo ? '가상_' : '') + '발주통합' + (active.holds ? '_검토용' : '') + '.xlsx');
});

function download(content, type, filename) {
  const url = URL.createObjectURL(new Blob([content], { type }));
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
