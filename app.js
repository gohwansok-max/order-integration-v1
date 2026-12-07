import { processOrders, safeReason, summarize, validateConfig, channels } from './engine.js';
import { exportWorkbook, fail } from './workbook.js';

const $ = id => document.getElementById(id);
const inputIds = ['config', 'template', 'cafe', 'ship-date', 'mail'];
let mail = [], active, output, busy = false, overrides = {};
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
    if (configFile.size > 8 * 1024 * 1024 || templateFile.size > 32 * 1024 * 1024) fail('설정은 8 MiB, 기준 파일은 32 MiB까지 지원합니다.');
    let parsed;
    try { parsed = JSON.parse(await configFile.text()); }
    catch { fail('설정 파일을 JSON으로 읽을 수 없습니다.'); }
    const config = validateConfig(parsed);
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
  const url = URL.createObjectURL(new Blob([output], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  }));
  const link = document.createElement('a');
  link.href = url;
  link.download = (active.demo ? '가상_' : '') + '발주통합' + (active.holds ? '_검토용' : '') + '.xlsx';
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});
