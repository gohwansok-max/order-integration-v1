const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
export class OrderError extends Error {}
export const fail = message => { throw new OrderError(message); };
export const sha256 = async bytes => Array.from(
  new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)),
  byte => byte.toString(16).padStart(2, '0')
).join('');

const direct = (node, name) => Array.from(node.children).filter(
  child => child.namespaceURI === NS && child.localName === name
);
const richText = node => direct(node, 't').concat(
  direct(node, 'r').flatMap(run => direct(run, 't'))
).map(item => item.textContent).join('');

export function columnNumber(column) {
  return [...column].reduce((number, letter) => number * 26 + letter.charCodeAt(0) - 64, 0);
}

function coordinates(ref) {
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(ref);
  if (!match || columnNumber(match[1]) > 16384 || Number(match[2]) > 1048576) {
    fail('셀 주소를 확인할 수 없습니다.');
  }
  return [columnNumber(match[1]), Number(match[2])];
}

export async function openWorkbook(bytes) {
  let zip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    fail('XLSX 압축 파일을 읽을 수 없습니다.');
  }
  const parts = Object.values(zip.files).filter(entry => !entry.dir);
  if (parts.some(entry => entry.unsafeOriginalName !== entry.name ||
      !Number.isSafeInteger(entry._data.uncompressedSize) || entry._data.uncompressedSize < 0) ||
      parts.reduce((sum, entry) => sum + entry._data.uncompressedSize, 0) > 256 * 1024 * 1024) {
    fail('XLSX 내부 경로 또는 압축 해제 용량을 확인할 수 없습니다.');
  }
  if (Object.keys(zip.files).some(path => /(?:_xmlsignatures|vbaProject|xl\/externalLinks)/i.test(path))) {
    fail('서명, 매크로 또는 외부 연결이 포함된 XLSX는 지원 범위를 벗어납니다.');
  }
  const read = async (path, namespace, root) => {
    const entry = zip.file(path);
    if (!entry || entry._data.uncompressedSize > 64 * 1024 * 1024) fail('XLSX 내부 문서를 읽을 수 없습니다.');
    const doc = new DOMParser().parseFromString(await entry.async('string'), 'application/xml');
    if (doc.documentElement.namespaceURI !== namespace || doc.documentElement.localName !== root ||
        doc.doctype || doc.querySelector('parsererror')) fail('지원하는 XLSX 문서 구조를 찾을 수 없습니다.');
    return doc;
  };
  const workbook = await read('xl/workbook.xml', NS, 'workbook');
  const relationships = await read('xl/_rels/workbook.xml.rels', PKG, 'Relationships');
  const links = new Map(Array.from(relationships.documentElement.children, node => [node.getAttribute('Id'), node]));
  const sheets = new Map();
  for (const sheet of direct(direct(workbook.documentElement, 'sheets')[0], 'sheet')) {
    const link = links.get(sheet.getAttributeNS(REL, 'id'));
    if (!link || link.getAttribute('TargetMode') === 'External') continue;
    if (link.getAttribute('Type') !== REL + '/worksheet') continue;
    const target = link.getAttribute('Target');
    const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
    if (!/^xl\/worksheets\/[\w.-]+\.xml$/.test(path) || sheets.has(sheet.getAttribute('name')) ||
        [...sheets.values()].includes(path)) fail('시트 연결을 확인할 수 없습니다.');
    sheets.set(sheet.getAttribute('name'), path);
  }
  let strings;
  async function readSheet(name) {
    const path = sheets.get(name);
    if (!path) fail('지정된 시트를 찾을 수 없습니다.');
    const doc = await read(path, NS, 'worksheet');
    const root = doc.documentElement;
    const data = direct(root, 'sheetData')[0];
    if (!data) fail('시트의 셀 영역을 찾을 수 없습니다.');
    const rows = new Map();
    for (const row of direct(data, 'row')) {
      const index = Number(row.getAttribute('r'));
      if (!Number.isInteger(index) || index < 1 || index > 1048576 || rows.has(index)) {
        fail('시트의 행 번호를 확인할 수 없습니다.');
      }
      const cells = new Map();
      for (const cell of direct(row, 'c')) {
        const [col, rowNumber] = coordinates(cell.getAttribute('r') || '');
        if (rowNumber !== index || cells.has(col)) fail('시트에 충돌하는 셀 주소가 있습니다.');
        cells.set(col, cell);
      }
      rows.set(index, cells);
    }
    return { path, doc, root, rows };
  }
  async function value(cell) {
    if (!cell) return { text: '', type: 'blank' };
    if (direct(cell, 'f').length) return { text: '', type: 'formula' };
    const type = cell.getAttribute('t') || 'n';
    const raw = direct(cell, 'v')[0]?.textContent || '';
    if (type === 'inlineStr') return { text: richText(direct(cell, 'is')[0] || cell), type: 'text' };
    if (type === 's') {
      strings ??= direct((await read('xl/sharedStrings.xml', NS, 'sst')).documentElement, 'si').map(richText);
      if (!/^\d+$/.test(raw) || strings[Number(raw)] === undefined) fail('공유 문자열을 읽을 수 없습니다.');
      return { text: strings[Number(raw)], type: 'text' };
    }
    if (type === 'str') return { text: raw, type: 'text' };
    if (type === 'n') return { text: raw, type: raw ? 'number' : 'blank' };
    return { text: raw, type: 'unsupported' };
  }
  return { zip, readSheet, sheets, value };
}

function rangeTouches(ref, columns, start, end) {
  const parts = ref.split(':');
  if (parts.length > 2) fail('셀 범위를 확인할 수 없습니다.');
  const [first, top] = coordinates(parts[0]);
  const [last, bottom] = coordinates(parts.at(-1));
  return top <= end && bottom >= start && columns.some(col => col >= first && col <= last);
}

function writeCell(doc, cell, value) {
  const number = typeof value === 'number';
  if (!number && (!/^[\u0009\u000a\u000d\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]*$/u.test(value) ||
      value.length > 32767)) fail('Excel에 기록할 수 없는 문자열입니다.');
  cell.replaceChildren();
  cell.setAttribute('t', number ? 'n' : 'inlineStr');
  const container = doc.createElementNS(NS, number ? 'v' : 'is');
  const item = number ? container : doc.createElementNS(NS, 't');
  if (!number) {
    item.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    container.append(item);
  }
  item.textContent = value;
  cell.append(container);
}

export async function exportWorkbook(bytes, template, orders) {
  const { book, patches } = await inspectTemplate(bytes, template, orders);
  for (const [path, xml] of patches) book.zip.file(path, xml);
  return book.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export async function inspectTemplate(bytes, template, orders = []) {
  if (await sha256(bytes) !== template.sha256) fail('설정에 승인된 기준 XLSX와 일치하지 않습니다.');
  const book = await openWorkbook(bytes);
  if (!book.sheets.has('발주DB') || !book.sheets.has('상품마스터')) fail('발주DB 또는 상품마스터 시트가 없습니다.');
  const patches = [];
  for (const [name, area] of Object.entries(template.sheets)) {
    const sheet = await book.readSheet(name);
    const columns = Object.entries(area.columns).map(([field, column]) => [field, columnNumber(column)]);
    const rows = orders.filter(order => order.channel === name);
    if (rows.length > area.end - area.start + 1) fail('대상 시트의 승인된 입력 행이 부족합니다.');
    if (direct(sheet.root, 'tableParts').length || direct(sheet.root, 'sheetProtection').length) {
      fail('대상 시트에 Excel 표 또는 시트 보호가 있습니다.');
    }
    const ranges = direct(sheet.root, 'mergeCells').flatMap(node => direct(node, 'mergeCell'));
    for (const row of sheet.rows.values()) {
      for (const cell of row.values()) ranges.push(...direct(cell, 'f').filter(formula => formula.hasAttribute('ref')));
    }
    if (ranges.some(node => rangeTouches(node.getAttribute('ref'), columns.map(([, col]) => col), area.start, area.end))) {
      fail('입력 영역에 병합 셀 또는 범위 수식이 있습니다.');
    }
    for (const [field, col] of columns) {
      const header = await book.value(sheet.rows.get(area.header)?.get(col));
      if (header.type !== 'text' || header.text.trim() !== area.headers[field]) fail('기준 시트 헤더가 설정과 다릅니다.');
    }
    const orderColumn = columnNumber(area.columns.orderId);
    for (const [index, cells] of sheet.rows) {
      if (index <= area.header || (index >= area.start && index <= area.end)) continue;
      const marker = await book.value(cells.get(orderColumn));
      if (marker.text.trim() || !['text', 'blank'].includes(marker.type)) {
        fail('승인된 입력 영역 밖의 주문번호 열에 기존 값이 있습니다.');
      }
    }
    let changed = false;
    for (let row = area.start; row <= area.end; row++) {
      for (const [field, col] of columns) {
        const cell = sheet.rows.get(row)?.get(col);
        const order = rows[row - area.start];
        if (!cell && template.replaceOrders && (!order || order[field] === '')) continue;
        const children = cell ? Array.from(cell.children) : [];
        const type = cell?.getAttribute('t') || 'n';
        const plain = cell && !cell.hasAttribute('cm') && !cell.hasAttribute('vm') &&
          ['n', 'inlineStr', 's', 'str', 'b', 'd'].includes(type) &&
          children.length <= 1 && children.every(child =>
            child.namespaceURI === NS && child.localName === (type === 'inlineStr' ? 'is' : 'v'));
        const empty = plain && ['n', 'inlineStr'].includes(type) &&
          children.every(child => child.localName === 'v' && child.textContent === '');
        if (!(template.replaceOrders ? plain : empty)) {
          fail('입력 영역에 기존 주문, 수식, 또는 미리 준비되지 않은 셀이 있습니다.');
        }
        if (order && order[field] !== '') {
          writeCell(sheet.doc, cell, order[field]);
          changed = true;
        } else if (!empty) {
          cell.replaceChildren();
          cell.removeAttribute('t');
          changed = true;
        }
      }
    }
    if (changed) patches.push([sheet.path, new XMLSerializer().serializeToString(sheet.doc)]);
  }
  return { book, patches };
}
