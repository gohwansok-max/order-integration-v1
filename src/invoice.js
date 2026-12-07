// 롯데 B-type[지정송하인] 송장 업로드 XLSX(18열)와 보류내역 XLSX를 만든다. 최소 XLSX 작성기(스타일 최소).
import { makeEntry, writeZip } from './zip.js';
import { esc, xmlSafe, colLetter } from './util.js';

export const B_TYPE_HEADERS = ['주문번호', '보내는사람(지정)', '전화번호1(지정)', '전화번호2(지정)', '우편번호(지정)', '주소(지정)',
  '받는사람', '전화번호1', '전화번호2', '우편번호', '주소', '상품명1', '상품상세1', '수량(A타입)', '배송메시지', '운임구분', '운임', '운송장번호'];

const cell = (r, c, v) => (v === '' || v == null ? '' : typeof v === 'number'
  ? `<c r="${colLetter(c)}${r}"><v>${v}</v></c>`
  : `<c r="${colLetter(c)}${r}" t="inlineStr"><is><t xml:space="preserve">${esc(xmlSafe(v))}</t></is></c>`);

export async function makeXlsx(sheetName, header, rows, widths = []) {
  const all = [header, ...rows];
  const sheetData = all.map((row, i) => `<row r="${i + 1}">${row.map((v, c) => cell(i + 1, c + 1, v)).join('')}</row>`).join('');
  const cols = widths.length ? `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>` : '';
  const files = {
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${esc(sheetName)}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${cols}<sheetData>${sheetData}</sheetData></worksheet>`,
  };
  const entries = [];
  for (const [name, text] of Object.entries(files)) entries.push(await makeEntry(name, text));
  return writeZip(entries);
}

export async function makeInvoiceXlsx(invoices, sender) {
  const rows = invoices.map(v => [v.orderNo, sender.name, sender.phone, '', sender.zip || '', sender.addr || '',
    v.recipient, v.phone, '', v.zip, v.addr, v.product, '', '', v.memo, '', '', '']);
  return makeXlsx('Sheet1', B_TYPE_HEADERS, rows, [16, 14, 14, 10, 10, 20, 12, 14, 10, 10, 40, 36, 10, 10, 20, 8, 8, 14]);
}

export async function makeHoldXlsx(holds) {
  const rows = holds.map(h => [h.file, h.channel || '', h.src?.sheet ? `${h.src.sheet} ${h.src.row}행` : `${h.src?.row ?? ''}행`,
    h.item, h.option || '', h.qty ?? '', h.reason]);
  return makeXlsx('보류내역', ['파일', '채널', '위치', '상품명', '옵션', '수량', '보류 사유'], rows, [30, 8, 14, 40, 24, 8, 50]);
}
