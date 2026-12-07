import { fail, openWorkbook } from './workbook.js';
import { validateConfig } from './engine.js';

const labels = {
  partner: ['거래처', '거래처명', '판매처', '업체명', '거래처/채널'],
  product: ['제품명'],
  detail: ['상세상품', '상세상품명'],
  code: ['원본품목코드', '원본상품코드'],
  name: ['원본상품명'],
  option: ['원본옵션'],
  pack: ['포장형태', '포장'],
  units: ['입수', '개입'],
  channel: ['채널', '구분'],
};
const required = ['partner', 'product', 'detail'];
const supported = cell => cell.type === 'text' || cell.type === 'number';

export async function readOrderDb(bytes) {
  const book = await openWorkbook(bytes);
  if (!book.sheets.has('발주DB')) fail('선택한 XLSX에 발주DB 시트가 없습니다.');
  const { rows } = await book.readSheet('발주DB');
  const headers = [];
  for (const [row, cells] of rows) {
    if (row > 50) continue;
    const matches = {};
    for (const [column, cell] of cells) {
      const value = await book.value(cell);
      if (value.type !== 'text') continue;
      const field = Object.keys(labels).find(key => labels[key].includes(value.text.trim().replaceAll(' ', '')));
      if (field) (matches[field] ??= []).push(column);
    }
    if (required.every(field => matches[field]?.length === 1)) {
      headers.push({ row, columns: Object.entries(matches).filter(([, cols]) => cols.length === 1) });
    }
  }
  if (headers.length !== 1) fail('발주DB 상단 50행에서 거래처·제품명·상세상품 헤더를 하나로 확인할 수 없습니다.');
  const [header] = headers;
  const entries = new Map();
  let skipped = 0;
  for (const [row, cells] of rows) {
    if (row <= header.row) continue;
    const entry = {};
    for (const [field, [column]] of header.columns) {
      const value = await book.value(cells.get(column));
      entry[field] = (field === 'units' ? supported(value) : value.type === 'text') ? value.text.trim() : '';
    }
    if (!Object.values(entry).some(Boolean)) continue;
    if (required.some(field => !entry[field])) { skipped++; continue; }
    const key = JSON.stringify(entry);
    if (!entries.has(key)) entries.set(key, { ...entry, row });
  }
  return { entries: [...entries.values()], skipped };
}

export function addDbMapping(config, entry, { source, mode, code, name, option, pack, units }) {
  const rule = config.sources.find(item => item.id === source && item.partner === entry.partner &&
    (!['온라인', '위탁사', '공구'].includes(entry.channel) || item.channel === entry.channel));
  if (!rule) fail('발주DB 거래처와 일치하는 주문 양식이 필요합니다.');
  const match = mode === 'code' ? { code: code.trim() } : { name: name.trim(), option: option.trim() };
  const mapping = { source, match, pack, units: Number(units), product: entry.product, detail: entry.detail };
  if (!/^\d+$/.test(units)) fail('확인한 입수를 양의 정수로 입력하세요.');
  const same = config.mappings.find(item => item.source === source && item.pack === pack &&
    item.units === mapping.units && Object.keys(item.match).length === Object.keys(match).length &&
    Object.entries(match).every(([key, value]) => item.match[key] === value));
  if (same) {
    if (same.product === mapping.product && same.detail === mapping.detail) return config;
    fail('같은 원본 식별자·포장·입수에 다른 품목이 이미 등록되어 있습니다.');
  }
  const overlaps = config.mappings.some(item => item.source === source &&
    (!rule.columns.pack || item.pack === pack) && (!rule.columns.units || item.units === mapping.units) &&
    Object.entries(match).every(([key, value]) => !Object.hasOwn(item.match, key) || item.match[key] === value));
  if (overlaps) fail('기존 매핑과 식별 범위가 겹칩니다. 주문 양식 설정에서 기존 매핑을 확인하세요.');
  return validateConfig({ ...config, mappings: [...config.mappings, mapping] });
}
