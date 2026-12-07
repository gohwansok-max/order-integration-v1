import { columnNumber, OrderError, fail, openWorkbook, sha256 } from './workbook.js';

export const channels = ['온라인', '위탁사', '공구'];
const sourceRequired = ['orderId', 'recipient', 'phone', 'postalCode', 'address', 'quantity'];
const sourceOptional = ['address2', 'note', 'code', 'name', 'option', 'pack', 'units'];
const outputRequired = [...sourceRequired, 'partner', 'product', 'detail', 'pieces'];
const sourceFields = [...sourceRequired, ...sourceOptional];
const textValue = value => typeof value === 'string' && value.trim() === value && value.length > 0;
const record = value => value && typeof value === 'object' && !Array.isArray(value);
const integer = value => Number.isSafeInteger(value) && value > 0;
const exactKeys = (object, allowed) => record(object) && Object.keys(object).every(key => allowed.includes(key));
const identifier = value => typeof value === 'string' && /^[a-zA-Z0-9_-]+$/.test(value);

export function validateConfig(config) {
  if (!record(config) || config.version !== 1 || !['demo', 'company'].includes(config.mode) ||
      !record(config.template) ||
      (config.template.replaceOrders !== undefined && typeof config.template.replaceOrders !== 'boolean') || !/^[a-f0-9]{64}$/.test(config.template.sha256) ||
      !exactKeys(config.template.sheets, channels)) fail('설정 버전 또는 기준 XLSX 정보가 올바르지 않습니다.');
  for (const channel of channels) {
    const area = config.template.sheets[channel];
    if (!record(area) || !integer(area.header) || !integer(area.start) || !integer(area.end) ||
        area.header >= area.start || area.start > area.end || area.end > 1048576 ||
        area.end - area.start >= 50000 ||
        !exactKeys(area.columns, [...outputRequired, 'address2', 'note', 'shipDate']) ||
        !exactKeys(area.headers, Object.keys(area.columns)) ||
        !outputRequired.every(field => Object.hasOwn(area.columns, field))) fail('대상 시트 입력 영역 설정을 확인하세요.');
    const columns = Object.values(area.columns);
    if (!columns.every(col => typeof col === 'string' && /^[A-Z]{1,3}$/.test(col) && columnNumber(col) <= 16384) ||
        new Set(columns).size !== columns.length ||
        !Object.keys(area.columns).every(field => textValue(area.headers[field]))) fail('대상 열 또는 헤더 설정을 확인하세요.');
  }
  if (!Array.isArray(config.sources) || !Array.isArray(config.mappings)) fail('입력 양식과 품목 매핑이 필요합니다.');
  const rules = new Map();
  for (const rule of config.sources) {
    if (!record(rule) || !identifier(rule.id) || rules.has(rule.id) || !textValue(rule.partner) ||
        !integer(rule.header) || rule.header > 1048576 ||
        (rule.kind === 'csv' ? rule.channel !== '온라인' || !['utf-8', 'euc-kr'].includes(rule.encoding) ||
          ![',', ';', '\t'].includes(rule.delimiter) :
          rule.kind !== 'xlsx' || !['위탁사', '공구'].includes(rule.channel) || !textValue(rule.sheet) ||
          !Array.isArray(rule.filenameTokens) || !rule.filenameTokens.length || !rule.filenameTokens.every(textValue)) ||
        !exactKeys(rule.columns, sourceFields) || !sourceRequired.every(field => Object.hasOwn(rule.columns, field)) ||
        !(rule.columns.code || rule.columns.name) || (rule.columns.option && !rule.columns.name) ||
        !Object.values(rule.columns).every(textValue) ||
        new Set(Object.values(rule.columns)).size !== Object.keys(rule.columns).length ||
        ![ 'address2', 'note' ].every(field => !rule.columns[field] || config.template.sheets[rule.channel].columns[field])) {
      fail('입력 양식의 거래처, 채널, 헤더 또는 열 설정을 확인하세요.');
    }
    if ((rule.partner.replace(/\s|\(주\)|㈜/g, '') === '주피앤디인터내셔널' ||
        rule.filenameTokens?.some(token => token.includes('주피앤디'))) && rule.channel !== '공구') {
      fail('주피앤디인터내셔널 입력 양식에는 공구 채널을 사용하세요.');
    }
    rules.set(rule.id, rule);
  }
  if ([...rules.values()].filter(rule => rule.kind === 'csv').length !== 1) fail('카페24 CSV 양식을 하나 설정하세요.');
  for (const item of config.mappings) {
    const rule = record(item) && rules.get(item.source);
    if (!rule || !['box', 'bulk'].includes(item.pack) || !integer(item.units) ||
        !textValue(item.product) || !textValue(item.detail) ||
        !exactKeys(item.match, ['code', 'name', 'option']) ||
        !(item.match.code || item.match.name) || (item.match.name && !Object.hasOwn(item.match, 'option')) ||
        !Object.entries(item.match).every(([field, value]) =>
          (rule.columns[field] || (field === 'option' && value === '')) &&
          (textValue(value) || (field === 'option' && value === '')))) fail('품목 매핑의 식별자, 포장, 입수 또는 발주DB 표기를 확인하세요.');
  }
  return config;
}

export function parseCsv(text, delimiter) {
  const rows = [];
  let row = [], value = '', state = 'start';
  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    if (state === 'quoted') {
      if (char === '"' && text[i + 1] === '"') { value += '"'; i++; }
      else if (char === '"') state = 'closed';
      else value += char;
      continue;
    }
    if (char === delimiter || char === '\n' || char === '\r') {
      row.push(value);
      value = '';
      state = 'start';
      if (char !== delimiter) {
        rows.push(row);
        row = [];
        if (char === '\r' && text[i + 1] === '\n') i++;
      }
    } else if (char === '"' && state === 'start') state = 'quoted';
    else {
      if (char === '"' || state === 'closed') fail('CSV 따옴표 또는 구분자를 확인하세요.');
      value += char;
      state = 'unquoted';
    }
  }
  if (state === 'quoted') fail('닫히지 않은 CSV 따옴표가 있습니다.');
  if (row.length || value || state === 'closed') rows.push([...row, value]);
  return rows;
}

function headerMatches(header, rule) {
  const values = [...header].filter(([, value]) => value.type === 'text').map(([col, value]) => [col, value.text.trim()]);
  const positions = {};
  for (const [field, label] of Object.entries(rule.columns)) {
    const matches = values.filter(([, text]) => text === label);
    if (matches.length !== 1) return null;
    positions[field] = matches[0][0];
  }
  return positions;
}

async function inspectCsv(bytes, rule) {
  let decoded;
  try { decoded = new TextDecoder(rule.encoding, { fatal: true }).decode(bytes); }
  catch { fail('카페24 CSV 인코딩이 설정과 다릅니다.'); }
  const raw = parseCsv(decoded, rule.delimiter);
  const rows = raw.map(row => new Map(row.map((text, index) => [index, { text, type: 'text' }])));
  const header = rows[rule.header - 1];
  const positions = header && headerMatches(header, rule);
  if (!positions) return null;
  return rows.slice(rule.header).map((row, index) => ({
    number: index + rule.header + 1,
    row, malformed: row.size !== header.size
  })).filter(({ row }) => [...row.values()].some(cell => cell.text.trim())).map(entry => ({
    number: entry.number, malformed: entry.malformed,
    fields: Object.fromEntries(Object.entries(positions).map(([field, col]) => [field, entry.row.get(col)]))
  }));
}

async function inspectMail(book, rule, cache) {
  if (!book.sheets.has(rule.sheet)) return null;
  if (!cache.has(rule.sheet)) cache.set(rule.sheet, await book.readSheet(rule.sheet));
  const sheet = cache.get(rule.sheet);
  const header = sheet.rows.get(rule.header);
  if (!header) return null;
  const headerValues = new Map();
  for (const [col, cell] of header) headerValues.set(col, await book.value(cell));
  const positions = headerMatches(headerValues, rule);
  if (!positions) return null;
  return { rule, sheet, positions };
}

async function mailRows(book, { rule, sheet, positions }) {
  const rows = [];
  for (const [number, row] of sheet.rows) {
    if (number <= rule.header) continue;
    const fields = {};
    for (const [field, col] of Object.entries(positions)) fields[field] = await book.value(row.get(col));
    const hasValue = cell => cell.text.trim() || ['formula', 'unsupported'].includes(cell.type);
    if (Object.values(fields).some(hasValue)) {
      rows.push({ number, fields });
    } else {
      for (const cell of row.values()) {
        if (hasValue(await book.value(cell))) { rows.push({ number, fields }); break; }
      }
    }
  }
  return rows.sort((a, b) => a.number - b.number);
}

const sourceValue = (fields, key) => fields[key]?.text.trim() || '';
const positive = value => /^\d+$/.test(value) && integer(Number(value)) ? Number(value) : 0;
const packTypes = new Map([['박스', 'box'], ['벌크', 'bulk'], ['box', 'box'], ['bulk', 'bulk']]);
const setOrGift = /세트|사은품|증정|\bbundle\b|\bgift\b/i;

function convert(entry, rule, mappings, shipDate) {
  if (entry.malformed) fail('CSV 열 개수가 헤더와 다릅니다.');
  const { fields } = entry;
  if (Object.values(fields).some(cell => ['formula', 'unsupported'].includes(cell?.type))) fail('원본 필드에 수식 또는 지원 범위 밖의 셀 값이 있습니다.');
  if (sourceRequired.some(field => !sourceValue(fields, field))) fail('주문 필수 항목이 비어 있습니다.');
  if (['orderId', 'phone', 'postalCode', 'code'].some(field => sourceValue(fields, field) && fields[field].type !== 'text')) {
    fail('주문번호·전화번호·우편번호·품목코드는 원본에서 문자열이어야 합니다.');
  }
  const quantity = positive(sourceValue(fields, 'quantity'));
  if (!quantity) fail('주문 수량이 양의 정수가 아닙니다.');
  if (['name', 'option'].some(key => setOrGift.test(sourceValue(fields, key)))) fail('세트 또는 사은품 확인이 필요합니다.');
  const rawPack = sourceValue(fields, 'pack');
  const rawUnits = sourceValue(fields, 'units');
  const pack = rawPack && packTypes.get(rawPack);
  const units = rawUnits && positive(rawUnits);
  if ((rawPack && !pack) || (rawUnits && !units)) fail('포장 형태 또는 입수를 확인하세요.');
  const matches = mappings.filter(item => Object.entries(item.match).every(
    ([key, expected]) => sourceValue(fields, key) === expected
  ));
  if (!matches.length) fail('일치하는 품목 매핑이 없습니다.');
  const compatible = matches.filter(item => (!pack || item.pack === pack) && (!units || item.units === units));
  if (!compatible.length) fail('원본 포장 형태 또는 입수가 품목 매핑과 충돌합니다.');
  if (compatible.length !== 1) fail('품목 매핑이 여러 개 일치합니다.');
  const item = compatible[0];
  const pieces = quantity * item.units;
  if (!Number.isSafeInteger(pieces) || pieces > 999999999999999) fail('알 수량이 Excel 정수 범위를 초과합니다.');
  return {
    ...Object.fromEntries([...sourceRequired, 'address2', 'note'].map(field => [field, sourceValue(fields, field)])),
    quantity, pieces, shipDate, product: item.product, detail: item.detail,
    channel: rule.channel, partner: rule.partner
  };
}

export async function processOrders(config, files, { overrides = {}, shipDate = '' } = {}) {
  validateConfig(config);
  const seen = new Set(), reports = [], orders = [];
  const mappings = new Map();
  for (const mapping of config.mappings) {
    if (!mappings.has(mapping.source)) mappings.set(mapping.source, []);
    mappings.get(mapping.source).push(mapping);
  }
  for (const [index, file] of files.entries()) {
    const report = { number: index + 1, channel: file.kind === 'csv' ? '온라인' : '', partner: '',
      read: null, converted: 0, holds: [], choices: [], duplicate: false, items: [] };
    reports.push(report);
    let rule, rows;
    try {
      if (file.size > 32 * 1024 * 1024) fail('입력 파일이 32 MiB를 초과합니다.');
      const bytes = await file.arrayBuffer();
      const hash = await sha256(bytes);
      const key = file.kind + hash;
      if (seen.has(key)) { report.duplicate = true; continue; }
      seen.add(key);
      if (file.kind === 'csv') {
        rule = config.sources.find(candidate => candidate.kind === 'csv');
        rows = await inspectCsv(bytes, rule);
        if (!rows) fail('카페24 CSV 헤더가 등록된 양식과 다릅니다.');
      } else {
        const book = await openWorkbook(bytes);
        const rules = config.sources.filter(candidate => candidate.kind === 'xlsx');
        const name = file.name.normalize('NFC').toLowerCase();
        const byName = rules.filter(candidate => candidate.filenameTokens.some(token =>
          name.includes(token.normalize('NFC').toLowerCase())));
        const cache = new Map(), byShape = [];
        for (const candidate of rules) {
          const match = await inspectMail(book, candidate, cache);
          if (match) byShape.push(match);
        }
        let match = byShape.find(candidate => candidate.rule.id === overrides[report.number]);
        if (!match && byShape.length === 1 && byName.length === 1 && byName[0] === byShape[0].rule) match = byShape[0];
        if (!match) {
          report.choices = byShape.map(({ rule }) => ({ id: rule.id, partner: rule.partner, channel: rule.channel }));
          if (byShape.length === 1) report.read = (await mailRows(book, byShape[0])).length;
          fail(byShape.length ? '파일명과 양식으로 거래처를 확정할 수 없습니다. 담당자 확인이 필요합니다.' :
            '등록된 시트·헤더 조합을 찾지 못했습니다.');
        }
        rule = match.rule;
        rows = await mailRows(book, match);
      }
      report.channel = rule.channel;
      report.partner = rule.partner;
      report.read = rows.length;
    } catch (error) {
      report.holds.push({ row: null, reason: safeReason(error, '파일을 처리할 수 없습니다.') });
      continue;
    }
    for (const row of rows) {
      try {
        const order = convert(row, rule, mappings.get(rule.id) || [], shipDate);
        orders.push(order);
        report.items.push(order);
        report.converted++;
      } catch (error) {
        report.holds.push({ row: row.number, reason: safeReason(error, '행을 변환할 수 없습니다.') });
      }
    }
  }
  return { orders, reports, hasHolds: reports.some(report => report.holds.length) };
}

export function summarize(orders) {
  const totals = new Map();
  for (const order of orders) {
    const { channel, partner, product, detail, quantity, pieces } = order;
    const key = JSON.stringify([channel, partner, product, detail]);
    if (!totals.has(key)) totals.set(key, { channel, partner, product, detail, quantity: 0n, pieces: 0n });
    const total = totals.get(key);
    total.quantity += BigInt(quantity);
    total.pieces += BigInt(pieces);
  }
  return [...totals.values()];
}

export function safeReason(error, fallback) {
  return error instanceof OrderError ? error.message : fallback;
}
