// XLSX 읽기(정규식 기반, DOM 불필요). 큰 시트(수십 MB)도 한 번의 문자열 스캔으로 처리한다.
import { readZip, entryText } from './zip.js';
import { attrs, unesc, colNum, AppError } from './util.js';

export async function openXlsx(u8) {
  const entries = readZip(u8);
  if (!entries.has('xl/workbook.xml')) throw new AppError('XLSX 형식이 아닙니다(xl/workbook.xml 없음).');
  const book = { entries, cache: new Map() };
  book.text = async path => {
    if (!book.cache.has(path)) {
      const e = entries.get(path);
      if (!e) throw new AppError('XLSX 내부 파트를 찾을 수 없습니다: ' + path);
      book.cache.set(path, await entryText(e));
    }
    return book.cache.get(path);
  };
  const wb = await book.text('xl/workbook.xml');
  const rels = await book.text('xl/_rels/workbook.xml.rels');
  const relMap = new Map();
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const a = attrs(m[0]);
    relMap.set(a.Id, a.Target);
  }
  book.sheets = [];
  for (const m of wb.matchAll(/<sheet\b[^>]*>/g)) {
    const a = attrs(m[0]);
    const target = relMap.get(a['r:id']);
    if (!target) continue;
    const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
    book.sheets.push({ name: a.name, path, state: a.state || 'visible' });
  }
  book.sheet = name => book.sheets.find(s => s.name === name);
  return book;
}

const siText = body => {
  const clean = body.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
  let out = '';
  for (const m of clean.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>|<t\b[^>]*\/>/g)) out += m[1] ? unesc(m[1]) : '';
  return out;
}

export async function sharedStrings(book) {
  if (book.ss) return book.ss;
  const out = [];
  if (book.entries.has('xl/sharedStrings.xml')) {
    const xml = await book.text('xl/sharedStrings.xml');
    for (const m of xml.matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)) out.push(m[1] ? siText(m[1]) : '');
    book.cache.delete('xl/sharedStrings.xml');
  }
  return (book.ss = out);
}

const BUILTIN_DATE = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);
export async function styleFormats(book) {
  if (book.fmts) return book.fmts;
  const fmts = [];
  if (book.entries.has('xl/styles.xml')) {
    const xml = await book.text('xl/styles.xml');
    const custom = new Map();
    for (const m of xml.matchAll(/<numFmt\b[^>]*>/g)) { const a = attrs(m[0]); custom.set(+a.numFmtId, a.formatCode); }
    const block = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
    if (block) {
      for (const m of block[1].matchAll(/<xf\b[^>]*>/g)) {
        const id = +(attrs(m[0]).numFmtId || 0);
        const code = custom.get(id) || '';
        const stripped = code.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
        fmts.push({ id, code,
          date: BUILTIN_DATE.has(id) || (/[ymd]/i.test(stripped) && !/^0+$/.test(code)),
          zeros: /^0+$/.test(code) ? code.length : 0 });
      }
    }
    book.cache.delete('xl/styles.xml');
  }
  return (book.fmts = fmts);
}

// 시트 XML을 행 단위로 순회. cb(rowNumber, cells) — cells: [{col, t, s, v, f, text}]
export function scanRows(xml, cb) {
  const start = xml.indexOf('<sheetData');
  if (start < 0) return;
  const end = xml.indexOf('</sheetData>');
  const body = xml.slice(start, end < 0 ? undefined : end);
  const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  for (const rm of body.matchAll(rowRe)) {
    const ra = attrs(rm[1]);
    const cells = [];
    if (rm[2]) {
      for (const cm of rm[2].matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ca = attrs(cm[1]);
        const m = /^([A-Z]+)/.exec(ca.r || '');
        if (!m) continue;
        const inner = cm[2] || '';
        const vm = /<v>([\s\S]*?)<\/v>/.exec(inner);
        const im = /<is>([\s\S]*?)<\/is>/.exec(inner);
        cells.push({ col: colNum(m[1]), t: ca.t || 'n', s: ca.s === undefined ? 0 : +ca.s,
          v: vm ? unesc(vm[1]) : '', f: /<f\b/.test(inner), is: im ? siText(im[1]) : null });
      }
    }
    cb(+ra.r, cells, ra);
  }
}

// 셀 → {text, num, kind, date, zeros}
export function cellValue(cell, ss, fmts) {
  if (!cell) return { text: '', kind: 'blank' };
  const fmt = fmts?.[cell.s];
  if (cell.t === 's') return { text: ss[+cell.v] ?? '', kind: 'text' };
  if (cell.t === 'inlineStr') return { text: cell.is ?? '', kind: 'text' };
  if (cell.t === 'str') return { text: cell.v, kind: 'text' };
  if (cell.t === 'e') return { text: cell.v, kind: 'error' };
  if (cell.t === 'b') return { text: cell.v === '1' ? 'TRUE' : 'FALSE', kind: 'bool' };
  if (cell.v === '') return { text: '', kind: cell.f ? 'formula' : 'blank' };
  const num = Number(cell.v);
  return { text: cell.v, num, kind: 'number', date: !!fmt?.date, zeros: fmt?.zeros || 0 };
}

// 시트 전체를 Map(row → Map(col → value))로 읽는다(작은 시트용).
export async function readGrid(book, sheetName, { maxRows = Infinity } = {}) {
  const sh = book.sheet(sheetName);
  if (!sh) throw new AppError(`시트를 찾을 수 없습니다: ${sheetName}`);
  const [xml, ss, fmts] = [await book.text(sh.path), await sharedStrings(book), await styleFormats(book)];
  const rows = new Map();
  scanRows(xml, (r, cells) => {
    if (r > maxRows) return;
    const m = new Map();
    for (const c of cells) { const v = cellValue(c, ss, fmts); if (v.kind !== 'blank') m.set(c.col, v); }
    if (m.size) rows.set(r, m);
  });
  return rows;
}

// 숫자 셀의 식별자 문자열화(앞자리 0 보존 가능한 경우만)
export function idText(v, { minDigits = 0 } = {}) {
  if (!v || v.kind === 'blank') return { text: '', warn: null };
  if (v.kind === 'text') return { text: v.text.trim(), warn: null };
  if (v.kind === 'number') {
    let t = Number.isInteger(v.num) ? String(v.num) : v.text;
    if (v.zeros && t.length < v.zeros) t = t.padStart(v.zeros, '0');
    else if (minDigits && /^\d+$/.test(t) && t.length < minDigits) {
      return { text: t.padStart(minDigits, '0'), warn: '숫자 셀의 앞자리 0이 사라져 보정했습니다' };
    }
    return { text: t, warn: null };
  }
  return { text: v.text || '', warn: null };
}

// 시트 XML을 머리(head) / 행 배열 / 꼬리(tail)로 분리한다. 내보내기에서 원문 그대로 재조립하기 위함.
export function splitSheet(xml) {
  const open = /<sheetData\b[^>]*?(\/>|>)/.exec(xml);
  if (!open) throw new Error('sheetData를 찾을 수 없습니다.');
  const bodyStart = open.index + open[0].length;
  if (open[1] === '/>') return { head: xml.slice(0, open.index) + '<sheetData>', rows: [], tail: '</sheetData>' + xml.slice(bodyStart) };
  const close = xml.indexOf('</sheetData>', bodyStart);
  const rows = [];
  for (const m of xml.slice(bodyStart, close).matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    rows.push({ r: +attrs(m[1]).r, raw: m[0], attrs: m[1], inner: m[2] || '' });
  }
  return { head: xml.slice(0, bodyStart), rows, tail: xml.slice(close) };
}

// 행 원문에서 셀 목록(수식 본문 포함) 추출
export function rowCells(inner) {
  const out = [];
  for (const cm of inner.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const ca = attrs(cm[1]);
    const m = /^([A-Z]+)/.exec(ca.r || '');
    if (!m) continue;
    const body = cm[2] || '';
    const fm = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(body);
    const vm = /<v>([\s\S]*?)<\/v>/.exec(body);
    const im = /<is>([\s\S]*?)<\/is>/.exec(body);
    out.push({ col: colNum(m[1]), t: ca.t || 'n', s: ca.s === undefined ? null : +ca.s,
      v: vm ? unesc(vm[1]) : '', is: im ? siText(im[1]) : null,
      f: fm ? { attrs: attrs(fm[1]), text: fm[2] !== undefined ? unesc(fm[2]) : '' } : null });
  }
  return out;
}
