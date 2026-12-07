// 기준 발주통합 XLSX를 복사해 온라인·위탁사·공구 3개 탭의 입력 영역만 교체한다.
// 다른 시트·스타일·정의된 이름 등은 압축 바이트 그대로 복사하고, 변경 파트는 최소한만 수정한다.
import { applyExtension } from './extend.js';
import { readZip, makeEntry, writeZip, entryText } from './zip.js';
import { splitSheet, rowCells } from './xlsx.js';
import { esc, xmlSafe, colLetter, AppError, attrs } from './util.js';
import { CHANNELS } from './learn.js';

const t = (r, c, s, text) => `<c r="${colLetter(c)}${r}"${s != null ? ` s="${s}"` : ''} t="inlineStr"><is><t xml:space="preserve">${esc(xmlSafe(text))}</t></is></c>`;
const n = (r, c, s, v) => `<c r="${colLetter(c)}${r}"${s != null ? ` s="${s}"` : ''}><v>${v}</v></c>`;
const f = (r, c, s, formula, v) => `<c r="${colLetter(c)}${r}"${s != null ? ` s="${s}"` : ''}><f>${esc(formula)}</f>${v == null || Number.isNaN(v) ? '' : `<v>${v}</v>`}</c>`;
const blank = (r, c, s) => (s != null ? `<c r="${colLetter(c)}${r}" s="${s}"/>` : '');

// 입력 행 → 열 번호별 셀 정의
function rowSpec(tab, ch, row, r) {
  const C = name => tab.cols.get(name);
  const L = name => colLetter(C(name));
  const spec = new Map();
  const S = (name, text) => { if (C(name) && text !== '' && text != null) spec.set(C(name), { k: 't', v: String(text) }); };
  const N = (name, v) => { if (C(name) && v != null && !Number.isNaN(v)) spec.set(C(name), { k: 'n', v }); };
  const F = (name, formula, v) => { if (C(name)) spec.set(C(name), { k: 'f', formula, v }); };
  S('스토어', ch); S('월', row.월); S('주', row.주); N('발주일', row.발주일); N('주문일', row.주문일); S('유,무상', row['유,무상']);
  S('행사', row.행사);
  S('구매처', row.구매처); S('상세구매처', row.상세구매처); S('제품명', row.제품명); S('상세상품', row.상세상품);
  N('수량', row.수량);
  const K = `${L('수량')}${r}`, O = `${L('판매가')}${r}`, Nn = `${L('정산가')}${r}`;
  F('수량(알)', `${K}*${row.units}`, row.수량 * row.units);
  if (ch === '온라인') {
    N('판매가', row.판매가);
    const settle = row.판매가 == null ? null : row.판매가 * (1 - row.fee);
    F('정산가', `${O}*${+(1 - row.fee).toFixed(4)}`, settle);
    if (row.판매가 != null) { F('단가', `${O}/${K}`, row.판매가 / row.수량); F('수수료율', `(${O}-${Nn})/${O}`, row.판매가 ? (row.판매가 - settle) / row.판매가 : 0); }
  } else {
    F('정산가', `${K}*${row.price}`, row.수량 * row.price);
    F('판매가', `${Nn}`, row.수량 * row.price);
    F('단가', `${O}/${K}`, row.price);
    N('배송비', row.배송비); S('비고', row.비고);
  }
  S('구매자명', row.구매자명); S('구매자연락처', row.구매자연락처);
  S('수취인명', row.수취인명); S('수취인 연락처', row['수취인 연락처']); S('우편번호', row.우편번호); S('주소', row.주소); S('배송메세지', row.배송메세지);
  S('택배사', row.택배사); S('주문고유번호', row.주문고유번호); if (ch === '온라인') S('품목번호', row.품목번호);
  return spec;
}

export async function exportWorkbook(learn, plan, opt = {}) {
  const book = learn.book;
  const entries = new Map(book.entries); // 얕은 복사(원본 파트는 그대로)
  const changed = new Map();             // path → 새 XML 문자열
  const report = { tabs: {}, calcChainRemoved: false, review: plan.review };
  const filterUpdates = new Map();
  let wbText = null;

  for (const ch of CHANNELS) {
    const tab = learn.tabs[ch];
    const list = plan.rows[ch];
    let xml = await book.text(tab.path);
    let extended = 0;
    if (list.length > tab.capacity) {
      if (!tab.extend?.ok) throw new AppError(`'${ch}' 탭 입력 용량(${tab.capacity}행)을 넘었고 행 확장이 불가능합니다: ${(tab.extend?.blockers || []).join(' / ')}`);
      extended = list.length - tab.capacity;
      const r = await applyExtension({ ...book, text: async p => changed.get(p) ?? (p === 'xl/workbook.xml' && wbText != null ? wbText : await book.text(p)) }, tab, tab.below, extended, wbText ?? await book.text('xl/workbook.xml'), tab.dataStart + list.length - 1);
      xml = r.tabXml; wbText = r.wb;
      for (const [pth, txt] of r.others) changed.set(pth, txt);
    }
    const { head, rows, tail } = splitSheet(xml);
    const byRow = new Map(rows.map(r => [r.r, r]));
    const newEnd = Math.max(tab.areaEnd, tab.sharedMax, tab.dataStart + list.length - 1);
    const out = [];
    for (const r of rows) if (r.r < tab.dataStart) out.push(r.raw);
    const maxCol = tab.lastCol;
    for (let r = tab.dataStart; r <= newEnd; r++) {
      const old = byRow.get(r);
      const oldCells = old ? new Map(rowCells(old.inner).map(c => [c.col, c])) : new Map();
      const idx = r - tab.dataStart;
      const spec = idx < list.length ? rowSpec(tab, ch, list[idx], r) : new Map();
      const cells = [];
      const unitCol = tab.cols.get('단가');
      for (let c = 1; c <= maxCol; c++) {
        const style = oldCells.get(c)?.s ?? tab.styles.get(c) ?? null;
        const s = spec.get(c);
        // 영역 아래에 미리 채워져 있던 '단가' 수식(O/K)은 그대로 되살린다(캐시값 없음 → 열 때 재계산)
        if (!s && r > tab.areaEnd && c === unitCol && oldCells.get(c)?.f) {
          cells.push(f(r, c, style, `${colLetter(tab.cols.get('판매가'))}${r}/${colLetter(tab.cols.get('수량'))}${r}`, null));
        } else if (!s) cells.push(blank(r, c, style));
        else if (s.k === 't') cells.push(t(r, c, style, s.v));
        else if (s.k === 'n') cells.push(n(r, c, style, s.v));
        else cells.push(f(r, c, style, s.formula, s.v));
      }
      const a = old ? old.attrs : ` r="${r}"`;
      out.push(`<row${a}>${cells.join('')}</row>`);
    }
    for (const r of rows) if (r.r > newEnd) out.push(r.raw);
    // 영역 안(areaEnd 이하)에서 새 행 수보다 많았던 기존 행은 위 루프에서 이미 비움 처리됨.
    let newHead = head.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:${colLetter(maxCol)}${Math.max(newEnd, rows.at(-1)?.r || 1)}"/>`);
    let newTail = tail;
    const lastDataRow = Math.max(tab.dataStart, tab.dataStart + list.length - 1);
    newTail = newTail.replace(/<autoFilter ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/, (m, a1, r1, a2) => {
      filterUpdates.set(ch, `$${a1}$${r1}:$${a2}$${lastDataRow}`);
      return `<autoFilter ref="${a1}${r1}:${a2}${lastDataRow}"`;
    });
    changed.set(tab.path, newHead + out.join('') + newTail);
    report.tabs[ch] = { written: list.length, cleared: Math.max(0, tab.existing - list.length), capacity: tab.capacity, extended };
  }

  // workbook.xml: 전체 재계산 지정 + _FilterDatabase 범위 갱신
  let wb = wbText ?? await book.text('xl/workbook.xml');
  if (/<calcPr\b[^>]*\/>/.test(wb)) {
    wb = wb.replace(/<calcPr\b([^>]*?)\/>/, (m, a) => (/fullCalcOnLoad=/.test(a) ? m : `<calcPr${a} fullCalcOnLoad="1"/>`));
  } else if (/<\/workbook>/.test(wb)) {
    wb = wb.replace(/(<extLst>|<\/workbook>)/, '<calcPr fullCalcOnLoad="1"/>$1');
  }
  const sheetIdx = new Map(book.sheets.map((s, i) => [s.name, i]));
  for (const [ch, ref] of filterUpdates) {
    const li = sheetIdx.get(ch);
    wb = wb.replace(new RegExp(`(<definedName\\b[^>]*name="_xlnm\\._FilterDatabase"[^>]*localSheetId="${li}"[^>]*>)([^<]*)(</definedName>)`),
      (m, a, body, z) => `${a}${body.replace(/\$[A-Z]+\$\d+:\$[A-Z]+\$\d+/, ref)}${z}`);
  }
  changed.set('xl/workbook.xml', wb);

  // calcChain 제거(셀이 바뀐 상태의 오래된 체인은 손상 원인)
  if (entries.has('xl/calcChain.xml')) {
    entries.delete('xl/calcChain.xml'); report.calcChainRemoved = true;
    const ct = await book.text('[Content_Types].xml');
    changed.set('[Content_Types].xml', ct.replace(/<Override\b[^>]*calcChain[^>]*\/>/g, ''));
    const rels = await book.text('xl/_rels/workbook.xml.rels');
    changed.set('xl/_rels/workbook.xml.rels', rels.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g, ''));
  }

  for (const [path, text] of changed) entries.set(path, await makeEntry(path, text, entries.get(path)));
  const bytes = writeZip(entries.values());
  const check = await verifyExport(bytes, book.entries, learn, plan, changed);
  return { bytes, report: { ...report, check }, filename: opt.filename };
}

// 내보낸 파일 자체 점검: 변경하지 않은 파트의 동일성, 3탭 행 수, XML 균형
export async function verifyExport(bytes, original, learn, plan, changed) {
  const z = readZip(bytes);
  const problems = [];
  let identical = 0;
  for (const [name, e] of original) {
    if (name === 'xl/calcChain.xml') continue;
    const o = z.get(name);
    if (!o) { problems.push(`파트 누락: ${name}`); continue; }
    if (changed.has(name)) continue;
    if (o.crc === e.crc && o.csize === e.csize && o.usize === e.usize) identical++; else problems.push(`변경되면 안 되는 파트가 달라짐: ${name}`);
  }
  for (const ch of CHANNELS) {
    const tab = learn.tabs[ch];
    const xml = await entryText(z.get(tab.path));
    const { rows } = splitSheet(xml);
    const dcol = tab.cols.get('상세상품');
    let count = 0;
    for (const r of rows) {
      if (r.r < tab.dataStart || r.r > tab.dataStart + plan.rows[ch].length + 5) continue;
      const c = rowCells(r.inner).find(x => x.col === dcol);
      if (c && (c.is || c.v)) count++;
    }
    if (count < plan.rows[ch].length) problems.push(`${ch} 탭 기록 행 수 불일치(${count}/${plan.rows[ch].length})`);
    if (!/<\/worksheet>\s*$/.test(xml) || (xml.match(/<row\b/g) || []).length !== (xml.match(/<\/row>|<row\b[^>]*\/>/g) || []).length) problems.push(`${ch} 탭 XML 구조 이상`);
  }
  void attrs;
  return { identicalParts: identical, totalParts: original.size, problems };
}
