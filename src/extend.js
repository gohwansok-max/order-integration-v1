// 입력 영역 행 확장: 영역 아래(요약표·작업 영역)를 k행 아래로 밀고 모든 참조를 함께 갱신한다.
// 안전하게 밀 수 없는 구조(병합·표·차트·피벗·도형·하이퍼링크 등)가 있으면 확장하지 않고 이유를 보고한다.
// 확장은 '행 삽입' 의미를 따른다: S행 이상을 가리키는 참조는 +k, S행 앞에서 시작해 S행 이상에서 끝나는 범위는 끝만 +k.
import { colLetter, colNum, esc, unesc } from './util.js';

export const MAX_EXTEND = 5000; // 한 번에 늘릴 수 있는 최대 행 수(안전 상한)

// ── 참조 이동 ────────────────────────────────────────────
const shiftRow = (r, S, k) => (r >= S ? r + k : r);

// 한 구역의 A1 참조(예: $A$104:$A$5121, K2)를 이동. 열 전체/행 전체 참조는 호출 전에 걸러낸다.
export function shiftRange(text, S, k) {
  return text.replace(/(\$?[A-Z]{1,3})(\$?)(\d+)(?::(\$?[A-Z]{1,3})(\$?)(\d+))?/g, (m, c1, d1, r1, c2, d2, r2) => {
    if (r2 === undefined) return `${c1}${d1}${shiftRow(+r1, S, k)}`;
    const a = +r1, b = +r2;
    // 입력 영역의 마지막 미리 서식된 행(S-1)에서 끝나는 범위는 '영역 전체'를 뜻하므로 새 행까지 늘린다.
    const nb = a < S && b === S - 1 ? b + k : shiftRow(b, S, k);
    return `${c1}${d1}${shiftRow(a, S, k)}:${c2}${d2}${nb}`;
  });
}

// 수식 문자열 안에서 대상 시트를 가리키는 참조만 이동.
// own=true면 시트 접두사 없는 참조도 대상 시트의 참조다(수식이 대상 시트 안에 있을 때).
export function shiftFormula(formula, sheet, own, S, k) {
  const parts = formula.split(/("(?:[^"]|"")*")/); // 문자열 리터럴은 건드리지 않음
  const q = sheet.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(
    `(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.가-힣]+))!)?(\\$?[A-Z]{1,3}\\$?\\d+(?::\\$?[A-Z]{1,3}\\$?\\d+)?)(?![A-Za-z0-9_(])`, 'g');
  void q;
  return parts.map((p, i) => (i % 2 ? p : p.replace(re, (m, quoted, bare, ref, off, whole) => {
    const prev = off > 0 ? whole[off - 1] : '';
    if (!quoted && !bare && /[A-Za-z0-9_.가-힣!']/.test(prev)) return m; // 이름의 일부
    const sh = quoted ? quoted.replace(/''/g, "'") : bare;
    const target = sh ? sh === sheet : own;
    if (!target) return m;
    const prefix = m.slice(0, m.length - ref.length);
    return prefix + shiftRange(ref, S, k);
  }))).join('');
}

// sqref/ref 목록("A1:B2 C3")에서 이동
export const shiftSqref = (sqref, S, k) => sqref.split(/\s+/).map(x => shiftRange(x, S, k)).join(' ');


// 대상 탭의 관계 파트에서 피벗 테이블 경로와 그 밖의 막아야 할 관계를 찾는다.
async function tabRels(book, tab) {
  const out = { pivots: [], other: [] };
  const relPath = tab.path.replace(/^(.*\/)([^/]+)$/, '$1_rels/$2.rels');
  if (!book.entries.has(relPath)) return out;
  const rel = await book.text(relPath);
  for (const m of rel.matchAll(/<Relationship\b[^>]*>/g)) {
    const type = /Type="[^"]*\/([A-Za-z]+)"/.exec(m[0])?.[1] || '';
    const target = /Target="([^"]+)"/.exec(m[0])?.[1] || '';
    if (type === 'pivotTable') out.pivots.push(target.replace(/^\.\.\//, 'xl/'));
    else if (/^(table|comments|vmlDrawing|drawing|oleObject|image|hyperlink)$/i.test(type) && type.toLowerCase() !== 'hyperlink') out.other.push(type);
  }
  return out;
}

// ── 분석(읽기 전용) ───────────────────────────────────────
// 시트 XML에서 '이 구조가 있으면 밀면 안 된다' 요소를 찾는다.
function structureBlockers(xml, S) {
  const out = [];
  for (const m of xml.matchAll(/<mergeCell\b[^>]*ref="([^"]+)"/g)) {
    const rs = [...m[1].matchAll(/\d+/g)].map(x => +x[0]);
    if (Math.max(...rs) >= S) out.push(`병합 셀 ${m[1]}`);
  }
  if (/<tableParts\b/.test(xml)) out.push('표(Table)');
  if (/<drawing\b|<legacyDrawing\b|<picture\b|<oleObjects\b|<controls\b/.test(xml)) out.push('도형/차트/그림/컨트롤');
  if (/<hyperlinks\b/.test(xml)) out.push('하이퍼링크');
  if (/<rowBreaks\b|<colBreaks\b/.test(xml)) out.push('페이지 나누기');
  if (/<ignoredErrors\b|<sheetProtection\b/.test(xml)) out.push('시트 보호/오류 무시 범위');
  return out;
}

// 공유 수식(shared)의 ref 범위가 S를 가로지르면 안전하게 이동할 수 없다.
function sharedCrossing(xml, S) {
  const bad = [];
  for (const m of xml.matchAll(/<f\b[^>]*t="shared"[^>]*ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/g)) {
    if (+m[2] < S && +m[4] >= S) bad.push(`공유 수식 ${m[1]}${m[2]}:${m[3]}${m[4]}가 이동 경계(${S}행)를 가로지름`);
  }
  return bad;
}

const hasWholeRowOrCol = f => /(^|[^A-Za-z0-9_$])\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![A-Za-z0-9_(])|(^|[^A-Za-z0-9_$])\$?\d+:\$?\d+(?![A-Za-z0-9_(])/.test(f);

// 대상 탭을 S행부터 아래로 밀 수 있는지 분석한다. 결과: { ok, blockers[], refs:{sheet:count} }
export async function analyzeExtension(book, tab, S) {
  const blockers = [];
  if (!isFinite(S)) return { ok: true, blockers, refs: {} };
  const own = await book.text(tab.path);
  for (const b of structureBlockers(own, S)) blockers.push(`'${tab.name}' 탭의 ${b}`);
  for (const b of sharedCrossing(own, S)) blockers.push(`'${tab.name}' 탭의 ${b}`);
  const refs = {};
  const needle = tab.name;
  for (const sh of book.sheets) {
    if (sh.path === tab.path) continue;
    const xml = await book.text(sh.path);
    let c = 0;
    for (const m of xml.matchAll(/<f\b[^>]*>([^<]*)<\/f>/g)) {
      const f = unesc(m[1]);
      if (!f.includes(needle)) continue;
      c++;
      if (hasWholeRowOrCol(f)) blockers.push(`'${sh.name}' 시트의 열/행 전체 참조 수식(${f.slice(0, 40)})`);
    }
    if (c) refs[sh.name] = c;
  }
  // 차트의 계열 참조·외부 링크가 대상 시트를 가리키면 막는다(피벗 캐시 원본은 적용 단계에서 범위를 갱신)
  const esc2 = needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const chartRef = new RegExp(`<c:f>[^<]*(?:'${esc2}'|${esc2})!`);
  for (const [name] of book.entries) {
    if (!/\.xml$/.test(name)) continue;
    if (/^xl\/charts\/chart/.test(name)) { if (chartRef.test(await book.text(name))) blockers.push(`${name}의 차트 계열이 '${tab.name}' 시트를 참조`); }
    else if (/^xl\/externalLinks\//.test(name)) { if ((await book.text(name)).includes(needle)) blockers.push(`${name}에서 '${tab.name}' 시트를 참조(외부 링크)`); }
  }
  // 대상 탭 안의 피벗 테이블: 전부 이동 경계(S행) 아래에 있으면 위치만 옮기고 열 때 새로 고침. 그 밖의 표·메모·도형은 막는다.
  const rel = await tabRels(book, tab);
  if (rel.other.length) blockers.push(`'${tab.name}' 탭에 ${rel.other.join(', ')}(표/메모/도형) 관계가 있음`);
  for (const pv of rel.pivots) {
    const loc = /<location\b[^>]*\bref="[A-Z]+(\d+):/.exec(await book.text(pv));
    if (!loc || +loc[1] < S) blockers.push(`'${tab.name}' 탭 피벗 테이블 ${pv.split('/').pop()}이(가) 이동 경계(${S}행)보다 위에 있음`);
  }
  return { ok: blockers.length === 0, blockers, refs };
}

// ── 적용 ────────────────────────────────────────────────
// 대상 탭 XML을 S행부터 k행 밀어 새 XML과 함께, 다른 시트·정의 이름에 필요한 변경을 돌려준다.
//  tabXml:  대상 탭 원본 XML(데이터 영역 행은 이후 export가 다시 쓰므로 여기서는 S행 이상만 이동)
//  반환: { tabXml, others: Map(path → 새 XML), wb(정의 이름 갱신된 workbook.xml) }
export async function applyExtension(book, tab, S, k, wbXml, newLast) {
  const others = new Map();
  const tabXml = shiftTabXml(await book.text(tab.path), tab, S, k);
  for (const sh of book.sheets) {
    if (sh.path === tab.path) continue;
    const xml = await book.text(sh.path);
    let changed = false;
    const next = xml.replace(/(<f\b[^>]*>)([^<]*)(<\/f>)/g, (m, a, body, z) => {
      const dec = unesc(body);
      if (!dec.includes(tab.name)) return m;
      const nd = shiftFormula(dec, tab.name, false, S, k);
      if (nd === dec) return m;
      changed = true;
      return a + esc(nd) + z;
    });
    if (changed) others.set(sh.path, next);
  }
  // 이 탭 안 피벗 테이블 위치 이동 + 그 피벗이 쓰는 캐시를 열 때 새로 고침
  const rel = await tabRels(book, tab);
  const cacheIds = new Set();
  for (const pv of rel.pivots) {
    const x = await book.text(pv);
    others.set(pv, x.replace(/(<location\b[^>]*\bref=")([^"]+)(")/, (m, a, ref, z) => a + shiftRange(ref, S, k) + z));
    const cid = /\bcacheId="(\d+)"/.exec(x)?.[1]; if (cid) cacheIds.add(cid);
  }
  if (cacheIds.size) {
    const wbRels = await book.text('xl/_rels/workbook.xml.rels');
    for (const cid of cacheIds) {
      const rid = new RegExp(`<pivotCache\\b[^>]*\\bcacheId="${cid}"[^>]*\\br:id="([^"]+)"`).exec(wbXml)?.[1]
        || new RegExp(`<pivotCache\\b[^>]*\\br:id="([^"]+)"[^>]*\\bcacheId="${cid}"`).exec(wbXml)?.[1];
      const tgt = rid && new RegExp(`<Relationship\\b[^>]*\\bId="${rid}"[^>]*\\bTarget="([^"]+)"|<Relationship\\b[^>]*\\bTarget="([^"]+)"[^>]*\\bId="${rid}"`).exec(wbRels);
      const path = tgt && 'xl/' + (tgt[1] || tgt[2]).replace(/^\/?(xl\/)?/, '');
      if (!path || !book.entries.has(path)) continue;
      const cx = others.get(path) ?? await book.text(path);
      if (!/\brefreshOnLoad=/.test(cx)) others.set(path, cx.replace(/<pivotCacheDefinition\b/, '<pivotCacheDefinition refreshOnLoad="1"'));
    }
  }
  // 피벗 캐시 원본이 이 탭이면: 입력 영역 끝까지 잡던 범위는 새 마지막 행까지, 아래 영역을 잡던 범위는 이동. 열 때 새로 고침.
  const esc2 = tab.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  for (const [pth] of book.entries) {
    if (!/^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/.test(pth)) continue;
    const x = others.get(pth) ?? await book.text(pth);
    if (!new RegExp(`<worksheetSource\\b[^>]*\\bsheet="${esc2}"`).test(x)) continue;
    let nx = x.replace(/(<worksheetSource\b[^>]*\bref=")([A-Z]+)(\d+):([A-Z]+)(\d+)(")/, (m, a, c1, r1, c2, r2, z) => {
      const e = +r2, b = +r1;
      const ne = (b < S && e >= tab.areaEnd && e < S) ? Math.max(e, newLast) : shiftRow(e, S, k);
      return `${a}${c1}${shiftRow(b, S, k)}:${c2}${ne}${z}`;
    });
    if (!/\brefreshOnLoad=/.test(nx)) nx = nx.replace(/<pivotCacheDefinition\b/, '<pivotCacheDefinition refreshOnLoad="1"');
    if (nx !== x) others.set(pth, nx);
  }
  // workbook.xml 정의 이름(_FilterDatabase는 export가 따로 처리)
  const wb = wbXml.replace(/(<definedName\b(?![^>]*name="_xlnm\._FilterDatabase")[^>]*>)([^<]*)(<\/definedName>)/g, (m, a, body, z) => {
    const dec = unesc(body);
    if (!dec.includes(tab.name)) return m;
    return a + esc(shiftFormula(dec, tab.name, false, S, k)) + z;
  });
  return { tabXml, others, wb };
}

function shiftTabXml(xml, tab, S, k) {
  // 행/셀 위치, 수식, 공유 수식 ref
  const mapRow = (m, attrsText, inner) => {
    const r = +/\br="(\d+)"/.exec(attrsText)[1];
    const nr = r >= S ? r + k : r;
    const a2 = attrsText.replace(/\br="\d+"/, `r="${nr}"`);
    const inner2 = inner.replace(/<c\b([^>]*?)\br="([A-Z]+)(\d+)"/g, (mm, pre, col, rr) => `<c${pre}r="${col}${shiftRow(+rr, S, k)}"`)
      .replace(/(<f\b[^>]*>)([^<]*)(<\/f>)/g, (mm, a, body, z) => a + esc(shiftFormula(unesc(body), tab.name, true, S, k)) + z)
      .replace(/(<f\b[^>]*\bref=")([^"]+)(")/g, (mm, a, ref, z) => a + shiftRange(ref, S, k) + z);
    return `<row${a2}>${inner2}</row>`;
  };
  let out = xml.replace(/<row\b([^>]*[^/])>([\s\S]*?)<\/row>/g, mapRow);
  out = out.replace(/<row\b([^>]*?)\/>/g, (m, a) => { const r = +/\br="(\d+)"/.exec(a)[1]; return r >= S ? `<row${a.replace(/\br="\d+"/, `r="${r + k}"`)}/>` : m; });
  // 조건부 서식 / 데이터 유효성 / 병합(막지 않은 범위 밖) / dimension
  out = out.replace(/(<conditionalFormatting\b[^>]*\bsqref=")([^"]+)(")/g, (m, a, s, z) => a + shiftSqref(s, S, k) + z)
    .replace(/(<dataValidation\b[^>]*\bsqref=")([^"]+)(")/g, (m, a, s, z) => a + shiftSqref(s, S, k) + z)
    .replace(/(<(?:formula|formula1|formula2)>)([^<]*)(<\/(?:formula|formula1|formula2)>)/g, (m, a, body, z) => a + esc(shiftFormula(unesc(body), tab.name, true, S, k)) + z)
    .replace(/(<mergeCell\b[^>]*\bref=")([^"]+)(")/g, (m, a, s, z) => a + shiftRange(s, S, k) + z)
    .replace(/(<selection\b[^>]*\bsqref=")([^"]+)(")/g, (m, a, s, z) => a + shiftSqref(s, S, k) + z);
  return out;
}

export { colLetter, colNum };
