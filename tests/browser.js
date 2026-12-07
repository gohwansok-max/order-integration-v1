import { processOrders, summarize, parseCsv, validateConfig } from '../engine.js';
import { exportWorkbook, openWorkbook, sha256 } from '../workbook.js';

const assert = (condition, message) => { if (!condition) throw new Error(message); };
async function rejects(action, message) {
  try { await action(); }
  catch (error) { assert(error.message.includes(message), '잘못된 차단 사유 · ' + error.message); return; }
  throw new Error('예상한 차단이 발생하지 않음 · ' + message);
}
const path = name => '../examples/' + name;
const binary = name => fetch(path(name)).then(response => response.arrayBuffer());
const attachment = (name, bytes, kind = 'xlsx') => ({
  name, kind, size: bytes.byteLength, arrayBuffer: async () => bytes
});
const csv = (text, name = 'demo-cafe24.csv') => attachment(name, new TextEncoder().encode(text).buffer, 'csv');
const editableZip = async (bytes, change) => {
  const zip = await JSZip.loadAsync(bytes);
  const sheet = 'xl/worksheets/sheet1.xml';
  zip.file(sheet, change(await zip.file(sheet).async('string')));
  return zip.generateAsync({ type: 'arraybuffer' });
};

async function run() {
  const [config, template, cafe, vendor, group, unknown] = await Promise.all([
    fetch(path('demo-config.json')).then(response => response.json()), ...[
      'demo-template.xlsx', 'demo-cafe24.csv', 'demo-vendor.xlsx', 'demo-group.xlsx', 'demo-unknown.xlsx'
    ].map(binary)
  ]);
  const files = [
    attachment('filename-with-date-20261126.csv', cafe, 'csv'), attachment('demo-vendor.xlsx', vendor),
    attachment('주피앤디 발주.xlsx', group)
  ];
  const snapshot = await sha256(template);
  const ok = await processOrders(config, files);
  assert(!ok.hasHolds && ok.orders.length === 5, '정상 5행');
  assert(ok.reports.map(r => r.channel).join() === '온라인,위탁사,공구', '세 채널 및 주피앤디');
  assert(ok.orders[0].quantity === 2 && ok.orders[0].pieces === 60 && ok.orders[0].shipDate === '', '박스 주문 단위와 출고일');
  assert(ok.orders[0].detail === '블랙-30 [A]' && ok.orders[4].detail === '블랙-30 [G]', '태그 원문');
  assert(ok.orders[0].orderId === '000101' && ok.orders[0].postalCode === '01234' &&
    ok.orders[0].phone === '01000000000' && ok.orders[0].note.includes('\n'), '문자열과 CSV 줄바꿈');
  assert(ok.orders[2].product === '벌크-블랙' && ok.orders[2].detail === '벌크-50블랙 [V]' &&
    ok.orders[3].detail === '벌크-100블랙 [V]', '벌크 입수별 매핑');
  assert(summarize(ok.orders).map(item => [String(item.quantity), String(item.pieces)].join(':')).join() ===
    '3:90,2:100,1:100,1:30', '동일 주소 별도 주문 및 가상 합계');
  const blockedFiles = [...files, attachment('이름만 바꾼 위탁사.xlsx', vendor), attachment('demo-vendor 다른 양식.xlsx', unknown)];
  const blocked = await processOrders(config, blockedFiles);
  assert(blocked.orders.length === 5 && blocked.reports[3].duplicate && blocked.hasHolds &&
    blocked.reports[4].holds[0].reason.includes('시트·헤더'), '바이트 중복 및 파일명만 일치');
  const conflictFiles = [attachment('demo-vendor 잘못된 파일명.xlsx', group)];
  const conflict = await processOrders(config, conflictFiles);
  assert(!conflict.orders.length && conflict.reports[0].choices[0].id === 'group-demo', '충돌 시 자동 분류 금지');
  const confirmed = await processOrders(config, conflictFiles, { overrides: { 1: 'group-demo' }, shipDate: '2026-11-27' });
  assert(confirmed.orders[0].channel === '공구' && confirmed.orders[0].shipDate === '2026-11-27', '거래처 수동 확인');
  const impossible = await processOrders(config, [attachment('demo-vendor.xlsx', unknown)], { overrides: { 1: 'vendor-demo' } });
  assert(impossible.hasHolds && !impossible.orders.length, '미등록 양식 수동 우회 금지');

  const raw = new TextDecoder().decode(cafe);
  for (const [from, to, reason] of [
    ['B-30', 'MISSING', '품목 매핑'], ['박스,30,2', '박스,100,2', '충돌'],
    ['블랙,30개입', '블랙 세트,30개입', '세트'], ['박스,30,2', '박스,30,1.5', '양의 정수'],
  ]) {
    const result = await processOrders(config, [csv(raw.replace(from, to))]);
    assert(result.orders.length === 1 && result.reports[0].read === 2 && result.reports[0].holds[0].reason.includes(reason), reason);
  }
  const ambiguous = structuredClone(config);
  ambiguous.mappings.push(structuredClone(config.mappings[0]));
  const review = await processOrders(ambiguous, files);
  assert(review.reports[0].holds.length === 2 && review.reports[0].holds[0].reason.includes('여러 개'), '매핑 중복 보류');
  assert(parseCsv('a,"b,b","a""b"\r\n', ',')[0].join('|') === 'a|b,b|a"b', 'CSV 따옴표와 쉼표');
  await rejects(() => parseCsv('a,"b', ','), '닫히지');
  const numeric = await editableZip(group, xml => xml.replace(/<c r="A3"[^>]*>.*?<\/c>/, '<c r="A3" t="n"><v>301</v></c>'));
  const numericReview = await processOrders(config, [attachment('demo-group.xlsx', numeric)]);
  assert(numericReview.hasHolds && numericReview.reports[0].holds[0].reason.includes('문자열'), '숫자형 식별자 보류');

  const bytes = await exportWorkbook(template, config.template, ok.orders);
  assert(await sha256(template) === snapshot, '입력 바이트 보존');
  const original = await openWorkbook(template);
  const result = await openWorkbook(bytes);
  const targetPaths = [...original.sheets.values()].slice(0, 3);
  const entries = archive => Object.values(archive.files).filter(entry => !entry.dir).map(entry => entry.name).sort();
  assert(entries(original.zip).join() === entries(result.zip).join(), 'ZIP 파트 목록 보존');
  for (const path of entries(original.zip).filter(path => !targetPaths.includes(path))) {
    const oldBytes = await original.zip.file(path).async('uint8array');
    const newBytes = await result.zip.file(path).async('uint8array');
    assert(await sha256(oldBytes) === await sha256(newBytes), '비대상 파트 바이트 보존 · ' + path);
  }
  for (const [name, area] of Object.entries(config.template.sheets)) {
    const before = await original.readSheet(name);
    const after = await result.readSheet(name);
    const changes = ok.orders.filter(order => order.channel === name);
    for (const [index, order] of changes.entries()) {
      const row = after.rows.get(area.start + index);
      for (const [field, column] of Object.entries(area.columns)) {
        const cell = row.get(column.charCodeAt(0) - 64);
        const value = await result.value(cell);
        assert(value.text === String(order[field]), name + ' 출력 셀 값 · ' + field);
        assert(value.type === (typeof order[field] === 'number' ? 'number' : order[field] ? 'text' : 'blank'), '출력 셀 유형');
        if (order[field] !== '') {
          const prior = before.rows.get(area.start + index).get(column.charCodeAt(0) - 64);
          assert(cell.getAttribute('s') === prior.getAttribute('s'), '셀 서식 ID 보존');
          cell.replaceWith(prior.cloneNode(true));
        }
      }
    }
    const serialize = new XMLSerializer();
    assert(serialize.serializeToString(before.doc) === serialize.serializeToString(after.doc),
      '입력 셀 외 대상 시트 XML 보존 · 헤더, 병합, 서식, 수식');
  }

  const changed = await editableZip(template, xml => xml.replace(/<c r="B3"([^>]*)><\/c>/,
    '<c r="B3" s="2" t="inlineStr"><is><t>가상 기존 주문</t></is></c>'));
  await rejects(() => exportWorkbook(changed, config.template, ok.orders), '승인된 기준');
  const wrong = { ...config.template, sha256: await sha256(changed) };
  await rejects(() => exportWorkbook(changed, wrong, ok.orders), '기존 주문');
  const filled = await editableZip(changed, xml => xml.replace(/<c r="B9"([^>]*)><\/c>/,
    '<c r="B9" s="2" t="inlineStr"><is><t>가상 남은 주문</t></is></c>'));
  const replacement = await exportWorkbook(filled, { ...wrong, sha256: await sha256(filled), replaceOrders: true }, ok.orders);
  const replacedBook = await openWorkbook(replacement);
  const online = await replacedBook.readSheet('온라인');
  assert((await replacedBook.value(online.rows.get(3).get(2))).text === '000101', '기존 주문 교체');
  assert((await replacedBook.value(online.rows.get(9).get(2))).type === 'blank', '남은 기존 주문 제거');
  const formula = await editableZip(template, xml => xml.replace(/<c r="B3"([^>]*)><\/c>/,
    '<c r="B3" s="2"><f>1+1</f><v>2</v></c>'));
  await rejects(() => sha256(formula).then(hash =>
    exportWorkbook(formula, { ...wrong, sha256: hash, replaceOrders: true }, ok.orders)), '수식');
  const small = structuredClone(config.template);
  small.sheets['온라인'].end = 3;
  await rejects(() => exportWorkbook(template, small, ok.orders), '입력 행이 부족');
  const misroute = structuredClone(config);
  misroute.sources[2].channel = '위탁사';
  await rejects(() => validateConfig(misroute), '공구 채널');
}

run().then(() => {
  document.querySelector('#result').textContent = 'PASS';
}).catch(error => {
  document.querySelector('#result').textContent = 'FAIL · ' + error.message;
});
