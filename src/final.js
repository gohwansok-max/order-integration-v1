// 출고 전 최종 검증 실행: 같은 회차(같은 입력·결정·설정)에서 발주통합·B-type·포장리스트를 한 번에 만들고,
// 만든 바이트를 그대로 다시 읽어 대조한다. 입력·결정·설정이 하나라도 바뀌면 회차 코드(fingerprint)가 달라져 이전 통과는 무효다.
import { exportWorkbook } from './export.js';
import { makeInvoiceXlsx, makeSheets } from './invoice.js';
import { makePackingXlsx, PACK_FORMAT_NOTE } from './pack.js';
import { verifyBundle } from './verify.js';
import { sha256Hex, enc } from './util.js';
import { itemKey } from './pack.js';

// 회차 코드: 입력 파일 해시 + 사용자 결정 + 설정 + 송하인 + 승인 + 이미 출고한 행. (개인정보 원문은 해시에만 쓰고 보관·표시하지 않는다)
export async function makeFingerprint(files, ctx) {
  const body = JSON.stringify({
    files: files.map(f => f.hash).sort(), d: ctx.decisions, outDate: ctx.outDate, week: ctx.week || null,
    ch: [...(ctx.invoiceChannels || [])].sort(), merge: !!ctx.mergeSamePerson, ap: ctx.approvals || {}, ack: ctx.packAck || {},
    shipped: [...(ctx.shipped || [])].sort(), sender: ctx.sender || {},
  });
  return sha256Hex(enc.encode(body));
}

export async function runFinal({ learn, plan, files, ctx }) {
  const fingerprint = await makeFingerprint(files, ctx);
  const fp8 = fingerprint.slice(0, 8);
  const wb = await exportWorkbook(learn, plan);
  const invoice = await makeInvoiceXlsx(plan.invoice.invoices, ctx.sender);
  const packing = await makePackingXlsx(plan.invoice, { outDate: ctx.outDate, fp8 });
  const bytes = { workbook: wb.bytes, invoice, packing };
  const result = await verifyBundle({ learn, plan, files, bytes, opt: {
    approvals: ctx.approvals, mergeSamePerson: ctx.mergeSamePerson, invoiceChannels: ctx.invoiceChannels, shipped: ctx.shipped, sender: ctx.sender, fp8, newItems: ctx.decisions?.newItems } });
  if (wb.report.check.problems.length) {
    result.checks.push({ id: 'selfcheck', title: '발주통합 자체 점검(다른 파트 동일성 등)', fix: '5단계 발주통합 만들기', status: 'fail', counts: {},
      items: wb.report.check.problems.map(m => ({ level: 'fail', msg: m })) });
    result.status = 'fail';
  }
  const report = await makeVerifyXlsx(result, fp8);
  return { fingerprint, fp8, bytes: { ...bytes, report }, result, exportReport: wb.report };
}

const LEVEL = { fail: '실패', review: '확인 필요', info: '참고', pass: '통과' };
export async function makeVerifyXlsx(result, fp8 = '') {
  const label = { pass: '통과', review: '확인 필요', fail: '실패' };
  const sum = [['항목', '판정', '수정할 단계', '요약'], ...result.checks.map(c => [c.title, label[c.status], c.status === 'pass' ? '' : (c.fix || ''), `${c.items.filter(i => i.level === 'fail').length}건 실패 · ${c.items.filter(i => i.level === 'review').length}건 확인 필요`])];
  const head = [[`출고 전 최종 검증 — 종합 ${label[result.status]}`], [result.kind], [`회차 ${fp8}`], [`※ ${result.realDataNote}`], [`※ 포장리스트 ${PACK_FORMAT_NOTE}`], []];
  const issues = [['판정', '파일', '시트', '원본 행', '대상 탭', '탭 행', '내용', '수정할 단계'],
    ...result.checks.flatMap(c => c.items.filter(i => i.level !== 'info').map(i => [LEVEL[i.level], i.file || '', i.sheet || '', i.row ?? '', i.tab || '', i.tabRow ?? '', `[${c.title}] ${i.msg}`, i.fix || c.fix || '']))];
  const files = [['파일', '채널', '거래처', '원본 유효 행', '변환(원본 행)', '발주통합 행', '보류', '사유 남긴 제외', '상태'],
    ...result.fileTable.map(r => [r.name, r.channel, r.vendor, r.read, r.converted, r.outRows, r.held, r.excluded, r.status])];
  const items = [['품목', '계산(판매단위)', '발주통합', 'B-type', '포장리스트 상품명', '포장리스트 합계표', '낱개 계산', '낱개 발주통합', '낱개 합계표', '일치'],
    ...result.itemRows.map(r => [r.item, r.plan, r.workbook, r.btype, r.packingRows, r.packing, r.pcsPlan, r.pcsWorkbook, r.pcsPacking, r.ok ? 'O' : 'X'])];
  const settle = [['파일', '원본 행', '탭', '탭 행', '품목', '적용', '파일 단가', 'DB 단가', '사유'],
    ...result.settleDiffs.map(d => [d.file, d.row, d.tab, d.tabRow, d.item, d.applied ?? '', d.fileUnit ?? '', d.dbUnit ?? '', d.reason])];
  const cross = [['송장 순번(B-type 행-1)', '채널', '원주문번호', '원본 파일', '시트', '원본 행', '상세상품', '수량', '받는사람(마스킹)', '송장의 모든 주문번호', '합포장'],
    ...result.crosswalk.map(x => [x.invoice, x.channel, x.orderNo, x.file, x.sheet, x.row, x.detail, x.qty, x.recipient, x.invoiceOrderNos, x.merged ? 'O' : ''])];
  return makeSheets([
    { name: '요약', rows: [...head, ...sum], widths: [46, 10, 22, 40] },
    { name: '불일치·확인목록', rows: issues, widths: [10, 30, 10, 8, 10, 8, 80, 22] },
    { name: '파일별 처리', rows: files, widths: [34, 8, 16, 12, 12, 12, 8, 14, 12] },
    { name: '품목별 수량', rows: items, widths: [20, 14, 12, 10, 16, 16, 12, 14, 12, 6] },
    { name: '정산가 차이', rows: settle, widths: [30, 8, 8, 8, 20, 10, 10, 10, 50] },
    { name: '송장 대조표', rows: cross, widths: [10, 8, 18, 30, 10, 8, 20, 6, 12, 28, 8] },
  ]);
}
export { itemKey };
