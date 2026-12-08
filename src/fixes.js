// 화면에서 바로 고치기: 엑셀을 열지 않고 비어 있거나 틀린 값을 앱 안에서 입력한다.
// 입력값은 decisions.fix 에만 저장하고(원본 파일 객체는 바꾸지 않음), 변환·최종 검증 직전에 사본에만 적용한다.
//  decisions.fix[보류ID]       = { qty?: 수량, pay?: 판매가(총 결제금액, 원), price?: 개당 단가(원) }
//  decisions.fix['fee|구매처'] = { rate: 수수료율(0~1) }
// 같은 사본을 변환(buildPlan)과 최종 검증(runFinal)이 함께 쓰므로 두 결과가 서로 어긋나지 않는다.

export const feeKey = route => `fee|${route}`;
const pos = v => Number.isFinite(v) && v > 0;

// 보류 사유 → 바로 고칠 수 있는 입력 종류. 없으면 null.
export function fixKind(hold) {
  const r = String(hold?.reason || '');
  if (hold?.kind !== 'row') return null;
  if (/수량이 0이거나 숫자가 아님/.test(r)) return { type: 'qty', label: '수량', unit: '개', hint: '주문서에 적힌 수량을 숫자로 입력' };
  if (/판매가\(총 실결제금액\)를 알 수 없음/.test(r)) return { type: 'pay', label: '결제금액', unit: '원', hint: '이 주문의 총 결제금액(원)을 입력' };
  if (/정산 단가 이력이 없음/.test(r)) return { type: 'price', label: '개당 단가', unit: '원', hint: '거래처와 정한 1개(1박스) 단가(원)를 입력' };
  const m = /수수료율을 학습하지 못한 구매처: (.*)$/.exec(r);
  if (m) return { type: 'fee', label: '수수료율', unit: '%', hint: '이 판매처의 수수료율을 % 로 입력(예: 6)', route: m[1] === '(비어 있음)' ? '' : m[1] };
  return null;
}

// 입력값 검사(잘못된 값은 이유를 돌려준다)
export function checkFix(kind, raw) {
  const v = Number(String(raw).replace(/[,\s원%개]/g, ''));
  if (String(raw).trim() === '' || !Number.isFinite(v)) return { ok: false, msg: '숫자만 입력하세요.' };
  if (kind.type === 'qty') return v >= 1 && Number.isInteger(v) && v <= 100000 ? { ok: true, value: v } : { ok: false, msg: '수량은 1 이상의 정수여야 해요.' };
  if (kind.type === 'fee') return v > 0 && v < 50 ? { ok: true, value: v / 100 } : { ok: false, msg: '수수료율은 0보다 크고 50 미만(%)으로 입력하세요. 예: 6' };
  return v >= 1 && v <= 100000000 ? { ok: true, value: Math.round(v) } : { ok: false, msg: '1원 이상의 금액을 입력하세요.' };
}

export function setFix(decisions, hold, kind, value) {
  decisions.fix ??= {};
  if (kind.type === 'fee') { decisions.fix[feeKey(kind.route)] = { rate: value }; return; }
  decisions.fix[hold.id] = { ...(decisions.fix[hold.id] || {}), [kind.type]: value };
}

export function clearFix(decisions, id) { if (decisions.fix) delete decisions.fix[id]; }

// 사본 만들기: 파일 행(수량·결제금액·단가 힌트)과 학습 수수료율에만 입력값을 얹는다.
export function applyFixes(learn, files, decisions) {
  const fx = decisions?.fix;
  if (!fx || !Object.keys(fx).length) return { learn, files, applied: 0 };
  let applied = 0, L = learn;
  const fees = Object.entries(fx).filter(([k, v]) => k.startsWith('fee|') && pos(v?.rate));
  if (fees.length) {
    const m = new Map(learn.online.fees);
    for (const [k, v] of fees) { m.set(k.slice(4), v.rate); applied++; }
    L = { ...learn, online: { ...learn.online, fees: m } };
  }
  const out = files.map(f => {
    const id8 = f.hash.slice(0, 8);
    let touched = false;
    const rows = f.rows.map(r => {
      const a = fx[`${id8}:${r.src.sheet ?? ''}:${r.src.row}`]; // 보류 ID와 같은 규칙(시트가 없으면 'hash::행')
      if (!a) return r;
      const n = { ...r, warnings: [...(r.warnings || [])] };
      if (pos(a.qty)) { n.qty = a.qty; n.warnings.push(`수량 ${a.qty}개는 화면에서 직접 입력한 값`); }
      if (pos(a.pay)) { n.pay = a.pay; if (!(n.gross > 0)) n.gross = a.pay; n.warnings.push(`결제금액 ${a.pay}원은 화면에서 직접 입력한 값`); }
      if (pos(a.price)) { n.priceHint = a.price; n.warnings.push(`단가 ${a.price}원은 화면에서 직접 입력한 값`); }
      touched = true; applied++;
      return n;
    });
    return touched ? { ...f, rows } : f;
  });
  return { learn: L, files: out, applied };
}
