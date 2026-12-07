#!/usr/bin/env python3
"""가상 예제 파일 생성기. 실제 회사 자료·개인정보는 전혀 사용하지 않는다(모든 이름·연락처·주소는 지어낸 값).
사용: python3 tests/make_examples.py  → examples/ 에 파일 생성"""
import csv, datetime as dt, os, re, shutil, zipfile
import openpyxl
from openpyxl.styles import Font, PatternFill

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'examples')
os.makedirs(OUT, exist_ok=True)

HEAD = ['스토어', '월', '주', '발주일', '주문일', '유,무상', '구매처', '상세구매처', '제품명', '상세상품', '수량', '수량(알)', '무상출고',
        '정산가', '판매가', '배송비', '단가', '수수료율', '행사', '비고', '벌크', '띠지', '구매자명', '구매자연락처', '수취인명',
        '수취인 연락처', '우편번호', '주소', '배송메세지', '증빙 여부', '택배사', '송장번호', '주문고유번호']
ONLINE_HEAD = HEAD + ['품목번호']
OTHER_HEAD = HEAD + ['비고']
D = lambda y, m, d: dt.date(y, m, d)

# ── 가상 거래처/품목 (이름·단가는 지어낸 값) ──
VENDORS = {  # 이름: (태그, 탭, [(제품명, 상세상품(태그제외), 입수, 단가)])
    '가상업체A': ('A', '위탁사', [('블랙', '블랙', 30, 16000), ('헤이즐넛', '헤이즐넛', 30, 16000), ('디카페인30개입', '디카페인30개입', 30, 20000),
                              ('벌크-블랙', '벌크-50블랙', 50, 20000), ('벌크-블랙', '벌크-100블랙', 100, 39000), ('쇼핑백', '쇼핑백', 1, 1500)]),
    '가상업체B': ('B', '위탁사', [('블랙', '블랙', 30, 17000), ('유자차', '유자차', 30, 18000), ('더블샷', '더블샷', 12, 10000)]),
    '가상공구사': ('G', '공구', [('블랙', '블랙', 30, 11000), ('바닐라', '바닐라', 25, 11500), ('쇼핑백', '쇼핑백', 1, 1000)]),
}
ONLINE = [('블랙', '블랙', 30, 22000), ('헤이즐넛', '헤이즐넛', 30, 22000), ('유자차', '유자차', 30, 24000), ('대추차', '대추차', 30, 24000), ('생강차', '생강차', 30, 24000),
          ('디카페인30개입', '디카페인30개입', 30, 21000), ('디카페인10개입', '디카페인10개입', 10, 13000), ('슈가프리', '슈가프리', 12, 9000),
          ('벌크-블랙', '벌크-50블랙', 50, 33000), ('벌크-블랙', '벌크-100블랙', 100, 52000), ('벌크-헤이즐넛', '벌크-100헤이즐넛', 100, 52000),
          ('벌크-대추차', '벌크-25대추차', 25, 10500), ('벌크-생강차', '벌크-25생강차', 25, 10500)]
FEES = {'쿠팡': 0.12, '스마트스토어': 0.06, '자사몰': 0.0}

date_fmt, text_fmt = 'yyyy-mm-dd', '@'
def style_row(ws, r, ncol):
    for c in range(1, ncol + 1):
        ws.cell(r, c).font = Font(name='맑은 고딕', size=10)
    ws.cell(r, 4).number_format = date_fmt; ws.cell(r, 5).number_format = date_fmt
    ws.cell(r, 27).number_format = text_fmt; ws.cell(r, 24).number_format = text_fmt; ws.cell(r, 26).number_format = text_fmt

def base_workbook(path):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    # 요약(다른 시트: 변경되면 안 됨, 수식 포함)
    ws = wb.create_sheet('요약'); ws['A1'] = '가상 요약'; ws['B1'] = "=SUM('온라인'!K2:K12)"; ws['A2'] = '메모(보존 확인용)'; ws['B2'] = '그대로여야 함'
    # 발주DB
    db = wb.create_sheet('발주DB'); db.append(ONLINE_HEAD)
    rows = []
    anchors = [(D(2026, 12, 1), '12월', '1주차'), (D(2026, 12, 7), '12월', '2주차'), (D(2026, 11, 24), '11월', '4주차')]
    for (d, m, w) in anchors:
        for name, (tag, tab, items) in VENDORS.items():
            for (prod, det, units, price) in items:
                for q in (1, 2):
                    rows.append([tab, m, w, d, d, '유상', name, name, prod, f'[{tag}]{det}', q, q * units, None, q * price, q * price, None, price, None, None, None,
                                 None, None, None, None, '가상수취', '010-0000-0000', '12345', '가상시 가상로 1', None, None, '롯데택배', None, None, None])
        for ch, fee in FEES.items():
            for (prod, det, units, price) in ONLINE:
                rows.append(['온라인', m, w, d, d, '유상', ch, ch, prod, det, 1, units, None, round(price * (1 - fee)), price, None, price, fee, None, None,
                             None, None, '가상구매', '010-0000-0000', '가상수취', '010-0000-0000', '12345', '가상시 가상로 1', None, None, '롯데택배', None, None, None])
    for r in rows: db.append(r)
    # 상품마스터(태그 없는 표준 상세상품 + 입수)
    mp = wb.create_sheet('상품마스터'); mp.append(['상세상품', '입수', '관측건수', '상태'])
    seen = {}
    for items in [i for (_, _, i) in VENDORS.values()] + [ONLINE]:
        for (prod, det, units, price) in items: seen[det] = units
    for det, u in seen.items(): mp.append([det, u, 3, '사용'])
    # 3개 입력 탭
    for name, head, hdr_row in (('온라인', ONLINE_HEAD, 1), ('위탁사', OTHER_HEAD, 2), ('공구', OTHER_HEAD, 1)):
        ws = wb.create_sheet(name)
        if hdr_row == 2: ws['A1'] = '위탁사 입력 (가상)'
        for c, v in enumerate(head, 1): ws.cell(hdr_row, c, v).font = Font(bold=True)
        ws.auto_filter.ref = f'A{hdr_row}:AH{hdr_row + 4}'
        first = hdr_row + 1
        for i in range(4):  # 이전 입력(교체되어야 함)
            r = first + i
            vals = [name, '12월', '1주차', D(2026, 12, 1), D(2026, 12, 1), '유상', '이전업체', '이전업체', '블랙', '[Z]블랙', 1, None, None, None, None, None, None, None, None, None,
                    None, None, None, None, '이전수취', '010-1111-1111', '99999', '이전주소', None, None, '롯데택배']
            for c, v in enumerate(vals, 1):
                if v is not None: ws.cell(r, c, v)
            ws.cell(r, 12).value = f'=K{r}*30'
            style_row(ws, r, 34)
        for i in range(4, 10): style_row(ws, first + i, 34)  # 미리 서식만 있는 빈 행
        if name == '온라인':   # 입력 영역 아래 요약표(보호 대상)
            ws['I13'] = '상품명'; ws['J13'] = '수량'; ws['I14'] = '블랙'; ws['J14'] = 9; ws['I15'] = '총합계'; ws['J15'] = '=SUM(J14:J14)'
    wb.save(path)
    # 후처리: calcChain 주입 + 위탁사 탭 공유 수식(단가) 주입
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == '[Content_Types].xml':
                data = data.replace(b'</Types>', b'<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>')
            if item.filename == 'xl/_rels/workbook.xml.rels':
                data = data.replace(b'</Relationships>', b'<Relationship Id="rIdCalc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>')
            if item.filename == 'xl/workbook.xml':
                data = re.sub(rb'<calcPr[^>]*/>', b'<calcPr calcId="191029" calcMode="manual"/>', data) if b'<calcPr' in data else data.replace(b'</workbook>', b'<calcPr calcId="191029" calcMode="manual"/></workbook>')
            zout.writestr(item, data)
        zout.writestr('xl/calcChain.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/></calcChain>')
    # 공유 수식 주입은 openpyxl 출력의 시트 XML을 직접 수정
    shutil.move(tmp, path)
    inject_shared(path)

def inject_shared(path):
    """위탁사 탭 '단가'(Q열) 3~14행을 공유 수식(마스터 Q3, 자식 Q4:Q14)으로 바꾼다. 영역(3~6행) 밖(7~14행)까지 이어지는 경우를 재현."""
    wb = openpyxl.load_workbook(path, read_only=True); idx = wb.sheetnames.index('위탁사') + 1; wb.close()
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == f'xl/worksheets/sheet{idx}.xml':
                x = data.decode('utf8')
                for r in range(3, 15):
                    f = '<f t="shared" ref="Q3:Q14" si="0">O3/K3</f>' if r == 3 else '<f t="shared" si="0"/>'
                    pat = rf'<c r="Q{r}"([^>]*?)(?:/>|></c>)'
                    if re.search(pat, x):
                        x = re.sub(pat, lambda m: f'<c r="Q{r}"{m.group(1).replace(" t=" + chr(34) + "n" + chr(34), "")}>{f}<v>0</v></c>', x, count=1)
                data = x.encode('utf8')
            zout.writestr(item, data)
    shutil.move(tmp, path)

def vendor_template(path, vendor, rows, date_text='11월27일', title='발주서'):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '발주서'
    ws['A1'] = f'{vendor} 발주서'; ws['A2'] = '위탁사'; ws['B2'] = vendor; ws['C2'] = '발주일'; ws['D2'] = date_text
    ws['A3'] = '노란 칸 입력(가상 안내문)'
    ws['A5'] = '총 수량'; ws['B5'] = 99
    hdr = ['번호', '주문번호', '주문일', '통일 상품명', '수량', '입수', '정산단가(원)', '정산금액(원)', '배송비(원)', '수취인', '연락처', '우편번호', '주소', '배송메세지', '택배사', '송장번호', '비고']
    for c, v in enumerate(hdr, 1): ws.cell(7, c, v)
    r = 8
    for i, row in enumerate(rows, 1):
        for c, v in enumerate([i] + row, 1):
            cell = ws.cell(r, c, v)
            if v == '#NAME?': cell.data_type = 'e'
        r += 1
    ws.cell(r, 1, '합계'); ws.cell(r, 5, '=SUM(E8:E%d)' % (r - 1))
    m = wb.create_sheet('발주월'); m['A1'] = '월별 요약(가상)'; m['A2'] = '통일 상품명'
    wb.save(path)

def supply_a(path, rows):  # 공급사 포맷 A(발주서업로드일자…)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Supply'
    ws.append(['발주서업로드일자', '관리자메모', '발주처', '상품명', '고객선택옵션', '주문수량', '매입가', '공급사배송비', '주문자명', '주문자연락처', '수령인명', '수령인연락처', '우편번호', '주소', '배송시 요청사항', '택배사**', '배송번호', '주문번호', '주문상품고유번호', '상품코드'])
    for r in rows: ws.append(r)
    wb.save(path)

def supply_b(path, rows):  # 공급사 포맷 B(주문번호,주문일,…)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Supply'
    ws.append(['주문번호', '주문일', '주문상품고유번호', '상품명', '상품옵션(확인필수)', '주문수량', '추가구성상품', '사은품', '사은품수량', '주문자명', '주문자연락처', '수령인명', '수령인연락처', '우편번호', '주소', '택배사**', '배송번호', '배송시 요청사항', '상품코드', '판매채널 상품명', '판매채널 옵션명'])
    for r in rows: ws.append(r)
    wb.save(path)

def lotte_like(path, rows):  # 롯데(지정송하인) 형태의 발송 파일 — 상품명1, 수량, 주소(지정) … 받는사람 …
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Sheet1'
    ws.append(['상품명1', '수량', '주소(지정)', '우편번호(지정)', '보내는사람(지정)', '전화번호1(지정)', '받는사람', '전화번호1', '전화번호2', '주소', '배송메시지', '우편번호', '특기사항', '고객메시지'])
    for r in rows: ws.append(r)
    wb.save(path)

def cafe24_csv(path, rows):
    head = [' '] * 4 + ['결제일시(입금확인일)', ' ', '주문경로', '결제수단', '상품명(한국어 쇼핑몰)', '상품옵션', '수량', ' ', '상품구매금액', '총 실결제금액(최초정보) (KRW)', '품목별 결제금액',
            '상품 쿠폰 할인금액', ' ', '공급원가'] + [' '] * 7 + ['주문자명', '주문자 휴대전화', '수령인', '수령인 휴대전화', '수령인 우편번호', '수령인 주소(전체)', '배송메시지'] + [' '] * 3 + ['주문번호', '품목별 주문번호', ' ', '주문상품명']
    idx = {n: i for i, n in enumerate(head)}
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f, quoting=csv.QUOTE_ALL); w.writerow(head)
        for r in rows:
            line = [' '] * len(head)
            for k, v in r.items(): line[idx[k]] = v
            w.writerow(line)

def btype_sample(path):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Sheet1'
    ws.append(['주문번호', '보내는사람(지정)', '전화번호1(지정)', '전화번호2(지정)', '우편번호(지정)', '주소(지정)', '받는사람', '전화번호1', '전화번호2', '우편번호', '주소', '상품명1', '상품상세1', '수량(A타입)', '배송메시지', '운임구분', '운임', '운송장번호'])
    ws.append([None, '가상송하인(유)', '000-0000-0000', None, '00000', '가상시 가상구 가상로 1', '가상수취', '010-0000-0000', None, '12345', '가상시 가상로 1', '블랙1', None, None, None, None, None, None])
    wb.save(path)

def main():
    base_workbook(os.path.join(OUT, '가상_발주통합.xlsx'))
    # 위탁사(통일 상품명 템플릿): 가상업체A — 정상/벌크/입수 오류/세트/우편번호 숫자
    rowsA = [['', '2026.11.26', '블랙', 2, 30, 16000, 32000, '', '가상수취1', '010-1000-0001', '01234', '가상시 하나구 1', '문 앞', '', '', ''],
             ['A-1002', '2026-11-27', '벌크-50블랙', 1, '#NAME?', 20000, 20000, 3000, '가상수취2', '010-1000-0002', '06100', '가상시 둘구 2', '', '', '', '비고 가상'],
             ['A-1003', '11/27/2026', '디카페인', 1, 30, 20000, 20000, '', '가상수취3', '010-1000-0003', '12345', '가상시 셋구 3', '', '', '', ''],
             ['A-1004', '11월27일', '블랙+헤이즐넛', 1, 30, 0, 0, '', '가상수취4', '010-1000-0004', '12345', '가상시 넷구 4', '', '', '', ''],
             ['A-1005', '2026-11-27', '쇼핑백', 1, 1, 1500, 1500, '', '가상수취5', '010-1000-0005', '12345', '가상시 다섯구 5', '', '', '', '']]
    vendor_template(os.path.join(OUT, '가상업체A_발주서_261207.xlsx'), '가상업체A', rowsA)
    shutil.copy(os.path.join(OUT, '가상업체A_발주서_261207.xlsx'), os.path.join(OUT, '가상업체A_발주서_복사본.xlsx'))  # 중복 파일
    vendor_template(os.path.join(OUT, '가상업체A_충돌_파일명.xlsx'), '가상업체B', [['B-1', '2026-11-27', '블랙', 1, 30, 17000, 17000, '', '가상수취', '010-1000-0009', '12345', '가상시', '', '', '', '']])
    # 가상업체B: 공급사 포맷 A
    supply_a(os.path.join(OUT, '가상업체B_코엔에프유한회사_20261207.xlsx'), [
        ['2026-11-27 09:29:00', '', '코엔에프 유한회사', '[CONF] 블랙 포션커피 (30입)', '기본', 1, 17000, 0, '가상주문1', '', '가상수취6', '010-2000-0001', 12345, '가상시 여섯구 6', '', '', '', 'B-WPS-001', '100001', 'X1'],
        ['2026-11-27 09:30:00', '', '코엔에프 유한회사', '유자차 30개입', '기본', 2, 18000, 0, '가상주문2', '', '가상수취7', '010-2000-0002', 12345, '가상시 일곱구 7', '', '', '', 'B-WPS-002', '100002', 'X2'],
        ['2026-11-27 09:31:00', '', '코엔에프 유한회사', '더블샷 12입', '기본', 1, 10000, 0, '가상주문3', '', '가상수취8', '010-2000-0003', 12345, '가상시 여덟구 8', '', '', '', 'B-WPS-003', '100003', 'X3'],
        ['2026-11-27 09:32:00', '', '코엔에프 유한회사', '헤이즐넛 30개입', '기본', 1, 17000, 0, '가상주문3b', '', '가상수취8b', '010-2000-0004', 12345, '가상시 여덟구 8b', '', '', '', 'B-WPS-004', '100004', 'X4'],
    ])
    # 가상공구사: 공급사 포맷 B (사은품 행 = 보류)
    supply_b(os.path.join(OUT, '가상공구사_코엔에프_20261207.xlsx'), [
        ['G-0001', '2026-11-26 19:21:01', '200001', '코엔에프 포션', '블랙 포션커피(30개입)', 1, '', '', 0, '가상주문4', '010-3000-0001', '가상수취9', '010-3000-0001', 12345, '가상시 아홉구 9', '', '', '', 'SG1', '채널상품', '옵션'],
        ['G-0002', '2026-11-26 21:46:42', '200002', '코엔에프 포션', '바닐라 포션커피(25개입)', 2, '', '', 0, '가상주문5', '010-3000-0002', '가상수취10', '010-3000-0002', 12345, '가상시 열구 10', '', '', '', 'SG2', '채널상품', '옵션'],
        ['G-0003', '2026-11-26 21:50:00', '200003', '코엔에프 포션', '블랙 포션커피(30개입)', 1, '', '가상사은품', 1, '가상주문6', '010-3000-0003', '가상수취11', '010-3000-0003', 12345, '가상시 열하나구', '', '', '', 'SG3', '채널상품', '옵션'],
    ])
    # 거래처 미확정 파일(파일명에 거래처 없음) — 형식은 맞지만 거래처를 알 수 없음
    lotte_like(os.path.join(OUT, '가상_발송장_거래처불명.xlsx'), [['블랙 30개입', 1, '가상시 가상로 9', '00000', '가상송하인', '000-0000-0000', '가상수취12', '010-4000-0001', '', '가상시 열둘구 12', '', 4804, '', '']])
    unknown = openpyxl.Workbook(); unknown.active.append(['알수없음1', '알수없음2']); unknown.active.append(['x', 'y'])
    unknown.save(os.path.join(OUT, '가상_알수없는양식.xlsx'))
    cafe24_csv(os.path.join(OUT, '가상_카페24.csv'), [
        dict(zip(['결제일시(입금확인일)', '주문경로', '결제수단', '상품명(한국어 쇼핑몰)', '상품옵션', '수량', '상품구매금액', '총 실결제금액(최초정보) (KRW)', '주문자명', '주문자 휴대전화', '수령인', '수령인 휴대전화', '수령인 우편번호', '수령인 주소(전체)', '배송메시지', '주문번호', '품목별 주문번호', '주문상품명'], r))
        for r in [
            ['2026-11-26 11:41:42', '쿠팡', '기타', '유자차', '옵션=30g 1개 30개입', '1', '24900.00', '24900', '가상구매1', '010-5000-0001', '가상수취13', '010-5000-0001', '17031', '가상시 열셋구 13', '문 앞', '20261126-0000141', '20261126-0000141-01', '유자차'],
            ['2026-11-26 11:32:45', '스마트스토어', '기타', '코엔에프 카페포션 아메리카노 헤이즐넛 액상캡슐커피 20ml, 30개', '', '2', '47800.00', '42320', '가상구매2', '010-5000-0002', '가상수취14', '010-5000-0002', '54661', '가상시 열넷구 14', '', '20261126-0000150', '20261126-0000150-01', '헤이즐넛'],
            ['2026-11-26 12:26:27', '쿠팡', '기타', '벌크-100블랙', '옵션=1개 18ml 100개입', '1', '57220.00', '57220', '가상구매3', '010-5000-0003', '가상수취15', '010-5000-0003', '4804', '가상시 열다섯구 15', '', '20261126-0000167', '20261126-0000167-01', '벌크-100블랙'],
            ['2026-11-26 12:30:00', '스마트스토어', '기타', '[블프] 꿀대추차 + 꿀생강차 포션 30g 50개입', '맛선택=벌크-25대추차+벌크-25생강차', '1', '57800.00', '46400', '가상구매4', '010-5000-0004', '가상수취16', '010-5000-0004', '12345', '가상시 열여섯구 16', '', '20261126-0000170', '20261126-0000170-01', '세트'],
            ['2026-11-26 12:40:00', '스마트스토어', '기타', '꿀대추차 + 꿀생강차 포션 30g 50개입 세트', '', '1', '57800.00', '46400', '가상구매5', '010-5000-0005', '가상수취17', '010-5000-0005', '12345', '가상시 열일곱구 17', '', '20261126-0000171', '20261126-0000171-01', '세트'],
            ['2026-11-26 12:50:00', '가상마켓', '기타', '블랙', '옵션=30개입', '1', '20000.00', '20000', '가상구매6', '010-5000-0006', '가상수취18', '010-5000-0006', '12345', '가상시 열여덟구 18', '', '20261126-0000172', '20261126-0000172-01', '블랙'],
            ['2026-11-26 12:52:00', '쿠팡', '기타', '유자차', '옵션=30g 1개 30개입', '1', '24900.00', '24900', '가상구매8', '010-5000-0008', '가상수취21', '010-5000-0008', '12345', '가상시 같은주소 21', '', '20261126-0000180', '20261126-0000180-01', '유자차'],
            ['2026-11-26 12:53:00', '쿠팡', '기타', '유자차', '옵션=30g 1개 30개입', '1', '24900.00', '24900', '가상구매8', '010-5000-0008', '가상수취21', '010-5000-0008', '12345', '가상시 같은주소 21', '', '20261126-0000181', '20261126-0000181-01', '유자차'],
            ['2026-11-26 12:55:00', '쿠팡', '기타', '터닝믹스', '', '1', '20000.00', '20000', '가상구매7', '010-5000-0007', '가상수취19', '010-5000-0007', '12345', '가상시 열아홉구 19', '', '20261126-0000173', '20261126-0000173-01', '터닝믹스'],
        ]])
    lotte_like(os.path.join(OUT, '가상업체A_발송장.xlsx'), [['블랙 30개입', 1, '가상시 가상로 9', '00000', '가상송하인', '000-0000-0000', '가상수취20', '010-6000-0001', '', '가상시 스무구 20', '', 4804, '', '']])
    btype_sample(os.path.join(OUT, '가상_B-type샘플.xlsx'))
    print('생성 완료:', sorted(os.listdir(OUT)))

if __name__ == '__main__':
    main()
