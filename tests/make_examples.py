"""Regenerate only synthetic fixtures. Requires openpyxl 3.1."""
from csv import writer
from hashlib import sha256
from pathlib import Path
import json

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1] / "examples"
ROOT.mkdir(exist_ok=True)

labels = {
    "partner": "거래처", "orderId": "주문번호", "recipient": "수령인", "phone": "전화번호",
    "postalCode": "우편번호", "address": "주소", "address2": "상세주소", "note": "배송메모",
    "product": "제품명", "detail": "상세상품", "quantity": "수량", "pieces": "수량(알)", "shipDate": "출고일",
}
channels = ["온라인", "위탁사", "공구"]
areas = {}
book = Workbook()
book.remove(book.active)
for name in channels:
    sheet = book.create_sheet(name)
    sheet.merge_cells("A1:D1")
    sheet["A1"] = f"가상 시트 · {name}"
    sheet.freeze_panes = "A3"
    for index, label in enumerate(labels.values(), 1):
        cell = sheet.cell(2, index, label)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="135F71")
        sheet.column_dimensions[cell.column_letter].width = 17
        for target_row in range(3, 19):
            target = sheet.cell(target_row, index)
            target.number_format = "0" if label in ["수량", "수량(알)"] else "@"
            target.alignment = Alignment(vertical="center")
    sheet["N2"] = "수량 검산"
    sheet["N3"] = "=SUM(L3:L18)"
    areas[name] = {
        "header": 2, "start": 3, "end": 18, "headers": labels,
        "columns": {key: get_column_letter(index) for index, key in enumerate(labels, 1)},
    }
db = book.create_sheet("발주DB")
db.append(["가상 발주 이력"])
db.append(["거래처", "제품명", "상세상품", "원본 품목코드", "포장 형태", "입수", "채널"])
for _ in range(2):
    db.append(["카페24", "블랙 30개입", "블랙-30 [A]", "B-30-NEW", "박스", 30, "온라인"])
db.append(["가상위탁사", "벌크-블랙", "벌크-50블랙 [V]", None, "벌크", 50, "위탁사"])
db.append(["가상위탁사", "확인 필요"])
master = book.create_sheet("상품마스터")
master.append(["합성 데이터", "박스", 30])
master["C2"] = "=C1*2"
hidden = book.create_sheet("참고")
hidden.sheet_state = "hidden"
hidden["A1"] = "보존 테스트"
book.save(ROOT / "demo-template.xlsx")

cafe = {
    "orderId": "주문번호", "recipient": "받는사람", "phone": "연락처", "postalCode": "우편번호",
    "address": "배송지", "note": "요청사항", "code": "품목코드", "name": "상품명",
    "option": "옵션", "pack": "포장", "units": "입수", "quantity": "수량",
}
vendor = {
    "name": "발주상품", "option": "구분", "units": "개입", "quantity": "박스/봉 수",
    "recipient": "수취인", "postalCode": "우편", "phone": "연락처", "address": "주소",
    "address2": "상세", "orderId": "접수코드", "pack": "포장형태",
}
group = {
    "orderId": "공구접수", "code": "상품코드", "quantity": "발주수", "recipient": "받는 분",
    "address": "수령주소", "phone": "수령전화", "postalCode": "수령우편",
}
with (ROOT / "demo-cafe24.csv").open("w", encoding="utf-8-sig", newline="") as file:
    csv = writer(file)
    csv.writerow(cafe.values())
    csv.writerow(["000101", "가상 수령인", "01000000000", "01234", "가상시 가상길 1, 2호",
                  "가상 메모\n두 번째 줄", "B-30", "블랙", "30개입", "박스", 30, 2])
    csv.writerow(["000102", "가상 수령인", "01000000000", "01234", "가상시 가상길 1, 2호",
                  "", "B-30", "블랙", "30개입", "박스", 30, 1])


def mail_file(filename, title, header, columns, rows):
    book = Workbook()
    sheet = book.active
    sheet.title = title
    if header > 1:
        sheet["A1"] = "가상 발주서"
        sheet.cell(header - 1, 2, "가상 자료")
    sheet.append(list(columns.values()))
    for row in rows:
        sheet.append(row)
    book.save(ROOT / filename)


mail_file("demo-vendor.xlsx", "납품 요청", 4, vendor, [
    ["블랙 벌크", "기본", 50, 2, "가상 수령인", "01234", "01000000000", "가상시 가상길 2", "가상상세", "000201", "벌크"],
    ["블랙 벌크", "기본", 100, 1, "가상 수령인", "01234", "01000000000", "가상시 가상길 3", "", "000202", "벌크"],
])
mail_file("demo-group.xlsx", "공구 주문", 2, group, [
    ["000301", "G-30", 1, "가상 수령인", "가상시 가상길 4", "01000000000", "01234"],
])
mail_file("demo-unknown.xlsx", "미등록", 1, {"x": "가상 헤더"}, [["미등록"]])

config = {
    "version": 1, "mode": "demo",
    "template": {"sha256": sha256((ROOT / "demo-template.xlsx").read_bytes()).hexdigest(), "sheets": areas},
    "sources": [
        {"id": "cafe", "kind": "csv", "channel": "온라인", "partner": "카페24",
         "header": 1, "encoding": "utf-8", "delimiter": ",", "columns": cafe},
        {"id": "vendor-demo", "kind": "xlsx", "channel": "위탁사", "partner": "가상위탁사",
         "sheet": "납품 요청", "header": 4, "filenameTokens": ["demo-vendor"], "columns": vendor},
        {"id": "group-demo", "kind": "xlsx", "channel": "공구", "partner": "주피앤디인터내셔널",
         "sheet": "공구 주문", "header": 2, "filenameTokens": ["demo-group", "주피앤디"], "columns": group},
    ],
    "mappings": [
        {"source": "cafe", "match": {"code": "B-30", "name": "블랙", "option": "30개입"},
         "pack": "box", "units": 30, "product": "블랙 30개입", "detail": "블랙-30 [A]"},
        {"source": "vendor-demo", "match": {"name": "블랙 벌크", "option": "기본"},
         "pack": "bulk", "units": 50, "product": "벌크-블랙", "detail": "벌크-50블랙 [V]"},
        {"source": "vendor-demo", "match": {"name": "블랙 벌크", "option": "기본"},
         "pack": "bulk", "units": 100, "product": "벌크-블랙", "detail": "벌크-100블랙 [V]"},
        {"source": "group-demo", "match": {"code": "G-30"}, "pack": "box", "units": 30,
         "product": "블랙 30개입", "detail": "블랙-30 [G]"},
    ],
}
(ROOT / "demo-config.json").write_text(json.dumps(config, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
