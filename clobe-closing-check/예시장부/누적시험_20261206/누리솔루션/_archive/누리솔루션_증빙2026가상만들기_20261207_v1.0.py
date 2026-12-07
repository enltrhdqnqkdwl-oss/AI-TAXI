"""누리솔루션 2026 가상 증빙 만들기(2026-12-07)
클로브가 준 2025 누리솔루션 증빙(원본은 읽기만)을 1년 뒤로 옮겨, 2026 가상 장부(누적시험)에 맞춘다.
- 모든 날짜·연월·귀속·접수일시·과세기간을 +1년
- 2026 장부에서 지운 전표(7월 (주)해람물산 용역매출, 10~12월 기채민 지급임차료)에 해당하는 세금계산서·통장·카드 줄을 뺌
- 5월부터 (주)청운교육→(주)새로운파트너 거래처 변경은 장부 분개에만 있고 매입매출장은 그대로라 세금계산서는 바꾸지 않음
- 통장 잔액은 2025 마지막 잔액에서 이어서 다시 계산
사용: python 누리솔루션_증빙2026가상만들기_20261207_v1.0.py [출력 폴더]
"""
import csv
import io
import re
import sys
from datetime import date, datetime
from pathlib import Path

import openpyxl

for _s in (sys.stdout,):
    _s.reconfigure(encoding="utf-8")
SRC = Path(r"C:\Users\dwsdu\Downloads\서울시립대특강_기업과제_로데이터_v2.4\01_클로브\과제1_신고자료검증\A_누리솔루션")
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(r"C:\Users\dwsdu\OneDrive\문서\AIBuilderChallenge_작업폴더\AI-TAXI\clobe-closing-check\예시장부\누적시험_20261206\누리솔루션\증빙2026")
STAMP = "20261207"
NEWP = ("(주)새로운파트너", "000-81-00991")

# ── 2026 장부에서 지운 전표(누적시험장부 생성기와 같은 규칙) ──
led = openpyxl.load_workbook(next(SRC.glob("분개장_*.xlsx")), data_only=True)["분개장"]
COLS = ["전표일자", "전표번호", "전표유형", "구분", "계정코드", "계정과목", "차변", "대변", "거래처코드", "거래처", "적요"]
J = [dict(zip(COLS, r)) for r in led.iter_rows(min_row=5, values_only=True) if r and r[0]]
hit = lambda r, acc, p: r["계정과목"] == acc and (r["거래처"] or "") == p
drop_v = {(r["전표일자"], r["전표번호"]) for r in J
          if (hit(r, "용역매출", "(주)해람물산") and r["전표일자"][5:7] == "07") or (hit(r, "지급임차료", "기채민") and int(r["전표일자"][5:7]) >= 10)}
drop_rows = [r for r in J if (r["전표일자"], r["전표번호"]) in drop_v]
bank_out = {(r["전표일자"], int(r["대변"] or 0)) for r in drop_rows if r["계정과목"] == "보통예금" and r["대변"]}
bank_in = {(r["전표일자"], int(r["차변"] or 0)) for r in drop_rows if r["계정과목"] == "보통예금" and r["차변"]}
print("지운 전표", sorted(drop_v), "통장 출금", bank_out, "입금", bank_in)

DATE_RE = re.compile(r"(?<!\d)(20\d\d)(?=[-./년]|\d{4}(?!\d)|$)")


def shift_str(s):
    if not isinstance(s, str):
        return s
    s2 = re.sub(r"(?<!\d)(20[12]\d)(?=[-.]\d\d|년|\.\d\d\.)", lambda m: str(int(m.group(1)) + 1), s)       # 2025-01-02, 2025.01, 2025년
    s2 = re.sub(r"^(20[12]\d)(\d{4})$", lambda m: str(int(m.group(1)) + 1) + m.group(2), s2)                     # 20250131
    s2 = re.sub(r"(?<!\d)(20[12]\d)(\d{4})-", lambda m: str(int(m.group(1)) + 1) + m.group(2) + "-", s2)        # 승인번호 앞 8자리
    s2 = re.sub(r"(?<=-)(20[12]\d)(\d{4})-", lambda m: str(int(m.group(1)) + 1) + m.group(2) + "-", s2)        # 접수번호 994-20250109-…
    s2 = re.sub(r"^(20[12]\d)$", lambda m: str(int(m.group(1)) + 1), s2)                                         # 귀속 '2025'
    s2 = re.sub(r"(?<!\d)(20[12]\d)(\d\d)-(20[12]\d)(\d\d)", lambda m: f"{int(m.group(1)) + 1}{m.group(2)}-{int(m.group(3)) + 1}{m.group(4)}", s2)   # 202501-202512
    return s2


def shift_val(v):
    if isinstance(v, datetime):
        return v.replace(year=v.year + 1)
    if isinstance(v, date):
        return v.replace(year=v.year + 1)
    if isinstance(v, int) and 20200101 <= v <= 20291231:
        return v + 10000
    return shift_str(v)


def out_name(kind, ext):
    return f"누리솔루션_{kind}2026가상_{STAMP}_v1.0.{ext}"


def header_row(ws, must):
    for i, r in enumerate(ws.iter_rows(values_only=True), 1):
        if r and r[0] is not None and str(r[0]).strip() == must:   # 머리글 줄은 첫 칸이 그 이름(위쪽 '조회기간 … 기준 작성일자' 줄과 구분)
            return i, [str(x) if x is not None else "" for x in r]
    return None, None


def save(wb, name):
    p = OUT / name
    if p.exists():
        sys.exit("이미 있음: " + name)
    wb.save(p)
    print("저장:", name)


OUT.mkdir(parents=True, exist_ok=True)

# 1) 통장
wb = openpyxl.load_workbook(SRC / "신한은행_거래내역조회_140000482917.xlsx")
ws = wb.active
hi, hd = header_row(ws, "거래일자")
c_d, c_out, c_in, c_bal = hd.index("거래일자") + 1, hd.index("출금(원)") + 1, hd.index("입금(원)") + 1, hd.index("잔액(원)") + 1
last_bal = None
for r in range(hi + 1, ws.max_row + 1):
    if ws.cell(r, c_bal).value is not None:
        last_bal = ws.cell(r, c_bal).value
keep, removed = [], []
for r in range(hi + 1, ws.max_row + 1):
    d = ws.cell(r, c_d).value
    if not d:
        continue
    o, i = int(ws.cell(r, c_out).value or 0), int(ws.cell(r, c_in).value or 0)
    if (o and (d, o) in bank_out) or (i and (d, i) in bank_in):
        removed.append((d, o, i)); continue
    keep.append([ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
ws.delete_rows(hi + 1, ws.max_row - hi)
bal = last_bal
for row in keep:
    row = [shift_val(v) for v in row]
    bal = bal - int(row[c_out - 1] or 0) + int(row[c_in - 1] or 0)
    row[c_bal - 1] = bal
    ws.append(row)
for r in range(1, hi):
    for c in range(1, ws.max_column + 1):
        v = ws.cell(r, c).value
        if v == "거래전 잔액":
            ws.cell(r, c + 1).value = last_bal
        elif isinstance(v, str):
            ws.cell(r, c).value = shift_str(v)
print("통장에서 뺀 줄", removed, "기초", last_bal, "기말", bal)
save(wb, out_name("신한은행거래내역조회", "xlsx"))

# 2) 세금계산서(매출·매입)·계산서·현금영수증·사업용카드·사회보험·자료함·급여대장·신고내역조회: 날짜 옮기고 지운 전표 반영
def shift_book(src, kind, row_filter=None, row_edit=None):
    wb = openpyxl.load_workbook(SRC / src)
    for ws in wb.worksheets:
        hi, hd = None, None
        for must in ("작성일자", "승인일자", "거래일시", "귀속연월", "세목", "고지년월", "수령일시", "사번"):
            hi, hd = header_row(ws, must)
            if hi:
                break
        rows = [[c for c in r] for r in ws.iter_rows()]
        dels = []
        for idx, r in enumerate(rows, 1):
            vals = [c.value for c in r]
            if hi and idx > hi and row_filter and vals and vals[0] and row_filter(dict(zip(hd, vals)), vals):
                dels.append(idx); continue
            for c in r:
                c.value = shift_val(c.value)
            if hi and idx > hi and row_edit:
                row_edit(hd, r)
        for idx in reversed(dels):
            ws.delete_rows(idx, 1)
        if dels:
            print(f"  {src} [{ws.title}] 뺀 줄 {len(dels)}")
    save(wb, out_name(kind, "xlsx"))


def sales_filter(d):
    return (d.get("작성일자") or "")[5:7] == "07" and "해람물산" in str(d.get("상호") or "") + str(list(d.values())[11] if len(d) > 11 else "")


def sales_edit(hd, cells):
    # 공급받는자 상호는 두 번째 '상호' 열
    idx = [i for i, h in enumerate(hd) if h == "상호"]
    if len(idx) < 2:
        return
    b = cells[idx[1]]
    if b.value == "(주)청운교육" and int(str(cells[0].value)[5:7]) >= 5:
        b.value = NEWP[0]
        cells[hd.index("공급받는자사업자등록번호")].value = NEWP[1]


def sales_filter2(d, vals):
    return str(vals[0] or "")[5:7] == "07" and vals[11] == "(주)해람물산"     # 공급받는자 상호 = 12번째 열


def buy_filter(d, vals):
    return vals[6] == "기채민" and str(vals[0] or "")[:4] == "2025" and int(str(vals[0])[5:7]) >= 10   # 공급자 상호 = 7번째 열


shift_book("전자세금계산서_매출_목록조회_2025.xlsx", "전자세금계산서매출목록조회", sales_filter2)   # 거래처 변경은 장부 분개에만 있고 매입매출장은 그대로라 세금계산서도 그대로 둠
shift_book("전자세금계산서_매입_목록조회_2025.xlsx", "전자세금계산서매입목록조회", buy_filter)
shift_book("전자계산서_매입_목록조회_2025.xlsx", "전자계산서매입목록조회")
shift_book("현금영수증_매입내역_2025.xlsx", "현금영수증매입내역")
shift_book("사업용신용카드_매입내역_2025.xlsx", "사업용신용카드매입내역")
shift_book("사회보험_월별고지내역_누리솔루션.xlsx", "사회보험월별고지내역")
shift_book("자료함_수령이력_누리솔루션_20260116.xlsx", "자료함수령이력")
shift_book("급여대장_2025_누리솔루션.xlsx", "급여대장")
shift_book("신고내역조회_누리솔루션_20260116.xlsx", "신고내역조회")

# 3) 법인카드(CSV, CP949): 날짜 옮기고 지운 전표의 카드 사용분 빼기
raw = (SRC / "법인카드_이용내역_신한카드_202501-202512.csv").read_bytes().decode("cp949")
card_drop = {(r["전표일자"], int(r["대변"] or 0)) for r in drop_rows if r["계정과목"] == "미지급금" and "카드" in str(r["거래처"] or "") and r["대변"]}
out_lines = []
for i, row in enumerate(csv.reader(io.StringIO(raw))):
    if i >= 3 and row and re.match(r"20\d\d-\d\d-\d\d", row[0]) and (row[0], int(row[7] or 0)) in card_drop:
        continue
    out_lines.append([shift_str(x) for x in row])
buf = io.StringIO()
csv.writer(buf, lineterminator="\r\n").writerows(out_lines)
p = OUT / out_name("법인카드이용내역신한카드", "csv")
if p.exists():
    sys.exit("이미 있음")
p.write_bytes(buf.getvalue().encode("cp949"))
print("저장:", p.name, "카드에서 뺀 줄", len(card_drop))
