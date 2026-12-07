"""누리솔루션 2026 가상 결산 자료 만들기(2026-12-07)
2026 가상 장부(누리솔루션_분개장2026가상_20261206_v1.3.xlsx)와 2026 가상 급여대장에 맞춘 결산 자료 4종을 증빙2026 폴더에 새로 만든다.
가상 장부는 해마다 같은 거래(3월 노트북 6대, 6월 업무용 차량, 10월 라이선스, 2월 류동영 차입)를 되풀이하므로
2026년 말에는 그 자산·차입금이 해마다 하나씩 쌓인 모양으로 본다.

1) 고정자산 대장 — 자산별 취득일·취득가·내용연수·상각방법·기초/당기/기말 누계액
   · 기초 누계액 합계 = 장부 기초잔액 감가상각누계액(38,481,000)
   · 유형자산 취득가 합계 = 장부 기말 비품 + 차량운반구, 무형자산(소프트웨어)은 따로 표시
2) 퇴직연금(DC형) 부담금 내역 — 장부의 달별 '퇴직급여' 금액을 그 달 급여대장 직원(임원 제외)의 지급합계 비율로 나눔
3) 차입금 약정·이자 내역 — 신한은행 장기차입금(연 4.7%, 매월 25일), 류동영 단기차입금 2건(연 7.2%, 매월 14일)
   · 이자 지급 줄은 장부 '이자비용' 전표 그대로
4) 거래처별잔액 — 장부 기초잔액(전기이월) + 2026 전표로 계산한 계정·거래처별 잔액(페이지 X-4가 읽는 열 이름)

결산정리 분개(감가상각비·미지급이자 등)는 장부에 넣지 않음 — 이 자료로 '금액 확정'을 해 보는 시험용.
사용: python 누리솔루션_결산자료2026가상만들기_20261207_v1.0.py [출력 폴더]
      (출력 폴더에 같은 이름 파일이 있으면 멈춤)
"""
import sys
from collections import defaultdict
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

sys.stdout.reconfigure(encoding="utf-8")
HERE = Path(__file__).parent
LEDGER = HERE / "누리솔루션_분개장2026가상_20261206_v1.3.xlsx"
PAYROLL = HERE / "증빙2026" / "누리솔루션_급여대장2026가상_20261207_v1.0.xlsx"
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "증빙2026"
STAMP = "20261207"
CO = "(주)누리솔루션"
CLOSE = date(2026, 12, 31)

COLS = ["전표일자", "전표번호", "전표유형", "구분", "계정코드", "계정과목", "차변", "대변", "거래처코드", "거래처", "적요"]
lw = openpyxl.load_workbook(LEDGER, data_only=True)
J = [dict(zip(COLS, r)) for r in lw["분개장"].iter_rows(min_row=5, values_only=True) if r and r[0]]
OPEN = [r for r in lw["기초잔액"].iter_rows(min_row=3, values_only=True) if r and r[0]]
NATURE = {}
for r in lw["계정과목"].iter_rows(min_row=1, values_only=True):
    if r and r[0] and r[1]:
        NATURE[str(r[1])] = [str(x) for x in r if x]
amt = lambda v: int(v or 0)


def acc_open(acc):
    return sum(amt(r[4]) - amt(r[5]) for r in OPEN if r[1] == acc)


def acc_move(acc):
    return sum(amt(r["차변"]) - amt(r["대변"]) for r in J if r["계정과목"] == acc)


def name(kind, ext="xlsx"):
    return f"누리솔루션_{kind}2026가상_{STAMP}_v1.0.{ext}"


def save(wb, fname):
    p = OUT / fname
    if p.exists():
        sys.exit(f"이미 있음: {p}")
    wb.save(p)
    print("저장:", p.name)


def head(ws, title, cols, sub=None):
    ws.append([title]); ws["A1"].font = Font(bold=True, size=13)
    ws.append([sub or f"회사명 : {CO}    기준일 : {CLOSE.isoformat()}"])
    ws.append([])
    ws.append(cols)
    for c in ws[4]:
        c.font = Font(bold=True)


def months_between(start, end):   # 취득월 포함, 결산월 포함
    return (end.year - start.year) * 12 + end.month - start.month + 1


OUT.mkdir(parents=True, exist_ok=True)

# ── 1) 고정자산 대장 ─────────────────────────────────────
#   기초 누계 38,481,000 = 오래된 비품(24,390,000) + 2024 노트북(4,620,000) + 2025 노트북(2,100,000) + 2025 차량(7,371,000)
ASSETS = [
    # 코드, 자산명, 계정, 취득일, 취득가, 내용연수, 기초 누계, 부서, 거래처
    ("A-0101", "사무용 가구·PC 일괄(2023년 이전 취득분)", "비품", date(2021, 3, 2), 25_800_000, 5, 24_390_000, "공통", ""),
    ("A-0102", "노트북 6대(개발팀)", "비품", date(2024, 3, 14), 12_600_000, 5, 4_620_000, "개발팀", "오피스넷(주)"),
    ("A-0103", "노트북 6대(개발팀)", "비품", date(2025, 3, 14), 12_600_000, 5, 2_100_000, "개발팀", "오피스넷(주)"),
    ("A-0104", "노트북 6대(개발팀)", "비품", date(2026, 3, 14), 12_600_000, 5, 0, "개발팀", "오피스넷(주)"),
    ("A-0201", "업무용 승용차(공급가 5,400만·불공제 부가세·취득세 포함)", "차량운반구", date(2025, 6, 18), 63_180_000, 5, 7_371_000, "경영지원", "(주)새솔모터스"),
    ("A-0202", "업무용 승용차(공급가 5,400만·불공제 부가세·취득세 포함)", "차량운반구", date(2026, 6, 18), 63_180_000, 5, 0, "경영지원", "(주)새솔모터스"),
]
INTANG = [
    ("B-0101", "데브툴즈 개발도구 라이선스", "소프트웨어", date(2025, 10, 14), 7_800_000, 5, "개발팀", "(주)데브툴즈"),
    ("B-0102", "데브툴즈 개발도구 라이선스", "소프트웨어", date(2026, 10, 14), 7_800_000, 5, "개발팀", "(주)데브툴즈"),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "고정자산대장"
head(ws, "고정자산 대장(감가상각 명세)", ["자산코드", "자산명", "계정과목", "취득일", "취득가액", "내용연수", "상각방법", "잔존가치",
                                       "기초 감가상각누계액", "당기 감가상각비", "기말 감가상각누계액", "기말 장부가액", "사용부서", "취득처", "비고"])
tot = defaultdict(int)
for code, nm, acc, d0, cost, life, open_acc, dept, who in ASSETS:
    yearly = cost // life
    start = date(CLOSE.year, 1, 1) if d0.year < CLOSE.year else d0
    dep = min(cost - open_acc, round(yearly * months_between(start, CLOSE) / 12))
    end_acc = open_acc + dep
    note = "당기 취득(월할)" if d0.year == CLOSE.year else ("당기 상각 후 상각 완료" if end_acc >= cost else "")
    if acc == "차량운반구":
        note = (note + " · " if note else "") + "업무용승용차: 세법상 연 800만원 한도·운행기록부 확인"
    ws.append([code, nm, acc, d0, cost, life, "정액법", 0, open_acc, dep, end_acc, cost - end_acc, dept, who, note])
    for k, v in (("cost", cost), ("open", open_acc), ("dep", dep), ("end", end_acc)):
        tot[k] += v
ws.append(["", "유형자산 합계", "", "", tot["cost"], "", "", "", tot["open"], tot["dep"], tot["end"], tot["cost"] - tot["end"]])
ws.append([])
ws.append(["", "무형자산(직접 상각 — 장부가액에서 바로 차감)"])
ws.append(["자산코드", "자산명", "계정과목", "취득일", "취득가액", "내용연수", "상각방법", "잔존가치", "기초 상각누계", "당기 상각비", "기말 상각누계", "기말 장부가액", "사용부서", "취득처", "비고"])
for code, nm, acc, d0, cost, life, dept, who in INTANG:
    start = date(CLOSE.year, 1, 1) if d0.year < CLOSE.year else d0
    prev = 0 if d0.year == CLOSE.year else round(cost / life * months_between(d0, date(CLOSE.year - 1, 12, 31)) / 12)
    dep = round(cost / life * months_between(start, CLOSE) / 12)
    note = "당기 취득(월할)" if d0.year == CLOSE.year else "전기 상각분 " + format(prev, ",") + "원 장부 미반영 — 확인"
    ws.append([code, nm, acc, d0, cost, life, "정액법", 0, prev, dep, prev + dep, cost - prev - dep, dept, who, note])
for row in ws.iter_rows(min_row=5):
    for c in row:
        if isinstance(c.value, int) and c.column >= 5:
            c.number_format = "#,##0"
        if isinstance(c.value, date):
            c.number_format = "yyyy-mm-dd"
book_cost = acc_open("비품") + acc_move("비품") + acc_open("차량운반구") + acc_move("차량운반구")
book_open_acc = -acc_open("감가상각누계액")
assert tot["cost"] == book_cost, (tot["cost"], book_cost)
assert tot["open"] == book_open_acc, (tot["open"], book_open_acc)
print(f"고정자산: 취득가 {tot['cost']:,} = 장부 비품+차량 {book_cost:,}, 기초 누계 {tot['open']:,} = 장부 {book_open_acc:,}, 당기 상각 {tot['dep']:,}")
save(wb, name("고정자산대장"))

# ── 2) 퇴직연금(DC형) 부담금 내역 ─────────────────────────
pw = openpyxl.load_workbook(PAYROLL, data_only=True)
prow = list(pw["급여대장"].iter_rows(values_only=True)); ph = prow[0]
PAY = [dict(zip(ph, r)) for r in prow[1:] if r and r[0]]
roster = {r[0]: r for r in pw["직원명부"].iter_rows(min_row=2, values_only=True) if r and r[0]}
contrib = [(r["전표일자"], amt(r["차변"])) for r in J if r["계정과목"] == "퇴직급여"]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "DC부담금내역"
head(ws, "퇴직연금(DC형) 부담금 내역", ["귀속연월", "납입일", "사번", "성명", "부서", "입사일", "퇴사일", "당월 지급합계(급여대장)", "부담금", "비고"],
     f"회사명 : {CO}    제도 : 확정기여형(DC)    운용사 : 신한은행 퇴직연금    기간 : 2026-01 ~ 2026-12")
yr_tot = 0
for pay_day, total in contrib:
    ym = pay_day[:7]
    staff = [p for p in PAY if p["귀속연월"] == ym and (roster.get(p["사번"]) or [None] * 4)[3] != "임원"]
    base = sum(amt(p["지급합계"]) for p in staff)
    left = total
    for i, p in enumerate(staff):
        share = left if i == len(staff) - 1 else round(total * amt(p["지급합계"]) / base, -1)
        left -= share
        ro = roster.get(p["사번"]) or [None] * 7
        ws.append([ym, pay_day, p["사번"], p["성명"], p["부서"], ro[4], ro[5], amt(p["지급합계"]), int(share), ""])
    ws.append([ym, pay_day, "", "월 합계", "", "", "", base, total, "장부 퇴직급여 전표와 같음"])
    yr_tot += total
ws.append([]); ws.append(["2026년 합계", "", "", "", "", "", "", "", yr_tot, "DC형은 부담금 납입으로 회사 의무 끝 — 결산일 퇴직금 추계액(충당부채) 설정 대상 아님"])
for row in ws.iter_rows(min_row=5):
    for c in row:
        if isinstance(c.value, int):
            c.number_format = "#,##0"
print(f"퇴직연금 DC 부담금 {len(contrib)}개월 합계 {yr_tot:,}")
save(wb, name("퇴직연금DC부담금내역"))

# ── 3) 차입금 약정·이자 내역 ─────────────────────────────
LOANS = [
    ("L-01", "신한은행", "장기차입금", "운전자금 일반대출", date(2023, 6, 26), 100_000_000, 4.7, "매월 25일(직전 25일~전일 일할)", date(2028, 6, 25), "만기 일시상환", "변동금리(CD 91일물+가산), 2026년 적용 연 4.7%"),
    ("L-02", "류동영", "단기차입금", "개인 차입(금전소비대차)", date(2025, 2, 14), 50_000_000, 7.2, "매월 14일 월 300,000원", date(2027, 2, 13), "만기 일시상환", "2026-02-14 1년 연장 · 개인 대여자 — 이자 지급 때 비영업대금 이익 원천징수(25%) 대상"),
    ("L-03", "류동영", "단기차입금", "개인 차입(금전소비대차)", date(2026, 2, 14), 50_000_000, 7.2, "매월 14일 월 300,000원", date(2027, 2, 13), "만기 일시상환", "개인 대여자 — 이자 지급 때 비영업대금 이익 원천징수(25%) 대상"),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "차입금약정"
head(ws, "차입금 약정 현황", ["약정번호", "대여자", "계정과목", "대출 종류", "약정일", "약정금액", "연 이율(%)", "이자 지급", "만기일", "상환 방법", "기말 잔액", "비고"])
for code, who, acc, kind, d0, prin, rate, pay, due, how, note in LOANS:
    ws.append([code, who, acc, kind, d0, prin, rate, pay, due, how, prin, note])
loan_tot = sum(x[5] for x in LOANS)
book_loan = -(acc_open("단기차입금") + acc_move("단기차입금") + acc_open("장기차입금") + acc_move("장기차입금"))
assert loan_tot == book_loan, (loan_tot, book_loan)
ws2 = wb.create_sheet("이자지급내역")
head(ws2, "2026년 이자 지급 내역(통장 출금 기준)", ["지급일", "대여자", "약정번호", "이자 금액", "적요"])
for r in J:
    if r["계정과목"] == "이자비용":
        who = r["거래처"] or ""
        ws2.append([r["전표일자"], who, "L-01" if who == "신한은행" else "L-02·L-03", amt(r["차변"]), r["적요"]])
for w in (ws, ws2):
    for row in w.iter_rows(min_row=5):
        for c in row:
            if isinstance(c.value, int):
                c.number_format = "#,##0"
            if isinstance(c.value, date):
                c.number_format = "yyyy-mm-dd"
print(f"차입금 약정 합계 {loan_tot:,} = 장부 기말 차입금 {book_loan:,}")
save(wb, name("차입금약정이자내역"))

# ── 4) 거래처별잔액 ─────────────────────────────────────
DEBIT_NATURE = {"외상매출금", "미수금", "선급금", "가지급금", "임차보증금", "받을어음"}
bal = defaultdict(lambda: [0, 0, 0, ""])   # 전기이월, 차변, 대변, 코드
for r in OPEN:
    if r[3]:
        k = (r[1], r[3]); bal[k][0] += amt(r[4]) - amt(r[5]) if r[1] in DEBIT_NATURE else amt(r[5]) - amt(r[4]); bal[k][3] = r[2] or ""
for r in J:
    if r["거래처"] and r["계정과목"] in DEBIT_NATURE | {"미지급금", "선수금", "외상매입금", "단기차입금", "장기차입금", "미지급비용"}:
        k = (r["계정과목"], r["거래처"]); bal[k][1] += amt(r["차변"]); bal[k][2] += amt(r["대변"]); bal[k][3] = bal[k][3] or (r["거래처코드"] or "")
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "거래처별잔액"
head(ws, "거래처별 잔액(거래처원장 합계)", ["계정과목", "거래처코드", "거래처명", "전기이월", "차변", "대변", "잔액"],
     f"회사명 : {CO}    기간 : 2026-01-01 ~ 2026-12-31")
recv = 0
for (acc, who), (op, dr, cr, code) in sorted(bal.items()):
    end = op + (dr - cr if acc in DEBIT_NATURE else cr - dr)
    if op == 0 and dr == 0 and cr == 0:
        continue
    ws.append([acc, code, who, op, dr, cr, end])
    if acc == "외상매출금":
        recv += end
for row in ws.iter_rows(min_row=5):
    for c in row:
        if isinstance(c.value, int):
            c.number_format = "#,##0"
book_recv = acc_open("외상매출금") + acc_move("외상매출금")
assert recv == book_recv, (recv, book_recv)
print(f"거래처별잔액 외상매출금 합계 {recv:,} = 장부 {book_recv:,}")
save(wb, name("거래처별잔액"))
