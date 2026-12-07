# -*- coding: utf-8 -*-
"""E01 (주)한빛메디칼 — 의료기기 도매."""
from engine import Book, D, wd, eom, add_months, r10, YEAR_END
from common import names, accum_open, payroll_year, card_month, rand_day
from openpyxl import Workbook


def build():
    b = Book("E01", "(주)한빛메디칼", "한빛메디칼", seed=101,
             coa_extra={908: ("외환차익", "수익"), 932: ("외환차손", "비용"), 984: ("재고자산감모손실", "비용")})
    rng = b.rng
    b.info = {"상호": "(주)한빛메디칼", "사업자번호": "214-87-35021", "대표자": "윤재석", "업태": "도매",
              "종목": "의료기기 도매", "사업장": "경기도 성남시 중원구 둔촌대로 ○○ 한빛빌딩 3층",
              "결산일": "2025-12-31", "결산 단계": "결산 후", "회계연도": "2025-01-01 ~ 2025-12-31",
              "퇴직연금 유형": "DC", "중소기업 여부": True, "상시근로자 수": 18,
              "비고": "수입상품(미국 Orion Medical) 외화 외상매입금 보유. 2025-12-31 매매기준율 USD 1,470.00원. "
                      "대손충당금은 기말 외상매출금 잔액의 1%를 보충법으로 설정(전기와 동일). "
                      "장기차입금(미래은행 시설자금 3억원, 연 4.8%)은 2026-06-30부터 매년 1억원씩 3회 분할상환. "
                      "가지급금 인정이자율은 당좌대출이자율(4.6%) 적용."}
    b.card_partner = b.p("한결카드", "카드사")
    bank = b.p("미래은행", "금융기관")
    # 거래처
    cust = ["(의)청림의료재단", "서해종합병원", "가온재활의학과의원", "한결정형외과의원", "(주)미소메디팜", "봄빛내과의원",
            "(주)하늘메디컬서플라이", "새솔요양병원", "(의)우성의료재단", "다온통증의학과의원", "(주)정안메디텍",
            "푸른숲정형외과의원", "(주)대명의료유통", "온누리재활요양병원", "해맑은소아청소년과의원", "(주)세움헬스케어",
            "한마음신경외과의원", "도담재활병원", "(주)명진의료기", "나래내과의원", "(의)성모의료재단", "참조은병원"]
    for c in cust:
        b.p(c, "매출처")
    vend = ["(주)태성메디칼", "(주)신우의료기", "(주)코리아바이오텍", "(주)동원메디텍", "(주)다솜헬스", "(주)한일정밀",
            "(주)메디스타", "(주)고려재활기기"]
    for v in vend:
        b.p(v, "매입처")
    orion = b.p("Orion Medical Inc.", "해외매입처", bno="")
    customs = b.p("인천세관", "기관", bno="")
    land = b.p("(주)대성빌딩", "매입처")
    logi = b.p("(주)바른로지스", "매입처")
    tele = b.p("(주)한누리텔레콤", "매입처")
    taxacct = b.p("한별세무회계", "매입처", corp=False)
    ins = b.p("미래손해보험(주)", "매입처")
    pension = b.p("미래생명 퇴직연금", "금융기관")
    exporter = b.p("(주)글로벌메드익스포트", "매출처")
    welfare = b.p("(사)늘봄장애인복지관", "매출처")
    ceo = b.p("윤재석", "임원", bno="")

    # ---------- 기초 ----------
    open_ar = {}
    for c in rng.sample(cust, 14):
        open_ar[c] = r10(rng.randint(15, 60) * 1_100_000)
    for c, a in open_ar.items():
        b.open_bal(108, a, 0, c)
    ar_tot = sum(open_ar.values())
    b.open_bal(109, 0, r10(ar_tot * 0.01))
    open_ap = {v: r10(rng.randint(20, 55) * 1_100_000) for v in vend[:6]}
    for v, a in open_ap.items():
        b.open_bal(251, 0, a, v)
    b.open_bal(103, 420_000_000, 0, "")
    b.open_bal(146, 652_400_000, 0, "")
    b.open_bal(134, 150_000_000, 0, ceo)
    b.open_bal(232, 80_000_000, 0, land)
    b.open_bal(331, 0, 500_000_000, "")
    assets = [("1톤 화물차", 208, 32_000_000, D(2023, 3, 10), 5), ("화물밴(3인승)", 208, 41_000_000, D(2024, 2, 5), 5),
              ("창고 랙·지게차", 212, 58_000_000, D(2022, 8, 1), 5), ("사무용 PC·집기", 212, 27_500_000, D(2023, 1, 15), 5)]
    for n, a, c, acq, life in assets:
        acc = accum_open(c, acq, life)
        b.asset(n, a, c, acq, life, acc)
        b.open_bal(a, c, 0, "")
        b.open_bal(a + 1, 0, acc, "")
    b.open_bal(293, 0, 300_000_000, bank)
    b.open_bal(253, 0, 11_870_000, b.card_partner)
    b.open_bal(253, 0, 3_300_000, logi)
    open_vat, open_ctax = 41_260_000, 38_500_000
    b.open_bal(261, 0, open_vat + open_ctax, "세무서")
    b.p("세무서", "기관", bno="")

    # ---------- 급여 ----------
    staff = [dict(name="윤재석", title="대표이사", base=9_000_000, acct=801)]
    for i, nm in enumerate(names(rng, 17)):
        title = ["부장", "차장", "과장", "과장", "대리", "대리", "대리", "주임", "주임", "사원"][i % 10]
        base = {"부장": 6_200_000, "차장": 5_300_000, "과장": 4_600_000, "대리": 3_900_000, "주임": 3_400_000,
                "사원": 3_000_000}[title]
        staff.append(dict(name=nm, title=title, base=base + rng.randint(0, 20) * 10_000, acct=802))
    open_wh, open_er = 9_284_000, 7_512_000
    b.open_bal(254, 0, open_wh, "")
    b.open_bal(262, 0, open_er, "")
    rows, dec_er = payroll_year(b, staff, open_wh=open_wh, open_er=open_er)
    annual = sum(s["base"] for s in staff if s["acct"] == 802) * 12
    for m in range(1, 13):
        amt = r10(annual / 12 / 12)
        b.post(wd(D(2025, m, 26)), [(806, amt, 0, pension, f"{m}월 DC형 퇴직연금 부담금"),
                                    (103, 0, amt, pension, f"{m}월 DC형 퇴직연금 부담금")])

    # ---------- 기초 채권·채무 정리 ----------
    for c, a in open_ar.items():
        b.post(rand_day(rng, rng.choice([1, 2]), 5, 27), [(103, a, 0, c, f"{c} 외상대금 입금"), (108, 0, a, c, f"{c} 외상대금 입금")])
    for v, a in open_ap.items():
        b.post(rand_day(rng, 1, 20, 28), [(251, a, 0, v, f"{v} 대금 지급"), (103, 0, a, v, f"{v} 대금 지급")])
    b.post(wd(D(2025, 1, 10)), [(253, 3_300_000, 0, logi, "2024년 12월 물류대행 수수료 지급"),
                                (103, 0, 3_300_000, logi, "2024년 12월 물류대행 수수료 지급")])
    b.post(D(2025, 3, 31), [(261, 35_000_000, 0, "세무서", "2024년 법인세 납부"), (103, 0, 35_000_000, "세무서", "2024년 법인세 납부")])
    b.post(D(2025, 4, 30), [(261, 3_500_000, 0, "세무서", "2024년 법인지방소득세 납부"),
                            (103, 0, 3_500_000, "세무서", "2024년 법인지방소득세 납부")])

    # ---------- 매출 ----------
    hold = "(주)하늘메디컬서플라이"
    for m in range(1, 13):
        n = rng.randint(34, 42)
        for _ in range(n):
            c = rng.choice(cust)
            d = rand_day(rng, m, 1, 28)
            sup = rng.randint(20, 160) * 100_000
            item = rng.choice(["환자감시장치", "수액펌프", "초음파 프로브", "재활 치료기", "소모성 의료기기", "수술용 기구세트",
                               "전동침대", "저주파 자극기", "혈압계·체온계", "드레싱 소모품"])
            coll = d + __import__("datetime").timedelta(days=rng.randint(30, 70))
            if c == hold and m >= 11:
                coll = None
            b.sale(d, c, sup, f"{item} 납품", collect=wd(coll) if coll else None)
        # 영세율(구매확인서) 공급 — 분기 1회
        if m in (3, 6, 9, 12):
            d = rand_day(rng, m, 5, 20)
            sup = rng.randint(180, 320) * 100_000
            b.sale(d, exporter, sup, "수출용 의료기기 공급(구매확인서 근거 영세율)", kind="영세",
                   collect=wd(add_months(d, 1)) if m < 12 else None, tag=f"zero_{m}")
            b.vat[-1]["품목"] = "환자감시장치 외(구매확인서 PKT2025-%03d)" % m
    # 면세(장애인보장구)
    for m in (4, 10):
        d = rand_day(rng, m, 8, 20)
        b.sale(d, welfare, 8_600_000 if m == 4 else 12_400_000, "장애인용 수동휠체어 납품(장애인보장구 면세)", kind="면세",
               collect=wd(add_months(d, 1)), tag=f"exempt_{m}")
        b.vat[-1]["품목"] = "장애인용 수동휠체어"
    # 함정: 같은 날 같은 거래처 같은 금액 2건
    d = D(2025, 11, 20)
    for item in ("저주파 자극기 PT-200 10대", "견인치료기 TR-5 1대"):
        b.sale(d, "가온재활의학과의원", 7_450_000, "재활기기 납품", collect=D(2025, 12, 22), tag="twin")
        b.vat[-1]["품목"] = item
    # 오류: 12월 매출 이중 입력
    d = D(2025, 12, 12)
    b.sale(d, "(의)청림의료재단", 18_600_000, "환자감시장치 12월 납품(세금계산서 1건)", tag="dup_orig")
    b.vat[-1]["품목"] = "환자감시장치 BM-7 4대"
    vid, _ = b.sale(d, "(의)청림의료재단", 18_600_000, "환자감시장치 12월 납품(세금계산서 1건)", tag="dup")
    b.hometax_skip.add(vid)
    # 오류: 통장 입금 누락 대상 매출
    b.sale(D(2025, 11, 14), hold, 20_000_000, "수술용 기구세트 납품", tag="hold_sale")
    b.bank_extra.append((D(2025, 12, 30), 22_000_000, "하늘메디컬서플라이", "외상대금 입금"))

    # ---------- 매입(국내) ----------
    for m in range(1, 13):
        for _ in range(rng.randint(13, 17)):
            v = rng.choice(vend)
            d = rand_day(rng, m, 1, 28)
            sup = rng.randint(30, 160) * 100_000
            pay = wd(add_months(d, 1, 25))
            b.purchase(d, v, sup, 146, "상품 매입", pay=pay)
    # ---------- 수입 ----------
    imports = [(D(2025, 2, 12), 120_000, 1445.0, D(2025, 4, 11), 1462.5),
               (D(2025, 5, 14), 135_000, 1390.0, D(2025, 7, 14), 1378.0),
               (D(2025, 8, 11), 120_000, 1385.0, D(2025, 10, 10), 1418.0),
               (D(2025, 11, 7), 180_000, 1458.0, None, None),
               (D(2025, 12, 10), 95_000, 1462.0, None, None)]
    for i, (d, usd, rate, pd, prate) in enumerate(imports):
        krw = int(usd * rate)
        b.post(d, [(146, krw, 0, orion, f"수입상품 입고 USD {usd:,} @{rate:,.2f}"),
                   (251, 0, krw, orion, f"수입상품 외화외상매입금 USD {usd:,} @{rate:,.2f}")], f"imp_{i}")
        vat = r10(krw * 0.1)
        b.post(d + __import__("datetime").timedelta(days=2),
               [(135, vat, 0, customs, "수입부가세 납부(수입세금계산서)"), (103, 0, vat, customs, "수입부가세 납부")],
               vat=dict(구분="매입", 거래처=customs, 공급가액=krw, 부가세=vat, 합계=krw + vat, 적요="수입세금계산서", 유형="수입"))
        if pd:
            pk = int(usd * prate)
            diff = pk - krw
            lines = [(251, krw, 0, orion, f"수입대금 송금 USD {usd:,} @{prate:,.2f}"),
                     (103, 0, pk, orion, f"수입대금 송금 USD {usd:,} @{prate:,.2f}")]
            lines.append((932, diff, 0, orion, "외환차손") if diff > 0 else (908, 0, -diff, orion, "외환차익"))
            b.post(pd, lines)

    # ---------- 월 고정비 ----------
    for m in range(1, 13):
        b.purchase(D(2025, m, 1), land, 8_000_000, 819, f"{m}월 사무실·창고 임차료", ap=253, pay=wd(D(2025, m, 5)))
        b.purchase(eom(2025, m), land, rng.randint(9, 14) * 100_000, 815, f"{m}월 관리비(전기·수도)", ap=253,
                   pay=wd(add_months(D(2025, m, 1), 1, 10)))
        b.purchase(wd(D(2025, m, 20)), tele, 420_000 + rng.randint(0, 6) * 10_000, 814, f"{m}월 통신요금", ap=253,
                   pay=wd(D(2025, m, 25)))
        b.purchase(wd(D(2025, m, 25)), taxacct, 500_000, 831, f"{m}월 세무기장 수수료", ap=253, pay=wd(D(2025, m, 27)))
        if m <= 11:
            b.purchase(eom(2025, m), logi, 3_000_000, 831, f"{m}월 물류대행 수수료", ap=253,
                       pay=wd(add_months(D(2025, m, 1), 1, 10)), tag=f"logi_{m}")
        b.post(wd(D(2025, m, 20)), [(931, 1_200_000, 0, bank, f"{m}월 시설자금 대출이자"),
                                    (103, 0, 1_200_000, bank, f"{m}월 시설자금 대출이자")])
        card_month(b, m, [
            dict(acct=811, merchants=["푸른식당", "한솥가득 성남점", "다래한정식", "카페온유", "명가국밥"], n=(7, 11),
                 amt=(40_000, 380_000), memo="직원 식대", user=["관리팀", "영업1팀", "영업2팀"]),
            dict(acct=813, merchants=["바다회관", "청담일식", "한우명가", "모던스테이크하우스"], n=(3, 5),
                 amt=(180_000, 850_000), memo="거래처 접대 식대", user=["대표이사", "영업1팀", "영업2팀"]),
            dict(acct=812, merchants=["코레일 승차권", "카카오T 택시", "고속버스 터미널"], n=(4, 7), amt=(15_000, 120_000),
                 memo="영업 출장 교통비", deduct=False, user=["영업1팀", "영업2팀"]),
            dict(acct=822, merchants=["둔촌셀프주유소", "성남에너지주유소"], n=(5, 7), amt=(60_000, 140_000),
                 memo="화물차 주유", user=["물류팀"]),
            dict(acct=830, merchants=["오피스마트", "다있소 성남점"], n=(1, 3), amt=(30_000, 280_000), memo="사무용품 구입"),
            dict(acct=824, merchants=["한빛택배 성남지점"], n=(2, 3), amt=(80_000, 320_000), memo="택배비"),
        ])
    # 접대비 매입세액: 위 카드에서 공제 처리됨(오류)
    # 보험료(1년분 선지급) — 정상 결산 반영
    b.post(D(2025, 3, 3), [(821, 2_400_000, 0, ins, "제조물책임보험료(2025.03.01~2026.02.28)"),
                           (103, 0, 2_400_000, ins, "제조물책임보험료(2025.03.01~2026.02.28)")], "pl_ins")
    # 이자수익·중간예납
    for m in (3, 6, 9, 12):
        intr = rng.randint(80, 160) * 10_000
        wt = r10(intr * 0.154)
        b.post(D(2025, m, 21) if m != 12 else D(2025, 12, 22),
               [(103, intr - wt, 0, bank, "보통예금 결산이자"), (136, wt, 0, bank, "이자소득 원천징수"),
                (901, 0, intr, bank, "보통예금 결산이자")])
    b.post(D(2025, 9, 1), [(136, 19_800_000, 0, "세무서", "법인세 중간예납"), (103, 0, 19_800_000, "세무서", "법인세 중간예납")])
    # 가지급금 추가 인출
    b.post(D(2025, 6, 30), [(134, 30_000_000, 0, ceo, "대표이사 가지급"), (103, 0, 30_000_000, ceo, "대표이사 가지급")],
           "ceo_loan")
    # 비품 추가 취득
    b.purchase(D(2025, 7, 8), "(주)한일정밀", 12_000_000, 212, "물류창고 전동 핸드파렛트·선반 추가 구입", ap=253,
               pay=wd(D(2025, 7, 31)))
    b.asset("전동 핸드파렛트·선반", 212, 12_000_000, D(2025, 7, 8), 5)

    # ---------- 정산 ----------
    b.card_settle(11_870_000)
    b.vat_settle(open_vat)

    # ---------- 결산정리 ----------
    b.post_depreciation()
    b.post(YEAR_END, [(811, dec_er[811], 0, "국민건강보험공단", "12월분 4대보험 회사부담분 미지급"),
                      (262, 0, dec_er[811], "국민건강보험공단", "12월분 4대보험 회사부담분 미지급")], "accr_ins")
    b.post(YEAR_END, [(133, 400_000, 0, ins, "제조물책임보험 선급분(2026.01~02)"),
                      (821, 0, 400_000, ins, "제조물책임보험 선급분(2026.01~02)")], "prepaid")
    # 재고(장부 기말) → 매출원가
    items = [("환자감시장치 BM-7", 2_150_000), ("수액펌프 IP-30", 1_380_000), ("초음파 프로브 C5", 3_420_000),
             ("저주파 자극기 PT-200", 410_000), ("견인치료기 TR-5", 6_800_000), ("전동침대 HB-3", 1_950_000),
             ("수술용 기구세트 S12", 870_000), ("혈압계 BP-100", 92_000), ("드레싱 폼 10x10(박스)", 48_000),
             ("일회용 주사기 5cc(박스)", 21_000), ("수동휠체어 WC-1", 430_000), ("체온계 IR-2", 38_000),
             ("산소포화도 측정기", 165_000), ("인공호흡 마스크(박스)", 54_000), ("멸균포 세트(박스)", 36_000),
             ("Orion 초음파 진단기 OX-9", 18_600_000), ("Orion 프로브 OX-L", 4_250_000)]
    inv = []
    for nm, price in items:
        q = rng.randint(4, 60) if price > 1_000_000 else rng.randint(40, 600)
        if price > 10_000_000:
            q = rng.randint(6, 12)
        inv.append([nm, q, price])
    factor = 800_000_000 / sum(q * p for _, q, p in inv)
    for row in inv:
        row[1] = max(6, int(row[1] * factor))
    shortages = {"초음파 프로브 C5": (2, "파손(낙하) — 수리불가"), "수액펌프 IP-30": (3, "유효기간 경과 폐기 대상"),
                 "드레싱 폼 10x10(박스)": (40, "유효기간 경과 폐기 대상"), "일회용 주사기 5cc(박스)": (60, "포장 훼손 폐기"),
                 "멸균포 세트(박스)": (40, "멸균 유효기간 경과")}
    book_end = sum(q * p for _, q, p in inv)
    short_amt = sum(shortages[n][0] * p for n, q, p in inv if n in shortages)
    bal146 = b.balances()[146]
    cogs = bal146 - book_end
    b.post(YEAR_END, [(451, cogs, 0, "", "상품매출원가 대체(기말 장부재고 기준)"), (146, 0, cogs, "", "상품매출원가 대체")], "cogs")
    b.post_income_tax()
    b.fix_opening()
    b.number()

    # ---------- 증빙 ----------
    bank_file, bank_end = b.write_bank("미래은행", "512-910234-01-017")
    ht_extra = dict(구분="매입", 거래처=logi, 공급가액=3_000_000, 부가세=300_000, 합계=3_300_000, 적요="12월 물류대행 수수료",
                    유형="과세", date=YEAR_END, 발급일자=D(2026, 1, 6), 품목="12월 물류대행 수수료(입출고·보관)")
    b.hometax_extra.append(ht_extra)
    ht_file = b.write_hometax()
    wb = Workbook()
    ws = wb.active
    ws.title = "재고실사표"
    ws.append(["2025년 기말 재고실사표 (실사일 2025-12-31, 장소: 성남 물류창고)"])
    ws.append(["실사자: 물류팀 / 입회: 관리팀"])
    ws.append(["품목", "단위", "단가", "장부수량", "실사수량", "차이수량", "장부금액", "실사금액", "차이금액", "비고"])
    for nm, q, p in inv:
        sq = q - shortages.get(nm, (0, ""))[0]
        ws.append([nm, "EA" if "박스" not in nm else "BOX", p, q, sq, sq - q, q * p, sq * p, (sq - q) * p,
                   shortages.get(nm, (0, ""))[1]])
    ws.append(["합계", "", "", "", "", "", book_end, book_end - short_amt, -short_amt, ""])
    for col, w in zip("ABCDEFGHIJ", [26, 6, 12, 10, 10, 10, 14, 14, 14, 26]):
        ws.column_dimensions[col].width = w
    inv_path = b.ev_path("재고실사표")
    wb.save(inv_path)
    inv_file = inv_path.split("/")[-1]
    b.evidence = {"통장": bank_file, "홈택스": ht_file, "재고실사": inv_file}

    # ---------- 정답 ----------
    bal = b.balances()
    fx = 180_000 * (1470 - 1458) + 95_000 * (1470 - 1462)
    b.err("결산정리 누락", "외화환산 누락", f"외상매입금(251) Orion Medical Inc. 기말잔액 USD 275,000 — {b.vref('imp_3')}, {b.vref('imp_4')}",
          "11·12월 수입분 외화외상매입금(USD 180,000 @1,458, USD 95,000 @1,462)이 기말 매매기준율 1,470원으로 환산되지 않음.",
          fx, f"(차) 외화환산손실(935) {fx:,} / (대) 외상매입금(251, Orion Medical Inc.) {fx:,}",
          "장부만(회사정보 비고의 기말환율)", "중", [b.vcheck("imp_3", 251), b.vcheck("imp_4", 251)])
    b.err("결산정리 누락", "재고감모손실 미반영", "상품(146)·상품매출원가 대체 " + b.vref("cogs"),
          "재고실사표상 실사금액이 장부금액보다 적으나(파손·유효기간 경과) 장부 기말재고 기준으로 매출원가를 대체해 상품이 과대계상됨.",
          short_amt, f"(차) 재고자산감모손실(984, 비정상) 또는 상품매출원가(451) {short_amt:,} / (대) 상품(146) {short_amt:,}",
          f"증빙({inv_file})", "상", [b.vcheck("cogs", 146), b.echeck(inv_file, "유효기간 경과")])
    b.err("기록 오류", "매출 이중계상", f"상품매출(401)·외상매출금(108) (의)청림의료재단 {b.vref('dup_orig')}와 {b.vref('dup')}",
          "같은 세금계산서 1건(공급가 18,600,000)이 두 전표로 입력되어 매출·부가세예수금·외상매출금이 과대. 매입매출장에도 2건, 홈택스에는 1건.",
          18_600_000, "(차) 상품매출(401) 18,600,000, 부가세예수금(255) 1,860,000 / (대) 외상매출금(108) 20,460,000 — 2기 확정 부가세 수정신고 검토",
          "장부만(홈택스 목록으로 확정)", "상", [b.vcheck("dup_orig", 401), b.vcheck("dup", 401)])
    ar = bal[108]
    allow_need = r10(ar * 0.01)
    allow_have = -bal[109]
    b.err("결산정리 누락", "대손충당금 미설정", "대손충당금(109) — 기말 외상매출금 대비",
          f"회사 정책(기말 외상매출금의 1% 보충법)에도 당기 대손충당금 보충 전표가 없음. 기말 외상매출금 {ar:,} 기준 필요액 {allow_need:,}, 계상액 {allow_have:,}(기초 잔액 그대로).",
          allow_need - allow_have, f"(차) 대손상각비(835) {allow_need - allow_have:,} / (대) 대손충당금(109) {allow_need - allow_have:,} (이중계상·입금누락 수정 후 채권으로 재계산)",
          "장부만(회사정보 비고의 정책)", "하", [b.acheck(109), b.acheck(108)])
    ent = [v for v in b.vat if v["유형"] == "카드" and any(l[0] == 813 for l in b.vouchers[v["vid"]]["lines"])]
    ent_vat = sum(v["부가세"] for v in ent)
    b.tags["ent"] = [v["vid"] for v in ent]
    b.err("부가세", "기업업무추진비 매입세액 공제", f"기업업무추진비(813)·부가세대급금(135) 법인카드 접대 식대 {len(ent)}건(예: {b.vref('ent', 0)})",
          "거래처 접대 식대의 카드매입세액을 부가세대급금으로 공제함. 기업업무추진비 관련 매입세액은 불공제 대상(부가가치세법 39조).",
          ent_vat, f"(차) 기업업무추진비(813) {ent_vat:,} / (대) 부가세대급금(135) {ent_vat:,} — 해당 신고기간 매입세액 공제분 수정신고",
          "장부만", "중", [b.vcheck("ent", 813), b.vcheck("ent", 135)])
    intr = int(150_000_000 * 0.046) + int(30_000_000 * 0.046 * 185 / 365)
    b.err("법인세·세무", "가지급금 인정이자 미계상", f"가지급금(134) 대표이사 윤재석 — 기초 150,000,000, {b.vref('ceo_loan')} 30,000,000 추가",
          "업무무관 가지급금에 대한 약정이자·이자수익 계상이 없음. 인정이자(당좌대출이자율 4.6%) 익금산입·상여 처분 및 지급이자 손금불산입 세무조정 대상.",
          intr, f"세무조정: 인정이자 {intr:,} 익금산입(상여), 업무무관자산 관련 지급이자 손금불산입. 이자 약정 시 (차) 미수수익 / (대) 이자수익",
          "장부만(회사정보 비고의 이자율)", "상", [b.vcheck("ceo_loan", 134), b.acheck(134)])
    b.err("기록 오류", "통장 입금 미기장", f"보통예금(103)·외상매출금(108) (주)하늘메디컬서플라이 — 11월 매출 {b.vref('hold_sale')} 미회수 상태",
          "통장거래내역 2025-12-30 하늘메디컬서플라이 입금 22,000,000이 장부에 없음. 보통예금 장부잔액이 통장잔액보다 22,000,000 적고 외상매출금 과대.",
          22_000_000, "(차) 보통예금(103) 22,000,000 / (대) 외상매출금(108, (주)하늘메디컬서플라이) 22,000,000",
          f"증빙({bank_file})", "중", [b.vcheck("hold_sale", 108), b.echeck(bank_file, "하늘메디컬서플라이")])
    b.err("결산정리 누락", "12월 비용·미지급금 누락", f"지급수수료(831)·미지급금(253) (주)바른로지스 — 1~11월은 월말 계상({b.vref('logi_11')}), 12월분 없음",
          "홈택스 매입 세금계산서(작성일 2025-12-31, 공급가 3,000,000)인 12월 물류대행 수수료가 장부에 없음. 비용·미지급금 과소, 매입세액 누락.",
          3_000_000, "(차) 지급수수료(831) 3,000,000, 부가세대급금(135) 300,000 / (대) 미지급금(253, (주)바른로지스) 3,300,000",
          f"증빙({ht_file})", "하", [b.vcheck("logi_11", 831), b.echeck(ht_file, "12월 물류대행 수수료")])
    b.err("결산정리 누락", "유동성장기부채 대체 누락", "장기차입금(293) 미래은행 300,000,000",
          "2026-06-30 상환 예정분 100,000,000이 1년 이내 만기인데 유동성장기부채로 대체하지 않음(유동·비유동 분류 오류).",
          100_000_000, "(차) 장기차입금(293) 100,000,000 / (대) 유동성장기부채(264) 100,000,000",
          "장부만(회사정보 비고의 상환조건)", "중", [b.acheck(293)])
    b.trap(f"상품매출 영세율 — {b.vrefs('zero_3').split(',')[0]} 등 (주)글로벌메드익스포트 분기별 공급",
           "과세 상품매출인데 부가세가 0원이라 부가세 누락처럼 보임.",
           f"구매확인서에 근거한 영세율 공급(적요 명시). 홈택스 목록에 '영세율 세금계산서'로 발급되어 있음({ht_file}).",
           [b.vcheck("zero_3", 401), b.echeck(ht_file, "영세율 세금계산서")])
    b.trap(f"상품매출 면세 — {b.vref('exempt_4')}, {b.vref('exempt_10')} (사)늘봄장애인복지관",
           "의료기기 매출은 원칙상 과세인데 부가세 없이 계상됨.",
           f"장애인용 수동휠체어는 장애인보장구로 부가세 면세. 홈택스에 '계산서'로 발급({ht_file}).",
           [b.vcheck("exempt_4", 401), b.echeck(ht_file, "계산서")])
    b.trap(f"가온재활의학과의원 {b.vref('twin', 0)}, {b.vref('twin', 1)}",
           "같은 날·같은 거래처·같은 금액(공급가 7,450,000)·같은 적요의 매출 2건으로 이중계상처럼 보임.",
           f"홈택스에 승인번호가 다른 세금계산서 2건(품목: 저주파 자극기 10대, 견인치료기 1대)이 있고 12월에 2건 모두 각각 입금됨({ht_file}).",
           [b.vcheck("twin", 401, 0), b.vcheck("twin", 401, 1), b.echeck(ht_file, "견인치료기 TR-5 1대")])
    b.write_ledger()
    return b.write_answers(), b


if __name__ == "__main__":
    ans, b = build()
    print(b.code, len(b.vouchers), "vouchers", sum(len(v["lines"]) for v in b.vouchers), "lines",
          "errors", len(ans["오류"]), "traps", len(ans["함정"]))
    bal = b.balances()
    print("매출", -bal[401], "순이익전", b.income_before_tax())
