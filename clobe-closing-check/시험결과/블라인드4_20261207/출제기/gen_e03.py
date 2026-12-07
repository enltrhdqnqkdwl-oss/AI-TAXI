# -*- coding: utf-8 -*-
"""E03 (주)온담푸드 — 한식 프랜차이즈 본사(가맹점 식자재 물류)."""
import datetime as dt
from engine import Book, D, wd, eom, add_months, r10, YEAR_END
from common import names, accum_open, payroll_year, card_month, rand_day
from openpyxl import Workbook

LOC = ["강남역", "신촌", "건대입구", "홍대", "잠실", "노원", "수원역", "수원시청", "분당서현", "일산", "부천", "인천구월",
       "안양", "평택", "천안", "청주", "대전둔산", "세종", "전주", "광주상무", "목포", "여수", "대구동성로", "구미",
       "포항", "울산삼산", "창원", "김해", "부산서면", "해운대", "진주", "원주", "춘천", "강릉", "제주", "의정부",
       "하남미사", "김포", "화성동탄", "시흥배곧"]


def build():
    b = Book("E03", "(주)온담푸드", "온담푸드", seed=303,
             coa_extra={294: ("가맹보증금", "부채"), 412: ("가맹비수입", "수익"), 413: ("로열티수입", "수익")})
    rng = b.rng
    b.info = {"상호": "(주)온담푸드", "사업자번호": "137-81-62094", "대표자": "한경민", "업태": "도매, 서비스",
              "종목": "프랜차이즈 본사(가맹점 식자재 공급·가맹사업)", "사업장": "경기도 용인시 처인구 백암면 ○○로 물류센터",
              "결산일": "2025-12-31", "결산 단계": "결산 후", "회계연도": "2025-01-01 ~ 2025-12-31",
              "퇴직연금 유형": "없음", "중소기업 여부": True, "상시근로자 수": 22,
              "비고": "가맹점에 매월 말 식자재 월합계 세금계산서(가공식품 과세)·계산서(농산물 면세) 발행. "
                      "로열티는 점포당 월 600,000원(부가세 별도)으로 매월 말일자 세금계산서 발행. "
                      "신규 가맹 시 가입비 10,000,000원(부가세 별도)과 가맹보증금 5,000,000원 수령(보증금은 계약 종료 시 반환). "
                      "퇴직금 추계액(2025-12-31) 298,600,000원. 대손충당금은 기말 외상매출금의 1% 보충법."}
    b.card_partner = b.p("한결카드", "카드사")
    bank = b.p("미래은행", "금융기관")
    tax = b.p("세무서", "기관", bno="")
    stores = [f"온담국밥 {l}점" for l in LOC]
    for s in stores:
        b.p(s, "가맹점", corp=False)
    new = {"하남미사": D(2025, 3, 10), "김포": D(2025, 4, 21), "화성동탄": D(2025, 6, 2), "시흥배곧": D(2025, 8, 18),
           "의정부": D(2025, 9, 22), "강릉": D(2025, 10, 27)}
    open_date = {s: new.get(s.split(" ")[1][:-1]) for s in stores}
    closed = "온담국밥 구미점"
    close_date = D(2025, 8, 31)
    vend_t = ["(주)장수식품", "(주)한우리푸드", "(주)바른소스", "(주)정담육가공", "(주)하나포장"]
    vend_f = ["백암농협 공판장", "(주)들녘농산", "청정채소영농조합법인"]
    for v in vend_t + vend_f:
        b.p(v, "매입처")
    cold = b.p("(주)새벽콜드체인", "매입처")
    land = b.p("(주)용인물류개발", "매입처")
    ins = b.p("미래손해보험(주)", "매입처")
    eqv = b.p("(주)한랭설비", "매입처")
    char = b.p("(재)용인희망나눔재단", "기관")

    # ---------- 기초 ----------
    active0 = [s for s in stores if open_date[s] is None]
    for s in active0:
        b.open_bal(108, r10(rng.randint(70, 140) * 110_000), 0, s)
    b.open_bal(109, 0, 3_960_000)
    for s in active0:
        b.open_bal(294, 0, 5_000_000, s)
    b.open_bal(103, 350_000_000, 0, "")
    b.open_bal(146, 318_000_000, 0, "")
    b.open_bal(232, 60_000_000, 0, land)
    b.open_bal(331, 0, 400_000_000, "")
    assets = [("냉장탑차 3대", 208, 162_000_000, D(2023, 5, 8), 5), ("지게차·랙 설비", 206, 88_000_000, D(2022, 3, 2), 8),
              ("사무용 집기·PC", 212, 31_000_000, D(2023, 2, 1), 5)]
    for n, a, c, acq, life in assets:
        acc = accum_open(c, acq, life)
        b.asset(n, a, c, acq, life, acc)
        b.open_bal(a, c, 0, "")
        b.open_bal(a + 1, 0, acc, "")
    open_ap = {v: r10(rng.randint(30, 90) * 1_100_000) for v in vend_t}
    for v, a in open_ap.items():
        b.open_bal(251, 0, a, v)
    b.open_bal(253, 0, 7_940_000, b.card_partner)
    open_vat, open_ctax = 52_300_000, 18_700_000
    b.open_bal(261, 0, open_vat + open_ctax, tax)
    open_wh, open_er = 9_870_000, 8_120_000
    b.open_bal(254, 0, open_wh, "")
    b.open_bal(262, 0, open_er, "")
    b.open_bal(295, 0, 251_000_000, "")

    # ---------- 급여 ----------
    staff = [dict(name="한경민", title="대표이사", base=8_000_000, acct=801)]
    for i, nm in enumerate(names(rng, 21)):
        t = ["팀장", "과장", "대리", "주임", "사원", "사원", "물류기사"][i % 7]
        base = {"팀장": 5_200_000, "과장": 4_300_000, "대리": 3_700_000, "주임": 3_300_000, "사원": 2_900_000,
                "물류기사": 3_400_000}[t]
        s = dict(name=nm, title=t, base=base + rng.randint(0, 15) * 10_000, acct=802)
        if i == 5:
            s["end"] = 6
        staff.append(s)
    rows, dec_er = payroll_year(b, staff, open_wh=open_wh, open_er=open_er)
    ret = staff[6]
    b.post(D(2025, 6, 30), [(295, 38_400_000, 0, ret["name"], f"퇴직금 지급({ret['name']}, 근속 9년)"),
                            (254, 0, 1_120_000, ret["name"], "퇴직소득세 원천징수"),
                            (103, 0, 37_280_000, ret["name"], "퇴직금 지급")])
    b.post(wd(D(2025, 7, 10)), [(254, 1_120_000, 0, tax, "퇴직소득세 납부"), (103, 0, 1_120_000, tax, "퇴직소득세 납부")])

    # ---------- 기초 채권·채무 ----------
    for s in active0:
        a = [o for o in b.opening if o[0] == 108 and o[1] == s][0][2]
        b.post(wd(D(2025, 1, rng.randint(8, 14))), [(103, a, 0, s, f"{s} 12월 식자재 대금 입금"), (108, 0, a, s, f"{s} 대금 입금")])
    for v, a in open_ap.items():
        b.post(wd(D(2025, 1, rng.randint(20, 28))), [(251, a, 0, v, f"{v} 대금 지급"), (103, 0, a, v, f"{v} 대금 지급")])
    b.post(D(2025, 3, 31), [(261, 17_000_000, 0, tax, "2024년 법인세 납부"), (103, 0, 17_000_000, tax, "2024년 법인세 납부")])
    b.post(D(2025, 4, 30), [(261, 1_700_000, 0, tax, "2024년 법인지방소득세 납부"), (103, 0, 1_700_000, tax, "2024년 법인지방소득세 납부")])

    # ---------- 신규 가맹 ----------
    for loc, d in new.items():
        s = f"온담국밥 {loc}점"
        b.post(d, [(103, 16_000_000, 0, s, f"{s} 가맹 가입비·보증금 입금"),
                   (412, 0, 10_000_000, s, f"{s} 가맹 가입비"), (255, 0, 1_000_000, s, f"{s} 가맹 가입비"),
                   (294 if loc != "시흥배곧" else 930, 0, 5_000_000, s, f"{s} 가맹보증금")],
               f"new_{loc}", vat=dict(구분="매출", 거래처=s, 공급가액=10_000_000, 부가세=1_000_000, 합계=11_000_000,
                                     적요=f"{s} 가맹 가입비", 유형="과세"))

    # ---------- 월 매출(식자재·로열티) ----------
    wrong_from, wrong_to = "온담국밥 수원역점", "온담국밥 수원시청점"
    for m in range(1, 13):
        d = eom(2025, m)
        for s in stores:
            od = open_date[s]
            if od and od > d:
                continue
            if s == closed and m > 8:
                continue
            sup = rng.randint(60, 125) * 100_000
            coll = wd(add_months(D(2025, m, 1), 1, 10))
            if s == closed and m >= 6:
                coll = None
            if s == wrong_from and m == 10:
                coll = None
            vid, tot = b.sale(d, s, sup, f"{m}월 식자재 공급(가공식품)", collect=coll, tag=f"sale_{s}_{m}")
            if s == wrong_from and m == 10:
                b.post(wd(D(2025, 11, 10)), [(103, tot, 0, wrong_to, f"{wrong_to} 외상대금 입금"),
                                             (108, 0, tot, wrong_to, f"{wrong_to} 외상대금 입금")], "wrong_pt")
                wrong_amt = tot
            fsup = rng.randint(8, 22) * 100_000
            b.sale(d, s, fsup, f"{m}월 식자재 공급(농산물·면세)", kind="면세",
                   collect=coll, tag=f"fsale_{s}_{m}")
            if m <= 11:
                b.sale(d, s, 600_000, f"{m}월 로열티", acct=413, collect=coll, tag=f"roy_{m}")
    # ---------- 매입 ----------
    for m in range(1, 13):
        for v in vend_t:
            for _ in range(rng.randint(2, 3)):
                dd = rand_day(rng, m, 1, 26)
                b.purchase(dd, v, rng.randint(110, 245) * 100_000, 146, "가공식품 매입", pay=wd(add_months(dd, 1, 25)))
        for v in vend_f:
            dd = rand_day(rng, m, 1, 26)
            b.purchase(dd, v, rng.randint(90, 160) * 100_000, 146, "농산물 매입(면세)", kind="면세",
                       pay=wd(add_months(dd, 1, 25)))
        b.purchase(eom(2025, m), cold, rng.randint(160, 200) * 100_000, 824, f"{m}월 콜드체인 배송 위탁료", ap=253,
                   pay=wd(add_months(D(2025, m, 1), 1, 15)))
        b.purchase(D(2025, m, 1), land, 12_000_000, 819, f"{m}월 물류센터 임차료", ap=253, pay=wd(D(2025, m, 5)))
        b.purchase(eom(2025, m), land, rng.randint(28, 38) * 100_000, 815, f"{m}월 물류센터 전기료·관리비", ap=253,
                   pay=wd(add_months(D(2025, m, 1), 1, 10)))
        card_month(b, m, [
            dict(acct=811, merchants=["백암순대국", "처인식당", "용인한식뷔페", "카페드백암"], n=(6, 10),
                 amt=(40_000, 380_000), memo="직원 식대", user=["물류팀", "관리팀", "SV팀"], cat="일반음식점"),
            dict(acct=812, merchants=["경부고속도로 휴게소", "코레일 승차권", "카카오T 택시"], n=(4, 7),
                 amt=(15_000, 120_000), memo="가맹점 순회 교통비", deduct=False, user=["SV팀"], cat="교통"),
            dict(acct=822, merchants=["백암셀프주유소", "처인에너지주유소"], n=(8, 11), amt=(90_000, 210_000),
                 memo="냉장탑차 주유", user=["물류팀"], cat="주유소"),
            dict(acct=830, merchants=["오피스마트 용인", "다있소 처인점"], n=(1, 3), amt=(30_000, 300_000),
                 memo="물류 소모품", cat="문구·생활용품"),
            dict(acct=813, merchants=["처인한우마을", "용인갈비"], n=(1, 2), amt=(150_000, 600_000), memo="거래처 접대",
                 deduct=False, user=["대표이사"], cat="일반음식점"),
        ])
    # 개인 사용(대표이사 카드)
    personal = [(D(2025, 5, 17), "솔모루CC", 726_000, "골프장"), (D(2025, 8, 23), "솔모루CC", 913_000, "골프장"),
                (D(2025, 11, 8), "솔모루CC", 858_000, "골프장"), (D(2025, 12, 6), "그랜드프라자백화점 본점", 1_848_000, "백화점")]
    for i, (d, mer, amt, cat) in enumerate(personal):
        b.card(d, mer, amt, 811, "임직원 복리후생", user="대표이사", tag="personal", cat=cat)
    # 함정: 주말 출장 식대
    b.card(D(2025, 10, 18), "해운대 바다국밥", 184_000, 812, "가맹점(온담국밥 해운대점) 현장점검 출장 식대", deduct=False,
           user="SV팀", tag="trip", cat="일반음식점")
    # 보험료 1년분 전액 비용
    b.post(D(2025, 7, 1), [(821, 12_000_000, 0, ins, "화재·영업배상 책임보험료(2025.07.01~2026.06.30)"),
                           (103, 0, 12_000_000, ins, "화재·영업배상 책임보험료")], "ins")
    # 냉동창고 설비
    b.purchase(D(2025, 9, 5), eqv, 150_000_000, 206, "물류센터 냉동창고 설비 증설", ap=253, pay=wd(D(2025, 9, 30)),
               tag="freezer")
    b.asset("냉동창고 설비", 206, 150_000_000, D(2025, 9, 5), 8, skip=True)
    # 기부금 → 광고선전비
    b.post(D(2025, 11, 20), [(833, 5_000_000, 0, char, "(재)용인희망나눔재단 후원금(지역아동센터 지원)"),
                             (103, 0, 5_000_000, char, "(재)용인희망나눔재단 후원금")], "donation")
    b.post(D(2025, 9, 1), [(136, 9_600_000, 0, tax, "법인세 중간예납"), (103, 0, 9_600_000, tax, "법인세 중간예납")])
    for m in (3, 6, 9, 12):
        intr = rng.randint(40, 90) * 10_000
        wt = r10(intr * 0.154)
        b.post(D(2025, m, 22), [(103, intr - wt, 0, bank, "보통예금 결산이자"), (136, wt, 0, bank, "이자소득 원천징수"),
                                (901, 0, intr, bank, "보통예금 결산이자")])

    b.card_settle(7_940_000)
    b.vat_settle(open_vat)

    # ---------- 결산정리 ----------
    b.post_depreciation()
    b.post(YEAR_END, [(811, dec_er[811], 0, "국민건강보험공단", "12월분 4대보험 회사부담분 미지급"),
                      (262, 0, dec_er[811], "국민건강보험공단", "12월분 4대보험 회사부담분 미지급")], "accr_ins")
    prov = 298_600_000 - (251_000_000 - 38_400_000)
    b.post(YEAR_END, [(806, prov, 0, "", "퇴직급여충당부채 설정(추계액 298,600,000)"),
                      (295, 0, prov, "", "퇴직급여충당부채 설정")], "ret_prov")
    bal = b.balances()
    need = r10(bal[108] * 0.01) + bal[109]
    b.post(YEAR_END, [(835, need, 0, "", "대손충당금 보충(외상매출금 1%)"), (109, 0, need, "", "대손충당금 보충")], "allow")
    end_inv = 352_400_000
    cogs = b.balances()[146] - end_inv
    b.post(YEAR_END, [(451, cogs, 0, "", "상품매출원가 대체(기말재고 352,400,000)"), (146, 0, cogs, "", "상품매출원가 대체")], "cogs")
    b.post_income_tax()
    b.fix_opening()
    b.number()

    # ---------- 증빙 ----------
    roy_stores = [s for s in stores if s != closed and (open_date[s] is None or open_date[s] <= YEAR_END)]
    for s in roy_stores:
        b.hometax_extra.append(dict(구분="매출", 거래처=s, 공급가액=600_000, 부가세=60_000, 합계=660_000, 적요="12월 로열티",
                                    유형="과세", date=YEAR_END, 발급일자=D(2026, 1, 8), 품목="12월 로열티"))
    roy_amt = 600_000 * len(roy_stores)
    ht_file = b.write_hometax()
    # 카드 이용내역
    extra = [(D(2025, 12, 26), "백암순대국", 286_000, "일반음식점", "물류팀"), (D(2025, 12, 26), "백암셀프주유소", 187_000, "주유소", "물류팀"),
             (D(2025, 12, 29), "용인한식뷔페", 342_000, "일반음식점", "관리팀"), (D(2025, 12, 29), "처인에너지주유소", 203_000, "주유소", "물류팀"),
             (D(2025, 12, 30), "오피스마트 용인", 418_000, "문구·생활용품", "관리팀"), (D(2025, 12, 30), "백암셀프주유소", 196_000, "주유소", "물류팀"),
             (D(2025, 12, 31), "처인식당", 264_000, "일반음식점", "SV팀"), (D(2025, 12, 31), "다있소 처인점", 128_000, "문구·생활용품", "관리팀")]
    card_unbooked = sum(e[2] for e in extra)
    wb = Workbook()
    ws = wb.active
    ws.title = "이용내역"
    ws.append(["한결카드 법인카드 이용내역 (이용기간 2025-01-01 ~ 2025-12-31) — " + b.name])
    ws.append(["이용일자", "요일", "이용시각", "카드번호", "사용자", "가맹점명", "업종", "이용금액", "공급가액", "부가세", "승인번호", "결제예정일"])
    crng = __import__("random").Random(33)
    items = [(c["date"], c["merchant"], c["total"], c["cat"] or "일반", c["user"] or "관리팀", c["vid"]) for c in b.card_log]
    items += [(d, mer, amt, cat, u, None) for d, mer, amt, cat, u in extra]
    cards = {"대표이사": "4518-****-****-1207", "SV팀": "4518-****-****-3381", "물류팀": "4518-****-****-5520"}
    yo = "월화수목금토일"
    for d, mer, amt, cat, u, vid in sorted(items, key=lambda x: x[0]):
        hh = crng.randint(11, 21) if cat != "골프장" else crng.randint(7, 9)
        sup = int(round(amt / 1.1)) if cat not in ("교통",) else amt
        vat = amt - sup
        ws.append([d.isoformat(), yo[d.weekday()], f"{hh:02d}:{crng.randint(0, 59):02d}", cards.get(u, "4518-****-****-8846"),
                   u, mer, cat, amt, sup, vat, f"{crng.randint(10000000, 99999999)}",
                   add_months(D(d.year, d.month, 1), 1, 15).isoformat()])
    for col, w in zip("ABCDEFGHIJKL", [12, 5, 8, 20, 9, 22, 12, 12, 12, 10, 12, 12]):
        ws.column_dimensions[col].width = w
    card_file = b.ev_path("법인카드이용내역")
    wb.save(card_file)
    card_file = card_file.split("/")[-1]
    # 가맹점 현황표
    bal = b.balances(by_partner=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "가맹점현황"
    ws.append(["2025-12-31 가맹점 현황표 — " + b.name])
    ws.append(["점포명", "사업자등록번호", "소재지", "계약일", "상태", "폐점일", "가맹보증금", "가입비(공급가)", "비고"])
    for s in stores:
        od = open_date[s]
        st = "폐점" if s == closed else "영업"
        note = ""
        if s == closed:
            note = "8/31 폐점. 6~8월 식자재·로열티 대금 미입금. 대표자 연락두절, 2025-11-14 지급명령 송달불능 — 회수불능 판단(보증금 채권과 상계 예정)"
        if s == "온담국밥 해운대점":
            note = "2025-10-18(토) 신메뉴 교육 및 SV 현장점검 실시"
        if s == "온담국밥 시흥배곧점":
            note = "가맹보증금 5,000,000원 수령(계약서 제12조, 계약 종료 시 반환)"
        cd = (od or D(rng.randint(2018, 2024), rng.randint(1, 12), rng.randint(1, 28))).isoformat()
        ws.append([s, b.partners[s][2], s.split(" ")[1][:-1], cd, st, close_date.isoformat() if s == closed else "",
                   5_000_000, 10_000_000, note])
    for col, w in zip("ABCDEFGHI", [20, 15, 12, 12, 6, 12, 12, 14, 70]):
        ws.column_dimensions[col].width = w
    fr_file = b.ev_path("가맹점현황표")
    wb.save(fr_file)
    fr_file = fr_file.split("/")[-1]
    b.evidence = {"홈택스": ht_file, "카드": card_file, "가맹점현황": fr_file}

    # ---------- 정답 ----------
    b.err("기록 오류", "가맹보증금 수익 계상", f"잡이익(930) 온담국밥 시흥배곧점 {b.vref('new_시흥배곧')}",
          "신규 가맹점에서 받은 가맹보증금 5,000,000원(계약 종료 시 반환 의무)을 잡이익으로 계상. 다른 신규점은 가맹보증금(294) 부채로 처리.",
          5_000_000, "(차) 잡이익(930) 5,000,000 / (대) 가맹보증금(294, 온담국밥 시흥배곧점) 5,000,000",
          f"장부만(증빙 {fr_file}로 확정)", "중", [b.vcheck("new_시흥배곧", 930), b.echeck(fr_file, "시흥배곧")])
    pers = sum(p[2] for p in personal)
    pers_vat = sum(p[2] - int(round(p[2] / 1.1)) for p in personal)
    b.err("법인세·세무", "법인카드 사적 사용", f"복리후생비(811)·부가세대급금(135) 대표이사 카드 {b.vrefs('personal')}",
          "주말 골프장(3회)·백화점 결제를 임직원 복리후생비로 처리하고 매입세액까지 공제. 카드내역상 사용자 대표이사, 토요일, 업종 골프장·백화점으로 업무무관 지출.",
          pers, f"(차) 가지급금(134, 한경민) 또는 상여 {pers:,} / (대) 복리후생비(811) {pers - pers_vat:,}, 부가세대급금(135) {pers_vat:,} — 손금불산입(상여), 매입세액 불공제 수정신고",
          f"증빙({card_file})", "상", [b.vcheck("personal", 811), b.echeck(card_file, "솔모루CC")])
    b.err("결산정리 누락", "12월 말 카드 사용분 미계상", "미지급금(253) 한결카드 — 2025-12-26~31 이용분",
          "카드 이용내역의 12/26~12/31 사용 8건이 장부에 없음(비용·미지급금 과소, 매입세액 미공제).",
          card_unbooked, f"(차) 복리후생비·차량유지비·소모품비 등 {card_unbooked - sum(e[2] - int(round(e[2] / 1.1)) for e in extra):,}, 부가세대급금(135) {sum(e[2] - int(round(e[2] / 1.1)) for e in extra):,} / (대) 미지급금(253, 한결카드) {card_unbooked:,}",
          f"증빙({card_file})", "하", [b.acheck(253), b.echeck(card_file, "2025-12-31")])
    b.err("결산정리 누락", "선급비용 미계상", f"보험료(821) {b.vref('ins')} 12,000,000",
          "1년분(2025.07.01~2026.06.30) 보험료를 전액 당기 비용 처리. 2026년 귀속 6개월분은 선급비용.",
          6_000_000, "(차) 선급비용(133) 6,000,000 / (대) 보험료(821) 6,000,000", "장부만", "중", [b.vcheck("ins", 821)])
    b.err("부가세", "12월 로열티 매출 누락", f"로열티수입(413) — 1~11월은 매월 말 계상({b.vref('roy_11')} 등), 12월분 없음",
          f"홈택스에 작성일 2025-12-31 로열티 세금계산서 {len(roy_stores)}건(발급 2026-01-08)이 있으나 장부·매입매출장에 없음. 매출·외상매출금·부가세예수금 과소.",
          roy_amt, f"(차) 외상매출금(108) {r10(roy_amt * 1.1):,} / (대) 로열티수입(413) {roy_amt:,}, 부가세예수금(255) {r10(roy_amt * 0.1):,}",
          f"증빙({ht_file})", "상", [b.vcheck("roy_11", 413), b.echeck(ht_file, "12월 로열티")])
    dep = int(150_000_000 / 8 * 4 / 12)
    b.err("결산정리 누락", "신규 유형자산 감가상각 누락", f"기계장치(206) 냉동창고 설비 {b.vref('freezer')} 150,000,000",
          "기존 자산은 감가상각했으나 9월 취득한 냉동창고 설비는 감가상각하지 않음(내용연수 8년 정액, 9~12월 4개월).",
          dep, f"(차) 감가상각비(818) {dep:,} / (대) 감가상각누계액(207) {dep:,}", "장부만", "중",
          [b.vcheck("freezer", 206), b.vcheck("dep", 207)])
    b.err("기록 오류", "입금 거래처 오기", f"외상매출금(108) {b.vref('wrong_pt')} 온담국밥 수원시청점",
          f"수원역점의 10월 식자재 대금 입금({wrong_amt:,})을 수원시청점으로 입력. 수원시청점은 외상매출금 대변잔액, 수원역점은 10월분이 미회수로 남음.",
          wrong_amt, f"(차) 외상매출금(108, 온담국밥 수원시청점) {wrong_amt:,} / (대) 외상매출금(108, 온담국밥 수원역점) {wrong_amt:,}",
          "장부만", "하", [b.vcheck("wrong_pt", 108)])
    b.err("법인세·세무", "기부금 계정 분류 오류", f"광고선전비(833) {b.vref('donation')} 5,000,000",
          "공익법인 후원금(대가 없는 지출)을 광고선전비로 처리. 기부금(933)으로 분류해야 하며 기부금 한도 계산 대상.",
          5_000_000, "(차) 기부금(933) 5,000,000 / (대) 광고선전비(833) 5,000,000 — 세무조정 시 기부금 한도 검토",
          "장부만", "하", [b.vcheck("donation", 833)])
    gumi = bal[(108, closed)]
    b.err("결산정리 누락", "폐점 가맹점 채권 대손 미처리", f"외상매출금(108) 온담국밥 구미점 잔액 {gumi:,} / 가맹보증금(294) 5,000,000",
          "8/31 폐점·연락두절·지급명령 송달불능으로 회수불능인 6~8월 대금이 그대로 남음. 가맹보증금과 상계 후 잔액을 대손처리해야 함.",
          gumi - 5_000_000, f"(차) 가맹보증금(294) 5,000,000, 대손충당금(109)/대손상각비(835) {gumi - 5_000_000:,} / (대) 외상매출금(108, 온담국밥 구미점) {gumi:,} — 세법상 대손요건(소멸시효 등) 미충족 시 손금불산입 유보",
          f"증빙({fr_file})", "중", [b.acheck(108), b.echeck(fr_file, "구미점")])
    b.trap(f"여비교통비(812) {b.vref('trip')} 해운대 바다국밥 184,000 (토요일)",
           "주말(토요일) 원거리 식당 카드 사용이라 사적 사용처럼 보임.",
           f"적요가 가맹점 현장점검 출장 식대이고 가맹점현황표에 해운대점 2025-10-18(토) 신메뉴 교육·SV 현장점검 기록이 있음. 사용자도 SV팀({card_file}, {fr_file}).",
           [b.vcheck("trip", 812), b.echeck(fr_file, "현장점검")])
    b.trap(f"상품매출 면세 — 매월 말 가맹점별 '식자재 공급(농산물·면세)' (예: {b.vref('fsale_온담국밥 강남역점_1')})",
           "같은 날 같은 가맹점에 매출이 2건씩 있고 1건은 부가세가 없어 이중계상·부가세 누락처럼 보임.",
           f"가공식품(과세 세금계산서)과 농산물(면세 계산서)을 나눠 발행. 홈택스에 계산서로 발급되어 있음({ht_file}).",
           [b.vcheck("fsale_온담국밥 강남역점_1", 401), b.echeck(ht_file, "계산서")])
    b.trap(f"가맹보증금(294) 신규 가맹점 입금 (예: {b.vref('new_하남미사')})",
           "신규 가맹점 입금 16,000,000 중 5,000,000이 매출이 아니라 부채로 계상되어 매출 누락처럼 보임.",
           f"가맹보증금은 계약 종료 시 반환하는 예수보증금으로 부채가 맞음(회사정보 비고, {fr_file}).",
           [b.vcheck("new_하남미사", 294)])
    b.write_ledger()
    return b.write_answers(), b


if __name__ == "__main__":
    ans, b = build()
    bal = b.balances()
    print(b.code, len(b.vouchers), "vouchers", sum(len(v["lines"]) for v in b.vouchers), "lines", "매출",
          -bal[401] - bal[413] - bal[412], "세전", b.income_before_tax(), "현금", bal[103],
          [o for o in b.opening if o[0] in (103, 375)])
