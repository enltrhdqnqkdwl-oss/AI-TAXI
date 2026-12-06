# -*- coding: utf-8 -*-
"""B05 (주)온담푸드 - 한식 음식점 2개 매장 + 밀키트 온라인 판매 (증빙 있음)"""
from common import *
import b01

CODE, NAME, SHORT = "B05", "(주)온담푸드", "온담푸드"
SEED = 2025_0505
CARD = "삼성카드"
CEO = "한온담"
STORES = {"본점": 46_000_000, "2호점": 32_000_000}   # 반월 평균 매출(공급대가)
CARDP = {"본점": "신용카드매출(본점)", "2호점": "신용카드매출(2호점)"}
BAEMIN, NAVER = "(주)우아한형제들", "네이버파이낸셜(주)"
COMP_MAP = {"판": ("세금과공과금", "복리후생비", "보험료")}
STAFF = [("H01", CEO, "대표이사", 5_500_000), ("H02", "강태식", "본점 주방", 4_600_000), ("H03", "윤미경", "본점 주방", 3_300_000), ("H04", "서지훈", "본점 주방", 2_900_000),
         ("H05", "임하나", "본점 홀", 3_100_000), ("H06", "조민규", "본점 홀", 2_600_000), ("H07", "백소라", "온라인", 3_000_000), ("H08", "최영수", "2호점 주방", 4_200_000),
         ("H09", "김나래", "2호점 주방", 2_900_000), ("H10", "오준혁", "2호점 홀", 2_800_000), ("H11", "정유리", "2호점 홀", 2_600_000), ("H12", "문채원", "경영지원", 3_000_000)]
SUPP = [("한우명가축산", "면세", 5_000_000, 7), ("가락청과", "면세", 2_200_000, 7), ("노량진수산(주)", "면세", 1_800_000, 14), ("(주)푸드원유통", "과세", 3_500_000, 7), ("대한주류(주)", "과세", 2_400_000, 14)]


def halves():
    for m in range(1, 13):
        yield m, D(m, 1), D(m, 15)
        yield m, D(m, 16), EOM(m)


def build(err):
    B = Book(CODE, NAME, SHORT, err, SEED)
    rng = B.rng
    for p in CARDP.values(): B.P(p, "카드사(매출)")
    B.P(BAEMIN, "배달앱"); B.P(NAVER, "오픈마켓")
    for s, *_ in SUPP: B.P(s, "매입처")
    B.P(CARD, "카드사"); B.P("국민은행", "금융기관"); B.P(CEO, "임원")
    staff = [dict(id=i, name=n, dept=d, grp="판", base=b, years=rng.randint(1, 6)) for i, n, d, b in STAFF]
    dec24 = B.calc_pay(staff)

    # 기초
    card_open = {"본점": 32_400_000, "2호점": 21_600_000}
    bm_open = {"본점": 9_300_000, "2호점": 6_100_000}
    ap_open = {s: int(base * 4.3 * (1.1 if k == "과세" else 1) * (7 / per)) for s, k, base, per in SUPP}
    B.op("현금", dr=3_000_000)
    B.op("보통예금", dr=150_000_000)
    for st, v in card_open.items(): B.op("외상매출금", dr=v, partner=CARDP[st])
    B.op("외상매출금", dr=sum(bm_open.values()), partner=BAEMIN)
    B.op("원재료", dr=18_000_000)
    B.op("시설장치", dr=280_000_000); B.op("감누_시설", cr=90_000_000)
    B.op("비품", dr=120_000_000); B.op("감누_비품", cr=50_000_000)
    B.op("차량운반구", dr=18_000_000); B.op("감누_차량", cr=7_200_000)
    B.op("임차보증금", dr=100_000_000, partner="(주)대청빌딩"); B.op("임차보증금", dr=100_000_000, partner="한성자산관리(주)")
    for s, v in ap_open.items(): B.op("외상매입금", cr=v, partner=s)
    B.op("미지급금", cr=6_870_000, partner=CARD)
    B.op("예수금", cr=sum(r["소득세"] + r["지방소득세"] + r["국민연금"] + r["건강보험"] + r["장기요양"] + r["고용보험"] for r in dec24))
    vat24, tax24 = 21_800_000, 7_400_000
    B.op("미지급세금", cr=vat24 + tax24, partner="세무서"); B.op("미지급세금", cr=tax24 // 10, partner="구청")
    B.op("장기차입금", cr=150_000_000, partner="국민은행")
    B.op("퇴직급여충당부채", cr=45_000_000)
    B.op("자본금", cr=100_000_000)
    s = sum(dr - cr for _, _, dr, cr in B.opening); B.op("이월이익잉여금", cr=s)

    B.add(D(1, 15), [("미지급금", 6_870_000, 0, CARD, "12월분 카드대금"), ("보통예금", 0, 6_870_000, CARD, "12월분 카드대금")])
    B.add(D(1, 24), [("미지급세금", vat24, 0, "세무서", "2024 2기 확정 부가세 납부"), ("보통예금", 0, vat24, "세무서", "2024 2기 확정 부가세 납부")])
    B.add(D(3, 31), [("미지급세금", tax24, 0, "세무서", "2024 법인세 납부"), ("보통예금", 0, tax24, "세무서", "2024 법인세 납부")])
    B.add(D(4, 30), [("미지급세금", tax24 // 10, 0, "구청", "2024 법인지방소득세 납부"), ("보통예금", 0, tax24 // 10, "구청", "2024 법인지방소득세 납부")])
    for st in STORES:
        net = card_open[st] - r10(card_open[st] * 0.014)
        B.add(D(1, 3), [("보통예금", net, 0, CARDP[st], f"12월 후반 카드매출 입금({st})"), ("지급수수료", card_open[st] - net, 0, CARDP[st], "카드 가맹점수수료"), ("외상매출금", 0, card_open[st], CARDP[st], f"12월 후반 카드매출 입금({st})")])
    fee0 = r10(sum(bm_open.values()) * 0.098 / 1.1)
    B.add(D(1, 10), [("보통예금", sum(bm_open.values()) - fee0 - vat_of(fee0), 0, BAEMIN, "배민 12월분 정산금 입금"), ("지급수수료", fee0, 0, BAEMIN, "배민 12월분 이용수수료"), ("부가세대급금", vat_of(fee0), 0, BAEMIN, "배민 12월분 이용수수료"),
                     ("외상매출금", 0, sum(bm_open.values()), BAEMIN, "배민 12월분 정산")], vat=[dict(구분="매입", 거래처=BAEMIN, 공급가액=fee0, 부가세=vat_of(fee0), 유형="과세", 적요="배민 12월분 이용수수료")])
    B.pay_withholding(D(1, 10), "12월", [dec24])
    B.pay_insurance(D(1, 10), "12월", dec24, COMP_MAP, 0.011)

    # ---------------- 매장 매출 (반월) ----------------
    season = [0.88, 0.85, 0.95, 1.0, 1.05, 1.0, 1.02, 1.06, 1.0, 1.02, 1.05, 1.15]
    for m, a, b in halves():
        for st, avg in STORES.items():
            gross = r10(avg * season[m - 1] * rng.uniform(0.9, 1.1))
            card = r10(gross * rng.uniform(0.80, 0.85)); cr_ = r10(gross * rng.uniform(0.08, 0.11)); cash = gross - card - cr_
            cnt = int(card / rng.uniform(38_000, 46_000)); ccnt = int(cr_ / rng.uniform(30_000, 40_000))
            per = f"{a:%m/%d}~{b:%m/%d}"
            B.facts["cardsales"].append(dict(월=m, 사업장=st, 기간=per, 건수=cnt, 금액=card))
            B.facts["cashrcpt"].append(dict(월=m, 사업장=st, 기간=per, 건수=ccnt, 금액=cr_))
            cs = int(round(card / 1.1)); cv = card - cs
            skip = err and (st == "2호점" and m == 8 and a.day == 16)
            tag = "E01" if (st == "2호점" and m == 8 and a.day == 16) else None
            if not skip:
                B.add(b, [("외상매출금", card, 0, CARDP[st], f"{per} {st} 카드매출"), ("매출", 0, cs, CARDP[st], f"{per} {st} 카드매출"), ("부가세예수금", 0, cv, CARDP[st], f"{per} {st} 카드매출")], tag=tag,
                      vat=[dict(구분="매출", 거래처=f"카드매출({st})", 공급가액=cs, 부가세=cv, 유형="카과", 적요=f"{per} {st} 카드매출")])
            if tag:
                B.meta["E01"] = card
            ts = int(round((cr_ + cash) / 1.1)); tv = cr_ + cash - ts
            rs = int(round(cr_ / 1.1))
            B.add(b, [("현금", cr_, 0, None, f"{per} {st} 현금영수증 매출"), ("현금", cash, 0, None, f"{per} {st} 현금매출(미발행)"), ("매출", 0, ts, None, f"{per} {st} 현금매출"), ("부가세예수금", 0, tv, None, f"{per} {st} 현금매출")],
                  vat=[dict(구분="매출", 거래처=f"현금영수증({st})", 공급가액=rs, 부가세=cr_ - rs, 유형="현과", 적요=f"{per} {st} 현금영수증"),
                       dict(구분="매출", 거래처=f"현금매출({st})", 공급가액=ts - rs, 부가세=tv - (cr_ - rs), 유형="건별", 적요=f"{per} {st} 현금매출")])
            dd = adj_wd(b + dt.timedelta(days=1))
            if dd.year == Y:
                B.add(dd, [("보통예금", cr_ + cash, 0, None, f"{per} {st} 현금 입금"), ("현금", 0, cr_ + cash, None, f"{per} {st} 현금 입금")])
            sd = adj_wd(b + dt.timedelta(days=3))
            if sd.year == Y:
                fee = r10(card * 0.014)
                B.add(sd, [("보통예금", card - fee, 0, CARDP[st], f"{per} 카드매출 입금({st})"), ("지급수수료", fee, 0, CARDP[st], "카드 가맹점수수료"), ("외상매출금", 0, card, CARDP[st], f"{per} 카드매출 입금({st})")])

    # ---------------- 배달앱 (T03) ----------------
    for m in range(1, 13):
        for st, base in (("본점", 9_000_000), ("2호점", 6_000_000)):
            g = r10(base * season[m - 1] * rng.uniform(0.9, 1.1))
            s_ = int(round(g / 1.1))
            B.add(EOM(m), [("외상매출금", g, 0, BAEMIN, f"배민 {m}월 주문매출({st})"), ("매출", 0, s_, BAEMIN, f"배민 {m}월 주문매출({st})"), ("부가세예수금", 0, g - s_, BAEMIN, f"배민 {m}월 주문매출({st})")], tag="T03",
                  vat=[dict(구분="매출", 거래처=BAEMIN, 공급가액=s_, 부가세=g - s_, 유형="건별", 적요=f"배민 {m}월 주문매출({st})")])
            fee = r10(g * 0.098 / 1.1); fv = vat_of(fee)
            B.facts["baemin"].append(dict(월=m, 사업장=st, 주문금액=g, 수수료=fee, 수수료부가세=fv, 정산금액=g - fee - fv, 입금일=D(m + 1, 10) if m < 12 else dt.date(2026, 1, 12)))
            if m < 12:
                B.add(adj_wd(D(m + 1, 10)), [("보통예금", g - fee - fv, 0, BAEMIN, f"배민 {m}월분 정산금 입금({st})"), ("지급수수료", fee, 0, BAEMIN, f"배민 {m}월분 중개·결제수수료({st})"), ("부가세대급금", fv, 0, BAEMIN, f"배민 {m}월분 중개·결제수수료({st})"),
                                             ("외상매출금", 0, g, BAEMIN, f"배민 {m}월분 정산({st})")], tag="T03",
                      vat=[dict(구분="매입", 거래처=BAEMIN, 공급가액=fee, 부가세=fv, 유형="과세", 적요=f"배민 {m}월분 수수료({st})")])

    # ---------------- 스마트스토어 (E02) ----------------
    e02_true = e02_book = 0; e02_fee = 0
    for m in range(1, 13):
        g = r10(10_000_000 * rng.uniform(0.75, 1.3) * (1.4 if m in (1, 9) else 1.0))
        s_ = int(round(g / 1.1))
        fee = r10(g * 0.055 / 1.1); fv = vat_of(fee); net = g - fee - fv
        pd = adj_wd(D(m + 1, 5)) if m < 12 else dt.date(2026, 1, 5)
        B.facts["naver"].append(dict(월=m, 결제금액=g, 수수료=fee, 수수료부가세=fv, 정산금액=net, 정산일=pd))
        e02_true += s_; e02_fee += fee
        if not err:
            B.add(EOM(m), [("외상매출금", g, 0, NAVER, f"스마트스토어 {m}월 밀키트 판매"), ("매출", 0, s_, NAVER, f"스마트스토어 {m}월 밀키트 판매"), ("부가세예수금", 0, g - s_, NAVER, f"스마트스토어 {m}월 밀키트 판매")], tag="E02",
                  vat=[dict(구분="매출", 거래처=NAVER, 공급가액=s_, 부가세=g - s_, 유형="건별", 적요=f"스마트스토어 {m}월 판매")])
            if m < 12:
                B.add(pd, [("보통예금", net, 0, NAVER, f"스마트스토어 {m}월분 정산금"), ("지급수수료", fee, 0, NAVER, f"스마트스토어 {m}월분 수수료"), ("부가세대급금", fv, 0, NAVER, f"스마트스토어 {m}월분 수수료"),
                           ("외상매출금", 0, g, NAVER, f"스마트스토어 {m}월분 정산")], tag="E02",
                      vat=[dict(구분="매입", 거래처=NAVER, 공급가액=fee, 부가세=fv, 유형="과세", 적요=f"스마트스토어 {m}월분 수수료")])
        else:
            if m < 12:
                ns = int(round(net / 1.1)); e02_book += ns
                B.add(pd, [("보통예금", net, 0, NAVER, f"스마트스토어 {m}월분 정산금"), ("매출", 0, ns, NAVER, f"스마트스토어 {m}월 밀키트 매출"), ("부가세예수금", 0, net - ns, NAVER, f"스마트스토어 {m}월 밀키트 매출")], tag="E02",
                      vat=[dict(구분="매출", 거래처=NAVER, 공급가액=ns, 부가세=net - ns, 유형="건별", 적요=f"스마트스토어 {m}월 판매")])
    B.meta["E02"] = e02_true - (e02_book if err else B.meta.get("E02_book", 0))
    B.meta["E02_fee"] = e02_fee

    # ---------------- 단체 도시락(세금계산서) / E05 ----------------
    for d, cust, sup in ((D(3, 14), "(주)한솔테크", 2_400_000), (D(6, 20), "성남시청 구내", 1_800_000), (D(9, 26), "(주)가온바이오", 2_700_000)):
        B.P(cust, "매출처")
        B.sale(d, cust, sup, "단체 도시락 납품", "매출")
        B.add(adj_wd(d + dt.timedelta(days=12)), [("보통예금", int(sup * 1.1), 0, cust, "단체 도시락 대금 입금"), ("외상매출금", 0, int(sup * 1.1), cust, "단체 도시락 대금 입금")])
    B.P("(주)한솔테크", "매출처")
    if not err:
        B.sale(D(12, 22), "(주)한솔테크", 3_000_000, "송년회 단체 도시락 납품", "매출", tag="E05")
        B.add(D(12, 26), [("보통예금", 3_300_000, 0, "(주)한솔테크", "단체 도시락 대금 입금"), ("외상매출금", 0, 3_300_000, "(주)한솔테크", "단체 도시락 대금 입금")], tag="E05")
    else:
        B.add(D(12, 26), [("보통예금", 3_300_000, 0, None, "입금자 미확인"), ("가수금", 0, 3_300_000, None, "입금자 미확인(확인 후 정리)")], tag="E05")
    B.meta["E05"] = 3_300_000

    # ---------------- 식자재 매입 ----------------
    pm = defaultdict(lambda: defaultdict(int))
    e03 = [0, 0]
    for s_, kind, base, per in SUPP:
        d = dt.date(Y, 1, 3) if per == 7 else dt.date(Y, 1, 6)
        while d.year == Y:
            amt = r1000(base * rng.uniform(0.75, 1.25))
            if kind == "면세":
                if s_ == "가락청과" and d.month >= 7 and err:
                    sp = int(round(amt / 1.1)); v = amt - sp
                    B.add(d, [("원재료", sp, 0, s_, "채소·과일 매입"), ("부가세대급금", v, 0, s_, "채소·과일 매입"), ("외상매입금", 0, amt, s_, "채소·과일 매입")], tag="E03",
                          vat=[dict(구분="매입", 거래처=s_, 공급가액=sp, 부가세=v, 유형="과세", 적요="채소·과일 매입")])
                    e03[0] += v
                else:
                    memo = {"한우명가축산": "한우·돈육 매입(계산서)", "가락청과": "채소·과일 매입(계산서)", "노량진수산(주)": "수산물 매입(계산서)"}[s_]
                    B.add(d, [("원재료", amt, 0, s_, memo), ("외상매입금", 0, amt, s_, memo)], tag="E03" if (s_ == "가락청과" and d.month >= 7) else None,
                          vat=[dict(구분="매입", 거래처=s_, 공급가액=amt, 부가세=0, 유형="면세", 적요=memo)])
                    if s_ == "가락청과" and d.month >= 7:
                        e03[1] += amt
                pm[d.month][s_] += amt
            else:
                memo = "가공식자재·소스류 매입" if s_ == "(주)푸드원유통" else "주류 매입"
                B.buy(d, s_, "원재료", amt, memo)
                pm[d.month][s_] += amt + vat_of(amt)
            d += dt.timedelta(days=per)
    B.meta["E03"] = e03[0]
    for s_, *_ in SUPP:
        B.add(adj_wd(D(1, 10)), [("외상매입금", ap_open[s_], 0, s_, "12월분 식자재 대금 지급"), ("보통예금", 0, ap_open[s_], s_, "12월분 식자재 대금 지급")])
        for m in range(1, 12):
            B.add(adj_wd(D(m + 1, 10)), [("외상매입금", pm[m][s_], 0, s_, f"{m}월분 식자재 대금 지급"), ("보통예금", 0, pm[m][s_], s_, f"{m}월분 식자재 대금 지급")])

    # ---------------- 임차료(T02), 공과금, 이자 ----------------
    for n in ("(주)대청빌딩", "한성자산관리(주)", "한국전력공사", "(주)삼천리도시가스", "성남시 수도사업소"): B.P(n, "기타")
    for m in range(1, 13):
        B.buy(D(m, 5), "(주)대청빌딩", "임차료", 8_000_000, f"{m}월 본점 임차료", pay="보통예금", tag="T02")
        B.buy(D(m, 5), "한성자산관리(주)", "임차료", 8_000_000, f"{m}월 2호점 임차료", pay="보통예금", tag="T02")
        for st in STORES:
            B.buy(D(m, 18), "(주)삼천리도시가스", "수도광열비", r1000(rng.uniform(1_100_000, 2_100_000)), f"{m}월 도시가스({st})", pay="보통예금")
            B.buy(D(m, 20), "한국전력공사", "전력비", r1000(rng.uniform(1_400_000, 2_600_000)), f"{m}월 전기요금({st})", pay="보통예금")
            w = r10(rng.uniform(280_000, 620_000))
            B.add(D(m, 24), [("수도광열비", w, 0, "성남시 수도사업소", f"{m}월 상하수도({st})"), ("보통예금", 0, w, "성남시 수도사업소", f"{m}월 상하수도({st})")])
        B.add(D(m, 27), [("이자비용", 500_000, 0, "국민은행", "운영자금대출 이자"), ("보통예금", 0, 500_000, "국민은행", "운영자금대출 이자")])
        B.add(D(m, 2), [("현금", 400_000, 0, None, "시재 보충"), ("보통예금", 0, 400_000, None, "시재 보충")])
        for _ in range(3):
            a = r10(rng.uniform(40_000, 140_000))
            B.add(wday(rng, m), [("소모품비", a, 0, None, "매장 소모품(현금)"), ("현금", 0, a, None, "매장 소모품(현금)")])

    # ---------------- 법인카드 ----------------
    tmpl = [("원재료", ["이마트 트레이더스", "코스트코 상봉점", "(주)식자재왕"], 80_000, 900_000, "식자재 긴급구매", True),
            ("소모품비", ["다이소", "(주)한국포장", "쿠팡(주)"], 30_000, 650_000, "포장용기·소모품", True),
            ("소모품비", ["(주)키친아트몰", "남대문주방"], 40_000, 450_000, "주방 소도구", True),
            ("차량유지비", ["GS칼텍스 수진주유소", "SK에너지 모란"], 40_000, 110_000, "배송차량(레이 밴) 주유", True),
            ("광고선전비", ["네이버 플레이스광고", "(주)인스타마케팅"], 150_000, 900_000, "온라인 광고", True),
            ("복리후생비", ["올리브영", "파리바게뜨"], 20_000, 180_000, "직원 간식", True),
            ("수선비", ["(주)한빛냉동", "동네설비"], 80_000, 600_000, "주방설비 소액수리", True),
            ("지급수수료", ["(주)포스뱅크", "(주)케이에스넷"], 30_000, 160_000, "POS·VAN 이용료", True)]
    for m in range(1, 13):
        for _ in range(rng.randint(32, 38)):
            t = rng.choice(tmpl)
            sup = r10(rng.uniform(t[2], t[3]) / 1.1)
            B.cardbuy(wday(rng, m), rng.choice(t[1]), t[0], sup, t[4], CARD)
    # E04: 12월 카드 사용분 장부 누락(3건)
    e04 = [(D(12, 12), "이마트 트레이더스", "원재료", 350_000, "식자재 긴급구매"), (D(12, 19), "(주)한국포장", "소모품비", 140_000, "포장용기·소모품"), (D(12, 29), "남대문주방", "소모품비", 480_000, "주방 소도구")]
    for d, mer, k, sup, memo in e04:
        B.cardbuy(d, mer, k, sup, memo, CARD, tag="E04", post=not err)
    B.meta["E04"] = sum(x[3] + vat_of(x[3]) for x in e04)
    # E08: 대표이사 개인 사용분
    sup8 = 2_600_000
    if err:
        B.cardbuy(D(8, 4), "제주신라호텔", "복리후생비", sup8, "대표이사 가족 하계휴가 숙박", CARD, tag="E08")
    else:
        B.cardbuy(D(8, 4), "제주신라호텔", "복리후생비", sup8, "대표이사 가족 하계휴가 숙박(개인 사용분 가지급금)", CARD, tag="E08",
                  lines_override=[("가지급금", sup8 + vat_of(sup8), 0, CEO, "대표이사 개인 사용분(가족 휴가 숙박)"), ("미지급금", 0, sup8 + vat_of(sup8), CARD, "대표이사 개인 사용분(가족 휴가 숙박)")])
    B.meta["E08"] = sup8 + vat_of(sup8)
    for m in range(1, 12):
        amt = B.card_month_total(m)
        B.add(adj_wd(D(m + 1, 15)), [("미지급금", amt, 0, CARD, f"{m}월분 카드대금"), ("보통예금", 0, amt, CARD, f"{m}월분 카드대금")])

    # E07: 업소용 냉장고 → 소모품비
    B.P("(주)우성주방설비", "매입처")
    B.buy(D(3, 18), "(주)우성주방설비", "소모품비" if err else "비품", 4_500_000, "업소용 냉장고(45박스) 구입", pay="보통예금", tag="E07")
    B.meta["E07"] = 4_500_000

    # ---------------- 급여 ----------------
    for m in range(1, 13):
        rows = B.calc_pay(staff)
        B.post_pay(adj_wd(D(m, 25)), rows, f"{m}월", "급여")
        if m < 12:
            B.pay_withholding(D(m + 1, 10), f"{m}월", [rows])
            B.pay_insurance(D(m + 1, 10), f"{m}월", rows, COMP_MAP, 0.011)
        for st, amt in (("본점", 4_500_000), ("2호점", 3_500_000)):
            a = r10(amt * rng.uniform(0.9, 1.1))
            B.add(adj_wd(EOM(m)), [("잡급", a, 0, None, f"{m}월 아르바이트 급여({st})"), ("보통예금", 0, a, None, f"{m}월 아르바이트 급여({st})")])
    # E06: 연말 상여 원천징수 누락
    bonus = {s["name"]: 500_000 for s in staff if s["name"] != CEO}
    brow = []
    for s in staff:
        if s["name"] == CEO: continue
        it = r10(500_000 * 0.05); lt = r10(it * 0.1)
        brow.append(dict(사번=s["id"], 성명=s["name"], 부서=s["dept"], grp="판", 기본급=0, 상여=500_000, 국민연금=0, 건강보험=0, 장기요양=0, 고용보험=0, 소득세=it, 지방소득세=lt, 공제계=it + lt, 차인지급액=500_000 - it - lt))
    B.payroll.append(dict(귀속="12월 연말상여", 지급일=D(12, 24), rows=brow))
    tb = sum(r["상여"] for r in brow); ti = sum(r["소득세"] for r in brow); tl = sum(r["지방소득세"] for r in brow)
    if err:
        B.add(D(12, 24), [("상여금", tb, 0, None, "연말 특별상여(11명)"), ("보통예금", 0, tb, None, "연말 특별상여(11명)")], tag="E06")
    else:
        B.add(D(12, 24), [("상여금", tb, 0, None, "연말 특별상여(11명)"), ("예수금", 0, ti, None, "연말 상여 소득세"), ("예수금", 0, tl, None, "연말 상여 지방소득세"), ("보통예금", 0, tb - ti - tl, None, "연말 특별상여(11명)")], tag="E06")
    B.meta["E06"] = ti + tl
    B.add(D(8, 29), [("선납세금", 3_700_000, 0, "세무서", "법인세 중간예납"), ("보통예금", 0, 3_700_000, "세무서", "법인세 중간예납")])

    # ---------------- 부가세 (의제매입세액 T01 포함) ----------------
    for qi, (sd, pd, lab) in enumerate([(D(3, 31), D(4, 25), "1기 예정"), (D(6, 30), D(7, 25), "1기 확정"), (D(9, 30), D(10, 27), "2기 예정"), (D(12, 31), None, "2기 확정")]):
        a = qi * 3 + 1
        base = sum(v["공급가액"] for e in B.entries if a <= e["date"].month <= a + 2 for v in e["vat"] if v["구분"] == "매입" and v["유형"] == "면세")
        de = int(base * 6 / 106)
        B.add(sd, [("부가세대급금", de, 0, None, f"{lab} 의제매입세액공제(면세 농축수산물 {base:,}×6/106)"), ("원재료", 0, de, None, f"{lab} 의제매입세액공제")], tag="T01")
        amt = B.vat_paid(lab, B.vat_settle(sd, lab))
        if pd and amt > 0:
            B.add(pd, [("미지급세금", amt, 0, "세무서", f"{lab} 부가세 납부"), ("보통예금", 0, amt, "세무서", f"{lab} 부가세 납부")], tag="auto:vatpay", auto=True)

    # ---------------- 결산 ----------------
    Z = D(12, 31)
    deps = [("시설장치", "감누_시설", 280_000_000, 5, D(1, 1), 90_000_000), ("비품", "감누_비품", 120_000_000, 5, D(1, 1), 50_000_000), ("차량운반구", "감누_차량", 18_000_000, 5, D(1, 1), 7_200_000)]
    if not err:
        deps.append(("비품", "감누_비품", 4_500_000, 5, D(3, 18), 0))
    agg = defaultdict(int)
    for a_, acc, c, life, st, ac in deps:
        agg[acc] += depr_amount(c, life, st, accum=ac)
    B.meta["E09"] = sum(depr_amount(c, life, st, accum=ac) for a_, acc, c, life, st, ac in deps if c != 4_500_000)
    if not err:
        B.add(Z, [("감가상각비", sum(agg.values()), 0, None, "감가상각비 계상")] + [(k, 0, v, None, "감가상각비 계상") for k, v in agg.items()], tag="E09")
    reserve = sum(s["base"] * s["years"] for s in staff if s["name"] != CEO)
    cur = -B.bal("퇴직급여충당부채")
    if reserve > cur:
        B.add(Z, [("퇴직급여", reserve - cur, 0, None, "퇴직급여충당부채 설정"), ("퇴직급여충당부채", 0, reserve - cur, None, "퇴직급여충당부채 설정")], tag="auto:ret", auto=True)
    end_inv = 21_000_000
    cogs = B.bal("원재료") - end_inv
    B.add(Z, [("매출원가", cogs, 0, None, "식자재 매출원가 대체(기말 실사 21,000,000)"), ("원재료", 0, cogs, None, "식자재 매출원가 대체(기말 실사 21,000,000)")], tag="auto:cogs", auto=True)
    B.post_tax(Z)
    B.finalize()
    return B


def answer(B, T):
    E = [
        dict(id="B05-E01", 범주="증빙대조", 유형="카드 매출 누락", 설명="2호점 8/16~8/31 카드매출(홈택스 신용카드 매출자료에 있음) 전표가 장부에 없음. 카드사 입금은 정상 기록되어 신용카드매출(2호점) 외상매출금 기말잔액이 12월 후반 미입금 카드매출보다 그만큼 적음(장부만으로는 원인 특정 어려움). 매출·매출세액 과소.",
             위치=dict(전표=[], 계정=["매출", "부가세예수금", "외상매출금"]), 금액=B.meta["E01"], 자료="증빙", 중요도="상"),
        dict(id="B05-E02", 범주="증빙대조", 유형="오픈마켓 정산 수수료 미계상(순액 매출)", 설명="스마트스토어 매출을 정산 입금액(수수료 차감 후) 기준으로 매출 처리하고 판매수수료를 계상하지 않음. 12월 판매분(1월 정산)은 아예 누락. 금액은 매출(공급가액) 과소액.",
             위치=dict(전표=B.refs("E02"), 계정=["매출", "지급수수료", "부가세예수금", "부가세대급금", "외상매출금"]), 금액=B.meta["E02"], 자료="증빙", 중요도="중"),
        dict(id="B05-E03", 범주="부가세", 유형="면세 매입 공제", 설명="가락청과(면세 채소·과일, 전자계산서) 7~12월 매입을 공급대가의 1/11을 부가세대급금으로 떼어 과세 매입처럼 공제. 상반기는 면세로 정상 처리. 의제매입세액(6/106) 대상에서도 빠짐.",
             위치=dict(전표=B.refs("E03"), 계정=["부가세대급금", "원재료"]), 금액=B.meta["E03"], 자료="장부만", 중요도="중"),
        dict(id="B05-E04", 범주="증빙대조", 유형="카드 사용분 장부 누락", 설명="12월 법인카드 사용 3건(12/12 이마트 트레이더스, 12/19 (주)한국포장, 12/29 남대문주방)이 카드 이용내역에는 있으나 장부에 없음. 원재료·소모품비·미지급금 과소.",
             위치=dict(전표=[], 계정=["미지급금", "소모품비", "원재료", "부가세대급금"]), 금액=B.meta["E04"], 자료="증빙", 중요도="하"),
        dict(id="B05-E05", 범주="결산정리", 유형="가수금 기말 잔액 방치", 설명="12/26 입금자 미확인 3,300,000을 가수금으로 처리한 채 결산. 실제는 (주)한솔테크 송년회 단체 도시락 대금(12/22 전자세금계산서 발행)으로 매출·매출세액 누락.",
             위치=dict(전표=B.refs("E05"), 계정=["가수금", "매출", "부가세예수금"]), 금액=B.meta["E05"], 자료="장부만", 중요도="중"),
        dict(id="B05-E06", 범주="원천세·인건비", 유형="상여금 원천징수 누락", 설명="12/24 직원 11명 연말 특별상여 5,500,000을 전액 지급하고 소득세·지방소득세 예수금이 없음(매월 급여는 원천징수함).",
             위치=dict(전표=B.refs("E06"), 계정=["상여금", "예수금"]), 금액=B.meta["E06"], 자료="장부만", 중요도="하"),
        dict(id="B05-E07", 범주="기록", 유형="비품을 소모품비로(자본적 지출 비용처리)", 설명="3/18 업소용 냉장고 4,500,000을 소모품비로 처리. 내용연수 1년 이상 유형자산이므로 비품으로 계상하고 감가상각해야 함.",
             위치=dict(전표=B.refs("E07"), 계정=["소모품비", "비품"]), 금액=B.meta["E07"], 자료="장부만", 중요도="중"),
        dict(id="B05-E08", 범주="법인세·세무", 유형="대표이사 개인 경비 법인 비용 처리", 설명="8/4 법인카드로 결제한 대표이사 가족 휴가 숙박비 2,860,000을 복리후생비로 처리하고 부가세까지 공제. 업무무관 비용(손금불산입·상여 처분 또는 가지급금)이며 매입세액 불공제.",
             위치=dict(전표=B.refs("E08"), 계정=["복리후생비", "부가세대급금", "가지급금"]), 금액=B.meta["E08"], 자료="장부만", 중요도="중"),
        dict(id="B05-E09", 범주="결산정리", 유형="감가상각비 전액 미계상", 설명="시설장치(인테리어)·비품(주방설비)·차량운반구의 당기 감가상각을 전혀 계상하지 않음.",
             위치=dict(전표=[], 계정=["감가상각비", "감가상각누계액"]), 금액=B.meta["E09"], 자료="장부만", 중요도="상"),
    ]
    TR = [
        dict(id="B05-T01", 설명="분기 말 '의제매입세액공제'로 원재료를 줄이고 부가세대급금을 늘림(면세 매입인데 매입세액 발생)", 위치=dict(전표=B.refs("T01"), 계정=["부가세대급금", "원재료"]), 왜정상="음식점업 법인의 면세 농·축·수산물 매입액에 대한 의제매입세액공제(6/106)로 정상 처리."),
        dict(id="B05-T02", 설명="매월 5일 같은 금액(8,800,000) 임차료 2건", 위치=dict(전표=B.refs("T02"), 계정=["임차료"]), 왜정상="본점((주)대청빌딩)과 2호점(한성자산관리(주)) 임대인이 다른 각각의 월세로 중복 아님."),
        dict(id="B05-T03", 설명="배달앱 매출을 주문금액(총액)으로 인식하고 정산 시 중개·결제수수료와 부가세대급금을 따로 계상", 위치=dict(전표=B.refs("T03"), 계정=["매출", "지급수수료", "외상매출금"]), 왜정상="총액 매출 + 수수료 비용 처리가 맞고, 12월분은 1월 정산이라 기말 외상매출금이 남는 것이 정상."),
    ]
    return E, TR


def checks(B, T):
    C = []
    C.append(("E01", not B.tagged("E01") and len(T.tagged("E01")) == 1 and T.bal("외상매출금", "신용카드매출(2호점)") - B.bal("외상매출금", "신용카드매출(2호점)") == B.meta["E01"]))
    C.append(("E02", B.sum_side("지급수수료", "dr", lambda e, p, m: p == NAVER) == 0 and B.bal("외상매출금", NAVER) == 0 and B.meta["E02"] > 0))
    C.append(("E03", all(any(l[0] == "부가세대급금" for l in e["lines"]) for e in B.tagged("E03")) and not any(l[0] == "부가세대급금" for e in T.tagged("E03") for l in e["lines"])))
    C.append(("E04", len(B.tagged("E04")) == 0 and len(T.tagged("E04")) == 3 and B.bal("미지급금", CARD) - T.bal("미지급금", CARD) == B.meta["E04"]))
    C.append(("E05", B.bal("가수금") == -3_300_000 and T.bal("가수금") == 0))
    C.append(("E06", not any(l[0] == "예수금" for e in B.tagged("E06") for l in e["lines"])))
    C.append(("E07", B.tagged("E07")[0]["lines"][0][0] == "소모품비"))
    C.append(("E08", B.tagged("E08")[0]["lines"][0][0] == "복리후생비" and B.bal("가지급금") == 0))
    C.append(("E09", B.sum_side("감가상각비") == 0 and T.sum_side("감가상각비") > 0))
    C.append(("T01", len(B.tagged("T01")) == 4))
    t2 = B.tagged("T02"); C.append(("T02", len(t2) == 24 and len(set(e["lines"][0][3] for e in t2)) == 2))
    C.append(("T03", B.sum_side("지급수수료", "dr", lambda e, p, m: p == BAEMIN) > 0))
    return C


def info(B):
    return {"회사명": NAME, "업종": "숙박 및 음식점업(한식 음식점 2개 매장) + 밀키트 온라인 판매", "사업자등록번호": bizno(NAME), "대표이사": CEO, "직원수": 12,
            "회계연도": "2025-01-01 ~ 2025-12-31", "결산일": "2025-12-31", "퇴직연금 유형": "없음", "결산 단계": "결산 후",
            "사업장": ["본점(성남시 분당구)", "2호점(성남시 수정구)"], "판매채널": ["매장(카드·현금영수증·현금)", "배달의민족", "네이버 스마트스토어"], "주거래은행": "국민은행", "법인카드": CARD}


def evidence(T, folder):
    op, rows = bank_rows(T)
    write_simple_xlsx(os.path.join(folder, "국민은행_거래내역_2025.xlsx"), [("거래내역", [["KB국민은행 거래내역"], [f"계좌: 912301-01-234567  예금주: {NAME}"], ["조회기간: 2025.01.01 ~ 2025.12.31", None, f"이월잔액: {op}"]],
                      ["거래일", "적요", "보낸분/받는분", "출금", "입금", "잔액"], rows)])
    write_simple_xlsx(os.path.join(folder, "삼성카드_법인카드이용내역_2025.xlsx"), [("이용내역", [["삼성카드 법인카드 이용내역"], [f"{NAME}  카드 5310-****-****-1234"]],
                      ["이용일", "가맹점명", "이용금액", "공급가액", "부가세", "카드번호"], [(c["이용일"], c["가맹점명"], c["이용금액"], c["공급가액"], c["부가세"], c["카드번호"]) for c in sorted(T.card, key=lambda c: c["이용일"])])])
    agg = defaultdict(lambda: [0, 0])
    for f in T.facts["cardsales"]:
        a = agg[(f["월"], f["사업장"])]; a[0] += f["건수"]; a[1] += f["금액"]
    write_simple_xlsx(os.path.join(folder, "홈택스_신용카드매출자료조회_2025.xlsx"), [("신용카드매출", [["신용카드 매출자료 조회"], [f"{NAME} {bizno(NAME)} (사업자단위과세, 종사업장별)"]],
                      ["승인연월", "종사업장", "건수", "매출액합계", "신용카드", "구매전용카드", "봉사료"], [(f"2025-{m:02d}", st, a[0], a[1], a[1], 0, 0) for (m, st), a in sorted(agg.items())])])
    agg = defaultdict(lambda: [0, 0])
    for f in T.facts["cashrcpt"]:
        a = agg[(f["월"], f["사업장"])]; a[0] += f["건수"]; a[1] += f["금액"]
    write_simple_xlsx(os.path.join(folder, "홈택스_현금영수증매출내역_2025.xlsx"), [("현금영수증매출", [["현금영수증 매출내역 조회(월별 집계)"], [f"{NAME}"]],
                      ["거래연월", "종사업장", "건수", "공급가액", "부가세", "합계"], [(f"2025-{m:02d}", st, a[0], int(round(a[1] / 1.1)), a[1] - int(round(a[1] / 1.1)), a[1]) for (m, st), a in sorted(agg.items())])])
    write_simple_xlsx(os.path.join(folder, "배달의민족_정산내역_2025.xlsx"), [("정산내역", [["배달의민족 사장님광장 정산내역"], [f"{NAME}"]],
                      ["주문월", "가게", "주문금액", "중개·결제수수료", "수수료부가세", "정산금액", "입금일"], [(f"2025-{f['월']:02d}", f"온담 {f['사업장']}", f["주문금액"], f["수수료"], f["수수료부가세"], f["정산금액"], f["입금일"]) for f in T.facts["baemin"]])])
    write_simple_xlsx(os.path.join(folder, "네이버스마트스토어_정산내역_2025.xlsx"), [("정산내역", [["네이버 스마트스토어센터 정산내역(월별)"], ["스토어: 온담밀키트"]],
                      ["판매월", "결제금액", "수수료(공급가액)", "수수료부가세", "정산금액", "정산예정일"], [(f"2025-{f['월']:02d}", f["결제금액"], f["수수료"], f["수수료부가세"], f["정산금액"], f["정산일"]) for f in T.facts["naver"]])])
    cols = ["작성일자", "승인번호", "구분", "거래처 사업자번호", "상호", "공급가액", "세액", "합계금액", "품목"]
    write_simple_xlsx(os.path.join(folder, "홈택스_전자세금계산서_매출목록_2025.xlsx"), [("매출", [["전자(세금)계산서 목록조회(매출)"], [f"{NAME} {bizno(NAME)}"]], cols, hometax_invoices(T, "매출"))])
    write_simple_xlsx(os.path.join(folder, "홈택스_전자세금계산서_매입목록_2025.xlsx"), [("매입", [["전자(세금)계산서 목록조회(매입) - 전자계산서 포함"], [f"{NAME} {bizno(NAME)}"]], cols, hometax_invoices(T, "매입"))])
    b01.write_filings(T, folder)
    b01.write_payroll(T, folder)
