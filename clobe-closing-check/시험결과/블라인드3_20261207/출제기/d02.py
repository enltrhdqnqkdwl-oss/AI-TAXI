# -*- coding: utf-8 -*-
"""D02 (주)미르트레이딩 - 의류·잡화 도매(수입, 외화거래)"""
import os
import random

from engine import *
from common import names, rdays, approval, bank_rows

BANK = '하나은행'
FX = '하나은행(외화)'
CARD = '하나카드'
OFFICE = '강남세무서'
GU = '강남구청'
BASE = {1: 1455, 2: 1446, 3: 1462, 4: 1441, 5: 1398, 6: 1372, 7: 1381, 8: 1392, 9: 1396, 10: 1421, 11: 1452, 12: 1460}
YE_RATE = 1468.30
OPEN_RATE = 1472.50


def build():
    acc = COMMON + [(106, '외화예금', '자산'), (146, '상품', '자산'), (401, '상품매출', '수익'), (451, '상품매출원가', '비용'),
                    (907, '외환차익', '수익'), (910, '외화환산이익', '수익'), (952, '외환차손', '비용'), (955, '외화환산손실', '비용')]
    b = Book('D02', '(주)미르트레이딩', '미르트레이딩', acc, seed=2202, bizno_col=True)
    rng = b.rng
    for n, k in ((BANK, '금융기관'), (FX, '금융기관'), (CARD, '카드사'), (OFFICE, '관공서'), (GU, '관공서'), ('부산세관', '관공서'),
                 ('국민연금공단', '관공서'), ('국민건강보험공단', '관공서'), ('근로복지공단', '관공서')):
        b.P(n, k)
    E, T = [], []

    def rate(d):
        return round(BASE[d.month] + rng.uniform(-7, 7), 1)

    # ---------------- 매출 ----------------
    custs = [('(주)스타일온', 6, (12e6, 25e6), 25), ('(주)스타일원', 1, (2.5e6, 3.5e6), 25), ('데일리룩(주)', 5, (8e6, 18e6), 20),
             ('(주)모아리테일', 5, (7e6, 15e6), 28), ('(주)패션몰코리아', 4, (10e6, 22e6), 30), ('한강패션', 3, (3e6, 7e6), 15)]
    items = ['여성 니트', '남성 셔츠', '린넨 원피스', '데님 팬츠', '캔버스 백', '가죽 벨트', '스카프', '경량 패딩', '울 코트', '캡 모자']
    for c, n, (lo, hi), day in custs:
        b.P(c, '매출처')
        amt = r1000(n * (lo + hi) / 2 * 1.1 * rng.uniform(0.9, 1.1))
        b.ar.add(c, 0, amt)
        b.open(108, c, amt)
    b.P('(주)글로벌수출', '매출처')
    b.ar.add('(주)글로벌수출', 0, 21_600_000)
    b.open(108, '(주)글로벌수출', 21_600_000)
    for m in range(1, 13):
        sf = {10: 1.15, 11: 1.25, 12: 1.2, 3: 1.1, 7: 0.85, 8: 0.85}.get(m, 1.0)
        for c, n, (lo, hi), day in custs:
            for d in rdays(rng, m, n):
                sup = r1000(rng.uniform(lo, hi) * sf)
                if m == 6 and c == '데일리룩(주)':
                    pass
                b.sale(d, c, sup, f"상품매출 - {rng.choice(items)} 외", 401)
        b.sale(bday(m, 20), '(주)글로벌수출', r1000(rng.uniform(15e6, 30e6)), "상품매출(구매확인서) - 수출용 의류", 401,
               vtype='영세', tag=f"d2_zero_{m}")
    # 오류 E06: 금액 오타
    b.sale(D(Y, 6, 17), '데일리룩(주)', 24_350_000, "상품매출 - 린넨 원피스 외", 401, tag='d2_e6',
           meta={'ht_supply': 23_450_000})
    E.append({"id": "D02-E06", "범주": "증빙 대사", "유형": "매출 공급가액 입력 오타",
              "위치": "전표 {d2_e6}", "설명": "6/17 데일리룩(주) 매출 세금계산서의 공급가액 23,450,000원(세액 2,345,000원)을 24,350,000원(세액 2,435,000원)으로 잘못 입력(자리 바뀜). 홈택스 매출 전자세금계산서 목록과 다르며, 7월 입금액이 장부 채권보다 990,000원 적어 데일리룩 외상매출금에 990,000원이 남음.",
              "금액": 990_000, "바른 처리": "(차) 상품매출 900,000, 부가세예수금 90,000 / (대) 외상매출금(데일리룩(주)) 990,000",
              "발견에 필요한 자료": "증빙 필요", "실무 중요도": "중"})
    # 함정 T03: 같은 날 같은 금액 매출 2건
    for k in (1, 2):
        b.sale(D(Y, 6, 27), '(주)스타일온', 18_600_000, "상품매출 - 린넨 셔츠", 401, tag=f"d2_t3_{k}",
               meta={'ht_item': f"린넨 셔츠(여름 기획 {k}차 납품)"})
    T.append({"id": "D02-T03", "위치": "전표 {d2_t3_1}, {d2_t3_2}",
              "겉모습": "같은 날 같은 거래처((주)스타일온)·같은 금액(공급가 18,600,000원)·같은 적요의 매출이 두 번 입력되어 중복처럼 보임",
              "정상인 이유": "홈택스 매출 전자세금계산서 목록에 승인번호가 다른 2건(여름 기획 1차·2차 납품)이 있고, 7월 스타일온 입금액에 두 건이 모두 포함되어 회수됨."})

    # 회수
    for m in range(1, 13):
        for c, n, (lo, hi), day in custs + [('(주)글로벌수출', 1, (0, 0), 28)]:
            amt = b.ar.take(c, m - 1)
            if not amt:
                continue
            d = bday(m, day)
            memo = f"{c} 외상대금 입금"
            if c == '데일리룩(주)' and m == 7:
                amt -= 990_000
            if c == '(주)모아리테일' and m == 7:
                amt += 3_850_000
                memo = f"{c} 외상대금 입금(과입금 3,850,000 포함)"
            if c == '(주)스타일온' and m == 11:
                b.add(d, [(103, amt, 0, BANK, memo), (108, 0, amt, '(주)스타일원', "10월분 외상대금 회수")], tag='d2_e5',
                      meta={'bank_desc': '(주)스타일온'})
                E.append({"id": "D02-E05", "범주": "기록 오류", "유형": "입금 거래처 오기",
                          "위치": "전표 {d2_e5}", "설명": f"11월 (주)스타일온의 10월분 외상대금 입금 {amt:,}원을 이름이 비슷한 (주)스타일원의 외상매출금에서 차감함. 그 결과 스타일원 채권은 큰 음수(대변) 잔액, 스타일온은 10월분 채권이 회수되지 않은 것처럼 남음. 통장 기재내용은 '(주)스타일온'.",
                          "금액": amt, "바른 처리": f"(차) 외상매출금((주)스타일원) {amt:,} / (대) 외상매출금((주)스타일온) {amt:,}",
                          "발견에 필요한 자료": "장부만", "실무 중요도": "중"})
                continue
            if c == '(주)패션몰코리아' and m == 12:
                b.d2_e9 = (D(Y, 12, 30), amt)
                E.append({"id": "D02-E09", "범주": "증빙 대사", "유형": "통장 입금 장부 누락",
                          "위치": "계정 103 보통예금 / 거래처 (주)패션몰코리아 (12/30 입금)", "설명": f"하나은행 통장에 12/30 (주)패션몰코리아 입금 {amt:,}원(11월분 외상대금)이 있으나 장부에 입력되지 않음. 보통예금 과소, 패션몰코리아 외상매출금(11월분) 과대.",
                          "금액": amt, "바른 처리": f"(차) 보통예금 {amt:,} / (대) 외상매출금((주)패션몰코리아) {amt:,} (12/30)",
                          "발견에 필요한 자료": "증빙 필요", "실무 중요도": "중"})
                continue
            b.add(d, [(103, amt, 0, BANK, memo), (108, 0, amt, c, f"{m - 1 if m > 1 else 12}월분 외상대금 회수")],
                  tag=f"d2_col_{c}_{m}")
    # 오류 E04: 과입금 환불 차대 반대
    b.add(D(Y, 8, 22), [(103, 3_850_000, 0, BANK, "(주)모아리테일 과입금 환불"),
                        (108, 0, 3_850_000, '(주)모아리테일', "7월 과입금분 환불")], tag='d2_e4')
    E.append({"id": "D02-E04", "범주": "기록 오류", "유형": "차변·대변 반대 입력(환불)",
              "위치": "전표 {d2_e4}", "설명": "7월에 과입금된 3,850,000원(전표 {d2_col_(주)모아리테일_7} 적요)을 8/22 고객에게 돌려준 출금 거래를 입금처럼 (차)보통예금/(대)외상매출금으로 입력함. 통장에는 출금으로 찍혀 있음. 보통예금이 7,700,000원 과대, 모아리테일 외상매출금이 7,700,000원 과소(대변 잔액).",
              "금액": 7_700_000, "바른 처리": "(차) 외상매출금((주)모아리테일) 7,700,000 / (대) 보통예금 7,700,000 (원 전표를 (차)외상매출금 3,850,000/(대)보통예금 3,850,000으로 정정)",
              "발견에 필요한 자료": "장부만", "실무 중요도": "중"})
    T.insert(0, {"id": "D02-T01", "위치": "거래처 (주)글로벌수출 / 매월 20일경 매출 전표, 매입매출장 유형 '영세'",
                 "겉모습": "매출인데 부가세예수금이 없음(세액 0원)",
                 "정상인 이유": "구매확인서에 따라 수출업체에 공급하는 재화로 영세율(0%) 세금계산서 대상이다. 매입매출장 유형이 '영세'이고 홈택스 매출 목록에도 영세율 세금계산서로 발급되어 있다."})

    # ---------------- 수입 매입(USD) ----------------
    vends = [('GUANGZHOU XINYA GARMENT CO., LTD.', (32_000, 62_000)), ('NINGBO HAIRUN TEXTILE CO., LTD.', (25_000, 55_000)),
             ('SAIGON APPAREL JSC', (28_000, 58_000))]
    for vn, _ in vends:
        b.P(vn, '매입처')
    b.P('한길관세법인', '매입처')
    fxap = []  # dict(v, usd, krw, due, open)
    for vn, usd in (('GUANGZHOU XINYA GARMENT CO., LTD.', 58_400.00), ('NINGBO HAIRUN TEXTILE CO., LTD.', 41_200.00)):
        krw = int(round(usd * OPEN_RATE))
        b.open(251, vn, krw)
        fxap.append(dict(v=vn, usd=usd, krw=krw, due=bday(1, 20 if 'GUANG' in vn else 27), bl='2024 12월 선적분'))
    blno = 0
    for m in range(1, 13):
        for vn, (lo, hi) in vends:
            for k in range(1 if rng.random() < 0.6 else 2):
                d = bday(m, rng.randint(3, 26))
                usd = round(rng.uniform(lo, hi) / 10) * 10 + rng.choice([0, 0.5, 0.25])
                rt = rate(d)
                krw = int(round(usd * rt))
                blno += 1
                bl = f"{'GZ' if 'GUANG' in vn else ('NB' if 'NING' in vn else 'SG')}25{blno:04d}"
                b.add(d, [(146, krw, 0, vn, f"수입상품 입고 USD {usd:,.2f} @{rt:,.1f} (B/L {bl})"),
                          (251, 0, krw, vn, f"수입상품 외상매입 USD {usd:,.2f} @{rt:,.1f} (B/L {bl})")], tag=f"d2_imp_{blno}")
                duty = r10(krw * 0.13)
                vat = r10((krw + duty) * 0.1)
                cd = d + dt.timedelta(days=3)
                while cd.weekday() >= 5:
                    cd += dt.timedelta(1)
                if cd.year > Y:
                    cd = D(Y, 12, 31)
                memo = f"수입통관 관세·부가세 (B/L {bl})"
                b.add(cd, [(146, duty, 0, '부산세관', f"관세 (B/L {bl})"), (135, vat, 0, '부산세관', memo),
                           (103, 0, duty + vat, BANK, memo)], vat=('매입', '부산세관', krw + duty, vat, memo, '수입'))
                b.purchase(cd, '한길관세법인', 150_000, 831, f"통관수수료 (B/L {bl})", ap=103, bank=BANK)
                due = d + dt.timedelta(days=45)
                fxap.append(dict(v=vn, usd=usd, krw=krw, due=due, bl=bl))
    # 송금
    for it in fxap:
        d = it['due']
        while d.weekday() >= 5:
            d += dt.timedelta(1)
        if d.year > Y:
            continue
        rt = rate(d)
        k = int(round(it['usd'] * rt))
        b.add(d, [(106, k, 0, FX, f"외화 환전 USD {it['usd']:,.2f} @{rt:,.1f}"), (103, 0, k, BANK, "외화예금 환전")],
              meta={'usd': it['usd'], 'rate': rt, 'fxdesc': '원화→외화 환전'})
        diff = k - it['krw']
        lines = [(251, it['krw'], 0, it['v'], f"수입대금 T/T 송금 USD {it['usd']:,.2f} (B/L {it['bl']})")]
        if diff > 0:
            lines.append((952, diff, 0, it['v'], "외환차손"))
        elif diff < 0:
            lines.append((907, 0, -diff, it['v'], "외환차익"))
        lines.append((106, 0, k, FX, f"T/T 송금 USD {it['usd']:,.2f} @{rt:,.1f}"))
        b.add(d, lines, meta={'usd': -it['usd'], 'rate': rt, 'fxdesc': f"해외송금 {it['v']}"})
        it['paid'] = True
    open_fx = [it for it in fxap if not it.get('paid')]
    fx_usd = sum(it['usd'] for it in open_fx)
    fx_krw = sum(it['krw'] for it in open_fx)
    fx_loss = int(round(fx_usd * YE_RATE)) - fx_krw
    E.insert(0, {"id": "D02-E01", "범주": "결산정리 누락", "유형": "외화 외상매입금 기말환산 누락",
                 "위치": "계정 251 외상매입금 / 해외 거래처 3곳(미지급 수입대금)",
                 "설명": f"기말 미지급 수입대금 USD {fx_usd:,.2f}(장부 {fx_krw:,}원, 입고일 환율로 기록)을 기말 기준환율 1,468.30원으로 환산하지 않음. 외화예금은 같은 환율로 환산했음(12/31 외화환산손실 전표). 환산하면 {fx_usd * YE_RATE:,.0f}원으로 외화환산손실 {fx_loss:,}원 누락.",
                 "금액": fx_loss, "바른 처리": f"(차) 외화환산손실 {fx_loss:,} / (대) 외상매입금(거래처별) {fx_loss:,}",
                 "발견에 필요한 자료": "장부만", "실무 중요도": "상"})

    # ---------------- 경비 ----------------
    for n, k in (('(주)논현타워', '매입처'), ('(주)경기물류센터', '매입처'), ('(주)한빛택배', '매입처'), ('정담세무회계', '매입처'),
                 ('(주)케이티', '매입처'), ('(주)온마켓애드', '매입처'), ('제일모터스(주)', '매입처'), ('한빛화재해상보험(주)', '기타')):
        b.P(n, k)
    b.open(133, '(주)경기물류센터', 16_000_000)
    b.add(bday(1, 2), [(819, 16_000_000, 0, '(주)경기물류센터', "전기 선급임차료(물류창고 2025.1~4월분) 대체"),
                       (133, 0, 16_000_000, '(주)경기물류센터', "전기 선급임차료 대체")], tag='d2_prerev')
    b.purchase(D(Y, 5, 1), '(주)경기물류센터', 24_000_000, 819, "물류창고 임차료 6개월분(2025.05~2025.10) 선지급", ap=103, bank=BANK)
    b.purchase(bday(11, 3), '(주)경기물류센터', 24_000_000, 819, "물류창고 임차료 6개월분(2025.11~2026.04) 선지급", ap=103, bank=BANK,
               tag='d2_e3')
    E.append({"id": "D02-E03", "범주": "결산정리 누락", "유형": "선급비용(임차료) 미계상",
              "위치": "전표 {d2_e3}", "설명": "11월에 선지급한 물류창고 임차료 6개월분(2025.11~2026.04) 24,000,000원을 전액 당기 지급임차료로 처리함. 2026년 1~4월분 16,000,000원은 선급비용. 전기에는 같은 구조의 미경과분 16,000,000원을 선급비용으로 잡고 1/2에 대체했음.",
              "금액": 16_000_000, "바른 처리": "(차) 선급비용((주)경기물류센터) 16,000,000 / (대) 지급임차료 16,000,000",
              "발견에 필요한 자료": "장부만", "실무 중요도": "중"})
    for m in range(1, 13):
        b.purchase(bday(m, 1), '(주)논현타워', 3_000_000, 819, f"{m}월 사무실 임차료", ap=103, bank=BANK)
        b.purchase(bday(m, 1), '(주)논현타워', 420_000, 815, f"{m}월 사무실 관리비(전기·수도)", ap=103, bank=BANK)
        b.purchase(eom(m) if eom(m).weekday() < 5 else bday(m, 28), '(주)한빛택배', r1000(rng.uniform(3.2e6, 5.4e6)), 824,
                   f"{m}월 택배·배송비", ap=253)
        b.purchase(bday(m, 5), '정담세무회계', 400_000, 831, f"{m}월 기장수수료", ap=103, bank=BANK)
        b.purchase(bday(m, 21), '(주)케이티', 180_000, 814, f"{m}월 인터넷·전화요금", ap=103, bank=BANK)
        b.purchase(bday(m, 12), '(주)온마켓애드', r1000(rng.uniform(1.8e6, 4.2e6)), 833, f"{m}월 온라인 광고비", ap=103, bank=BANK)
    b.open(253, '(주)한빛택배', 4_620_000)
    b.ap.add('(주)한빛택배', 0, 4_620_000)
    for m in range(1, 13):
        amt = b.ap.take('(주)한빛택배', m - 1)
        b.add(bday(m, 10), [(253, amt, 0, '(주)한빛택배', f"{m - 1 if m > 1 else 12}월 배송비 지급"), (103, 0, amt, BANK, "(주)한빛택배")])

    # 업무용승용차
    b.purchase(D(Y, 2, 10), '제일모터스(주)', 116_363_636, 208, "업무용승용차 제네시스 G90(123가4567) 구입 - 대표이사 사용",
               vtype='불공', vat=11_636_364, ap=253, tag='d2_car')
    b.add(D(Y, 2, 28), [(253, 128_000_000, 0, '제일모터스(주)', "승용차 대금"), (103, 0, 128_000_000, BANK, "제일모터스(주)")])
    b.ap.items['제일모터스(주)'] = []
    b.bank_out(D(Y, 2, 12), BANK, 817, 8_960_000, GU, "제네시스 G90 취득세·등록면허세")
    b.bank_out(D(Y, 2, 12), BANK, 821, 2_480_000, '한빛화재해상보험(주)', "업무용승용차 보험(임직원전용, 2025.2.12~2026.2.11)", tag='d2_carins')
    T.insert(1, {"id": "D02-T02", "위치": "전표 {d2_car} / 매입매출장 유형 '불공'",
                 "겉모습": "1억원이 넘는 차량을 사면서 세금계산서 부가세 11,636,364원을 공제받지 않고 차량 취득원가에 포함함",
                 "정상인 이유": "개별소비세 과세대상 승용차(제네시스 G90, 대표이사 사용)의 구입 매입세액은 불공제 대상이라 '불공'으로 입력하고 취득원가에 넣는 것이 맞다."})

    # 가지급금
    b.open(134, '윤재민(대표이사)', 150_000_000)
    b.bank_out(D(Y, 3, 14), BANK, 134, 50_000_000, '윤재민(대표이사)', "대표이사 가지급", tag='d2_e8')
    days = (D(Y, 12, 31) - D(Y, 3, 14)).days + 1
    ii = int(round(150_000_000 * 0.046)) + int(round(50_000_000 * 0.046 * days / 365))
    E.append({"id": "D02-E08", "범주": "세무", "유형": "가지급금 인정이자 미계상",
              "위치": "계정 134 가지급금 / 거래처 윤재민(대표이사) (전표 {d2_e8})",
              "설명": f"대표이사 가지급금이 기초 150,000,000원에 3/14 50,000,000원이 늘어 기말 200,000,000원인데 약정이자·인정이자를 전혀 계상하지 않음. 당좌대출이자율(연 4.6%) 기준 인정이자 약 {ii:,}원(150,000,000×4.6% + 50,000,000×4.6%×{days}/365)을 익금산입하고 대표자 상여로 처분해야 하며, 지급이자 손금불산입도 검토 대상.",
              "금액": ii, "바른 처리": f"세무조정: 인정이자 {ii:,}원 익금산입(상여). 회계상 이자를 받기로 약정했다면 (차) 미수수익 {ii:,} / (대) 이자수익 {ii:,}",
              "발견에 필요한 자료": "장부만", "실무 중요도": "중"})

    # 차입금
    b.open(260, BANK, 200_000_000)
    for m in range(1, 13):
        b.bank_out(bday(m, 26), BANK, 931, 850_000, BANK, "무역금융 단기차입금 이자 연 5.1%")

    # 카드
    cats = [(4, '직원 식대', 811, ['논현 밥상', '가온식당', '김밥천국 논현점'], (40_000, 260_000), '카과'),
            (3, '차량 주유', 822, ['GS칼텍스 논현주유소', 'S-OIL 강남주유소'], (60_000, 140_000), '카과'),
            (2, '샘플 구입', 830, ['동대문 원단상가', '온라인몰 오픈마켓'], (50_000, 480_000), '카과'),
            (2, '사무용품', 830, ['알파문구 논현점'], (15_000, 120_000), '카과'),
            (2, '거래처 식사', 813, ['한우명가', '스시 오마카세 담'], (180_000, 650_000), '없음'),
            (2, '교통비', 812, ['한국철도공사', '서울택시'], (10_000, 90_000), '없음'),
            (1, '주차료', 822, ['논현 공영주차장'], (3_000, 25_000), '없음')]
    for m in range(1, 13):
        for cnt, memo, code, mers, (lo, hi), ty in cats:
            for d in rdays(rng, m, cnt + rng.randint(0, 1)):
                b.card(d, rng.choice(mers), r10(rng.uniform(lo, hi)) // 100 * 100, code, memo, CARD, vtype=ty)
    b.card_payments(CARD, BANK, 14, 4_150_000)

    # 급여(DC)
    used = set()
    staff = [{'name': '윤재민', 'gross': 8_000_000, 'rank': '대표이사', 'bonus': False}]
    used.add('윤재민')
    staff += [{'name': nm, 'gross': r10(rng.uniform(3.0e6, 5.6e6)) // 10000 * 10000, 'rank': '사원'} for nm in names(rng, 11, used)]
    b.payroll([dict(name='본사', exp=801, bonus_exp=803, ins={'np': 817, 'hi': 811, 'ei': 821}, staff=staff)],
              BANK, OFFICE, GU, pay_day=25, bonus={12: 0.5})
    dcm = sum(s['gross'] for s in staff[1:]) // 12 // 1000 * 1000
    for m in range(1, 13):
        b.bank_out(bday(m, 27), BANK, 806, dcm, '하나은행(퇴직연금)', f"{m}월 DC형 퇴직연금 부담금")

    # 세금 등
    op_vat, op_tax = 18_600_000, 21_300_000
    b.open(261, OFFICE, op_vat + op_tax)
    b.add(bday(1, 24), [(261, op_vat, 0, OFFICE, "2024년 2기 확정 부가세 납부"), (103, 0, op_vat, BANK, "부가세 납부")])
    b.add(D(Y, 3, 31), [(261, op_tax - 1_936_000, 0, OFFICE, "2024년 귀속 법인세 납부"), (103, 0, op_tax - 1_936_000, BANK, "법인세 납부")])
    b.add(D(Y, 4, 30), [(261, 1_936_000, 0, GU, "2024년 귀속 법인지방소득세 납부"), (103, 0, 1_936_000, BANK, "지방소득세 납부")])
    b.bank_out(D(Y, 8, 29), BANK, 136, 12_800_000, OFFICE, "법인세 중간예납")
    b.bank_out(D(Y, 8, 29), BANK, 817, 187_500, GU, "주민세(사업소분)")
    b.bank_out(D(Y, 6, 30), BANK, 817, 520_000, GU, "자동차세")
    b.bank_out(D(Y, 12, 31), BANK, 817, 520_000, GU, "자동차세")

    # 기초
    b.open(103, BANK, 250_000_000)
    usd0 = 80_000.00
    b.open(106, FX, int(round(usd0 * OPEN_RATE)))
    b.open(109, None, 3_900_000)
    b.open(146, None, 612_000_000)
    b.open(232, '(주)논현타워', 30_000_000)
    b.open(232, '(주)경기물류센터', 50_000_000)
    b.open(331, None, 300_000_000)
    assets = [(208, 209, 818, 38_000_000, 5, D(2022, 5, 1), '화물밴(스타렉스)'),
              (208, 209, 818, 128_000_000, 5, D(2025, 2, 1), '업무용승용차 제네시스 G90(123가4567)'),
              (212, 213, 818, 22_000_000, 5, D(2023, 3, 1), '사무비품·전산장비')]
    acc_open = {}
    dep_lines = []
    for code, ac, ex, cost, life, acq, desc in assets:
        cur, prior = dep_year(cost, life, acq)
        if acq.year < Y:
            b.opening.append([code, None, cost, 0])
            acc_open[ac] = acc_open.get(ac, 0) + prior
        memo = f"감가상각 - {desc} / 정액법 {life}년 / {dep_months(acq)}개월"
        dep_lines += [(ex, cur, 0, None, memo), (ac, 0, cur, None, memo)]
    for ac, amt in acc_open.items():
        b.opening.append([ac, None, 0, amt])

    # 결산
    YE = eom(12)
    b.add(YE, dep_lines, tag='d2_dep')
    car_dep = dep_year(128_000_000, 5, D(2025, 2, 1))[0]
    E.append({"id": "D02-E07", "범주": "세무", "유형": "업무용승용차 감가상각비 한도초과 미조정",
              "위치": "전표 {d2_dep} (제네시스 G90 감가상각), 취득 전표 {d2_car}",
              "설명": f"업무용승용차(제네시스 G90) 당기 감가상각비 {car_dep:,}원 중 연 800만원 한도 초과분 {car_dep - 8_000_000:,}원은 손금불산입(유보) 대상인데 조정 대상으로 관리하지 않음. 운행기록부 작성 여부에 따라 업무사용비율 조정도 필요.",
              "금액": car_dep - 8_000_000, "바른 처리": f"세무조정: 업무용승용차 감가상각비 한도초과액 {car_dep - 8_000_000:,}원 손금불산입(유보), 업무용승용차 관련비용 명세서 작성",
              "발견에 필요한 자료": "장부만", "실무 중요도": "중"})
    fxbal = b.balance(106)
    usd_bal = usd0
    reval = int(round(usd_bal * YE_RATE)) - fxbal
    b.add(YE, [(955, -reval, 0, FX, f"외화예금 환산(USD {usd_bal:,.2f}, 기말 기준환율 {YE_RATE:,.2f})"),
               (106, 0, -reval, FX, "외화예금 환산")], tag='d2_fxdep', meta={'usd': 0, 'rate': YE_RATE, 'fxdesc': '평가'})
    ins_pre = int(round(2_480_000 * 42 / 365))
    b.add(YE, [(133, ins_pre, 0, '한빛화재해상보험(주)', "업무용승용차 보험 미경과분(2026.1.1~2.11)"),
               (821, 0, ins_pre, '한빛화재해상보험(주)', "보험료 미경과분 선급비용 대체")], tag='d2_inspre')
    inv_end = 655_000_000
    cogs = b.balance(146) - inv_end
    b.add(YE, [(451, cogs, 0, None, f"상품매출원가 대체(기말상품 실사 {inv_end:,})"), (146, 0, cogs, None, "상품매출원가 대체")], tag='d2_cogs')
    ar_end = b.balance(108)
    need = r1000(ar_end * 0.01) - 3_900_000
    E.append({"id": "D02-E02", "범주": "결산정리 누락", "유형": "대손충당금 설정 누락",
              "위치": "계정 109 대손충당금 / 108 외상매출금", "설명": f"전기에는 외상매출금의 1%로 대손충당금(기초 3,900,000원)을 설정했는데 당기 결산에서 보충 설정을 하지 않음. 기말 외상매출금 {ar_end:,}원의 1%는 {r1000(ar_end * 0.01):,}원으로 {need:,}원 부족.",
              "금액": need, "바른 처리": f"(차) 대손상각비 {need:,} / (대) 대손충당금 {need:,}",
              "발견에 필요한 자료": "장부만", "실무 중요도": "중"})
    b.vat_settle(BANK, OFFICE)
    b.finalize_opening()
    b.corp_tax(OFFICE)
    b.number()
    b.d2_usd0 = usd0
    info = {"상호": b.name, "사업자번호": "211-88-63920", "대표자": "윤재민", "업태": "도매 및 소매업", "종목": "의류·잡화 도매(수입)",
            "사업장": "서울 강남구 논현동 (본점), 경기 이천 물류창고(임차)", "결산일": "2025-12-31", "결산 단계": "결산 후",
            "회계연도": "2025-01-01 ~ 2025-12-31", "퇴직연금 유형": "DC", "중소기업 여부": True, "상시근로자 수": 12,
            "외화": "USD (하나은행 외화예금), 기말 기준환율 1,468.30원"}
    return dict(book=b, info=info, errors=E, traps=T, industry='의류·잡화 도매(수입, 외화 거래)', evidence=evidence)


def evidence(b, outdir):
    from engine import save_xlsx_table
    rng = random.Random(9202)
    os.makedirs(outdir, exist_ok=True)
    e4 = b.loc['d2_e4']
    rows = bank_rows(b, BANK, extra=[(b.d2_e9[0], '(주)패션몰코리아', 0, b.d2_e9[1], '')],
                     override={e4: ('(주)모아리테일', 3_850_000, 0)})
    out = []
    for d, desc, o, i, bal, m in rows:
        out.append([d.strftime('%Y-%m-%d'), f"{rng.randint(9, 17):02d}:{rng.randint(0, 59):02d}", '대체' if o else '입금',
                    desc, o if o else None, i if i else None, bal, rng.choice(['논현역지점', '인터넷뱅킹', 'CMS', '인터넷뱅킹'])])
    save_xlsx_table(os.path.join(outdir, '하나은행_통장거래내역_2025.xlsx'),
                    ['하나은행 거래내역', '예금주 (주)미르트레이딩 / 기업자유예금 391-910027-48304', '조회기간 2025-01-01 ~ 2025-12-31'],
                    ['거래일자', '거래시간', '구분', '적요', '출금금액', '입금금액', '거래후잔액', '취급점'], out,
                    num_cols=(5, 6, 7), widths=[12, 8, 8, 30, 14, 14, 16, 12])
    # 외화예금
    bal = b.d2_usd0
    out = [['2025-01-01', '이월', 'USD', None, None, None, round(bal, 2), '전기이월']]
    for v in b.order:
        mt = v['meta']
        if 'usd' in mt and mt['usd']:
            bal += mt['usd']
            out.append([v['date'].strftime('%Y-%m-%d'), '입금' if mt['usd'] > 0 else '출금', 'USD', abs(mt['usd']), mt['rate'],
                        int(round(abs(mt['usd']) * mt['rate'])), round(bal, 2), mt['fxdesc']])
    save_xlsx_table(os.path.join(outdir, '하나은행_외화예금거래내역_USD_2025.xlsx'),
                    ['외화예금 거래내역조회', '계좌 : 391-910027-77101 (USD 보통예금)  예금주 : (주)미르트레이딩', ''],
                    ['거래일', '거래구분', '통화', '거래금액(USD)', '적용환율', '원화환산금액', '잔액(USD)', '내용'], out,
                    num_cols=(6,), widths=[12, 8, 6, 14, 10, 14, 14, 40])
    # 홈택스 매출
    out = []
    for v in b.order:
        for r in (v['vat'] or []):
            g, p, s, t, m, ty = r
            if g == '매출' and ty in ('과세', '영세'):
                s2 = v['meta'].get('ht_supply', s)
                t2 = int(round(s2 * 0.1)) if ty == '과세' else 0
                item = v['meta'].get('ht_item', m.replace('상품매출 - ', '').replace('상품매출(구매확인서) - ', ''))
                out.append([v['date'].strftime('%Y-%m-%d'), approval(rng, v['date']), v['date'].strftime('%Y-%m-%d'),
                            '211-88-63920', '(주)미르트레이딩', b.pbiz[p], p, s2 + t2, s2, t2,
                            '영세율' if ty == '영세' else '일반', item])
    save_xlsx_table(os.path.join(outdir, '홈택스_매출전자세금계산서목록_2025.xlsx'),
                    ['전자(세금)계산서 목록조회 - 매출', '조회기간: 2025-01-01 ~ 2025-12-31', ''],
                    ['작성일자', '승인번호', '발급일자', '공급자사업자등록번호', '공급자상호', '공급받는자사업자등록번호', '상호',
                     '합계금액', '공급가액', '세액', '전자세금계산서분류', '품목명'], out, num_cols=(8, 9, 10),
                    widths=[12, 28, 12, 16, 16, 16, 20, 14, 14, 12, 10, 34])
