# -*- coding: utf-8 -*-
"""C03 (주)루미에뷰티 — 화장품 온라인 판매(오픈마켓·자사몰)"""
from engine import *

NAME = '(주)루미에뷰티'
IND = '화장품 온라인 판매(오픈마켓·자사몰·B2B 납품)'
BANK = '국민은행'
CARD = '현대카드'
TAXO = '성동세무서'
GU = '성동구청'
PLAT = {'쿠팡(주)': (170_000_000, 0.108, 15), '네이버파이낸셜(주)': (125_000_000, 0.056, 10), '(주)토스페이먼츠': (95_000_000, 0.032, 5)}
SEAS = [0.85, 0.9, 1.0, 0.95, 1.05, 0.95, 0.9, 0.95, 1.0, 1.05, 1.35, 1.2]
INV_LEDGER_END = 412_350_000
INV_COUNT_END = 399_950_000


def build():
    b = Book('C03', NAME, 20251203)
    R = b.R
    b.bizno_col = True
    b.A(146, '상품', '자산'); b.A(401, '상품매출', '수익'); b.A(451, '상품매출원가', '비용')
    b.A(212, '비품', '자산'); b.A(213, '감가상각누계액', '자산'); b.A(216, '시설장치', '자산'); b.A(217, '감가상각누계액', '자산')
    b.info = {'상호': NAME, '사업자번호': '133-86-20419', '대표자': '윤채린', '업태': '도매 및 소매업', '종목': '화장품 전자상거래 소매, 화장품 도매',
              '회계기간': '2025-01-01 ~ 2025-12-31', '결산일': '2025-12-31', '결산 단계': '결산 후', '퇴직연금 유형': 'DC',
              '중소기업 여부': True, '상시근로자수': 18, '부가세 과세유형': '일반과세자', '주거래은행': '국민은행(254601-04-338812)', '법인카드': '현대카드',
              '판매채널': ['쿠팡', '네이버 스마트스토어', '자사몰(토스페이먼츠 PG)', 'B2B 납품((주)헬스앤뷰티리테일)'], '물류': '3PL 위탁((주)빠른풀필먼트)'}
    for a in ['국민연금공단', '국민건강보험공단', '근로복지공단']:
        b.P(a, '관공서')
    b.P(TAXO, '관공서'); b.P(GU, '관공서'); b.P(BANK, '금융기관'); b.P(CARD, '카드사')
    for p in PLAT:
        b.P(p, '매출처')
    b.P('(주)헬스앤뷰티리테일', '매출처')
    vend = ['(주)한국코스메틱랩', '(주)네이처바이오텍', '(주)퓨어팩', '(주)빠른풀필먼트', '(주)스피드택배', '(주)브랜드온', '(주)스타링크엔터',
            '(주)성수에이스타워', '(주)서울숲디타워', '(주)공간디자인랩', '(주)퍼시스', '(주)홍삼명가', '네이버(주)', '(주)케이티', '세무법인 다온']
    for v in vend:
        b.P(v, '매입처')
    b.P('Guangzhou Meiyan Cosmetics Co.', '매입처', bizno=''); b.P('인천세관', '관공서'); b.P('고용노동부 서울동부고용센터', '관공서')

    emps = []
    nm = ['윤채린', '박소윤', '김하린', '이도현', '정유나', '최서아', '한예준', '강지민', '오수빈', '신채원', '조민혁', '임가은', '배서준', '홍나래', '권태윤', '송하율', '남지호', '문서윤', '유다인']
    bases = [8000000, 5200000, 4500000, 4200000, 3900000, 3600000, 3500000, 3300000, 3200000, 3100000, 3400000, 3000000, 3800000, 3050000, 4100000, 2950000, 3250000, 3150000, 3300000]
    for i, (n, bs) in enumerate(zip(nm, bases)):
        e = {'id': f'E{i + 1:03d}', 'name': n, 'dept': '판관', 'team': ['경영', 'MD', '마케팅', 'CS', '디자인'][i % 5], 'base': bs}
        if n == '남지호':
            e['end'] = 5
        if n == '유다인':
            e['start'] = 6
        if n == '문서윤':
            e['start'] = 3
        emps.append(e)
    codes = {'판관': {'급여': 801, '상여': 803}}
    ecodes = {'판관': {'np': 817, 'hi': 811, 'ei': 821}}

    # ---------- 기초 ----------
    b.OB(101, 850_000)
    b.OB(103, 520_000_000, 0, BANK)
    open_ar = {'쿠팡(주)': 158_420_000, '네이버파이낸셜(주)': 128_110_000, '(주)토스페이먼츠': 99_870_000, '(주)헬스앤뷰티리테일': 104_500_000}
    for k, v in open_ar.items():
        b.OB(108, v, 0, k)
    b.OB(146, 380_000_000)
    assets = [{'name': '비품(PC·촬영장비)', 'code': 212, 'cost': 32_000_000, 'acq': dt.date(2023, 1, 1), 'life': 5},
              {'name': '신사옥 인테리어(2025.04)', 'code': 216, 'cost': 45_000_000, 'acq': D(4, 5), 'life': 5, 'new': True},
              {'name': '신사옥 사무가구(2025.04)', 'code': 212, 'cost': 8_000_000, 'acq': D(4, 7), 'life': 5, 'new': True}]
    for a in assets:
        a['accum0'] = 0 if a.get('new') else opening_accum(a['cost'], a['acq'], a['life'])
        if not a.get('new'):
            b.OB(a['code'], a['cost']); b.OB(a['code'] + 1, 0, a['accum0'])
    b.OB(962, 20_000_000, 0, '(주)성수에이스타워')
    open_ap = {'(주)한국코스메틱랩': 121_000_000, '(주)네이처바이오텍': 66_000_000, '(주)퓨어팩': 30_800_000, '(주)빠른풀필먼트': 9_350_000,
               '(주)스피드택배': 4_180_000, '(주)브랜드온': 13_200_000}
    for k, v in open_ap.items():
        b.OB(251, 0, v, k)
    open_card = 14_215_400
    b.OB(253, 0, open_card, CARD)
    b.OB(261, 0, 42_150_000, TAXO); b.OB(261, 0, 38_600_000, TAXO); b.OB(261, 0, 3_860_000, GU)
    b.OB(260, 0, 500_000_000, BANK)
    b.OB(331, 0, 150_000_000)

    allrecs, wh_open = run_payroll(b, emps, BANK, codes, ecodes, ia=0.006, payday=25, taxo=TAXO, gu=GU)
    for m in range(1, 13):
        c = int(sum(r['기본급'] + r['식대'] for r in allrecs[m]) / 12 // 1000 * 1000)
        b.je(bday_back(EOM(m)), [L(806, c, 0, BANK, f'{m}월 DC형 퇴직연금 부담금'), L(103, 0, c, BANK, 'DC 퇴직연금')])

    # ---------- 매출 ----------
    sup_m = defaultdict(int)
    settle = {}
    for p, (base, rate, sday) in PLAT.items():
        short = {'쿠팡(주)': '쿠팡', '네이버파이낸셜(주)': '스마트스토어', '(주)토스페이먼츠': '자사몰(PG)'}[p]
        for m in range(1, 13):
            gross_m = r1000(base * SEAS[m - 1] * R.uniform(0.94, 1.06))
            dates = [D(m, 7), D(m, 14), D(m, 21), D(m, 28)] + ([EOM(m)] if EOM(m).day > 28 else [])
            card_part = int(gross_m * 0.9)
            w = [R.uniform(0.8, 1.2) for _ in dates]
            parts = [int(card_part * x / sum(w) // 10 * 10) for x in w]
            parts[-1] += card_part - sum(parts)
            true_gross = 0
            for d, g in zip(dates, parts):
                sup = int(round(g / 1.1)); v = g - sup
                e = b.je(d, [L(108, g, 0, p, f'{short} 판매(신용카드)'), L(401, 0, sup, p, f'{short} 판매'), L(255, 0, v, p, f'{short} 판매')],
                         vat={'kind': '매출', 'partner': p, 'supply': sup, 'vat': v, 'type': '카과', 'memo': f'{short} 신용카드 매출'})
                true_gross += g; sup_m[m] += sup
                if p == '(주)토스페이먼츠' and d == D(8, 14):
                    b.je(d, [L(108, g, 0, p, f'{short} 판매(신용카드)'), L(401, 0, sup, p, f'{short} 판매'), L(255, 0, v, p, f'{short} 판매')], tag='E04',
                         vat={'kind': '매출', 'partner': p, 'supply': sup, 'vat': v, 'type': '카과', 'memo': f'{short} 신용카드 매출'})
                    e4 = g
            cash = gross_m - card_part
            sup = int(round(cash / 1.1)); v = cash - sup
            b.je(EOM(m), [L(108, cash, 0, p, f'{short} 판매(현금영수증)'), L(401, 0, sup, p, f'{short} 판매'), L(255, 0, v, p, f'{short} 판매')],
                 vat={'kind': '매출', 'partner': p, 'supply': sup, 'vat': v, 'type': '현과', 'memo': f'{short} 현금영수증 매출'})
            true_gross += cash; sup_m[m] += sup
            if p == '쿠팡(주)' and m == 6:
                b.je(D(6, 30), [L(108, -8_800_000, 0, p, '쿠팡 반품 환입(펌프 불량 리콜 회수)'), L(401, 0, -8_000_000, p, '매출환입(리콜 반품)'),
                                L(255, 0, -800_000, p, '매출환입')], tag='T02',
                     vat={'kind': '매출', 'partner': p, 'supply': -8_000_000, 'vat': -800_000, 'type': '카과', 'memo': '쿠팡 리콜 반품 환입'})
                true_gross -= 8_800_000; sup_m[m] -= 8_000_000
            com = int(true_gross * rate // 10 * 10)
            purchase(b, EOM(m), p, com, 831, f'{m}월 {short} 판매수수료', pay_code=108)
            settle[(p, m)] = true_gross - com - vat10(com)
        b.je(bday(D(1, sday)), [L(103, open_ar[p], 0, BANK, f'{short} 24년 12월 정산금'), L(108, 0, open_ar[p], p, '정산금 입금')])
        for m in range(1, 12):
            b.je(nextm(m, sday), [L(103, settle[(p, m)], 0, BANK, f'{short} {m}월 정산금'), L(108, 0, settle[(p, m)], p, f'{m}월 판매 정산')])
    # B2B
    b2b = {}
    for m in range(1, 13):
        sup = r1000(45_000_000 * SEAS[m - 1] * R.uniform(0.9, 1.1))
        sale(b, EOM(m), '(주)헬스앤뷰티리테일', sup, 401, f'{m}월 매장 납품(월합계)')
        b2b[m] = sup + vat10(sup); sup_m[m] += sup
    b.je(bday(D(1, 10)), [L(103, 52_250_000, 0, BANK, '헬스앤뷰티 24년 11월분'), L(108, 0, 52_250_000, '(주)헬스앤뷰티리테일', '납품대금 회수')])
    b.je(bday(D(2, 10)), [L(103, 52_250_000, 0, BANK, '헬스앤뷰티 24년 12월분'), L(108, 0, 52_250_000, '(주)헬스앤뷰티리테일', '납품대금 회수')])
    for m in range(1, 11):
        b.je(bday(D(m + 2, 10)), [L(103, b2b[m], 0, BANK, f'헬스앤뷰티 {m}월분'), L(108, 0, b2b[m], '(주)헬스앤뷰티리테일', '납품대금 회수')])

    # ---------- 매입 ----------
    true_ap = defaultdict(int)
    for k, v in open_ap.items():
        true_ap[(k, 0)] += v
    for m in range(1, 13):
        tgt = sup_m[m] * R.uniform(0.47, 0.52)
        for v, sh, item in [('(주)한국코스메틱랩', 0.55, '스킨케어 완제품(OEM)'), ('(주)네이처바이오텍', 0.30, '선케어·클렌징 완제품(OEM)'), ('(주)퓨어팩', 0.15, '용기·단상자 부자재')]:
            n = R.randint(2, 3)
            for i in range(n):
                sup = r1000(tgt * sh / n * R.uniform(0.8, 1.2))
                purchase(b, D(m, R.randint(3, 27)), v, sup, 146, f'{item} 입고')
                true_ap[(v, m)] += sup + vat10(sup)
        if m < 12:
            sup = r1000(sup_m[m] * R.uniform(0.023, 0.026))
            purchase(b, EOM(m), '(주)빠른풀필먼트', sup, 831, f'{m}월 풀필먼트 보관·출고 수수료(월합계)')
            true_ap[('(주)빠른풀필먼트', m)] += sup + vat10(sup)
        else:
            e1_sup = r1000(sup_m[m] * 0.0245)
            b.hometax_extra.append({'kind': '매입', 'date': D(12, 31), 'partner': '(주)빠른풀필먼트', 'supply': e1_sup, 'vat': vat10(e1_sup),
                                    'item': '12월 풀필먼트 보관·출고 수수료(월합계)', 'type': '과세', 'issue': dt.date(2026, 1, 9)})
        if m < 12:
            sup = r1000(sup_m[m] * R.uniform(0.0095, 0.0110))
            purchase(b, EOM(m), '(주)스피드택배', sup, 824, f'{m}월 택배비(월합계)')
            true_ap[('(주)스피드택배', m)] += sup + vat10(sup)
        else:
            e = purchase(b, EOM(12), '(주)스피드택배', 3_450_000, 824, '12월 택배비(월합계)', tag='E07')
            e['vat']['ht_supply'] = 4_350_000; e['vat']['ht_vat'] = 435_000
        sup = r1000(R.uniform(9_000_000, 14_000_000))
        purchase(b, EOM(m), '(주)브랜드온', sup, 833, f'{m}월 인플루언서 캠페인 대행')
        true_ap[('(주)브랜드온', m)] += sup + vat10(sup)
        purchase(b, bday(D(m, 2)), '네이버(주)', r1000(R.uniform(8_000_000, 13_000_000)), 833, f'{m}월 네이버 검색광고 비즈머니 충전', pay_code=103, pay_partner=BANK)
    for (v, m), tot in sorted(true_ap.items(), key=lambda x: x[0][1]):
        if m == 12:
            continue
        if v in ('(주)빠른풀필먼트',):
            d = bday(D(m + 1, 15))
        elif v in ('(주)스피드택배',):
            d = bday(D(m + 1, 20))
        elif v == '(주)브랜드온':
            d = bday(D(m + 1, 10))
        else:
            d = bday_back(EOM(m + 1))
        b.je(d, [L(251, tot, 0, v, f'{"24년 12월" if m == 0 else str(m) + "월"} 매입대금 지급'), L(103, 0, tot, BANK, strip_corp(v))])
    # 수입 (T03)
    usd = 50_000
    tt = int(usd * 1388.5)
    b.je(D(9, 10), [L(131, tt, 0, 'Guangzhou Meiyan Cosmetics Co.', f'수입 상품대금 선송금 USD {usd:,} @1,388.5 (T/T)'), L(103, 0, tt, BANK, '해외송금')])
    b.je(D(9, 25), [L(146, tt, 0, 'Guangzhou Meiyan Cosmetics Co.', '수입 상품 입고(마스크팩)'), L(131, 0, tt, 'Guangzhou Meiyan Cosmetics Co.', '선급금 대체')])
    duty = int(tt * 0.065)
    base = tt + duty
    iv = vat10(base)
    b.je(D(9, 25), [L(146, duty, 0, '인천세관', '수입 관세(6.5%)'), L(135, iv, 0, '인천세관', '수입부가세'), L(103, 0, duty + iv, BANK, '인천세관 관부가세')], tag='T03',
         vat={'kind': '매입', 'partner': '인천세관', 'supply': base, 'vat': iv, 'type': '수입', 'memo': '수입세금계산서(마스크팩)'})
    # 임차
    for m in range(1, 4):
        purchase(b, bday(D(m, 5)), '(주)성수에이스타워', 2_800_000, 819, f'{m}월 사무실 임차료(구 사옥)', pay_code=103, pay_partner=BANK)
    b.je(D(4, 1), [L(819, 30_000_000, 0, '(주)서울숲디타워', '신사옥 임차보증금 지급'), L(103, 0, 30_000_000, BANK, '서울숲디타워')], tag='E08')
    b.je(D(4, 10), [L(103, 20_000_000, 0, BANK, '구 사옥 임차보증금 반환'), L(962, 0, 20_000_000, '(주)성수에이스타워', '임차보증금 반환')])
    for m in range(4, 13):
        purchase(b, bday(D(m, 5)), '(주)서울숲디타워', 4_200_000, 819, f'{m}월 사무실 임차료', pay_code=103, pay_partner=BANK)
    purchase(b, D(4, 5), '(주)공간디자인랩', 45_000_000, 216, '신사옥 인테리어 공사', pay_code=253)
    b.je(D(4, 30), [L(253, 49_500_000, 0, '(주)공간디자인랩', '인테리어 잔금'), L(103, 0, 49_500_000, BANK, '공간디자인랩')])
    purchase(b, D(4, 7), '(주)퍼시스', 8_000_000, 212, '신사옥 사무가구', pay_code=103, pay_partner=BANK)
    b.je(D(4, 4), [L(831, 1_650_000, 0, '(주)한빛이사', '사무실 이전 이사비'), L(103, 0, 1_650_000, BANK, '이사비')])
    for m in range(1, 13):
        purchase(b, bday_back(D(m, 25)), '(주)케이티', r10(R.uniform(260_000, 310_000)), 814, f'{m}월 통신요금', pay_code=103, pay_partner=BANK)
        purchase(b, bday(D(m, 10)), '세무법인 다온', 660_000, 831, f'{m}월 기장료', pay_code=103, pay_partner=BANK)
        b.je(bday_back(D(m, 25)), [L(931, 2_041_660, 0, BANK, f'{m}월 운전자금대출 이자(5억, 4.9%)'), L(103, 0, 2_041_660, BANK, '대출이자')])
        b.je(bday_back(EOM(m)), [L(831, 18_000, 0, BANK, '이체수수료'), L(103, 0, 18_000, BANK, '수수료')])
    # E02: 연간 앰배서더 계약금 전액 비용
    purchase(b, D(7, 1), '(주)스타링크엔터', 36_000_000, 833, '브랜드 앰배서더 전속계약금(2025.07~2026.06, 12개월)', pay_code=253, tag='E02')
    b.je(D(7, 10), [L(253, 39_600_000, 0, '(주)스타링크엔터', '앰배서더 계약금 지급'), L(103, 0, 39_600_000, BANK, '스타링크엔터')])
    # E09: 거래처 선물 매입세액공제
    purchase(b, D(9, 26), '(주)홍삼명가', 4_200_000, 813, '추석 거래처 선물세트(홍삼정 60세트)', pay_code=103, pay_partner=BANK, tag='E09')
    # T04 정부지원금
    for d in (D(3, 28), D(6, 27), D(9, 26), D(12, 23)):
        b.je(d, [L(103, 7_200_000, 0, BANK, '청년일자리도약장려금 입금(분기)'), L(930, 0, 7_200_000, '고용노동부 서울동부고용센터', '고용지원금(청년일자리도약장려금)')],
             tag='T04' if d == D(3, 28) else None)
    for m in (3, 6, 9, 12):
        g = r10(R.uniform(600_000, 900_000))
        wh = t10(g * 0.14) + t10(g * 0.014)
        b.je(bday(D(m, 21)), [L(103, g - wh, 0, BANK, '보통예금 결산이자'), L(136, wh, 0, BANK, '이자소득 원천징수'), L(901, 0, g, BANK, '예금이자')])
    b.je(bday(D(1, 25)), [L(261, 42_150_000, 0, TAXO, '2024 2기 확정 부가세'), L(103, 0, 42_150_000, BANK, '부가세')])
    b.je(D(3, 31), [L(261, 38_600_000, 0, TAXO, '2024 법인세'), L(103, 0, 38_600_000, BANK, '법인세')])
    b.je(D(4, 30), [L(261, 3_860_000, 0, GU, '2024 법인지방소득세'), L(103, 0, 3_860_000, BANK, '지방소득세')])
    b.je(bday(D(8, 31)), [L(136, 19_300_000, 0, TAXO, '법인세 중간예납'), L(103, 0, 19_300_000, BANK, '중간예납')])

    # ---------- 카드 ----------
    rest = ['홍대개미 성수', '성수 쌀국수', '뚝도시장 국밥', '서울숲 파스타', '성수 돈까스']
    for m in range(1, 13):
        last = calendar.monthrange(Y, m)[1]
        for _ in range(R.randint(8, 11)):
            mm = R.choice(rest)
            card_use(b, D(m, R.randint(1, last)), mm, r10(R.uniform(45_000, 190_000)), 811, CARD, f'직원 식대({mm})', partner_mode='card', biz='일반음식점')
        for _ in range(R.randint(2, 4)):
            mm = R.choice(['다이소 성수', '쿠팡', '알파문구'])
            card_use(b, D(m, R.randint(1, last)), mm, r10(R.uniform(20_000, 160_000)), 830, CARD, f'소모품({mm})', partner_mode='card', biz='생활용품')
        for _ in range(R.randint(2, 3)):
            mm = R.choice(['고속터미널 꽃시장', '을지로 소품상가', '이케아 광명'])
            card_use(b, D(m, R.randint(1, last)), mm, r10(R.uniform(40_000, 300_000)), 833, CARD, f'상품 촬영 소품({mm})', partner_mode='card', biz='소매')
        for _ in range(R.randint(2, 4)):
            card_use(b, D(m, R.randint(1, last)), '카카오T 택시', r10(R.uniform(12_000, 38_000)), 812, CARD, '택시비(카카오T)', vat=False, partner_mode='card', biz='택시')
        card_use(b, D(m, R.randint(1, 5)), '(주)카페24', r10(R.uniform(330_000, 420_000)), 831, CARD, '자사몰 호스팅·솔루션(카페24)', partner_mode='card', biz='정보서비스')
        card_use(b, D(m, R.randint(2, 6)), 'CANVA', 165_000, 831, CARD, '디자인툴 구독(Canva, 해외)', vat=False, partner_mode='card', overseas=True, biz='해외')
        card_use(b, D(m, R.randint(8, 12)), 'META PLATFORMS *ADS', r10(R.uniform(5_200_000, 8_400_000)), 833, CARD, '메타 광고비(해외)', vat=False, partner_mode='card', overseas=True, biz='해외')
        card_use(b, D(m, R.randint(15, 20)), 'GOOGLE *ADS', r10(R.uniform(3_100_000, 5_000_000)), 833, CARD, '구글 광고비(해외)', vat=False, partner_mode='card', overseas=True, biz='해외')
        if R.random() < 0.6:
            mm = R.choice(['청담 스시', '한남 와인바'])
            card_use(b, D(m, R.randint(1, last)), mm, r10(R.uniform(220_000, 540_000)), 813, CARD, f'거래처 미팅({mm})', vat=False, partner_mode='card', biz='일반음식점')
    card_use(b, D(11, 22), '신세계백화점 본점 구찌', 2_850_000, 830, CARD, '사무용품 구입', partner_mode='card', tag='E05', biz='백화점')
    card_use(b, D(12, 15), 'META PLATFORMS *ADS', 1_870_000, 833, CARD, '', vat=False, ledger=False, overseas=True, biz='해외')
    card_payments(b, CARD, BANK, 12, open_card)

    # ---------- 결산 ----------
    pay_withholding(b, BANK, TAXO, GU, wh_open)
    vat_settle(b, BANK, TAXO)
    depreciation(b, assets, {'판관': 818})
    ar = b.bal(108)
    allow = int(ar * 0.01 // 1000 * 1000)
    b.je(D(12, 31), [L(835, allow, 0, '', '대손충당금 설정(채권잔액 1%)'), L(109, 0, allow, '', '대손충당금')], order=2)
    cogs = b.bal(146) - INV_LEDGER_END
    b.je(D(12, 31), [L(451, cogs, 0, '', f'상품매출원가 대체(기말상품 {INV_LEDGER_END:,} — 전산재고 기준)'), L(146, 0, cogs, '', '상품 대체')], tag='COGS', order=4)
    corp_tax(b, TAXO, GU)
    b.finalize()

    # ---------- 정답 ----------
    b.err('결산정리 누락', '미지급비용 누락(월합계 수수료)', '거래처 (주)빠른풀필먼트 / 계정 지급수수료 (12월분)',
          f'풀필먼트 수수료는 매월 말일자 월합계 세금계산서로 1~11월 계상됐으나 12월분이 없음. 홈택스에는 2025-12-31 작성(2026-01-09 발급) 세금계산서 공급가 {e1_sup:,}원이 있음.',
          e1_sup, f'(차) 지급수수료 {e1_sup:,} / 부가세대급금 {vat10(e1_sup):,} / (대) 외상매입금(빠른풀필먼트) {e1_sup + vat10(e1_sup):,} — 2기 확정 매입세액 반영',
          '장부만', '중', {'거래처': ['(주)빠른풀필먼트'], '계정': ['지급수수료']})
    b.err('결산정리 누락', '선급비용 미계상', b.loc('E02') + ' (광고선전비, (주)스타링크엔터)',
          '2025.07~2026.06 12개월 앰배서더 전속계약금 36,000,000원을 전액 당기 광고선전비로 처리. 6개월분(2026년분)은 선급비용.',
          18_000_000, '(차) 선급비용 18,000,000 / (대) 광고선전비 18,000,000', '장부만', '중', {'계정': ['광고선전비', '선급비용'], '거래처': ['(주)스타링크엔터']})
    diff = INV_LEDGER_END - INV_COUNT_END
    b.err('증빙 대사', '기말재고 실사 차이 미반영', b.loc('COGS') + ' (상품/상품매출원가)',
          f'결산 매출원가 대체를 전산재고 {INV_LEDGER_END:,}원 기준으로 했으나 기말재고 실사표 합계는 {INV_COUNT_END:,}원(유통기한 경과·파손 폐기분). 차이 {diff:,}원이 자산으로 과대계상.',
          diff, f'(차) 재고자산감모손실(정상분은 매출원가) {diff:,} / (대) 상품 {diff:,}', '증빙 필요', '중', {'계정': ['상품', '상품매출원가']})
    b.err('기록 오류', '매출 이중 기장', b.loc('E04') + ' ((주)토스페이먼츠 자사몰 매출)',
          f'08/14 자사몰(PG) 카드매출 {e4:,}원이 같은 날 같은 금액으로 두 번 입력됨(분개장·매입매출장 모두). PG 정산액과 맞지 않아 토스페이먼츠 외상매출금이 같은 금액만큼 남음.',
          e4, f'중복 전표 삭제: (차) 상품매출 {int(round(e4 / 1.1)):,} / 부가세예수금 {e4 - int(round(e4 / 1.1)):,} / (대) 외상매출금(토스페이먼츠) {e4:,} — 부가세 수정신고',
          '장부만', '상', {'거래처': ['(주)토스페이먼츠']})
    b.err('세무', '업무무관 지출(대표 개인 사용) 비용·매입세액 처리', b.loc('E05') + ' (소모품비/부가세대급금, 현대카드)',
          '적요 "사무용품 구입"인 11/22 카드 2,850,000원이 카드 승인내역상 가맹점 "신세계백화점 본점 구찌". 업무무관 개인 사용분으로 비용·매입세액공제 불가.',
          2_850_000, '(차) 가지급금(대표이사) 2,850,000 / (대) 소모품비 2,590,909, 부가세대급금 259,091 — 부가세 수정신고, 회수 안 하면 상여 처분', '증빙 필요', '상',
          {'계정': ['소모품비', '부가세대급금'], '거래처': [CARD]})
    b.err('증빙 대사', '카드 사용분 장부 누락', '거래처 현대카드 미지급금 / 카드 승인내역 2025-12-15 META PLATFORMS *ADS',
          '현대카드 승인내역의 12/15 메타 광고비 1,870,000원(해외)이 분개장에 없음. 같은 달 다른 메타 광고비 1건만 기장.',
          1_870_000, '(차) 광고선전비 1,870,000 / (대) 미지급금(현대카드) 1,870,000', '증빙 필요', '하', {'거래처': [CARD], '계정': ['광고선전비']})
    b.err('증빙 대사', '세금계산서 금액 입력 오류', b.loc('E07') + ' (운반비, (주)스피드택배)',
          '12월 택배비 월합계 세금계산서가 홈택스상 공급가 4,350,000·세액 435,000인데 장부·매입매출장에는 3,450,000·345,000으로 입력(숫자 전치).',
          900_000, '(차) 운반비 900,000 / 부가세대급금 90,000 / (대) 외상매입금(스피드택배) 990,000', '증빙 필요', '하', {'거래처': ['(주)스피드택배'], '계정': ['운반비']})
    b.err('기록 오류', '계정 오분류(임차보증금→지급임차료)', b.loc('E08') + ' (지급임차료, (주)서울숲디타워)',
          '신사옥 임차보증금 30,000,000원을 지급임차료(비용)로 처리. 반환받을 권리가 있는 보증금은 자산(임차보증금). 같은 달 구 사옥 보증금 반환은 임차보증금으로 정상 처리됨.',
          30_000_000, '(차) 임차보증금(서울숲디타워) 30,000,000 / (대) 지급임차료 30,000,000', '장부만', '상', {'계정': ['지급임차료', '임차보증금'], '거래처': ['(주)서울숲디타워']})
    b.err('세무', '접대 목적 매입세액 부당공제', b.loc('E09') + ' (기업업무추진비/부가세대급금, (주)홍삼명가)',
          '추석 거래처 선물세트(기업업무추진비) 세금계산서 부가세 420,000원을 매입세액공제. 기업업무추진비 관련 매입세액은 불공제.',
          420_000, '(차) 기업업무추진비 420,000 / (대) 부가세대급금 420,000, 매입매출장 유형 "불공" — 부가세 수정신고', '장부만', '중',
          {'계정': ['기업업무추진비', '부가세대급금'], '거래처': ['(주)홍삼명가']})
    b.trap('매입매출장 쿠팡·스마트스토어·자사몰 매출(유형 카과·현과)', '수억 원대 매출에 세금계산서가 없음',
           '오픈마켓·자사몰 소비자 매출은 신용카드매출전표·현금영수증 발행분으로 세금계산서 발급 대상이 아님(유형 카과·현과). B2B 납품분만 세금계산서.', {'거래처': ['쿠팡(주)', '네이버파이낸셜(주)']})
    b.trap(b.loc('T02') + ' (상품매출 −8,000,000, 쿠팡(주))', '매출이 음수로 기장됨', '펌프 불량 리콜에 따른 반품(매출환입)으로, 음수 매출·부가세 차감이 정상. 6월 쿠팡 정산금도 그만큼 줄어듦.', {'거래처': ['쿠팡(주)']})
    b.trap(b.loc('T03') + ' (상품/부가세대급금, 인천세관)', '매입매출장 공급가 7천여만 원인데 장부상 지급액은 관세·부가세 1천여만 원뿐, 거래처가 세관',
           '수입세금계산서는 세관장이 과세표준(물품가+관세)으로 발급. 물품대금은 9/10 해외송금(선급금)으로 따로 지급했고 9/25 상품으로 대체됨. 매입세액 공제 정상.', {'거래처': ['인천세관']})
    b.trap(b.loc('T04') + ' 외 분기별 (잡이익, 고용노동부)', '대규모 입금이 매출이 아닌 잡이익으로, 부가세 없이 처리됨',
           '청년일자리도약장려금(고용지원금)은 재화·용역 공급 대가가 아니므로 부가세 과세대상이 아니며 영업외수익(잡이익) 처리가 일반적.', {'거래처': ['고용노동부 서울동부고용센터']})
    ev = {'bank': [(BANK, '국민', '254601-04-338812', '통장거래내역_국민은행')], 'card': [(CARD, '현대', '4512-****-****-8830', '법인카드승인내역_현대카드')],
          'hometax': ['매입'], 'extra': [write_stock]}
    return b, IND, ev


def write_stock(b, ed):
    from openpyxl import Workbook
    R = random.Random(303)
    items = ['수분 크림 50ml', '비타C 세럼 30ml', '시카 토너 200ml', '선크림 SPF50 50ml', '클렌징폼 150ml', '앰플 마스크팩 10매', '립밤 4.5g',
             '아이크림 25ml', '톤업 선베이스 40ml', '바디로션 300ml', '헤어에센스 100ml', '미스트 120ml', '포어 패드 70매', '수딩젤 300ml',
             '핸드크림 50ml 3입', '클렌징오일 200ml', '단상자(부자재)', '펌프 용기(부자재)']
    w = [R.uniform(0.5, 1.5) for _ in items]
    vals = [int(INV_COUNT_END * x / sum(w) // 1000 * 1000) for x in w]
    vals[0] += INV_COUNT_END - sum(vals)
    wb = Workbook()
    ws = wb.active
    ws.title = '실사표'
    ws.append(['2025년 기말 재고실사표 (실사일 2025-12-31, 3PL 빠른풀필먼트 이천센터)'])
    ws.append(['품목코드', '품목명', '단위', '전산수량', '실사수량', '차이', '단가', '실사금액', '비고'])
    tot = 0
    for i, (it, v) in enumerate(zip(items, vals)):
        unit = R.choice([3200, 4100, 5200, 6100, 7400, 8900, 350, 520]) if '부자재' not in it else R.choice([180, 260])
        q = max(1, v // unit)
        amt = v
        sys_q = q + (R.randint(50, 900) if i in (1, 3, 5, 7, 11) else 0)
        note = '유통기한 경과 폐기' if i in (1, 5, 11) else ('파손' if i in (3, 7) else '')
        ws.append([f'LM-{1001 + i}', it, 'EA', sys_q, q, q - sys_q, round(amt / q, 1), amt, note])
        tot += amt
    ws.append(['', '합계', '', '', '', '', '', tot, ''])
    ws.append(['※ 실사금액 = 실사수량 × 이동평균단가. 실사 입회: 재무팀 박소윤, 3PL 담당 김현수'])
    wb.save(os.path.join(ed, f'{b.name}_기말재고실사표_2025_v1.0.xlsx'))
