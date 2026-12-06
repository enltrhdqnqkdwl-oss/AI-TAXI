# -*- coding: utf-8 -*-
"""C05 (주)도담에프앤비 — 카페 프랜차이즈 가맹점 2곳(강남점·판교점) 운영"""
from engine import *

NAME = '(주)도담에프앤비'
IND = '카페 프랜차이즈 가맹점 운영(2개 매장)'
BANK = '하나은행'
CARD = '롯데카드'
TAXO = '서초세무서'
GU = '서초구청'
HQ = '(주)빈스토리코리아'
CEO = '대표이사 정다솜'
STORES = {'강남점': 105_000_000, '판교점': 75_000_000}
INV_END = 9_850_000


def build():
    b = Book('C05', NAME, 20251205)
    R = b.R
    b.bizno_col = True
    b.A(153, '원재료', '자산'); b.A(401, '상품매출', '수익'); b.A(451, '상품매출원가', '비용')
    b.A(208, '차량운반구', '자산'); b.A(209, '감가상각누계액', '자산')
    b.A(212, '비품', '자산'); b.A(213, '감가상각누계액', '자산'); b.A(216, '시설장치', '자산'); b.A(217, '감가상각누계액', '자산')
    b.info = {'상호': NAME, '사업자번호': '389-88-01742', '대표자': '정다솜', '업태': '숙박 및 음식점업', '종목': '커피전문점(빈스토리 커피 가맹점)',
              '회계기간': '2025-01-01 ~ 2025-12-31', '결산일': '2025-12-31', '결산 단계': '결산 후', '퇴직연금 유형': 'DC',
              '중소기업 여부': True, '상시근로자수': 30, '부가세 과세유형': '일반과세자', '사업장': ['강남점(서울 서초구 강남대로)', '판교점(성남시 분당구 판교역로) — 종사업장'],
              '주거래은행': '하나은행(391-910087-55204)', '법인카드': '롯데카드', '가맹본부': HQ, '업무용 차량': '레이(경차, 배달·자재 운반용)'}
    for a in ['국민연금공단', '국민건강보험공단', '근로복지공단']:
        b.P(a, '관공서')
    b.P(TAXO, '관공서'); b.P(GU, '관공서'); b.P(BANK, '금융기관'); b.P(CARD, '카드사'); b.P(CEO, '개인')
    for st in STORES:
        b.P(f'카드매출({st})', '카드사', bizno='')
    for v in [HQ, '(주)브레드앤코', '(주)한빛유업대리점', '강남대로빌딩(주)', '(주)판교테크원', '한국전력공사', '(주)서울도시가스', '(주)경기에너지',
              '(주)케이티', '(주)세이프캡스', '세무법인 하랑']:
        b.P(v, '매입처')
    b.P('서울특별시 상수도사업본부', '관공서', bizno=''); b.P('성남시 수도사업소', '관공서', bizno='')
    b.P('김태오', '개인')

    # ---------- 직원 ----------
    emps = []
    ft = [('정다솜', 6_000_000, '본부'), ('이수아', 3_600_000, '강남점'), ('박건우', 3_600_000, '판교점'), ('최윤서', 3_000_000, '강남점'),
          ('한도진', 3_000_000, '판교점'), ('김가온', 2_900_000, '본부')]
    for i, (n, bs, t) in enumerate(ft):
        emps.append({'id': f'F{i + 1:02d}', 'name': n, 'dept': '판관', 'team': t, 'base': bs})
    pt_names = ['강하은', '윤서진', '임도윤', '오지안', '서예준', '조하린', '신우주', '황보미', '배소율', '전시우', '구나연', '남궁별',
                '문채아', '유다현', '허지율', '노은호', '심가람', '변서연', '하윤슬', '추민서', '석예솔', '마준혁', '탁수빈', '편아린', '어지민', '육태린']
    for i, n in enumerate(pt_names):
        e = {'id': f'P{i + 1:02d}', 'name': n, 'dept': '판관', 'team': '강남점' if i % 2 == 0 else '판교점', 'base': R.choice([980_000, 1_080_000, 1_160_000, 1_240_000, 1_320_000, 1_420_000]), 'meal': 0}
        if i == 22:
            e['end'] = 4
        if i == 23:
            e['end'] = 8
        if i == 24:
            e['start'] = 5
        if i == 25:
            e['start'] = 9
        emps.append(e)
    pt_rng = random.Random(55)
    fac = {(e['id'], m): (pt_rng.uniform(0.85, 1.15) if e['id'].startswith('P') else 1.0) for e in emps for m in range(0, 13)}

    def base_fn(e, m):
        return int(e['base'] * fac[(e['id'], m)] // 10 * 10)

    codes = {'판관': {'급여': 801, '상여': 803}}
    ecodes = {'판관': {'np': 817, 'hi': 811, 'ei': 821}}

    # ---------- 기초 ----------
    b.OB(101, 1_800_000)
    b.OB(103, 160_000_000, 0, BANK)
    b.OB(120, 7_540_000, 0, '카드매출(강남점)'); b.OB(120, 5_210_000, 0, '카드매출(판교점)')
    b.OB(153, 9_200_000)
    assets = [{'name': '강남점 인테리어(2021.03)', 'code': 216, 'cost': 120_000_000, 'acq': dt.date(2021, 3, 1), 'life': 5},
              {'name': '판교점 인테리어(2023.02)', 'code': 216, 'cost': 135_000_000, 'acq': dt.date(2023, 2, 1), 'life': 5},
              {'name': '강남점 에스프레소머신(구형, 2021.03)', 'code': 212, 'cost': 18_000_000, 'acq': dt.date(2021, 3, 1), 'life': 5},
              {'name': '강남점 제빙기·냉장설비(2021.03)', 'code': 212, 'cost': 15_000_000, 'acq': dt.date(2021, 3, 1), 'life': 5},
              {'name': '판교점 커피머신·주방집기(2023.02)', 'code': 212, 'cost': 38_000_000, 'acq': dt.date(2023, 2, 1), 'life': 5},
              {'name': '레이 경차(2022.07)', 'code': 208, 'cost': 14_000_000, 'acq': dt.date(2022, 7, 1), 'life': 5},
              {'name': '강남점 에스프레소머신(신형, 2025.06)', 'code': 212, 'cost': 24_000_000, 'acq': D(6, 25), 'life': 5, 'new': True}]
    for a in assets:
        a['accum0'] = 0 if a.get('new') else opening_accum(a['cost'], a['acq'], a['life'])
        if not a.get('new'):
            b.OB(a['code'], a['cost']); b.OB(a['code'] + 1, 0, a['accum0'])
    b.OB(962, 100_000_000, 0, '강남대로빌딩(주)'); b.OB(962, 80_000_000, 0, '(주)판교테크원')
    open_ap = {HQ: 38_420_000, '(주)브레드앤코': 6_930_000, '(주)한빛유업대리점': 4_380_000}
    for k, v in open_ap.items():
        b.OB(251, 0, v, k)
    open_card = 3_184_500
    b.OB(253, 0, open_card, CARD)
    b.OB(261, 0, 16_480_000, TAXO); b.OB(261, 0, 6_900_000, TAXO); b.OB(261, 0, 690_000, GU)
    b.OB(293, 0, 150_000_000, BANK)
    b.OB(331, 0, 50_000_000)

    # ---------- 급여 ----------
    e4 = {}

    def hook(m, lines):
        if m != 11:
            return None
        new = [list(l) for l in lines]
        g = new[0][1]
        s = str(g)
        k = 2
        while s[k] == s[k + 1]:
            k += 1
        typo = int(s[:k] + s[k + 1] + s[k] + s[k + 2:])
        d = g - typo
        new[0][1] = typo
        new[-1][2] -= d
        e4['g'] = g; e4['typo'] = typo; e4['d'] = d
        return [tuple(l) for l in new]

    allrecs, wh_open = run_payroll(b, emps, BANK, codes, ecodes, ia=0.009, payday=25, accrue_dec_er=False, ledger_hook=hook, base_fn=base_fn, taxo=TAXO, gu=GU)
    for e in b.entries:
        if e['date'] == bday_back(D(11, 25)) and e['lines'][0][0] == 801:
            b.tags['E04'] = e
    for m in range(1, 13):
        c = int(sum(r['기본급'] + r['식대'] for r in allrecs[m]) / 12 // 1000 * 1000)
        b.je(bday_back(EOM(m)), [L(806, c, 0, BANK, f'{m}월 DC형 퇴직연금 부담금'), L(103, 0, c, BANK, 'DC 퇴직연금')])

    # ---------- 매출 ----------
    mondays = [D(1, 6) + dt.timedelta(7 * i) for i in range(52)]
    cash_wk = defaultdict(int)
    sup_m = defaultdict(lambda: defaultdict(int))
    e7 = None
    for st, mon in STORES.items():
        for d in mondays:
            if d.year != Y:
                continue
            m = d.month
            f = (0.9 if m in (1, 2) else 1.08 if m in (7, 8) else 1.0) * R.uniform(0.9, 1.1)
            gross = r10(mon * 12 / 52 * f)
            if d == D(12, 29):
                gross = r10(gross * 1.0)
            cardg = r10(gross * R.uniform(0.83, 0.87))
            hg = r10(gross * R.uniform(0.07, 0.09))
            gg = gross - cardg - hg
            for amt, typ, dr, p in [(cardg, '카과', 120, f'카드매출({st})'), (hg, '현과', 101, ''), (gg, '건별', 101, '')]:
                sup = int(round(amt / 1.1)); v = amt - sup
                lab = {'카과': '신용카드', '현과': '현금영수증', '건별': '현금(영수증 미발행)'}[typ]
                b.je(d, [L(dr, amt, 0, p, f'{st} 주간 매출({lab})'), L(401, 0, sup, '', f'{st} 매출'), L(255, 0, v, '', f'{st} 매출')],
                     vat={'kind': '매출', 'partner': f'{st} 고객', 'supply': sup, 'vat': v, 'type': typ, 'memo': f'{st} {lab} 매출'})
                sup_m[st][m] += sup
            fee = int(cardg * 0.016)
            sd = d + dt.timedelta(3)
            if sd.year == Y:
              b.je(bday(sd), [L(103, cardg - fee, 0, BANK, f'{st} 카드매출 입금'), L(831, fee, 0, f'카드매출({st})', '카드 가맹점수수료'),
                                             L(120, 0, cardg, f'카드매출({st})', '카드매출 정산')])
            dd = bday(d + dt.timedelta(1))
            cash = hg + gg - R.choice([0, 0, 10_000, 20_000])
            if st == '강남점' and dd == D(3, 11):
                b.je(dd, [L(101, cash, 0, '', f'{st} 현금매출 입금'), L(103, 0, cash, BANK, f'{st} 현금매출 입금')], tag='E07',
                     bank_true=[(dd, cash, f'{st} 현금입금', '이체')])
                e7 = cash
            else:
                b.je(dd, [L(103, cash, 0, BANK, f'{st} 현금매출 입금'), L(101, 0, cash, '', f'{st} 현금매출 입금')])
    # 기초 카드미수 회수
    b.je(bday(D(1, 2)), [L(103, 7_540_000 - 120_640, 0, BANK, '강남점 카드매출 입금'), L(831, 120_640, 0, '카드매출(강남점)', '카드 가맹점수수료'), L(120, 0, 7_540_000, '카드매출(강남점)', '카드매출 정산')])
    b.je(bday(D(1, 2)), [L(103, 5_210_000 - 83_360, 0, BANK, '판교점 카드매출 입금'), L(831, 83_360, 0, '카드매출(판교점)', '카드 가맹점수수료'), L(120, 0, 5_210_000, '카드매출(판교점)', '카드매출 정산')])

    # ---------- 매입 ----------
    true_ap = defaultdict(int)
    for k, v in open_ap.items():
        true_ap[(k, 0)] += v
    milk_free = defaultdict(int)
    for st in STORES:
        for d in mondays:
            if d.year != Y:
                continue
            tue = d + dt.timedelta(1)
            m = tue.month
            if tue.year != Y:
                continue
            wk_sup = STORES[st] * 12 / 52 / 1.1
            if tue == D(12, 23):
                continue
            sup = r1000(wk_sup * R.uniform(0.19, 0.23))
            purchase(b, tue, HQ, sup, 153, f'원재료(원두·시럽·컵) 매입({st})')
            true_ap[(HQ, m)] += sup + vat10(sup)
        for d in mondays[::2]:
            th = d + dt.timedelta(3)
            if th.year != Y:
                continue
            sup = r1000(STORES[st] * 12 / 26 / 1.1 * R.uniform(0.045, 0.055))
            purchase(b, th, '(주)브레드앤코', sup, 153, f'베이커리 매입({st})')
            true_ap[('(주)브레드앤코', th.month)] += sup + vat10(sup)
        for m in range(1, 13):
            sup = r1000(STORES[st] / 1.1 * R.uniform(0.035, 0.042))
            if st == '판교점' and m == 11:
                purchase(b, EOM(m), '(주)한빛유업대리점', sup, 153, f'{m}월 우유·생크림 매입({st})', tag='E03')
                e3 = sup
            else:
                e = purchase(b, EOM(m), '(주)한빛유업대리점', sup, 153, f'{m}월 우유·생크림 매입({st}) — 계산서', vtype='면세', ti=False)
                if st == '강남점' and m == 1:
                    b.tags['T01'] = e
            milk_free[m] += sup if not (st == '판교점' and m == 11) else 0
            true_ap[('(주)한빛유업대리점', m)] += sup
    # T03: 12/26 연말 정기발주 두 매장 동일금액
    for st in STORES:
        purchase(b, D(12, 26), HQ, 4_850_000, 153, f'원재료 연말 정기발주({st})', tag=f'T03_{st}')
    # 로열티·광고분담금 (월말 세금계산서)
    for m in range(1, 13):
        tot_sup = sum(sup_m[st][m] for st in STORES)
        roy = int(tot_sup * 0.03 // 10 * 10); adv = int(tot_sup * 0.01 // 10 * 10)
        v = vat10(roy + adv)
        b.je(EOM(m), [L(831, roy, 0, HQ, f'{m}월 가맹 로열티(매출 3%)'), L(833, adv, 0, HQ, f'{m}월 광고분담금(매출 1%)'), L(135, v, 0, HQ, f'{m}월 로열티·광고분담금'),
                      L(251, 0, roy + adv + v, HQ, f'{m}월 로열티·광고분담금')],
             vat={'kind': '매입', 'partner': HQ, 'supply': roy + adv, 'vat': v, 'type': '과세', 'memo': f'{m}월 로열티·광고분담금'})
        true_ap[(HQ, m)] += roy + adv + v
    # 신형 머신
    purchase(b, D(6, 25), HQ, 24_000_000, 212, '강남점 에스프레소머신 교체(신형)', pay_code=253)
    for (v, m), tot in sorted(true_ap.items(), key=lambda x: x[0][1]):
        if m == 12:
            continue
        b.je(bday(D(m + 1, 10)), [L(251, tot, 0, v, f'{"24년 12월" if m == 0 else str(m) + "월"} 매입대금 지급'), L(103, 0, tot, BANK, strip_corp(v))])
    b.je(D(7, 10), [L(253, 26_400_000, 0, HQ, '신형 에스프레소머신 대금'), L(103, 0, 26_400_000, BANK, '빈스토리코리아')])

    # ---------- 고정비 ----------
    for m in range(1, 13):
        purchase(b, bday(D(m, 1)), '강남대로빌딩(주)', 9_500_000, 819, f'{m}월 강남점 임차료', pay_code=103, pay_partner=BANK)
        for st, (gas, water) in {'강남점': ('(주)서울도시가스', '서울특별시 상수도사업본부'), '판교점': ('(주)경기에너지', '성남시 수도사업소')}.items():
            k = 1.0 if st == '강남점' else 0.75
            purchase(b, bday_back(D(m, 20)), '한국전력공사', r10(R.uniform(1_900_000, 2_300_000) * k * (1.3 if m in (7, 8) else 1)), 815, f'{m}월 전기요금({st})', pay_code=103, pay_partner=BANK)
            purchase(b, bday_back(D(m, 22)), gas, r10(R.uniform(260_000, 380_000) * k * (1.5 if m in (1, 2, 12) else 1)), 815, f'{m}월 도시가스({st})', pay_code=103, pay_partner=BANK)
            wv = r10(R.uniform(150_000, 230_000) * k)
            b.je(bday_back(D(m, 24)), [L(815, wv, 0, water, f'{m}월 수도요금({st})'), L(103, 0, wv, BANK, f'수도요금({st})')])
            purchase(b, bday_back(D(m, 25)), '(주)케이티', r10(R.uniform(88_000, 99_000)), 814, f'{m}월 인터넷·POS회선({st})', pay_code=103, pay_partner=BANK)
            purchase(b, bday_back(D(m, 26)), '(주)세이프캡스', 132_000, 831, f'{m}월 무인경비({st})', pay_code=103, pay_partner=BANK)
        purchase(b, bday(D(m, 10)), '세무법인 하랑', 400_000, 831, f'{m}월 기장료', pay_code=103, pay_partner=BANK)
        b.je(bday_back(D(m, 25)), [L(931, 593_750, 0, BANK, f'{m}월 운전자금대출 이자(1.5억, 4.75%, 만기 2027.12.20)'), L(103, 0, 593_750, BANK, '대출이자')])
        b.je(bday_back(EOM(m)), [L(831, 9_000, 0, BANK, '이체수수료'), L(103, 0, 9_000, BANK, '수수료')])
    for d, memo in [(D(1, 2), '2025년 1~3월분'), (D(4, 1), '2025년 4~6월분'), (D(7, 1), '2025년 7~9월분'), (D(10, 1), '2025년 10~12월분')]:
        purchase(b, bday(d), '(주)판교테크원', 23_400_000, 819, f'판교점 임차료 {memo}(분기 선지급)', pay_code=103, pay_partner=BANK)
    purchase(b, D(12, 22), '(주)판교테크원', 23_400_000, 819, '판교점 임차료 2026년 1~3월분(분기 선지급, 임대인 요청 조기지급)', pay_code=103, pay_partner=BANK, tag='E01')
    purchase(b, D(3, 25), '세무법인 하랑', 1_800_000, 831, '2024 법인세 조정료', pay_code=103, pay_partner=BANK)
    # E05 강사료 (원천징수는 했으나 신고 누락)
    b.je(D(8, 22), [L(834, 1_000_000, 0, '김태오', '바리스타 교육 외부강사료(사업소득)'), L(254, 0, 30_000, TAXO, '김태오 사업소득세 3% 예수'),
                    L(254, 0, 3_000, GU, '김태오 지방소득세 0.3% 예수'), L(103, 0, 967_000, BANK, '김태오 강사료')], tag='E05')
    b.wh_true[8]['A25'] = [1, 1_000_000, 30_000]
    b.wh_reported_adj[8]['A25'] = [-1, -1_000_000, -30_000]
    # E06 통장에만 있는 대표 이체
    b.bank_extra.append({'date': D(9, 30), 'amt': -3_000_000, 'cp': '정다솜', 'kind': '이체', 'bank': BANK})
    # E09 구형 머신 매각
    b.je(D(6, 20), [L(103, 3_300_000, 0, BANK, '강남점 구형 에스프레소머신 중고 매각대금'), L(930, 0, 3_300_000, '', '중고 커피머신 매각')], tag='E09')
    for m in (3, 6, 9, 12):
        g = r10(R.uniform(90_000, 160_000))
        wh = t10(g * 0.14) + t10(g * 0.014)
        b.je(bday(D(m, 21)), [L(103, g - wh, 0, BANK, '보통예금 결산이자'), L(136, wh, 0, BANK, '이자소득 원천징수'), L(901, 0, g, BANK, '예금이자')])
    b.je(bday(D(1, 25)), [L(261, 16_480_000, 0, TAXO, '2024 2기 확정 부가세'), L(103, 0, 16_480_000, BANK, '부가세')])
    b.je(D(3, 31), [L(261, 6_900_000, 0, TAXO, '2024 법인세'), L(103, 0, 6_900_000, BANK, '법인세')])
    b.je(D(4, 30), [L(261, 690_000, 0, GU, '2024 법인지방소득세'), L(103, 0, 690_000, BANK, '지방소득세')])
    b.je(bday(D(8, 31)), [L(136, 3_450_000, 0, TAXO, '법인세 중간예납'), L(103, 0, 3_450_000, BANK, '중간예납')])
    for m, amt, what in [(6, 65_000, '레이 자동차세(1기)'), (12, 65_000, '레이 자동차세(2기)'), (8, 62_500, '주민세(사업소분) 강남점'), (8, 62_500, '주민세(사업소분) 판교점')]:
        b.je(bday(D(m, 16)), [L(817, amt, 0, GU, what), L(103, 0, amt, BANK, what)])

    # ---------- 카드 ----------
    for m in range(1, 13):
        last = calendar.monthrange(Y, m)[1]
        for _ in range(R.randint(3, 5)):
            st = R.choice(list(STORES))
            card_use(b, D(m, R.randint(1, last)), R.choice(['다이소 강남역점', '다이소 판교점', '쿠팡']), r10(R.uniform(20_000, 150_000)), 830, CARD, f'매장 소모품({st})')
        for _ in range(R.randint(3, 4)):
            card_use(b, D(m, R.randint(1, last)), R.choice(['GS칼텍스 판교', 'SK에너지 서초']), r10(R.uniform(35_000, 60_000)), 822, CARD, '레이 주유(배달·자재 운반)', tag=('T02' if m == 1 and 'T02' not in b.tags else None))
        for _ in range(R.randint(2, 3)):
            card_use(b, D(m, R.randint(1, last)), R.choice(['김밥천국 강남', '판교 국밥', '맘스터치 판교']), r10(R.uniform(40_000, 120_000)), 811, CARD, '직원 식대')
        if R.random() < 0.4:
            card_use(b, D(m, R.randint(1, last)), '커피머신 AS센터 라마르조꼬', r10(R.uniform(150_000, 450_000)), 820, CARD, '커피머신 수리')
        if m >= 7:
            card_use(b, D(m, R.randint(5, 25)), 'SK에너지 서초', r10(R.uniform(110_000, 170_000)), 822, CARD, '그랜저 주유', tag=f'E08_{m}')
    card_payments(b, CARD, BANK, 14, open_card)

    # ---------- 결산 ----------
    pay_withholding(b, BANK, TAXO, GU, wh_open)

    def deem(q, qe):
        months = range(3 * q - 2, 3 * q + 1)
        base = sum(milk_free[m] for m in months)
        amt = int(base * 6 / 106)
        b.je(qe, [L(135, amt, 0, '', f'{q}분기 의제매입세액 공제(면세 우유·생크림 {base:,} × 6/106)'), L(153, 0, amt, '', '의제매입세액 원재료 차감')], order=4,
             tag=('T01b' if q == 1 else None))
    vat_settle(b, BANK, TAXO, deem_fn=deem)
    det = depreciation(b, assets, {'판관': 818})
    cogs = b.bal(153) - INV_END
    b.je(D(12, 31), [L(451, cogs, 0, '', f'매출원가 대체(기말 원재료 실사 {INV_END:,})'), L(153, 0, cogs, '', '원재료 대체')], order=4)
    corp_tax(b, TAXO, GU)
    b.finalize()

    # ---------- 정답 ----------
    b.err('결산정리 누락', '선급비용 미계상(임차료 선지급)', b.loc('E01') + ' (지급임차료, (주)판교테크원)',
          '12/22 지급한 판교점 2026년 1~3월분 임차료 23,400,000원을 당기 지급임차료로 처리. 차기 귀속분으로 선급비용 대상(연간 임차료가 15개월분 계상됨).',
          23_400_000, '(차) 선급비용 23,400,000 / (대) 지급임차료 23,400,000', '장부만', '상', {'계정': ['지급임차료', '선급비용'], '거래처': ['(주)판교테크원']})
    er12 = sum(r[k] for r in allrecs[12] for k in ('er_np', 'er_hi', 'er_ltc', 'er_ei', 'er_ia'))
    b.err('결산정리 누락', '12월분 4대보험 회사부담분 미지급 계상 누락', '계정 미지급비용 / 복리후생비·세금과공과·보험료 (12월분)',
          f'4대보험 회사부담분은 다음 달 10일 납부 시 비용 처리하는데, 기초에는 2024년 12월분을 미지급비용으로 계상(1/10 정리)했으면서 2025년 12월분 {er12:,}원은 결산 때 계상하지 않음(비용 11개월분).',
          er12, f'(차) 세금과공과(국민연금)·복리후생비(건강·장기요양)·보험료(고용·산재) {er12:,} / (대) 미지급비용 {er12:,}', '장부만', '중', {'계정': ['미지급비용']})
    b.err('세무', '면세 매입(우유) 매입세액 공제', b.loc('E03') + ' (원재료/부가세대급금, (주)한빛유업대리점)',
          f'11월 판교점 우유·생크림 계산서(면세) 공급가 {e3:,}원을 과세로 입력해 부가세 {vat10(e3):,}원을 매입세액공제. 다른 달은 모두 면세(의제매입세액 대상)로 처리. 실제 지급액은 공급가만이어서 외상매입금에 같은 금액이 남음.',
          vat10(e3), f'(차) 외상매입금(한빛유업대리점) {vat10(e3):,} / (대) 부가세대급금 {vat10(e3):,}, 매입매출장 유형 "면세"로 정정 후 의제매입세액(6/106) 재계산 — 부가세 수정신고', '장부만', '중',
          {'거래처': ['(주)한빛유업대리점'], '계정': ['부가세대급금']})
    dd = e4['d']
    if dd > 0:
        t4 = f'보통예금 출금도 {dd:,}원 적게 기장'
        f4 = f'(차) 급여 {dd:,} / (대) 보통예금 {dd:,}'
    else:
        t4 = f'보통예금 출금도 {-dd:,}원 많게 기장'
        f4 = f'(차) 보통예금 {-dd:,} / (대) 급여 {-dd:,}'
    b.err('증빙 대사', '급여 금액 입력 오류(급여대장 불일치)', b.loc('E04') + ' (급여/보통예금, 11월 급여)',
          f'11월 급여대장 지급합계 {e4["g"]:,}원인데 장부 급여는 {e4["typo"]:,}원(숫자 전치)이고 {t4}. 통장 실제 이체액(급여대장 차인지급액 합계)과 다름.',
          abs(dd), f4, '증빙 필요', '하', {'계정': ['급여', '보통예금']})
    b.err('증빙 대사', '원천세 신고 누락(사업소득)', b.loc('E05') + ' (예수금, 김태오 강사료)',
          '8/22 외부강사료 1,000,000원에서 사업소득세 33,000원(소득세 30,000·지방세 3,000)을 예수했으나 원천세 신고내역 8월분에 사업소득(A25)이 없고 납부도 안 됨. 예수금이 기말까지 남음.',
          33_000, '원천세 기한후 신고·납부(가산세 포함): (차) 예수금 33,000 / (대) 보통예금 33,000, 사업소득 지급명세서 제출', '증빙 필요', '중', {'거래처': ['김태오'], '계정': ['예수금']})
    b.err('증빙 대사', '통장 출금 미기장(대표 이체)', '통장 2025-09-30 출금 3,000,000 (받는분 정다솜) / 계정 보통예금·가지급금',
          '하나은행 통장 9/30 대표이사 개인 앞 이체 3,000,000원이 장부에 없음. 장부 보통예금 잔액이 통장보다 많음.',
          3_000_000, '(차) 가지급금(대표이사 정다솜) 3,000,000 / (대) 보통예금 3,000,000 — 인정이자 검토', '증빙 필요', '중', {'계정': ['보통예금', '가지급금']})
    b.err('기록 오류', '차변·대변 반대 기장(현금 입금)', b.loc('E07') + ' (현금/보통예금, 강남점 현금매출 입금)',
          f'3/11 강남점 현금매출 {e7:,}원 은행 입금을 (차) 현금 / (대) 보통예금으로 반대로 기장. 통장에는 입금으로 찍혀 있음. 현금 시재가 {e7 * 2:,}원 과대, 보통예금 과소.',
          e7 * 2, f'(차) 보통예금 {e7 * 2:,} / (대) 현금 {e7 * 2:,}', '증빙 필요', '중', {'계정': ['현금', '보통예금']})
    e8_tot = sum(b.tags[f'E08_{m}']['vat']['vat'] for m in range(7, 13))
    b.err('세무', '비영업용 승용차 유류비 매입세액 공제', ', '.join(b.loc(f'E08_{m}') for m in range(7, 13)) + ' (차량유지비/부가세대급금)',
          f'회사 보유 차량은 레이(경차)뿐인데 7~12월 "그랜저 주유" 6건의 부가세 {e8_tot:,}원을 공제. 그랜저(배기량 1,000cc 초과 승용차) 관련 유류비는 매입세액 불공제이며 법인 소유가 아니면 업무무관 비용.',
          e8_tot, f'(차) 차량유지비(또는 가지급금) {e8_tot:,} / (대) 부가세대급금 {e8_tot:,} — 부가세 수정신고, 업무무관 여부 확인', '장부만', '하', {'계정': ['차량유지비', '부가세대급금']})
    old = [a for a in assets if a['name'].startswith('강남점 에스프레소머신(구형')][0]
    dep_full = det[old['name']]
    dep_6m = dep_2025(old['cost'], old['acq'], old['life'], old['accum0'], 6)
    book = old['cost'] - old['accum0'] - dep_6m
    gl = 3_000_000 - book
    acc_led = old['accum0'] + dep_full
    gl_txt = f'처분이익 {gl:,}원' if gl >= 0 else f'처분손실 {-gl:,}원'
    gl_line = f'유형자산처분이익 {gl:,}' if gl >= 0 else None
    fix = (f'(차) 잡이익 3,300,000, 감가상각누계액 {acc_led:,}' + ('' if gl >= 0 else f', 유형자산처분손실 {-gl:,}') +
           f' / (대) 비품 18,000,000, 부가세예수금 300,000, 감가상각비 {dep_full - dep_6m:,}' + (f', {gl_line}' if gl_line else '') +
           ' — 세금계산서 발급·부가세 수정신고')
    b.err('기록 오류', '유형자산 처분 회계처리 누락', b.loc('E09') + ' (잡이익, 강남점 구형 에스프레소머신)',
          f'6/20 구형 머신(취득 18,000,000) 매각대금 3,300,000원을 전액 잡이익 처리. 부가세 300,000원(과세 공급) 누락, 비품·감가상각누계액 미제거, 12/31 감가상각도 12개월분({dep_full:,}) 계상. 6월까지 상각 후 장부가 {book:,}원 기준 {gl_txt}.',
          3_300_000, fix, '장부만', '중', {'계정': ['잡이익', '비품']})
    b.trap(f"{b.loc('T01')} 외 우유·생크림 매입 / {b.loc('T01b')} 의제매입세액", '원재료 매입에 부가세가 없고, 분기말에 세금계산서 없이 부가세대급금이 생김',
           '우유·생크림은 면세 농축산물로 계산서 수취(부가세 없음)가 정상이며, 음식점업 법인은 면세 원재료 매입액의 6/106을 의제매입세액으로 공제받아 부가세대급금·원재료 차감 처리.', {'거래처': ['(주)한빛유업대리점']})
    b.trap(b.loc('T02') + ' 외 레이 주유 (차량유지비/부가세대급금)', '차량 유류비 매입세액을 공제받음(승용차 불공제 대상처럼 보임)',
           '레이는 배기량 1,000cc 미만 경차로 비영업용 소형승용차 범위에서 제외되어 유류비 매입세액 공제가 가능.', {'계정': ['차량유지비']})
    b.trap(f"{b.loc('T03_강남점')}, {b.loc('T03_판교점')} (원재료, {HQ})", '같은 날 같은 거래처에서 같은 금액 매입 2건 — 중복 입력처럼 보임',
           '강남점·판교점 각각의 연말 정기발주로 홈택스에 승인번호가 다른 세금계산서 2매가 있음(품목 적요에 매장 구분). 해당 주의 정기 주간발주는 없었음.', {'거래처': [HQ]})
    ev = {'bank': [(BANK, '하나', '391-910087-55204', '통장거래내역_하나은행')], 'hometax': ['매입'], 'payroll': 'B', 'wh': True}
    return b, IND, ev
