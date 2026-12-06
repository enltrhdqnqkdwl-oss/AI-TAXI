# -*- coding: utf-8 -*-
"""블라인드2 출제기 공통 엔진: 장부(분개장/매입매출장/계정/거래처/기초잔액) 생성과 증빙 엑셀 작성."""
import random, datetime as dt, calendar, json, os, re, zlib
from collections import OrderedDict, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font

Y = 2025


def D(m, d):
    return dt.date(Y, m, d)


def EOM(m):
    return dt.date(Y, m, calendar.monthrange(Y, m)[1])


HOL = {D(1, 1), D(1, 27), D(1, 28), D(1, 29), D(1, 30), D(3, 3), D(5, 5), D(5, 6), D(6, 3), D(6, 6),
       D(8, 15), D(10, 3), D(10, 6), D(10, 7), D(10, 8), D(10, 9), D(12, 25)}


def bday(d):
    x = d
    while x.weekday() >= 5 or x in HOL:
        x += dt.timedelta(1)
    if x.year != Y:
        x = d
        while x.weekday() >= 5 or x in HOL:
            x -= dt.timedelta(1)
    return x


def bday_back(d):
    x = d
    while x.weekday() >= 5 or x in HOL:
        x -= dt.timedelta(1)
    return x


def nextm(m, day):
    """m월의 다음 달 day일 (12월이면 None)"""
    if m == 12:
        return None
    return bday(D(m + 1, min(day, calendar.monthrange(Y, m + 1)[1])))


def t10(x):
    return int(x // 10 * 10)


def r10(x):
    return int(round(x / 10.0)) * 10


def r1000(x):
    return int(round(x / 1000.0)) * 1000


def vat10(s):
    return int(s // 10)


def L(code, dr=0, cr=0, p='', m=''):
    return (code, int(dr), int(cr), p or '', m or '')


def income_tax(t):
    if t <= 1_500_000:
        x = 0
    elif t <= 3_000_000:
        x = (t - 1_500_000) * 0.045
    elif t <= 5_000_000:
        x = 67_500 + (t - 3_000_000) * 0.10
    elif t <= 8_000_000:
        x = 267_500 + (t - 5_000_000) * 0.17
    else:
        x = 777_500 + (t - 8_000_000) * 0.25
    return t10(x)


BASE_ACCTS = [
    (101, '현금', '자산'), (103, '보통예금', '자산'), (108, '외상매출금', '자산'), (109, '대손충당금', '자산'),
    (116, '미수수익', '자산'), (120, '미수금', '자산'), (131, '선급금', '자산'), (133, '선급비용', '자산'),
    (134, '가지급금', '자산'), (135, '부가세대급금', '자산'), (136, '선납세금', '자산'),
    (962, '임차보증금', '자산'),
    (251, '외상매입금', '부채'), (253, '미지급금', '부채'), (254, '예수금', '부채'), (255, '부가세예수금', '부채'),
    (259, '선수금', '부채'), (260, '단기차입금', '부채'), (261, '미지급세금', '부채'), (262, '미지급비용', '부채'),
    (263, '선수수익', '부채'), (264, '유동성장기부채', '부채'), (293, '장기차입금', '부채'), (295, '퇴직급여충당부채', '부채'),
    (331, '자본금', '자본'), (375, '이월이익잉여금', '자본'),
    (801, '급여', '비용'), (803, '상여금', '비용'), (806, '퇴직급여', '비용'), (811, '복리후생비', '비용'),
    (812, '여비교통비', '비용'), (813, '기업업무추진비', '비용'), (814, '통신비', '비용'), (815, '수도광열비', '비용'),
    (817, '세금과공과', '비용'), (818, '감가상각비', '비용'), (819, '지급임차료', '비용'), (820, '수선비', '비용'),
    (821, '보험료', '비용'), (822, '차량유지비', '비용'), (824, '운반비', '비용'), (826, '도서인쇄비', '비용'),
    (830, '소모품비', '비용'), (831, '지급수수료', '비용'), (833, '광고선전비', '비용'), (834, '교육훈련비', '비용'),
    (835, '대손상각비', '비용'),
    (901, '이자수익', '수익'), (907, '외환차익', '수익'), (910, '외화환산이익', '수익'), (930, '잡이익', '수익'),
    (931, '이자비용', '비용'), (932, '외환차손', '비용'), (933, '기부금', '비용'), (935, '외화환산손실', '비용'),
    (970, '유형자산처분손실', '비용'), (914, '유형자산처분이익', '수익'), (980, '잡손실', '비용'),
    (998, '법인세등', '비용'),
]


def fake_bizno(R, kind='법인'):
    mid = R.choice([81, 86, 87, 88]) if kind == '법인' else R.choice([10, 13, 21, 25, 29])
    return f"{R.randint(101, 899)}-{mid:02d}-{R.randint(10000, 99999)}"


class Book:
    def __init__(s, code, name, seed):
        s.code = code
        s.name = name
        s.R = random.Random(seed)
        s.accts = OrderedDict()
        for c, n, k in BASE_ACCTS:
            s.accts[c] = (n, k)
        s.partners = OrderedDict()
        s.entries = []
        s.opening = []
        s.tags = {}
        s.errors = []
        s.traps = []
        s.refs = {}
        s.bank_extra = []      # 통장에만 있는 거래: dict(date, amt(+입금/-출금), cp, kind, bank)
        s.card_txns = []       # 카드사 이용내역(진실)
        s.hometax_extra = []   # 홈택스에만 있는 세금계산서
        s.info = {}
        s.bizno_col = False
        s.payroll_true = defaultdict(list)   # 귀속월 -> 사원별 급여 레코드(급여대장)
        s.payroll_paydate = {}
        s.wh_true = defaultdict(lambda: defaultdict(lambda: [0, 0, 0]))  # 지급월 -> 소득코드 -> [인원,총지급,소득세]
        s.wh_reported_adj = defaultdict(lambda: defaultdict(lambda: [0, 0, 0]))
        s.accum_wh = defaultdict(lambda: [0, 0])   # 지급월 -> [소득세, 지방소득세] (실제 신고·납부 기준)

    # ---------- 기본 ----------
    def A(s, code, name, cls):
        s.accts[code] = (name, cls)

    def P(s, name, cls='기타', bizno=None):
        if not name:
            return name
        if name not in s.partners:
            if bizno is None and cls in ('매출처', '매입처', '임대인', '금융기관', '카드사', '관공서', '기타'):
                bizno = fake_bizno(s.R, '법인' if ('(주)' in name or '주식회사' in name or '은행' in name or '카드' in name) else '개인')
            if cls == '개인':
                bizno = ''
            s.partners[name] = {'code': None, 'cls': cls, 'bizno': bizno or ''}
        return name

    def OB(s, code, dr=0, cr=0, p=''):
        assert code in s.accts, code
        if p:
            s.P(p)
        s.opening.append((code, p, int(dr), int(cr)))

    def je(s, date, lines, tag=None, vat=None, bank_true=None, order=0):
        assert date.year == Y, (date, lines)
        dr = sum(l[1] for l in lines)
        cr = sum(l[2] for l in lines)
        assert dr == cr, (date, dr, cr, lines)
        for l in lines:
            assert l[0] in s.accts, (l, s.code)
            if l[3]:
                s.P(l[3])
        e = {'date': date, 'lines': [list(l) for l in lines], 'tag': tag, 'vat': vat, 'seq': len(s.entries),
             'bank_true': bank_true, 'order': order}
        if vat:
            vat.setdefault('ti', vat.get('type') in ('과세', '영세', '불공', '수입'))
            if vat.get('partner'):
                s.P(vat['partner'])
        s.entries.append(e)
        if tag:
            assert tag not in s.tags, tag
            s.tags[tag] = e
        return e

    def bal(s, code, partner=None, upto=None, frm=None):
        b = 0
        if frm is None:
            for (c, p, dr, cr) in s.opening:
                if c == code and (partner is None or p == partner):
                    b += dr - cr
        for e in s.entries:
            if upto and e['date'] > upto:
                continue
            if frm and e['date'] < frm:
                continue
            for l in e['lines']:
                if l[0] == code and (partner is None or l[3] == partner):
                    b += l[1] - l[2]
        return b

    def partners_of(s, code):
        ps = []
        for (c, p, dr, cr) in s.opening:
            if c == code and p not in ps:
                ps.append(p)
        for e in s.entries:
            for l in e['lines']:
                if l[0] == code and l[3] not in ps:
                    ps.append(l[3])
        return ps

    def pretax(s):
        rev = exp = 0
        for e in s.entries:
            for l in e['lines']:
                k = s.accts[l[0]][1]
                if l[0] == 998:
                    continue
                if k == '수익':
                    rev += l[2] - l[1]
                elif k in ('비용', '제조원가'):
                    exp += l[1] - l[2]
        return rev - exp

    # ---------- 마무리 ----------
    def plug_equity(s):
        dr = sum(o[2] for o in s.opening)
        cr = sum(o[3] for o in s.opening)
        diff = dr - cr
        assert diff > 0, ('이익잉여금 음수', s.code, diff)
        s.OB(375, 0, diff, '')

    def finalize(s):
        if not any(o[0] == 375 for o in s.opening):
            s.plug_equity()
        s.entries.sort(key=lambda e: (e['date'], e['order'], e['seq']))
        cnt = defaultdict(int)
        for e in s.entries:
            cnt[e['date']] += 1
            e['no'] = 50000 + cnt[e['date']]
            e['loc'] = f"{e['date']:%m%d}-{e['no']}"
        for i, (n, v) in enumerate(s.partners.items()):
            v['code'] = f"{101 + i:05d}"

    def loc(s, tag):
        return '전표 ' + s.tags[tag]['loc']

    # ---------- 정답 ----------
    def err(s, cat, typ, where, desc, amt, fix, need, imp, refs=None):
        i = len(s.errors) + 1
        eid = f"{s.code}-E{i:02d}"
        s.errors.append(OrderedDict([('id', eid), ('범주', cat), ('유형', typ), ('위치', where), ('설명', desc),
                                     ('금액', int(amt)), ('바른 처리', fix), ('발견에 필요한 자료', need), ('실무 중요도', imp)]))
        s.refs[eid] = refs or {}

    def trap(s, where, look, why, refs=None):
        i = len(s.traps) + 1
        tid = f"{s.code}-T{i:02d}"
        s.traps.append(OrderedDict([('id', tid), ('위치', where), ('겉모습', look), ('정상인 이유', why)]))
        s.refs[tid] = refs or {}

    # ---------- 출력 ----------
    def write_ledger(s, path):
        wb = Workbook()
        ws = wb.active
        ws.title = '분개장'
        ws.append([f'회사명 : {s.name}'])
        ws.append([f'기간 : {Y}-01-01 ~ {Y}-12-31'])
        ws.append([])
        ws.append(['전표일자', '전표번호', '계정코드', '계정과목', '차변', '대변', '거래처', '적요'])
        for c in ws[4]:
            c.font = Font(bold=True)
        for e in s.entries:
            for l in e['lines']:
                ws.append([e['date'].strftime('%Y-%m-%d'), e['no'], l[0], s.accts[l[0]][0],
                           l[1] if l[1] else None, l[2] if l[2] else None, l[3] or None, l[4] or None])
        ws.column_dimensions['D'].width = 16
        ws.column_dimensions['G'].width = 22
        ws.column_dimensions['H'].width = 46
        ws2 = wb.create_sheet('매입매출장')
        ws2.append(['전표일자', '전표번호', '구분', '거래처', '공급가액', '부가세', '합계', '적요', '유형'])
        for e in s.entries:
            v = e['vat']
            if not v:
                continue
            ws2.append([e['date'].strftime('%Y-%m-%d'), e['no'], v['kind'], v['partner'], v['supply'], v['vat'],
                        v['supply'] + v['vat'], v.get('memo', ''), v['type']])
        ws3 = wb.create_sheet('계정과목')
        ws3.append(['계정코드', '계정과목', '구분'])
        for c in sorted(s.accts):
            ws3.append([c, s.accts[c][0], s.accts[c][1]])
        ws4 = wb.create_sheet('거래처')
        ws4.append(['거래처코드', '거래처명', '구분'] + (['사업자등록번호'] if s.bizno_col else []))
        for n, v in s.partners.items():
            ws4.append([v['code'], n, v['cls']] + ([v['bizno'] or None] if s.bizno_col else []))
        ws5 = wb.create_sheet('기초잔액')
        ws5.append([f'기초잔액 ({Y}-01-01)'])
        ws5.append(['계정코드', '계정과목', '거래처', '차변', '대변'])
        for (c, p, dr, cr) in sorted(s.opening, key=lambda o: o[0]):
            ws5.append([c, s.accts[c][0], p or None, dr or None, cr or None])
        wb.save(path)

    def write_info(s, path):
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(s.info, f, ensure_ascii=False, indent=2)

    def write_answer(s, path, industry):
        d = OrderedDict([('회사코드', s.code), ('상호', s.name), ('업종', industry), ('오류', s.errors), ('함정', s.traps)])
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(d, f, ensure_ascii=False, indent=2)


# =====================================================================
# 공통 업무 헬퍼
# =====================================================================
INS_KEYS = [('국민연금공단', ['국민연금'], ['er_np'], 'np'),
            ('국민건강보험공단', ['건강보험', '장기요양'], ['er_hi', 'er_ltc'], 'hi'),
            ('근로복지공단', ['고용보험'], ['er_ei', 'er_ia'], 'ei')]


def pay_calc(emp, m, bonus=0, base=None, ia_rate=0.007):
    base = emp['base'] if base is None else base
    meal = emp.get('meal', 200000)
    taxable = base + bonus
    r = OrderedDict()
    r['귀속월'] = m
    r['사원번호'] = emp['id']
    r['성명'] = emp['name']
    r['부서'] = emp.get('team', emp['dept'])
    r['dept'] = emp['dept']
    r['기본급'] = base
    r['식대'] = meal
    r['상여'] = bonus
    r['지급합계'] = base + meal + bonus
    r['국민연금'] = t10(base * 0.045)
    r['건강보험'] = t10(base * 0.03545)
    r['장기요양'] = t10(r['건강보험'] * 0.1295)
    r['고용보험'] = t10(taxable * 0.009)
    r['소득세'] = income_tax(taxable)
    r['지방소득세'] = t10(r['소득세'] * 0.1)
    r['공제합계'] = sum(r[k] for k in ('국민연금', '건강보험', '장기요양', '고용보험', '소득세', '지방소득세'))
    r['차인지급액'] = r['지급합계'] - r['공제합계']
    r['er_np'] = r['국민연금']
    r['er_hi'] = r['건강보험']
    r['er_ltc'] = r['장기요양']
    r['er_ei'] = t10(taxable * 0.0115)
    r['er_ia'] = t10(taxable * ia_rate)
    return r


def active(emps, m):
    return [e for e in emps if e.get('start', 1) <= m <= e.get('end', 12)]


def payroll_lines(recs, codes, memo, bank):
    lines = []
    for dept in ('원가', '판관'):
        rs = [r for r in recs if r['dept'] == dept]
        if not rs:
            continue
        g = sum(r['기본급'] + r['식대'] for r in rs)
        bo = sum(r['상여'] for r in rs)
        lab = codes.get('_lab', {}).get(dept, '')
        if g:
            lines.append(L(codes[dept]['급여'], g, 0, '', memo + lab))
        if bo:
            lines.append(L(codes[dept]['상여'], bo, 0, '', memo.replace('급여', '상여') + lab))
    for k, lab in [('국민연금', '국민연금'), ('건강보험', '건강보험'), ('장기요양', '장기요양보험'), ('고용보험', '고용보험'),
                   ('소득세', '근로소득세'), ('지방소득세', '지방소득세')]:
        v = sum(r[k] for r in recs)
        if v:
            lines.append(L(254, 0, v, codes.get('_p', {}).get(k, ''), f'{memo} {lab} 예수'))
    net = sum(r['차인지급액'] for r in recs)
    lines.append(L(103, 0, net, bank, memo))
    return lines


def ins_entries(b, date, recs, bank, ecodes, ym, accrued=False):
    for agency, ek, rk, kk in INS_KEYS:
        empv = sum(r[k] for r in recs for k in ek)
        lines = [L(254, empv, 0, agency, f'{ym} {agency.replace("공단", "")} 근로자부담분')]
        tot = empv
        for dept in ('원가', '판관'):
            rs = [r for r in recs if r['dept'] == dept]
            if not rs:
                continue
            erv = sum(r[k] for r in rs for k in rk)
            code = 262 if accrued else ecodes[dept][kk]
            memo = f'{ym} 회사부담분' + (' (미지급분 정리)' if accrued else '')
            lines.append(L(code, erv, 0, agency, memo))
            tot += erv
        lines.append(L(103, 0, tot, bank, f'{ym} {agency} 보험료 납부'))
        b.je(date, lines)


def ins_accrual_lines(recs, ecodes, ym):
    lines = []
    for agency, ek, rk, kk in INS_KEYS:
        tot = 0
        for dept in ('원가', '판관'):
            rs = [r for r in recs if r['dept'] == dept]
            if not rs:
                continue
            erv = sum(r[k] for r in rs for k in rk)
            lines.append(L(ecodes[dept][kk], erv, 0, agency, f'{ym} 4대보험 회사부담분 미지급 계상'))
            tot += erv
        lines.append(L(262, 0, tot, agency, f'{ym} 4대보험 회사부담분 미지급 계상'))
    return lines


def wh_pay(b, date, it, lt, bank, taxoffice, gu, ym):
    if it:
        b.je(date, [L(254, it, 0, taxoffice, f'{ym} 원천세(소득세) 납부'), L(103, 0, it, bank, f'{ym} 원천세 납부')])
    if lt:
        b.je(date, [L(254, lt, 0, gu, f'{ym} 지방소득세(특별징수) 납부'), L(103, 0, lt, bank, f'{ym} 지방소득세 납부')])


def card_use(b, date, merchant, total, code, card, memo, vat=True, ledger=True, statement=True, tag=None,
             partner_mode='merchant', overseas=False, biz='', vat_type='카과'):
    mp = merchant if partner_mode == 'merchant' else card
    e = None
    if ledger:
        if vat:
            sup = int(round(total / 1.1))
            v = total - sup
            lines = [L(code, sup, 0, mp, memo), L(135, v, 0, mp, memo), L(253, 0, total, card, memo)]
            e = b.je(date, lines, tag=tag, vat={'kind': '매입', 'partner': mp, 'supply': sup, 'vat': v, 'type': vat_type, 'memo': memo})
        else:
            e = b.je(date, [L(code, total, 0, mp, memo), L(253, 0, total, card, memo)], tag=tag)
    if statement:
        b.card_txns.append({'date': date, 'merchant': merchant, 'amount': int(total), 'card': card, 'overseas': overseas, 'biz': biz})
    return e


def card_payments(b, card, bank, day, opening_amt):
    if opening_amt:
        b.je(bday(D(1, day)), [L(253, opening_amt, 0, card, f'2024년 12월 {card} 이용대금 결제'), L(103, 0, opening_amt, bank, f'{card} 결제대금')])
    for m in range(1, 12):
        tot = sum(t['amount'] for t in b.card_txns if t['card'] == card and t['date'].month == m)
        if tot:
            b.je(nextm(m, day), [L(253, tot, 0, card, f'{m}월 {card} 이용대금 결제'), L(103, 0, tot, bank, f'{card} 결제대금')])


def purchase(b, date, partner, supply, code, memo, pay_code=251, vtype='과세', tag=None, vat=None, pay_partner=None, ti=True):
    v = vat10(supply) if vat is None else vat
    if vtype in ('면세',):
        v = 0
    if vtype == '불공':
        lines = [L(code, supply + v, 0, partner, memo), L(pay_code, 0, supply + v, pay_partner or partner, memo)]
    elif v:
        lines = [L(code, supply, 0, partner, memo), L(135, v, 0, partner, memo), L(pay_code, 0, supply + v, pay_partner or partner, memo)]
    else:
        lines = [L(code, supply, 0, partner, memo), L(pay_code, 0, supply, pay_partner or partner, memo)]
    return b.je(date, lines, tag=tag, vat={'kind': '매입', 'partner': partner, 'supply': supply, 'vat': v, 'type': vtype, 'memo': memo, 'ti': ti})


def sale(b, date, partner, supply, code, memo, ar_code=108, vtype='과세', tag=None, vat=None, ti=None, ar_partner=None):
    v = vat10(supply) if vat is None else vat
    if vtype in ('영세', '면세'):
        v = 0
    lines = [L(ar_code, supply + v, 0, ar_partner or partner, memo), L(code, 0, supply, partner, memo)]
    if v:
        lines.append(L(255, 0, v, partner, memo))
    vd = {'kind': '매출', 'partner': partner, 'supply': supply, 'vat': v, 'type': vtype, 'memo': memo}
    if ti is not None:
        vd['ti'] = ti
    return b.je(date, lines, tag=tag, vat=vd)


def vat_settle(b, bank, taxoffice, deem_fn=None, skip_pay=False):
    qs = [(D(3, 31), D(4, 25), 1), (D(6, 30), D(7, 25), 2), (D(9, 30), D(10, 25), 3), (D(12, 31), None, 4)]
    for qe, pay, q in qs:
        if deem_fn:
            deem_fn(q, qe)
        out = -b.bal(255, upto=qe)
        inp = b.bal(135, upto=qe)
        ecr = 10000 if q in (2, 4) else 0
        net = out - inp - ecr
        label = f'{"1기" if q <= 2 else "2기"} {"예정" if q in (1, 3) else "확정"}'
        lines = [L(255, out, 0, '', f'{label} 부가세 예수금 대체'), L(135, 0, inp, '', f'{label} 부가세 대급금 대체')]
        if ecr:
            lines.append(L(930, 0, ecr, '', '전자신고세액공제'))
        if net >= 0:
            lines.append(L(261, 0, net, taxoffice, f'{label} 부가세 납부세액'))
        else:
            lines.append(L(120, -net, 0, taxoffice, f'{label} 부가세 환급세액'))
        b.je(qe, lines, order=5)
        if pay and net > 0:
            b.je(bday(pay), [L(261, net, 0, taxoffice, f'{label} 부가세 납부'), L(103, 0, net, bank, '부가세 납부')])
        elif pay and net < 0:
            b.je(bday(pay + dt.timedelta(30)), [L(103, -net, 0, bank, '부가세 환급금 입금'), L(120, 0, -net, taxoffice, f'{label} 부가세 환급')])


def corp_tax(b, taxoffice, gu, extra_nondeduct=0):
    pre = b.pretax() + extra_nondeduct
    if pre <= 0:
        tax = 0
    elif pre <= 200_000_000:
        tax = pre * 0.09
    else:
        tax = 18_000_000 + (pre - 200_000_000) * 0.19
    tax = int(tax // 1000 * 1000)
    local = int(tax * 0.1 // 1000 * 1000)
    prepaid = b.bal(136)
    lines = [L(998, tax + local, 0, '', '2025 사업연도 법인세등 계상')]
    pay = tax + local - prepaid
    if pay >= 0:
        lines.append(L(136, 0, prepaid, '', '선납세금 대체'))
        if pay:
            lines.append(L(261, 0, tax - prepaid, taxoffice, '법인세 미지급분'))
            lines.append(L(261, 0, local, gu, '법인지방소득세 미지급분'))
    else:
        lines.append(L(136, 0, prepaid, '', '선납세금 대체'))
        lines.append(L(120, -pay, 0, taxoffice, '법인세 환급 예정'))
    b.je(D(12, 31), lines, order=9)
    return tax + local


def dep_months_2025(acq, disp=None):
    s = 1 if acq.year < Y else acq.month
    e = 12 if not disp else disp.month
    return max(0, e - s + 1)


def opening_accum(cost, acq, life):
    months = (2024 - acq.year) * 12 + (12 - acq.month + 1)
    return min(cost - 1000, int(cost / life * months / 12))


def dep_2025(cost, acq, life, accum, months):
    return max(0, min(cost - 1000 - accum, int(cost / life * months / 12)))


# =====================================================================
# 증빙 작성
# =====================================================================
def strip_corp(n):
    return n.replace('(주)', '').replace('주식회사', '').replace('㈜', '').strip()


def bank_kind(e, bank):
    others = [l for l in e['lines'] if not (l[0] == 103 and l[3] == bank)]
    codes = {l[0] for l in others}
    cp = next((l[3] for l in others if l[3] and l[0] not in (254,)), '') or next((l[3] for l in others if l[3]), '')
    memo = e['lines'][-1][4] or e['lines'][0][4]
    cp = cp or memo
    if any(l[0] in (801, 503, 504, 505) for l in others) and 254 in codes:
        return '급여', '급여이체', memo
    if cp in ('국민연금공단', '국민건강보험공단', '근로복지공단'):
        return 'CMS', cp, memo
    if '세무서' in cp:
        return '국세', cp, memo
    if '구청' in cp or '시청' in cp:
        return '지방세', cp, memo
    if 253 in codes and '카드' in cp:
        return '카드대금', cp, memo
    if 901 in codes:
        return '결산이자', '', memo
    if 931 in codes:
        return '대출이자', cp, memo
    if 806 in codes or 508 in codes or 186 in codes:
        return '자동이체', cp, memo
    return '이체', cp, memo


def bank_txns(b, bank):
    out = []
    for e in b.entries:
        bl = [l for l in e['lines'] if l[0] == 103 and l[3] == bank]
        if not bl:
            continue
        kind, cp, memo = bank_kind(e, bank)
        if e['bank_true'] is not None:
            for (d, amt, cp2, kind2) in e['bank_true']:
                out.append({'date': d, 'amt': amt, 'cp': cp2, 'kind': kind2, 'k': (d, e['no'])})
            continue
        amt = sum(l[1] - l[2] for l in bl)
        out.append({'date': e['date'], 'amt': amt, 'cp': cp, 'kind': kind, 'k': (e['date'], e['no'])})
    for x in b.bank_extra:
        if x['bank'] == bank:
            out.append({'date': x['date'], 'amt': x['amt'], 'cp': x['cp'], 'kind': x['kind'], 'k': (x['date'], 59999)})
    out.sort(key=lambda t: t['k'])
    return out


def write_bank(b, bank, style, path, acctno):
    R = random.Random(zlib.crc32(('|'.join([b.code, bank])).encode()))
    opening = sum(o[2] - o[3] for o in b.opening if o[0] == 103 and o[1] == bank)
    tx = bank_txns(b, bank)
    wb = Workbook()
    ws = wb.active
    balance = opening
    if style == '신한':
        ws.title = '거래내역조회'
        ws.append(['거래내역조회'])
        ws.append([f'계좌번호 : {acctno}', '', '', f'예금주 : {b.name}'])
        ws.append([f'조회기간 : {Y}.01.01 ~ {Y}.12.31', '', '', '조회일시 : 2026.01.05 10:12'])
        ws.append([])
        ws.append(['거래일자', '거래시간', '적요', '출금(원)', '입금(원)', '내용', '잔액(원)', '거래점'])
        for t in tx:
            balance += t['amt']
            kind = {'이체': '인터넷' if t['amt'] < 0 else '타행이체', '급여': '대량이체', 'CMS': 'CMS', '국세': '국세',
                    '지방세': '지방세', '카드대금': '카드결제', '결산이자': '결산이자', '대출이자': '대출이자', '자동이체': '자동이체'}.get(t['kind'], t['kind'])
            ws.append([t['date'].strftime('%Y.%m.%d'), f"{R.randint(8, 18):02d}:{R.randint(0, 59):02d}:{R.randint(0, 59):02d}", kind,
                       -t['amt'] if t['amt'] < 0 else 0, t['amt'] if t['amt'] > 0 else 0, strip_corp(t['cp'])[:10], balance,
                       R.choice(['역삼중앙', '인터넷', '인터넷', '스마트폰', '테헤란로'])])
    elif style == '국민':
        ws.title = 'Sheet1'
        ws.append(['KB국민은행 거래내역'])
        ws.append(['고객명', b.name])
        ws.append(['계좌번호', acctno])
        ws.append(['조회기간', f'{Y}-01-01 ~ {Y}-12-31'])
        ws.append(['조회기준', '전체'])
        ws.append([])
        ws.append(['거래일시', '적요', '보낸분/받는분', '송금메모', '출금액', '입금액', '잔액', '처리점', '구분'])
        for t in tx:
            balance += t['amt']
            kind = {'이체': 'KB인터넷' if t['amt'] < 0 else '타행입금', '급여': '급여이체', 'CMS': 'CMS출금', '국세': '국세납부',
                    '지방세': '지방세', '카드대금': '카드대금', '결산이자': '이자', '대출이자': '대출이자', '자동이체': '자동이체'}.get(t['kind'], t['kind'])
            ws.append([f"{t['date']:%Y.%m.%d} {R.randint(8, 18):02d}:{R.randint(0, 59):02d}:{R.randint(0, 59):02d}", kind,
                       strip_corp(t['cp'])[:12], '', -t['amt'] if t['amt'] < 0 else 0, t['amt'] if t['amt'] > 0 else 0, balance,
                       R.choice(['성수동', '인터넷', '인터넷', '스타뱅킹']), '출금' if t['amt'] < 0 else '입금'])
    else:  # 하나
        ws.title = '거래내역'
        ws.append([f'하나은행 입출금 거래내역 ({acctno})'])
        ws.append([f'조회기간: {Y}/01/01 - {Y}/12/31'])
        ws.append([])
        ws.append(['거래일', '구분', '적요', '찾으신금액', '맡기신금액', '거래후잔액', '거래점', '메모'])
        for t in tx:
            balance += t['amt']
            kind = {'이체': '전자금융' if t['amt'] < 0 else '타행입금', '급여': '대량이체', 'CMS': 'CMS', '국세': '국세',
                    '지방세': '지방세', '카드대금': '카드대금', '결산이자': '이자', '대출이자': '대출이자', '자동이체': '자동이체'}.get(t['kind'], t['kind'])
            ws.append([t['date'].strftime('%Y-%m-%d'), '출금' if t['amt'] < 0 else '입금', kind,
                       -t['amt'] if t['amt'] < 0 else None, t['amt'] if t['amt'] > 0 else None, balance,
                       R.choice(['강남대로', '인터넷뱅킹', '판교역', '인터넷뱅킹']), strip_corp(t['cp'])[:10]])
    wb.save(path)
    return balance


def write_card(b, card, style, path, cardno):
    R = random.Random(zlib.crc32(('|'.join([b.code, card])).encode()))
    tx = sorted([t for t in b.card_txns if t['card'] == card], key=lambda t: t['date'])
    wb = Workbook()
    ws = wb.active
    if style == '삼성':
        ws.title = '이용내역'
        ws.append(['삼성카드 법인카드 이용내역'])
        ws.append([f'법인명 : {b.name}', '', f'카드번호 : {cardno}'])
        ws.append([f'이용기간 : {Y}.01.01 ~ {Y}.12.31'])
        ws.append(['이용일', '이용카드', '가맹점명', '이용금액', '할부', '결제예정일', '승인번호', '해외'])
        for t in tx:
            pay = dt.date(Y + (t['date'].month == 12), t['date'].month % 12 + 1, 14)
            ws.append([t['date'].strftime('%Y.%m.%d'), '법인' + cardno[-4:], t['merchant'], t['amount'], '일시불',
                       pay.strftime('%Y.%m.%d'), f'{R.randint(10000000, 99999999)}', 'Y' if t['overseas'] else ''])
    else:  # 현대
        ws.title = '승인내역'
        ws.append(['현대카드 Corporate 승인내역 조회'])
        ws.append([])
        ws.append(['승인일자', '승인시각', '카드번호', '가맹점명', '업종', '승인금액', '해외이용', '승인번호', '상태'])
        for t in tx:
            ws.append([t['date'].strftime('%Y-%m-%d'), f"{R.randint(9, 22):02d}:{R.randint(0, 59):02d}", '****-****-****-' + cardno[-4:],
                       t['merchant'], t.get('biz', ''), t['amount'], '해외' if t['overseas'] else '국내', f'{R.randint(100000, 999999):06d}{R.randint(10, 99)}', '정상'])
    wb.save(path)


def hometax_rows(b, kind):
    rows = []
    for e in b.entries:
        v = e['vat']
        if not v or v['kind'] != kind or not v.get('ti'):
            continue
        if v.get('ht_skip'):
            continue
        hd = v.get('ht_date', e['date'])
        rows.append({'date': hd, 'partner': v['partner'], 'supply': v.get('ht_supply', v['supply']), 'vat': v.get('ht_vat', v['vat']),
                     'item': v.get('ht_item', v.get('memo', '')), 'type': v['type'], 'neg': v['supply'] < 0})
    for x in b.hometax_extra:
        if x['kind'] == kind:
            rows.append(x)
    rows.sort(key=lambda r: r['date'])
    return rows


def write_hometax(b, kind, path):
    R = random.Random(zlib.crc32(('|'.join([b.code, kind])).encode()))
    wb = Workbook()
    ws = wb.active
    ws.title = '세금계산서'
    ws.append([f'전자세금계산서 목록조회 ({kind})'])
    ws.append([f'조회기간 : {Y}-01-01 ~ {Y}-12-31 (작성일자 기준)', '', '', f'사업자등록번호 : {b.info["사업자번호"]}'])
    ws.append([f'상호 : {b.name}'])
    ws.append(['※ 본 자료는 국세청 홈택스에서 조회한 자료입니다.'])
    ws.append([])
    ws.append(['작성일자', '승인번호', '발급일자', '전송일자', '공급자사업자등록번호', '상호', '공급받는자사업자등록번호', '상호',
               '합계금액', '공급가액', '세액', '전자세금계산서분류', '전자세금계산서종류', '영수/청구 구분', '품목명'])
    for r in rows_sorted(hometax_rows(b, kind)):
        d = r['date']
        issue = r.get('issue') or min(d + dt.timedelta(R.randint(0, 9)), dt.date(Y + 1, 1, 10))
        p = b.partners.get(r['partner'], {}).get('bizno') or fake_bizno(R)
        appr = f"{issue:%Y%m%d}-{R.choice(['41000', '42000', '10000'])}{R.randint(100, 999)}-{R.randint(0, 16**8 - 1):08x}"
        if kind == '매입':
            sup_no, sup_nm, buy_no, buy_nm = p, r['partner'], b.info['사업자번호'], b.name
        else:
            sup_no, sup_nm, buy_no, buy_nm = b.info['사업자번호'], b.name, p, r['partner']
        cls = '수정' if r.get('neg') else ('수입' if r['type'] == '수입' else '일반')
        typ = '영세율' if r['type'] == '영세' else ('수입세금계산서' if r['type'] == '수입' else '일반')
        ws.append([d.strftime('%Y-%m-%d'), appr, issue.strftime('%Y-%m-%d'), (issue + dt.timedelta(1)).strftime('%Y-%m-%d'),
                   sup_no, sup_nm, buy_no, buy_nm, r['supply'] + r['vat'], r['supply'], r['vat'], cls, typ,
                   R.choice(['청구', '영수', '청구']), r['item']])
    wb.save(path)


def rows_sorted(rows):
    return sorted(rows, key=lambda r: r['date'])


def write_payroll(b, path, style):
    wb = Workbook()
    wb.remove(wb.active)
    cols = ['사원번호', '성명', '부서', '기본급', '식대(비과세)', '상여', '지급합계', '국민연금', '건강보험', '장기요양보험', '고용보험',
            '소득세', '지방소득세', '공제합계', '차인지급액']
    keys = ['사원번호', '성명', '부서', '기본급', '식대', '상여', '지급합계', '국민연금', '건강보험', '장기요양', '고용보험', '소득세',
            '지방소득세', '공제합계', '차인지급액']
    for m in range(1, 13):
        recs = b.payroll_true.get(m)
        if not recs:
            continue
        ws = wb.create_sheet(f'{m}월')
        if style == 'A':
            ws.append([f'{Y}년 {m}월 급여대장'])
            ws.append([f'회사명: {b.name}', '', '', '지급일: ' + ', '.join(sorted({d.strftime('%Y-%m-%d') for d in b.payroll_paydate.get(m, [])}))])
            ws.append([])
        else:
            ws.append([f'급여대장 ({Y}.{m:02d} 귀속)'])
            ws.append([])
        ws.append(cols)
        tot = defaultdict(int)
        for r in recs:
            ws.append([r[k] for k in keys])
            for k in keys[3:]:
                tot[k] += r[k]
        ws.append(['합계', '', ''] + [tot[k] for k in keys[3:]])
    wb.save(path)


def write_wh(b, path):
    wb = Workbook()
    ws = wb.active
    ws.title = '신고내역'
    ws.append(['원천징수이행상황신고서 제출내역'])
    ws.append([f'상호: {b.name}', '', f'사업자등록번호: {b.info["사업자번호"]}'])
    ws.append([])
    ws.append(['귀속연월', '지급연월', '신고구분', '소득구분', '코드', '인원', '총지급액', '소득세', '지방소득세', '납부세액합계', '접수일자'])
    names = {'A01': '근로소득(간이세액)', 'A25': '사업소득(매월징수)', 'A04': '근로소득(일용근로)'}
    for m in range(1, 13):
        for code in ('A01', 'A04', 'A25'):
            v = b.wh_true[m].get(code)
            if not v:
                continue
            adj = b.wh_reported_adj[m].get(code, [0, 0, 0])
            n, g, it = v[0] + adj[0], v[1] + adj[1], v[2] + adj[2]
            if n <= 0:
                continue
            lt = t10(it * 0.1)
            sub = dt.date(Y + (m == 12), m % 12 + 1, 10)
            ws.append([f'{Y}-{m:02d}', f'{Y}-{m:02d}', '정기신고', names[code], code, n, g, it, lt, it + lt, sub.strftime('%Y-%m-%d')])
    wb.save(path)


def run_payroll(b, emps, bank, codes, ecodes, ia=0.007, payday=25, accrue_dec_er=True, sep_bonus=None,
                sep_bonus_ledger=True, ledger_hook=None, base_fn=None, open_extra_wh=(0, 0), taxo='', gu=''):
    """급여(당월 지급) + 4대보험(익월 10일) + 원천세 누계. 기초 예수금·미지급비용도 계상.
    sep_bonus: {월: 지급일} 그 달 상여를 별도 지급. sep_bonus_ledger=False면 장부에서 누락(통장에만)."""
    sep_bonus = sep_bonus or {}
    dec24 = [pay_calc(e, 0, base=(base_fn(e, 0) if base_fn else None), ia_rate=ia) for e in active(emps, 1)]
    emp_part = sum(r['국민연금'] + r['건강보험'] + r['장기요양'] + r['고용보험'] for r in dec24)
    it0 = sum(r['소득세'] for r in dec24) + open_extra_wh[0]
    lt0 = sum(r['지방소득세'] for r in dec24) + open_extra_wh[1]
    codes['_p'] = {'국민연금': '국민연금공단', '건강보험': '국민건강보험공단', '장기요양': '국민건강보험공단', '고용보험': '근로복지공단',
                   '소득세': taxo, '지방소득세': gu}
    for agency, ek, rk, kk in INS_KEYS:
        b.OB(254, 0, sum(r[k] for r in dec24 for k in ek), agency)
    b.OB(254, 0, it0, taxo)
    b.OB(254, 0, lt0, gu)
    for agency, ek, rk, kk in INS_KEYS:
        b.OB(262, 0, sum(r[k] for r in dec24 for k in rk), agency)
    allrecs = {}
    for m in range(1, 13):
        recs = []
        for e in active(emps, m):
            bo = e.get('bonus', {}).get(m, 0)
            base = base_fn(e, m) if base_fn else None
            recs.append(pay_calc(e, m, bonus=bo, base=base, ia_rate=ia))
        allrecs[m] = recs
        b.payroll_true[m] = recs
        pd = bday_back(D(m, payday)) if payday < 28 else bday_back(EOM(m))
        b.payroll_paydate[m] = [pd]
        if m in sep_bonus:
            reg = []
            for e in active(emps, m):
                base = base_fn(e, m) if base_fn else None
                reg.append(pay_calc(e, m, bonus=0, base=base, ia_rate=ia))
            lines = payroll_lines(reg, codes, f'{m}월 급여', bank)
            if ledger_hook:
                lines = ledger_hook(m, lines) or lines
            b.je(pd, lines)
            bd = sep_bonus[m]
            b.payroll_paydate[m].append(bd)
            net_diff = sum(r['차인지급액'] for r in recs) - sum(r['차인지급액'] for r in reg)
            if sep_bonus_ledger:
                bl = []
                for dept in ('원가', '판관'):
                    v = sum(r['상여'] for r in recs if r['dept'] == dept)
                    if v:
                        bl.append(L(codes[dept]['상여'], v, 0, '', f'{m}월 상여'))
                for k in ('고용보험', '소득세', '지방소득세'):
                    v = sum(r[k] for r in recs) - sum(r[k] for r in reg)
                    if v:
                        bl.append(L(254, 0, v, codes['_p'][k], f'{m}월 상여 {k} 예수'))
                bl.append(L(103, 0, net_diff, bank, f'{m}월 상여'))
                b.je(bd, bl)
            else:
                b.bank_extra.append({'date': bd, 'amt': -net_diff, 'cp': '급여이체', 'kind': '급여', 'bank': bank})
        else:
            lines = payroll_lines(recs, codes, f'{m}월 급여', bank)
            bt = None
            if ledger_hook:
                new = ledger_hook(m, lines)
                if new:
                    bt = [(pd, -sum(r['차인지급액'] for r in recs), '급여이체', '급여')]
                    lines = new
            b.je(pd, lines, bank_true=bt)
        b.accum_wh[m][0] += sum(r['소득세'] for r in recs)
        b.accum_wh[m][1] += sum(r['지방소득세'] for r in recs)
        w = b.wh_true[m]['A01']
        w[0] += len(recs)
        w[1] += sum(r['지급합계'] for r in recs)
        w[2] += sum(r['소득세'] for r in recs)
    # 4대보험
    ins_entries(b, bday(D(1, 10)), dec24, bank, ecodes, '2024년 12월분', accrued=True)
    for m in range(1, 12):
        ins_entries(b, nextm(m, 10), allrecs[m], bank, ecodes, f'{m}월분')
    if accrue_dec_er:
        b.je(D(12, 31), ins_accrual_lines(allrecs[12], ecodes, '12월분'), order=3)
    return allrecs, (it0, lt0)


def pay_withholding(b, bank, taxoffice, gu, opening):
    wh_pay(b, bday(D(1, 10)), opening[0], opening[1], bank, taxoffice, gu, '2024년 12월 지급분')
    for m in range(1, 12):
        it, lt = b.accum_wh[m]
        wh_pay(b, nextm(m, 10), it, lt, bank, taxoffice, gu, f'{m}월 지급분')


def depreciation(b, assets, dep_code_map, date=None, skip=(), override=None, tag='DEP'):
    """assets: list of dict(name, code, cost, acq, life, accum0, disp, dept). code의 다음 코드 = 누계액."""
    lines = []
    tot = defaultdict(int)
    detail = {}
    for a in assets:
        if a.get('nodep'):
            continue
        months = dep_months_2025(a['acq'], a.get('disp_ledger'))
        amt = dep_2025(a['cost'], a['acq'], a['life'], a['accum0'], months)
        detail[a['name']] = amt
        if a['name'] in skip:
            continue
        if override and a['name'] in override:
            amt = override[a['name']]
        if amt <= 0:
            continue
        lines.append(L(dep_code_map[a.get('dept', '판관')], amt, 0, '', f"{a['name']} 감가상각"))
        tot[a['code'] + 1] += amt
    for c, v in tot.items():
        lines.append(L(c, 0, v, '', f'{b.accts[c][0]} 계상'))
    b.je(date or D(12, 31), lines, order=2, tag=tag)
    return detail
