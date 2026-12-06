# -*- coding: utf-8 -*-
"""블라인드3 출제기 공통 엔진: 가상 회사 장부(위하고 분개장 내보내기 형식) 생성."""
import calendar
import datetime as dt
import random
import re
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font

D = dt.date
Y = 2025


def bday(m, d, y=Y):
    last = calendar.monthrange(y, m)[1]
    x = D(y, m, min(d, last))
    while x.weekday() >= 5:
        x += dt.timedelta(1)
    if x.month != m:
        x = D(y, m, min(d, last))
        while x.weekday() >= 5:
            x -= dt.timedelta(1)
    return x


def eom(m, y=Y):
    return D(y, m, calendar.monthrange(y, m)[1])


def r10(x):
    return int(round(x / 10.0)) * 10


def r1000(x):
    return int(round(x / 1000.0)) * 1000


def fake_biz(rng):
    return f"{rng.randint(101, 899)}-{rng.randint(10, 99)}-{rng.randint(10000, 99999)}"


COMMON = [
    (101, '현금', '자산'), (103, '보통예금', '자산'), (108, '외상매출금', '자산'), (109, '대손충당금', '자산'),
    (116, '미수수익', '자산'), (120, '미수금', '자산'), (131, '선급금', '자산'), (133, '선급비용', '자산'),
    (134, '가지급금', '자산'), (135, '부가세대급금', '자산'), (136, '선납세금', '자산'),
    (201, '토지', '자산'), (202, '건물', '자산'), (203, '감가상각누계액', '자산'),
    (206, '기계장치', '자산'), (207, '감가상각누계액', '자산'),
    (208, '차량운반구', '자산'), (209, '감가상각누계액', '자산'),
    (212, '비품', '자산'), (213, '감가상각누계액', '자산'), (232, '임차보증금', '자산'),
    (251, '외상매입금', '부채'), (253, '미지급금', '부채'), (254, '예수금', '부채'), (255, '부가세예수금', '부채'),
    (259, '선수금', '부채'), (260, '단기차입금', '부채'), (261, '미지급세금', '부채'), (262, '미지급비용', '부채'),
    (263, '선수수익', '부채'), (264, '유동성장기부채', '부채'), (293, '장기차입금', '부채'),
    (295, '퇴직급여충당부채', '부채'),
    (331, '자본금', '자본'), (375, '이월이익잉여금', '자본'),
    (801, '급여', '비용'), (803, '상여금', '비용'), (806, '퇴직급여', '비용'), (811, '복리후생비', '비용'),
    (812, '여비교통비', '비용'), (813, '기업업무추진비', '비용'), (814, '통신비', '비용'), (815, '수도광열비', '비용'),
    (817, '세금과공과', '비용'), (818, '감가상각비', '비용'), (819, '지급임차료', '비용'), (820, '수선비', '비용'),
    (821, '보험료', '비용'), (822, '차량유지비', '비용'), (824, '운반비', '비용'), (826, '도서인쇄비', '비용'),
    (830, '소모품비', '비용'), (831, '지급수수료', '비용'), (833, '광고선전비', '비용'), (835, '대손상각비', '비용'),
    (901, '이자수익', '수익'), (930, '잡이익', '수익'), (931, '이자비용', '비용'), (933, '기부금', '비용'),
    (980, '잡손실', '비용'), (998, '법인세등', '비용'),
]


def income_tax(t):
    """근로소득 간이세액 근사(월)."""
    v = max(0, t - 1_060_000) * 0.04 + max(0, t - 3_000_000) * 0.08 + max(0, t - 5_000_000) * 0.10 \
        + max(0, t - 8_000_000) * 0.08
    return r10(v)


def payroll_calc(gross, nontax=200_000, sanjae=0.008):
    t = max(gross - nontax, 0)
    np_ = r10(min(t, 6_170_000) * 0.045)
    hi = r10(t * 0.03545)
    ltc = r10(hi * 0.1295)
    ei = r10(t * 0.009)
    it = income_tax(t)
    lt = r10(it * 0.1)
    return dict(np=np_, hi=hi, ltc=ltc, ei=ei, it=it, lt=lt,
                c_np=np_, c_hi=hi, c_ltc=ltc, c_ei=r10(t * 0.0115), c_sj=r10(t * sanjae),
                ded=np_ + hi + ltc + ei + it + lt)


class OpenItems:
    def __init__(self):
        self.items = defaultdict(list)

    def add(self, key, ym, amt):
        self.items[key].append([ym, amt])

    def take(self, key, ym):
        s = sum(a for y, a in self.items[key] if y == ym)
        self.items[key] = [[y, a] for y, a in self.items[key] if y != ym]
        return s

    def take_upto(self, key, ym):
        s = sum(a for y, a in self.items[key] if y <= ym)
        self.items[key] = [[y, a] for y, a in self.items[key] if y > ym]
        return s


class Book:
    def __init__(self, code, name, short, accounts, seed, bizno_col=False):
        self.code, self.name, self.short = code, name, short
        self.accounts = sorted(accounts)
        self.accmap = {c: (n, k) for c, n, k in self.accounts}
        self.rng = random.Random(seed)
        self.v = []
        self.partners = {}
        self.pbiz = {}
        self.bizno_col = bizno_col
        self.opening = []   # [code, partner, dr, cr]
        self.ar = OpenItems()
        self.ap = OpenItems()
        self.card_due = defaultdict(lambda: defaultdict(int))
        self.pay_rows = []  # 급여대장용
        self.loc = {}
        self.numbered = False

    # ---------- 기본 ----------
    def P(self, name, kind, biz=None):
        if name not in self.partners:
            self.partners[name] = kind
            self.pbiz[name] = biz or fake_biz(self.rng)
        return name

    def open(self, code, partner, amt):
        """기초잔액: 자산·비용성은 차변, 부채·자본은 대변(음수면 반대)."""
        kind = self.accmap[code][1]
        if partner:
            self.P(partner, '기타')
        if kind == '자산' and code not in (109, 203, 207, 209, 213) and self.accmap[code][0] != '감가상각누계액':
            self.opening.append([code, partner, amt, 0])
        else:
            self.opening.append([code, partner, 0, amt])

    def add(self, date, lines, tag=None, vat=None, meta=None):
        out = []
        for ln in lines:
            c, dr, cr, p, m = ln
            assert c in self.accmap, (c, date, lines)
            dr, cr = int(dr or 0), int(cr or 0)
            if p:
                self.P(p, '기타')
            out.append((c, dr, cr, p or '', m or ''))
        sd = sum(x[1] for x in out)
        sc = sum(x[2] for x in out)
        assert sd == sc, (date, out)
        vrow = None
        if vat:
            if isinstance(vat, tuple):
                vat = [vat]
            vrow = vat
        self.v.append(dict(date=date, lines=out, tag=tag, vat=vrow, meta=meta or {}, seq=len(self.v)))
        return self.v[-1]

    # ---------- 거래 도우미 ----------
    def sale(self, date, cust, supply, memo, rev, vtype='과세', ar=108, tag=None, meta=None, ym=None,
             ar_partner=None):
        vat = int(round(supply * 0.1)) if vtype in ('과세', '카과', '건별', '현과') else 0
        tot = supply + vat
        ap_ = ar_partner or cust
        lines = [(ar, tot, 0, ap_, memo), (rev, 0, supply, cust, memo)]
        if vat:
            lines.append((255, 0, vat, cust, memo))
        v = self.add(date, lines, tag, vat=('매출', cust, supply, vat, memo, vtype), meta=meta)
        if ar == 108:
            self.ar.add(ap_, date.month if ym is None else ym, tot)
        return v

    def purchase(self, date, vend, supply, code, memo, vtype='과세', ap=251, tag=None, meta=None,
                 bank=None, track=True, vat=None):
        if vat is None:
            vat = int(round(supply * 0.1)) if vtype in ('과세', '불공') else 0
        tot = supply + vat
        cr_partner = bank if ap == 103 else vend
        if vtype == '과세':
            lines = [(code, supply, 0, vend, memo), (135, vat, 0, vend, memo), (ap, 0, tot, cr_partner, memo)]
        else:
            lines = [(code, tot, 0, vend, memo), (ap, 0, tot, cr_partner, memo)]
        v = self.add(date, lines, tag, vat=('매입', vend, supply, vat, memo, vtype), meta=meta)
        if ap in (251, 253) and track:
            self.ap.add(vend, date.month, tot)
        return v

    def bank_out(self, date, bank, code, amt, partner, memo, tag=None, meta=None):
        return self.add(date, [(code, amt, 0, partner, memo), (103, 0, amt, bank, memo)], tag, meta=meta)

    def bank_in(self, date, bank, code, amt, partner, memo, tag=None, meta=None):
        return self.add(date, [(103, amt, 0, bank, memo), (code, 0, amt, partner, memo)], tag, meta=meta)

    def card(self, date, merchant, total, code, memo, cardco, vtype='카과', tag=None, meta=None, track=True):
        m = dict(meta or {})
        if vtype == '카과':
            supply = int(round(total / 1.1))
            vat = total - supply
            lines = [(code, supply, 0, merchant, memo), (135, vat, 0, merchant, memo), (253, 0, total, cardco, memo)]
            vrow = ('매입', merchant, supply, vat, memo, '카과')
        else:
            supply, vat = total, 0
            lines = [(code, total, 0, merchant, memo), (253, 0, total, cardco, memo)]
            vrow = None
        m.update(card=dict(date=date, merchant=merchant, total=total, supply=supply, vat=vat, cardco=cardco))
        v = self.add(date, lines, tag, vat=vrow, meta=m)
        if track:
            self.card_due[cardco][date.month] += total
        return v

    # ---------- 급여 ----------
    def payroll(self, depts, bank, office, gu, pay_day=25, accrue=False, bonus=None, skip=None,
                ins_month0=True):
        """depts: [{name, exp, bonus_exp, ins:{np,hi,ei}, staff:[{name,gross,start,end}]}]
        skip: {(name, month)} -> 장부에 반영하지 않음(급여대장·통장에는 있음)."""
        bonus = bonus or {}
        skip = skip or set()
        actual = {}  # month -> dept -> totals (실제)
        for m in range(0, 13):
            actual[m] = {}
            for dp in depts:
                tot = defaultdict(int)
                led = defaultdict(int)
                for s in dp['staff']:
                    if not (s.get('start', 0) <= m <= s.get('end', 12)):
                        continue
                    g = s['gross']
                    bn = int(round(g * bonus.get(m, 0) / 1000)) * 1000 if s.get('bonus', True) else 0
                    c = payroll_calc(g + bn)
                    row = dict(month=m, dept=dp['name'], name=s['name'], rank=s.get('rank', ''), base=g,
                               bonus=bn, **c)
                    if m >= 1:
                        self.pay_rows.append(row)
                    for k in ('np', 'hi', 'ltc', 'ei', 'it', 'lt', 'c_np', 'c_hi', 'c_ltc', 'c_ei', 'c_sj', 'ded'):
                        tot[k] += c[k]
                    tot['gross'] += g
                    tot['bonus'] += bn
                    tot['n'] += 1
                    if (s['name'], m) not in skip:
                        for k in ('ded',):
                            led[k] += c[k]
                        led['gross'] += g
                        led['bonus'] += bn
                    else:
                        tot.setdefault('skipped', [])
                        tot['skipped'].append((s['name'], g + bn - c['ded']))
                actual[m][dp['name']] = (tot, led)
        self.payroll_actual = actual
        # 기초 예수금(전년 12월분)
        w0 = sum(t['np'] + t['hi'] + t['ltc'] + t['ei'] + t['it'] + t['lt'] for t, _ in actual[0].values())
        self.open(254, None, w0)
        if accrue:
            n0 = sum(t['gross'] + t['bonus'] - t['ded'] for t, _ in actual[0].values())
            self.open(262, '임직원(급여)', n0)
            self.add(bday(1, 5), [(262, n0, 0, '임직원(급여)', "12월 급여 지급"), (103, 0, n0, bank, "12월 급여 지급")],
                     tag="paypay_0")
        for m in range(1, 13):
            pdate = bday(m, pay_day) if not accrue else eom(m)
            for dp in depts:
                tot, led = actual[m][dp['name']]
                if tot['n'] == 0:
                    continue
                memo = f"{m}월 급여({dp['name']})"
                net = led['gross'] + led['bonus'] - led['ded']
                lines = [(dp['exp'], led['gross'], 0, None, memo)]
                if led['bonus']:
                    lines.append((dp['bonus_exp'], led['bonus'], 0, None, f"{m}월 상여({dp['name']})"))
                lines.append((254, 0, led['ded'], None, memo + " 원천징수·4대보험"))
                if accrue:
                    lines.append((262, 0, net, '임직원(급여)', memo + " 미지급"))
                else:
                    lines.append((103, 0, net, bank, memo + " 이체"))
                self.add(pdate, lines, tag=f"pay_{m}_{dp['name']}", meta=dict(payroll=(m, dp['name'])))
                if accrue:
                    if m < 12:
                        self.add(bday(m + 1, 5), [(262, net, 0, '임직원(급여)', f"{m}월 급여({dp['name']}) 지급"),
                                                  (103, 0, net, bank, f"{m}월 급여({dp['name']}) 지급")],
                                 tag=f"paypay_{m}_{dp['name']}")
            # 전월분 원천세·4대보험 납부 (m월 10일, 전월 귀속)
            pm = m - 1
            T = defaultdict(int)
            for dp in depts:
                tot, _ = actual[pm][dp['name']]
                for k, vv in tot.items():
                    if isinstance(vv, int):
                        T[k] += vv
            d10 = bday(m, 10)
            ym = f"{pm if pm > 0 else 12}월"
            self.add(d10, [(254, T['it'], 0, office, f"{ym}귀속 근로소득세 납부"),
                           (103, 0, T['it'], bank, f"{ym}귀속 근로소득세 납부")], tag=f"wht_{m}")
            self.add(d10, [(254, T['lt'], 0, gu, f"{ym}귀속 지방소득세 납부"),
                           (103, 0, T['lt'], bank, f"{ym}귀속 지방소득세 납부")], tag=f"lwt_{m}")
            for agency, ek, ck, key in (('국민연금공단', ('np',), ('c_np',), 'np'),
                                        ('국민건강보험공단', ('hi', 'ltc'), ('c_hi', 'c_ltc'), 'hi'),
                                        ('근로복지공단', ('ei',), ('c_ei', 'c_sj'), 'ei')):
                emp = sum(T[k] for k in ek)
                lines = [(254, emp, 0, agency, f"{ym}분 {agency[:-2]} 근로자부담분")]
                comp_total = 0
                for dp in depts:
                    tot, _ = actual[pm][dp['name']]
                    cc = sum(tot[k] for k in ck)
                    if cc:
                        lines.append((dp['ins'][key], cc, 0, agency, f"{ym}분 {agency[:-2]} 회사부담분({dp['name']})"))
                        comp_total += cc
                lines.append((103, 0, emp + comp_total, bank, f"{ym}분 {agency} 납부"))
                self.add(d10, lines, tag=f"ins_{m}_{key}")
        return actual

    # ---------- 카드대금 결제 ----------
    def card_payments(self, cardco, bank, day, opening_amt):
        self.open(253, cardco, opening_amt)
        self.add(bday(1, day), [(253, opening_amt, 0, cardco, "12월 카드이용대금 결제"),
                                (103, 0, opening_amt, bank, f"{cardco} 결제")], tag=f"cardpay_{cardco}_1")
        for m in range(2, 13):
            amt = self.card_due[cardco][m - 1]
            if amt:
                self.add(bday(m, day), [(253, amt, 0, cardco, f"{m - 1}월 카드이용대금 결제"),
                                        (103, 0, amt, bank, f"{cardco} 결제")], tag=f"cardpay_{cardco}_{m}")

    # ---------- 부가세 정산 ----------
    def vat_settle(self, bank, office):
        for q in range(1, 5):
            s, e = D(Y, 3 * q - 2, 1), eom(3 * q)
            s135 = s255 = 0
            for v in self.v:
                if s <= v['date'] <= e and not (v['tag'] or '').startswith('vatset'):
                    for c, dr, cr, p, m in v['lines']:
                        if c == 135:
                            s135 += dr - cr
                        elif c == 255:
                            s255 += cr - dr
            diff = s255 - s135
            memo = f"{Y}년 {q}기 {'예정' if q in (1, 3) else '확정'} 부가세 정리"
            lines = [(255, s255, 0, office, memo), (135, 0, s135, office, memo)]
            if diff >= 0:
                lines.append((261, 0, diff, office, memo))
            else:
                lines.append((120, -diff, 0, office, memo + "(환급)"))
            self.add(e, lines, tag=f"vatset_{q}")
            if q < 4:
                pd_ = bday(3 * q + 1, 25)
                if diff >= 0:
                    self.add(pd_, [(261, diff, 0, office, f"{q}기 부가세 납부"), (103, 0, diff, bank, "부가세 납부")],
                             tag=f"vatpay_{q}")
                else:
                    self.add(bday(3 * q + 1, 28), [(103, -diff, 0, bank, "부가세 환급"),
                                                   (120, 0, -diff, office, f"{q}기 부가세 환급")], tag=f"vatpay_{q}")

    # ---------- 집계 ----------
    def balance(self, code, partner=None, upto=None, opening=True):
        b = 0
        if opening:
            for c, p, dr, cr in self.opening:
                if c == code and (partner is None or p == partner):
                    b += dr - cr
        for v in self.v:
            if upto and v['date'] > upto:
                continue
            for c, dr, cr, p, m in v['lines']:
                if c == code and (partner is None or p == partner):
                    b += dr - cr
        return b

    def flows(self, code, start=None, end=None, side='dr'):
        s = 0
        for v in self.v:
            if start and v['date'] < start:
                continue
            if end and v['date'] > end:
                continue
            for c, dr, cr, p, m in v['lines']:
                if c == code:
                    s += dr if side == 'dr' else cr
        return s

    def pl_profit(self):
        rev = exp = 0
        for v in self.v:
            for c, dr, cr, p, m in v['lines']:
                k = self.accmap[c][1]
                if k == '수익':
                    rev += cr - dr
                elif k in ('비용', '제조원가') and c != 998:
                    exp += dr - cr
        return rev - exp

    def corp_tax(self, office, date=None):
        date = date or eom(12)
        p = self.pl_profit()
        if p <= 0:
            tax = 0
        elif p <= 200_000_000:
            tax = p * 0.09
        elif p <= 20_000_000_000:
            tax = 18_000_000 + (p - 200_000_000) * 0.19
        else:
            tax = 0
        tax = r10(tax * 1.1)
        pre = self.balance(136)
        memo = "법인세등 계상(지방소득세 포함)"
        lines = [(998, tax, 0, None, memo), (136, 0, pre, None, "선납세금 정리")]
        if tax - pre >= 0:
            lines.append((261, 0, tax - pre, office, memo))
        else:
            lines.append((120, pre - tax, 0, office, "법인세 환급예정"))
        self.add(date, lines, tag='corptax')
        return p, tax

    def finalize_opening(self, cash_codes=(103,), floor=30_000_000):
        for code in cash_codes:
            bals = defaultdict(int)
            for c, p, dr, cr in self.opening:
                if c == code:
                    bals[p] += dr - cr
            # 날짜별 최저잔액
            for bank in list(bals.keys()):
                run = bals[bank]
                low = run
                for v in sorted(self.v, key=lambda x: (x['date'], x['seq'])):
                    for c, dr, cr, p, m in v['lines']:
                        if c == code and p == bank:
                            run += dr - cr
                    low = min(low, run)
                if low < floor:
                    add = int((floor - low) // 10_000_000 + 1) * 10_000_000
                    for row in self.opening:
                        if row[0] == code and row[1] == bank:
                            row[2] += add
                            break
        # 이익잉여금으로 차대 맞춤
        self.opening = [r for r in self.opening if r[0] != 375]
        sd = sum(r[2] for r in self.opening)
        sc = sum(r[3] for r in self.opening)
        if sd >= sc:
            self.opening.append([375, None, 0, sd - sc])
        else:
            self.opening.append([375, None, sc - sd, 0])

    # ---------- 번호·내보내기 ----------
    def number(self):
        order = sorted(self.v, key=lambda x: (x['date'], x['seq']))
        cnt = defaultdict(int)
        for v in order:
            cnt[v['date']] += 1
            v['no'] = 50000 + cnt[v['date']]
            v['loc'] = f"{v['date'].strftime('%m%d')}-{v['no']}"
            if v['tag']:
                self.loc[v['tag']] = v['loc']
        self.order = order
        self.numbered = True

    def L(self, tag):
        return self.loc[tag]

    def fmt(self, s):
        return re.sub(r"\{([^}]+)\}", lambda m: self.loc[m.group(1)], s)

    def line_count(self):
        return sum(len(v['lines']) for v in self.v)

    def write_xlsx(self, path):
        assert self.numbered
        wb = Workbook()
        ws = wb.active
        ws.title = '분개장'
        ws.append([f"회사명 : {self.name}"])
        ws.append([f"기간 : {Y}-01-01 ~ {Y}-12-31"])
        ws.append([])
        ws.append(['전표일자', '전표번호', '계정코드', '계정과목', '차변', '대변', '거래처', '적요'])
        for c in ws[4]:
            c.font = Font(bold=True)
        for v in self.order:
            for c, dr, cr, p, m in v['lines']:
                ws.append([v['date'].strftime('%Y-%m-%d'), v['no'], c, self.accmap[c][0],
                           dr if dr else None, cr if cr else None, p or None, m or None])
        for col in ('E', 'F'):
            for cell in ws[col][4:]:
                cell.number_format = '#,##0'
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['D'].width = 16
        ws.column_dimensions['E'].width = 16
        ws.column_dimensions['F'].width = 16
        ws.column_dimensions['G'].width = 24
        ws.column_dimensions['H'].width = 44

        w2 = wb.create_sheet('매입매출장')
        w2.append(['전표일자', '전표번호', '구분', '거래처', '공급가액', '부가세', '합계', '적요', '유형'])
        for v in self.order:
            for r in (v['vat'] or []):
                g, p, s, t, m, ty = r
                w2.append([v['date'].strftime('%Y-%m-%d'), v['no'], g, p, s, t, s + t, m, ty])
        for col in ('E', 'F', 'G'):
            for cell in w2[col][1:]:
                cell.number_format = '#,##0'

        w3 = wb.create_sheet('계정과목')
        w3.append(['계정코드', '계정과목', '구분'])
        for c, n, k in self.accounts:
            w3.append([c, n, k])

        w4 = wb.create_sheet('거래처')
        used = set()
        for v in self.v:
            for c, dr, cr, p, m in v['lines']:
                if p:
                    used.add(p)
        for r in self.opening:
            if r[1]:
                used.add(r[1])
        if self.bizno_col:
            w4.append(['거래처코드', '거래처명', '구분', '사업자등록번호'])
        else:
            w4.append(['거래처코드', '거래처명', '구분'])
        kinds_order = {'매출처': 0, '매입처': 1, '금융기관': 2, '카드사': 3, '관공서': 4, '임직원': 5, '기타': 6}
        names = sorted(used, key=lambda n: (kinds_order.get(self.partners.get(n, '기타'), 9), n))
        for i, n in enumerate(names):
            row = [f"{101 + i:05d}", n, self.partners.get(n, '기타')]
            if self.bizno_col:
                k = self.partners.get(n, '기타')
                row.append(self.pbiz[n] if k in ('매출처', '매입처', '금융기관', '카드사') else None)
            w4.append(row)

        w5 = wb.create_sheet('기초잔액')
        w5.append([f"기초잔액 ({Y}-01-01)"])
        w5.append(['계정코드', '계정과목', '거래처', '차변', '대변'])
        for c, p, dr, cr in sorted(self.opening, key=lambda r: (r[0], r[1] or '')):
            w5.append([c, self.accmap[c][0], p or None, dr if dr else None, cr if cr else None])
        for col in ('D', 'E'):
            for cell in w5[col][2:]:
                cell.number_format = '#,##0'
        wb.save(path)


def dep_months(acq, y=Y):
    if acq.year < y:
        return 12
    if acq.year > y:
        return 0
    return 12 - acq.month + 1


def dep_prior_months(acq, y=Y):
    return max(0, (y - acq.year) * 12 - (acq.month - 1))


def dep_year(cost, life, acq, y=Y):
    total_m = life * 12
    prior = min(dep_prior_months(acq, y), total_m)
    cur = min(dep_months(acq, y), total_m - prior)
    return int(round(cost * cur / total_m)), int(round(cost * prior / total_m))


def save_xlsx_table(path, title_rows, header, rows, num_cols=(), widths=None):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    for t in title_rows:
        ws.append(t if isinstance(t, list) else [t])
    ws.append(header)
    hr = ws.max_row
    for c in ws[hr]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(r)
    for ci in num_cols:
        col = ws.cell(row=hr, column=ci).column_letter
        for cell in ws[col][hr:]:
            cell.number_format = '#,##0'
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[ws.cell(row=1, column=i + 1).column_letter].width = w
    wb.save(path)
