# -*- coding: utf-8 -*-
"""블라인드4 출제 공통 엔진: 가상 회사 장부(위하고 분개장 형식)·증빙·정답지 생성."""
import random, json, os, re, datetime as dt
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font

D = dt.date
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
YEAR_END = D(2025, 12, 31)

BASE_COA = {
    101: ("현금", "자산"), 103: ("보통예금", "자산"), 105: ("외화예금", "자산"),
    108: ("외상매출금", "자산"), 109: ("대손충당금", "자산"),
    110: ("받을어음", "자산"), 111: ("대손충당금", "자산"),
    114: ("단기대여금", "자산"), 116: ("미수수익", "자산"), 120: ("미수금", "자산"),
    131: ("선급금", "자산"), 133: ("선급비용", "자산"), 134: ("가지급금", "자산"),
    135: ("부가세대급금", "자산"), 136: ("선납세금", "자산"),
    146: ("상품", "자산"), 150: ("제품", "자산"), 153: ("원재료", "자산"),
    162: ("미착품", "자산"), 169: ("재공품", "자산"),
    186: ("퇴직연금운용자산", "자산"),
    202: ("건물", "자산"), 203: ("감가상각누계액", "자산"),
    206: ("기계장치", "자산"), 207: ("감가상각누계액", "자산"),
    208: ("차량운반구", "자산"), 209: ("감가상각누계액", "자산"),
    212: ("비품", "자산"), 213: ("감가상각누계액", "자산"),
    232: ("임차보증금", "자산"), 240: ("소프트웨어", "자산"),
    251: ("외상매입금", "부채"), 252: ("지급어음", "부채"), 253: ("미지급금", "부채"),
    254: ("예수금", "부채"), 255: ("부가세예수금", "부채"), 257: ("가수금", "부채"),
    259: ("선수금", "부채"), 260: ("단기차입금", "부채"), 261: ("미지급세금", "부채"),
    262: ("미지급비용", "부채"), 263: ("선수수익", "부채"), 264: ("유동성장기부채", "부채"),
    293: ("장기차입금", "부채"), 295: ("퇴직급여충당부채", "부채"),
    331: ("자본금", "자본"), 375: ("이월이익잉여금", "자본"),
    401: ("상품매출", "수익"), 404: ("제품매출", "수익"),
    451: ("상품매출원가", "비용"), 455: ("제품매출원가", "비용"),
    801: ("임원급여", "비용"), 802: ("직원급여", "비용"), 803: ("상여금", "비용"),
    806: ("퇴직급여", "비용"), 811: ("복리후생비", "비용"), 812: ("여비교통비", "비용"),
    813: ("기업업무추진비", "비용"), 814: ("통신비", "비용"), 815: ("수도광열비", "비용"),
    817: ("세금과공과", "비용"), 818: ("감가상각비", "비용"), 819: ("지급임차료", "비용"),
    820: ("수선비", "비용"), 821: ("보험료", "비용"), 822: ("차량유지비", "비용"),
    824: ("운반비", "비용"), 826: ("도서인쇄비", "비용"), 830: ("소모품비", "비용"),
    831: ("지급수수료", "비용"), 833: ("광고선전비", "비용"), 835: ("대손상각비", "비용"),
    840: ("무형자산상각비", "비용"), 848: ("잡급", "비용"),
    901: ("이자수익", "수익"), 907: ("외화환산이익", "수익"), 930: ("잡이익", "수익"),
    931: ("이자비용", "비용"), 933: ("기부금", "비용"), 935: ("외화환산손실", "비용"),
    980: ("잡손실", "비용"), 998: ("법인세등", "비용"),
}


def bizno(rng, corp=True):
    a = rng.randint(101, 899)
    b = rng.choice([81, 86, 87, 88]) if corp else rng.randint(10, 79)
    return f"{a}-{b:02d}-{rng.randint(10000, 99999)}"


def wd(d):
    """주말이면 다음 월요일."""
    while d.weekday() >= 5:
        d += dt.timedelta(days=1)
    return d


def add_months(d, n, day=None):
    m = d.month - 1 + n
    y = d.year + m // 12
    m = m % 12 + 1
    if day is None:
        day = d.day
    import calendar
    day = min(day, calendar.monthrange(y, m)[1])
    return D(y, m, day)


def eom(y, m):
    import calendar
    return D(y, m, calendar.monthrange(y, m)[1])


def r10(x):
    return int(round(x / 10.0)) * 10


class Book:
    def __init__(self, code, name, short, seed, coa_extra=None):
        self.code, self.name, self.short = code, name, short
        self.coa = dict(BASE_COA)
        if coa_extra:
            self.coa.update(coa_extra)
        self.rng = random.Random(seed)
        self.partners = {}
        self.vouchers = []
        self.vat = []
        self.opening = []
        self.tags = defaultdict(list)
        self.vat_exclude = set()
        self.errors, self.traps = [], []
        self.bank_over, self.bank_extra = {}, []
        self.hometax_skip, self.hometax_extra = set(), []
        self.card_log, self.card_extra = [], []
        self.assets = []
        self.info = {}
        self.no = {}
        self.evidence = {}
        self.card_partner = None

    # ---------- 기본 ----------
    def p(self, name, kind="일반", corp=True, bno=None):
        if name not in self.partners:
            code = f"{len(self.partners) + 101:05d}"
            self.partners[name] = (code, kind, bno or (bizno(self.rng, corp) if kind != "개인" else ""))
        return name

    def open_bal(self, code, dr=0, cr=0, partner=""):
        self.opening.append((code, partner, dr, cr))

    def post(self, date, lines, tag=None, vat=None):
        lines = [tuple(l) + ("",) * (5 - len(l)) for l in lines]
        lines = [(c, int(dr or 0), int(cr or 0), pt or "", m or "") for c, dr, cr, pt, m in lines]
        sd, sc = sum(l[1] for l in lines), sum(l[2] for l in lines)
        assert sd == sc, (date, lines)
        for l in lines:
            assert l[0] in self.coa, l
            if l[3]:
                self.p(l[3]) if l[3] not in self.partners else None
        vid = len(self.vouchers)
        self.vouchers.append(dict(id=vid, date=date, lines=lines))
        if tag:
            self.tags[tag].append(vid)
        if vat:
            for v in (vat if isinstance(vat, list) else [vat]):
                v = dict(v)
                v["vid"] = vid
                v["date"] = date
                self.vat.append(v)
        return vid

    # ---------- 거래 헬퍼 ----------
    def sale(self, date, cust, supply, memo, acct=401, kind="과세", ar=108, collect=None,
             tag=None, coll_tag=None, coll_acct=103):
        vat = r10(supply * 0.1) if kind == "과세" else 0
        tot = supply + vat
        lines = [(ar, tot, 0, cust, memo), (acct, 0, supply, cust, memo)]
        if vat:
            lines.append((255, 0, vat, cust, memo))
        vid = self.post(date, lines, tag, dict(구분="매출", 거래처=cust, 공급가액=supply, 부가세=vat,
                                                합계=tot, 적요=memo, 유형=kind))
        if collect and collect <= YEAR_END:
            self.post(collect, [(coll_acct, tot, 0, cust, f"{cust} 외상대금 입금"),
                                (ar, 0, tot, cust, f"{cust} 외상대금 입금")], coll_tag)
        return vid, tot

    def purchase(self, date, vendor, supply, acct, memo, kind="과세", ap=251, pay=None, tag=None,
                 pay_tag=None, deduct=True):
        vat = r10(supply * 0.1) if kind == "과세" else 0
        tot = supply + vat
        if vat and deduct:
            lines = [(acct, supply, 0, vendor, memo), (135, vat, 0, vendor, memo), (ap, 0, tot, vendor, memo)]
            vt = kind
        else:
            lines = [(acct, tot, 0, vendor, memo), (ap, 0, tot, vendor, memo)]
            vt = kind if not vat else "불공"
        vid = self.post(date, lines, tag, dict(구분="매입", 거래처=vendor, 공급가액=supply, 부가세=vat,
                                                합계=tot, 적요=memo, 유형=vt))
        if pay and pay <= YEAR_END:
            self.post(pay, [(ap, tot, 0, vendor, f"{vendor} 대금 지급"),
                            (103, 0, tot, vendor, f"{vendor} 대금 지급")], pay_tag)
        return vid, tot

    def card(self, date, merchant, total, acct, memo, deduct=True, user="", tag=None, cat=""):
        cp = self.card_partner
        if deduct:
            sup = int(round(total / 1.1))
            vat = total - sup
            lines = [(acct, sup, 0, merchant, memo), (135, vat, 0, merchant, memo), (253, 0, total, cp, memo)]
            vatrow = dict(구분="매입", 거래처=merchant, 공급가액=sup, 부가세=vat, 합계=total, 적요=memo, 유형="카드")
        else:
            lines = [(acct, total, 0, merchant, memo), (253, 0, total, cp, memo)]
            vatrow = None
        vid = self.post(date, lines, tag, vatrow)
        self.card_log.append(dict(date=date, merchant=merchant, total=total, vid=vid, user=user, cat=cat))
        return vid

    def card_settle(self, opening_amt):
        by_m = defaultdict(int)
        for c in self.card_log:
            by_m[c["date"].month] += c["total"]
        if opening_amt:
            self.post(wd(D(2025, 1, 15)), [(253, opening_amt, 0, self.card_partner, "법인카드 12월 이용대금 결제"),
                                           (103, 0, opening_amt, self.card_partner, "법인카드 12월 이용대금 결제")])
        for m in range(1, 12):
            amt = by_m.get(m, 0)
            if amt:
                d = wd(D(2025, m + 1, 15))
                self.post(d, [(253, amt, 0, self.card_partner, f"법인카드 {m}월 이용대금 결제"),
                              (103, 0, amt, self.card_partner, f"법인카드 {m}월 이용대금 결제")], f"card_settle_{m}")

    def vat_settle(self, opening_payable):
        tax_office = self.p("세무서", "기관", bno="")
        if opening_payable:
            self.post(D(2025, 1, 24), [(261, opening_payable, 0, tax_office, "2024년 2기 확정 부가세 납부"),
                                       (103, 0, opening_payable, tax_office, "2024년 2기 확정 부가세 납부")])
        for q in range(4):
            s, e = D(2025, 3 * q + 1, 1), eom(2025, 3 * q + 3)
            out = sum(v["부가세"] for v in self.vat if s <= v["date"] <= e and v["구분"] == "매출")
            inn = sum(v["부가세"] for v in self.vat if s <= v["date"] <= e and v["구분"] == "매입" and v["유형"] != "불공")
            diff = out - inn
            label = ["2025년 1기 예정", "2025년 1기 확정", "2025년 2기 예정", "2025년 2기 확정"][q]
            lines = [(255, out, 0, tax_office, f"{label} 부가세 정리"), (135, 0, inn, tax_office, f"{label} 부가세 정리")]
            if diff >= 0:
                lines.append((261, 0, diff, tax_office, f"{label} 부가세 정리"))
            else:
                lines.append((120, -diff, 0, tax_office, f"{label} 부가세 환급예정"))
            self.post(e, lines, f"vat_q{q + 1}")
            if q < 3:
                pd = D(2025, 3 * q + 4, 25)
                if diff >= 0:
                    self.post(pd, [(261, diff, 0, tax_office, f"{label} 부가세 납부"),
                                   (103, 0, diff, tax_office, f"{label} 부가세 납부")])
                else:
                    self.post(add_months(pd, 1, 20), [(103, -diff, 0, tax_office, f"{label} 부가세 환급"),
                                                      (120, 0, -diff, tax_office, f"{label} 부가세 환급")])

    def payroll_month(self, m, gross_by_acct, wh, er_share, pay_day=25, memo="급여", er_acct=811, er_split=None):
        d = wd(D(2025, m, pay_day)) if pay_day <= 28 else eom(2025, m)
        lines = [(g[0], g[1], 0, "", g[2] if len(g) > 2 else f"{m}월 {memo}") for g in gross_by_acct if g[1]]
        net = sum(g[1] for g in gross_by_acct) - wh
        lines += [(254, 0, wh, "", f"{m}월 {memo} 원천징수·4대보험"), (103, 0, net, "", f"{m}월 {memo} 지급")]
        vid = self.post(d, lines, f"payroll_{m}")
        return vid

    def remit_withholding(self, m, wh, er_share, er_acct=811):
        """m월분 예수금 + 회사부담 4대보험을 다음달 10일 납부."""
        tax_office = self.p("세무서", "기관", bno="")
        nps = self.p("국민건강보험공단", "기관", bno="")
        d = wd(D(2025, m + 1, 10))
        accts = er_acct if isinstance(er_acct, list) else [(er_acct, er_share)]
        lines = [(254, wh, 0, tax_office, f"{m}월 원천세·4대보험 납부")]
        lines += [(a, amt, 0, nps, f"{m}월 4대보험 회사부담분") for a, amt in accts]
        lines.append((103, 0, wh + er_share, "", f"{m}월 원천세·4대보험 납부"))
        return self.post(d, lines, f"remit_{m}")

    # ---------- 감가상각 ----------
    def asset(self, name, acct, cost, acq, life, accum_open=0, dep_acct=818, residual=0, skip=False):
        self.assets.append(dict(name=name, acct=acct, cost=cost, acq=acq, life=life, accum=accum_open,
                                dep_acct=dep_acct, skip=skip))

    def dep_for_year(self, a):
        if a["acq"].year == 2025:
            months = 12 - a["acq"].month + 1
        else:
            months = 12
        annual = a["cost"] / a["life"]
        dep = int(annual * months / 12)
        remain = a["cost"] - 1000 - a["accum"]
        return max(0, min(dep, remain))

    def post_depreciation(self, date=YEAR_END, tag="dep"):
        lines = []
        for a in self.assets:
            if a["skip"] or a["acct"] == 240:
                continue
            dep = self.dep_for_year(a)
            if dep:
                lines.append((a["dep_acct"], dep, 0, "", f"{a['name']} 감가상각"))
                lines.append((a["acct"] + 1, 0, dep, "", f"{a['name']} 감가상각"))
        if lines:
            self.post(date, lines, tag)

    # ---------- 잔액 ----------
    def balances(self, upto=None, by_partner=False):
        bal = defaultdict(int)
        for c, pt, dr, cr in self.opening:
            bal[(c, pt) if by_partner else c] += dr - cr
        for v in self.vouchers:
            if upto and v["date"] > upto:
                continue
            for c, dr, cr, pt, m in v["lines"]:
                bal[(c, pt) if by_partner else c] += dr - cr
        return bal

    def income_before_tax(self):
        bal = self.balances()
        inc = 0
        for c, b in bal.items():
            if self.coa[c][1] in ("수익", "비용") and c != 998:
                inc -= b
        return inc

    def post_income_tax(self, extra_adj=0):
        inc = self.income_before_tax() + extra_adj
        base = max(inc, 0)
        tax = min(base, 200_000_000) * 0.09 + max(base - 200_000_000, 0) * 0.19
        tax = int(tax * 1.1 // 1000 * 1000)
        prepaid = self.balances()[136]
        tax_office = self.p("세무서", "기관", bno="")
        lines = [(998, tax, 0, tax_office, "2025년 법인세 및 지방소득세 추산")]
        if prepaid > 0:
            use = min(prepaid, tax)
            lines.append((136, 0, use, tax_office, "선납세금 정리"))
            lines.append((261, 0, tax - use, tax_office, "2025년 법인세 등 미지급"))
        else:
            lines.append((261, 0, tax, tax_office, "2025년 법인세 등 미지급"))
        lines = [l for l in lines if l[1] or l[2]]
        return self.post(YEAR_END, lines, "income_tax"), tax

    def fix_opening(self, min_cash=30_000_000):
        """보통예금 최저잔액 확보 후 이월이익잉여금으로 기초 차대 맞춤."""
        ev = []
        for v in self.vouchers:
            for c, dr, cr, pt, m in v["lines"]:
                if c == 103:
                    ev.append((v["date"], v["id"], dr - cr))
        ev.sort()
        open103 = sum(dr - cr for c, pt, dr, cr in self.opening if c == 103)
        run, mn = open103, open103
        for d, i, a in ev:
            run += a
            mn = min(mn, run)
        if mn < min_cash:
            add = (min_cash - mn) // 1_000_000 * 1_000_000 + 1_000_000
            self.opening = [(c, pt, dr + (add if c == 103 else 0), cr) for c, pt, dr, cr in self.opening]
        self.opening = [o for o in self.opening if o[0] != 375]
        diff = sum(dr - cr for c, pt, dr, cr in self.opening)
        if diff >= 0:
            self.opening.append((375, "", 0, diff))
        else:
            self.opening.append((375, "", -diff, 0))

    # ---------- 번호·정답 ----------
    def number(self):
        order = sorted(self.vouchers, key=lambda v: (v["date"], v["id"]))
        cnt = defaultdict(int)
        for v in order:
            cnt[v["date"]] += 1
            self.no[v["id"]] = 50000 + cnt[v["date"]]
        self.order = order

    def vref(self, tag, i=0):
        vid = self.tags[tag][i]
        v = self.vouchers[vid]
        return f"{v['date'].isoformat()} 전표번호 {self.no[vid]}"

    def vrefs(self, tag):
        return ", ".join(self.vref(tag, i) for i in range(len(self.tags[tag])))

    def err(self, 범주, 유형, 위치, 설명, 금액, 바른처리, 자료, 중요도, checks):
        self.errors.append(dict(범주=범주, 유형=유형, 위치=위치, 설명=설명, 금액=int(금액), 바른처리=바른처리,
                                자료=자료, 중요도=중요도, checks=checks))

    def trap(self, 위치, 겉모습, 정상이유, checks):
        self.traps.append(dict(위치=위치, 겉모습=겉모습, 정상이유=정상이유, checks=checks))

    # ---------- 출력 ----------
    def out_dir(self):
        d = os.path.join(ROOT, "장부", self.code)
        os.makedirs(d, exist_ok=True)
        return d

    def write_ledger(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "분개장"
        ws.append([f"회사명 : {self.name}"])
        ws.append(["기간 : 2025-01-01 ~ 2025-12-31"])
        ws.append([])
        ws.append(["전표일자", "전표번호", "계정코드", "계정과목", "차변", "대변", "거래처", "적요"])
        for c in ws[4]:
            c.font = Font(bold=True)
        for v in self.order:
            for c, dr, cr, pt, m in v["lines"]:
                ws.append([v["date"].isoformat(), self.no[v["id"]], c, self.coa[c][0],
                           dr if dr else None, cr if cr else None, pt or None, m])
        ws2 = wb.create_sheet("매입매출장")
        ws2.append(["전표일자", "전표번호", "구분", "거래처", "공급가액", "부가세", "합계", "적요", "유형"])
        for v in sorted(self.vat, key=lambda x: (x["date"], self.no[x["vid"]])):
            ws2.append([v["date"].isoformat(), self.no[v["vid"]], v["구분"], v["거래처"], v["공급가액"], v["부가세"],
                        v["합계"], v["적요"], v["유형"]])
        ws3 = wb.create_sheet("계정과목")
        ws3.append(["계정코드", "계정과목", "구분"])
        for c in sorted(self.coa):
            ws3.append([c, self.coa[c][0], self.coa[c][1]])
        ws4 = wb.create_sheet("거래처")
        ws4.append(["거래처코드", "거래처명", "구분", "사업자등록번호"])
        for n, (code, kind, bno) in sorted(self.partners.items(), key=lambda x: x[1][0]):
            ws4.append([code, n, kind, bno or None])
        ws5 = wb.create_sheet("기초잔액")
        ws5.append(["기초잔액 (2025-01-01)"])
        ws5.append(["계정코드", "계정과목", "거래처", "차변", "대변"])
        for c, pt, dr, cr in sorted(self.opening, key=lambda x: (x[0], x[1])):
            ws5.append([c, self.coa[c][0], pt or None, dr or None, cr or None])
        for w in (ws, ws2, ws3, ws4, ws5):
            for col, width in zip("ABCDEFGHI", [12, 10, 10, 16, 14, 14, 20, 40, 10]):
                w.column_dimensions[col].width = width
        path = os.path.join(self.out_dir(), f"{self.short}_분개장_2025_v1.0.xlsx")
        wb.save(path)
        info = dict(self.info)
        with open(os.path.join(self.out_dir(), f"{self.short}_회사정보_v1.0.json"), "w", encoding="utf-8") as f:
            json.dump(info, f, ensure_ascii=False, indent=2)
        return path

    def ev_path(self, title):
        d = os.path.join(self.out_dir(), "증빙")
        os.makedirs(d, exist_ok=True)
        return os.path.join(d, f"{self.short}_{title}_2025_v1.0.xlsx")

    def write_bank(self, bank_name="국민은행", acct_no="000-00-0000-000"):
        rows = []
        for v in self.vouchers:
            amt = sum(dr - cr for c, dr, cr, pt, m in v["lines"] if c == 103)
            if not amt and not any(c == 103 for c, *_ in v["lines"]):
                continue
            ln = [l for l in v["lines"] if l[0] == 103][0]
            other = [l for l in v["lines"] if l[0] != 103 and l[3]]
            name = ln[3] or (other[0][3] if other else "")
            memo = ln[4]
            o = self.bank_over.get(v["id"], {})
            amt = o.get("amount", amt)
            name = o.get("name", name)
            if o.get("drop"):
                continue
            rows.append((v["date"], self.no[v["id"]], amt, name, o.get("memo", memo)))
        for d, amt, name, memo in self.bank_extra:
            rows.append((d, 99999, amt, name, memo))
        rows.sort(key=lambda r: (r[0], r[1]))
        bal = sum(dr - cr for c, pt, dr, cr in self.opening if c == 103)
        wb = Workbook()
        ws = wb.active
        ws.title = "거래내역"
        ws.append([f"{bank_name} 기업 입출금 거래내역조회"])
        ws.append([f"계좌번호 {acct_no}  예금주 {self.name}  조회기간 2025-01-01 ~ 2025-12-31"])
        ws.append([])
        ws.append(["거래일자", "적요", "기재내용", "출금액", "입금액", "거래후잔액"])
        ws.append(["2025-01-01", "", "전기이월", None, None, bal])
        for d, _, amt, name, memo in rows:
            bal += amt
            short = "이체입금" if amt > 0 else "이체출금"
            if "카드" in memo:
                short = "카드대금"
            elif "급여" in memo and amt < 0:
                short = "급여이체"
            elif "부가세" in memo or "원천세" in memo or "법인세" in memo:
                short = "국세납부"
            ws.append([d.isoformat(), short, name or memo[:12], -amt if amt < 0 else None, amt if amt > 0 else None, bal])
        for col, width in zip("ABCDEF", [12, 10, 26, 14, 14, 16]):
            ws.column_dimensions[col].width = width
        path = self.ev_path("통장거래내역")
        wb.save(path)
        return os.path.basename(path), bal

    def write_hometax(self):
        rows = []
        rng = random.Random(sum(map(ord, self.code)) * 7)
        for v in self.vat:
            if v["유형"] not in ("과세", "영세", "면세", "불공", "수입"):
                continue
            if v["vid"] in self.hometax_skip:
                continue
            rows.append(dict(v, 발급일자=v["date"] + dt.timedelta(days=rng.randint(0, 5))))
        for e in self.hometax_extra:
            rows.append(e)
        wb = Workbook()
        wb.remove(wb.active)
        for side in ("매출", "매입"):
            ws = wb.create_sheet(f"{side}")
            ws.append([f"홈택스 전자(세금)계산서 {side} 목록조회 (작성일자 2025-01-01 ~ 2025-12-31)"])
            ws.append([f"{'공급자' if side == '매출' else '공급받는자'}: {self.name} ({self.info.get('사업자번호', '')})"])
            ws.append(["작성일자", "승인번호", "발급일자", "종류", "상호", "사업자등록번호", "공급가액", "세액", "합계금액", "품목"])
            for v in sorted([r for r in rows if r["구분"] == side], key=lambda r: r["date"]):
                kind = {"과세": "일반 세금계산서", "불공": "일반 세금계산서", "영세": "영세율 세금계산서",
                        "면세": "계산서", "수입": "수입세금계산서"}[v["유형"]]
                bno = self.partners.get(v["거래처"], ("", "", ""))[2]
                ap = v.get("승인번호") or f"{v['date'].strftime('%Y%m%d')}-{rng.randint(10000000, 99999999)}-{rng.randint(10000000, 99999999)}"
                ws.append([v["date"].isoformat(), ap, v["발급일자"].isoformat(), kind, v["거래처"], bno,
                           v["공급가액"], v["부가세"], v["합계"], v.get("품목") or v["적요"]])
            for col, width in zip("ABCDEFGHIJ", [12, 30, 12, 16, 20, 15, 14, 12, 14, 36]):
                ws.column_dimensions[col].width = width
        path = self.ev_path("홈택스_전자세금계산서목록")
        wb.save(path)
        return os.path.basename(path)

    def write_answers(self):
        os.makedirs(os.path.join(ROOT, "정답지"), exist_ok=True)
        out = {"회사코드": self.code, "상호": self.name, "업종": self.info.get("종목", ""), "오류": [], "함정": []}
        idx = {"회사코드": self.code, "오류": [], "함정": []}
        for i, e in enumerate(self.errors, 1):
            eid = f"{self.code}-E{i:02d}"
            out["오류"].append({"id": eid, "범주": e["범주"], "유형": e["유형"], "위치": e["위치"], "설명": e["설명"],
                               "금액": e["금액"], "바른 처리": e["바른처리"], "발견에 필요한 자료": e["자료"],
                               "실무 중요도": e["중요도"]})
            idx["오류"].append({"id": eid, "checks": e["checks"]})
        for i, t in enumerate(self.traps, 1):
            tid = f"{self.code}-T{i:02d}"
            out["함정"].append({"id": tid, "위치": t["위치"], "겉모습": t["겉모습"], "정상인 이유": t["정상이유"]})
            idx["함정"].append({"id": tid, "checks": t["checks"]})
        with open(os.path.join(ROOT, "정답지", f"{self.code}_정답지_v1.0.json"), "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, indent=2)
        os.makedirs(os.path.join(ROOT, "출제기", "위치색인"), exist_ok=True)
        idx["vat_exclude"] = sorted(f"{self.vouchers[v]['date'].isoformat()}|{self.no[v]}" for v in self.vat_exclude)
        idx["evidence"] = self.evidence
        with open(os.path.join(ROOT, "출제기", "위치색인", f"{self.code}_위치색인_v1.0.json"), "w", encoding="utf-8") as f:
            json.dump(idx, f, ensure_ascii=False, indent=2)
        return out

    def vcheck(self, tag, code, i=0):
        vid = self.tags[tag][i]
        return {"type": "voucher", "date": self.vouchers[vid]["date"].isoformat(), "no": self.no[vid], "code": code}

    @staticmethod
    def acheck(code):
        return {"type": "account", "code": code}

    def echeck(self, fname, text):
        return {"type": "evidence", "file": fname, "text": text}
