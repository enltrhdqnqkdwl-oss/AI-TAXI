"""정상 장부 생성기.

1) build_operating(): 1년치 영업 거래(매출·급여·임차료·경비·매입 등)
2) (오류·함정 준비 단계가 여기 끼어든다)
3) finalize(): 카드대금·현금 인출·결산 분개·부가세 정리·법인세·기초 잔액

'정상 장부'는 판단기준표 v3.0의 13개 기준 어디에도 걸리지 않아야 한다.
모든 금액은 원 단위 정수로 이 스크립트가 계산한다.
"""
from datetime import date, timedelta

import accounts as A
from model import Ledger, Line, YEAR, START, END, bizday, month_day
import ledger_format as F


def r(x, unit=1000):
    """unit 단위 반올림."""
    return int(round(x / unit)) * unit


def corp_tax(pretax):
    """법인세 약식 계산(지방소득세 10% 포함). 세율 구간은 가정값 — 실제 산출세액은 세무조정 후 확정."""
    brackets = [(200_000_000, 0.10), (20_000_000_000, 0.20), (300_000_000_000, 0.22), (None, 0.25)]
    tax, low = 0, 0
    for top, rate in brackets:
        if top is None or pretax <= top:
            tax += (pretax - low) * rate
            break
        tax += (top - low) * rate
        low = top
    return int(tax * 1.1) // 10 * 10


class Generator:
    def __init__(self, profile, rng):
        self.p = profile
        self.rng = rng
        self.ind = A.INDUSTRIES[profile["industry"]]
        self.detail = profile["detail"]
        self.rev = profile["revenue"]
        self.s = max(0.2, min(10.0, self.rev / 1_000_000_000))
        # 거래 건수 배율: 회사가 클수록 전표가 많다(10억 = 1배, 500억 ≈ 23배)
        self.k = max(1.0, self.rev / 1_000_000_000) ** 0.8
        self.ek = max(1.0, profile["employees"] / 8) ** 0.7
        self.L = Ledger()
        # margin: 목표 세전이익률. 오류·함정이 setup에서 바꿀 수 있다(B-8 오류 → 확실한 이익, 세전손실 함정 → 손실)
        # evidence: 급여대장 증빙을 함께 만드는 시험지(심사 v2.1). 부서를 정하고 제조업이면 생산 부서 인건비를 '임금'으로 나눈다
        self.opt = {"opening_allowance": True, "fx": None, "margin": None, "loss": False, "evidence": False}
        self.payroll_rows = []
        self.assets = []
        self.card = []
        self.notes = []
        self._seen = {}
        self._setup_company()

    # ── 기본 정보 ───────────────────────────────────────────
    def _name(self):
        return self.rng.choice(A.SURNAMES) + self.rng.choice(A.GIVEN)

    def _setup_company(self):
        rng = self.rng
        ind = self.p["industry"]
        name = "(주)" + rng.choice(A.COMPANY_PREFIX) + rng.choice(A.COMPANY_SUFFIX[ind])
        self.ceo = self._name()
        n = self.p["employees"]
        avg = max(2_300_000, min(4_200_000, 0.2 * self.rev / 12 / max(n, 1)))
        self.employees = []
        used = {self.ceo}
        for _ in range(n):
            nm = self._name()
            tries = 0
            while nm in used and tries < 50:
                nm = self._name()
                tries += 1
            if nm in used:
                nm = f"{nm}{len(used)}"
            used.add(nm)
            sal = r(avg * rng.uniform(0.8, 1.25), 10_000)
            self.employees.append({"name": nm, "salary": sal, "years": rng.randint(1, 9)})
        self.payroll = sum(e["salary"] for e in self.employees)
        self.L.company = {
            "name": name, "industry": ind, "ceo": self.ceo,
            "period": f"{YEAR}-01-01 ~ {YEAR}-12-31", "closing_date": f"{YEAR}-12-31",
            "employees": n, "pension": self.p["pension"], "balance_rule": F.BALANCE_RULE_TEXT,
        }
        self.rent = max(500_000, r(2_000_000 * self.s, 100_000))
        self.loan = max(20_000_000, r(0.1 * self.rev, 10_000_000))
        self.interest = r(self.loan * 0.048 / 12, 10)
        self.landlord = "(주)" + rng.choice(["누리빌딩", "한결타워", "다온프라자"])
        self.bank = rng.choice(["한빛은행", "누리은행", "다온은행"])
        self.cardco = rng.choice(["한빛카드", "누리카드"])

    # ── 전표 도우미 ─────────────────────────────────────────
    def je(self, d, dr, cr, party="", memo="", tag=""):
        """dr/cr: [(계정, 금액) 또는 (계정, 금액, 거래처)]"""
        lines = []
        for side, items in (("dr", dr), ("cr", cr)):
            for it in items:
                acct, amt = it[0], int(it[1])
                if amt == 0:
                    continue
                pty = it[2] if len(it) > 2 else party
                lines.append(Line(acct, dr=amt if side == "dr" else 0, cr=amt if side == "cr" else 0,
                                  party=pty, memo=memo))
        return self.L.add(d, lines, tag)

    def vat(self, x):
        return x // 10 if self.detail else 0

    def rand_day(self, m, lo=1, hi=28):
        return bizday(month_day(m, self.rng.randint(lo, hi)))

    def is_free(self, d, keys, days=3):
        return all(all(abs((d - x).days) > days for x in self._seen.get(k, ())) for k in keys)

    def register(self, d, keys):
        for k in keys:
            self._seen.setdefault(k, []).append(d)

    def _unique(self, d, supply, keys_fn, unit=100, days=3):
        """같은 거래처·계정·금액이 가까운 날짜에 우연히 겹치지 않도록(우연한 '중복처럼 보이는' 전표 방지)
        겹치면 금액을 unit만큼 올린다. 난수를 더 쓰지 않으므로 결과는 항상 같다."""
        while not self.is_free(d, keys_fn(supply), days):
            supply += unit
        self.register(d, keys_fn(supply))
        return supply

    def bank_keys(self, party, acct, vat=True):
        return lambda s: [(party, acct, s), (party, "보통예금", s + (self.vat(s) if vat else 0))]

    def expense_bank(self, d, acct, supply, party, memo, vat=True, tag="", unique=True):
        if unique:
            supply = self._unique(d, supply, self.bank_keys(party, acct, vat))
        v = self.vat(supply) if vat else 0
        dr = [(acct, supply)] + ([("부가세대급금", v)] if v else [])
        return self.je(d, dr, [("보통예금", supply + v)], party, memo, tag)

    def expense_card(self, d, acct, supply, vendor, memo, vat=True):
        supply = self._unique(d, supply, lambda s: [(vendor, acct, s),
                                                    (self.cardco, "미지급금", s + (self.vat(s) if vat else 0))])
        v = self.vat(supply) if vat else 0
        e = self.je(d, [(acct, supply)] + ([("부가세대급금", v)] if v else []),
                    [("미지급금", supply + v, self.cardco)], vendor, memo, "card")
        self.card.append((d, supply + v))
        return e

    def expense_cash(self, d, acct, amt, memo):
        amt = self._unique(d, amt, lambda s: [("", acct, s), ("", "현금", s)])
        return self.je(d, [(acct, amt)], [("현금", amt)], "", memo)

    def cnt(self, lo, hi, mult):
        return max(0, int(round(self.rng.randint(lo, hi) * mult)))

    # ── 1) 영업 거래 ────────────────────────────────────────
    def build_operating(self):
        rng = self.rng
        if self.opt["margin"] is None:
            self.opt["margin"] = rng.uniform(0.04, 0.12)
        if self.opt["fx"] is None:
            self.opt["fx"] = rng.random() < 0.3
        self._sales()
        self._payroll()
        self._fixed_costs()
        self._card_and_misc()
        self._assets_and_insurance()
        if self.opt["fx"]:
            self._fx_deposit()
        self._opening_settlements()
        self._purchases()            # 원가는 마지막: 다른 비용을 보고 목표 이익률에 맞춘다

    def _sales(self):
        rng, ind, detail = self.rng, self.ind, self.detail
        w = [1 + rng.uniform(-0.15, 0.15) for _ in range(12)]
        w[11] *= 1.08
        tot = sum(w)
        actual = self.rev * rng.uniform(0.95, 1.05)       # 목표의 ±5% → 딱 떨어지는 숫자 방지
        self.month_sales = [actual * x / tot for x in w]
        open_ar = {}
        for c in rng.sample(ind["customers"], 3):
            open_ar[c] = r(self.month_sales[0] * rng.uniform(0.3, 0.5) * (1.1 if detail else 1.0))
        self.open_ar = open_ar
        for c, amt in open_ar.items():
            d = bizday(date(YEAR, 1, 1) + timedelta(days=rng.randint(7, 45)))
            self.je(d, [("보통예금", amt)], [("외상매출금", amt)], c, "외상대금 입금")
        self.sales_total = 0
        for m in range(1, 13):
            n = max(1, self.cnt(4, 7, self.k))
            ws = [rng.uniform(0.5, 1.5) for _ in range(n)]
            sw = sum(ws)
            for x in ws:
                supply = r(self.month_sales[m - 1] * x / sw)
                c = rng.choice(ind["customers"])
                d = self.rand_day(m)
                supply = self._unique(d, supply, lambda s: [(c, "매출", s)], unit=1000, days=400)
                v = self.vat(supply)
                self.sales_total += supply
                self.je(d, [("외상매출금", supply + v)],
                        [(ind["sales"], supply)] + ([("부가세예수금", v)] if v else []), c, ind["sales_memo"])
                dd = bizday(d + timedelta(days=rng.randint(20, 50)))
                if dd <= END:
                    self.je(dd, [("보통예금", supply + v)], [("외상매출금", supply + v)], c, "외상대금 입금")

    def _assign_departments(self):
        """증빙 시험지: 직원마다 부서를 정한다. 다른 난수에 영향이 없도록 따로 만든 난수를 쓴다."""
        import random
        rng = random.Random(f"dept-{self.rev}-{len(self.employees)}-{self.p['industry']}")
        mfg = self.p["industry"] == "제조업"
        n = len(self.employees)
        n_prod = max(1, round(n * 0.6)) if mfg and n >= 2 else 0
        office = ["관리부", "영업부"] if mfg else ["관리부", "영업부", "개발팀"]
        for i, e in enumerate(self.employees):
            e["dept"] = "생산부" if i < n_prod else rng.choice(office)
            e["no"] = f"E{i + 1:03d}"

    def _payroll(self):
        detail = self.detail
        G = self.payroll
        W = r(G * 0.124, 10) if detail else 0
        pension_co = r(G * 0.0475, 10) if detail else 0
        health_co = r(G * 0.0575, 10) if detail else 0
        self.withhold = W
        prod = 0
        if self.opt["evidence"]:
            self._assign_departments()
            prod = sum(e["salary"] for e in self.employees if e["dept"] == "생산부")
        for m in range(1, 13):
            d = bizday(month_day(m, 25), backward=True)
            wage = [("임금", prod), ("급여", G - prod)] if prod else [("급여", G)]
            self.je(d, wage, [("예수금", W), ("보통예금", G - W)], "", f"{m}월 급여 지급", tag=f"payroll_{m}")
            if self.opt["evidence"]:
                for e in self.employees:
                    self.payroll_rows.append({"귀속연월": f"{YEAR}-{m:02d}", "지급일": d, "사번": e["no"], "성명": e["name"],
                                              "부서": e["dept"], "기본급": e["salary"], "식대(비과세)": 0, "지급합계": e["salary"]})
            if detail:
                prev = f"{m - 1}월분" if m > 1 else "전년 12월분"
                self.je(bizday(month_day(m, 10)), [("예수금", W), ("세금과공과", pension_co), ("복리후생비", health_co)],
                        [("보통예금", W + pension_co + health_co)], "", f"{prev} 원천세·4대보험 납부")
            if self.p["pension"] == "DC형":
                c = r(G / 12, 10)
                self.je(d, [("퇴직급여", c)], [("보통예금", c)], self.bank + " 퇴직연금", f"{m}월 DC형 퇴직연금 부담금",
                        tag="dc_contrib")

    def _fixed_costs(self):
        rng = self.rng
        for m in range(1, 13):
            self.expense_bank(bizday(month_day(m, 1)), "임차료", self.rent, self.landlord,
                              f"{m}월분 사무실 임차료", tag=f"rent_{m}", unique=False)
            self.je(bizday(month_day(m, 25), backward=True), [("이자비용", self.interest)],
                    [("보통예금", self.interest)], self.bank, f"{m}월분 차입금 이자", tag=f"interest_{m}")
            self.expense_bank(bizday(month_day(m, 20)), "지급수수료", 200_000, "바른세무회계사무소",
                              f"{m}월 기장수수료", unique=False)
            self.expense_bank(bizday(month_day(m, 18)), "통신비", r((110_000 + rng.randint(0, 30_000)) * self.ek, 10),
                              "누리텔레콤", f"{m}월 인터넷·전화요금")
            self.expense_bank(bizday(month_day(m, 22)), "수도광열비",
                              r(250_000 * self.s * rng.uniform(0.8, 1.3) * (1.3 if m in (1, 2, 7, 8) else 1), 10),
                              "한국전력공사", f"{m}월 전기요금")
            if m % 3 == 0:
                amt = r(rng.randint(15_000, 70_000) * self.s, 10)
                self.je(bizday(month_day(m, 21)), [("보통예금", amt)], [("이자수익", amt)], self.bank, "보통예금 이자")
        for m in (6, 12):
            self.je(bizday(month_day(m, 30), backward=True), [("세금과공과", 145_000)], [("보통예금", 145_000)],
                    "관할 구청", f"{m}월 자동차세 납부")

    def _card_and_misc(self):
        rng, ind = self.rng, self.ind
        welfare = ["직원 점심 식대", "야근 식대", "사무실 커피·다과 구입", "직원 회식비", "생수 구입"]
        welfare_v = ["소담식당", "해오름분식", "온기커피", "다정한찬", "행복마트"]
        ent = ["거래처 접대 식사", "거래처 미팅 식대"]
        ent_v = ["청담한우", "바다향횟집", "한정식 담연"]
        ek = self.ek
        for m in range(1, 13):
            for _ in range(self.cnt(2, 4, ek)):
                self.expense_card(self.rand_day(m), "복리후생비", r(rng.randint(40_000, 350_000), 100),
                                  rng.choice(welfare_v), rng.choice(welfare))
            for _ in range(self.cnt(0, 2, ek)):
                self.expense_card(self.rand_day(m), "기업업무추진비", r(rng.randint(80_000, 450_000), 100),
                                  rng.choice(ent_v), rng.choice(ent), vat=False)
            for _ in range(self.cnt(1, 2, ek)):
                self.expense_card(self.rand_day(m), "차량유지비", r(rng.randint(60_000, 180_000), 100),
                                  rng.choice(["누리주유소", "한빛셀프주유소"]), "업무용 차량 주유비")
            if rng.random() < 0.5:
                self.expense_card(self.rand_day(m), "소모품비", r(rng.randint(20_000, 200_000), 100),
                                  "오피스나라", "사무용품 구입")
            if ind["inventory"] is not None:
                self.expense_bank(bizday(month_day(m, 27), backward=True), "운반비",
                                  r(rng.randint(150_000, 400_000) * self.s, 100), "한결택배", f"{m}월 택배비")
            if rng.random() < 0.7:
                self.expense_bank(self.rand_day(m), "소모품비", r(rng.randint(100_000, 600_000), 100),
                                  "(주)사무나라", rng.choice(["복합기 토너 구입", "사무용품 일괄 구입", "포장재 구입"]),
                                  tag="misc_supply")
            if rng.random() < 0.3:
                self.expense_bank(self.rand_day(m), "광고선전비", r(rng.randint(200_000, 1_500_000) * self.s, 1000),
                                  "(주)온라인애드", "온라인 광고비")
            if rng.random() < 0.2:
                self.expense_bank(self.rand_day(m), "도서인쇄비", r(rng.randint(30_000, 150_000), 100),
                                  "다온인쇄", "명함 인쇄")
            if rng.random() < 0.2:
                self.expense_bank(self.rand_day(m), "수선비", r(rng.randint(100_000, 900_000), 1000),
                                  "한결설비", rng.choice(["사무실 문 손잡이 수리", "창고 조명 교체", "복합기 수리"]))
            for _ in range(rng.randint(1, 3)):
                amt = r(rng.randint(8_000, 60_000), 100)
                self.expense_cash(self.rand_day(m), "여비교통비", amt, rng.choice(["택시비", "주차비", "시내 교통비"]))

    def _assets_and_insurance(self):
        rng, ind = self.rng, self.ind
        self.assets.append({"acct": "비품", "name": "사무용 집기", "cost": r(8_000_000 * self.s, 10_000),
                            "acq": date(2023, 3, 1)})
        self.assets.append({"acct": "비품", "name": "업무용 컴퓨터", "cost": r(5_000_000 * self.s, 10_000),
                            "acq": date(2024, 6, 1)})
        self.assets.append({"acct": "차량운반구", "name": "업무용 승합차", "cost": 32_000_000, "acq": date(2024, 1, 1)})
        if ind["machinery"]:
            self.assets.append({"acct": "기계장치", "name": "생산 설비", "cost": r(120_000_000 * self.s, 1_000_000),
                                "acq": date(2022, 7, 1)})
        d = self.rand_day(rng.randint(3, 9))
        cost = r(4_500_000 * max(self.s, 0.5), 10_000)
        self.expense_bank(d, "비품", cost, "(주)누리컴퓨터", "업무용 노트북 3대 구입", tag="asset_buy")
        self.assets.append({"acct": "비품", "name": "업무용 노트북", "cost": cost, "acq": d})
        self.ins = r(1_200_000 * max(self.s, 0.5), 10_000)
        self.je(bizday(date(YEAR, 7, 1)), [("선급비용", self.ins)], [("보통예금", self.ins)],
                "한빛화재보험(주)", "화재보험 신규 가입(2026.07~2027.06)", tag="prepaid_pay")

    def _fx_deposit(self):
        """외화예금: 기초 잔액 + 수출대금 입금 1건. 기말 환산은 finalize에서."""
        rng = self.rng
        self.fx_rate0 = rng.randint(1420, 1480)                 # 전기말 환율(가정)
        self.fx_usd0 = r(rng.uniform(10_000, 60_000) * max(self.s, 0.5), 100)
        self.fx_book0 = self.fx_usd0 * self.fx_rate0
        m = rng.randint(3, 10)
        d = self.rand_day(m)
        usd = r(rng.uniform(5_000, 30_000) * max(self.s, 0.5), 100)
        rate = rng.randint(1350, 1500)
        self.je(d, [("외화예금", usd * rate)], [(self.ind["sales"], usd * rate)], "Global Partners Co.",
                f"수출 대금 입금(USD {usd:,}, 환율 {rate:,}원)", tag="fx_in")
        self.fx_usd = self.fx_usd0 + usd
        self.fx_book = self.fx_book0 + usd * rate
        while True:
            self.fx_rate_end = rng.randint(1330, 1500)
            if self.fx_usd * self.fx_rate_end != self.fx_book:
                break

    def _opening_settlements(self):
        rng = self.rng
        self.open_card = r(1_500_000 * max(self.s, 0.5) * self.ek)
        self.je(bizday(date(YEAR, 1, 15)), [("미지급금", self.open_card)], [("보통예금", self.open_card)],
                self.cardco, "전년 12월 카드대금 결제")
        if self.detail:
            self.open_vat = r(self.rev / 2 * 0.1 * 0.35 * rng.uniform(0.8, 1.1), 10)
            self.je(bizday(date(YEAR, 1, 25)), [("미지급세금", self.open_vat)], [("보통예금", self.open_vat)],
                    "관할 세무서", "전년 2기 확정 부가세 납부")
        else:
            self.open_vat = 0
        # 전년도 법인세(3월 말 납부)
        self.open_tax = 0 if self.opt["loss"] else r(self.rev * rng.uniform(0.04, 0.08) * 0.11, 10_000)
        if self.open_tax:
            self.je(bizday(date(YEAR, 3, 31), backward=True), [("미지급법인세", self.open_tax)],
                    [("보통예금", self.open_tax)], "관할 세무서", "전년도 법인세 납부")

    def _expense_so_far(self):
        tot = 0
        for e in self.L.entries:
            for l in e.lines:
                if A.nature(l.account) == "비용":
                    tot += l.dr - l.cr
        return tot

    def _purchases(self):
        """목표 이익률에 맞춰 원가를 정하고 매입 전표를 만든다."""
        rng, ind, detail = self.rng, self.ind, self.detail
        has_inv = ind["inventory"] is not None
        revenue = self.sales_total + sum(l.cr for e in self.L.entries for l in e.lines
                                         if A.nature(l.account) == "수익" and e.tag != "")
        revenue += sum(l.cr for e in self.L.entries for l in e.lines if l.account == "이자수익")
        est = self._expense_so_far()
        est += sum(self.depreciation_lines().values())
        if self.p["pension"] in ("DB형", "없음"):
            est += self.payroll
        est += self.ins // 2 + r(self.month_sales[-1] * 0.015, 10)
        cost_total = revenue * (1 - self.opt["margin"]) - est
        cost_total = max(cost_total, revenue * 0.15)
        self.cost_total = cost_total
        self.open_inv = r(cost_total / 12) if has_inv else 0
        self.end_inv = r(self.open_inv * rng.uniform(0.9, 1.15)) if has_inv else 0
        purchase_total = cost_total + (self.end_inv - self.open_inv) if (has_inv and detail) else cost_total
        open_ap = {}
        for s_ in rng.sample(ind["suppliers"], 3):
            open_ap[s_] = r(purchase_total / 12 * rng.uniform(0.25, 0.4) * (1.1 if detail else 1.0))
        self.open_ap = open_ap
        for s_, amt in open_ap.items():
            self.je(bizday(date(YEAR, 1, 10)), [("외상매입금", amt)], [("보통예금", amt)], s_, "외상대금 지급")
        debit_acct = ind["inventory"] if (has_inv and detail) else ind["cogs"]
        pw = [1 + rng.uniform(-0.15, 0.15) for _ in range(12)]
        ptot = sum(pw)
        for m in range(1, 13):
            n = max(1, self.cnt(3, 5, self.k))
            ws = [rng.uniform(0.5, 1.5) for _ in range(n)]
            sw = sum(ws)
            payable = {}
            for x in ws:
                supply = r(purchase_total * pw[m - 1] / ptot * x / sw)
                s_ = rng.choice(ind["suppliers"])
                pdate = self.rand_day(m)
                supply = self._unique(pdate, supply, lambda s: [(s_, "매입", s)], unit=1000, days=400)
                v = self.vat(supply)
                self.je(pdate, [(debit_acct, supply)] + ([("부가세대급금", v)] if v else []),
                        [("외상매입금", supply + v)], s_, ind["purchase_memo"])
                payable[s_] = payable.get(s_, 0) + supply + v
            if m < 12:
                for s_ in sorted(payable):
                    self.je(bizday(month_day(m + 1, 10)), [("외상매입금", payable[s_])],
                            [("보통예금", payable[s_])], s_, "외상대금 지급")
        self.purchase_acct = debit_acct

    # ── 3) 결산 마무리 ──────────────────────────────────────
    def finalize(self):
        self._card_payments()
        self._cash_withdrawals()
        self._closing_entries()
        self._loss_adjust()
        if self.detail:
            self._vat_settlements()
        self._income_tax()
        self._opening()

    def _card_payments(self):
        by_m = {}
        for d, amt in self.card:
            by_m[d.month] = by_m.get(d.month, 0) + amt
        for m in range(1, 12):
            if by_m.get(m):
                self.je(bizday(month_day(m + 1, 15)), [("미지급금", by_m[m])], [("보통예금", by_m[m])],
                        self.cardco, f"{m}월 카드대금 결제", tag="card_pay")

    def _cash_withdrawals(self):
        self.open_cash = 300_000
        bal = self.open_cash
        events = sorted((e.date, e.seq, l.dr - l.cr) for e in self.L.entries for l in e.lines if l.account == "현금")
        for d, _, delta in events:
            while bal + delta < 100_000:
                wd = bizday(d - timedelta(days=1), backward=True)
                if wd < START or wd.month != d.month:
                    wd = d
                self.je(wd, [("현금", 1_000_000)], [("보통예금", 1_000_000)], "", "현금 인출", tag="cash_wd")
                bal += 1_000_000
            bal += delta

    def depreciation_lines(self, exclude=()):
        """자산 대장으로 당기 감가상각비 계산(정액법·5년·잔존가치 0·월할)."""
        per_acct = {}
        for a in self.assets:
            if a["name"] in exclude:
                continue
            life_m = 60
            if a["acq"].year < YEAR:
                used = (YEAR - 1 - a["acq"].year) * 12 + (12 - a["acq"].month + 1)
                acc = a["cost"] * min(used, life_m) // life_m
                months = min(12, life_m - min(used, life_m))
            else:
                acc = 0
                months = 12 - a["acq"].month + 1
            a["open_acc"] = acc
            dep = min(a["cost"] - acc, a["cost"] * months // life_m)
            per_acct[a["acct"]] = per_acct.get(a["acct"], 0) + dep
        return per_acct

    def _closing_entries(self):
        Lg = self.L
        per = self.depreciation_lines()
        Lg.add(END, [Line("감가상각비", dr=sum(per.values()), memo="당기 감가상각비 계상")] +
               [Line(A.ACCUM[k], cr=v, memo=f"{k} 감가상각비 계상") for k, v in sorted(per.items())], tag="dep")
        ar_end = sum(self.open_ar.values()) + Lg.movements()["외상매출금"]
        self.open_allow = r(sum(self.open_ar.values()) * 0.01, 10) if self.opt["opening_allowance"] else 0
        add = r(ar_end * 0.01, 10) - self.open_allow
        if add > 0:
            self.je(END, [("대손상각비", add)], [("대손충당금", add)], "", "외상매출금 대손충당금 설정(1%)", tag="allowance")
        self.open_retire = sum(e["salary"] * e["years"] for e in self.employees)
        inc = self.payroll
        if self.p["pension"] == "DB형":
            self.open_plan_asset = r(self.open_retire * 0.7, 10)
            contrib = r(inc * 0.9, 10)
            self.je(bizday(date(YEAR, 12, 20), backward=True), [("퇴직연금운용자산", contrib)],
                    [("보통예금", contrib)], self.bank + " 퇴직연금", "DB형 퇴직연금 부담금 납입", tag="db_contrib")
        else:
            self.open_plan_asset = 0
        if self.p["pension"] in ("DB형", "없음"):
            self.je(END, [("퇴직급여", inc)], [("퇴직급여충당부채", inc)], "", "퇴직급여충당부채 설정", tag="retire_accrual")
        else:
            self.open_retire = 0
        if Lg.by_tag("prepaid_pay"):
            amt = Lg.one("prepaid_pay").total()
            self.je(END, [("보험료", amt * 6 // 12)], [("선급비용", amt * 6 // 12)], "한빛화재보험(주)",
                    "화재보험료 기간경과분 대체", tag="prepaid_transfer")
        if self.ind["inventory"] and self.detail:
            inv = self.ind["inventory"]
            purchases = sum(l.dr for e in Lg.entries for l in e.lines if l.account == inv)
            cogs = self.open_inv + purchases - self.end_inv
            self.je(END, [(self.ind["cogs"], cogs)], [(inv, cogs)], "", "기말 매출원가 대체", tag="cogs")
        if self.opt["fx"]:
            diff = self.fx_usd * self.fx_rate_end - self.fx_book
            memo = f"외화예금 기말 환산(USD {self.fx_usd:,} × {self.fx_rate_end:,}원)"
            if diff > 0:
                self.je(END, [("외화예금", diff)], [("외화환산이익", diff)], self.bank, memo, tag="fx_reval")
            else:
                self.je(END, [("외화환산손실", -diff)], [("외화예금", -diff)], self.bank, memo, tag="fx_reval")

    def pretax(self):
        mv = self.L.movements()
        rev = sum(v for a, v in mv.items() if A.nature(a) == "수익")
        exp = sum(v for a, v in mv.items() if A.nature(a) == "비용" and a != "법인세비용")
        return rev - exp

    def _loss_adjust(self):
        """세전손실 함정: 목표대로 손실이 나지 않았으면 하반기 대형 광고비로 손실을 만든다."""
        if not self.opt["loss"]:
            return
        pt = self.pretax()
        target = -int(self.rev * self.rng.uniform(0.06, 0.09))
        if pt > target:
            # 모자란 금액이 10만원 단위 반올림으로 0원이 되면 빈 전표가 돼 생성이 실패한다 → 최소 10만원
            amt = max(r(pt - target, 100_000), 100_000)
            self.expense_bank(bizday(date(YEAR, 11, 27), backward=True), "광고선전비", amt, "(주)온라인애드",
                              "하반기 브랜드 광고 캠페인 집행", unique=False, tag="loss_ad")

    def _vat_settlements(self):
        """1기(1~6월)는 7/25 확정신고 때 정리·납부, 2기(7~12월)는 12/31에 상계해 미지급세금으로."""
        Lg = self.L
        for half, (s, e) in enumerate(((date(YEAR, 1, 1), date(YEAR, 6, 30)),
                                       (date(YEAR, 7, 1), date(YEAR, 12, 31))), 1):
            out = sum(l.cr for x in Lg.entries if s <= x.date <= e for l in x.lines if l.account == "부가세예수금")
            inp = sum(l.dr for x in Lg.entries if s <= x.date <= e for l in x.lines if l.account == "부가세대급금")
            diff = out - inp
            if half == 1:
                d = bizday(date(YEAR, 7, 25))
                if diff >= 0:
                    self.je(d, [("부가세예수금", out)], [("부가세대급금", inp), ("보통예금", diff)], "관할 세무서",
                            f"{YEAR}년 1기 부가세 확정신고 납부·정리", tag="vat_h1")
                else:
                    self.je(d, [("부가세예수금", out), ("미수금", -diff)], [("부가세대급금", inp)], "관할 세무서",
                            f"{YEAR}년 1기 부가세 확정신고 정리(환급)", tag="vat_h1")
                    self.je(bizday(date(YEAR, 8, 31), backward=True), [("보통예금", -diff)], [("미수금", -diff)],
                            "관할 세무서", f"{YEAR}년 1기 부가세 환급금 입금")
            else:
                dr = [("부가세예수금", out)] + ([("미수금", -diff)] if diff < 0 else [])
                cr = [("부가세대급금", inp)] + ([("미지급세금", diff)] if diff > 0 else [])
                self.je(END, dr, cr, "", f"{YEAR}년 2기 부가세 결산 상계", tag="vat_h2")

    def _income_tax(self):
        pt = self.pretax()
        self.pretax_amount = pt
        if pt > 0:
            tax = corp_tax(pt)
            self.je(END, [("법인세비용", tax)], [("미지급법인세", tax)], "",
                    "법인세비용 계상(지방소득세 포함, 약식 계산)", tag="tax")

    def _opening(self):
        op = {a: 0 for a in A.ORDER}
        op["현금"] = self.open_cash
        op["외상매출금"] = sum(self.open_ar.values())
        op["대손충당금"] = -self.open_allow
        if self.ind["inventory"]:
            op[self.ind["inventory"]] = self.open_inv
        op["임차보증금"] = self.rent * 10
        op["퇴직연금운용자산"] = self.open_plan_asset
        if self.opt["fx"]:
            op["외화예금"] = self.fx_book0
        for a in self.assets:
            if a["acq"].year < YEAR:
                op[a["acct"]] += a["cost"]
                op[A.ACCUM[a["acct"]]] -= a["open_acc"]
        op["외상매입금"] = sum(self.open_ap.values())
        op["미지급금"] = self.open_card
        op["예수금"] = self.withhold
        op["미지급세금"] = self.open_vat
        op["미지급법인세"] = self.open_tax
        op["단기차입금"] = self.loan
        op["퇴직급여충당부채"] = self.open_retire
        op["자본금"] = 100_000_000 if self.rev >= 500_000_000 else 50_000_000
        bank_events = sorted((e.date, e.seq, sum(l.dr - l.cr for l in e.lines if l.account == "보통예금"))
                             for e in self.L.entries)
        cum, low = 0, 0
        for _, _, dv in bank_events:
            cum += dv
            low = min(low, cum)
        op["보통예금"] = r(-low + 0.1 * self.rev + 30_000_000 * self.s, 1_000_000) + self.rng.randint(1, 99) * 10_000
        assets = sum(v for a, v in op.items() if A.nature(a) == "자산")
        liab = sum(v for a, v in op.items() if A.nature(a) == "부채")
        op["이월이익잉여금"] = assets - liab - op["자본금"]
        self.L.opening = op
        # 거래처별 기초 잔액(위하고 형식의 기초잔액 시트가 채권·채무를 거래처마다 한 줄씩 적는다)
        self.L.opening_parties = {"외상매출금": dict(self.open_ar), "외상매입금": dict(self.open_ap)}
