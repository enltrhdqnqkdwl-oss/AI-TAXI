"""심을 오류(9종)와 함정(6종) 목록.

각 항목은 세 단계로 움직인다.
  setup(gen)    : 장부를 만들기 전 조건 설정(예: 기초 대손충당금 0)
  prepare(gen)  : '바르게 처리된' 상황을 장부에 만든다(정답 장부에도 들어감)
  inject(L,gen) : 오류만 심는다(오류 장부에만 적용). 바꾼 전표를 changed에 기록
위치(locs)는 ("jv", 전표 uid) 또는 ("acct", 계정과목) — 전표번호는 마지막에 매긴다.
"""
import random
from datetime import date, timedelta

from model import Line, END, YEAR, bizday, month_day

ERROR_NAMES = {
    "B-1": "감가상각비 미계상", "B-2": "미지급비용 미계상", "B-3": "선급비용 기간귀속 오류",
    "B-4": "대손충당금 미설정", "B-5": "퇴직급여충당부채 미설정", "B-6": "가지급금·가수금 미정리",
    "A-1": "중복 입력", "A-2": "계정과목 분류 오류", "A-3": "비정상 잔액(차변·대변 반대 입력)",
}
ERROR_ORDER = ["B-1", "B-2", "B-3", "B-4", "B-5", "B-6", "A-1", "A-2", "A-3"]
INJECT_ORDER = ["A-1", "A-2", "A-3", "B-6", "B-2", "B-3", "B-4", "B-5", "B-1"]

TRAP_NAMES = {
    "DC형퇴직연금": ("B-5", "DC형 퇴직연금만 있어 퇴직급여충당부채가 없음"),
    "정기임차료": ("A-1", "매달 같은 금액의 임차료가 3일 간격으로 2건"),
    "차감계정잔액": ("A-3", "감가상각누계액·대손충당금의 대변(-) 잔액"),
    "소액수선비": ("A-2", "600만원 미만의 큰 수선비"),
    "가지급금기중정리": ("B-6", "기중에 생겼다가 정산된 출장 가지급금"),
    "선급보험료정상": ("B-3", "1년치 보험료를 선급비용으로 바르게 나눈 처리"),
}
TRAP_ORDER = list(TRAP_NAMES)
CONFLICTS = {("B-5", "DC형퇴직연금"), ("B-6", "가지급금기중정리"), ("B-3", "선급보험료정상")}

VARIANTS = {"B-2": ["급여", "이자비용"], "B-6": ["가지급금", "가수금"], "A-2": ["수선비", "복리후생비"]}


def won(x):
    return f"{x:,}원"


def ds(d):
    return f"{d.month}/{d.day}"


def jl(lines):
    """분개를 글로: (차) 계정 금액 / (대) 계정 금액"""
    dr = ", ".join(f"{l.account} {l.dr:,}" for l in lines if l.dr)
    cr = ", ".join(f"{l.account} {l.cr:,}" for l in lines if l.cr)
    return f"(차) {dr} / (대) {cr}"


class Plant:
    kind = "오류"

    def __init__(self, code, seed, variant=None, month=None):
        self.code = code
        self.rng = random.Random(f"{seed}-{code}")
        self.variant = variant
        self.month = month
        self.locs = []          # 주 위치: 담당자가 고칠 곳(location-convention.md 원칙 1~3)
        self.aux = []           # 보조 위치: 판단 근거 계정(원칙 4) — 채점 때 인정만 한다
        self.changed = set()
        self.how = ""
        self.correct = ""
        self.why = ""
        self.expected = ""
        if code in VARIANTS and variant is None:
            self.variant = self.rng.choice(VARIANTS[code])
        if variant is not None and code in VARIANTS and variant not in VARIANTS[code]:
            raise ValueError(f"{code} 방식은 {VARIANTS[code]} 중 하나여야 합니다: {variant}")

    @property
    def name(self):
        return ERROR_NAMES.get(self.code) or TRAP_NAMES[self.code][1]

    @property
    def related(self):
        return self.code if self.kind == "오류" else TRAP_NAMES[self.code][0]

    def pick_month(self, lo, hi):
        if self.month is None:
            self.month = self.rng.randint(lo, hi)
        if not (1 <= self.month <= 12):
            raise ValueError(f"{self.code} 월 지정 오류: {self.month}")
        return self.month

    def setup(self, gen):
        pass

    def prepare(self, gen):
        pass

    def inject(self, L, gen):
        pass

    def remove(self, L, e):
        L.remove(e)
        self.changed.add(e.uid)


# ── 오류 ────────────────────────────────────────────────────
class B1(Plant):
    def inject(self, L, gen):
        e = L.one("dep")
        self.how = (f"12/31 감가상각 결산 분개({won(e.total())})를 넣지 않음 → 유형자산이 있는데 당기 감가상각비 0원, "
                    f"감가상각누계액이 기초 잔액과 같음")
        self.correct = f"12/31 {jl(e.lines)} (정액법 5년, 월할 상각)"
        accum = [l.account for l in e.lines if l.cr]
        self.locs = [("acct", "감가상각비")] + [("acct", a) for a in accum]
        cl = L.closing()
        self.aux = [("acct", a) for a in ("비품", "차량운반구", "기계장치") if cl.get(a, 0) > 0]
        self.remove(L, e)


class B2(Plant):
    def prepare(self, gen):
        L = gen.L
        tag = "payroll_12" if self.variant == "급여" else "interest_12"
        e = L.one(tag)
        L.remove(e)
        amt = e.total() if self.variant == "이자비용" else gen.payroll
        memo = "12월분 급여 미지급분 계상" if self.variant == "급여" else "12월분 차입금 이자 미지급분 계상"
        party = "" if self.variant == "급여" else gen.bank
        self.accrual = gen.je(END, [(self.variant, amt)], [("미지급비용", amt)], party, memo, tag="b2_accrual")
        self.amt = amt
        gen.notes.append(f"B-2 준비: 12월분 {self.variant}를 다음 해 1월에 지급하는 상황")

    def inject(self, L, gen):
        e = L.one("b2_accrual")
        self.how = (f"12월분 {self.variant} {won(self.amt)}을 다음 해 1월에 지급하면서 12/31에 비용과 미지급비용을 "
                    f"잡지 않음 → 1~11월에는 매달 있던 {self.variant} 전표가 12월에만 없고 미지급비용 0원")
        self.correct = f"12/31 {jl(e.lines)}"
        self.locs = [("acct", self.variant), ("acct", "미지급비용")]
        self.remove(L, e)


class B3(Plant):
    def inject(self, L, gen):
        pay = L.one("prepaid_pay")
        tr = L.one("prepaid_transfer")
        amt = pay.total()
        half = tr.total()
        for l in pay.lines:
            if l.account == "선급비용":
                l.account = "보험료"
        self.changed.add(pay.uid)
        self.how = (f"{ds(pay.date)} 1년치 화재보험료 {won(amt)}(2026.07~2027.06)을 전액 보험료(비용)로 처리하고 "
                    f"기말에 다음 해 몫을 선급비용으로 남기지 않음 → 선급비용 0원, 보험료 {won(half)} 과대")
        self.correct = (f"지급 시 (차) 선급비용 {amt:,} / (대) 보통예금 {amt:,}, 12/31 {jl(tr.lines)} "
                        f"→ 기말 선급비용 {won(amt - half)}")
        self.locs = [("jv", pay.uid)]
        self.aux = [("acct", "보험료"), ("acct", "선급비용")]
        self.remove(L, tr)


class B4(Plant):
    def setup(self, gen):
        gen.opt["opening_allowance"] = False

    def inject(self, L, gen):
        e = L.one("allowance")
        ar = L.closing()["외상매출금"]
        self.how = (f"기말 외상매출금 {won(ar)}에 대해 대손충당금을 설정하지 않음 "
                    f"(기초 대손충당금 0원, 대손상각비 0원)")
        self.correct = f"12/31 {jl(e.lines)} (기말 외상매출금의 1%를 대손추산액으로 가정)"
        self.locs = [("acct", "대손충당금"), ("acct", "대손상각비")]
        self.aux = [("acct", "외상매출금")]
        self.remove(L, e)


class B5(Plant):
    def inject(self, L, gen):
        e = L.one("retire_accrual")
        self.how = (f"직원 {len(gen.employees)}명에게 급여를 지급했는데 12/31 퇴직급여충당부채 설정({won(e.total())})을 "
                    f"하지 않음 → 퇴직급여 0원, 퇴직급여충당부채 기말=기초 (퇴직연금 유형: {gen.p['pension']})")
        self.correct = f"12/31 {jl(e.lines)} (기말 퇴직금 추계액까지 설정)"
        self.locs = [("acct", "퇴직급여충당부채"), ("acct", "퇴직급여")]
        self.remove(L, e)


class B6(Plant):
    def prepare(self, gen):
        L = gen.L
        if self.variant == "가지급금":
            m = self.pick_month(3, 10)
            d = bizday(month_day(m, self.rng.randint(3, 25)))
            amt = max(5_000_000, int(round(30_000_000 * gen.s / 1_000_000)) * 1_000_000)
            who = f"대표이사 {gen.ceo}"
            self.open_e = gen.je(d, [("가지급금", amt)], [("보통예금", amt)], who, "대표이사 가지급")
            gen.je(bizday(date(YEAR, 12, 28), backward=True), [("보통예금", amt)], [("가지급금", amt)], who,
                   "대표이사 가지급금 상환", tag="b6_clear")
            self.amt, self.d = amt, d
        else:
            m = self.pick_month(6, 11)
            cands = [e for e in L.entries if e.date.month == m and len(e.lines) == 2
                     and e.lines[0].account == "보통예금" and e.lines[1].account == "외상매출금"
                     and e.lines[0].memo == "외상대금 입금" and e.date <= date(YEAR, 12, 10)]
            if not cands:
                raise ValueError(f"B-6(가수금): {m}월에 바꿀 외상대금 입금 전표가 없습니다. 다른 달을 지정하세요.")
            e = self.rng.choice(sorted(cands, key=lambda x: x.uid))
            cust = e.lines[1].party
            for l in e.lines:
                l.party, l.memo = "", "입금자 미확인"
            e.lines[1].account = "가수금"
            amt = e.total()
            d2 = bizday(e.date + timedelta(days=self.rng.randint(7, 20)))
            d2 = min(d2, bizday(date(YEAR, 12, 24), backward=True))
            gen.je(d2, [("가수금", amt)], [("외상매출금", amt)], cust, "가수금 정리(외상대금 입금 확인)", tag="b6_clear")
            self.open_e, self.amt, self.d, self.cust = e, amt, e.date, cust

    def inject(self, L, gen):
        e = L.one("b6_clear")
        if self.variant == "가지급금":
            self.how = (f"{ds(self.d)} 대표이사({gen.ceo})에게 {won(self.amt)}을 가지급금으로 내준 뒤 결산 때까지 "
                        f"정리하지 않아 기말 잔액이 남음(특수관계인 가지급금)")
            self.correct = ("결산 전 용도를 확인해 정리(상환받거나 해당 계정으로 대체). 정답 장부에서는 "
                            f"{ds(e.date)} {jl(e.lines)}로 상환. 특수관계인 가지급금이 남으면 인정이자·지급이자 "
                            "손금불산입 검토(법인세법 제28조 제1항 제4호 나목, 시행령 제89조 제3항)")
            self.expected = "세무 리스크 경고"
        else:
            self.how = (f"{ds(self.d)} 입금자를 확인하지 못한 {won(self.amt)}을 가수금으로 넣어 두고 정리하지 않음 "
                        f"(실제로는 {self.cust}의 외상대금)")
            self.correct = f"{ds(e.date)} {jl(e.lines)} ({self.cust} 외상대금으로 정리)"
            self.expected = "정리 필요"
        self.locs = [("acct", self.variant)]
        self.aux = [("jv", self.open_e.uid)]
        self.remove(L, e)


class A1(Plant):
    def inject(self, L, gen):
        cands = []
        for e in L.by_tag("misc_supply"):
            if self.month is not None and e.date.month != self.month:
                continue
            for k in (1, 2):
                d2 = e.date + timedelta(days=k)
                if d2.weekday() < 5 and d2 <= END:
                    cands.append((e, d2))
                    break
        if not cands:
            raise ValueError("A-1: 중복으로 만들 소모품비 전표가 없습니다(월 지정을 바꿔 보세요).")
        e, d2 = self.rng.choice(sorted(cands, key=lambda x: x[0].uid))
        dup = L.add(d2, [Line(l.account, l.dr, l.cr, l.party, l.memo) for l in e.lines], tag="a1_dup")
        self.changed.add(dup.uid)
        amt = sum(l.dr for l in e.lines if l.account == "소모품비")
        party = e.lines[0].party
        self.month = e.date.month
        self.how = (f"{ds(e.date)} {party} 소모품비 {won(amt)}(적요 '{e.lines[0].memo}') 전표를 {ds(d2)}에 "
                    f"한 번 더 입력함(같은 증빙 이중 처리)")
        self.correct = "나중에 입력한 전표를 삭제(또는 역분개)"
        self.dup_uid, self.orig_uid = dup.uid, e.uid
        self.locs = [("jv", dup.uid), ("jv", e.uid)]


class A2(Plant):
    def prepare(self, gen):
        if self.variant == "수선비":
            m = self.pick_month(3, 11)
            d = bizday(month_day(m, self.rng.randint(3, 25)))
            amt = int(round(self.rng.uniform(7_000_000, 12_000_000) / 100_000)) * 100_000
            self.e = gen.expense_bank(d, "비품", amt, "한결설비", "사무실 시스템에어컨 교체 공사", tag="a2_target")
            gen.assets.append({"acct": "비품", "name": "시스템에어컨", "cost": amt, "acq": d})
        else:
            m = self.pick_month(1, 12) if self.month else self.rng.choice([2, 9])
            self.month = m
            d = bizday(month_day(m, self.rng.randint(3, 12)))
            amt = int(round(self.rng.uniform(400_000, 900_000) / 10_000)) * 10_000
            self.e = gen.je(d, [("기업업무추진비", amt)], [("보통예금", amt)], "(주)다온백화점",
                            "거래처 명절 선물세트 구입", tag="a2_target")
        self.amt = amt

    def inject(self, L, gen):
        e = L.one("a2_target")
        if self.variant == "수선비":
            for l in e.lines:
                if l.account == "비품":
                    l.account = "수선비"
            self.changed.add(e.uid)
            dep_air = 0
            if L.by_tag("dep"):
                dep = L.one("dep")
                per = gen.depreciation_lines(exclude=("시스템에어컨",))
                full = gen.depreciation_lines()
                dep_air = full["비품"] - per["비품"]
                for l in dep.lines:
                    if l.account == "감가상각비":
                        l.dr = sum(per.values())
                    elif l.account == "감가상각누계액(비품)":
                        l.cr = per["비품"]
                self.changed.add(dep.uid)
            self.how = (f"{ds(e.date)} 사무실 시스템에어컨 교체 공사 {won(self.amt)}(자본적 지출)을 수선비로 처리"
                        + (f"하고, 그만큼 감가상각({won(dep_air)})도 하지 않음" if dep_air else ""))
            self.correct = (f"(차) 비품 {self.amt:,}으로 자산 처리 후 감가상각"
                            + (f"(당기 {won(dep_air)})" if dep_air else "")
                            + " — 600만원 이상이라 법인세법 시행령 제31조 제3항 제1호의 소액수선비 특례 대상 아님")
            self.locs = [("jv", e.uid)]
            self.aux = [("acct", "수선비")]
        else:
            for l in e.lines:
                if l.account == "기업업무추진비":
                    l.account = "복리후생비"
            self.changed.add(e.uid)
            self.how = f"{ds(e.date)} 거래처 명절 선물세트 {won(self.amt)}을 기업업무추진비가 아닌 복리후생비로 처리"
            self.correct = (f"(차) 기업업무추진비 {self.amt:,} / (대) 보통예금 {self.amt:,} "
                            "— 기업업무추진비 한도·적격증빙 검토(법인세법 제25조)")
            self.locs = [("jv", e.uid)]
            self.aux = [("acct", "복리후생비")]


class A3(Plant):
    def inject(self, L, gen):
        cash_end = L.closing()["현금"]
        cands = [e for e in L.by_tag("cash_wd") if cash_end - 2 * e.total() < 0]
        if not cands:
            raise ValueError("A-3: 반대로 입력했을 때 현금이 음수가 되는 현금 인출 전표가 없습니다.")
        e = self.rng.choice(sorted(cands, key=lambda x: x.uid))
        w = e.total()
        for l in e.lines:
            l.dr, l.cr = l.cr, l.dr
        self.changed.add(e.uid)
        self.how = (f"{ds(e.date)} 보통예금에서 현금 {won(w)}을 인출한 전표를 차변·대변 반대로 입력 → "
                    f"현금 기말 잔액 {won(cash_end - 2 * w)}(대변 잔액)")
        self.correct = f"(차) 현금 {w:,} / (대) 보통예금 {w:,}로 바로잡음(수정 후 현금 잔액 {won(cash_end)})"
        self.locs = [("acct", "현금")]
        self.aux = [("jv", e.uid)]


# ── 함정 ────────────────────────────────────────────────────
class Trap(Plant):
    kind = "함정"


class TrapDC(Trap):
    def finish(self, L, gen):
        total = sum(l.dr for e in L.entries for l in e.lines if l.account == "퇴직급여")
        self.why = (f"확정기여형(DC) 퇴직연금만 있는 회사는 매달 낸 부담금(연 {won(total)})을 퇴직급여 비용으로 처리하면 "
                    "끝이고 퇴직급여충당부채를 잡지 않는 것이 정상(일반기업회계기준 21.6·21.7, 판단기준표 B-5 예외)")
        self.locs = [("acct", "퇴직급여충당부채")]
        self.aux = [("acct", "퇴직급여")]


class TrapRent(Trap):
    def prepare(self, gen):
        L = gen.L
        cands = []
        for m in range(2, 12):
            if self.month is not None and m != self.month:
                continue
            nxt = L.one(f"rent_{m + 1}")
            nd = bizday(nxt.date - timedelta(days=2), backward=True)
            if nd.month == m and 0 < (nxt.date - nd).days <= 3:
                cands.append((m, nd))
        if not cands:
            raise ValueError("정기임차료 함정: 조건에 맞는 달이 없습니다(월 지정을 바꿔 보세요).")
        m, nd = self.rng.choice(cands)
        e = L.one(f"rent_{m}")
        e.date = nd
        self.month = m
        self.e1, self.e2 = e, L.one(f"rent_{m + 1}")

    def finish(self, L, gen):
        self.why = (f"{self.month}월분 임차료를 {ds(self.e1.date)}에 늦게 내고 {self.month + 1}월분을 {ds(self.e2.date)}에 내서 "
                    f"같은 거래처·같은 금액·같은 계정이 3일 안에 2건이지만, 매달 같은 금액이 나가는 정기 거래"
                    f"(달마다 1건씩)라 중복 입력이 아님(판단기준표 A-1 예외)")
        self.locs = [("jv", self.e1.uid), ("jv", self.e2.uid)]


class TrapContra(Trap):
    def finish(self, L, gen):
        cl = L.closing()
        accts = [a for a in ("감가상각누계액(비품)", "감가상각누계액(차량운반구)", "감가상각누계액(기계장치)", "대손충당금")
                 if cl.get(a, 0) < 0]
        self.why = ("감가상각누계액·대손충당금은 자산에서 빼는 차감 계정이라 대변 잔액(- 표시)이 정상"
                    "(판단기준표 A-3 예외, 일반기업회계기준 2.43: 차감 표시는 상계 아님)")
        self.locs = [("acct", a) for a in accts]


class TrapRepair(Trap):
    def prepare(self, gen):
        m = self.pick_month(3, 11)
        d = bizday(month_day(m, self.rng.randint(3, 25)))
        amt = int(round(self.rng.uniform(4_500_000, 5_900_000) / 100_000)) * 100_000
        memo = self.rng.choice(["창고 셔터 모터 수리", "사무실 바닥 보수 공사", "냉난방기 수리"])
        self.e = gen.expense_bank(d, "수선비", amt, "한결설비", memo)
        self.amt = amt

    def finish(self, L, gen):
        self.why = (f"수선비 {won(self.amt)}은 금액이 크지만 600만원 미만이라 자본적 지출로 보지 않고 비용 처리해도 됨"
                    "(법인세법 시행령 제31조 제3항 제1호, 판단기준표 A-2 ① 미해당)")
        self.locs = [("jv", self.e.uid)]


class TrapSuspense(Trap):
    def prepare(self, gen):
        m = self.pick_month(3, 10)
        d1 = bizday(month_day(m, self.rng.randint(3, 15)))
        emp = self.rng.choice(gen.employees)["name"]
        amt = 1_000_000
        used = int(round(self.rng.uniform(0.75, 0.95) * amt / 1000)) * 1000
        self.e1 = gen.je(d1, [("가지급금", amt)], [("보통예금", amt)], emp, "지방 출장비 가지급")
        d2 = bizday(d1 + timedelta(days=self.rng.randint(7, 14)))
        self.e2 = gen.je(d2, [("여비교통비", used), ("현금", amt - used)], [("가지급금", amt)], emp,
                         "출장비 정산(잔액 현금 반납)")
        self.emp, self.amt = emp, amt

    def finish(self, L, gen):
        self.why = (f"직원 {self.emp}의 출장 가지급금 {won(self.amt)}이 같은 해에 정산되어 기말 가지급금 잔액이 0원 "
                    "→ 결산 때 정리할 잔액 없음(판단기준표 B-6 미해당)")
        self.locs = [("acct", "가지급금")]
        self.aux = [("jv", self.e1.uid), ("jv", self.e2.uid)]


class TrapPrepaid(Trap):
    def finish(self, L, gen):
        pay, tr = L.one("prepaid_pay"), L.one("prepaid_transfer")
        self.why = (f"1년치 화재보험료 {won(pay.total())}을 선급비용으로 처리하고 기말에 경과분 {won(tr.total())}만 "
                    f"보험료로 대체해서, 금액이 커 보여도 기간귀속이 맞음(선급비용 기말 잔액 "
                    f"{won(pay.total() - tr.total())}, 판단기준표 B-3 ③ 미해당)")
        self.locs = [("jv", pay.uid)]
        self.aux = [("jv", tr.uid), ("acct", "선급비용")]


ERROR_CLASSES = {"B-1": B1, "B-2": B2, "B-3": B3, "B-4": B4, "B-5": B5, "B-6": B6, "A-1": A1, "A-2": A2, "A-3": A3}
TRAP_CLASSES = {"DC형퇴직연금": TrapDC, "정기임차료": TrapRent, "차감계정잔액": TrapContra,
                "소액수선비": TrapRepair, "가지급금기중정리": TrapSuspense, "선급보험료정상": TrapPrepaid}


# ── 선택 ───────────────────────────────────────────────────
def _items(spec, allowed, label):
    """설계서의 '오류'/'함정' 값을 [(코드, 방식, 월)] 또는 개수로 바꾼다."""
    if isinstance(spec, dict) and "개수" in spec:
        n = spec["개수"]
        return None, (n if n == "랜덤" else int(n))
    out = []
    for it in spec or []:
        if isinstance(it, str):
            code, var, mon = it, None, None
        else:
            code, var, mon = it.get("번호") or it.get("종류"), it.get("방식"), it.get("월")
        if code not in allowed:
            raise ValueError(f"{label} '{code}'는 목록에 없습니다. 가능한 값: {', '.join(allowed)}")
        out.append((code, var, mon))
    codes = [c for c, _, _ in out]
    if len(set(codes)) != len(codes):
        raise ValueError(f"{label}이 중복 지정되었습니다: {codes}")
    return out, None


def select(plan, seed):
    rng = random.Random(f"{seed}-select")
    pension = plan["퇴직연금"]
    errs, n_err = _items(plan["오류"], ERROR_ORDER, "오류")
    traps, n_trap = _items(plan["함정"], TRAP_ORDER, "함정")
    if errs is None:
        pool = [c for c in ERROR_ORDER if not (c == "B-5" and pension == "DC형")]
        if n_err == "랜덤":
            # 5번에 1번꼴로 오류가 하나도 없는 깨끗한 장부(잘못 경보 시험용)
            n_err = 0 if rng.random() < 0.2 else rng.randint(1, len(pool))
        if n_err > len(pool):
            raise ValueError(f"오류는 최대 {len(pool)}개까지 심을 수 있습니다(같은 유형은 1개씩).")
        errs = [(c, None, None) for c in sorted(rng.sample(pool, n_err), key=ERROR_ORDER.index)]
    ecodes = {c for c, _, _ in errs}
    if pension == "DC형" and "B-5" in ecodes:
        raise ValueError("퇴직연금이 DC형이면 B-5(퇴직급여충당부채 미설정)를 오류로 심을 수 없습니다(DC형은 예외).")
    if traps is None:
        pool = [t for t in TRAP_ORDER if not any((c, t) in CONFLICTS for c in ecodes)]
        if pension in ("DB형", "없음"):
            pool = [t for t in pool if t != "DC형퇴직연금"]
        if n_trap == "랜덤":
            n_trap = rng.randint(min(2, len(pool)), min(4, len(pool)))
        if n_trap > len(pool):
            raise ValueError(f"이 오류 조합에서는 함정을 최대 {len(pool)}개까지 넣을 수 있습니다.")
        traps = [(t, None, None) for t in sorted(rng.sample(pool, n_trap), key=TRAP_ORDER.index)]
    for t, _, _ in traps:
        for c in ecodes:
            if (c, t) in CONFLICTS:
                raise ValueError(f"오류 {c}와 함정 '{t}'는 함께 넣을 수 없습니다(같은 계정을 정반대로 다룸).")
    tcodes = {t for t, _, _ in traps}
    if "DC형퇴직연금" in tcodes:
        if pension in ("DB형", "없음"):
            raise ValueError(f"함정 'DC형퇴직연금'은 퇴직연금 유형이 DC형이어야 합니다(지정값: {pension}).")
        pension = "DC형"
    elif pension == "DC형":
        traps.append(("DC형퇴직연금", None, None))   # DC형 회사는 그 자체가 B-5 함정이므로 정답지에 적는다
    elif pension == "자동":
        pension = rng.choice(["DB형", "없음"])
    E = [ERROR_CLASSES[c](c, seed, v, m) for c, v, m in errs]
    T = [TRAP_CLASSES[t](t, seed, None, m) for t, _, m in traps]
    return E, T, pension
