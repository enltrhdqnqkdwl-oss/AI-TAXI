"""심을 오류(13종)와 함정(14종) 목록. 판단기준표 v3.1 기준(B-5 DC형 방식 추가).

각 항목은 세 단계로 움직인다.
  setup(gen)    : 장부를 만들기 전 조건 설정(예: 기초 대손충당금 0, 외화예금 만들기)
  prepare(gen)  : '바르게 처리된' 상황을 장부에 만든다(정답 장부에도 들어감)
  inject(L,gen) : 오류만 심는다(오류 장부에만 적용). 바꾼 전표를 changed에 기록
위치(locs)는 ("jv", 전표 uid) 또는 ("acct", 계정과목) — 전표번호는 마지막에 매긴다.
위치 표기는 탐지 스킬의 references/location-convention.md를 따른다.
"""
import random
from datetime import date, timedelta

from model import Line, END, YEAR, bizday, month_day

ERROR_NAMES = {
    "B-1": "감가상각비 미계상", "B-2": "미지급비용 미계상", "B-3": "선급비용 기간귀속 오류",
    "B-4": "대손충당금 미설정", "B-5": "퇴직급여충당부채 미설정", "B-6": "가지급금·가수금 미정리",
    "B-7": "재고자산·매출원가 대체 누락", "B-8": "법인세비용 미계상", "B-9": "부가세예수금·대급금 미정리",
    "B-10": "외화환산 누락",
    "A-1": "중복 입력", "A-2": "계정과목 분류 오류", "A-3": "비정상 잔액(차변·대변 반대 입력)",
    "E-1": "인건비 누락(급여대장 대조)", "E-2": "인건비 계정 분류(제조원가·판관비)",
    "K-1": "기업업무추진비 매입세액 공제", "K-2": "기업업무추진비 적격증빙 미확인",
}
ERROR_ORDER = ["B-1", "B-2", "B-3", "B-4", "B-5", "B-6", "B-7", "B-8", "B-9", "B-10", "A-1", "A-2", "A-3"]
# B-8(법인세)은 다른 오류가 끝난 뒤, B-7(매출원가)은 B-8 앞
INJECT_ORDER = ["K-1", "K-2", "E-1", "E-2", "A-1", "A-2", "A-3", "B-6", "B-2", "B-3", "B-4", "B-5", "B-1", "B-10", "B-9", "B-7", "B-8"]
# 증빙(급여대장) 대조 오류(심사 v2.1). 무작위 오류 후보(ERROR_ORDER)에는 넣지 않고, 설계서에 "증빙": true와 함께 지정할 때만 심는다
EVIDENCE_ORDER = ["E-1", "E-2"]
# 계정 체크리스트 오류(심사 v2.2). 무작위 오류 후보에 넣지 않고, 설계서에 "계정점검": true와 함께 지정할 때만 심는다
ACCOUNT_ORDER = ["K-1", "K-2"]

TRAP_NAMES = {
    "DC형퇴직연금": ("B-5", "DC형 퇴직연금만 있어 퇴직급여충당부채가 없음"),
    "정기임차료": ("A-1", "매달 같은 금액의 임차료가 3일 간격으로 2건"),
    "차감계정잔액": ("A-3", "감가상각누계액·대손충당금의 대변(-) 잔액"),
    "소액수선비": ("A-2", "600만원 미만의 큰 수선비"),
    "가지급금기중정리": ("B-6", "기중에 생겼다가 정산된 출장 가지급금"),
    "선급보험료정상": ("B-3", "1년치 보험료를 선급비용으로 바르게 나눈 처리"),
    "서비스업매출원가없음": ("B-7", "서비스업이라 상품·제품 매출원가가 없음"),
    "세전손실": ("B-8", "법인세비용차감전 손실이라 법인세비용 0원"),
    "부가세결산상계": ("B-9", "부가세를 결산 때 상계해 미지급세금으로 정리"),
    "외화기말환산": ("B-10", "외화예금을 기말 환율로 환산함"),
    "분기이자": ("B-2", "차입금 이자를 분기마다 지급(이자비용이 4개월에만 있음)"),
    "주중재구매": ("A-1", "같은 거래처·같은 금액을 같은 주에 두 번 정상 구매(적요 다름, 4일 간격)"),
    "기중취득자산": ("B-1", "기중에 산 비품을 월할로 감가상각"),
    "대손충당금기설정": ("B-4", "대손충당금을 이미 설정해 두고 기말에 부족분만 추가"),
    "퇴직금지급후설정": ("B-5", "기중에 퇴직금을 충당부채에서 지급하고 기말에 충당부채를 정상 설정"),
    "경조금20만이하": ("K-2", "증빙 없이 낸 20만원 이하 거래처 경조금"),
}
# 계정 체크리스트 함정(심사 v2.2): 무작위 함정 후보에 넣지 않고 "계정점검" 시험지에 지정할 때만 심는다
ACCOUNT_TRAPS = ["경조금20만이하"]
# 결산 전 시험지(심사 v2.0): 결산 때 하는 처리. 설계서 "결산단계": "결산 전"이면 해당되는 것을 모두 심고
# (결산정리 분개가 아직 없는 장부), 기대 판정을 PRE_VERDICT로 둔다. 단계 표시가 없는 장부면 원래 기대 판정.
PRE_TODO_AUTO = ["B-1", "B-4", "B-5", "B-7", "B-8"]            # 결산 전 장부에 늘 빠져 있는 처리
PRE_TODO = {"B-1", "B-2", "B-4", "B-5", "B-7", "B-8", "B-10"}  # 결산 전이면 '할 일'로 보는 기준
PRE_VERDICT = "결산정리 필요"
PRE_NO_TRAPS = {"외화기말환산", "부가세결산상계"}
# 함께 넣을 수 없는 함정 쌍(퇴직연금 유형이 서로 다름: DC형 ↔ DB형·없음). 무작위로 고를 때 같이 뽑지 않는다
TRAP_EXCLUSIVE = {frozenset(("DC형퇴직연금", "퇴직금지급후설정"))}
TRAP_ORDER = [t for t in TRAP_NAMES if t not in ACCOUNT_TRAPS]
CONFLICTS = {("B-5", "DC형퇴직연금"), ("B-6", "가지급금기중정리"), ("B-3", "선급보험료정상"),
             ("B-7", "서비스업매출원가없음"), ("B-8", "세전손실"), ("B-7", "세전손실"),
             ("B-9", "부가세결산상계"), ("B-10", "외화기말환산"), ("B-2", "분기이자"),
             ("B-1", "기중취득자산"), ("B-4", "대손충당금기설정"), ("B-5", "퇴직금지급후설정")}

VARIANTS = {"B-2": ["급여", "이자비용"], "B-6": ["가지급금", "가수금"], "A-2": ["수선비", "복리후생비"],
            "B-9": ["1기정리", "기말상계"],
            # B-5: 충당부채 = DB형·없음 회사의 12/31 충당부채 설정 누락 / DC부담금 = DC형 회사의 1년치 부담금(퇴직급여) 누락
            #      지급만 = 기중 퇴직금을 충당부채에서 지급만 하고 12/31 설정 누락(심사 v2.0, DB형·없음)
            "B-5": ["충당부채", "DC부담금", "지급만"]}


def retire_payout(gen, rng):
    """기중 퇴직자 1명의 퇴직금을 퇴직급여충당부채에서 지급(정답 장부에도 들어가는 정상 거래)."""
    emp = rng.choice(gen.employees)
    amt = int(round(emp["salary"] * emp["years"] / 10)) * 10
    d = bizday(month_day(rng.randint(3, 10), 25))
    return gen.je(d, [("퇴직급여충당부채", amt)], [("보통예금", amt)], emp["name"],
                  f"퇴직금 지급({emp['name']} 퇴사, 근속 {emp['years']}년)", tag="retire_pay"), amt


def allowed(code, industry, detail):
    """업종·현실감 모드 때문에 넣을 수 없는 항목이면 그 이유를, 넣을 수 있으면 None을 돌려준다."""
    if code == "B-7" and (industry == "서비스업" or not detail):
        return "B-7은 도소매업·제조업의 상세 모드에서만 심을 수 있습니다(기말 매출원가 대체 분개가 있어야 함)"
    if code in ("B-9", "부가세결산상계") and not detail:
        return f"{code}는 부가세가 있는 상세 모드에서만 넣을 수 있습니다"
    if code == "서비스업매출원가없음" and industry != "서비스업":
        return "'서비스업매출원가없음' 함정은 서비스업에서만 넣을 수 있습니다"
    return None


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
    judgement = False      # True: 기준에 '확인 필요'로 걸리지만 실제로는 정상(사람 판단 영역)인 함정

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

    def finish(self, L, gen):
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
    def prepare(self, gen):
        if self.variant == "지급만":
            self.pay, self.paid = retire_payout(gen, self.rng)

    def inject(self, L, gen):
        if self.variant == "지급만":
            e = L.one("retire_accrual")
            self.how = (f"{ds(self.pay.date)} 퇴직금 {won(self.paid)}을 퇴직급여충당부채에서 지급했지만 12/31 충당부채 설정"
                        f"({won(e.total())})을 하지 않음 → 퇴직급여 0원, 충당부채는 줄기만 함(기말≠기초라 '변동 없음' 조건에는 "
                        f"안 걸림, 퇴직연금 유형: {gen.p['pension']})")
            self.correct = f"12/31 {jl(e.lines)} (기말 퇴직금 추계액까지 설정)"
            self.locs = [("acct", "퇴직급여충당부채"), ("acct", "퇴직급여")]
            self.aux = [("jv", self.pay.uid)]
            self.remove(L, e)
            return
        if self.variant == "DC부담금":
            es = [e for e in L.entries if e.tag == "dc_contrib"]
            total = sum(e.total() for e in es)
            self.how = (f"DC형 퇴직연금 회사인데 1년치 부담금 {len(es)}건({won(total)})을 퇴직급여 비용으로 잡지 않음 "
                        f"→ 급여는 있는데 퇴직급여 0원 (DC형도 기여금은 비용: 일반기업회계기준 21.6)")
            self.correct = f"매월 (차) 퇴직급여 / (대) 보통예금 — 연 {won(total)} (미납분은 (대) 미지급비용, 21.7)"
            self.locs = [("acct", "퇴직급여")]
            for e in es:
                self.remove(L, e)
            return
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


class B7(Plant):
    def inject(self, L, gen):
        e = L.one("cogs")
        inv = gen.ind["inventory"]
        self.how = (f"12/31 기말 매출원가 대체 분개({won(e.total())})를 넣지 않음 → 상품·제품 매출이 있는데 매출원가 0원, "
                    f"매입액이 모두 {inv}(재고자산)에 남음")
        self.correct = f"12/31 {jl(e.lines)} (기초 재고 + 당기 매입 - 기말 재고 실사액)"
        self.locs = [("acct", gen.ind["cogs"]), ("acct", inv)]
        self.remove(L, e)


class B8(Plant):
    def setup(self, gen):
        gen.opt["margin"] = self.rng.uniform(0.09, 0.15)    # 다른 오류가 있어도 이익이 남게

    def inject(self, L, gen):
        e = L.one("tax")
        self.how = (f"법인세비용차감전이익 {won(gen.pretax_amount)}이 났는데 12/31 법인세비용·미지급법인세 "
                    f"({won(e.total())})를 잡지 않음")
        self.correct = f"12/31 {jl(e.lines)} (약식 계산. 실제 금액은 세무조정 후 산출세액으로 확정)"
        self.locs = [("acct", "법인세비용"), ("acct", "미지급법인세")]
        self.remove(L, e)


class B9(Plant):
    def inject(self, L, gen):
        h1 = L.one("vat_h1")
        if self.variant == "1기정리" and any(l.account == "미수금" for l in h1.lines):
            self.variant = "기말상계"      # 1기가 환급이면 '납부를 비용으로 처리'하는 상황이 안 맞아 방식 ②로
        if self.variant == "1기정리":
            paid = sum(l.cr for l in h1.lines if l.account == "보통예금")
            before = jl(h1.lines)
            party = h1.lines[0].party
            memo = f"{YEAR}년 1기 부가세 납부"
            h1.lines = [Line("세금과공과", dr=paid, party=party, memo=memo),
                        Line("보통예금", cr=paid, party=party, memo=memo)]
            self.changed.add(h1.uid)
            self.how = (f"{ds(h1.date)} 1기 확정신고 부가세 {won(paid)}을 납부하면서 세금과공과(비용)로 처리하고 "
                        f"부가세예수금·대급금을 정리하지 않음 → 상반기분 예수금·대급금이 기말까지 남음")
            self.correct = f"{ds(h1.date)} {before}"
            self.aux = [("jv", h1.uid)]
        else:
            e = L.one("vat_h2")
            self.how = (f"12/31 2기 부가세 결산 상계 분개({won(e.total())})를 넣지 않음 → 기말에 부가세예수금과 "
                        f"부가세대급금이 상계되지 않고 둘 다 남음")
            self.correct = f"12/31 {jl(e.lines)}"
            self.remove(L, e)
        self.expected = "누락 의심 또는 정리 필요"
        self.locs = [("acct", "부가세예수금"), ("acct", "부가세대급금")]


class B10(Plant):
    def setup(self, gen):
        gen.opt["fx"] = True

    def inject(self, L, gen):
        e = L.one("fx_reval")
        pl = next(l.account for l in e.lines if l.account != "외화예금")
        other = "외화환산손실" if pl == "외화환산이익" else "외화환산이익"
        self.how = (f"외화예금 USD {gen.fx_usd:,}을 기말 환율({gen.fx_rate_end:,}원)로 환산하지 않음 "
                    f"(장부가 {won(gen.fx_book)}, 환산 차이 {won(e.total())})")
        self.correct = f"12/31 {jl(e.lines)}"
        self.locs = [("acct", "외화예금"), ("acct", pl)]
        self.aux = [("acct", other)]
        self.remove(L, e)


# ── 함정 ────────────────────────────────────────────────────
class E1(Plant):
    """급여대장에는 있는데 그 달 급여 전표를 넣지 않음(인건비 누락)."""
    def setup(self, gen):
        gen.opt["evidence"] = True

    def inject(self, L, gen):
        m = self.pick_month(2, 6)
        e = L.one(f"payroll_{m}")
        self.how = (f"{m}월 급여 지급 전표({won(e.total())})를 넣지 않음 → 급여대장에는 {m}월분이 있는데 "
                    f"장부 급여 계정은 {m}월이 0원")
        self.correct = f"{ds(e.date)} {jl(e.lines)}"
        self.locs = [("acct", f"급여({YEAR}-{m:02d})")]
        self.expected = "누락 의심"
        self.remove(L, e)


class E2(Plant):
    """생산 부서 인건비(임금, 제조원가)를 그 달만 판관비 급여로 처리(계정 분류 잘못)."""
    def setup(self, gen):
        gen.opt["evidence"] = True

    def inject(self, L, gen):
        m = self.pick_month(7, 11)
        e = L.one(f"payroll_{m}")
        wage = next(l for l in e.lines if l.account == "임금")
        office = next(l for l in e.lines if l.account == "급여")
        before = jl(e.lines)
        office.dr += wage.dr
        amt = wage.dr
        e.lines = [l for l in e.lines if l is not wage]
        self.changed.add(e.uid)
        self.how = (f"{m}월 급여 전표에서 생산부 인건비 {won(amt)}을 임금(제조원가) 대신 급여(판관비)로 처리 "
                    f"→ 급여대장 생산부 지급액과 장부 제조원가 인건비가 그 달만 다름")
        self.correct = f"{ds(e.date)} {before}"
        self.locs = [("acct", f"급여({YEAR}-{m:02d})")]
        self.expected = "확인 필요"


class K1(Plant):
    """법인카드로 낸 거래처 접대비를 공급가액·부가세로 나눠 매입세액을 공제받음(기업업무추진비 매입세액 불공제 위반)."""
    def prepare(self, gen):
        m = self.pick_month(2, 11)
        d = bizday(month_day(m, self.rng.randint(5, 25)))
        total = int(round(self.rng.uniform(330_000, 880_000) / 1_100)) * 1_100
        e = gen.expense_card(d, "기업업무추진비", total, self.rng.choice(["청담한우", "바다향횟집", "한정식 담연"]),
                             "거래처 접대 식사", vat=False)
        e.tag = "k1_target"

    def inject(self, L, gen):
        e = L.one("k1_target")
        before = jl(e.lines)
        ent = next(l for l in e.lines if l.account == "기업업무추진비")
        total = ent.dr
        supply = int(round(total / 1.1))
        vat = total - supply
        ent.dr = supply
        e.lines.insert(e.lines.index(ent) + 1, Line("부가세대급금", dr=vat, party=ent.party, memo=ent.memo))
        self.changed.add(e.uid)
        self.how = (f"{ds(e.date)} 법인카드로 결제한 거래처 접대 식사 {won(total)}을 공급가액 {won(supply)}과 "
                    f"부가세 {won(vat)}으로 나눠 매입세액을 공제받음")
        self.correct = f"{ds(e.date)} {before} — 기업업무추진비 관련 매입세액은 공제하지 않음(부가가치세법 제39조 제1항 제6호)"
        self.locs = [("jv", e.uid)]
        self.expected = "오류 의심"


class K2(Plant):
    """12월 거래처 접대비를 법인카드 대신 계좌이체로 내 적격증빙(카드 매출전표·세금계산서·현금영수증)이 없음.
    12월 카드 사용분은 다음 해에 결제되므로 이 전표만 바꿔도 다른 전표에 영향이 없다."""
    def prepare(self, gen):
        d = bizday(month_day(12, self.rng.randint(3, 20)))
        amt = int(round(self.rng.uniform(120_000, 450_000) / 100)) * 100
        e = gen.expense_card(d, "기업업무추진비", amt, self.rng.choice(["청담한우", "바다향횟집", "한정식 담연"]),
                             "거래처 접대 식사", vat=False)
        e.tag = "k2_target"

    def inject(self, L, gen):
        e = L.one("k2_target")
        before = jl(e.lines)
        ent = next(l for l in e.lines if l.account == "기업업무추진비")
        pay = next(l for l in e.lines if l.cr)
        pay.account, pay.party = "보통예금", ent.party
        self.changed.add(e.uid)
        self.how = (f"{ds(e.date)} 거래처 접대 식사 {won(ent.dr)}을 법인카드가 아닌 계좌이체로 내고 "
                    "세금계산서·현금영수증 없이 처리(3만원 초과 기업업무추진비의 적격증빙 없음)")
        self.correct = f"{ds(e.date)} {before} (법인카드 결제 — 적격증빙, 법인세법 제25조 제2항)"
        self.locs = [("jv", e.uid)]
        self.expected = "확인 필요"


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


class TrapCondolence(Trap):
    def prepare(self, gen):
        m = self.pick_month(2, 11)
        d = bizday(month_day(m, self.rng.randint(3, 25)))
        self.amt = self.rng.choice([50_000, 100_000, 150_000, 200_000])
        memo = self.rng.choice(["거래처 경조사 조화", "거래처 대표 부친상 조의금", "거래처 개업 축하 화환"])
        self.e = gen.je(d, [("기업업무추진비", self.amt)], [("보통예금", self.amt)], "", memo)

    def finish(self, L, gen):
        self.why = (f"거래처 경조금 {won(self.amt)}은 증빙이 없어도 한 건 20만원 이하라 손금으로 인정됨"
                    "(법인세법 시행령 제41조 제1항 제1호, K-2 예외)")
        self.locs = [("jv", self.e.uid)]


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


class TrapService(Trap):
    def finish(self, L, gen):
        self.why = ("서비스업은 상품·제품 매출이 없고 원가가 외주용역비 같은 비용으로 바로 잡혀, 매출원가 대체 분개가 "
                    "없는 것이 정상(판단기준표 B-7: 상품·제품 매출이 없으면 대상 아님)")
        self.locs = [("acct", "외주용역비")]
        self.aux = [("acct", "상품매출원가"), ("acct", "매출원가")]


class TrapLoss(Trap):
    def setup(self, gen):
        gen.opt["loss"] = True
        gen.opt["margin"] = -self.rng.uniform(0.07, 0.10)

    def finish(self, L, gen):
        self.why = (f"법인세비용차감전 손실({won(gen.pretax_amount)})이라 낼 법인세가 없어 법인세비용 0원이 정상"
                    "(판단기준표 B-8: 세전이익이 있을 때만 해당)")
        self.locs = [("acct", "법인세비용"), ("acct", "미지급법인세")]


class TrapVat(Trap):
    def finish(self, L, gen):
        e = L.one("vat_h2")
        self.why = ("12/31에 2기 부가세예수금·대급금을 상계해 차액을 미지급세금(또는 미수금)으로 정리함 → 기말 예수금·대급금 "
                    "잔액 0원(1기분은 7월 확정신고 때 정리). 판단기준표 B-9 미해당")
        self.locs = [("jv", e.uid)]
        self.aux = [("acct", "부가세예수금"), ("acct", "부가세대급금"), ("acct", "미지급세금")]


class TrapFx(Trap):
    def setup(self, gen):
        gen.opt["fx"] = True

    def finish(self, L, gen):
        e = L.one("fx_reval")
        pl = next(l.account for l in e.lines if l.account != "외화예금")
        self.why = (f"외화예금 USD {gen.fx_usd:,}을 기말 환율 {gen.fx_rate_end:,}원으로 환산해 {pl} {won(e.total())}을 "
                    "기록함(판단기준표 B-10 미해당)")
        self.locs = [("jv", e.uid)]
        self.aux = [("acct", "외화예금"), ("acct", pl)]


class TrapQuarterInterest(Trap):
    judgement = True

    def prepare(self, gen):
        L = gen.L
        for m in range(1, 13):
            L.remove(L.one(f"interest_{m}"))
        self.entries = []
        for q in range(1, 5):
            d = bizday(month_day(3 * q, 31), backward=True)
            self.entries.append(gen.je(d, [("이자비용", gen.interest * 3)], [("보통예금", gen.interest * 3)], gen.bank,
                                       f"{q}분기 차입금 이자({3 * q - 2}~{3 * q}월분)", tag=f"interest_q{q}"))

    def finish(self, L, gen):
        self.why = ("차입금 이자를 분기 말(3·6·9·12월)에 3개월분씩 내서 이자비용이 4개월에만 있지만, 12월 말까지 이자를 "
                    "다 냈으므로 미지급비용이 없는 것이 정상. 판단기준표 B-2 ②+③에 걸려 '확인 필요'로 뜨는 것은 맞고, "
                    "검토 단계에서 분기 지급임을 확인해 제외해야 하는 함정")
        self.locs = [("acct", "이자비용")]
        self.aux = [("acct", "미지급비용"), ("jv", self.entries[-1].uid)]


class TrapRebuy(Trap):
    def prepare(self, gen):
        vendor = "(주)사무나라"
        months = list(range(2, 12)) if self.month is None else [self.month]
        self.rng.shuffle(months)
        for m in months:
            mondays = [date(YEAR, m, d) for d in range(1, 25) if date(YEAR, m, d).weekday() == 0]
            self.rng.shuffle(mondays)
            for d1 in mondays:
                d2 = d1 + timedelta(days=4)
                for _ in range(20):
                    amt = int(round(self.rng.uniform(150_000, 600_000) / 100)) * 100
                    keys = gen.bank_keys(vendor, "소모품비")(amt)
                    if gen.is_free(d1, keys) and gen.is_free(d2, keys):
                        gen.register(d1, keys)
                        gen.register(d2, keys)
                        self.e1 = gen.expense_bank(d1, "소모품비", amt, vendor, "복합기 토너 구입", unique=False,
                                                   tag="trap_rebuy")
                        self.e2 = gen.expense_bank(d2, "소모품비", amt, vendor, "포장 박스 구입", unique=False,
                                                   tag="trap_rebuy")
                        self.amt, self.month = amt, m
                        return
        raise ValueError("주중재구매 함정: 넣을 자리를 찾지 못했습니다(월 지정을 바꿔 보세요).")

    def finish(self, L, gen):
        self.why = (f"{ds(self.e1.date)}(월)과 {ds(self.e2.date)}(금)에 같은 거래처에서 같은 금액({won(self.amt)})으로 "
                    "산 것은 맞지만 적요(품목)가 다른 별개 구매이고, 간격이 4일이라 판단기준표 A-1의 '3일 안'에도 해당하지 않음")
        self.locs = [("jv", self.e1.uid), ("jv", self.e2.uid)]


class TrapMidYearAsset(Trap):
    def finish(self, L, gen):
        e = L.one("asset_buy")
        a = next(x for x in gen.assets if x["name"] == "업무용 노트북")
        months = 12 - a["acq"].month + 1
        self.why = (f"{ds(e.date)}에 산 노트북({won(a['cost'])})을 사용 개월 수({months}개월)만큼 월할 상각해 12/31 "
                    "감가상각비에 포함함 → 정상(판단기준표 B-1 미해당)")
        self.locs = [("jv", e.uid)]
        self.aux = [("acct", "감가상각비"), ("acct", "비품")]


class TrapAllowance(Trap):
    def finish(self, L, gen):
        add = L.one("allowance").total() if L.by_tag("allowance") else 0
        self.why = (f"기초에 대손충당금 {won(gen.open_allow)}을 이미 설정해 두었고 기말에 부족분 {won(add)}만 추가함(보충법) "
                    "→ 정상(판단기준표 B-4 미해당)")
        self.locs = [("acct", "대손충당금")]
        self.aux = [("acct", "대손상각비")]


class TrapRetirePaid(Trap):
    def prepare(self, gen):
        self.pay, self.paid = retire_payout(gen, self.rng)

    def finish(self, L, gen):
        add = L.one("retire_accrual").total() if L.by_tag("retire_accrual") else 0
        self.why = (f"{ds(self.pay.date)}에 퇴사자 퇴직금 {won(self.paid)}을 퇴직급여충당부채에서 지급하고, 12/31에 퇴직급여 "
                    f"{won(add)}으로 충당부채를 다시 설정함 → 정상(판단기준표 B-5 미해당)")
        self.locs = [("acct", "퇴직급여충당부채")]
        self.aux = [("acct", "퇴직급여"), ("jv", self.pay.uid)]


ERROR_CLASSES = {"B-1": B1, "B-2": B2, "B-3": B3, "B-4": B4, "B-5": B5, "B-6": B6, "B-7": B7, "B-8": B8,
                 "B-9": B9, "B-10": B10, "A-1": A1, "A-2": A2, "A-3": A3, "E-1": E1, "E-2": E2,
                 "K-1": K1, "K-2": K2}
TRAP_CLASSES = {"DC형퇴직연금": TrapDC, "정기임차료": TrapRent, "차감계정잔액": TrapContra,
                "소액수선비": TrapRepair, "가지급금기중정리": TrapSuspense, "선급보험료정상": TrapPrepaid,
                "서비스업매출원가없음": TrapService, "세전손실": TrapLoss, "부가세결산상계": TrapVat,
                "외화기말환산": TrapFx, "분기이자": TrapQuarterInterest, "주중재구매": TrapRebuy,
                "기중취득자산": TrapMidYearAsset, "대손충당금기설정": TrapAllowance, "퇴직금지급후설정": TrapRetirePaid,
                "경조금20만이하": TrapCondolence}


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
    industry, detail = plan["업종"], plan["현실감"] == "상세"
    errs, n_err = _items(plan["오류"], ERROR_ORDER + EVIDENCE_ORDER + ACCOUNT_ORDER, "오류")
    acc_codes = [c for c, _, _ in (errs or []) if c in ACCOUNT_ORDER]
    if acc_codes and not plan.get("계정점검"):
        raise ValueError(f"{acc_codes}는 계정 체크리스트 시험지(\"계정점검\": true)에서만 심을 수 있습니다.")
    if plan.get("계정점검") and any(c == "A-2" for c, _, _ in (errs or [])):
        # A-2(복리후생비 방식)의 바른 장부에는 계좌이체 기업업무추진비가 있어 K-2에 걸린다
        raise ValueError("계정점검 시험지에는 A-2를 심지 않습니다.")
    ev_codes = [c for c, _, _ in (errs or []) if c in EVIDENCE_ORDER]
    if ev_codes and not plan.get("증빙"):
        raise ValueError(f"{ev_codes}는 급여대장 증빙을 만드는 시험지(\"증빙\": true)에서만 심을 수 있습니다.")
    if "E-2" in ev_codes and industry != "제조업":
        raise ValueError("E-2(제조원가·판관비 인건비 분류)는 제조업 시험지에서만 심을 수 있습니다.")
    if plan.get("증빙") and any(c == "B-2" for c, _, _ in (errs or [])):
        raise ValueError("증빙 시험지에는 B-2를 심지 않습니다(12월 급여를 다음 해에 주는 상황이 급여대장과 엇갈림).")
    traps, n_trap = _items(plan["함정"], TRAP_ORDER + ACCOUNT_TRAPS, "함정")
    if traps and not plan.get("계정점검") and any(t in ACCOUNT_TRAPS for t, _, _ in traps):
        raise ValueError(f"{ACCOUNT_TRAPS}는 계정 체크리스트 시험지(\"계정점검\": true)에서만 심을 수 있습니다.")
    pre = plan.get("결산단계") == "결산 전"
    pre_vat_auto = False
    if pre:
        if errs is None:
            raise ValueError("결산 전 시험지는 '오류'를 목록으로 지정하세요(결산정리 할 일은 자동으로 들어감).")
        have = {c for c, _, _ in errs}
        for c in PRE_TODO_AUTO:
            if c in have or allowed(c, industry, detail) or (c == "B-5" and pension == "DC형"):
                continue
            errs.append((c, None, None))
        # 결산 전이면 12/31 2기 부가세 상계도 아직 없다(클로브 장부와 같음) → B-9 기말상계 방식으로 뺀다
        if "B-9" not in have and not allowed("B-9", industry, detail):
            errs.append(("B-9", "기말상계", None))
            pre_vat_auto = True
        errs.sort(key=lambda x: ERROR_ORDER.index(x[0]))
    if errs is None:
        pool = [c for c in ERROR_ORDER if not allowed(c, industry, detail)]
        if n_err == "랜덤":
            # 5번에 1번꼴로 오류가 하나도 없는 깨끗한 장부(잘못 경보 시험용)
            n_err = 0 if rng.random() < 0.2 else rng.randint(1, len(pool))
        if n_err > len(pool):
            raise ValueError(f"오류는 최대 {len(pool)}개까지 심을 수 있습니다(같은 유형은 1개씩).")
        errs = [(c, None, None) for c in sorted(rng.sample(pool, n_err), key=ERROR_ORDER.index)]
    ecodes = {c for c, _, _ in errs}
    for c, _, _ in errs:
        if allowed(c, industry, detail):
            raise ValueError(allowed(c, industry, detail))
    # B-5 방식은 퇴직연금 유형과 맞아야 한다: 충당부채 ↔ DB형·없음, DC부담금 ↔ DC형
    for k, (c, v, m) in enumerate(errs):
        if c != "B-5":
            continue
        if v is None:
            # 퇴직연금 '자동'이면 예전처럼 충당부채 방식(고정시험지가 같은 시드로 같은 장부를 만들도록 난수를 쓰지 않음)
            v = "DC부담금" if pension == "DC형" else "충당부채"
        if v == "DC부담금":
            if pension in ("DB형", "없음"):
                raise ValueError(f"B-5 방식 'DC부담금'은 퇴직연금이 DC형이어야 합니다(지정값: {pension}).")
            pension = "DC형"
        elif pension == "DC형":
            raise ValueError(f"퇴직연금이 DC형이면 B-5는 방식 'DC부담금'만 심을 수 있습니다(지정 방식: {v}).")
        errs[k] = (c, v, m)
    if traps is None:
        pool = [t for t in TRAP_ORDER if not any((c, t) in CONFLICTS for c in ecodes)
                and not allowed(t, industry, detail)]
        if pension in ("DB형", "없음"):
            pool = [t for t in pool if t != "DC형퇴직연금"]
        if pension == "DC형":
            pool = [t for t in pool if t != "퇴직금지급후설정"]
        if pre:   # 결산 전 장부에는 결산 때 하는 분개(기말 환산·2기 부가세 상계)가 있을 수 없다
            pool = [t for t in pool if t not in PRE_NO_TRAPS]
        if n_trap == "랜덤":
            n_trap = rng.randint(min(2, len(pool)), min(4, len(pool)))
        if n_trap > len(pool):
            raise ValueError(f"이 오류 조합에서는 함정을 최대 {len(pool)}개까지 넣을 수 있습니다.")
        # 서로 모순되는 함정(퇴직연금 유형이 다름)은 같이 뽑지 않는다 — 하나를 고르면 다른 쪽은 건너뛴다
        picked = []
        for t in rng.sample(pool, len(pool)):
            if len(picked) == n_trap:
                break
            if any(frozenset((t, p)) in TRAP_EXCLUSIVE for p in picked):
                continue
            picked.append(t)
        traps = [(t, None, None) for t in sorted(picked, key=TRAP_ORDER.index)]
    for t, _, _ in traps:
        if allowed(t, industry, detail):
            raise ValueError(allowed(t, industry, detail))
        for c in ecodes:
            if (c, t) in CONFLICTS:
                raise ValueError(f"오류 {c}와 함정 '{t}'는 함께 넣을 수 없습니다(같은 계정을 정반대로 다룸).")
    tcodes = {t for t, _, _ in traps}
    if "퇴직금지급후설정" in tcodes and "DC형퇴직연금" in tcodes:
        raise ValueError("함정 '퇴직금지급후설정'(DB형·없음)과 'DC형퇴직연금'은 함께 넣을 수 없습니다.")
    if "퇴직금지급후설정" in tcodes and pension == "DC형":
        raise ValueError("함정 '퇴직금지급후설정'은 퇴직연금이 DB형 또는 없음이어야 합니다.")
    if "DC형퇴직연금" in tcodes:
        if pension in ("DB형", "없음"):
            raise ValueError(f"함정 'DC형퇴직연금'은 퇴직연금 유형이 DC형이어야 합니다(지정값: {pension}).")
        pension = "DC형"
    elif pension == "DC형" and "B-5" not in ecodes:
        traps.append(("DC형퇴직연금", None, None))   # DC형 회사는 그 자체가 B-5 함정이므로 정답지에 적는다
    elif pension == "자동":
        pension = rng.choice(["DB형", "없음"])
    E = [ERROR_CLASSES[c](c, seed, v, m) for c, v, m in errs]
    T = [TRAP_CLASSES[t](t, seed, None, m) for t, _, m in traps]
    if pre and plan.get("결산단계표시", True):
        # 회사 정보에 '결산 전'이 적혀 있으면 결산 때 할 처리는 오류가 아니라 할 일 → 기대 판정 '결산정리 필요'
        for e in E:
            if e.code in PRE_TODO:
                e.expected = PRE_VERDICT if e.code != "B-10" else f"{PRE_VERDICT} 또는 확인 필요"
            elif e.code == "B-9" and pre_vat_auto:
                # 2기 부가세는 다음 해 1월 확정신고 때 정리하므로 결산 전엔 남아 있는 게 보통 → 할 일 또는 정리 필요
                e.expected = f"{PRE_VERDICT} 또는 정리 필요"
    return E, T, pension
