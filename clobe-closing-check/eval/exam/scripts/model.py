"""장부 자료 구조: 분개 줄(Line), 전표(Entry), 장부(Ledger)."""
import copy
from dataclasses import dataclass, field
from datetime import date, timedelta

import accounts as A
import ledger_format as F

YEAR = 2026
START = date(YEAR, 1, 1)
END = date(YEAR, 12, 31)


@dataclass
class Line:
    account: str
    dr: int = 0
    cr: int = 0
    party: str = ""
    memo: str = ""

    def sig(self):
        return (self.account, self.dr, self.cr, self.party, self.memo)


@dataclass
class Entry:
    uid: int
    date: date
    lines: list
    tag: str = ""
    seq: int = 0
    jv: str = ""

    def sig(self):
        return (self.date, tuple(l.sig() for l in self.lines))

    def total(self):
        return sum(l.dr for l in self.lines)


class LedgerError(Exception):
    pass


@dataclass
class Ledger:
    entries: list = field(default_factory=list)
    opening: dict = field(default_factory=dict)   # 계정 → 기초 잔액(성격 기준 부호)
    company: dict = field(default_factory=dict)
    opening_parties: dict = field(default_factory=dict)   # 계정 → {거래처: 기초 잔액} (합계는 opening과 같음)
    _next_uid: int = 1

    def add(self, d, lines, tag=""):
        if not (START <= d <= END):
            raise LedgerError(f"기간 밖 일자: {d}")
        lines = [l for l in lines if l.dr or l.cr]
        for l in lines:
            if l.account not in A.ACCOUNTS:
                raise LedgerError(f"계정과목표에 없는 계정: {l.account}")
            if l.dr < 0 or l.cr < 0 or (l.dr and l.cr):
                raise LedgerError(f"차변·대변 금액 형식 오류: {l}")
        dr = sum(l.dr for l in lines)
        cr = sum(l.cr for l in lines)
        if dr != cr or dr == 0:
            raise LedgerError(f"차대 불일치 전표 {d} {tag}: 차변 {dr} / 대변 {cr}")
        e = Entry(uid=self._next_uid, date=d, lines=lines, tag=tag, seq=self._next_uid)
        self._next_uid += 1
        self.entries.append(e)
        return e

    def by_tag(self, tag):
        return [e for e in self.entries if e.tag == tag]

    def one(self, tag):
        found = self.by_tag(tag)
        if len(found) != 1:
            raise LedgerError(f"태그 {tag} 전표가 {len(found)}건")
        return found[0]

    def get(self, uid):
        for e in self.entries:
            if e.uid == uid:
                return e
        raise LedgerError(f"전표 uid {uid} 없음")

    def remove(self, entry):
        self.entries = [e for e in self.entries if e.uid != entry.uid]

    def movements(self):
        mv = {a: 0 for a in A.ORDER}
        for e in self.entries:
            for l in e.lines:
                sign = 1 if A.nature(l.account) in A.DEBIT_NATURE else -1
                mv[l.account] += sign * (l.dr - l.cr)
        return mv

    def closing(self):
        mv = self.movements()
        return {a: self.opening.get(a, 0) + mv[a] for a in A.ORDER}

    def sorted_entries(self):
        return sorted(self.entries, key=lambda e: (e.date, e.seq))

    def number(self, per_day=False):
        """일자순으로 전표번호를 다시 매긴다(심은 위치가 번호로 티 나지 않게).
        per_day=True(위하고 형식): 날짜마다 50001부터 다시 매기고 jv는 '월일-번호'로 둔다."""
        day, n = None, 0
        for i, e in enumerate(self.sorted_entries(), 1):
            if per_day:
                n = n + 1 if e.date == day else F.WEHAGO_JV_START
                day = e.date
                e.jv = F.wehago_jv(e.date, n)
            else:
                e.jv = f"{F.JV_PREFIX}{i:0{F.JV_DIGITS}d}"

    def clone(self):
        return copy.deepcopy(self)


def bizday(d, backward=False):
    """주말이면 평일로 옮긴다. 달이 바뀌면 반대 방향으로 옮긴다."""
    orig = d
    step = -1 if backward else 1
    while d.weekday() >= 5:
        d += timedelta(days=step)
    if d.month != orig.month or d.year != orig.year:
        d = orig
        while d.weekday() >= 5:
            d -= timedelta(days=step)
    return d


def month_day(m, day):
    import calendar
    last = calendar.monthrange(YEAR, m)[1]
    return date(YEAR, m, min(day, last))


def month_end(m):
    return month_day(m, 31)
