# -*- coding: utf-8 -*-
"""회사 공통 거래 생성기: 급여, 카드, 월 고정비, 기초 감가상각누계액."""
from engine import D, wd, eom, add_months, r10, YEAR_END
import datetime as dt

SURNAMES = list("김이박최정강조윤장임한오서신권황안송류홍")
GIVEN = ["민준", "서연", "도윤", "하은", "지호", "수아", "예준", "지유", "시우", "채원", "주원", "다은", "하준", "윤서",
         "건우", "서윤", "현우", "지민", "우진", "소율", "선우", "예린", "유찬", "가은", "태윤", "나연", "승현", "다인",
         "정우", "하린", "재원", "수빈", "동하", "은채", "성민", "아린", "준서", "유나", "민재", "세아"]


def names(rng, n):
    out, used = [], set()
    while len(out) < n:
        nm = rng.choice(SURNAMES) + rng.choice(GIVEN)
        if nm not in used:
            used.add(nm)
            out.append(nm)
    return out


def accum_open(cost, acq, life):
    months = (2024 - acq.year) * 12 + (12 - acq.month + 1)
    return min(int(cost / life * months / 12), cost - 1000)


def income_tax(g):
    """간이세액표 근사(부양가족 1인 기준)."""
    if g <= 1_100_000:
        return 0
    t = (min(g, 5_000_000) - 1_100_000) * 0.055
    if g > 5_000_000:
        t += (g - 5_000_000) * 0.17
    return r10(t)


def deductions(g, bonus=0):
    np_ = r10(min(g, 6_170_000) * 0.045)
    hi = r10(g * 0.03545)
    ltc = r10(hi * 0.1295)
    ei = r10((g + bonus) * 0.009)
    it = income_tax(g + bonus)
    lt = r10(it * 0.1)
    er = np_ + hi + ltc + r10((g + bonus) * 0.0115) + r10((g + bonus) * 0.008)
    return dict(국민연금=np_, 건강보험=hi, 장기요양=ltc, 고용보험=ei, 소득세=it, 지방소득세=lt), er


def payroll_year(b, staff, bonus=None, pay_day=25, open_wh=0, open_er=0, er_acct=811, er_acct_map=None):
    """staff: dict(name,title,base,acct,start=1,end=12). bonus: {month: [(name, amount, memo_acct)]}.
    반환: 급여대장 행 목록, 12월 회사부담분."""
    bonus = bonus or {}
    rows = []
    tax_office = b.p("세무서", "기관", bno="")
    nps = b.p("국민건강보험공단", "기관", bno="")
    if open_wh:
        b.post(wd(D(2025, 1, 10)), [(254, open_wh, 0, tax_office, "2024년 12월 원천세·4대보험 납부"),
                                    (262, open_er, 0, nps, "2024년 12월 4대보험 회사부담분"),
                                    (103, 0, open_wh + open_er, "", "2024년 12월 원천세·4대보험 납부")])
    dec_er = 0
    for m in range(1, 13):
        gross = {}
        wh = er = 0
        bmap = {}
        for nm, amt, acct, memo in bonus.get(m, []):
            bmap[nm] = (amt, acct, memo)
        er_by = {}
        for s in staff:
            if not (s.get("start", 1) <= m <= s.get("end", 12)):
                continue
            bo = bmap.get(s["name"], (0, None, ""))
            ded, e = deductions(s["base"], bo[0])
            tot_ded = sum(ded.values())
            gross[(s["acct"], f"{m}월 급여")] = gross.get((s["acct"], f"{m}월 급여"), 0) + s["base"]
            if bo[0]:
                gross[(bo[1], bo[2])] = gross.get((bo[1], bo[2]), 0) + bo[0]
            wh += tot_ded
            er += e
            ea = (er_acct_map or {}).get(s["acct"], er_acct)
            er_by[ea] = er_by.get(ea, 0) + e
            rows.append(dict(귀속월=f"2025-{m:02d}", 성명=s["name"], 직급=s["title"], 기본급=s["base"], 상여=bo[0],
                             지급합계=s["base"] + bo[0], **ded, 공제합계=tot_ded,
                             차인지급액=s["base"] + bo[0] - tot_ded,
                             지급일=wd(D(2025, m, pay_day)).isoformat()))
        b.payroll_month(m, [(a, g, memo) for (a, memo), g in gross.items()], wh, er, pay_day=pay_day)
        if m < 12:
            b.remit_withholding(m, wh, er, er_acct=[(a, v) for a, v in er_by.items()])
        else:
            dec_er = er_by
    return rows, dec_er


def card_month(b, m, specs):
    """specs: list of dict(acct, merchants, n=(a,b), amt=(lo,hi), deduct, memo, user, cat, weekday_only)."""
    rng = b.rng
    for s in specs:
        n = rng.randint(*s["n"])
        for _ in range(n):
            day = rng.randint(1, 28 if m == 2 else 30 if m in (4, 6, 9, 11) else 31)
            d = D(2025, m, day)
            if s.get("weekday_only", True):
                d = wd(d)
                if d.month != m:
                    d = D(2025, m, 1)
                    d = wd(d)
            amt = r10(rng.randint(*s["amt"]))
            mer = rng.choice(s["merchants"])
            b.card(d, mer, amt, s["acct"], s["memo"], deduct=s.get("deduct", True),
                   user=rng.choice(s.get("user", ["관리팀"])), cat=s.get("cat", ""))


def rand_day(rng, m, lo=1, hi=28):
    return wd(D(2025, m, rng.randint(lo, hi)))
