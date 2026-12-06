# -*- coding: utf-8 -*-
import os
import random

from engine import D, Y, bday, eom, save_xlsx_table

SUR = list("김이박최정강조윤장임한오서신권황안송류전홍고문양손배백허유남심노하곽성차주우구민진나지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모남궁탁국어은편용예경봉사부황보")
GIV = ["민준", "서연", "도윤", "지우", "하준", "서윤", "은우", "지민", "시우", "수아", "예준", "하은", "주원", "지유", "건우",
       "윤서", "현우", "채원", "우진", "다은", "선우", "지아", "연우", "수빈", "정우", "예린", "승현", "소율", "준혁", "가은",
       "태윤", "나연", "재원", "유진", "동현", "혜원", "성민", "미정", "영호", "경희", "상훈", "은정", "진호", "보람",
       "광수", "명숙", "철민", "순자", "형준", "다인"]


def names(rng, n, used=None):
    used = used if used is not None else set()
    out = []
    while len(out) < n:
        nm = rng.choice(SUR[:30]) + rng.choice(GIV)
        if nm not in used:
            used.add(nm)
            out.append(nm)
    return out


def rdays(rng, m, n, lo=1, hi=28):
    """m월의 영업일 n개(중복 허용, 정렬)."""
    ds = [bday(m, rng.randint(lo, hi)) for _ in range(n)]
    return sorted(ds)


def approval(rng, d):
    return f"{d.strftime('%Y%m%d')}-{rng.choice(['10','41','42','45','46'])}{rng.randint(100000, 999999)}-{rng.randint(10000000, 99999999)}"


def bank_rows(book, bank, code=103, extra=None, override=None, start_bal=None):
    """통장 거래내역 행 생성: (date, desc, out, in, memo). extra: [(date, desc, out, in)] 장부에 없는 거래.
    override: {loc: (desc, out, in)} 장부와 다른 실제 거래."""
    rows = []
    for v in book.order:
        for c, dr, cr, p, m in v['lines']:
            if c == code and p == bank:
                others = [x for x in v['lines'] if x[0] != code]
                desc = v['meta'].get('bank_desc') or (others[0][3] if others and others[0][3] else m)
                o, i = cr, dr
                if override and v['loc'] in override:
                    desc, o, i = override[v['loc']]
                rows.append([v['date'], desc, o, i, m, v['seq']])
    for e in (extra or []):
        rows.append([e[0], e[1], e[2], e[3], e[4] if len(e) > 4 else '', 10 ** 9])
    rows.sort(key=lambda r: (r[0], r[5]))
    bal = start_bal if start_bal is not None else sum(dr - cr for c, p, dr, cr in book.opening if c == code and p == bank)
    out = []
    for d, desc, o, i, m, _ in rows:
        bal += i - o
        out.append([d, desc, o, i, bal, m])
    return out
