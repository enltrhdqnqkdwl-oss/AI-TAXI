"""판단기준표(클로브_결산오류판단기준_20261114_v3.1.xlsx, 13개 기준)의 '판단 기준(데이터 조건)'을 코드로 옮긴 검사기.

입력은 장부 파일에서 읽은 그대로의 자료(view)다.
  view = {"lines": [{date, jv, account, dr, cr, party, memo}, ...],
          "balances": {계정: {"nature", "open", "close"}},
          "company": {...}}
결과: hits(기준에 걸린 것) 와 exceptions(조건엔 걸렸지만 예외에 해당한 것)
"""
import re
from collections import defaultdict

# 판단기준표의 임시 기준값 — 기준표가 바뀌면 여기만 고친다.
CFG = {
    "regular_accounts": ["급여", "임차료", "이자비용"],             # B-2 ① 정기 비용
    "loan_accounts": ["단기차입금", "장기차입금"],                   # B-2 ②
    "accrued_account": "미지급비용",                                 # B-2 ③
    "prepaid_check_accounts": ["보험료", "임차료"],                  # B-3 ①②
    "prepaid_ratio": 6,                                              # B-3 ① 월평균의 6배(임시 기준)
    "next_year_pattern": r"2027",                                    # B-3 ② 다음 해 기간
    "prepaid_account": "선급비용",                                   # B-3 ③
    "receivable_accounts": ["외상매출금", "받을어음"],               # B-4
    "bad_debt_expense": "대손상각비",
    "salary_accounts": ["급여", "임금", "상여금"],                   # B-5
    "retire_expense": "퇴직급여",
    "retire_provision": "퇴직급여충당부채",
    "suspense_accounts": ["가지급금", "가수금"],                     # B-6
    "related_party_words": ["대표", "주주", "임원"],
    "dup_days": 3,                                                   # A-1 3일 안(임시 기준)
    "regular_min_months": 3,                                         # A-1 정기 거래로 보는 최소 개월 수
    "repair_account": "수선비",                                      # A-2 ①
    "repair_threshold": 6_000_000,                                   # 법인세법 시행령 제31조 제3항 제1호
    "welfare_accounts": ["복리후생비", "회의비"],                     # A-2 ②
    "entertain_words": ["거래처", "접대", "선물", "고객"],
    "tangible_accounts": ["비품", "차량운반구", "기계장치", "건물", "구축물", "공구와기구"],  # B-1
    "depreciation_expense": "감가상각비",
    "goods_sales": ["상품매출", "제품매출"],                          # B-7
    "cogs_accounts": ["상품매출원가", "제품매출원가", "매출원가"],
    "inventory_accounts": ["상품", "제품", "원재료", "재공품", "저장품"],
    "tax_expense": "법인세비용",                                        # B-8
    "tax_payable": "미지급법인세",
    "vat_output": "부가세예수금",                                       # B-9
    "vat_input": "부가세대급금",
    "fx_keyword": "외화",                                               # B-10
    "fx_gain_loss": ["외화환산이익", "외화환산손실"],
    "uncollected_days": 180,                                           # B-4 ② (탐지 스킬과 같은 값)
    "entertainment_accounts": ["기업업무추진비"],                       # K(심사 v2.2)
    "condolence_words": ["경조", "조의", "축의", "부의", "근조", "화환", "조화"],
    "card_word": "카드",
    "k_receipt_min": 30_000,                                           # 법인세법 시행령 제41조 제1항 제2호
    "k_condolence_min": 200_000,                                       # 같은 항 제1호(경조금)
}

VERDICT = {
    "B-1": "누락 의심", "B-2": "누락 의심", "B-3": "확인 필요", "B-4": "누락 의심", "B-5": "확인 필요",
    "B-6": "정리 필요", "A-1": "중복 의심", "A-2": "확인 필요", "A-3": "오류 의심",
    "B-7": "누락 의심", "B-8": "확인 필요", "B-9": "누락 의심", "B-10": "확인 필요",
    "E-1": "누락 의심", "E-2": "확인 필요",
    "K-1": "오류 의심", "K-2": "확인 필요",
}


def is_contra_name(acct, nature):
    return nature == "자산" and ("누계액" in acct or "충당금" in acct)


class Ctx:
    def __init__(self, view):
        self.v = view
        self.lines = view["lines"]
        self.bal = view["balances"]
        self.company = view.get("company", {})

    def close(self, a):
        return self.bal.get(a, {}).get("close", 0) or 0

    def open(self, a):
        return self.bal.get(a, {}).get("open", 0) or 0

    def dr_total(self, a):
        return sum(l["dr"] - l["cr"] for l in self.lines if l["account"] == a)

    def months(self, a):
        return {l["date"].month for l in self.lines if l["account"] == a and l["dr"] > 0}

    def jv_debits(self, a):
        out = defaultdict(int)
        for l in self.lines:
            if l["account"] == a:
                out[l["jv"]] += l["dr"]
        return out


def hit(code, locs, detail, verdict=None):
    seen, uniq = set(), []
    for x in locs:
        if x not in seen:
            seen.add(x)
            uniq.append(x)
    return {"code": code, "verdict": verdict or VERDICT[code], "locations": uniq, "detail": detail}


def check_B1(c, H, X):
    tang = [a for a in c.bal if any(a == t for t in CFG["tangible_accounts"]) and c.close(a) > 0]
    dep = c.dr_total(CFG["depreciation_expense"])
    accum = [a for a in c.bal if "감가상각누계액" in a and c.open(a) != 0 and c.close(a) == c.open(a)]
    cond1 = bool(tang) and dep == 0
    if cond1 or accum:
        why = []
        if cond1:
            why.append(f"① 유형자산({', '.join(tang)}) 잔액이 있는데 감가상각비 0원")
        if accum:
            why.append(f"② 감가상각누계액 변동 없음({', '.join(accum)})")
        H.append(hit("B-1", [CFG["depreciation_expense"]] + accum + tang, " / ".join(why)))


def check_B2(c, H, X):
    cond1 = [a for a in CFG["regular_accounts"]
             if set(range(1, 12)) <= c.months(a) and 12 not in c.months(a)]
    loan = any(c.close(a) > 0 or c.open(a) > 0 for a in CFG["loan_accounts"])
    int_m = len(c.months("이자비용"))
    cond2 = loan and int_m < 12
    cond3 = c.close(CFG["accrued_account"]) == 0
    if (cond1 or cond2) and cond3:
        why = []
        if cond1:
            why.append(f"① 1~11월 매달 있던 정기 비용({', '.join(cond1)}) 전표가 12월에만 없음")
        if cond2:
            why.append(f"② 차입금이 있는데 이자비용이 있는 달 {int_m}개월")
        why.append("③ 미지급비용 기말 잔액 0")
        locs = cond1 + (["이자비용"] if cond2 else []) + [CFG["accrued_account"]]
        # 판단기준표 v3.0: ①+③ 누락 의심, ②+③ 확인 필요(분기·연 단위 이자 지급일 수 있음)
        H.append(hit("B-2", locs, " / ".join(why), None if cond1 else "확인 필요"))


def check_B3(c, H, X):
    pat = re.compile(CFG["next_year_pattern"])
    cond3 = c.close(CFG["prepaid_account"]) == 0
    big, memo = [], []
    for a in CFG["prepaid_check_accounts"]:
        per = c.jv_debits(a)
        total = sum(per.values())
        avg = total / 12
        for jv, amt in per.items():
            if avg > 0 and amt >= CFG["prepaid_ratio"] * avg:
                big.append((jv, a, amt))
        for l in c.lines:
            if l["account"] == a and l["dr"] > 0 and pat.search(l["memo"] or ""):
                memo.append((l["jv"], a))
    if (big or memo) and cond3:
        locs = [j for j, *_ in big] + [j for j, _ in memo] + [a for _, a, _ in big] + [a for _, a in memo] \
            + [CFG["prepaid_account"]]
        why = []
        if big:
            why.append("① 월평균의 6배 이상 전표: " + ", ".join(f"{j}({a} {amt:,})" for j, a, amt in big))
        if memo:
            why.append("② 적요에 다음 해 기간: " + ", ".join(j for j, _ in memo))
        why.append("③ 선급비용 기말 잔액 0")
        H.append(hit("B-3", locs, " / ".join(why)))


def check_B4(c, H, X):
    ar = sum(c.close(a) for a in CFG["receivable_accounts"])
    allow = sum(c.close(a) for a in c.bal if "대손충당금" in a)
    exp = c.dr_total(CFG["bad_debt_expense"])
    if ar > 0 and allow == 0 and exp == 0:
        H.append(hit("B-4", ["대손충당금"] + [a for a in CFG["receivable_accounts"] if c.close(a) > 0]
                     + [CFG["bad_debt_expense"]],
                     f"① 외상매출금 등 {ar:,}원인데 대손충당금 0, 대손상각비 0"))
    # ② 거래처별 매출채권 잔액이 있는데 기간 중 회수(대변) 기록이 없음
    from datetime import date as _d
    per = defaultdict(lambda: [0, 0, None])
    for l in c.lines:
        if l["account"] in CFG["receivable_accounts"] and l["party"]:
            x = per[l["party"]]
            x[0] += l["dr"]
            x[1] += l["cr"]
            x[2] = l["date"] if x[2] is None else min(x[2], l["date"])
    for party, (d, cr, first) in sorted(per.items()):
        if d - cr > 0 and cr == 0 and (_d(2026, 12, 31) - first).days >= CFG["uncollected_days"]:
            H.append(hit("B-4", [f"거래처 {party}", party], f"② {party} 매출채권 {d:,}원, 기간 중 회수 없음",
                         "확인 필요"))


def check_B5(c, H, X):
    sal = sum(c.dr_total(a) for a in CFG["salary_accounts"])
    ret = c.dr_total(CFG["retire_expense"])
    prov = CFG["retire_provision"]
    cond1 = sal > 0 and ret == 0
    cond2 = c.close(prov) == c.open(prov)
    dc = "DC" in str(c.company.get("pension", ""))
    locs = [prov, CFG["retire_expense"]]
    if dc:
        # v3.1: DC형 예외는 '충당부채 미인식'에만 적용. 기여금(퇴직급여)이 0원이면 ③으로 지적(문단 21.6)
        if cond1:
            H.append(hit("B-5", [CFG["retire_expense"]],
                         f"③ 퇴직연금 DC형, 급여 {sal:,}원 지급, 퇴직급여(기여금) 0원"))
        else:
            X.append({"code": "B-5", "locations": locs,
                      "reason": f"예외 조건 해당: 퇴직연금 유형이 확정기여형(DC), 퇴직급여(기여금) {ret:,}원 계상"})
        return
    if cond1 and cond2:
        H.append(hit("B-5", locs, f"① 급여 {sal:,}원 지급, 퇴직급여 0원 / ② 퇴직급여충당부채 기말=기초({c.close(prov):,})"))
        return
    # 심사 v2.0: 기중에 퇴직금을 충당부채에서 지급(차변)만 하고 당기 설정(대변)이 없으면 ②가 안 맞아도 지적
    # (클로브 제공 장부 세온정밀에서 확인된 모양. 충당부채가 줄기만 하고 퇴직급여 0원)
    paid = sum(l["dr"] for l in c.lines if l["account"] == prov)
    accrued = sum(l["cr"] for l in c.lines if l["account"] == prov)
    if cond1 and paid > 0 and accrued == 0:
        H.append(hit("B-5", locs, f"① 급여 {sal:,}원 지급, 퇴직급여 0원 / ④ 퇴직급여충당부채는 기중 지급 {paid:,}원만 있고 당기 설정 없음"))


def check_B6(c, H, X):
    ceo = str(c.company.get("ceo", "") or "")
    for a in CFG["suspense_accounts"]:
        bal = c.close(a)
        jvs = [l["jv"] for l in c.lines if l["account"] == a]
        if bal != 0:
            parties = {l["party"] for l in c.lines if l["account"] == a and l["party"]}
            related = [p for p in parties if (ceo and ceo in p) or any(w in p for w in CFG["related_party_words"])]
            verdict = "세무 리스크 경고" if (a == "가지급금" and related) else "정리 필요"
            H.append(hit("B-6", [a] + jvs, f"① {a} 기말 잔액 {bal:,}원"
                         + (f" / ② 상대방 특수관계인({', '.join(sorted(related))})" if related else ""), verdict))
        elif jvs:
            X.append({"code": "B-6", "locations": [a] + jvs, "reason": f"기준 미해당: {a} 기중 발생분이 정리되어 기말 잔액 0"})


def check_A1(c, H, X):
    groups = defaultdict(list)
    for l in c.lines:
        side, amt = ("dr", l["dr"]) if l["dr"] else ("cr", l["cr"])
        if amt:
            groups[(l["party"], l["account"], side, amt)].append((l["date"], l["jv"]))
    pairs = {}
    for key, items in groups.items():
        items = sorted(set(items))
        months = {d.month for d, _ in items}
        for i in range(len(items)):
            for j in range(i + 1, len(items)):
                (d1, j1), (d2, j2) = items[i], items[j]
                if j1 == j2 or (d2 - d1).days > CFG["dup_days"]:
                    continue
                pk = tuple(sorted((j1, j2)))
                regular = len(months) >= CFG["regular_min_months"]
                rec = pairs.setdefault(pk, {"regular": True, "keys": []})
                rec["regular"] = rec["regular"] and regular
                rec["keys"].append(key)
    for (j1, j2), rec in sorted(pairs.items()):
        party, acct, side, amt = rec["keys"][0]
        if rec["regular"]:
            X.append({"code": "A-1", "locations": [j1, j2],
                      "reason": f"조건 해당(같은 거래처·금액·계정 3일 안 2건)이지만 매달 같은 금액인 정기 거래라 예외: "
                                f"{party} {acct} {amt:,}원"})
        else:
            H.append(hit("A-1", [j2, j1], f"{party} / {acct} / {amt:,}원 전표가 3일 안에 2건({j1}, {j2})"))


def check_A2(c, H, X):
    for jv, amt in sorted(c.jv_debits(CFG["repair_account"]).items()):
        if amt >= CFG["repair_threshold"]:
            H.append(hit("A-2", [jv, CFG["repair_account"]], f"① 수선비 한 건 {amt:,}원(600만원 이상) → 자본적 지출 여부 확인"))
        elif amt >= 3_000_000:
            X.append({"code": "A-2", "locations": [jv], "reason": f"기준 미해당: 수선비 {amt:,}원은 600만원 미만"})
    for l in c.lines:
        if l["account"] in CFG["welfare_accounts"] and l["dr"] > 0:
            words = [w for w in CFG["entertain_words"] if w in (l["memo"] or "")]
            if words:
                H.append(hit("A-2", [l["jv"], l["account"]],
                             f"② {l['account']} 적요에 '{', '.join(words)}' → 기업업무추진비 여부 확인"))


def check_A3(c, H, X):
    for a, b in c.bal.items():
        nat, close = b["nature"], b["close"] or 0
        if nat == "자산" and close < 0:
            if is_contra_name(a, nat):
                X.append({"code": "A-3", "locations": [a],
                          "reason": f"예외 조건 해당: {a}는 차감 계정이라 대변 잔액({close:,})이 정상"})
            else:
                H.append(hit("A-3", [a], f"① 자산 계정 {a} 기말 잔액 {close:,}원(대변 잔액)"))
        if nat == "부채" and close < 0:
            H.append(hit("A-3", [a], f"② 부채 계정 {a} 기말 잔액 {close:,}원(차변 잔액)"))


def check_B7(c, H, X):
    goods = sum(-c.dr_total(a) for a in CFG["goods_sales"])          # 수익은 대변이 +
    cogs = sum(c.dr_total(a) for a in CFG["cogs_accounts"])
    if goods > 0 and cogs == 0:
        inv = [a for a in CFG["inventory_accounts"] if a in c.bal]
        name = next((a for a in CFG["cogs_accounts"] if a in c.bal), CFG["cogs_accounts"][0])
        H.append(hit("B-7", [name] + inv, f"상품·제품 매출 {goods:,}원인데 매출원가 0원"))
    elif goods <= 0 and cogs == 0:
        X.append({"code": "B-7", "locations": ["외주용역비", "상품매출원가", "매출원가"],
                  "reason": "기준 미해당: 상품·제품 매출이 없음(서비스업)"})


def check_B8(c, H, X):
    rev = sum(b["close"] for a, b in c.bal.items() if b["nature"] == "수익")
    exp = sum(b["close"] for a, b in c.bal.items() if b["nature"] == "비용" and a != CFG["tax_expense"])
    pretax = rev - exp
    tax = c.dr_total(CFG["tax_expense"])
    if pretax > 0 and tax == 0:
        H.append(hit("B-8", [CFG["tax_expense"], CFG["tax_payable"]], f"법인세비용차감전이익 {pretax:,}원인데 법인세비용 0원"))
    elif pretax <= 0 and tax == 0:
        X.append({"code": "B-8", "locations": [CFG["tax_expense"], CFG["tax_payable"]],
                  "reason": f"기준 미해당: 법인세비용차감전 손실({pretax:,}원)"})


def check_B9(c, H, X):
    o, i = CFG["vat_output"], CFG["vat_input"]
    if o not in c.bal and i not in c.bal:
        return
    ob, ib = c.close(o), c.close(i)
    oh2 = sum(l["cr"] for l in c.lines if l["account"] == o and l["date"].month >= 7)
    ih2 = sum(l["dr"] for l in c.lines if l["account"] == i and l["date"].month >= 7)
    if ob > oh2 + 1000 or ib > ih2 + 1000:
        H.append(hit("B-9", [o, i], f"① 기말 잔액이 하반기 발생액보다 큼(예수금 {ob:,} / 7~12월 {oh2:,}, "
                                    f"대급금 {ib:,} / 7~12월 {ih2:,})"))
    elif ob > 0 and ib > 0:
        H.append(hit("B-9", [o, i], f"② 예수금 {ob:,}·대급금 {ib:,}이 상계되지 않고 둘 다 남음", "정리 필요"))
    else:
        X.append({"code": "B-9", "locations": [o, i, "미지급세금"],
                  "reason": f"기준 미해당: 기말 예수금 {ob:,}원·대급금 {ib:,}원(결산 때 상계됨)"})


def check_B10(c, H, X):
    fx = [a for a in c.bal if CFG["fx_keyword"] in a and a not in CFG["fx_gain_loss"] and c.close(a) != 0]
    pl = sum(1 for l in c.lines if l["account"] in CFG["fx_gain_loss"])
    if fx and pl == 0:
        H.append(hit("B-10", fx + CFG["fx_gain_loss"], f"외화 계정({', '.join(fx)}) 잔액이 있는데 외화환산이익·손실 기록 없음"))
    elif fx:
        X.append({"code": "B-10", "locations": fx + CFG["fx_gain_loss"], "reason": "기준 미해당: 기말 외화환산 기록 있음"})


def check_E(c, H, X):
    """심사 v2.1 증빙 대조: 급여대장(view['payroll'])과 장부 급여 계정을 지급월마다 맞춘다.
    E-1 합계가 다름(장부 0원이면 누락 의심), E-2 합계는 같은데 생산 부서 인건비가 제조원가(5로 시작하는 계정코드)와 다름."""
    pay = c.v.get("payroll") or []
    if not pay:
        return
    sal = set(CFG["salary_accounts"])
    led, mfg = defaultdict(int), defaultdict(int)
    for l in c.lines:
        if l["account"] in sal:
            m = f"{l['date']:%Y-%m}"
            led[m] += l["dr"]
            if str(l.get("code") or "").startswith("5"):
                mfg[m] += l["dr"]
    by, prod = defaultdict(int), defaultdict(int)
    for p in pay:
        by[p["지급월"]] += p["금액"]
        if "생산" in p["부서"]:
            prod[p["지급월"]] += p["금액"]
    e1 = set()
    for m, g in sorted(by.items()):
        if led[m] != g:
            e1.add(m)
            H.append(hit("E-1", [f"급여({m})"], f"급여대장 {m} 지급합계 {g:,}원, 장부 급여 계정 {led[m]:,}원",
                         None if led[m] == 0 else "확인 필요"))
    if any(l.get("code") for l in c.lines):
        for m, p in sorted(prod.items()):
            if m not in e1 and mfg[m] != p:
                H.append(hit("E-2", [f"급여({m})"], f"급여대장 {m} 생산 부서 {p:,}원, 장부 제조원가 급여 계정 {mfg[m]:,}원"))


def check_K(c, H, X):
    """심사 v2.2 계정 체크리스트(기업업무추진비). 계정점검 시험지(view['kcheck'])에서만 본다.
    K-1 같은 전표에 부가세대급금이 있음. K-2 한 전표 3만원(경조금 20만원) 초과인데 부가세·카드 흔적이 없음."""
    if not c.v.get("kcheck"):
        return
    ent = set(CFG["entertainment_accounts"])
    by = defaultdict(list)
    for l in c.lines:
        by[l["jv"]].append(l)
    for jv, ls in by.items():
        if not any(l["account"] in ent and l["dr"] > 0 for l in ls):
            continue
        amt = sum(l["dr"] - l["cr"] for l in ls if l["account"] in ent)
        vat = sum(l["dr"] for l in ls if l["account"] == CFG["vat_input"])
        if vat:
            H.append(hit("K-1", [jv], f"기업업무추진비 {amt:,}원 전표에 부가세대급금 {vat:,}원"))
            continue
        card = any(CFG["card_word"] in (l.get("party") or "") for l in ls if l["cr"] > 0)
        memo = " ".join(l.get("memo") or "" for l in ls)
        cond = any(w in memo for w in CFG["condolence_words"])
        lim = CFG["k_condolence_min"] if cond else CFG["k_receipt_min"]
        if card:
            continue
        if amt > lim:
            H.append(hit("K-2", [jv], f"기업업무추진비 {amt:,}원(기준 {lim:,}원 초과)에 카드·부가세 흔적 없음"))
        elif cond:
            X.append({"code": "K-2", "locations": [jv], "reason": f"기준 미해당: 20만원 이하 경조금 {amt:,}원"})


ALL = [check_B1, check_B2, check_B3, check_B4, check_B5, check_B6, check_B7, check_B8, check_B9, check_B10,
       check_A1, check_A2, check_A3, check_E, check_K]


def run(view):
    c = Ctx(view)
    H, X = [], []
    for f in ALL:
        f(c, H, X)
    return H, X
