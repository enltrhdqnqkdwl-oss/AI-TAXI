"""결산 실무 실수 점검(스킬 v4.2): 서울시립대 특강·회계법인 미팅에서 들은 현장 실수 중 장부만으로 보이는 것.
check_ledger.py가 항상 부른다.

기준(references/criteria.md 'C 결산 실무 실수' 절)
- B-6 보강 가지급금·가수금 동시 잔액: 둘 다 기말 잔액이 남음 → 같은 상대방이면 상계해 순액으로 정리
- B-16 거래처 채권·선수금 미정리: 같은 거래처에 매출채권과 선수금이 함께 남음(v3.9 보류 → v4.2 기본)
- V-2  이자수익 원천징수 누락: 다른 이자는 선납세금을 잡았는데 100만원 이상 이자수익에 선납세금이 없음(v3.9 보류 → v4.2 기본)
- B-17 매출채권의 가지급금 대체: 한 전표에서 (차) 가지급금 / (대) 매출채권 — 못 받은 외상값을 가지급금으로 돌림
- B-18 매출원가율 급변: 매출원가를 달마다 잡는 회사에서 결산월 원가율이 다른 달 중앙값과 크게 다름(기말 재고 조정 의심)
숫자는 여기서 계산하고(추정은 '추정'이라고 적음), 기준값은 config.json thresholds에서 읽는다.
"""
import statistics

from check_extra import LAW as XLAW, NAME as XNAME

LAW = {
    "B-6": ("상계는 법적 권리·순액 결제 의도가 있을 때 일반기업회계기준 2.42 [확인 2026-11-14 회계위키] / 가지급금·가수금 정리 문단 [규정 없음]",
            "동일인 가지급금과 가수금은 상계 후 순액으로 업무무관 가지급금 계산: 법인세법 시행령 제53조 제3항 후단 [원문 미확인], "
            "상환기간·이자율 약정이 있어 상계할 수 없으면 상계하지 않음: 법인세법 시행규칙 제28조 제2항 [확인 2026-11-28 세법DB]",
            "(차) 가수금 / (대) 가지급금 — 같은 상대방(대표이사 등) 몫만큼 상계하고 남은 순액을 대여금·차입금 등 실제 내용으로 대체"),
    "B-16": XLAW["B-16"],
    "V-2": XLAW["V-2"],
    "B-17": ("회수할 수 없는 매출채권은 대손충당금과 상계·대손상각비 처리, 다른 채권으로 바꿀 근거 [규정 없음 — 거래 실질]",
             "가지급금은 업무무관 가지급금 인정이자·지급이자 손금불산입 대상: 법인세법 제28조 제1항 제4호 나목, 시행령 제89조 제3항 [확인 2026-11-13 국가법령정보센터] / "
             "대손 요건 법인세법 시행령 제19조의2 [원문 미확인]",
             "실제 내용 확인: 못 받은 외상값이면 (차) 대손충당금·대손상각비 / (대) 외상매출금, 대표이사 등이 대신 받아 썼으면 대여금(인정이자 검토)으로 정리"),
    "B-18": ("재고자산은 판매해 수익을 인식한 기간에 매출원가로 인식: 일반기업회계기준 제7장 문단 7.20 [확인 2026-11-14 회계위키]",
             "재고자산 평가방법은 신고한 방법으로 일관 적용: 법인세법 시행령 제74조 [원문 미확인]",
             "기말 재고 실사표·수불부로 결산월 매출원가(기말 재고)를 다시 확인 — 세금에 맞춘 조정이었다면 실사 금액으로 되돌림"),
}
NAME = {"B-6": "가지급금·가수금 동시 잔액(상계 누락)", "B-16": XNAME["B-16"], "V-2": XNAME["V-2"],
        "B-17": "매출채권의 가지급금 대체", "B-18": "매출원가율 급변(기말 재고 조정 의심)"}


def won(x):
    return f"{x:,.0f}"


def run_close(j, st, cfg, pre):
    """j: 전표(date, voucher, account, debit, credit, partner, memo). st: check_ledger.run()의 잔액 상태.
    반환: (후보, 데이터 참고사항, 점검하지 못한 기준, 정상으로 본 예외)"""
    cands, notes, skipped, ok = [], [], [], []
    A, T = cfg["accounts"], cfg["thresholds"]
    closing, nature = st["closing"], st["nature"]
    has_bal, cdate = st["has_bal"], st["cdate"]
    y = cdate.year
    accts = set(j["account"]) | set(nature)

    def add(code, verdict, where, evidence, amount=None):
        acc, tax, fix = LAW[code]
        cands.append({"기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where, "근거 데이터": evidence,
                      "금액": None if amount is None else round(float(amount)), "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})

    def ymd(d):
        return f"{d:%Y-%m-%d}"

    def net(names, debit_side):
        x = j[j["account"].isin(names)]
        d, c = x["debit"].sum(), x["credit"].sum()
        return d - c if debit_side else c - d

    # ── B-6 보강: 가지급금·가수금 동시 잔액 ─────────────
    pay = [a for a in A["suspense_payment"] if a in accts]
    rec = [a for a in A["suspense_receipt"] if a in accts]
    if pay and rec:
        if has_bal:
            gp = sum(abs(closing.get(a, 0)) for a in pay)
            gs = sum(abs(closing.get(a, 0)) for a in rec)
            basis = "기말 잔액"
        else:
            gp, gs = net(pay, True), net(rec, False)
            basis = "당기 증감(기초 잔액 정보 없음)"
        if gp >= 0.5 and gs >= 0.5:
            pp = set(j[j["account"].isin(pay)]["partner"]) - {""}
            ps = set(j[j["account"].isin(rec)]["partner"]) - {""}
            both = sorted(pp & ps)
            who = f" / 양쪽에 같은 상대방: {', '.join(both[:3])}" if both else ""
            add("B-6", "정리 필요", "가지급금·가수금",
                f"{basis} 가지급금 {won(gp)}원과 가수금 {won(gs)}원이 함께 남음{who} — 같은 상대방이면 "
                f"{won(min(gp, gs))}원을 상계하고 순액만 남겨야 인정이자 계산도 줄어듦(상환·이자 약정이 따로 있으면 예외)", min(gp, gs))

    # ── B-16 거래처 동시 잔액(당기 전표 기준) ──────────
    recv = set(A["receivables"])
    adv = {a for a in accts if a == "선수금" or a.endswith("선수금")}
    if adv and (j["partner"] != "").any():
        def pbal(names, debit_side):
            x = j[j["account"].isin(names) & (j["partner"] != "")]
            s = x.groupby("partner")[["debit", "credit"]].sum()
            return (s["debit"] - s["credit"]) if debit_side else (s["credit"] - s["debit"])
        rb, ab = pbal(recv, True), pbal(adv, False)
        for p in sorted(set(rb.index) & set(ab.index)):
            if rb[p] > 0 and ab[p] > 0:
                add("B-16", "정리 필요", f"{p} 외상매출금·선수금",
                    f"거래처 {p}: 당기 전표 기준 매출채권 {won(rb[p])}원과 선수금 {won(ab[p])}원이 함께 남음 — "
                    "계약금을 기성 대금에 충당했다면 대체 필요", min(rb[p], ab[p]))

    # ── V-2 이자수익 원천징수 ─────────────────────────
    inc = j[j["account"].str.contains("이자수익") & (j["credit"] > 0)]
    if len(inc) >= 2:
        pre_rows = j[j["account"].str.contains("선납세금") & (j["debit"] > 0)]
        prepaid = set(pre_rows["voucher"].astype(str) + "|" + pre_rows["date"].astype(str))
        key = inc["voucher"].astype(str) + "|" + inc["date"].astype(str)
        withp, without = inc[key.isin(prepaid)], inc[~key.isin(prepaid)]
        if len(withp) >= 1:
            for _, r in without[without["credit"] >= 1_000_000].iterrows():
                add("V-2", "확인 필요", f"전표 {r['voucher']} ({ymd(r['date'])}, 이자수익)",
                    f"이자수익 {won(r['credit'])}원에 선납세금(원천징수) 기록이 없음 — 같은 장부의 다른 이자 {len(withp)}건은 선납세금을 잡음. "
                    f"순액으로 계상했다면 총액 추정 {won(r['credit'] / 0.846)}원(법인세 14%+지방세 1.4% 원천징수 가정)",
                    r["credit"] / 0.846 - r["credit"])

    # ── B-17 매출채권 → 가지급금 대체 ──────────────────
    if pay:
        dr = j[j["account"].isin(pay) & (j["debit"] > 0)]
        cr = j[j["account"].isin(recv) & (j["credit"] > 0)]
        for (v, d), g in dr.groupby(["voucher", "date"]):
            m = cr[(cr["voucher"] == v) & (cr["date"] == d)]
            if m.empty:
                continue
            amt = min(g["debit"].sum(), m["credit"].sum())
            who = ", ".join(sorted(set(m["partner"]) - {""})[:3])
            add("B-17", "확인 필요", f"전표 {v} ({ymd(d)}, 가지급금·{m['account'].iloc[0]})",
                f"(차) 가지급금 {won(g['debit'].sum())}원 / (대) {m['account'].iloc[0]} {won(m['credit'].sum())}원"
                + (f" — 거래처 {who}" if who else "") +
                " — 안 맞는 외상값을 가지급금으로 돌렸다면 대손 또는 실제 내용으로 정리(가지급금으로 두면 인정이자 대상)", amt)

    # ── B-18 매출원가율 급변 ──────────────────────────
    jump = T.get("cogs_ratio_jump", 0.15)
    sales_acc = [a for a in accts if "매출" in a and "원가" not in a and nature.get(a, "수익") == "수익"
                 and not a.endswith(("채권", "외상매출금")) and "외상" not in a and "할인" not in a]
    cogs_acc = [a for a in A["cogs"] if a in accts]
    if not pre and sales_acc and cogs_acc:
        jy = j[j["date"].dt.year == y]
        mon = jy["date"].dt.month
        s = (jy[jy["account"].isin(sales_acc)].groupby(mon)[["credit", "debit"]].sum())
        c = (jy[jy["account"].isin(cogs_acc)].groupby(mon)[["debit", "credit"]].sum())
        sm = (s["credit"] - s["debit"]) if len(s) else s
        cm = (c["debit"] - c["credit"]) if len(c) else c
        months = [m for m in sorted(set(sm.index) & set(cm.index)) if sm[m] > 0 and cm[m] > 0]
        if len(months) >= 6:
            last = max(months)
            ratio = {m: cm[m] / sm[m] for m in months}
            base = statistics.median(ratio[m] for m in months if m != last)
            diff = ratio[last] - base
            if abs(diff) >= jump:
                add("B-18", "확인 필요", f"{last}월 매출원가",
                    f"{last}월 매출원가율 {ratio[last]:.0%}(매출 {won(sm[last])}원, 매출원가 {won(cm[last])}원) — 다른 달 중앙값 {base:.0%}보다 "
                    f"{abs(diff):.0%}p {'높음' if diff > 0 else '낮음'}. 기말 재고를 {'적게' if diff > 0 else '많게'} 잡았을 수 있음"
                    f"(원가율 차이로 본 추정 영향 {won(abs(diff) * sm[last])}원)", abs(diff) * sm[last])
        elif cm.sum() > 0 if len(cm) else False:
            skipped.append({"기준": "B-18", "이유": "매출원가를 달마다 잡지 않아(결산 때 한 번에 대체) 달별 원가율을 비교할 수 없음 — 전기 원가율과 비교 필요"})
    return cands, notes, skipped, ok
