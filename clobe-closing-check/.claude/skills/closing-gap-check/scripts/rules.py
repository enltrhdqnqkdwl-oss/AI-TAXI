"""판단 기준 v4.0 — 기준마다 함수 하나. 숫자는 모두 여기서 계산하고, 기준값은 config.json에서만 읽는다.

각 함수는 Context(ctx)를 받아 ctx.add(…)로 후보를, ctx.exceptions·ctx.skipped·ctx.notes에 기록을 남긴다.
여러 계정을 나열할 때는 항상 정렬한다(실행마다 결과 순서·문자열이 같도록).
"""
import re

from common import cite_text, pick, threshold

CRITERIA_ORDER = ["B-1", "B-2", "B-3", "B-4", "B-5", "B-6", "B-7", "B-8", "B-9", "B-10", "A-1", "A-2", "A-3"]


class Context:
    def __init__(self, j, b, comp, cfg, citations):
        self.j, self.b, self.comp, self.cfg = j, b, comp, cfg
        self.A = dict(cfg["accounts"])
        self.K, self.ck = cfg["keywords"], cfg["company_keys"]
        self.cit = citations["criteria"]
        self.findings, self.exceptions, self.skipped, self.notes = [], [], [], []
        self.tol = threshold(cfg, "rounding_tolerance")

    def t(self, key):
        return threshold(self.cfg, key)

    def add(self, code, verdict, where, evidence, amount=None, cite_key=None):
        c = self.cit[cite_key or code]
        self.findings.append({
            "기준": code, "오류 유형": self.cit[code]["name"], "판정": verdict, "위치": where,
            "근거 데이터": evidence, "금액": None if amount is None else round(float(amount)),
            "회계 근거": cite_text(c["accounting"]), "세법 근거": cite_text(c["tax"]), "바른 처리 예": c["fix"],
        })

    # ── 준비: 계정 이름 자동 연결, 잔액 계산 ─────────────────
    def prepare(self, closing_date):
        import pandas as pd
        A, j, b = self.A, self.j, self.b
        all_names = sorted(set(j["account"]) | (set(b["account"]) if b is not None else set()))
        auto = []
        for g in A.get("fuzzy_groups", []):
            listed = A[g]
            extra = sorted(a for a in all_names if a not in listed and any(n in a for n in listed)
                           and not any(x in a for x in A.get("fuzzy_exclude", [])))
            if extra:
                A[g] = list(listed) + extra
                auto.append(f"{A.get('fuzzy_labels', {}).get(g, g)} ← {', '.join(extra)}")
        if auto:
            self.notes.append("이름이 비슷해 자동으로 점검 대상에 연결한 계정: " + " / ".join(auto)
                              + " (잘못 연결됐으면 담당자 확인 후 config.json에서 조정)")

        mv = j.groupby("account")[["debit", "credit"]].sum()
        self.debit, self.credit = mv["debit"].to_dict(), mv["credit"].to_dict()
        self.has_bal = b is not None
        self.nature, self.opening, self.closing = {}, {}, {}
        if self.has_bal:
            self.nature = dict(zip(b["account"], b["nature"]))
            self.opening = dict(zip(b["account"], b["opening"]))
            sheet_closing = dict(zip(b["account"], b["closing"]))
            for acc in sorted(set(self.nature) | set(mv.index)):
                move = self.debit.get(acc, 0) - self.credit.get(acc, 0)
                dn = self.nature.get(acc, "") in A["nature_debit"]
                calc = self.opening.get(acc, 0) + (move if dn else -move)
                alt = self.opening.get(acc, 0) - (move if dn else -move)   # 차감 계정을 반대 기준으로 적은 장부 대비
                if acc not in self.nature:
                    self.notes.append(f"계정별 잔액 시트에 없는 계정이 전표에 있음: {acc}")
                    self.closing[acc] = calc
                    continue
                sc = sheet_closing.get(acc, 0)
                if self.is_contra(acc) and abs(alt - sc) <= self.tol:
                    self.closing[acc] = sc
                else:
                    self.closing[acc] = calc
                    if abs(calc - sc) > self.tol:
                        self.notes.append(f"잔액 불일치: {acc} 시트 기말 {sc:,.0f} / 기초+전표 계산 {calc:,.0f}")
        tot_d, tot_c = j["debit"].sum(), j["credit"].sum()
        if abs(tot_d - tot_c) > self.tol:
            self.notes.append(f"전표 전체 차변 합계 {tot_d:,.0f}와 대변 합계 {tot_c:,.0f}가 다름")

        listed = set()
        for k, v in A.items():
            if isinstance(v, list) and k not in ("contra_keywords", "watch_keywords"):
                listed.update(v)
        self.all_acc = set(mv.index) | set(self.nature)
        odd = sorted(a for a in self.all_acc if a not in listed and not self.is_contra(a) and A["fx_keyword"] not in a
                     and any(w in a for w in A["watch_keywords"]))
        if odd:
            self.notes.append("점검 목록에 없지만 점검 대상과 비슷한 이름의 계정: " + ", ".join(odd)
                              + " → config.json 계정 묶음에 넣을지 확인 필요")

        if closing_date is None:
            self.cdate = j["date"].max()
            self.notes.append(f"결산일 정보가 없어 마지막 전표일({self.cdate:%Y-%m-%d})을 결산일로 봄")
        else:
            self.cdate = pd.to_datetime(closing_date)
        self.cmonth = self.cdate.month
        self.accrued = self.bal(A["accrued_expenses"]) if self.has_bal else None

    def is_contra(self, name):
        return any(k in name for k in self.A["contra_keywords"])

    def bal(self, names):
        return sum(self.closing.get(n, 0) for n in names)

    def dsum(self, names):
        return sum(self.debit.get(n, 0) for n in names)

    def net_credit(self, names):
        return sum(self.credit.get(a, 0) - self.debit.get(a, 0) for a in names)


# ── B 결산정리 누락 ───────────────────────────────────────────
def b1_depreciation(c):
    A, j = c.A, c.j
    if c.has_bal:
        tang = [a for a in A["tangible_assets"] if c.closing.get(a, 0) > 0]
        stale = sorted(a for a in c.closing if A["accumulated_depreciation_keyword"] in a and a in c.opening
                       and c.debit.get(a, 0) == 0 and c.credit.get(a, 0) == 0 and c.opening[a] != 0)
        if tang and c.dsum(A["depreciation_expense"]) == 0:
            ev = f"유형자산({', '.join(tang)}) 기말 합계 {c.bal(tang):,.0f}원인데 감가상각비 0원"
            if stale:
                ev += f", 감가상각누계액 {len(stale)}개 계정 모두 기초와 같음(당기 상각 없음)"
            c.add("B-1", "누락 의심", ", ".join([A["depreciation_expense"][0]] + stale), ev, c.bal(tang))
        else:
            for acc in stale:
                c.add("B-1", "누락 의심", acc, f"감가상각누계액 기말 = 기초 ({abs(c.opening[acc]):,.0f}원), 당기 상각 없음")
    elif not j[j["account"].isin(A["tangible_assets"])].empty and c.dsum(A["depreciation_expense"]) == 0:
        c.add("B-1", "확인 필요", "유형자산 계정", "유형자산 거래는 있는데 감가상각비 0원 (기말 잔액 정보 없음)")


def b2_accrued(c):
    A, j = c.A, c.j
    min_months = c.t("recurring_min_months")
    for acc in A["recurring_expenses"]:
        rows = j[(j["account"] == acc) & (j["debit"] > 0)]
        if rows.empty:
            continue
        months = set(rows["date"].dt.month)
        early = len([m for m in months if m != c.cmonth])
        if early >= min_months and c.cmonth not in months and c.accrued in (None, 0):
            avg = rows[rows["date"].dt.month != c.cmonth]["debit"].sum() / early
            tail = ", 미지급비용 0원" if c.accrued == 0 else " (미지급비용 잔액 정보 없음)"
            c.add("B-2", "누락 의심", acc,
                  f"결산월({c.cmonth}월)을 뺀 {early}개월 발생, 결산월 없음{tail} (월평균 {avg:,.0f}원)", avg)
    flagged = {f["위치"] for f in c.findings if f["기준"] == "B-2"}
    if c.has_bal and c.bal(A["borrowings"]) > 0 and c.accrued == 0:
        rows = j[j["account"].isin(A["interest_expense"]) & (j["debit"] > 0)]
        months = set(rows["date"].dt.month)
        # 결산월에 이자를 냈으면(분기·월 지급 모두) 미지급 이자가 없다. ①에서 같은 계정을 지적했으면 중복으로 보지 않는다.
        if len(months) < 12 and c.cmonth not in months and not (set(A["interest_expense"]) & flagged):
            c.add("B-2", "확인 필요", "이자비용",
                  f"차입금 기말 {c.bal(A['borrowings']):,.0f}원, 이자비용 발생 {len(months)}개월, 미지급비용 0원 "
                  "(분기·연 단위 지급인지 확인)")


def b3_prepaid(c):
    A, j = c.A, c.j
    pat = re.compile(c.K["next_period_pattern"])
    mult = c.t("prepaid_multiple")
    pp = A["prepaid_expenses"]
    pp_vouchers = set(j[j["account"].isin(pp)]["voucher"]) - {""}
    pp_partners = set(j[j["account"].isin(pp) & (j["debit"] > 0)]["partner"]) - {""}
    expense = {a for a, n in c.nature.items() if n == A["nature_expense"]} if c.has_bal else set(A["prepaid_targets"])
    for acc in sorted(expense | set(A["prepaid_targets"])):
        rows = j[(j["account"] == acc) & (j["debit"] > 0)]
        if rows.empty:
            continue
        avg = rows["debit"].sum() / 12
        for _, r in rows.iterrows():
            big = acc in A["prepaid_targets"] and avg > 0 and r["debit"] >= mult * avg
            nextp = any(int(y) > c.cdate.year for y in pat.findall(r["memo"]))
            if not (big or nextp):
                continue
            if (r["voucher"] and r["voucher"] in pp_vouchers) or (r["partner"] and r["partner"] in pp_partners):
                continue   # 선급비용으로 나눠 처리한 흔적이 있음 → 정상
            why = ([f"월평균 {avg:,.0f}원의 {r['debit'] / avg:.1f}배"] if big else []) + (["적요에 다음 해 기간 표기"] if nextp else [])
            tail = "선급비용 처리 기록 없음" if c.has_bal else "선급비용 잔액 정보 없음"
            c.add("B-3", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {acc})",
                  f"{r['debit']:,.0f}원, " + ", ".join(why) + f", {tail}", r["debit"])


def b4_allowance(c):
    A, j = c.A, c.j
    allow = sum(abs(v) for k, v in c.closing.items() if A["allowance_keyword"] in k)
    if c.has_bal:
        recv = [a for a in A["receivables"] if c.closing.get(a, 0) > 0]
        if recv and allow == 0 and c.dsum(A["bad_debt_expense"]) == 0:
            c.add("B-4", "누락 의심", "대손충당금",
                  f"매출채권({', '.join(recv)}) 기말 {c.bal(recv):,.0f}원, 대손충당금 0원, 대손상각비 0원", c.bal(recv))
    if not (j["partner"] != "").any():
        c.skipped.append({"기준": "B-4②③", "이유": "거래처 정보가 없어 거래처별 미회수 채권을 보지 못함"})
        return
    days = c.t("uncollected_days")
    stale = []
    rj = j[j["account"].isin(A["receivables"])]
    for p, g in sorted(rj.groupby("partner"), key=lambda x: x[0]):
        if not p:
            continue
        net = g["debit"].sum() - g["credit"].sum()
        if net > 0 and g["credit"].sum() == 0 and (c.cdate - g["date"].min()).days >= days:
            stale.append(net)
            c.add("B-4", "확인 필요", f"거래처 {p}",
                  f"매출채권 {net:,.0f}원, 기간 중 회수 기록 없음 (첫 발생 {g['date'].min():%Y-%m-%d})", net)
    # ③ 금액 부족: 대손충당금을 설정은 했지만 장기 미회수 채권 합계보다 작음(감리지적 KICPA-2025-09 유형)
    if c.has_bal and stale and allow > 0 and sum(stale) > allow:
        c.add("B-4", "확인 필요", "대손충당금",
              f"{days}일 넘게 회수 없는 매출채권 {len(stale)}곳 합계 {sum(stale):,.0f}원 > 대손충당금 {allow:,.0f}원 "
              "(회수가능성 평가 후 부족분 확인)", sum(stale) - allow, cite_key="B-4-부족")


def b5_retirement(c):
    A = c.A
    pension = str(pick(c.comp, c.ck["pension_type"]) or "").upper()
    sal, ret = c.dsum(A["salary"]), c.dsum(A["retirement_expense"])
    rl = A["retirement_liability"]
    unchanged = all(c.debit.get(a, 0) == 0 and c.credit.get(a, 0) == 0 for a in rl)
    if sal > 0 and "DC" in pension:
        if ret == 0:
            c.add("B-5", "확인 필요", ", ".join(A["retirement_expense"]),
                  f"급여 {sal:,.0f}원 지급, 퇴직연금 유형 '{pension}'인데 퇴직급여(DC 기여금) 0원", cite_key="B-5-DC")
        elif unchanged:
            c.exceptions.append({"기준": "B-5", "내용": "퇴직급여충당부채 변동 없음",
                                 "정상으로 본 이유": f"퇴직연금 유형 '{pension}', 퇴직급여(기여금) {ret:,.0f}원 계상 "
                                                 "(DC형은 기여금만 비용, 충당부채 미인식: 문단 21.6)"})
    elif sal > 0 and ret == 0 and unchanged:
        c.add("B-5", "확인 필요", ", ".join(rl),
              f"급여 {sal:,.0f}원 지급, 퇴직급여 0원, 충당부채 변동 없음, 퇴직연금 유형 '{pension or '정보 없음'}'")
        if not pension:
            c.skipped.append({"기준": "B-5 예외", "이유": "퇴직연금 유형 정보가 없어 DC형 예외 여부를 판단하지 못함"})


def b6_suspense(c):
    A, j = c.A, c.j
    ceo = str(pick(c.comp, c.ck["ceo_name"]) or "").strip()
    if not ceo:
        c.skipped.append({"기준": "B-6②", "이유": "대표자 이름 정보가 없어 특수관계인 여부를 적요의 '대표·주주' 같은 단어로만 판단함"})
    words = c.K["related_party"] + ([ceo] if ceo else [])
    for acc in A["suspense_payment"] + A["suspense_receipt"]:
        if c.has_bal:
            amt = c.closing.get(acc, 0)
        else:
            amt = c.debit.get(acc, 0) - c.credit.get(acc, 0)
            if acc in A["suspense_receipt"]:
                amt = -amt
        if abs(amt) < c.tol:
            continue
        rows = j[j["account"] == acc]
        text = " ".join(rows["partner"].tolist() + rows["memo"].tolist())
        rp = acc in A["suspense_payment"] and any(w and w in text for w in words)
        basis = "기말 잔액" if c.has_bal else "당기 증감(기초 잔액 정보 없음)"
        c.add("B-6", "세무 리스크 경고" if rp else "정리 필요", acc,
              f"{basis} {amt:,.0f}원" + (" / 상대방·적요에 특수관계인 표현 있음" if rp else ""), amt)


def b7_cogs(c):
    A = c.A
    rev = c.net_credit(A["goods_sales"])
    if rev <= 0 or c.dsum(A["cogs"]) != 0:
        return
    inv = [a for a in A["inventory"] if a in c.all_acc]
    out = sum(c.credit.get(a, 0) for a in inv)
    existing = next((a for a in A["cogs"] if a in c.all_acc), None)
    product = c.credit.get(A["product_sales"], 0) > c.credit.get(A["merchandise_sales"], 0)
    name = existing or A["cogs_by_sales"][A["product_sales"] if product else A["merchandise_sales"]]
    ev = f"상품·제품 매출 {rev:,.0f}원인데 매출원가 0원"
    if inv:
        ev += f", 재고자산({', '.join(inv)}) 당기 출고(대변) {out:,.0f}원"
    c.add("B-7", "누락 의심", ", ".join([name] + inv), ev, rev)


def b8_income_tax(c):
    A = c.A
    if not c.has_bal:
        c.skipped.append({"기준": "B-8", "이유": "계정 성격(수익·비용) 정보가 없어 법인세비용차감전이익을 계산하지 못함"})
        return
    rev = sum(c.credit.get(a, 0) - c.debit.get(a, 0) for a, n in sorted(c.nature.items()) if n == A["nature_revenue"])
    exp = sum(c.debit.get(a, 0) - c.credit.get(a, 0) for a, n in sorted(c.nature.items())
              if n == A["nature_expense"] and a not in A["income_tax_expense"])
    pretax = rev - exp
    if pretax > 0 and c.dsum(A["income_tax_expense"]) == 0:
        payable = [a for a in A["income_tax_payable"] if a in c.all_acc] or [A["income_tax_payable"][0]]
        c.add("B-8", "확인 필요", ", ".join([A["income_tax_expense"][0]] + payable),
              f"법인세비용차감전이익 {pretax:,.0f}원인데 법인세비용 0원 (이월결손금·세액감면으로 낼 세금이 없는지 확인)", pretax)


def b9_vat(c):
    A, j = c.A, c.j
    out_acc = [a for a in A["vat_output"] if a in c.all_acc]
    in_acc = [a for a in A["vat_input"] if a in c.all_acc]
    if not (out_acc or in_acc):
        return
    if c.has_bal:
        out_bal, in_bal = c.bal(out_acc), c.bal(in_acc)
    else:
        out_bal = c.net_credit(out_acc)
        in_bal = -c.net_credit(in_acc)
    h2 = j["date"].dt.month >= c.t("second_half_start_month")
    out_h2 = j[h2 & j["account"].isin(out_acc)]["credit"].sum()
    in_h2 = j[h2 & j["account"].isin(in_acc)]["debit"].sum()
    where = ", ".join(out_acc + in_acc)
    ratio, floor = c.t("vat_excess_ratio"), c.t("vat_excess_min")
    tol_o, tol_i = max(floor, out_h2 * ratio), max(floor, in_h2 * ratio)
    parts = []
    if out_bal > out_h2 + tol_o:
        parts.append(f"부가세예수금 기말 {out_bal:,.0f}원 > 하반기 발생 {out_h2:,.0f}원")
    if in_bal > in_h2 + tol_i:
        parts.append(f"부가세대급금 기말 {in_bal:,.0f}원 > 하반기 발생 {in_h2:,.0f}원")
    if parts:
        c.add("B-9", "누락 의심", where, ", ".join(parts) + " (상반기 이전 신고·납부분이 정리되지 않음)", max(out_bal, in_bal))
    elif out_bal > c.tol and in_bal > c.tol:
        c.add("B-9", "정리 필요", where,
              f"기말 부가세예수금 {out_bal:,.0f}원과 부가세대급금 {in_bal:,.0f}원이 상계되지 않고 남아 있음", abs(out_bal - in_bal))


def b10_fx(c):
    A = c.A
    fx = sorted(a for a in c.all_acc if A["fx_keyword"] in a and a not in A["fx_gain_loss"])
    if not fx:
        return
    bal = {a: (c.closing.get(a, 0) if c.has_bal else c.debit.get(a, 0) - c.credit.get(a, 0)) for a in fx}
    live = [a for a in fx if abs(bal[a]) > c.tol]
    pl = sum(c.debit.get(a, 0) + c.credit.get(a, 0) for a in A["fx_gain_loss"])
    if live and pl == 0:
        c.add("B-10", "확인 필요", ", ".join(live + A["fx_gain_loss"]),
              "외화 계정(" + ", ".join(f"{a} {bal[a]:,.0f}원" for a in live) + ") 잔액이 있는데 외화환산이익·손실 기록 없음")


# ── A 기록 오류 ──────────────────────────────────────────────
def a1_duplicate(c):
    """같은 계정·거래처·금액이 며칠 안에 두 번. 정기 거래(서로 다른 달의 'N월분', 10개월 이상 반복)는 예외."""
    j = c.j
    days, min_months = c.t("duplicate_days"), c.t("recurring_min_months")
    tag = re.compile(c.K["month_memo_pattern"])
    pairs, regular = {}, {}
    for (acc, p), g in j[j["debit"] > 0].groupby(["account", "partner"], sort=True):
        for amt, g2 in g.groupby("debit", sort=True):
            if len(g2) < 2:
                continue
            g2 = g2.sort_values(["date", "voucher"], kind="mergesort")
            ds, vs, ms = g2["date"].tolist(), g2["voucher"].tolist(), g2["memo"].tolist()
            n_months = g2["date"].dt.to_period("M").nunique()
            for i in range(1, len(ds)):
                if (ds[i] - ds[i - 1]).days > days or (vs[i] and vs[i] == vs[i - 1]):
                    continue
                key = (vs[i - 1], vs[i]) if vs[i] else (f"{ds[i - 1]:%Y-%m-%d}", f"{ds[i]:%Y-%m-%d}", p)
                t1, t2 = tag.search(ms[i - 1]), tag.search(ms[i])
                reason = None
                if t1 and t2 and t1.group(1) != t2.group(1):
                    reason = f"적요가 '{t1.group(1)}월분'·'{t2.group(1)}월분'으로 서로 다른 달의 거래"
                elif n_months >= min_months and ds[i].to_period("M") != ds[i - 1].to_period("M"):
                    reason = f"같은 금액이 {n_months}개월에 걸쳐 매달 반복되는 정기 거래이고 두 전표가 서로 다른 달"
                if reason:
                    if key not in regular or amt > regular[key][2]:
                        regular[key] = (acc, p, amt, reason)
                else:
                    pairs.setdefault(key, {"lines": [], "dates": (ds[i - 1], ds[i]), "partner": p})
                    pairs[key]["lines"].append((acc, amt))
    for key in sorted(regular):
        if key in pairs:
            continue
        acc, p, amt, reason = regular[key]
        where = f"전표 {key[0]}, {key[1]}" if len(key) == 2 else f"{key[0]}·{key[1]} {p}"
        c.exceptions.append({"기준": "A-1", "내용": f"{where} — {acc} / {p or '거래처 없음'} / {amt:,.0f}원",
                             "정상으로 본 이유": reason + " (판단기준표 A-1 예외)"})
    for key in sorted(pairs):
        v = pairs[key]
        lines = sorted(v["lines"], key=lambda x: (-x[1], x[0]))
        d1, d2 = v["dates"]
        where = f"전표 {key[0]}, {key[1]}" if len(key) == 2 else f"{key[0]}·{key[1]} 전표"
        detail = " + ".join(f"{a} {m:,.0f}원" for a, m in lines)
        c.add("A-1", "중복 의심", where, f"{detail} / {v['partner'] or '거래처 없음'} / {d1:%m-%d}·{d2:%m-%d}", lines[0][1])


def a2_classification(c):
    A, j = c.A, c.j
    limit = c.t("repair_amount")
    for _, r in j[j["account"].isin(A["repair_expense"]) & (j["debit"] >= limit)].iterrows():
        c.add("A-2", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d})",
              f"수선비 {r['debit']:,.0f}원 ({limit / 10000:,.0f}만원 이상: 자본적 지출 여부 확인)", r["debit"])
    for _, r in j[j["account"].isin(A["welfare_like"]) & (j["debit"] > 0)].iterrows():
        hit = [w for w in c.K["entertainment"] if w in r["memo"] or w in r["partner"]]
        if hit:
            c.add("A-2", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
                  f"{r['debit']:,.0f}원, 적요·거래처에 '{', '.join(hit)}' (기업업무추진비 여부 확인)", r["debit"])


def a3_abnormal_balance(c):
    A = c.A
    if not c.has_bal:
        return
    for acc in sorted(c.closing):
        v, nat = c.closing[acc], c.nature.get(acc, "")
        if nat in (A["nature_asset"], A["nature_liability"]) and v < -c.tol and not c.is_contra(acc):
            c.add("A-3", "오류 의심", acc, f"{nat} 계정인데 기말 잔액이 반대 방향 ({v:,.0f}원)", v)


RULES = [b1_depreciation, b2_accrued, b3_prepaid, b4_allowance, b5_retirement, b6_suspense, b7_cogs,
         b8_income_tax, b9_vat, b10_fx, a1_duplicate, a2_classification, a3_abnormal_balance]

OUT_OF_SCOPE = [
    {"기준": "범위 밖(참고)", "이유": "연차수당·성과상여금 미계상은 판단 기준에 없어 점검하지 않음(발생주의 추가 항목 — 담당자가 직접 확인)"},
]
