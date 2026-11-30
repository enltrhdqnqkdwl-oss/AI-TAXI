"""결산 수정분개 계산(스킬 v4.5): 지적마다 금액을 끝까지 계산하고, 반영한 장부로 다시 점검한다.

왜 만들었나(2026-11-30): 스킬은 숫자를 지어내지 않으려고 '금액은 상각 계산 후 확정'처럼 비워 두었다. 그래서 감가상각비처럼
계산이 필요한 지적은 사용자가 따로 계산해야 했다. 계산은 이 스크립트가 하고(Claude는 숫자를 만들지 않음),
사용자가 준 정보(내용연수·상각방법·취득일·설정률 등)가 있으면 그것으로, 없으면 기본값으로 계산해 가정을 함께 적는다.

계산하는 것
- B-1 감가상각비: 자산별 정액법·정률법, 잔존가치, 기초 감가상각누계액(자산별 계정 > 입력 > 취득일로 계산 > 통합 누계액 안분),
  올해 취득분 월할, 자산으로 옮긴 자본적 지출(A-2)도 포함. 다 상각할 때까지의 이후 연도 상각 일정도 만든다
- B-2 미지급비용, B-3 선급비용(남은 개월), B-4 대손충당금(설정률·개별 채권), B-5 퇴직급여(추계액·근속연수·DC 부담금),
  B-6 가지급금·가수금(실제 성격을 입력하면), B-7 매출원가(실사 재고를 입력하면), B-9 부가세 상계, A-2 자본적 지출(자산을 입력하면)
- B-8 법인세비용: 위 수정분개를 모두 반영한 뒤의 법인세비용차감전이익으로 다시 계산(연결 계산)
- --adjusted-ledger: 원래 전표 + 수정분개를 담은 '수정 후 장부'(표준 형식)를 만들고, 같은 형식의 수정 전 장부와 함께 다시 점검해
  해결된 지적·남은 지적·새로 생긴 지적을 결과에 적는다

사용:
  python calc_adjust.py 장부.xlsx 점검후보.json 점검후보_계산.json [--format ...] [--config ...] [--company-info ...]
                        [--input 조정입력.json] [--adjusted-ledger 수정후장부.xlsx]
조정입력.json 예(모두 선택):
  {"감가상각": {"방법": "정액법", "자산": {"차량운반구": {"내용연수": 5, "방법": "정률법", "잔존가치": 0,
                                                       "기초 감가상각누계액": 12000000, "취득일": "2023-03-15"}}},
   "자본적 지출": {"F-07": "건물"}, "대손 설정률": 1, "퇴직금 추계액": 30000000, "평균 근속연수": 3, "DC 부담금": null,
   "선급": {"F-05": {"남은 개월": 8, "전체 개월": 12}}, "가지급금 성격": {"F-09": "단기대여금"}, "실사 재고": {"상품": 12000000},
   "법인세 과세표준": null, "반영 안 함": ["F-03"]}
"""
import argparse
import json
import math
import re
import sys
from collections import defaultdict
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import check_ledger as CL  # noqa: E402

LIFE = [("건물", 40), ("구축물", 20), ("기계", 8), ("차량", 5), ("비품", 5), ("공구", 5), ("기구", 5), ("시설", 5)]
CREDIT_WORDS = ["누계액", "충당", "부채", "미지급", "예수", "선수", "가수", "차입", "자본", "매출", "수익", "이익"]


def won(x):
    return f"{x:,.0f}"


def life_of(a):
    return next((y for k, y in LIFE if k in a), 5)


def rate_of(n):
    """정률법 상각률: 잔존가액 5%를 남기는 율 1 − 0.05^(1/n)(법인세법 시행규칙 별표 4의 율과 같은 값, 셋째 자리 반올림)"""
    return round(1 - 0.05 ** (1 / n), 3)


def corp_tax(base, year):
    """법인세 산출세액(일반 법인 누진세율) + 법인지방소득세 10%. 공제·감면·중간예납 미반영"""
    r = [(2e8, .10), (2e10, .20), (3e11, .22), (math.inf, .25)] if year >= 2026 else [(2e8, .09), (2e10, .19), (3e11, .21), (math.inf, .24)]
    tax, lo = 0.0, 0.0
    for hi, rt in r:
        if base <= lo:
            break
        tax += (min(base, hi) - lo) * rt
        lo = hi
    return round(tax * 1.1)


def months_left(cm, m):
    return max(0, cm - m + 1)


def main():
    ap = argparse.ArgumentParser(description="결산 수정분개 계산과 반영 후 다시 점검")
    ap.add_argument("ledger")
    ap.add_argument("candidates")
    ap.add_argument("out")
    ap.add_argument("--format", default=None)
    ap.add_argument("--config", default=None)
    ap.add_argument("--company-info", default=None)
    ap.add_argument("--input", default=None, help="사용자가 준 계산 정보(JSON)")
    ap.add_argument("--adjusted-ledger", default=None, help="수정 후 장부를 저장할 경로(.xlsx) — 주면 다시 점검까지 함")
    a = ap.parse_args()

    fmt = a.format or CL.detect_format(a.ledger)
    cfg = CL.merged_config(a.config or str(HERE.parent / "config.json"), fmt)
    res0 = json.loads(Path(a.candidates).read_text(encoding="utf-8"))
    info = CL.load_company_info(a.company_info, a.ledger) if a.company_info else {}
    info = dict(info or {}, **{"결산 단계": res0.get("결산 단계", "")}) if res0.get("결산 단계") == "결산 전" else (info or {})
    CL.run(a.ledger, cfg, info or None)
    j, st = CL.LAST_JOURNAL, CL.LAST_STATE
    closing, opening, nature, has_bal, cdate = st["closing"], st["opening"], st["nature"], st["has_bal"], st["cdate"]
    A = cfg["accounts"]
    y, cm = cdate.year, cdate.month
    jy = j[j["date"].dt.year == y]
    U = json.loads(Path(a.input).read_text(encoding="utf-8")) if a.input else {}
    skip = set(U.get("반영 안 함", []))
    cands = res0["후보"]
    accts = sorted(set(j["account"]) | set(nature))

    def bal(acc):
        return float(closing.get(acc, 0) or 0)

    def pick(names, fb):
        return next((n for n in names if n in accts), fb)

    def nat_of(acc):
        if nature.get(acc):
            return nature[acc]
        if re.search(r"^(미지급|미수|선급|선수|예수|가지급|가수|부가세)|누계액|충당", acc):   # '미지급비용'·'선급비용'은 비용이 아님
            return "부채" if re.search(r"^(미지급|선수|예수|가수)|충당부채|부가세예수", acc) else "자산"
        if re.search(r"원가|비$|비용|손실|급여|상각비|임금", acc):
            return "비용"
        if re.search(r"매출|수익|이익$|수입", acc) and not re.search(r"잉여금|준비금", acc):
            return "수익"
        return "부채" if any(w in acc for w in CREDIT_WORDS) else "자산"

    calc, need = {}, []   # 번호 → {분개, 근거, 가정, 일정}

    def put(f, lines, why, assume="", extra=None):
        lines = [(s, ac, round(v)) for s, ac, v in lines if ac and round(v) > 0]
        if not lines:
            return
        d = sum(v for s, _, v in lines if s == "차")
        c = sum(v for s, _, v in lines if s == "대")
        if d != c:   # 반올림 차이는 마지막 대변 줄에서 맞춤
            i = max(i for i, l in enumerate(lines) if l[0] == "대")
            lines[i] = (lines[i][0], lines[i][1], lines[i][2] + d - c)
        calc[f["번호"]] = dict({"분개": [{"차대": s, "계정": ac, "금액": v} for s, ac, v in lines], "계산 근거": why, "가정": assume}, **(extra or {}))

    # ── A-2 자본적 지출: 자산을 알려 주면 자산으로 옮기고 감가상각에도 넣음 ──
    capex = []   # (자산, 금액, 날짜)
    for f in cands:
        if f["기준"] != "A-2" or f["번호"] in skip:
            continue
        asset = (U.get("자본적 지출") or {}).get(f["번호"])
        m = re.match(r"전표 \S+ \((\d{4}-\d{2}-\d{2}), ([^)]+)\)", f["위치"])
        if asset and m and f.get("금액"):
            capex.append((asset, float(f["금액"]), pd.Timestamp(m.group(1))))
            put(f, [("차", asset, f["금액"]), ("대", m.group(2), f["금액"])], f"{m.group(2)} {won(f['금액'])}원을 {asset}(자산)으로 옮김", "사용자가 자산을 알려 줌")
        elif "자본적 지출" in f.get("근거 데이터", ""):
            need.append({"번호": f["번호"], "기준": "A-2", "필요한 것": "이 공사가 어느 자산(건물·시설장치 등)에 대한 것인지 — 조정입력 '자본적 지출'"})

    # ── B-1 감가상각비 ──
    b1 = [f for f in cands if f["기준"] == "B-1" and f["번호"] not in skip]
    if b1 and has_bal:
        D = U.get("감가상각") or {}
        tang = [x for x in accts if any(t in x for t in A["tangible_assets"]) and "누계액" not in x and x not in A["tangible_excluded"]
                and nat_of(x) == "자산" and (bal(x) > 0 or any(c[0] == x for c in capex))]
        generic = "감가상각누계액" in accts
        rows, open_total = [], 0.0
        for x in tang:
            acq = jy[(jy["account"] == x) & (jy["debit"] > 0)]
            acq_list = [(float(v), d) for v, d in zip(acq["debit"], acq["date"])] + [(v, d) for t, v, d in capex if t == x]
            cost = bal(x) + sum(v for t, v, _ in capex if t == x)
            open_cost = max(0.0, bal(x) - float(acq["debit"].sum()))
            rows.append({"자산": x, "acq": acq_list, "cost": cost, "open": open_cost})
            open_total += open_cost
        gen_prior = abs(float(opening.get("감가상각누계액", 0) or 0)) if generic else 0.0
        out_rows, by_acc, total = [], defaultdict(float), 0.0
        for r in rows:
            x = r["자산"]
            p = (D.get("자산") or {}).get(x, {})
            n = float(p.get("내용연수") or life_of(x))
            how = p.get("방법") or D.get("방법") or "정액법"
            resid = float(p.get("잔존가치") or 0)
            own = next((k for k in accts if "누계액" in k and x in k), None)
            acc_name = own or ("감가상각누계액" if generic else f"감가상각누계액({x})")
            src = ""
            if p.get("기초 감가상각누계액") is not None:
                prior, src = float(p["기초 감가상각누계액"]), "입력"
            elif own:
                prior, src = abs(float(opening.get(own, 0) or 0)), f"{own} 기초 잔액"
            elif p.get("취득일") and r["open"] > 0:   # 취득일로 기초까지 상각한 금액을 계산
                d0 = pd.Timestamp(p["취득일"])
                mths = max(0, (y - d0.year) * 12 - d0.month + 1)
                if how == "정률법":
                    bv = r["open"]
                    for _ in range(mths // 12):
                        bv -= bv * rate_of(n)
                    bv -= bv * rate_of(n) * (mths % 12) / 12
                    prior = r["open"] - bv
                else:
                    prior = min(r["open"] - resid, (r["open"] - resid) / n * mths / 12)
                src = f"취득일 {p['취득일']}로 계산"
            elif generic and open_total > 0:
                prior, src = gen_prior * r["open"] / open_total, "통합 감가상각누계액을 기초 취득원가 비율로 나눔(추정)"
            else:
                prior, src = 0.0, "누계액 정보 없음 — 0으로 봄(추정)"
            prior = max(0.0, prior)
            room = max(0.0, r["cost"] - resid - prior)
            if how == "정률법":
                rt = rate_of(n)
                dep = (r["open"] - prior) * rt + sum(v * rt * months_left(cm, d.month) / 12 for v, d in r["acq"] if d.year == y)
                formula = f"정률법 상각률 {rt}"
            else:
                dep = (r["open"] - resid) / n + sum(v / n * months_left(cm, d.month) / 12 for v, d in r["acq"] if d.year == y)
                formula = f"정액법 {n:g}년"
            dep = round(max(0.0, min(dep, room)))
            # 이후 상각 일정(다 상각할 때까지, 최대 60년)
            plan, bv, yy = [], r["cost"] - prior - dep, y
            annual_sl = (r["cost"] - resid) / n
            while bv - resid > 0.5 and len(plan) < 60:
                yy += 1
                v = bv * rate_of(n) if how == "정률법" else annual_sl
                if how == "정률법" and (bv - v) <= max(resid, r["cost"] * 0.05):
                    v = bv - resid   # 정률법 마지막 해: 남은 장부가액(잔존가치 빼고)을 상각
                v = round(min(v, bv - resid))
                bv -= v
                plan.append({"연도": yy, "상각액": v, "기말 장부가액": round(bv)})
            out_rows.append({"자산": x, "취득원가": round(r["cost"]), "올해 취득": round(sum(v for v, d in r["acq"] if d.year == y)),
                             "기초 감가상각누계액": round(prior), "누계액 근거": src, "방법": how, "내용연수": n, "잔존가치": resid,
                             "올해 상각액": dep, "누계액 계정": acc_name, "식": formula, "이후 상각 일정": plan})
            if dep > 0:
                by_acc[acc_name] += dep
                total += dep
        first = b1[0]
        if total > 0:
            put(first, [("차", pick(A["depreciation_expense"], "감가상각비"), total)] + [("대", k, v) for k, v in by_acc.items()],
                "자산별 감가상각: " + "; ".join(f"{r['자산']} {r['식']} → {won(r['올해 상각액'])}원" for r in out_rows),
                "내용연수·방법을 주지 않은 자산은 기본값(건물 40, 구축물 20, 기계 8, 차량·비품 5년, 정액법, 잔존가치 0). 올해 취득분은 취득월부터 월할",
                {"자산별 감가상각": out_rows})
        else:
            need.append({"번호": first["번호"], "기준": "B-1", "필요한 것": "상각할 유형자산 잔액이 없거나 이미 다 상각됨 — 고정자산 대장 확인"})
        for f in b1[1:]:
            calc[f["번호"]] = {"분개": [], "계산 근거": f"{first['번호']}의 감가상각 계산에 합쳐 반영", "가정": ""}

    for f in cands:
        no, c, w, ev, amt = f["번호"], f["기준"], f["위치"], f.get("근거 데이터", ""), f.get("금액")
        if no in skip or no in calc or c in ("B-1", "B-8", "A-2"):
            continue
        if c == "B-2" and amt:
            acc = re.sub(r"\s*\(.*\)$", "", w.split(",")[0]).strip()
            put(f, [("차", acc, amt), ("대", pick(A["accrued_expenses"], "미지급비용"), amt)], f"{acc} 결산월 몫 {won(amt)}원(점검 결과 금액)")
        elif c == "B-3" and amt:
            m = re.search(r"\((\d{4})-(\d{2})-\d{2}, ([^)]+)\)", w)
            p = (U.get("선급") or {}).get(no, {})
            mo = int(m.group(2)) if m else cm
            tot_m = float(p.get("전체 개월") or 12)
            left = float(p["남은 개월"]) if p.get("남은 개월") is not None else max(0, tot_m - months_left(cm, mo))
            v = amt * left / tot_m
            put(f, [("차", pick(A["prepaid_expenses"], "선급비용"), v), ("대", m.group(3) if m else "", v)],
                f"지급액 {won(amt)}원 × 결산일 뒤 {left:g}개월 ÷ {tot_m:g}개월", "" if p else "지급한 달부터 12개월 계약으로 봄(추정) — 계약서로 확인")
        elif c == "B-4":
            allow_acc = pick([x for x in accts if A["allowance_keyword"] in x], "대손충당금")
            bd = pick(A["bad_debt_expense"], "대손상각비")
            allow = sum(abs(bal(x)) for x in accts if A["allowance_keyword"] in x)
            if w.startswith("거래처 ") and amt:
                v = (U.get("대손 예상액") or {}).get(no)
                if v is None:   # 거래처 하나를 전액 대손으로 보는 건 추정이 너무 커서 사용자에게 받음
                    need.append({"번호": no, "기준": c, "필요한 것": f"{w[4:]} 채권 {won(amt)}원 중 못 받을 것으로 보는 금액 — 조정입력 '대손 예상액'"})
                    continue
                put(f, [("차", bd, float(v)), ("대", allow_acc, float(v))], f"{w[4:]} 장기 미회수 채권 {won(amt)}원 중 못 받을 금액 {won(float(v))}원", "사용자가 알려 줌")
            elif "<" in ev and amt:
                put(f, [("차", bd, amt - allow), ("대", allow_acc, amt - allow)], f"장기 미회수 채권 {won(amt)}원 − 지금 충당금 {won(allow)}원")
            else:
                rate = float(U.get("대손 설정률") or 1)
                recv = sum(bal(x) for x in A["receivables"] if x in accts)
                v = recv * rate / 100 - allow
                put(f, [("차", bd, v), ("대", allow_acc, v)], f"매출채권 {won(recv)}원 × {rate:g}% − 지금 충당금 {won(allow)}원",
                    "" if U.get("대손 설정률") else "설정률 1%로 봄(추정) — 과거 대손 경험률·채권 연령분석으로 정하세요")
        elif c == "B-5" and amt:
            ret = pick(A["retirement_expense"], "퇴직급여")
            if "DC" in ev:
                v = float(U.get("DC 부담금") or amt / 12)
                put(f, [("차", ret, v), ("대", pick(A["accrued_expenses"], "미지급비용"), v)], f"DC 부담금 {won(v)}원",
                    "" if U.get("DC 부담금") else "연간 급여의 1/12로 봄(추정)")
            else:
                rl = sum(abs(bal(x)) for x in A["retirement_liability"] if x in accts)
                if U.get("퇴직금 추계액"):
                    est, why = float(U["퇴직금 추계액"]), f"퇴직금 추계액 {won(float(U['퇴직금 추계액']))}원"
                else:
                    yrs = float(U.get("평균 근속연수") or 1)
                    est, why = amt / 12 * yrs, f"월평균 급여 {won(amt / 12)}원 × 평균 근속 {yrs:g}년"
                put(f, [("차", ret, est - rl), ("대", pick(A["retirement_liability"], "퇴직급여충당부채"), est - rl)], f"{why} − 지금 충당부채 {won(rl)}원",
                    "" if U.get("퇴직금 추계액") else "근속연수로 어림(추정) — 직원별 퇴직금 추계표로 확정")
        elif c == "B-6" and amt:
            kind = (U.get("가지급금 성격") or {}).get(no)
            acc = w.strip()
            if kind:
                pay = acc in A["suspense_payment"]
                put(f, [("차", kind, abs(amt)), ("대", acc, abs(amt))] if pay else [("차", acc, abs(amt)), ("대", kind, abs(amt))], f"{acc} {won(abs(amt))}원을 {kind}(으)로 정리")
            else:
                need.append({"번호": no, "기준": c, "필요한 것": f"{acc}이 실제로 무엇인지(단기대여금·선급금·단기차입금 등) — 조정입력 '가지급금 성격'"})
        elif c == "B-7":
            inv = U.get("실사 재고") or {}
            cg = pick(A["cogs"], "상품매출원가")
            if inv:
                ls = [("대", k, bal(k) - float(v)) for k, v in inv.items() if bal(k) - float(v) > 0]
                put(f, [("차", cg, sum(v for _, _, v in ls))] + ls, "장부 기말 − 실사 재고: " + ", ".join(f"{k} {won(bal(k))} − {won(float(v))}" for k, v in inv.items()))
            else:
                need.append({"번호": no, "기준": c, "필요한 것": "재고 계정별 기말 실사 금액 — 조정입력 '실사 재고'"})
        elif c == "B-9":
            o = sum(bal(x) for x in A["vat_output"] if x in accts)
            i = sum(bal(x) for x in A["vat_input"] if x in accts)
            if o > 0 or i > 0:
                ls = [("차", pick(A["vat_output"], "부가세예수금"), o), ("대", pick(A["vat_input"], "부가세대급금"), i)]
                ls.append(("대", "미지급세금", o - i) if o > i else ("차", "미수금", i - o))
                put(f, ls, f"부가세예수금 {won(o)}원과 부가세대급금 {won(i)}원 상계, 차액은 납부(환급)할 세금", "")

    # ── B-8 법인세비용: 다른 수정분개를 반영한 뒤의 이익으로 다시 계산 ──
    def pl_effect(lines):
        eff = 0.0
        for l in lines:
            if l["계정"] in A["income_tax_expense"]:
                continue
            n = nat_of(l["계정"])
            if n == "수익":
                eff += l["금액"] if l["차대"] == "대" else -l["금액"]
            elif n == "비용":
                eff += -l["금액"] if l["차대"] == "차" else l["금액"]
        return eff

    pretax0 = None
    if has_bal:
        mv = jy.groupby("account")[["debit", "credit"]].sum()
        rev = sum(mv.loc[x, "credit"] - mv.loc[x, "debit"] for x, n in nature.items() if n == "수익" and x in mv.index)
        exp = sum(mv.loc[x, "debit"] - mv.loc[x, "credit"] for x, n in nature.items() if n == "비용" and x in mv.index and x not in A["income_tax_expense"])
        pretax0 = float(rev - exp)
    effects = {no: pl_effect(v["분개"]) for no, v in calc.items()}
    pretax1 = None if pretax0 is None else pretax0 + sum(effects.values())
    new_tax = 0.0
    for f in cands:
        if f["기준"] != "B-8" or f["번호"] in skip:
            continue
        base = float(U["법인세 과세표준"]) if U.get("법인세 과세표준") is not None else max(0.0, pretax1 or float(f.get("금액") or 0))
        tax = corp_tax(base, y)
        chain = "; ".join(f"{no} {'+' if e >= 0 else '−'}{won(abs(e))}" for no, e in effects.items() if abs(e) >= 1)
        put(f, [("차", pick(A["income_tax_expense"], "법인세비용"), tax), ("대", pick(A["income_tax_payable"], "미지급법인세"), tax)],
            f"과세표준 {won(base)}원 → 법인세 + 지방소득세(10%) {won(tax)}원" +
            ("" if U.get("법인세 과세표준") is not None else f" (수정 전 법인세비용차감전이익 {won(pretax0 or 0)}원" + (f", 수정분개 반영 {chain}" if chain else "") + ")"),
            "세무조정·이월결손금·세액공제·감면·중간예납은 반영 안 함 — 세무조정계산서로 확정" if U.get("법인세 과세표준") is None else "사용자가 과세표준을 알려 줌",
            {"연결 계산": [{"번호": no, "이익 영향": round(e)} for no, e in effects.items() if abs(e) >= 1]})
        if f["번호"] in calc:
            new_tax = tax

    # ── 결과: 후보마다 '계산 결과'를 붙인 새 점검후보 파일 ──
    res = dict(res0)
    res["후보"] = []
    for f in cands:
        g = dict(f)
        x = calc.get(f["번호"])
        if x:
            g["계산 결과"] = x
        res["후보"].append(g)
    res["결산 계산"] = {
        "수정분개 수": sum(1 for v in calc.values() if v["분개"]),
        "입력이 필요한 지적": need,
        "수정 전 법인세비용차감전이익": None if pretax0 is None else round(pretax0),
        "수정 후 법인세비용차감전이익": None if pretax1 is None else round(pretax1),
        "수정 후 당기순이익": None if pretax1 is None else round(pretax1 - new_tax - sum(float(jy.loc[jy["account"] == x, "debit"].sum() - jy.loc[jy["account"] == x, "credit"].sum())
                                                                                 for x in A["income_tax_expense"])),
    }

    # ── 수정 후 장부 만들고 다시 점검 ──
    if a.adjusted_ledger:
        adj = []
        for no, v in calc.items():
            for l in v["분개"]:
                adj.append({"일자": cdate, "전표번호": f"수정-{no}", "계정과목": l["계정"], "차변": l["금액"] if l["차대"] == "차" else 0,
                            "대변": l["금액"] if l["차대"] == "대" else 0, "거래처": "", "적요": f"결산 점검 수정분개 {no}"})
        base_j = pd.DataFrame({"일자": j["date"], "전표번호": j["voucher"], "계정과목": j["account"], "차변": j["debit"], "대변": j["credit"],
                               "거래처": j["partner"], "적요": j["memo"]})
        names = sorted(set(nature) | set(j["account"]) | {x["계정과목"] for x in adj})
        bal_df = pd.DataFrame({"계정과목": names, "계정 성격": [nature.get(n) or nat_of(n) for n in names],
                               "기초 잔액": [float(opening.get(n, 0) or 0) for n in names], "기말 잔액": [None] * len(names)})
        comp = pd.DataFrame([["결산일", f"{cdate:%Y-%m-%d}"]] + ([["결산 단계", res0["결산 단계"]]] if res0.get("결산 단계") == "결산 전" else []))
        before = Path(a.adjusted_ledger).with_name(Path(a.adjusted_ledger).stem + "_수정전비교용.xlsx")
        for path, jj in ((before, base_j), (Path(a.adjusted_ledger), pd.concat([base_j, pd.DataFrame(adj)], ignore_index=True))):
            with pd.ExcelWriter(path) as xw:
                comp.to_excel(xw, sheet_name="회사 정보", header=False, index=False)
                jj.to_excel(xw, sheet_name="전표", index=False)
                bal_df.to_excel(xw, sheet_name="계정별 잔액", index=False)
        std = CL.merged_config(str(HERE.parent / "config.json"), None)
        r_b = CL.run(str(before), std, info or None)
        r_a = CL.run(str(Path(a.adjusted_ledger)), std, info or None)
        kb = {(x["기준"], x["위치"]): x for x in r_b["후보"]}
        ka = {(x["기준"], x["위치"]): x for x in r_a["후보"]}
        res["결산 계산"]["다시 점검"] = {
            "수정 후 장부": str(a.adjusted_ledger),
            "해결된 지적": [f"{k[0]} {k[1]}" for k in kb if k not in ka],
            "남은 지적 수": sum(1 for k in kb if k in ka),
            "새로 생긴 지적": [f"{k[0]} {k[1]} — {ka[k]['근거 데이터'][:80]}" for k in ka if k not in kb],
            "설명": "원래 전표와 수정분개를 같은 표준 형식 장부로 만들어 수정 전·후를 다시 점검해 비교함(증빙 대조 제외)",
        }
        before.unlink(missing_ok=True)

    Path(a.out).write_text(json.dumps(res, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    k = res["결산 계산"]
    print(f"저장: {a.out} — 수정분개 {k['수정분개 수']}건 계산, 입력이 더 필요한 지적 {len(k['입력이 필요한 지적'])}건")
    if pretax0 is not None:
        print(f"법인세비용차감전이익 {won(pretax0)}원 → 수정 후 {won(k['수정 후 법인세비용차감전이익'])}원, 수정 후 당기순이익 {won(k['수정 후 당기순이익'])}원")
    if "다시 점검" in k:
        d = k["다시 점검"]
        print(f"다시 점검: 해결 {len(d['해결된 지적'])}건, 남음 {d['남은 지적 수']}건, 새로 생김 {len(d['새로 생긴 지적'])}건 — {d['수정 후 장부']}")


if __name__ == "__main__":
    main()
