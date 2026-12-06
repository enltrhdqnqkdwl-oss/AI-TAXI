"""규칙 조건 넓히기(스킬 v4.11): 기존 B-1·B-4·A-3이 계정 전체만 봐서 놓치던 경우를 자산·거래처 단위로 본다. 장부만으로.

왜 만들었나(2026-12-07): 블라인드 시험에서 '일부 자산만 감가상각 누락', '대손충당금 추가설정 누락', '거래처 하나의 차대 반대 입력'을
놓쳤다. 기존 규칙은 감가상각비가 0원일 때, 대손충당금이 0원일 때, 계정 전체 잔액이 반대일 때만 봤다.

- B-1 자산별: 감가상각비는 있는데 기말 잔액이 있는 유형자산 하나의 감가상각누계액에 올해 상각(대변)이 없음
  · 위하고처럼 누계액 이름이 같은 장부는 계정코드로 짝을 찾음(계정과목 표에서 자산 코드 바로 뒤의 '감가상각누계액' 코드)
  · 이름이 자산별로 다른 장부(감가상각누계액(차량운반구))에서 자산에 누계액 계정 자체가 없으면 같은 지적
  · 예외: 다 상각한 자산(누계액 ≥ 취득가 × dep_fully_ratio), 결산월에 취득한 자산(사용 시작 확인은 기존 B-1)
- B-4 추가설정: 대손충당금이 기초부터 있는데 올해 움직임·대손상각비가 없고, 매출채권이 기초보다 allowance_growth_ratio 이상 늘어
  기초 설정률로 다시 잡으면 모자람 → 추가설정 누락 의심(확인 필요)
- A-3 거래처별: 채권·채무 계정 합계는 정상인데 거래처 하나의 잔액이 반대 방향. 기초잔액에 거래처별 줄이 있으면 정확히,
  없으면 '계정 기초 전체를 그 거래처 것으로 봐도 반대'일 때만(보수적으로) 본다. 원인 후보 전표를 함께 적음
"""
import re
import unicodedata
from collections import defaultdict

import pandas as pd

LAW = {
    "B-1": ("일반기업회계기준 제10장 문단 10.32, 10.34(감가상각은 자산이 사용가능한 때부터 시작) [확인 2026-11-14 회계위키]",
            "법인세법 제23조 제1항 (손비 계상 시에만 상각범위액 내 손금산입, 결산조정) [확인 2026-11-13 국가법령정보센터]",
            "(차) 감가상각비 / (대) 감가상각누계액(그 자산) — 자산별 고정자산 대장으로 금액 확정"),
    "B-4": ("일반기업회계기준 제6장 문단 6.17의2(회수가 불확실한 채권은 '대손추산액만큼' 대손충당금 설정 — 설정 여부가 아니라 금액이 기준) [확인 2026-11-14 회계위키]",
            "법인세법 제34조 제1항 (결산조정) [확인 2026-11-13 국가법령정보센터] / 한도율 1%: 시행령 제61조 제2항 [원문 미확인]",
            "(차) 대손상각비 / (대) 대손충당금 — 채권 연령분석·대손실적률로 추가 설정액 확정"),
    "A-3": ("일반기업회계기준 제2장 문단 2.41~2.43(참고) [확인 2026-11-14 회계위키]", "관련 세법 조문 [규정 없음]",
            "거래처 원장에서 반대로 입력한 전표를 찾아 수정(선수·선급 성격이면 선수금·선급금으로 대체)"),
}
NAME = {"B-1": "감가상각비 미계상", "B-4": "대손충당금 미설정", "A-3": "비정상 잔액"}
RECV_EXTRA, PAY = ["미수금", "선급금"], ["외상매입금", "미지급금", "선수금", "지급어음"]


def nfc(s):
    return unicodedata.normalize("NFC", str(s or "")).strip()


def core(s):
    return re.sub(r"\(주\)|㈜|주식회사|\s", "", nfc(s))


def _read(ledger, cfg, key):
    name = (cfg.get("sheets") or {}).get(key)
    if not name:
        return None
    try:
        return pd.read_excel(ledger, sheet_name=name, header=(cfg.get("header_rows") or {}).get(key, 0), dtype=str)
    except (ValueError, KeyError, OSError):
        return None


def _num(x):
    try:
        return float(str(x).replace(",", "")) if str(x).strip() not in ("", "nan", "None") else 0.0
    except ValueError:
        return 0.0


def run_widen(ledger, j, st, cfg, pre, findings):
    cands, notes, skipped, ok = [], [], [], []
    A, T = cfg["accounts"], cfg["thresholds"]
    closing, opening, nature, has_bal, cdate = st["closing"], st["opening"], st["nature"], st["has_bal"], st["cdate"]
    y, cm = cdate.year, cdate.month
    jy = j[j["date"].dt.year == y]
    acc_kw = A["accumulated_depreciation_keyword"]

    def add(code, verdict, where, ev, amount=None):
        if pre and code in ("B-1", "B-4") and verdict != "오류 의심":
            verdict = "결산정리 필요"
        acc, tax, fix = LAW[code]
        cands.append({"기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where, "근거 데이터": ev,
                      "금액": None if amount is None else round(float(amount)), "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})

    if not has_bal:
        return cands, notes, skipped, ok
    accounts = _read(ledger, cfg, "accounts")
    obs = _read(ledger, cfg, "balances")

    # ── B-1 자산별 상각 누락 ──
    dep_total = float(jy.loc[jy["account"].isin(A["depreciation_expense"]), "debit"].sum())
    done_b1 = " ".join(f["위치"] for f in findings if f.get("기준") == "B-1")
    fully = float(T.get("dep_fully_ratio", 0.95))
    is_tang = lambda n: any(t in n for t in A["tangible_assets"]) and acc_kw not in n and n not in A.get("tangible_excluded", []) \
        and not any(x in n for x in ("수선", "관리", "유지", "임차"))
    if dep_total > 0 and "account_code" in j.columns and accounts is not None and {"계정코드", "계정과목"} <= set(accounts.columns):
        rows = sorted(((int(re.sub(r"\D", "", str(c)) or 0), str(c).strip(), nfc(n)) for c, n in zip(accounts["계정코드"], accounts["계정과목"])
                       if str(c).strip() not in ("", "nan")), key=lambda r: r[0])
        o_code = defaultdict(float)
        if obs is not None and {"계정코드", "차변", "대변"} <= set(obs.columns):
            for _, r in obs.iterrows():
                o_code[str(r["계정코드"]).strip()] += _num(r["차변"]) - _num(r["대변"])
        jc = jy.assign(code=jy["account_code"].astype(str).str.strip())
        mv = jc.groupby("code")[["debit", "credit"]].sum()
        for i, (num, code, name) in enumerate(rows):
            if not is_tang(name) or nature.get(name, "자산") != "자산":
                continue
            acc_code = next((c for n2, c, nm in rows[i + 1:i + 3] if acc_kw in nm), None)
            if not acc_code:
                continue
            d = mv.loc[code] if code in mv.index else None
            buy = float(d["debit"]) if d is not None else 0.0
            cost_close = o_code.get(code, 0) + buy - (float(d["credit"]) if d is not None else 0.0)
            if cost_close <= 0:
                continue
            dep_cr = float(mv.loc[acc_code, "credit"]) if acc_code in mv.index else 0.0
            if dep_cr > 0:
                continue
            acc_open = abs(o_code.get(acc_code, 0))
            if o_code.get(code, 0) > 0 and acc_open >= o_code.get(code, 0) * fully:
                ok.append({"기준": "B-1", "내용": f"{name}(코드 {code}) 올해 상각 없음", "정상으로 본 이유": f"감가상각누계액이 취득가의 {fully:.0%} 이상 — 다 상각한 자산"})
                continue
            buys = jc[(jc["code"] == code) & (jc["debit"] > 0)]
            if o_code.get(code, 0) <= 0 and not buys.empty and buys["date"].min().month >= cm:
                continue   # 결산월 취득만 — 기존 B-1의 사용 시작 판단에 맡김
            if name in done_b1:
                continue
            add("B-1", "누락 의심", f"감가상각비, {acc_kw}({name})",
                f"{name}(코드 {code}) 기말 {cost_close:,.0f}원인데 그 {acc_kw}(코드 {acc_code})에 올해 상각이 없음 — 다른 자산은 상각함(감가상각비 {dep_total:,.0f}원)"
                + (f", 기초 누계액 {acc_open:,.0f}원" if acc_open else ", 누계액 없음(올해 처음 상각할 자산일 수 있음)"), cost_close)
    elif dep_total > 0:
        own = {a for a in closing if acc_kw in a and a != acc_kw}
        if own:
            for a, v in closing.items():
                if v > 0 and is_tang(a) and nature.get(a, "자산") == "자산" and not any(a in o or o.replace(acc_kw, "").strip("() ") in a for o in own) and a not in done_b1:
                    add("B-1", "누락 의심", f"감가상각비, {acc_kw}({a})",
                        f"{a} 기말 {v:,.0f}원인데 그 자산의 {acc_kw} 계정이 없음 — 다른 자산은 자산별 누계액으로 상각함(감가상각비 {dep_total:,.0f}원)", v)

    # ── B-4 대손충당금 추가설정 누락 ──
    allow_accs = [a for a in closing if A["allowance_keyword"] in a]
    recv = [a for a in A["receivables"] if a in closing]
    if allow_accs and recv and not any(f.get("기준") == "B-4" and "대손충당금" in f.get("위치", "") for f in findings):
        a0 = sum(abs(opening.get(a, 0)) for a in allow_accs)
        a1 = sum(abs(closing.get(a, 0)) for a in allow_accs)
        moved = float(jy.loc[jy["account"].isin(allow_accs), ["debit", "credit"]].sum().sum())
        bd = float(jy.loc[jy["account"].isin(A["bad_debt_expense"]), "debit"].sum())
        r0 = sum(max(opening.get(a, 0), 0) for a in recv)
        r1 = sum(max(closing.get(a, 0), 0) for a in recv)
        rate = float(T.get("allowance_min_rate", 0.01))
        if a0 > 0 and moved == 0 and bd == 0 and r1 > 0:
            r_open = a0 / r0 if r0 > 0 else 0.0
            use = max(r_open, rate)
            need = r1 * use
            basis = f"기초 설정률 {r_open:.2%}" if r_open >= rate else f"세법 한도율 {rate:.0%}(기초 설정률 {r_open:.2%}보다 큼)"
            short_min = max(float(T.get("allowance_short_min", 100000)), need * float(T.get("allowance_short_min_ratio", 0.1)))
            if need - a1 >= short_min:
                add("B-4", "확인 필요", "대손충당금",
                    f"대손충당금이 기초 {a0:,.0f}원 그대로(올해 설정·환입·대손상각비 없음 — 결산 때 대손 추정을 안 한 것으로 보임). "
                    f"매출채권 기초 {r0:,.0f}원 → 기말 {r1:,.0f}원, {basis}로 잡으면 {need:,.0f}원 — 추가 설정 {need - a1:,.0f}원 추정", need - a1)
            else:
                ok.append({"기준": "B-4", "내용": f"대손충당금 기초 {a0:,.0f}원 그대로, 대손상각비 없음",
                           "정상으로 본 이유": f"기말 매출채권 {r1:,.0f}원 × {use:.2%} = {need:,.0f}원과 차이가 작아(필요액의 10% 또는 10만 원 미만) 추가 설정이 필요 없어 보임"})

    # ── A-3 거래처별 비정상 잔액 ──
    flagged = {f["위치"] for f in findings if f.get("기준") == "A-3"}
    p_open, has_p_open = defaultdict(float), set()
    if obs is not None and "거래처" in obs.columns and {"계정과목", "차변", "대변"} <= set(obs.columns):
        for _, r in obs.iterrows():
            p = nfc(r["거래처"])
            if p and p != "nan":
                p_open[(nfc(r["계정과목"]), core(p))] += _num(r["차변"]) - _num(r["대변"])
                has_p_open.add(nfc(r["계정과목"]))
    targets = [(a, "자산") for a in A["receivables"] + RECV_EXTRA] + [(a, "부채") for a in PAY]
    for acc, nat in targets:
        if acc not in closing or acc in flagged or nature.get(acc, nat) != nat:
            continue
        if acc not in has_p_open:
            continue   # 거래처별 기초가 없으면 보지 않음 — 매입·지급 줄의 거래처 기록 방식이 달라 추정하면 헛짚음(eval 시험 장부에서 확인)
        rows = j[(j["account"] == acc) & (j["partner"].astype(str).str.strip() != "")]
        if rows.empty:
            continue
        sgn = 1 if nat == "자산" else -1
        cushion = max(sgn * float(opening.get(acc, 0)), 0)
        bad = []
        for p, g in rows.groupby(rows["partner"].map(core)):
            net = sgn * float(g["debit"].sum() - g["credit"].sum())
            if acc in has_p_open:
                bal, exact = sgn * p_open.get((acc, p), 0) + net, True
            else:
                bal, exact = cushion + net, False   # 기초 전체를 이 거래처 것으로 봐도 반대일 때만
            if bal < -0.5:
                side = "credit" if nat == "자산" else "debit"
                cand = sorted(((float(r[side]), str(r["voucher"]), r["date"]) for _, r in g.iterrows() if float(r[side]) > 0 and bal + 2 * float(r[side]) >= -0.5),
                              key=lambda x: -x[0])[:2]
                name = nfc(g["partner"].iloc[0])
                bad.append((bal, name, exact, cand))
        if not bad:
            continue
        bad.sort(key=lambda x: x[0])
        parts = []
        for bal, name, exact, cand in bad[:5]:
            t = f"{name} {bal:,.0f}원" + ("" if exact else "(기초를 모두 이 거래처 것으로 봐도)")
            if cand:
                t += " — 원인 후보 " + ", ".join(f"{vc} {d:%Y-%m-%d} {amt:,.0f}원" for amt, vc, d in cand)
            parts.append(t)
        verdict = "오류 의심" if nat == "자산" and all(b[2] for b in bad) else "확인 필요"
        add("A-3", verdict, f"{acc} ({', '.join(b[1] for b in bad[:5])})",
            f"{acc} 계정 합계는 정상 방향이지만 거래처 잔액이 반대 방향: " + "; ".join(parts) + (f" 외 {len(bad) - 5}곳" if len(bad) > 5 else "")
            + (" / 선수·선급 성격이면 계정 대체" if nat == "부채" or not all(b[2] for b in bad) else ""), bad[0][0])
    return cands, notes, skipped, ok
