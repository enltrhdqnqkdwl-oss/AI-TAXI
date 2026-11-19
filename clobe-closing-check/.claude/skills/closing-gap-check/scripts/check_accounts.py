"""계정별 체크리스트 점검(스킬 v3.9 시범): references/account_checklist.json의 행 가운데 장부에 있는 계정의 행만 쓴다.

- 규칙이 있는 행은 여기서 판정한다(K-1~K-3). 기존 기준과 같은 행(예: ENT-2 → A-2)은 check_ledger.py가 이미 판정한다.
- 규칙이 없거나 필요한 자료가 없는 행은 추정하지 않고 '자료 요청'으로 돌린다(보고서 '자료 요청 목록' 시트).
- 금액 기준은 config.json thresholds(k_*)에서 읽고, 금액 계산은 모두 이 스크립트가 한다.

기준(references/criteria.md 'K 계정 체크리스트' 절)
- K-1 기업업무추진비 매입세액 공제: 기업업무추진비 전표에 부가세대급금(매입세액)이 함께 있으면 '오류 의심'.
- K-2 기업업무추진비 적격증빙: 한 차례 3만원(경조금 20만원)을 넘는데 신용카드·현금영수증·세금계산서·계산서 흔적이 없으면
  '확인 필요'. 경조금이 20만원을 넘고 현금으로 낸 것은 '세무 리스크 경고'.
- K-3 기업업무추진비 한도: 회사 정보가 없어도 정할 수 있는 가장 좁은 한도(하한)와 가장 넓은 한도(상한)를 계산해,
  하한 안이면 정상, 상한을 넘으면 '세무 리스크 경고', 그 사이면 판정을 보류하고 필요한 회사 정보를 자료 요청한다.
"""
import json
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent.parent
CHECKLIST = HERE / "references" / "account_checklist.json"
NAME = {"K-1": "기업업무추진비 매입세액 공제", "K-2": "기업업무추진비 적격증빙 미확인", "K-3": "기업업무추진비 한도 초과"}
NO_ACC = "해당 없음(세무 처리 항목 — 회계상 장부 수정 없음)"
K1_ACC = "[규정 없음 — 일반기업회계기준에 직접 문단 없음. 공제받지 못하는 매입세액은 관련 비용에 포함하는 실무 처리]"
YES = ("예", "y", "yes", "true", "해당", "중소기업", "o")
NO = ("아니오", "아니요", "n", "no", "false", "비해당", "일반", "x")


def load_checklist():
    return json.loads(CHECKLIST.read_text(encoding="utf-8"))


def _flag(v):
    s = str(v or "").strip().lower()
    if not s:
        return None
    if s in YES or "중소" in s and "아니" not in s:
        return True
    if s in NO or "아니" in s:
        return False
    return None


def _num(v):
    try:
        return float(str(v).replace(",", "").replace("원", "").strip())
    except (TypeError, ValueError):
        return None


def rev_limit(rev, tiers):
    """수입금액별 한도: 구간마다 (구간 안 금액 × 비율)을 더한다(법인세법 제25조 제4항 제2호 표와 같은 값)."""
    out, lo = 0.0, 0.0
    for hi, rate in tiers:
        top = rev if hi is None else min(rev, hi)
        if top > lo:
            out += (top - lo) * rate
        if hi is None or rev <= hi:
            break
        lo = hi
    return out


def _vat_book_keys(ledger, cfg):
    """매입매출장이 있으면 (날짜, 전표) 묶음을 돌려준다. 매입매출장에 있는 전표는 세금계산서·카드·현금영수증·계산서가 있는 거래다."""
    vb = cfg.get("vat_book")
    if not vb:
        return None
    try:
        xl = pd.ExcelFile(ledger)
    except (OSError, ValueError):
        return None
    if vb["sheet"] not in xl.sheet_names:
        return None
    v = pd.read_excel(xl, vb["sheet"], header=vb.get("header", 0))
    if vb["date"] not in v.columns or vb["voucher"] not in v.columns:
        return None
    keys = set()
    for d, n in zip(pd.to_datetime(v[vb["date"]], errors="coerce"), v[vb["voucher"]]):
        if pd.isna(d) or pd.isna(n):
            continue
        n = str(n).strip().removesuffix(".0")
        keys.add((d.normalize(), f"{d:%m%d}-{n.zfill(5)}" if cfg.get("voucher_per_day") else n))
    return keys


def _row(rows, code):
    return next((r for r in rows if r["코드"] == code), None)


def run_accounts(ctx, cfg):
    """ctx: check_ledger.py가 넘기는 dict(journal, nature, comp, ledger). 반환: (후보, 참고사항, 점검 못 함, 예외, 자료 요청)"""
    cands, notes, skipped, ok, req = [], [], [], [], []
    cl = load_checklist()
    rows = cl["항목"]
    j, nature, comp = ctx["journal"], ctx.get("nature") or {}, ctx.get("comp") or {}
    A, K, T = cfg["accounts"], cfg["keywords"], cfg["thresholds"]
    present = set(j["account"]) | set(nature)
    active = [r for r in rows if any(a in present for a in r["계정"])]
    if not active:
        return cands, notes, skipped, ok, req

    def law(code):
        r = _row(rows, {"K-1": "ENT-1", "K-2": "ENT-3", "K-3": "ENT-4"}[code])
        return (K1_ACC if code == "K-1" else NO_ACC), r["근거"], r["바른 처리"]

    def add(code, verdict, where, evidence, amount):
        acc, tax, fix = law(code)
        cands.append({"기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where, "근거 데이터": evidence,
                      "금액": None if amount is None else round(float(amount)),
                      "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})

    def request(code, why, amount=None):
        r = _row(rows, code)
        req.append({"코드": code, "계정": ", ".join(a for a in r["계정"] if a in present) or r["계정"][0],
                    "체크 항목": r["체크 항목"], "필요한 자료": r["필요 자료"], "이유": why,
                    "관련 금액": None if amount is None else round(float(amount))})

    ent = [a for a in A["entertainment"] if a in present]
    if ent:
        book = _vat_book_keys(ctx["ledger"], cfg)
        if book is None:
            notes.append("매입매출장이 없어 기업업무추진비 적격증빙(K-2)은 전표의 부가세·카드 흔적으로만 판단함")
        jj = j.copy()
        jj["_key"] = [(d.normalize(), v) if v else (d.normalize(), f"_row{i}") for i, (d, v) in enumerate(zip(jj["date"], jj["voucher"]))]
        keys = sorted(set(jj.loc[jj["account"].isin(ent) & (jj["debit"] > 0), "_key"]), key=lambda k: (k[0], k[1]))
        cond_ok = 0
        for k in keys:
            g = jj[jj["_key"] == k]
            e = g[g["account"].isin(ent)]
            amt = float(e["debit"].sum() - e["credit"].sum())
            vat = float(g.loc[g["account"].isin(A["vat_input"]), "debit"].sum())
            memo = " ".join(sorted(set(g["memo"]) - {""}))
            partner = " ".join(sorted(set(e["partner"]) - {""}))
            where = f"전표 {g['voucher'].iloc[0] or '(번호 없음)'} ({k[0]:%Y-%m-%d}, {', '.join(sorted(set(e['account'])))})"
            if vat > 0:
                add("K-1", "오류 의심", where,
                    f"{', '.join(sorted(set(e['account'])))} {amt:,.0f}원 + {', '.join(A['vat_input'])} {vat:,.0f}원"
                    f" / 거래처 {partner or '없음'} / 적요 '{memo}' — 기업업무추진비 관련 매입세액을 공제받음", vat)
            card = any(w in p for p in g.loc[g["credit"] > 0, "partner"] for w in K["card_words"]) or \
                any(w in memo for w in K["card_words"])
            qualified = vat > 0 or card or (book is not None and k in book)
            condol = any(w in memo for w in K["condolence"])
            limit = T["k_ent_condolence_min"] if condol else T["k_ent_receipt_min"]
            if qualified:
                continue
            if amt <= limit:
                cond_ok += 1 if condol else 0
                continue
            cash = set(g.loc[g["credit"] > 0, "account"]) <= set(A["cash"])
            kind = "경조금" if condol else "기업업무추진비"
            ev = (f"{kind} {amt:,.0f}원(기준 {limit:,.0f}원 초과) / 거래처 {partner or '없음'} / 적요 '{memo}' / "
                  f"대변 {', '.join(sorted(set(g.loc[g['credit'] > 0, 'account'])))} — "
                  + ("매입매출장에 없고 " if book is not None else "") + "카드·부가세 흔적 없음")
            if condol and cash:
                add("K-2", "세무 리스크 경고", where, ev + " (경조금은 20만원까지만 증빙 없이 손금)", amt)
            else:
                add("K-2", "확인 필요", where, ev, amt)
        if cond_ok:
            ok.append({"기준": "K-2", "내용": f"증빙 흔적 없는 경조금 {cond_ok}건",
                       "정상으로 본 이유": f"한 건이 {T['k_ent_condolence_min']:,}원 이하인 경조금은 적격증빙 없이도 손금 "
                                       "(법인세법 시행령 제41조 제1항 제1호 [확인 2026-11-19 세법DB])"})

        # K-3 한도
        total = float(j.loc[j["account"].isin(ent), "debit"].sum() - j.loc[j["account"].isin(ent), "credit"].sum())
        sales = [a for a in present if "매출" in a and (nature.get(a) == "수익" if nature else
                 not any(x in a for x in ("원가", "채권", "외상", "받을", "할인")))]
        rev = float(j.loc[j["account"].isin(sales), "credit"].sum() - j.loc[j["account"].isin(sales), "debit"].sum())
        months = int(_num(comp.get("사업연도 개월 수")) or 12)
        sme = _flag(next((comp[k] for k in ("중소기업 여부", "중소기업", "기업규모") if k in comp), None))
        related = _num(comp.get("특수관계인 매출"))
        tiers = [(None if h is None else float(h), float(r)) for h, r in T["k_ent_rev_tiers"]]
        rl_all = rev_limit(rev, tiers)
        if related is not None and 0 <= related <= rev:
            rl_low = rl_high = rev_limit(rev - related, tiers) + rev_limit(related, tiers) * T["k_ent_related_ratio"]
        else:
            rl_low, rl_high = rl_all * T["k_ent_related_ratio"], rl_all
        base_low = (T["k_ent_base_sme"] if sme else T["k_ent_base_general"]) * months / 12
        base_high = (T["k_ent_base_general"] if sme is False else T["k_ent_base_sme"]) * months / 12
        lower = round((base_low + rl_low) * T["k_ent_reduce_min_ratio"])
        upper = round((base_high + rl_high) * (1 + T["k_ent_extra_ratio_max"]))
        info = (f"기업업무추진비 합계 {total:,.0f}원 / 매출(수입금액) {rev:,.0f}원 / 한도 하한 {lower:,.0f}원 · 상한 {upper:,.0f}원 "
                f"(중소기업 {'예' if sme else '아니오' if sme is False else '모름'}, 특수관계인 매출 "
                f"{'모름' if related is None else f'{related:,.0f}원'}, {months}개월)")
        if total <= lower:
            ok.append({"기준": "K-3", "내용": info,
                       "정상으로 본 이유": "회사 정보가 없어도 가장 좁게 잡은 한도 안이라 한도 초과가 없음"})
        elif total > upper:
            add("K-3", "세무 리스크 경고", ", ".join(ent), info + " — 가장 넓게 잡은 한도도 넘음", total)
        else:
            request("ENT-4", info + " — 한도 하한과 상한 사이라 회사 정보가 있어야 판정", total)
            request("ENT-5", "한도에 가까워 추가한도(문화비·전통시장)를 쓸 수 있는지에 따라 결과가 달라짐", total)
            skipped.append({"기준": "K-3", "이유": "기업업무추진비가 한도 하한과 상한 사이인데 중소기업 여부 등 회사 정보가 없어 한도 초과를 판정하지 못함(자료 요청 목록 참고)"})

    # 규칙이 없는 행: 장부에 그 계정이 있으면 자료 요청(추정하지 않음)
    for r in active:
        if r.get("규칙"):
            continue
        accs = [a for a in r["계정"] if a in present]
        sub = j[j["account"].isin(accs) & (j["debit"] > 0)]
        if sub.empty:
            continue
        who = ", ".join(sorted(set(sub["partner"]) - {""})) or "거래처 기록 없음"
        request(r["코드"], f"장부만으로는 판정할 수 없는 항목 — {len(sub)}건, 받은 곳: {who}", sub["debit"].sum())

    ruled = [f"{r['코드']}→{r['규칙']}" for r in active if r.get("규칙") and r["판정 가능성"] != "증빙"]
    notes.append(f"계정 체크리스트({cl.get('버전', '')}): 장부에 있는 계정의 {len(active)}개 항목 적용 — 규칙으로 판정 "
                 f"{', '.join(ruled) or '없음'} / 자료 요청 {len(req)}건(보고서 '자료 요청 목록')")
    return cands, notes, skipped, ok, req
