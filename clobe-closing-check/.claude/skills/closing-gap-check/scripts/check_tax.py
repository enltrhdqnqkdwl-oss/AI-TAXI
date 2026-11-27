"""세무 리스크 점검(스킬 v4.1): 장부(와 있으면 신고내역조회)만으로 보이는 원천징수·손금불산입 구멍.
check_ledger.py가 항상 부른다(W-4의 신고 대조만 증빙 폴더가 있을 때).

기준(references/criteria.md 'T 세무조정·원천징수' 절)
- W-4 개인 차입금 이자 원천징수: 금융기관이 아닌 개인(사업자번호 없음)에게서 빌린 돈의 이자를 냈는데
  같은 전표에 예수금(원천징수)이 없거나, 신고내역조회 원천징수이행상황에 이자소득(A50)이 없음
- T-1 비지정기부금: 기부금 계정의 상대방·적요가 동문회·향우회·종친회·정당 등(법정 기부금 단체가 아님)
- T-2 업무용승용차: 매입세액 불공제(유형 54) 승용차를 산 해 — 정액법 5년 상각과 감가상각비 한도(연 800만원, 보유 월수 안분),
  업무전용자동차보험·운행기록 확인
숫자는 여기서 계산하고(추정은 '추정'이라고 적음), 기준값은 config.json thresholds(법령 근거)에서 읽는다.
"""
import re
from pathlib import Path

import pandas as pd

LAW = {
    "W-4": ("이자비용은 원천징수 전 총액으로 계상, 원천징수세액은 예수금 [규정 없음 — 실무]",
            "소득세법 제129조 제1항 제1호 나목(비영업대금의 이익 원천징수세율 100분의 25) [확인 2026-11-28 국가법령정보센터] / "
            "법인세법 제73조·소득세법 제127조(원천징수의무) [원문 미확인] / 원천징수 불이행 가산세 국세기본법 제47조의5 [원문 미확인]",
            "지급한 이자에서 원천징수(25%, 지방소득세 2.5%)했어야 함 — 원천징수이행상황신고서(이자소득 A50) 기한 후 신고·납부, "
            "회사가 대신 낸 세액은 대여금(구상채권) 또는 이자비용(대납 약정 시)으로 처리"),
    "T-1": ("기부금은 지출한 때 비용 [규정 없음]",
            "법인세법 제24조(특례·일반기부금이 아닌 기부금은 손금불산입) [원문 미확인]",
            "세무조정: 기부금 손금불산입(기타사외유출). 장부 수정은 필요 없음 — 기부처가 일반기부금 단체인지 영수증으로 확인"),
    "T-2": ("업무용승용차도 일반 유형자산처럼 내용연수 동안 상각 [규정 없음 — 회계는 회사 정책]",
            "법인세법 제27조의2, 시행령 제50조의2 제3항(정액법·내용연수 5년), 제4항(업무전용자동차보험), 제7항(운행기록 없으면 관련비용 1,500만원 한도), "
            "제10항(감가상각비 연 800만원 초과분 손금불산입·이월) [확인 2026-11-28 국가법령정보센터]",
            "결산: (차) 감가상각비 / (대) 감가상각누계액(정액법 5년, 월할). 세무조정: 800만원 초과분 손금불산입(유보) — 업무용승용차 관련비용 명세서 제출"),
}
NAME = {"W-4": "개인 차입금 이자 원천징수 누락", "T-1": "비지정기부금", "T-2": "업무용승용차 감가상각 한도"}


def won(x):
    return f"{x:,.0f}"


def _partner_biz(ledger):
    """위하고 [거래처] 시트(거래처명·사업자등록번호). 없으면 None."""
    try:
        xl = pd.ExcelFile(ledger)
    except (OSError, ValueError):
        return None
    sh = next((s for s in xl.sheet_names if s.strip() == "거래처"), None)
    if not sh:
        return None
    df = pd.read_excel(xl, sh, dtype=str)
    name = next((c for c in df.columns if "거래처명" in str(c)), None)
    biz = next((c for c in df.columns if "사업자" in str(c)), None)
    if not name or not biz:
        return None
    return {str(n).strip(): ("" if pd.isna(b) else str(b).strip()) for n, b in zip(df[name], df[biz])}


def run_tax(j, st, cfg, pre, ledger, evidence_dir=None):
    cands, notes, skipped, ok = [], [], [], []
    A, K, T = cfg["accounts"], cfg["keywords"], cfg["thresholds"]
    cdate = st["cdate"]
    y = cdate.year

    def add(code, verdict, where, evidence, amount=None):
        acc, tax, fix = LAW[code]
        cands.append({"기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where, "근거 데이터": evidence,
                      "금액": None if amount is None else round(float(amount)), "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})

    jy = j[j["date"].dt.year == y]
    fin = K.get("financial_partner", [])

    # ── W-4 개인 차입금 이자 원천징수 ──
    borrow = [a for a in set(j["account"]) if a in A["borrowings"] or "차입금" in a]
    # 당기에 빌린 곳 + 이자를 준 곳(기초부터 있던 차입금은 당기 차입 전표가 없음)
    lenders = sorted((set(j[j["account"].isin(borrow) & (j["credit"] > 0)]["partner"]) |
                      set(jy[jy["account"].isin(A["interest_expense"]) & (jy["debit"] > 0)]["partner"])) - {""})
    bizmap = _partner_biz(ledger)
    filed = None
    if evidence_dir:
        try:
            from check_filings import load
            filed = load(evidence_dir).get("withheld")
        except Exception:   # 신고내역이 없거나 형식이 달라도 장부 쪽 점검은 한다
            filed = None
    for p in lenders:
        if any(w in p for w in fin):
            continue
        biz = bizmap.get(p) if bizmap is not None else None
        person = (biz == "") if bizmap is not None and p in bizmap else bool(re.fullmatch(r"[가-힣]{2,4}", p))
        if not person:
            continue
        rows = jy[jy["account"].isin(A["interest_expense"]) & (jy["debit"] > 0) &
                  ((jy["partner"] == p) | jy["memo"].str.contains(re.escape(p)))]
        if rows.empty:
            continue
        vs = set(rows["voucher"])
        withheld = jy[jy["voucher"].isin(vs) & jy["account"].str.contains("예수금") & (jy["credit"] > 0)]
        total = float(rows["debit"].sum())
        months = sorted(set(rows["date"].dt.strftime("%Y-%m")))
        tax = total * T["nonbusiness_interest_wht_rate"]
        base = (f"{p}(사업자번호 없음{'' if bizmap is not None else ' — 이름으로 판단'})에게서 빌린 차입금의 이자 {len(rows)}회 합계 {won(total)}원"
                f"({months[0]}~{months[-1]})")
        a50 = None
        if filed is not None and len(filed):
            code = filed["소득코드"].astype(str)
            a50 = filed[code.isin(["A50"]) & filed["지급연월"].astype(str).isin(months)]
        if withheld.empty:
            if a50 is not None and len(a50):
                ok.append({"기준": "W-4", "내용": base, "정상으로 본 이유": f"원천징수이행상황에 이자소득(A50) {len(a50)}개월 신고가 있음(장부에 예수금은 없음)"})
                continue
            verdict = "누락 의심" if a50 is not None else "확인 필요"
            tail = ("신고내역조회 원천징수이행상황에도 이자소득(A50)이 없음" if a50 is not None
                    else "신고내역조회를 주지 않아 신고 여부는 확인 못 함")
            add("W-4", verdict, f"이자비용 ({p})",
                f"{base}을 전액 지급했고 같은 전표에 예수금(원천징수)이 없음. {tail}. 비영업대금 이익 원천징수 추정 "
                f"{won(tax)}원(25%) + 지방소득세 {won(tax * 0.1)}원", tax)
        elif a50 is not None and a50.empty:
            add("W-4", "누락 의심", f"이자비용 ({p})", f"{base}에서 예수금을 떼었는데 원천징수이행상황에 이자소득(A50) 신고가 없음", float(withheld["credit"].sum()))
        else:
            ok.append({"기준": "W-4", "내용": base, "정상으로 본 이유": f"같은 전표에 예수금(원천징수) {won(withheld['credit'].sum())}원" +
                       (f", 원천징수이행상황 이자소득(A50) {len(a50)}개월 신고" if a50 is not None else "")})

    # ── T-1 비지정기부금 ──
    words = K.get("non_designated_donation", [])
    don = jy[jy["account"].str.contains("기부금") & (jy["debit"] > 0)]
    for _, r in don.iterrows():
        hit = [w for w in words if w in r["partner"] or w in r["memo"]]
        if hit:
            add("T-1", "세무 리스크 경고", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
                f"기부금 {won(r['debit'])}원, 상대방 '{r['partner'] or '없음'}'·적요 '{r['memo']}'에 '{hit[0]}' — 특례·일반기부금 단체가 아니면 손금불산입", r["debit"])

    # ── T-2 업무용승용차 ──
    car_words = K.get("passenger_car", [])
    buys = []
    try:
        from check_evidence import read_vat_book
        book = read_vat_book(ledger)
    except Exception:
        book = None
    if book is not None:
        b = book[(book["date"].dt.year == y) & (book["code"] == 54)]
        for _, r in b.iterrows():
            item = str(r.get("품목", ""))
            if any(w in item for w in car_words):
                buys.append((r["date"], f"매입매출장 불공제(54) '{item}' {r.get('거래처', '')}"))
    if not buys:   # 매입매출장이 없으면 차량운반구 적요로
        car = jy[jy["account"].str.contains("차량운반구") & (jy["debit"] > 0) & jy["memo"].map(lambda m: any(w in m for w in car_words))]
        buys = [(d, f"차량운반구 적요 '{g['memo'].iloc[0]}'") for d, g in car.groupby("date")]
    for d, src in buys:
        acq = jy[jy["account"].str.contains("차량운반구") & (jy["debit"] > 0) & (jy["date"] >= d) & (jy["date"] <= d + pd.Timedelta(days=10))]
        cost = float(acq["debit"].sum())
        if cost <= 0:
            continue
        months = (cdate.year - d.year) * 12 + cdate.month - d.month + 1   # 1개월 미만은 1개월(시행령 제50조의2 제16항)
        dep = cost / T["car_depreciation_years"] * months / 12
        limit = T["car_depreciation_limit"] * months / 12
        over = max(0.0, dep - limit)
        add("T-2", "세무 리스크 경고", f"차량운반구 ({d:%Y-%m-%d} 취득)",
            f"{src} — 취득가액(부대비용 포함) {won(cost)}원. 업무용승용차는 정액법 5년: 당기 {months}개월분 감가상각비 {won(dep)}원, "
            f"세법 한도 {won(limit)}원(연 800만원 × {months}/12)" + (f", 한도초과 추정 {won(over)}원 손금불산입(이월)" if over > 0 else ", 한도 안") +
            ". 업무전용자동차보험 가입과 운행기록부 작성 여부 확인(운행기록이 없으면 관련비용 1,500만원 한도)", over if over > 0 else dep)
    return cands, notes, skipped, ok
