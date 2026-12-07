"""회사정보·결산 자료 대조(스킬 v4.16). check_ledger.py가 run_extra 다음에 부른다.

회사정보 JSON의 '비고' 등 문장에 적힌 결산 정보(기말환율, 장기차입금 상환 조건, 퇴직금 추계액, 기말 재고 확정액,
이자 후취 조건, 대손 설정률)와 증빙 폴더의 재고실사표를 장부 기말 잔액과 맞춘다. 문장에 그 정보가 없으면 아무것도 하지 않는다.
네 시험(블라인드 1~4)에서 회사정보에 답이 적혀 있는데도 놓친 유형(외화환산, 유동성 대체, 퇴직급여충당부채 금액, 재고 실사,
다음 달 후취 이자)을 일반 조건으로 옮긴 것이다. 장부에서 바로 보이는 선납세금 미상계도 여기서 본다.
기존 후보가 같은 기준·계정을 이미 지적했으면 새로 올리지 않고 그 후보에 금액 근거를 덧붙인다.
"""
import re
from pathlib import Path

import pandas as pd

LAW_B12 = ("일반기업회계기준 제2장 문단 2.24(보고기간 후 12개월 안에 결제할 부채는 유동부채) [확인 2026-11-23 회계위키]",
           "세법상 유동·비유동 구분 규정 없음 [규정 없음]",
           "(차) 장기차입금 / (대) 유동성장기부채 — 결산일 뒤 1년 안에 갚을 원금")
NAME_EXTRA = {"B-12": "장기차입금 유동성 대체 누락"}
UNIT = {"억": 100_000_000, "천만": 10_000_000, "백만": 1_000_000, "만": 10_000}


def won(x):
    return f"{x:,.0f}"


def money(s):
    """'3억원', '1억 5천만원', '436,000,000원' → 숫자. 못 읽으면 None."""
    s = str(s).replace(" ", "")
    m = re.fullmatch(r"(?:(\d+(?:\.\d+)?)억)?(?:(\d+)천만)?(?:(\d+)백만)?(?:([\d,]+)만)?([\d,]+)?원?", s)
    if not m or not any(m.groups()):
        return None
    v = 0.0
    for g, u in zip(m.groups()[:4], (1e8, 1e7, 1e6, 1e4)):
        if g:
            v += float(g.replace(",", "")) * u
    if m.group(5):
        v += float(m.group(5).replace(",", ""))
    return v


MONEY = r"\d[\d,]*(?:\.\d+)?\s*(?:억(?:\s*\d+\s*천만)?|천만|백만|만)?\s*원"


def text_of(info):
    if not info:
        return ""
    # 항목 사이를 문장 끝으로 이어 붙여, 회계연도·종목 같은 다른 항목이 비고 문장과 섞이지 않게
    return ". ".join(str(v).strip() for k, v in info.items()
                     if isinstance(v, str) and k not in ("상호", "사업자번호", "대표자", "회계연도", "결산일", "업태", "종목", "사업장"))


def run_notes(j, st, cfg, pre, info, evidence_dir, prior, base_law, base_name):
    cands, notes, skipped, ok = [], [], [], []
    if not st or not st.get("has_bal"):
        return cands, notes, skipped, ok
    A = cfg["accounts"]
    closing, opening, nature, cdate = st["closing"], st["opening"], st["nature"], st["cdate"]
    cm = int(cdate.month)
    jy = j[j["date"] <= cdate]
    t = text_of(info)
    sents = [x for x in re.split(r"(?<=[.。])\s+|\n", t) if x.strip()]

    def add(code, verdict, where, evidence, amount=None):
        if pre and verdict == "누락 의심" and code.startswith("B-"):
            verdict = "결산정리 필요"
        acc, tax, fix = LAW_B12 if code == "B-12" else base_law[code]
        cands.append({"기준": code, "오류 유형": NAME_EXTRA.get(code) or base_name[code], "판정": verdict, "위치": where,
                      "근거 데이터": evidence, "금액": None if amount is None else round(float(amount)),
                      "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})

    def enrich(code, word, extra, amount=None, verdict=None):
        """같은 기준·계정의 기존 후보가 있으면 근거를 덧붙이고 True."""
        for f in prior:
            if f["기준"] == code and (word is None or word in f["위치"] or word in f["근거 데이터"]):
                f["근거 데이터"] += f" / (회사정보 대조) {extra}"
                if amount is not None:
                    f["금액"] = round(float(amount))
                if verdict:
                    f["판정"] = verdict
                return True
        return False

    accts = set(jy["account"]) | set(closing)

    # ── B-10 기말환율로 외화 채권·채무 환산 ──
    rates = {c: float(v.replace(",", "")) for c, v in re.findall(r"(USD|EUR|JPY|CNY)\s*([\d,]+(?:\.\d+)?)\s*원", t)}
    if rates and not jy["account"].str.contains("환산").any():
        mon = [a for a in A["receivables"] + ["외상매입금", "미수금", "미지급금", "선수금"] if a in accts]
        fx = jy[jy["account"].isin(mon) & jy["memo"].str.contains("|".join(rates))]
        items = []
        for (a, p), g in fx.groupby(["account", "partner"]):
            allg = jy[(jy["account"] == a) & (jy["partner"] == p)]
            asset = a in A["receivables"] or a == "미수금"
            krw = (allg["debit"].sum() - allg["credit"].sum()) * (1 if asset else -1)
            if krw <= 0.5:
                continue
            cur = next(c for c in rates if g["memo"].str.contains(c).any())
            fc = 0.0
            for _, r in allg.iterrows():
                m = re.search(cur + r"\s*([\d,]+(?:\.\d+)?)", r["memo"])
                if not m:
                    continue
                v = float(m.group(1).replace(",", ""))
                up = (r["debit"] > 0) if asset else (r["credit"] > 0)
                fc += v if up else -v
            if fc <= 0:
                continue
            want = fc * rates[cur]
            diff = want - krw
            if abs(diff) >= 1000:
                items.append((a, p, cur, fc, krw, want, diff, asset))
        for a, p, cur, fc, krw, want, diff, asset in items:
            gain = (diff > 0) == asset
            ev = (f"{p} {a} 외화 잔액 {cur} {fc:,.2f} × 회사정보 기말환율 {rates[cur]:,.2f}원 = {won(want)}원인데 장부 잔액 {won(krw)}원 — "
                  f"외화환산{'이익' if gain else '손실'} {won(abs(diff))}원 미계상")
            if not enrich("B-10", p, ev, abs(diff), "누락 의심"):
                add("B-10", "누락 의심", f"{a}({p}), 외화환산{'이익' if gain else '손실'}", ev, abs(diff))

    # ── B-12 장기차입금 유동성 대체 (회사정보의 상환 조건) ──
    lt = [a for a in accts if "장기차입금" in a and "유동성" not in a]
    cur_bal = sum(abs(closing.get(a, 0)) for a in accts if "유동성" in a and nature.get(a, "부채") == "부채")
    for s in sents:
        if not re.search(r"장기차입금|시설자금|분할상환", s):
            continue
        dm = re.search(r"(20\d\d)[-.](\d{1,2})[-.](\d{1,2})\s*(?:부터|만기|일시)", s) or re.search(r"만기\s*(20\d\d)[-.](\d{1,2})[-.](\d{1,2})", s)
        if not dm:
            continue
        first = pd.Timestamp(int(dm.group(1)), int(dm.group(2)), int(dm.group(3)))
        if not (cdate < first <= cdate + pd.DateOffset(years=1)):
            continue
        per = re.search(r"(?:매년|연|매월|매\s*분기|반기마다|반기)\s*(" + MONEY + r")\s*씩", s)
        if per:
            amt = money(per.group(1))
            unit = re.search(r"매월|매\s*분기|반기", per.group(0))
            n = 1
            if unit:
                step = {"매월": 1, "분기": 3, "반기": 6}[next(k for k in ("매월", "분기", "반기") if k in unit.group(0))]
                n = len(pd.date_range(first, cdate + pd.DateOffset(years=1), freq=pd.DateOffset(months=step)))
            due = (amt or 0) * n
        else:
            mm = re.findall(MONEY, s)
            due = money(mm[0]) if mm else None
        if not due or not lt:
            continue
        if cur_bal >= due * 0.95:
            ok.append({"기준": "B-12", "내용": f"회사정보 상환 조건 '{s.strip()[:60]}'", "정상으로 본 이유": f"유동성장기부채 기말 {won(cur_bal)}원이 1년 안 상환액 {won(due)}원 이상"})
            continue
        ev = (f"회사정보 '{s.strip()[:80]}' — 결산일 뒤 1년 안({first:%Y-%m-%d})에 갚을 원금 {won(due)}원을 유동성장기부채로 대체해야 하는데 "
              f"유동성장기부채 기말 {won(cur_bal)}원")
        if not enrich("B-12", "유동성", ev, due - cur_bal):
            add("B-12", "누락 의심", f"{lt[0]}, 유동성장기부채", ev, due - cur_bal)

    # ── B-5 퇴직금 추계액 ──
    kind = str((info or {}).get("퇴직연금 유형", ""))
    m = re.search(r"퇴직금\s*추계액.{0,40}?(" + MONEY + ")", t)
    if m and "DC" not in kind.upper():
        est = money(m.group(1))
        liab_acc = [a for a in A["retirement_liability"] if a in accts]
        liab = sum(abs(closing.get(a, 0)) for a in liab_acc)
        if est and liab < est * 0.95:
            gap = est - liab
            ev = (f"회사정보 퇴직금 추계액 {won(est)}원인데 퇴직급여충당부채 기말 {won(liab)}원 — 부족 {won(gap)}원 추가 설정"
                  + (" (DB형: 운용자산은 부채에서 빼지 않고 따로 표시)" if "DB" in kind.upper() else ""))
            if not enrich("B-5", None, ev, gap):
                add("B-5", "누락 의심", ", ".join(liab_acc or ["퇴직급여충당부채"]) + ", 퇴직급여", ev, gap)

    # ── B-7 기말 재고 확정액(회사정보) · 재고실사표(증빙) ──
    inv_acc = [a for a in A["inventory"] if a in accts] + [a for a in accts if a in ("원재료", "부재료", "재공품", "저장품", "미착품") and a not in A["inventory"]]
    stated = {}
    for name, v in re.findall(r"기말\s*(원재료|부재료|재공품|제품|상품|저장품)\s*(" + MONEY + ")", t):
        if name in accts:
            stated[name] = money(v)
    src = "회사정보"
    if not stated and evidence_dir and Path(evidence_dir).is_dir():
        try:
            from check_evidence import table, money as emoney, nfc
            for f in sorted(Path(evidence_dir).iterdir()):
                n = nfc(f.name)
                if f.suffix.lower() not in (".xlsx", ".xls") or not ("재고" in n and ("실사" in n or "조사" in n)):
                    continue
                df = table(f, [("금액", "평가액")])
                if df is None:
                    continue
                amt_col = next((c for c in df.columns if re.search(r"실사.*금액|재고.*금액|평가.*금액|평가액", c)), None) or \
                    next((c for c in df.columns if "금액" in c), None)
                grp = next((c for c in df.columns if re.search(r"계정|구분|분류", c)), None)
                rows = df[~df.apply(lambda r: any("합계" in str(v) or "총계" in str(v) for v in r.values), axis=1)]
                vals = rows[amt_col].map(emoney)
                if grp and rows[grp].astype(str).isin(inv_acc).any():
                    for k, g in rows.groupby(rows[grp].astype(str)):
                        if k in accts:
                            stated[k] = float(g[amt_col].map(emoney).sum())
                elif len(inv_acc) == 1:
                    stated[inv_acc[0]] = float(vals.sum())
                src = f"재고실사표({n})"
                break
        except Exception as e:   # 증빙 형식이 달라도 점검 전체가 멈추지 않게
            notes.append(f"재고실사표를 읽지 못해 B-7 실사 대조를 하지 않음: {e}")
    for a, v in stated.items():
        if v is None:
            continue
        book = closing.get(a, 0)
        diff = book - v
        if abs(diff) > max(100_000, v * 0.01):
            ev = f"{src} 기말 {a} {won(v)}원인데 장부 기말 {won(book)}원 — 차이 {won(diff)}원" + (
                " (장부가 많음: 재고 감모·폐기 손실 또는 매출원가 대체 누락)" if diff > 0 else " (장부가 적음: 입고 누락·원가 대체 과다)")
            if not enrich("B-7", a, ev, abs(diff)):
                add("B-7", "오류 의심", f"{a}, 매출원가", ev, abs(diff))
        else:
            ok.append({"기준": "B-7", "내용": f"{a} 기말 {won(book)}원", "정상으로 본 이유": f"{src} 금액 {won(v)}원과 맞음"})

    # ── B-2 다음 달 후취 이자 ──
    for s in sents:
        if not (re.search(r"이자", s) and re.search(r"다음\s*달|익월|후취", s) and re.search(r"차입금", s)):
            continue
        rm = re.search(r"연\s*([\d.]+)\s*%", s)
        pm = re.findall(MONEY, s)
        if not rm:
            continue
        principal = money(pm[0]) if pm else sum(abs(closing.get(a, 0)) for a in A["borrowings"] if "단기" in a)
        if not principal:
            continue
        est = principal * float(rm.group(1)) / 100 / 12
        acr = jy[jy["account"].isin(A["accrued_expenses"]) & (jy["credit"] > 0) & (jy["date"].dt.month == cm)
                 & jy["memo"].str.contains("이자")]
        if not acr.empty:
            ok.append({"기준": "B-2", "내용": f"회사정보 '{s.strip()[:50]}'", "정상으로 본 이유": f"결산월 미지급 이자 {won(acr['credit'].sum())}원 계상"})
            continue
        ev = f"회사정보 '{s.strip()[:80]}' — 결산월({cm}월)분 이자는 다음 해에 내므로 미지급비용으로 잡아야 하는데 결산월 미지급 이자 기록 없음(원금 {won(principal)}원 × 연 {rm.group(1)}% ÷ 12 = {won(est)}원 추정)"
        if not enrich("B-2", "이자", ev, est):
            add("B-2", "누락 의심", f"{', '.join(A['interest_expense'][:1])}, 미지급비용", ev, est)

    # ── B-4 회사정보의 대손 설정률 ──
    m = re.search(r"(?:외상매출금|매출채권)[^.]{0,20}잔액의\s*([\d.]+)\s*%", t)
    if m and not any(f["기준"] == "B-4" for f in prior):
        rate = float(m.group(1)) / 100
        recv = [a for a in A["receivables"] if a in accts and ("외상매출금" in a or a == "받을어음")]
        need = sum(closing.get(a, 0) for a in recv) * rate
        allow = sum(abs(closing.get(a, 0)) for a in accts if A["allowance_keyword"] in a)
        if need - allow > max(100_000, need * 0.1):
            add("B-4", "누락 의심", "대손충당금, 대손상각비",
                f"회사정보 대손 정책(잔액의 {m.group(1)}%) 기준 필요 충당금 {won(need)}원인데 기말 대손충당금 {won(allow)}원 — 부족 {won(need - allow)}원", need - allow)

    # ── B-8 선납세금 미상계 (장부만) ──
    pre_tax = [a for a in accts if "선납세금" in a]
    tax_exp = jy[jy["account"].isin(A["income_tax_expense"]) & (jy["debit"] > 0)]
    left = sum(closing.get(a, 0) for a in pre_tax)
    if pre_tax and left > 1000 and not tax_exp.empty:
        ev = f"법인세비용 {won(tax_exp['debit'].sum())}원을 계상했는데 선납세금(중간예납·원천징수) 기말 {won(left)}원이 남음 — 법인세 결산 때 미지급법인세와 상계해야 함"
        if not enrich("B-8", "선납세금", ev):
            add("B-8", "오류 의심", f"{pre_tax[0]}, 미지급법인세", ev, left)
    return cands, notes, skipped, ok
