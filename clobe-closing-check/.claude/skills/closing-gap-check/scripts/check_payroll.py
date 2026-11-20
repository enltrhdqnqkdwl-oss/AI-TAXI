"""인건비 점검(스킬 v3.7): 급여대장과 장부의 급여 계정을 맞춘다. check_ledger.py가 --evidence-dir를 받으면 부른다.

기준(references/criteria.md 'E 증빙 대조' 절)
- E-1 인건비 누락: 급여대장의 귀속월 지급합계(비과세 포함)가 장부 급여 계정에 그해 비용으로 잡혔는지 본다.
  · 장부가 급여를 지급월에 잡는지 귀속월에 잡는지 먼저 알아내고(더 많이 맞는 쪽), 그 기준으로 달마다 맞춘다.
  · 지급월 기준인데 결산월 귀속분을 다음 해에 주면, 결산일에 급여·미지급비용을 잡았는지 본다.
- E-2 인건비 계정 분류: 계정코드가 있는 장부(위하고 5xxx 제조원가 / 8xxx 판관비)에서 급여대장 부서가 생산 쪽이면
  제조원가, 아니면 판관비로 갔는지 달마다 본다.
"""
from pathlib import Path

import pandas as pd

ACC_KR = ("일반기업회계기준 제21장 문단 21.5(종업원이 근무용역을 제공한 때 인식: ⑴ 지급하지 않은 금액은 미지급비용, "
          "⑵ 재고자산 등 자산의 원가에 포함하는 경우를 빼고 비용) [확인 2026-11-19 회계위키]")
ACC_MFG = ("일반기업회계기준 제7장 문단 7.7(제조원가는 직접재료원가·직접노무원가·제조간접원가의 배부액을 포함) "
           "[확인 2026-11-19 회계위키] / 제21장 문단 21.5 ⑵ [확인 2026-11-19 회계위키]")
TAX_KR = "법인세법 제40조 제1항(손금은 확정된 날이 속하는 사업연도에 귀속) [확인 2026-11-13 국가법령정보센터]"


def _money(v):
    try:
        return int(round(float(str(v).replace(",", ""))))
    except (TypeError, ValueError):
        return 0


def _read_payroll(evidence_dir):
    from check_filings import find_file   # v3.8: 맥 한글 파일 이름(NFD)도 찾도록 같은 함수 사용
    f = find_file(evidence_dir, "급여대장")
    if f is None:
        return None
    xl = pd.ExcelFile(f)
    sh = next((s for s in xl.sheet_names if "급여대장" in s), xl.sheet_names[0])
    raw = pd.read_excel(xl, sh, header=None, dtype=str)
    h = next((i for i, r in raw.iterrows() if "지급합계" in [str(v).strip() for v in r.values]), None)
    if h is None:
        return None
    p = pd.read_excel(xl, sh, header=h, dtype=str)
    p.columns = [str(c).strip() for c in p.columns]
    need = {"귀속연월", "지급일", "지급합계"}
    if not need <= set(p.columns):
        return None
    p = p[p["귀속연월"].notna() & p["지급일"].notna()].copy()
    p["귀속"] = p["귀속연월"].astype(str).str[:7]
    p["지급"] = pd.to_datetime(p["지급일"], errors="coerce")
    p = p[p["지급"].notna()]
    p["금액"] = p["지급합계"].map(_money)
    p["부서"] = p["부서"].fillna("").astype(str) if "부서" in p.columns else ""
    return p


def run_payroll(j, evidence_dir, year, cdate, cfg, pre=False):
    """j: check_ledger.py가 읽은 전표(date, account, debit, credit, 있으면 account_code).
    반환: (후보, 데이터 참고사항, 점검하지 못한 기준, 정상으로 본 예외)"""
    cands, notes, skipped, ok = [], [], [], []
    p = _read_payroll(evidence_dir)
    if p is None:
        skipped.append({"기준": "E-1, E-2", "이유": "증빙 폴더에 급여대장(귀속연월·지급일·지급합계)이 없어 인건비를 대조하지 못함"})
        return cands, notes, skipped, ok
    A, K, T = cfg["accounts"], cfg["keywords"], cfg["thresholds"]
    tol = T["payroll_tolerance"]
    sal_accts = set(A["salary"])
    sal = j[j["account"].isin(sal_accts)].copy()
    sal["월"] = sal["date"].dt.strftime("%Y-%m")
    led = sal.groupby("월")["debit"].sum()
    ys = str(year)
    p_y = p[p["귀속"].str[:4] == ys]
    if p_y.empty:
        skipped.append({"기준": "E-1, E-2", "이유": f"급여대장에 {ys}년 귀속분이 없어 인건비를 대조하지 못함"})
        return cands, notes, skipped, ok
    by = p_y.groupby("귀속").agg(금액=("금액", "sum"), 지급=("지급", "max"), 인원=("귀속", "size"))

    # 장부가 급여를 언제 잡는가: 지급월 기준과 귀속월 기준 중 더 많이 맞는 쪽
    def matches(key):
        hit = 0
        for g, r in by.iterrows():
            m = r["지급"].strftime("%Y-%m") if key == "pay" else g
            if m[:4] == ys and abs(float(led.get(m, 0)) - r["금액"]) <= tol:
                hit += 1
        return hit
    basis = "pay" if matches("pay") >= matches("accrual") else "accrual"
    notes.append(f"인건비 대조: 급여대장 {ys}년 귀속 {len(by)}개월을 장부 급여 계정({', '.join(sorted(sal_accts & set(j['account'])) or ['없음'])})과 "
                 f"맞춤. 장부는 급여를 {'지급월' if basis == 'pay' else '귀속월'}에 잡는 것으로 봄(더 많이 맞는 쪽)")

    accrued = j[(j["account"].isin(A["accrued_expenses"])) & (j["date"].dt.year == year)
                & (j["date"].dt.month == cdate.month)]["credit"].sum()

    # 결산월 귀속분이 급여대장에 아직 없는데(다음 달 지급 회사라 자료 기준일까지 작성 전) 장부도 지급월에 잡는 경우
    close_g = f"{year}-{cdate.month:02d}"
    next_month_payer = (p_y["지급"].dt.strftime("%Y-%m") != p_y["귀속"]).mean() > 0.5
    if basis == "pay" and next_month_payer and close_g not in by.index:
        last_g = by.index.max()
        est = int(by.loc[last_g, "금액"])
        if accrued >= est - tol:
            ok.append({"기준": "E-1", "내용": f"귀속 {close_g} 급여 — 급여대장에 아직 없음(다음 달 지급)",
                       "정상으로 본 이유": f"결산월 미지급비용 계상 {accrued:,.0f}원이 있어 그해 비용으로 잡은 것으로 봄"})
        else:
            cands.append(_cand("E-1", "급여 미지급비용 계상" if pre else "인건비 누락(미지급 급여)",
                               "결산정리 필요" if pre else "누락 의심", f"급여(귀속 {close_g}), 미지급비용",
                               f"급여를 다음 달에 지급하는 회사(귀속월과 지급월이 다름)인데 급여대장에 귀속 {close_g}분이 아직 없고, "
                               f"장부는 급여를 지급월에 잡아 {ys}년 비용에 결산월 급여가 빠짐. 추정: 직전 귀속 {last_g} 지급합계 {est:,}원 "
                               f"(실제 금액은 귀속 {close_g} 급여대장으로 확정). 결산월 미지급비용 계상 {accrued:,.0f}원",
                               est, ACC_KR, TAX_KR,
                               f"{cdate:%m/%d} (차) 급여 / (대) 미지급비용 — 귀속 {close_g} 급여대장 지급합계로 확정"))
    for g, r in by.iterrows():
        g_amt, paid = int(r["금액"]), r["지급"]
        if basis == "pay" and paid.year > year:
            # 결산월 귀속분을 다음 해에 지급: 결산일에 비용·미지급비용을 잡아야 그해 비용이 됨
            if accrued >= g_amt - tol:
                ok.append({"기준": "E-1", "내용": f"귀속 {g} 급여 {g_amt:,}원 — {paid:%Y-%m-%d} 지급",
                           "정상으로 본 이유": f"결산월 미지급비용 계상 {accrued:,.0f}원이 있어 그해 비용으로 잡은 것으로 봄"})
                continue
            cands.append(_cand("E-1", "급여 미지급비용 계상" if pre else "인건비 누락(미지급 급여)",
                               "결산정리 필요" if pre else "누락 의심",
                               f"급여(귀속 {g}), 미지급비용",
                               f"급여대장 귀속 {g} {int(r['인원'])}명 지급합계 {g_amt:,}원을 {paid:%Y-%m-%d}에 지급(다음 해). "
                               f"장부는 급여를 지급월에 잡고 있어 {ys}년 비용에 빠짐. 결산월 미지급비용 계상 {accrued:,.0f}원",
                               g_amt, ACC_KR, TAX_KR, f"{cdate:%m/%d} (차) 급여 / (대) 미지급비용 — 급여대장 귀속 {g} 지급합계로"))
            continue
        m = paid.strftime("%Y-%m") if basis == "pay" else g
        if m[:4] != ys:
            continue
        book = int(round(float(led.get(m, 0))))
        if abs(book - g_amt) <= tol:
            continue
        verdict = "누락 의심" if book == 0 else "확인 필요"
        cands.append(_cand("E-1", "인건비 누락" if book == 0 else "인건비 금액 차이", verdict, f"급여({m})",
                           f"급여대장 귀속 {g} {int(r['인원'])}명 지급합계 {g_amt:,}원, 장부 {m} 급여 계정 차변 {book:,}원, "
                           f"차이 {g_amt - book:,}원", g_amt - book, ACC_KR, TAX_KR,
                           "급여대장과 급여 전표를 맞춰 빠진 직원·상여를 찾아 계상(이미 다른 계정으로 잡았으면 급여 계정으로 대체)"))

    # E-2 제조원가·판관비 분류(계정코드가 있고 생산 부서가 있을 때). 합계부터 다른 달은 E-1이 이미 지적했으므로
    # 분류는 합계가 맞는 달만 본다(누락 한 건이 분류 오류로 두 번 잡히지 않게)
    e1_months = {c["위치"][3:10] for c in cands if c["기준"] == "E-1" and c["위치"].startswith("급여(2")}
    words = K["production_departments"]
    prod = p_y[p_y["부서"].map(lambda d: any(w in d for w in words))]
    if "account_code" not in j.columns:
        if not prod.empty:
            skipped.append({"기준": "E-2", "이유": "장부에 계정코드 열이 없어 제조원가·판관비 분류를 대조하지 못함"})
        return cands, notes, skipped, ok
    if prod.empty:
        return cands, notes, skipped, ok
    sal["코드"] = sal["account_code"].astype(str).str.replace(r"\.0$", "", regex=True)
    mfg = sal[sal["코드"].str.startswith(tuple(K["mfg_cost_code_prefixes"]))]
    mfg_m = mfg.groupby("월")["debit"].sum()
    for g, grp in p_y.groupby("귀속"):
        paid = grp["지급"].max()
        m = paid.strftime("%Y-%m") if basis == "pay" else g
        if m[:4] != ys or m in e1_months:
            continue
        want = int(grp[grp["부서"].map(lambda d: any(w in d for w in words))]["금액"].sum())
        book = int(round(float(mfg_m.get(m, 0))))
        if abs(want - book) <= tol:
            continue
        cands.append(_cand("E-2", "인건비 계정 분류(제조원가·판관비)", "확인 필요", f"급여({m}) 제조원가·판관비",
                           f"급여대장 귀속 {g} 생산 부서({', '.join(sorted(set(grp['부서']) & set(prod['부서'])))}) 지급합계 {want:,}원, "
                           f"장부 {m} 제조원가 급여 계정 차변 {book:,}원, 차이 {want - book:,}원",
                           want - book, ACC_MFG, TAX_KR,
                           "생산 부서 인건비는 제조원가(임금 등) 계정으로, 관리·영업 부서는 판관비(급여 등) 계정으로 대체"))
    return cands, notes, skipped, ok


def _cand(code, kind, verdict, where, evidence, amount, acc, tax, fix):
    return {"기준": code, "오류 유형": kind, "판정": verdict, "위치": where, "근거 데이터": evidence,
            "금액": amount, "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix}
