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
    # v3.9: 건설업 '노무비'처럼 급여 목록 밖의 원가 인건비 계정(급여대장 인원이 원가로 잡히는 경우)
    cost_names = sorted(a for a in set(j["account"]) - sal_accts if any(w in a for w in ("노무비", "임금", "잡급", "인건비"))
                        and not any(x in a for x in ("미지급", "충당", "퇴직")))
    cost = j[j["account"].isin(cost_names)].copy()
    cost["월"] = cost["date"].dt.strftime("%Y-%m")
    cost_led = cost.groupby("월")["debit"].sum()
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
    # v3.9: 같은 귀속월이라도 일부(예: 성과급)만 다음 해에 주면, 다음 해 지급분만 미지급 대상이고 나머지는 그해 지급월로 대조한다
    nxt_amt = p_y[p_y["지급"].dt.year > year].groupby("귀속")["금액"].sum()
    in_paid = p_y[p_y["지급"].dt.year <= year].groupby("귀속")["지급"].max()
    for g, r in by.iterrows():
        g_amt, paid = int(r["금액"]), r["지급"]
        part_next = int(nxt_amt.get(g, 0))
        if basis == "pay" and paid.year > year and 0 < part_next < g_amt:
            if accrued >= part_next - tol:
                ok.append({"기준": "E-1", "내용": f"귀속 {g} 중 다음 해 지급분 {part_next:,}원",
                           "정상으로 본 이유": f"결산월 미지급비용 계상 {accrued:,.0f}원이 있어 그해 비용으로 잡은 것으로 봄"})
            else:
                cands.append(_cand("E-1", "급여 미지급비용 계상" if pre else "인건비 누락(미지급 급여)",
                                   "결산정리 필요" if pre else "누락 의심", f"급여(귀속 {g}), 미지급비용",
                                   f"급여대장 귀속 {g} 지급합계 {g_amt:,}원 중 {part_next:,}원(상여 등)을 다음 해에 지급. 장부는 급여를 지급월에 잡고 있어 "
                                   f"그 부분이 {ys}년 비용에 빠짐(나머지 {g_amt - part_next:,}원은 그해 지급). 결산월 미지급비용 계상 {accrued:,.0f}원",
                                   part_next, ACC_KR, TAX_KR, f"{cdate:%m/%d} (차) 상여금(또는 급여) / (대) 미지급비용 — 급여대장 귀속 {g} 다음 해 지급분으로"))
            g_amt, paid = g_amt - part_next, in_paid[g]
        elif basis == "pay" and paid.year > year:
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
        cost_amt = int(round(float(cost_led.get(m, 0))))
        if book > 0 and g_amt - book > tol and cost_amt >= g_amt - book - tol:
            ok.append({"기준": "E-1", "내용": f"귀속 {g} 급여대장 {g_amt:,}원, 장부 {m} 급여 계정 {book:,}원(차이 {g_amt - book:,}원)",
                       "정상으로 본 이유": f"같은 달 원가 인건비 계정({', '.join(cost_names)}) 차변 {cost_amt:,}원이 차이보다 커서 현장·생산 인원 급여를 "
                                    "원가 계정에 잡은 것으로 봄(일용 노임이 섞여 있을 수 있어 급여대장 부서로 확인)"})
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
    # v3.9: 노무비 같은 원가 인건비 계정은 이름 자체가 생산·공사 인건비라 코드와 상관없이 생산 인건비로 함께 본다
    # (건설업 공사원가는 6xxx 코드라 제조원가 5xxx 규칙에 안 걸림. 일용 노임이 섞여 더 클 수 있음)
    cost_mfg_m = cost_led
    for g, grp in p_y.groupby("귀속"):
        paid = grp["지급"].max()
        m = paid.strftime("%Y-%m") if basis == "pay" else g
        if m[:4] != ys or m in e1_months:
            continue
        want = int(grp[grp["부서"].map(lambda d: any(w in d for w in words))]["금액"].sum())
        book = int(round(float(mfg_m.get(m, 0))))
        if abs(want - book) <= tol:
            continue
        extra_cost = int(round(float(cost_mfg_m.get(m, 0))))
        if extra_cost > 0 and book + extra_cost >= want - tol:
            continue  # 생산 인원 급여를 원가 인건비 계정(노무비 등)에 잡음 — 분류는 맞음
        cands.append(_cand("E-2", "인건비 계정 분류(제조원가·판관비)", "확인 필요", f"급여({m}) 제조원가·판관비",
                           f"급여대장 귀속 {g} 생산 부서({', '.join(sorted(set(grp['부서']) & set(prod['부서'])))}) 지급합계 {want:,}원, "
                           f"장부 {m} 제조원가 급여 계정 차변 {book:,}원, 차이 {want - book:,}원",
                           want - book, ACC_MFG, TAX_KR,
                           "생산 부서 인건비는 제조원가(임금 등) 계정으로, 관리·영업 부서는 판관비(급여 등) 계정으로 대체"))
    # v3.9: 같은 원인(생산 인건비가 제조원가에 한 번도 안 감)으로 3개월 이상 걸리면 한 건으로 묶는다(보고서가 길어지지 않게)
    e2 = [c for c in cands if c["기준"] == "E-2"]
    if len(e2) >= 3:
        months = sorted(c["위치"][3:10] for c in e2)
        total = sum(int(c["금액"]) for c in e2)
        merged = _cand("E-2", "인건비 계정 분류(제조원가·판관비)", "확인 필요", f"급여({months[0]}~{months[-1]}) 제조원가·판관비",
                       f"{len(e2)}개월 모두 급여대장 생산 부서 인건비와 장부 제조원가 급여 계정이 다름 — 차이 합계 {total:,}원"
                       f"(달별: " + ", ".join(f"{c['위치'][3:10]} {int(c['금액']):,}원" for c in sorted(e2, key=lambda c: c['위치'])) + ")",
                       total, ACC_MFG, TAX_KR,
                       "생산 부서 인건비는 제조원가(임금 등) 계정으로, 관리·영업 부서는 판관비(급여 등) 계정으로 대체. 매달 같은 패턴이면 계정 설정부터 확인")
        cands = [c for c in cands if c["기준"] != "E-2"] + [merged]
        notes.append(f"인건비 분류(E-2): 같은 원인으로 {len(e2)}개월이 걸려 한 건으로 묶음")
    return cands, notes, skipped, ok


def _cand(code, kind, verdict, where, evidence, amount, acc, tax, fix):
    return {"기준": code, "오류 유형": kind, "판정": verdict, "위치": where, "근거 데이터": evidence,
            "금액": amount, "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix}
