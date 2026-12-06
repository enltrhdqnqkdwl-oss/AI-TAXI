"""조건 넓히기 + 세무 규칙 추가(스킬 v4.11). check_ledger.py가 check_tax 다음에 항상 부른다(장부만으로 본다).

블라인드 시험(2026-12-06)에서 놓친 유형을 '그 시험지에 맞춘 조건'이 아니라 실무에서 흔한 일반 조건으로 넓혔다.

조건 넓히기 (기존 기준 번호 그대로)
- B-1 자산별 감가상각: 위하고 계정코드(자산 코드 다음 번호 = 그 자산의 감가상각누계액)로 자산마다 당기 상각이 있는지 본다.
       다른 자산은 상각했는데 이 자산의 누계액만 움직이지 않으면 누락 의심(기존 B-1은 이름이 같은 누계액을 합쳐 봐서 못 잡음)
- B-2 결산월 급여 없음: 급여 계정이 결산월 외 10개월 이상 있는데 결산월만 없음 — 미지급비용 잔액이 다른 이유로 있어도 본다
- B-4 대손충당금 추가 설정: 충당금이 기초 그대로(당기 증감 없음)인데 매출채권이 바뀜 → 기초 설정률로 추가 설정액 추정(확인 필요)
- A-2 자산성 지출: 소모품비·수선비 등에 100만원 이상 + 적요가 냉장고·컴퓨터 같은 자산 품목 → 확인 필요(시행령 제31조 제6항 안내)
- A-3 거래처별 반대 잔액: 외상매출금·외상매입금 등을 거래처마다(기초잔액의 거래처 줄 + 당기 전표) 보고 반대 방향 잔액을 묶어 올림.
       같은 금액이 다른 거래처에 남아 있으면 거래처 잘못 입력 가능성을 함께 적음

세무 규칙 추가 (새 기준)
- V-3 매입세액 불공제 대상을 공제: 기업업무추진비 전표의 부가세대급금, 비영업용 승용차 취득·임차의 부가세대급금, 면세 품목에 붙은 부가세
- T-3 손금불산입 비용: 벌금·과태료·가산세, 20만원 넘는 경조사비, 대표 개인 경비
- T-4 가지급금 인정이자: 가지급금 일별 평균 잔액 × 당좌대출이자율(연 4.6%) 추정 — 받은 이자수익이 그보다 적으면 경고
숫자는 여기서 계산하고(추정은 '추정'이라고 적음), 기준값·단어 목록은 config.json(thresholds·keywords)에서 읽는다.
"""
import re

import pandas as pd

import evidence_cols as EC

CHK = "[확인 2026-12-06 국가법령정보센터]"
NOCHK = "[원문 미확인]"

LAW = {
    "V-3": ("공제받지 못할 매입세액은 해당 자산·비용의 원가 [규정 없음 — 실무]",
            f"부가가치세법 제39조 제1항 제4호(업무무관)·제5호(개별소비세 과세 자동차의 구입·임차·유지)·제6호(기업업무추진비 및 유사 비용)·"
            f"제7호(면세사업 등 관련) {CHK}",
            "(차) 해당 비용·자산 / (대) 부가세대급금 — 공제한 매입세액을 원가로 돌리고, 이미 신고했으면 수정신고 검토"),
    "T-3": ("벌과금·경조사비·업무무관 지출도 회계상 지출한 때 비용 [규정 없음]",
            f"법인세법 제21조 제1호(가산세)·제3호(벌금·과료·과태료·가산금 손금불산입), 시행령 제41조 제1항 제1호(경조금 20만원), "
            f"법인세법 제27조(업무무관비용 손금불산입) {CHK} / 소득처분 시행령 제106조 {NOCHK}",
            "세무조정: 손금불산입(벌과금·적격증빙 없는 경조금 → 기타사외유출, 대표 개인경비 → 상여). "
            "대표 개인경비는 장부도 (차) 가지급금 / (대) 해당 비용으로 바로잡는 것을 검토"),
    "T-4": ("가지급금 인정이자는 회계상 수익이 아님(약정 이자는 발생기준으로 미수수익) [규정 없음]",
            f"법인세법 제52조(부당행위계산의 부인) {NOCHK} / 시행령 제89조 제3항(가중평균차입이자율 원칙, 당좌대출이자율은 예외·선택), "
            f"시행규칙 제43조 제2항(당좌대출이자율 연 1,000분의 46) {CHK}",
            "세무조정: 인정이자 익금산입(대표이사면 상여 처분). 이자 약정이 있으면 (차) 미수수익 / (대) 이자수익 계상"),
    "A-2+": ("일반기업회계기준 제10장 문단 10.4(유형자산은 1년 넘게 사용할 것으로 예상되는 자산) [확인 2026-11-14 회계위키]",
             f"법인세법 시행령 제31조 제4항(거래단위 100만원 이하 즉시상각)·제6항(공구·가구·전기기구·가정용 기구·비품·개인용 컴퓨터 등은 "
             f"사용한 연도에 손비로 계상하면 손금) {CHK}",
             "(차) 비품(또는 해당 유형자산) / (대) 해당 비용 후 감가상각 — 회사가 소액·제6항 품목을 즉시 비용으로 처리하는 정책이면 정상(세법상으로도 손금)"),
    "A-3+": ("일반기업회계기준 제2장 문단 2.41~2.43(참고) [확인 2026-11-14 회계위키]", "관련 세법 조문 [규정 없음]",
             "거래처를 잘못 입력한 전표는 거래처를 고치고, 미리 받은·준 돈이면 선수금·선급금으로 대체"),
    "L-1": ("임대료 수익은 임대 기간에 걸쳐 인식(기간 경과) [원문 미확인]",
            "법인세법 시행령 제71조 제1항(임대료의 귀속사업연도) [확인 2026-11-13 국가법령정보센터]",
            "(차) 미수수익(또는 외상매출금) / (대) 임대료수입 — 받지 못한 달의 세금계산서 발행·임차인 퇴거 여부 확인"),
}
NAME = {"V-3": "매입세액 불공제 대상 공제", "T-3": "손금불산입 비용", "T-4": "가지급금 인정이자", "L-1": "임대료·관리비 매출 누락"}


def won(x):
    return f"{x:,.0f}"


def _code(v):
    s = re.sub(r"\.0$", "", str(v).strip())
    return s if s.isdigit() else ""


def _sheet(ledger, name, need):
    try:
        xl = pd.ExcelFile(ledger)
    except (OSError, ValueError):
        return None
    sh = next((s for s in xl.sheet_names if EC.nfc(s) == name), None)
    if not sh:
        return None
    try:
        return EC.read_sheet(xl, sh, need)
    except Exception:
        return None


def run_more(j, st, cfg, pre, ledger, prior, base_law, base_name, pre_verdict="결산정리 필요"):
    cands, notes, skipped, ok = [], [], [], []
    st = st or {}
    A, K, T = cfg["accounts"], cfg["keywords"], cfg["thresholds"]
    closing, opening, nature = st.get("closing", {}), st.get("opening", {}), st.get("nature", {})
    has_bal, cdate = st.get("has_bal", False), st.get("cdate", j["date"].max())
    cm = int(cdate.month)
    jy = j[j["date"] <= cdate]
    prior_keys = {(f["기준"], f["위치"]) for f in prior}

    def add(code, verdict, where, evidence, amount=None, law=None, name=None):
        if pre and verdict == "누락 의심" and code.startswith("B-"):
            verdict = pre_verdict
        acc, tax, fix = law or LAW.get(code) or base_law[code]
        cands.append({"기준": code, "오류 유형": name or NAME.get(code) or base_name[code], "판정": verdict, "위치": where,
                      "근거 데이터": evidence, "금액": None if amount is None else round(float(amount)),
                      "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})

    def is_exp(acc):
        # 계정과목 시트의 구분이 '제조원가' 등으로 와서 성격이 비어 있을 수 있음 → 자산·부채·자본·수익이 아니면 비용으로 봄
        return nature.get(acc, "") not in ("자산", "부채", "자본", "수익")

    vat_in = A.get("vat_input", ["부가세대급금"])
    vat_rows = jy[jy["account"].isin(vat_in) & (jy["debit"] > 0)]
    vat_by_v = vat_rows.groupby("voucher")["debit"].sum()

    # ── 기초잔액(계정코드·거래처 줄) ──
    ob = _sheet(ledger, "기초잔액", ["계정코드"])
    at = _sheet(ledger, "계정과목", ["계정코드"])
    open_code, open_partner, code_name = {}, {}, {}
    if at is not None:
        ncol = EC.find_col(at.columns, "계정과목")
        if ncol:
            code_name = {_code(c): EC.nfc(n) for c, n in zip(at["계정코드"], at[ncol]) if _code(c)}
    if ob is not None:
        dcol, ccol = EC.find_col(ob.columns, "차변"), EC.find_col(ob.columns, "대변")
        ncol, pcol = EC.find_col(ob.columns, "계정과목"), EC.find_col(ob.columns, "거래처")
        if dcol and ccol:
            for _, r in ob.iterrows():
                c, v = _code(r["계정코드"]), EC.money(r[dcol]) - EC.money(r[ccol])
                if c:
                    open_code[c] = open_code.get(c, 0) + v
                if ncol and pcol:
                    p = EC.nfc(r[pcol]) if pd.notna(r[pcol]) else ""
                    a = EC.nfc(r[ncol])
                    if p and p != "nan":
                        open_partner[(a, p)] = open_partner.get((a, p), 0) + v

    # ── B-1 자산별 감가상각 (계정코드가 있는 장부) ──
    if "account_code" in j.columns and code_name:
        jc = jy.assign(_c=jy["account_code"].map(_code))
        tang = set(A["tangible_assets"])
        excl = tuple(A.get("tangible_excluded", ["토지", "건설중인자산"]))
        acc_kw = A["accumulated_depreciation_keyword"]
        pairs = []
        for c, n in sorted(code_name.items(), key=lambda x: int(x[0])):
            if not (n in tang or any(n.endswith(t) for t in tang)) or n.startswith(excl):
                continue
            ac = str(int(c) + 1)
            if acc_kw not in code_name.get(ac, ""):
                continue
            g, ga = jc[jc["_c"] == c], jc[jc["_c"] == ac]
            close = open_code.get(c, 0) + g["debit"].sum() - g["credit"].sum()
            pairs.append((c, n, ac, close, float(ga["credit"].sum()), open_code.get(c, 0), g[g["debit"] > 0]))
        dep_done = [p for p in pairs if p[4] > 0]
        whole_b1 = any(f["기준"] == "B-1" and A["depreciation_expense"][0] in f["위치"] for f in prior)
        if dep_done and not whole_b1:
            for c, n, ac, close, dep, op, acq in pairs:
                if close <= 0.5 or dep > 0:
                    continue
                new_cm = abs(op) < 0.5 and not acq.empty and set(acq["date"].dt.month) == {cm}
                if new_cm:
                    continue   # 결산월에만 취득 — 사용 전일 수 있어 기존 B-1 예외와 같이 본다
                done = ", ".join(f"{n2}({c2})" for c2, n2, *_ in dep_done)
                ev = (f"{n}({c}) 기말 {won(close)}원인데 그 감가상각누계액({ac}) 당기 대변 0원 — 같은 해 {done}은 상각함"
                      + (f", 당기 취득 {won(acq['debit'].sum())}원 포함" if not acq.empty else ""))
                add("B-1", "누락 의심", f"감가상각누계액({ac}) — {n}", ev, close)

    # ── B-2 결산월 급여 없음 (미지급비용 잔액이 있어도) ──
    flagged = {f["위치"] for f in prior if f["기준"] == "B-2"}
    for acc in A["salary"]:
        rows = jy[(jy["account"] == acc) & (jy["debit"] > 0)]
        if rows.empty or acc in flagged:
            continue
        months = set(rows["date"].dt.month)
        early = len([m for m in months if m != cm])
        # 다음 달에 지급하며 지급일에 비용을 잡는 회사: 적요의 'N월 급여'가 지급월보다 한 달 앞서고, 결산월(N=12) 급여가 없음
        tags = [(int(m_.group(1)), d.month) for m_, d in ((re.search(r"(?<!\d)(\d{1,2})\s*월", str(x)), d) for x, d in zip(rows["memo"], rows["date"])) if m_]
        lag = [t for t, pm in tags if t == (pm - 2) % 12 + 1]
        if len(lag) >= T["recurring_min_months"] and cm not in {t for t, _ in tags} and cm in months:
            last = rows[rows["date"].dt.month == cm]["debit"].sum()
            add("B-2", "누락 의심", acc,
                f"{acc}를 매달 다음 달에 지급하며 지급일에 비용으로 잡음(적요 'N월 급여'가 지급월보다 한 달 앞선 달 {len(lag)}건) — "
                f"결산월({cm}월) 급여는 다음 해에 지급되므로 미지급비용으로 잡아야 하는데 없음(직전 달 급여 {won(last)}원 기준 추정)", last)
            continue
        if early >= T["recurring_min_months"] and cm not in months:
            avg = rows["debit"].sum() / early
            add("B-2", "누락 의심", acc,
                f"{acc}가 결산월 외 {early}개월 있는데 결산월({cm}월)만 없음 — 미지급비용 잔액이 있어도 그 결산월분 {acc} 비용이 장부에 없음 "
                f"(월평균 {won(avg)}원)", avg)

    # ── B-4 대손충당금 추가 설정 ──
    if has_bal and not any(f["기준"] == "B-4" and f["위치"] == "대손충당금" for f in prior):
        recv = [a for a in A["receivables"] if a in closing]
        allows = [a for a in closing if A["allowance_keyword"] in a]
        moved = jy[jy["account"].isin(allows)][["debit", "credit"]].to_numpy().sum()
        a_open = sum(abs(opening.get(a, 0)) for a in allows)
        r_open = sum(opening.get(a, 0) for a in recv)
        r_close = sum(closing.get(a, 0) for a in recv)
        if allows and moved == 0 and a_open > 0 and r_open > 0 and r_close > 0:
            rate = a_open / r_open
            need = rate * r_close - a_open
            if need >= T.get("allowance_topup_min", 0):
                add("B-4", "확인 필요", "대손충당금",
                    f"대손충당금 기초 {won(a_open)}원이 당기 증감 없이 그대로(기초 매출채권 대비 {rate:.1%}) — 매출채권 기초 {won(r_open)}원 → 기말 {won(r_close)}원. "
                    f"같은 설정률이면 추가 설정 추정 {won(need)}원(추정치 — 기말 채권의 연령·개별 회수 가능성으로 확정)", need)

    # ── L-1(장부만) 임차인별 임대료가 끊겼는데 보증금은 그대로 ──
    rent_acc = [a for a in set(jy["account"]) if "임대료" in a and nature.get(a, "수익") == "수익"]
    dep_acc = [a for a in set(jy["account"]) | {a for a, _ in open_partner} if "임대보증금" in a]
    if rent_acc and dep_acc and not any(f["기준"] == "L-1" for f in prior):
        rr = jy[jy["account"].isin(rent_acc) & (jy["credit"] > 0) & (jy["partner"] != "")]
        for p, g in rr.groupby("partner"):
            months = sorted(set(g["date"].dt.month))
            last = months[-1]
            if last >= cm or len(months) < 3:
                continue
            dg = jy[jy["account"].isin(dep_acc) & (jy["partner"] == p)]
            dep = sum(v for (a, q), v in open_partner.items() if a in dep_acc and q == p) + dg["debit"].sum() - dg["credit"].sum()
            if -dep <= 0.5 or dg["debit"].sum() > 0:
                continue   # 보증금이 없거나 돌려줌(퇴거) → 정상
            monthly = float(g[g["date"].dt.month == last]["credit"].sum())
            miss = cm - last
            add("L-1", "누락 의심", f"{g['account'].iloc[0]} ({p})",
                f"{p} 임대료가 {months[0]}~{last}월 매달 {won(monthly)}원 있다가 {last + 1}~{cm}월 {miss}개월 없음 — 그 임차인의 임대보증금 "
                f"{won(-dep)}원은 돌려준 기록 없이 그대로(계속 임대 중으로 보임). 추정 누락 {won(monthly * miss)}원", monthly * miss)

    # ── A-2 비용 처리한 자산성 지출 ──
    accts = set(K.get("asset_like_expense_accounts", [])) | {a for a in set(jy["account"]) if "소모품" in a}
    words = K.get("asset_like_memo", [])
    skip_re = r"수리|수선|점검|유지|보수|렌탈|대여|임차|토너|잉크|부품|청소|소모|리필"
    lim = T.get("small_asset_amount")
    a2_done = {re.sub(r"\s*\(.*", "", f["위치"]) for f in prior if f["기준"] == "A-2"}
    if lim and words:
        sub = jy[jy["account"].isin(accts) & (jy["debit"] > 0)]
        rep = sub.groupby(["account", "memo"])["date"].apply(lambda d: d.dt.month.nunique())
        told = set()
        for _, r in sub[sub["debit"] >= lim].iterrows():
            hit = [w for w in words if w in r["memo"]]
            if not hit or re.search(skip_re, r["memo"]) or f"전표 {r['voucher']}" in a2_done:
                continue
            if rep.get((r["account"], r["memo"]), 0) >= 3:   # 같은 적요로 여러 달 반복 구매 → 소모성 구입으로 봄
                if (r["account"], r["memo"]) not in told:
                    told.add((r["account"], r["memo"]))
                    ok.append({"기준": "A-2", "내용": f"{r['account']} 적요 '{r['memo']}' {rep[(r['account'], r['memo'])]}개월 반복",
                               "정상으로 본 이유": "같은 적요로 여러 달 반복 구입해 소모성 구입으로 봄(한 번에 큰 자산 취득이 아님)"})
                continue
            add("A-2", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
                f"{r['account']} {won(r['debit'])}원, 적요 '{r['memo']}' — {', '.join(hit)}는 1년 넘게 쓰는 자산일 수 있음. "
                f"세법은 이런 품목(시행령 제31조 제6항)을 사용 연도 비용으로 처리해도 손금으로 인정하므로, 회사의 자산 계상 기준으로 판단",
                r["debit"], law=LAW["A-2+"])

    # ── A-3 거래처별 반대 잔액 ──
    payables = [a for a in set(jy["account"]) | {a for a, _ in open_partner} if a in ("외상매입금", "미지급금", "지급어음")]
    targets = [(a, "자산") for a in A["receivables"] + ["미수금"]] + [(a, "부채") for a in payables]
    acc_flagged = {f["위치"] for f in prior if f["기준"] == "A-3"}
    minv = T.get("partner_reverse_min", 0)
    for acc, nat in targets:
        if acc in acc_flagged:
            continue
        g = jy[(jy["account"] == acc) & (jy["partner"] != "")]
        if g.empty:
            continue
        has_open = any(a == acc for a, _ in open_partner)
        if not has_open and abs(opening.get(acc, 0)) > 0.5:
            continue   # 기초잔액이 있는데 거래처별로 나뉘어 있지 않으면 거래처 잔액을 계산할 수 없음
        net = (g.groupby("partner")["debit"].sum() - g.groupby("partner")["credit"].sum()).to_dict()
        for (a, p), v in open_partner.items():
            if a == acc:
                net[p] = net.get(p, 0) + v
        sign = 1 if nat == "자산" else -1
        bad = sorted(((p, sign * v) for p, v in net.items() if sign * v < -minv), key=lambda x: x[1])
        if not bad:
            continue
        parts = []
        for p, v in bad[:5]:
            twin = [q for q, w in net.items() if q != p and abs(sign * w - abs(v)) <= 1]
            parts.append(f"{p} {won(v)}원" + (f"(같은 금액이 {twin[0]}에 남아 있음 — 거래처 잘못 입력 가능성)" if twin else ""))
        add("A-3", "확인 필요", f"{acc} (거래처별)",
            f"{nat} 계정인데 거래처 {len(bad)}곳의 잔액이 반대 방향: " + "; ".join(parts)
            + (f" 외 {len(bad) - 5}곳" if len(bad) > 5 else "") + " — 미리 받은·준 돈(선수금·선급금)인지, 거래처를 잘못 입력했는지 확인",
            sum(v for _, v in bad), law=LAW["A-3+"])

    # ── V-3 매입세액 불공제 대상 공제 ──
    ent = [a for a in set(jy["account"]) if any(w in a for w in K.get("entertainment_accounts", []))]
    ev_rows = jy[jy["account"].isin(ent) & (jy["debit"] > 0) & jy["voucher"].isin(vat_by_v.index)]
    for v, g in ev_rows.groupby("voucher"):
        if not v:
            continue
        add("V-3", "오류 의심", f"전표 {v} ({g['date'].iloc[0]:%Y-%m-%d}, {g['account'].iloc[0]})",
            f"{g['account'].iloc[0]} {won(g['debit'].sum())}원 전표에 부가세대급금 {won(vat_by_v[v])}원 — 기업업무추진비 관련 매입세액은 불공제",
            vat_by_v[v])
    # 복리후생비류로 처리했지만 적요상 거래처·발주처·고객 선물이고 부가세대급금이 있음 → 확인 필요
    welfare = A.get("welfare_like", [])
    gift = jy[jy["account"].isin(welfare) & (jy["debit"] > 0) & jy["voucher"].isin(vat_by_v.index)
              & jy["memo"].str.contains("거래처|발주처|고객|접대") & ~jy["voucher"].isin(ev_rows["voucher"])]
    for v, g in gift.groupby("voucher"):
        if not v:
            continue
        add("V-3", "확인 필요", f"전표 {v} ({g['date'].iloc[0]:%Y-%m-%d}, {g['account'].iloc[0]})",
            f"{g['account'].iloc[0]} {won(g['debit'].sum())}원 '{g['memo'].iloc[0]}'에 부가세대급금 {won(vat_by_v[v])}원 — 거래처 선물·접대면 "
            "기업업무추진비이고 그 매입세액은 불공제", vat_by_v[v])
    car_ok = K.get("car_vat_deductible", [])
    car_bad = K.get("passenger_car", [])
    car_acc = [a for a in set(jy["account"]) if "차량운반구" in a]
    lease = jy[(jy["debit"] > 0) & jy["memo"].str.contains("렌트|리스|렌탈") & jy["memo"].str.contains("|".join(car_bad) or "^$")]
    cars = pd.concat([jy[jy["account"].isin(car_acc) & (jy["debit"] > 0)], lease])
    for v, g in cars[cars["voucher"].isin(vat_by_v.index)].groupby("voucher"):
        text = " ".join(g["memo"]) + " " + " ".join(g["partner"])
        if not v or any(w in text for w in car_ok):
            continue
        sure = any(w in text for w in car_bad)
        add("V-3", "오류 의심" if sure else "확인 필요", f"전표 {v} ({g['date'].iloc[0]:%Y-%m-%d}, {g['account'].iloc[0]})",
            f"{g['account'].iloc[0]} {won(g['debit'].sum())}원 '{g['memo'].iloc[0]}'에 부가세대급금 {won(vat_by_v[v])}원 — "
            + ("승용차(개별소비세 과세 자동차)의 구입·임차 매입세액은 불공제" if sure else
               "적요에 화물·경차·승합(9인승 이상) 표시가 없음. 개별소비세 과세 승용차면 매입세액 불공제(차종 확인)"), vat_by_v[v])
    ex = K.get("exempt_goods", [])
    book = _sheet(ledger, "매입매출장", ["유형"])
    flagged_ex = False
    if book is not None:
        tcol, vcol = EC.find_col(book.columns, "유형"), next((c for c in book.columns if "부가세" in c or c == "세액"), None)
        if tcol and vcol:
            b = book[book[tcol].astype(str).str.contains("면세") & (book[vcol].map(EC.money) > 0)]
            if not b.empty:
                flagged_ex = True
                add("V-3", "오류 의심", f"매입매출장 면세 유형 {len(b)}건",
                    f"유형이 면세인데 부가세가 있는 줄 {len(b)}건, 부가세 합계 {won(b[vcol].map(EC.money).sum())}원 — 면세 매입에는 공제할 매입세액이 없음"
                    "(유형 오입력인지, 공급자가 잘못 발급했는지 확인)", b[vcol].map(EC.money).sum())
    if ex and not flagged_ex:
        exr = jy[jy["voucher"].isin(vat_by_v.index) & (jy["debit"] > 0) & ~jy["account"].isin(vat_in)
                 & jy["memo"].str.contains("|".join(map(re.escape, ex)))]
        exr = exr[~exr["memo"].str.contains("가공|조리|포장재|용기|기계|장비")]
        if not exr.empty:
            vs = list(dict.fromkeys(exr["voucher"]))
            tot = float(sum(vat_by_v[v] for v in vs))
            add("V-3", "확인 필요", f"전표 {', '.join(vs[:3])}" + (f" 외 {len(vs) - 3}건" if len(vs) > 3 else ""),
                f"적요가 면세 품목(미가공 식료품·도서 등)으로 보이는 매입 {len(vs)}건에 부가세대급금 합계 {won(tot)}원 — "
                f"예: '{exr['memo'].iloc[0]}'. 면세 품목이면 매입세액이 없어야 함(부가가치세법 제26조 {NOCHK})", tot)

    # ── T-3 손금불산입 비용 ──
    pw = K.get("penalty_words", [])
    if pw:
        pr = jy[(jy["debit"] > 0) & jy["account"].map(is_exp) & jy["memo"].str.contains("|".join(pw))]
        pr = pr[~pr["memo"].str.contains("환급|감면|취소")]
        for v, g in pr.groupby("voucher"):
            hit = [w for w in pw if any(w in m for m in g["memo"])]
            add("T-3", "세무 리스크 경고", f"전표 {v} ({g['date'].iloc[0]:%Y-%m-%d}, {g['account'].iloc[0]})",
                f"{g['account'].iloc[0]} {won(g['debit'].sum())}원, 적요 '{g['memo'].iloc[0]}' — {', '.join(hit)}는 손금불산입(기타사외유출)",
                g["debit"].sum())
    cw, climit = K.get("condolence_words", []), T.get("condolence_limit")
    if cw and climit:
        welfare = A.get("welfare_like", [])
        cr = jy[(jy["debit"] > climit) & jy["memo"].str.contains("|".join(cw))
                & (jy["account"].isin(ent) | (jy["account"].isin(welfare) & jy["memo"].str.contains("거래처|고객")))]
        for _, r in cr.iterrows():
            add("T-3", "세무 리스크 경고", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
                f"{r['account']} {won(r['debit'])}원, 적요 '{r['memo']}' — 거래처 경조사비가 {won(climit)}원을 넘음. "
                "적격증빙(세금계산서·카드 등)이 없으면 전액 손금불산입", r["debit"])
    ow, pw2 = K.get("owner_words", []), K.get("personal_words", [])
    if ow and pw2:
        mr = jy[(jy["debit"] > 0) & jy["account"].map(is_exp) & jy["memo"].str.contains("|".join(ow))
                & jy["memo"].str.contains("|".join(map(re.escape, pw2)))]
        for _, r in mr.iterrows():
            add("T-3", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
                f"{r['account']} {won(r['debit'])}원, 적요 '{r['memo']}' — 대표의 개인·가족 지출로 보임. 업무 관련이 아니면 손금불산입(상여)하고 "
                "장부는 가지급금으로 대체", r["debit"])

    # ── T-4 가지급금 인정이자 ──
    rate = T.get("deemed_interest_rate")
    loans = [a for a in set(jy["account"]) | set(closing) if a in K.get("owner_loan_accounts", [])]
    if rate and loans:
        y0 = pd.Timestamp(cdate.year, 1, 1)
        days = (cdate - y0).days + 1
        g = jy[jy["account"].isin(loans)].sort_values("date")
        bal0 = sum(opening.get(a, 0) for a in loans) if has_bal else 0.0
        if not has_bal:
            skipped.append({"기준": "T-4", "이유": "기초잔액이 없어 가지급금 평균 잔액을 계산하지 못함(당기 증감만으로 추정)"})
        daily = (g.groupby("date")["debit"].sum() - g.groupby("date")["credit"].sum()) if not g.empty else pd.Series(dtype=float)
        bal, last, area = bal0, y0, 0.0
        for d, chg in daily.items():
            d = max(d, y0)
            area += bal * (d - last).days
            bal, last = bal + chg, d
        area += bal * ((cdate - last).days + 1)
        avg = area / days
        if avg > 0 and bal > 0.5:
            est = avg * rate * days / 365
            who = sorted(set(g["partner"]) - {""}) or sorted({p for a, p in open_partner if a in loans})
            inc = jy[jy["account"].isin(K.get("interest_income_accounts", [])) & (jy["credit"] > 0)
                     & (jy["partner"].isin(who) | jy["memo"].str.contains("가지급|대여"))]["credit"].sum()
            if inc >= est:
                ok.append({"기준": "T-4", "내용": f"가지급금 평균 잔액 {won(avg)}원", "정상으로 본 이유":
                           f"관련 이자수익 {won(inc)}원이 당좌대출이자율 기준 인정이자 추정 {won(est)}원 이상"})
            else:
                add("T-4", "세무 리스크 경고", f"{', '.join(loans)}" + (f" ({', '.join(who[:3])})" if who else ""),
                    f"가지급금 기초 {won(bal0)}원 → 기말 {won(bal)}원, 일별 평균 잔액 {won(avg)}원 × 연 {rate:.1%}(당좌대출이자율) × {days}/365 = "
                    f"인정이자 추정 {won(est)}원, 장부의 관련 이자수익 {won(inc)}원 — 차이 {won(est - inc)}원 익금산입 대상일 수 있음 "
                    "(추정치 — 가중평균차입이자율이 원칙이라 차입금이 있으면 그 이율로 다시 계산, 특수관계인 여부 확인)", est - inc)
    return cands, notes, skipped, ok
