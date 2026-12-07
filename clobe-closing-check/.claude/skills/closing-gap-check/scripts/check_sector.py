"""건설·임대 업종 점검과 공통 보강(스킬 v4.4 후보). check_ledger.py의 결과 위에 덧붙인다.

왜 만들었나(2026-11-30): 클로브 추가 5사 중 해든누리홀딩스(임대)에서 확인된 오류 32건 중 스킬이 13건(41%)만 찾았다
(standards-check 비교 보고서). 처음 보는 회사에서 놓친 것을 규칙으로 옮긴다. v4.3(check_industry.py)이 남겨 둔 건설업 기준도 여기서 만든다.

업종 규칙(장부 신호로 켜고, 업종은 '업종 핵심' 표시와 체크리스트에만 쓴다 — v4.3 원칙과 같음)
- C-1 준공 현장 매출 누락: 공사현장 관리대장에서 준공인데 청구가 없거나, 발주처별 청구액보다 장부 공사수익이 적음
- C-2 시공 중 현장 수익 인식: 결산일에 시공 중인 현장 — 공사진행률로 수익·미청구공사(초과청구공사) 계상 필요
- L-1 임대료·관리비 매출 누락: 임대현황표의 임차인별 월 임대료·관리비 × 임대 개월 > 장부 임대 매출
- L-2 간주임대료: 임대보증금이 있는데 장부·증빙에 간주임대료 부가세 처리가 없음
공통 보강
- A-1 보정: 같은 날 같은 금액이라도 두 전표의 상대 거래처가 다르면 중복이 아님(예외로 옮김)
- A-2 확장: 수선비가 아닌 비용 계정(수수료·관리비 등)에 600만원 이상 공사·인테리어·설치·교체 → 자본적 지출 여부
- A-4 기본 사전: 대손상각비에 용역·청소, 관리비·수수료에 차량 렌트, 복리후생비에 주유 등 계정–적요 불일치
- B-2 보강: 대출을 갈아타 대출처별 이자 개월 수가 적어도, 결산월에 이자를 낸 대출처는 경과 이자를 본다
- T-2 확장: 승용차 렌트·리스료 → 업무용승용차 관련비용(운행기록·전용보험·감가상각비 상당액 한도)
- X-4 거래처원장 대조: 위하고 거래처별잔액 파일과 장부로 계산한 거래처 잔액이 다름
"""
import re
from collections import defaultdict
from pathlib import Path

import pandas as pd

OK_W = "[확인 2026-11-30 회계위키]"
LAW = {
    "C-1": ("건설형 공사계약은 진행기준으로 수익 인식, 공사가 끝나면 남은 수익을 모두 인식 16.18 [원문 미확인]",
            "작업진행률에 따른 손익 귀속 법인세법 시행령 제69조 제1항 [원문 미확인] / 부가가치세 공급시기(완성도기준·중간지급조건부) 부가가치세법 시행령 제29조 [원문 미확인]",
            "준공 현장의 남은 도급액을 공사수익으로 인식하고 세금계산서 발급 여부 확인: (차) 공사미수금 / (대) 공사수입금·부가세예수금"),
    "C-2": ("건설형 공사계약은 결산일 현재 공사진행률로 수익 인식, 누적 수익 > 누적 청구면 미청구공사(자산), 반대면 초과청구공사(부채) 16.18·16.22 [원문 미확인]",
            "작업진행률 기준 손익 귀속 법인세법 시행령 제69조 제1항 [원문 미확인]",
            "현장별 총예정원가·누적 발생원가로 진행률을 구해 (차) 미청구공사 / (대) 공사수입금 또는 (차) 공사선수금 / (대) 공사수입금·초과청구공사"),
    "L-1": ("임대료 수익은 임대 기간에 걸쳐 인식(기간 경과) 16.11 [원문 미확인]",
            "임대료 손익 귀속(계약상 지급일 또는 기간 경과) 법인세법 시행령 제71조 제1항 [확인 2026-11-13 국가법령정보센터] / 부동산 임대용역 공급시기 부가가치세법 시행령 제29조 [원문 미확인]",
            "빠진 달의 임대료·관리비 입력: (차) 외상매출금(임차인) / (대) 임대료수입·관리비수입·부가세예수금 — 세금계산서 발급 여부도 확인"),
    "L-2": ("회계상 처리 없음(부가세만) [규정 없음]",
            "임대보증금 간주임대료 과세표준 부가가치세법 제29조 제10항 제1호, 시행령 제65조(정기예금이자율) [원문 미확인]",
            "과세기간별 간주임대료 = 보증금 × 일수 × 정기예금이자율 ÷ 365 계산 → 부가세 신고서 과세표준에 포함(누락이면 수정신고), (차) 세금과공과 / (대) 부가세예수금(임대인 부담 시)"),
    "A-1": ("중복 입력을 직접 정한 회계기준 문단 [규정 없음]", "이중 계상 시 과다 손금 — 직접 조문 [규정 없음]", "중복 전표 취소"),
    "A-2": ("자산의 내용연수를 늘리거나 가치를 높이는 지출은 자산(자본적 지출) 10.14·10.16 [확인 2026-11-19 회계위키]",
            "자본적 지출 법인세법 시행령 제31조 제2항, 600만원 미만 즉시상각 특례 제31조 제3항 [원문 미확인]",
            "자본적 지출이면 (차) 건물·시설장치 등 / (대) 해당 비용 계정 — 사용 시작부터 감가상각"),
    "A-4": ("계정 분류는 거래 실질에 따름 [규정 없음]", "분류만 바뀌면 과세소득은 같음(기업업무추진비·업무용승용차 관련비용은 한도 계산이 달라짐) [규정 없음]",
            "거래 실질에 맞는 계정으로 대체: (차) 맞는 계정 / (대) 잘못 쓴 계정"),
    "B-2": ("발생주의: 기간이 지난 이자는 지급하지 않았어도 비용 22.? [원문 미확인]",
            "법인세법 제40조 제1항(손익 귀속) [확인 2026-11-13 국가법령정보센터]",
            "(차) 이자비용 / (대) 미지급비용 — 마지막 이자 지급일 다음 날 ~ 결산일 경과분"),
    "T-2": ("회계는 렌트·리스료를 비용으로 처리 [규정 없음 — 회사 정책]",
            "업무용승용차 관련비용(임차료 포함) 법인세법 제27조의2, 시행령 제50조의2(운행기록·전용보험, 감가상각비 상당액 연 800만원 한도) [확인 2026-11-28 국가법령정보센터]",
            "세무조정: 운행기록부·업무전용자동차보험 확인, 렌트·리스료 중 감가상각비 상당액이 연 800만원을 넘으면 손금불산입(이월) — 업무용승용차 관련비용 명세서 제출"),
    "X-4": ("장부와 보조원장은 같아야 함 [규정 없음 — 실무]", "관련 조문 [규정 없음]",
            "차이가 난 거래처의 전표를 찾아 거래처·금액을 바로잡음(거래처 오기면 (차)/(대) 거래처만 바꾸는 대체 전표)"),
}
NAME = {"C-1": "준공 현장 공사수익 누락", "C-2": "시공 중 현장 수익 인식(진행기준)", "L-1": "임대료·관리비 매출 누락",
        "L-2": "간주임대료 부가세 확인", "A-1": "중복 입력", "A-2": "계정과목 분류 오류", "A-4": "계정과목–적요 불일치",
        "B-2": "미지급비용 미계상", "T-2": "업무용승용차 감가상각 한도", "X-4": "거래처 오기·거래처원장 잔액 불일치"}
RULE_IND = {"C-1": "건설", "C-2": "건설", "L-1": "임대", "L-2": "임대"}
CHECK = {
    "건설": [("준공 현장 공사수익·세금계산서(C-1)", "C-1"), ("시공 중 현장 진행률·미청구·초과청구공사(C-2)", "C-2"),
             ("하도급·외주비 미지급, 기성 선수금 정리(B-16)", "B-16"), ("현장 인건비는 공사원가(E-2)", "E-2"), ("하자보수충당부채", None)],
    "임대": [("임차인별 임대료·관리비 매출(C 임대현황표 대조, L-1)", "L-1"), ("간주임대료 부가세(L-2)", "L-2"),
             ("건물 감가상각(B-1)", "B-1"), ("임대료 미수·선수(기간 귀속)", None), ("특수관계자 임대료(시가)·세금계산서", None)],
}


def won(x):
    return f"{x:,.0f}"


def nfc(s):
    import unicodedata
    return unicodedata.normalize("NFC", "" if s is None else str(s))


def key(s):
    """거래처 이름 비교용: (주)·주식회사·공백·점 빼기"""
    return re.sub(r"\(주\)|㈜|주식회사|\(유\)|\(개인\)|\s|\.", "", nfc(s))


def read_table(path, must):
    """머리 행이 몇 줄 아래에 있는 엑셀(제목·작성일 줄)을 읽는다. must의 열 이름이 모두 있는 첫 행을 머리로 본다."""
    try:
        xl = pd.ExcelFile(path)
    except Exception:
        return None
    for sh in xl.sheet_names:
        raw = pd.read_excel(xl, sh, header=None, dtype=object)
        for i in range(min(15, len(raw))):
            vals = [nfc(v).strip() for v in raw.iloc[i].values]
            if all(any(m in v for v in vals) for m in must):
                df = raw.iloc[i + 1:].copy()
                df.columns = vals
                return df.dropna(how="all")
    return None


def col(df, *words):
    for w in words:
        for c in df.columns:
            if w in c:
                return c
    return None


def num(v):
    try:
        return float(str(v).replace(",", "")) if str(v).strip() not in ("", "nan", "None", "NaT") else 0.0
    except ValueError:
        return 0.0


def run_sector(j, st, cfg, pre, ledger, evidence_dir, info, res):
    out, notes, skipped, ok = [], [], [], []
    A, K, T = cfg["accounts"], cfg["keywords"], cfg["thresholds"]
    closing, opening, nature, has_bal, cdate = st["closing"], st["opening"], st["nature"], st["has_bal"], st["cdate"]
    y, cm = cdate.year, cdate.month
    jy = j[j["date"].dt.year == y]
    accts = set(j["account"]) | set(nature)
    memo = j["memo"].fillna("").astype(str)
    cands = res["후보"]
    flagged = {(c["기준"], c["위치"]) for c in cands}

    # ── 업종: 고른 것·회사 정보 + 장부 신호(건설·임대) ──
    inds = list(res.get("업종") or [])
    raw = " ".join(str(info.get(k, "")) for k in ("업종", "업태/종목", "업태", "종목")) if info else ""
    if "기타 업종" in res:   # v4.4: 사용자가 '기타'를 고르면 건설·임대도 추정하지 않음(규칙은 장부·증빙 신호로 그대로 점검)
        raw = ""
    rev_acc = {a for a in accts if nature.get(a) == "수익"}
    added = []
    if "기타 업종" not in res and (re.search(r"건설|공사|인테리어|실내건축", raw) or any(re.search(r"공사수입|공사수익|공사미수|공사선수|미청구공사", a) for a in accts)) and "건설" not in inds:
        inds.append("건설")
        added.append("건설: " + ("회사 정보" if re.search(r"건설|공사|인테리어|실내건축", raw) else "공사수입·공사미수·공사선수 계정"))
    if "기타 업종" not in res and (re.search(r"임대|부동산", raw) or any(re.search(r"임대료수입|임대수입|임대수익|관리비수입", a) for a in rev_acc | accts)) and "임대" not in inds:
        inds.append("임대")
        added.append("임대: " + ("회사 정보" if re.search(r"임대|부동산", raw) else "임대료수입·관리비수입 계정"))

    def add(code, verdict, where, evidence, amount=None):
        acc, tax, fix = LAW[code]
        ind = RULE_IND.get(code)
        f = {"기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where, "근거 데이터": evidence,
             "금액": None if amount is None else round(float(amount)), "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix}
        if ind:
            f.update({"업종": ind, "업종 핵심": ind in inds})
        out.append(f)

    # ── C-1·C-2 공사현장 관리대장 ──
    site_files = []
    if evidence_dir:
        site_files = [f for f in Path(evidence_dir).iterdir() if f.suffix.lower() in (".xlsx", ".xls") and re.search(r"공사현장|현장.*관리대장|현장목록", nfc(f.name))]
    con_rev = [a for a in accts if re.search(r"공사수입|공사수익|공사매출", a)]
    if site_files:
        g = read_table(site_files[0], ["현장명", "발주처", "상태"])
        if g is None:
            skipped.append({"기준": "C-1", "이유": f"{nfc(site_files[0].name)}에서 현장명·발주처·상태 머리 행을 찾지 못함"})
        else:
            c_amt = col(g, "변경 도급액")
            c_base = col(g, "도급액")
            c_prev, c_now = col(g, "전기 청구"), col(g, "당기 청구")
            c_st, c_who, c_name = col(g, "상태"), col(g, "발주처"), col(g, "현장명")
            c_done = col(g, "실제 준공")
            led = jy[jy["account"].isin(con_rev)]
            led_by = defaultdict(float)
            for p, v in zip(led["partner"], led["credit"] - led["debit"]):
                led_by[key(p)] += v
            claim_by = defaultdict(float)
            for _, r in g.iterrows():
                claim_by[key(r[c_who])] += num(r[c_now]) if c_now else 0
            for _, r in g.iterrows():
                stt = nfc(r[c_st])
                cont = num(r[c_amt]) if c_amt and num(r[c_amt]) else num(r[c_base])
                prev = num(r[c_prev]) if c_prev else 0
                now = num(r[c_now]) if c_now else 0
                left = cont - prev - now
                who, name = nfc(r[c_who]), nfc(r[c_name])
                if "준공" in stt and now <= 0 and cont - prev > 0:
                    got = led_by.get(key(who), 0) - claim_by.get(key(who), 0)
                    add("C-1", "누락 의심", f"{name} ({who})",
                        f"관리대장 상태 '준공'(실제 준공 {nfc(r[c_done])[:10] if c_done else '?'}), 도급액 {won(cont)}원 · 전기 청구 {won(prev)}원인데 당기 청구 0원 — "
                        f"남은 {won(cont - prev)}원의 공사수익·세금계산서가 없음" + (f" (장부의 이 발주처 공사수익이 관리대장 청구보다 {won(got)}원 많음 — 다른 현장 몫인지 확인)" if got > 0.5 else ""),
                        cont - prev)
                elif "준공" in stt and left > max(1000, cont * 0.01):
                    add("C-1", "확인 필요", f"{name} ({who})",
                        f"준공 현장인데 도급액 {won(cont)}원 중 청구 {won(prev + now)}원 — 남은 {won(left)}원(변경 계약·감액 여부 확인)", left)
                elif re.search(r"시공|진행|공사중", stt):
                    pre_bal = 0.0
                    adv = [a for a in accts if "선수금" in a]
                    if adv:
                        pa = j[j["account"].isin(adv) & (j["partner"].map(key) == key(who))]
                        pre_bal = float(pa["credit"].sum() - pa["debit"].sum())
                    add("C-2", "결산정리 필요" if pre else "누락 의심", f"{name} ({who})",
                        f"결산일 현재 시공 중, 도급액 {won(cont)}원, 청구 {won(prev + now)}원" + (f", 장부 선수금 잔액 {won(pre_bal)}원" if adv else "") +
                        " — 결산일까지의 공사진행률(누적 발생원가 ÷ 총예정원가)로 공사수익을 잡고, 청구·선수금과의 차이를 미청구공사·초과청구공사로 정리", None)
            # 발주처 합계: 관리대장 청구 > 장부 공사수익
            for k2, cl in claim_by.items():
                lb = led_by.get(k2, 0)
                if cl - lb > max(10000, cl * 0.01):
                    who = next((nfc(x) for x in g[c_who] if key(x) == k2), k2)
                    if any(c["기준"] == "C-1" and who in c["위치"] for c in out):
                        continue
                    add("C-1", "누락 의심", f"발주처 {who}",
                        f"관리대장 당기 청구액(공급가) {won(cl)}원 > 장부 공사수익 {won(lb)}원 — 차이 {won(cl - lb)}원의 청구분이 장부에 없음", cl - lb)
    elif "건설" in inds and con_rev:
        skipped.append({"기준": "C-1·C-2", "이유": "증빙 폴더에 공사현장 관리대장(현장명·발주처·도급액·청구액·상태)이 없어 현장별 수익 인식을 보지 못함"})

    # ── L-1·L-2 임대현황표 ──
    lease_files = []
    if evidence_dir:
        lease_files = [f for f in Path(evidence_dir).iterdir() if f.suffix.lower() in (".xlsx", ".xls") and re.search(r"임대현황|임대차|임차인", nfc(f.name))]
    rent_acc = [a for a in accts if re.search(r"임대료수입|임대수입|임대수익|임대료매출|관리비수입|관리비수익", a)]
    deposits = [a for a in accts if re.search(r"임대보증금", a)]
    if lease_files:
        L = read_table(lease_files[0], ["임차인", "보증금"])
        if L is None:
            skipped.append({"기준": "L-1", "이유": f"{nfc(lease_files[0].name)}에서 임차인·보증금 머리 행을 찾지 못함"})
        else:
            c_who, c_rent, c_mgmt = col(L, "임차인"), col(L, "임대료"), col(L, "관리비")
            c_in, c_st, c_room = col(L, "입주"), col(L, "상태"), col(L, "층")
            led = jy[jy["account"].isin(rent_acc)]
            led_by = defaultdict(float)
            led_mon = defaultdict(set)
            for _, r in led.iterrows():
                led_by[key(r["partner"])] += r["credit"] - r["debit"]
                if r["credit"] > 0:
                    led_mon[key(r["partner"])].add(r["date"].month)
            parts = set(led_by)
            short_total = 0.0
            for _, r in L.iterrows():
                who = nfc(r[c_who]).strip()
                if not who or who in ("nan",):
                    continue
                stt = nfc(r[c_st]) if c_st else ""
                if re.search(r"공실", stt):
                    continue
                start = pd.to_datetime(nfc(r[c_in])[:10], errors="coerce") if c_in else pd.NaT
                m1 = start.month if pd.notna(start) and start.year == y else (1 if pd.isna(start) or start.year < y else 13)
                end = pd.to_datetime((re.search(r"20\d\d-\d\d-\d\d", stt) or [None])[0], errors="coerce") if re.search(r"퇴거|해지|만료", stt) else pd.NaT
                m2 = end.month if pd.notna(end) and end.year == y else cm
                months = [m for m in range(m1, m2 + 1)]
                if not months:
                    continue
                monthly = num(r[c_rent]) + (num(r[c_mgmt]) if c_mgmt else 0)
                expect = monthly * len(months)
                k2 = key(who)
                hit = [p for p in parts if p and (p == k2 or (len(k2) >= 3 and (k2 in p or p in k2)))]
                anywhere = k2 and len(k2) >= 3 and j["partner"].map(key).str.contains(re.escape(k2)).any()
                if not hit and anywhere:
                    hit = [k2]
                    led_by.setdefault(k2, 0.0)
                    led_mon.setdefault(k2, set())
                if not hit:
                    if expect > 0:
                        notes.append(f"임대현황표 임차인 '{who}'({nfc(r[c_room]) if c_room else ''})를 장부 임대 매출 거래처에서 찾지 못해 L-1 대조에서 뺌 — 거래처 이름 확인")
                    continue
                got = sum(led_by[p] for p in hit)
                gotm = set().union(*[led_mon[p] for p in hit])
                miss = [m for m in months if m not in gotm]
                gap = expect - got
                if gap > max(10000, monthly * 0.5):
                    short_total += gap
                    free = bool(miss) and pd.notna(start) and start.year == y and miss == months[:len(miss)] and len(miss) <= 3 and len(miss) < len(months)
                    add("L-1", "확인 필요" if free else "누락 의심", f"{who} ({nfc(r[c_room]) if c_room else ''})",
                        f"임대현황표 월 임대료+관리비 {won(monthly)}원 × {len(months)}개월({months[0]}~{months[-1]}월) = {won(expect)}원인데 장부 임대 매출 {won(got)}원 — "
                        f"차이 {won(gap)}원" + (f", 매출이 없는 달 {', '.join(f'{m}월' for m in miss)}" if miss else "") +
                        (" (퇴거 정산금을 잡이익으로 처리하지 않았는지도 확인)" if re.search(r"퇴거", stt) else "") +
                        (" — 입주 직후 달만 빠져 무상 임대 기간(렌트프리) 약정인지 계약서로 확인" if free else ""), gap)
                elif gap < -max(10000, monthly * 0.5):
                    ok.append({"기준": "L-1", "내용": f"{who} 장부 임대 매출 {won(got)}원 > 임대현황표 기대 {won(expect)}원",
                               "정상으로 본 이유": "장부가 더 큼(관리비 실비·연체료 등) — 매출 누락은 아님"})
            if short_total == 0 and len(L):
                ok.append({"기준": "L-1", "내용": f"임대현황표 임차인 {len(L)}곳", "정상으로 본 이유": "임차인별 임대료·관리비가 장부 임대 매출과 맞음"})
            dep_sum = sum(num(v) for v in L[col(L, "보증금")])
            if dep_sum > 0:
                vat_note = memo.str.contains("간주임대료")
                if vat_note.any():
                    ok.append({"기준": "L-2", "내용": f"보증금 합계 {won(dep_sum)}원", "정상으로 본 이유": "장부 적요에 간주임대료 처리가 있음"})
                else:
                    add("L-2", "세무 리스크 경고", "임대보증금",
                        f"임대현황표 보증금 합계 {won(dep_sum)}원인데 장부에 간주임대료(부가세) 처리가 없음 — 과세기간별 간주임대료를 계산해 부가세 신고서 과세표준에 넣었는지 확인", None)
    elif "임대" in inds and rent_acc:
        skipped.append({"기준": "L-1", "이유": "증빙 폴더에 임대현황표(임차인·보증금·월 임대료·관리비)가 없어 임차인별 매출을 대사하지 못함"})
        if deposits and has_bal and abs(closing.get(deposits[0], 0)) > 0 and not memo.str.contains("간주임대료").any():
            add("L-2", "세무 리스크 경고", deposits[0], f"임대보증금 기말 {won(abs(closing.get(deposits[0], 0)))}원인데 간주임대료 처리 흔적이 없음 — 부가세 신고 확인", None)

    # ── A-1 보정: 두 전표의 상대 거래처가 다르면 중복 아님 ──
    # v4.13: 예금·현금 줄의 거래처(은행 이름)와 금융기관 이름은 빼고 본다 — 통장 줄의 '기업은행'이 겹쳐 서로 다른 발주처 입금을
    # 중복으로 보던 오탐(블라인드 2). 적요의 매장·호실·현장 표시(강남점/판교점, 201호/202호)가 서로 다르면 두 거래로 봄
    fin = tuple(K.get("financial_partner", [])) + ("은행", "카드")
    cash_acc = re.compile(r"보통예금|당좌예금|정기예금|외화예금|현금|예금")
    pv, mv = defaultdict(set), defaultdict(set)
    for v, a_, p, mm in zip(j["voucher"], j["account"], j["partner"], j["memo"]):
        if str(p).strip() and not cash_acc.search(str(a_)) and not any(w in str(p) for w in fin):
            pv[v].add(key(p))
        mv[v] |= set(re.findall(r"[가-힣A-Za-z0-9]+(?:지점|호점|매장|현장|공장|점|호실)(?![가-힣])|\d+\s*(?:호|층)(?![가-힣])", str(mm)))
        # v4.15: 괄호 안 현장·고객 이름('(미소치과의원)')도 표시로 봄 — 숫자·금액·건수만 있는 괄호는 뺌(블라인드 4 E04)
        mv[v] |= {t.strip() for t in re.findall(r"\(([^()]{2,30})\)", str(mm))
                  if re.search(r"[가-힣A-Za-z]{2,}", re.sub(r"세금계산서|계산서|\d+\s*건|\d", "", t))}
    # v4.15: 대금 지급·회수 쌍은 그 거래처에 같은 금액의 채무·채권 발생이 2건 이상 앞서 있으면 두 건을 각각 정산한 것(블라인드 4 E03·E05·E01)
    invoices = None
    if evidence_dir:
        try:
            from check_evidence import read_invoices
            invoices = [x for x in (read_invoices(evidence_dir, "매출"), read_invoices(evidence_dir, "매입")) if x is not None]
            invoices = pd.concat(invoices, ignore_index=True) if invoices else None
        except Exception:
            invoices = None

    def two_sources(v1, v2):
        """두 전표가 서로 다른 원천(세금계산서·채권채무 발생) 두 건에 대응하면 그 이유를 돌려줌."""
        rows = j[j["voucher"].isin([v1, v2])]
        if rows.empty:
            return None
        d0, p = rows["date"].min(), next((x for x in rows["partner"] if str(x).strip()), "")
        if not p:
            return None
        amt = float(rows["debit"].max())
        # ① 대금 지급(외상매입금 차변)·회수(보통예금 차변 + 외상매출금 대변): 앞선 90일 안의 같은 금액 발생 건수
        pay = rows[rows["account"].isin(["외상매입금", "미지급금"]) & (rows["debit"] > 0)]
        rec = rows[rows["account"].isin(["외상매출금"]) & (rows["credit"] > 0)]
        if not pay.empty or not rec.empty:
            acc_ = (pay if not pay.empty else rec)["account"].iloc[0]
            a_ = float((pay["debit"] if not pay.empty else rec["credit"]).iloc[0])
            side = "credit" if not pay.empty else "debit"
            src = j[(j["account"] == acc_) & (j["partner"] == p) & (j[side].sub(a_).abs() < 1)
                    & (j["date"] <= d0) & (j["date"] >= d0 - pd.Timedelta(days=90))]
            if src["voucher"].nunique() >= 2:
                return f"같은 거래처의 같은 금액 {acc_} 발생이 앞선 90일 안에 {src['voucher'].nunique()}건 — 각각을 정산한 두 거래"
        # ② 홈택스 세금계산서 목록에 그 거래처·금액(합계 또는 공급가액)의 계산서가 날짜 ±5일 안에 2건 이상
        if invoices is not None and len(invoices):
            k = key(p)
            near = invoices[(invoices["date"] >= d0 - pd.Timedelta(days=5)) & (invoices["date"] <= d0 + pd.Timedelta(days=5))
                            & invoices["name"].map(lambda s: bool(k) and (key(s) == k or (len(k) >= 3 and (k in key(s) or key(s) in k))))]
            hit = near[((near["amt"] + near["tax"]).sub(amt).abs() < 1) | (near["amt"].sub(amt).abs() < 1)
                       | ((near["amt"] + near["tax"]).isin(rows["credit"].tolist()))]
            if hit["no"].nunique() >= 2:
                return f"홈택스 세금계산서 목록에 그 거래처·금액의 계산서가 {hit['no'].nunique()}건(승인번호가 다름) — 두 거래"
        return None

    keep = []
    for c in cands:
        if c["기준"] == "A-1":
            m = re.match(r"전표 (\S+), (\S+)$", c["위치"])
            if m:
                why = two_sources(m.group(1), m.group(2))
                if why:
                    ok.append({"기준": "A-1", "내용": f"{c['위치']} — {c['근거 데이터']}", "정상으로 본 이유": f"같은 금액이지만 {why}"})
                    continue
                a1, a2 = pv.get(m.group(1), set()), pv.get(m.group(2), set())
                t1, t2 = mv.get(m.group(1), set()), mv.get(m.group(2), set())
                if a1 and a2 and not (a1 & a2):
                    ok.append({"기준": "A-1", "내용": f"{c['위치']} — {c['근거 데이터']}",
                               "정상으로 본 이유": f"같은 날 같은 금액이지만 상대 거래처가 다름({', '.join(sorted(a1))} / {', '.join(sorted(a2))}) — 두 거래"})
                    continue
                if t1 and t2 and t1 != t2 and (t1 - t2) and (t2 - t1):
                    ok.append({"기준": "A-1", "내용": f"{c['위치']} — {c['근거 데이터']}",
                               "정상으로 본 이유": f"같은 날 같은 금액이지만 적요의 매장·호실·현장 표시가 다름({', '.join(sorted(t1))} / {', '.join(sorted(t2))}) — 두 거래"})
                    continue
        keep.append(c)
    removed = len(cands) - len(keep)
    cands[:] = keep
    if removed:
        notes.append(f"A-1 보정(v4.4): 상대 거래처가 서로 다른 같은 금액 전표 {removed}쌍은 중복이 아니라 정상으로 옮김")

    # ── A-2 확장: 수선비 밖 비용 계정의 큰 공사·설치 ──
    big = T.get("repair_amount", 6_000_000)
    work = r"인테리어|리모델링|공사|설치|교체|증설|개보수|보수공사|철거|방수|승강기|엘리베이터|냉난방|간판"
    exp_acc = {a for a, n in nature.items() if n == "비용"} if has_bal else set()
    skip_acc = set(A.get("repair_expense", [])) | {a for a in accts if re.search(r"원가|공사비|외주공사|원재료|노무비|감가상각|급여|임금|세금", a)}
    if "account_code" in j.columns:
        cost6 = set(j[j["account_code"].astype(str).str.match(r"[5-7]\d")]["account"])
        skip_acc |= cost6
    x = jy[jy["account"].isin(exp_acc - skip_acc) & (jy["debit"] >= big) & memo.loc[jy.index].str.contains(work)]
    for _, r in x.iterrows():
        add("A-2", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
            f"{r['account']} {won(r['debit'])}원, 적요 '{r['memo']}' — 공사·설치·교체로 {won(big)}원 이상: 건물·시설장치 등 자본적 지출이면 자산으로 처리", r["debit"])

    # ── A-4 기본 사전(--extra의 A-4와 겹치지 않는 것) ──
    rules = [
        (r"^대손상각비", r"용역|청소|관리|수리|위탁|수수료", "대손상각비는 채권을 못 받게 된 손실만 — 용역 대가면 지급수수료·외주용역비 등"),
        (r"관리비|수선비|수수료|지급수수료", r"렌트|리스|렌탈.*차|차량", "차량 렌트·리스료는 지급임차료·차량유지비(업무용승용차 관련비용) — 한도 계산 대상"),
        (r"^수수료비용|^지급수수료", r"시설관리|경비용역|청소용역", "건물 관리 용역이면 건물관리비·외주용역비(업종 원가 구분 확인)"),
        (r"복리후생비|소모품비|여비교통비", r"주유|유류|기름값|하이패스|통행료", "차량 유류·통행료는 차량유지비(업무용승용차 관련비용)"),
        (r"^잡이익|^잡수입", r"임대료|관리비|보증금.*정산|퇴거|원상복구", "임대료·관리비·퇴거 정산금은 임대 매출(부가세 과세) — 잡이익이면 매출·부가세 누락"),
    ]
    seen = {c["위치"] for c in cands if c["기준"] == "A-4"}
    used = set()
    for acc_pat, memo_pat, why in rules:
        xx = jy[jy["account"].str.contains(acc_pat) & memo.loc[jy.index].str.contains(memo_pat) & ((jy["debit"] > 0) | (jy["credit"] > 0))]
        xx = xx[~xx.index.isin(used)]
        if nature:
            xx = xx[xx["account"].map(lambda a: nature.get(a, "비용") in ("비용", "수익")).astype(bool)]
        used |= set(xx.index)
        for acc, g in xx.groupby("account"):
            amt = float((g["debit"] + g["credit"]).sum())
            ex = g["memo"].drop_duplicates().head(3).tolist()
            vs = g["voucher"].tolist()
            where = (f"전표 {vs[0]} ({g['date'].iloc[0]:%Y-%m-%d}, {acc})" if len(g) == 1 else f"{acc} {len(g)}건 (전표 {vs[0]} 등)")
            if where in seen:
                continue
            add("A-4", "누락 의심" if acc_pat.startswith(r"^잡이익") else "확인 필요", where,
                f"{acc} {len(g)}건 {won(amt)}원({g['date'].min():%m-%d}~{g['date'].max():%m-%d}), 적요 예: {', '.join(ex)} — {why}", amt)

    # ── B-2 보강: 대출처별 개월 수가 적어도 결산월에 이자를 냈으면 경과 이자 ──
    accrued = sum(abs(closing.get(a, 0)) for a in A.get("accrued_expenses", ["미지급비용"])) if has_bal else None
    borrow = sum(abs(closing.get(a, 0)) for a in A.get("borrowings", [])) if has_bal else 0
    done_b2 = {c["위치"] for c in cands if c["기준"] == "B-2"}
    if has_bal and borrow > 0 and accrued == 0 and not any(w == "이자비용" for w in done_b2):
        rows = jy[jy["account"].isin(A.get("interest_expense", ["이자비용"])) & (jy["debit"] > 0)]
        who = rows["partner"].where(rows["partner"] != "", "거래처 없음")
        for p, g in rows.groupby(who):
            if f"이자비용 ({p})" in done_b2:
                continue
            g_cm = g[g["date"].dt.month == cm]
            if g_cm.empty or g["date"].dt.month.nunique() >= T.get("recurring_min_months", 10):
                continue   # 10개월 이상은 check_ledger.py가 이미 봄
            last = g_cm["date"].max()
            gap = (cdate - last).days
            if gap <= T.get("accrued_interest_min_days", 3):
                continue
            last_amt = float(g[g["date"] == last]["debit"].sum())
            prev = g[g["date"] < last]["date"]
            period = max((last - prev.max()).days, 1) if not prev.empty else 30
            est = last_amt * gap / period
            add("B-2", "확인 필요", f"이자비용 ({p})",
                f"차입금 기말 {won(borrow)}원, {p} 이자를 {g['date'].dt.month.nunique()}개월 냄(대출을 새로 받았거나 갈아탄 경우) — 결산월 마지막 지급 {last:%Y-%m-%d} {won(last_amt)}원, "
                f"결산일까지 {gap}일 남음, 미지급비용 0원. 직전 지급 간격 {period}일 기준 경과 이자 추정 {won(est)}원 (추정치 — 약정서로 확정)", est)

    # ── T-2 확장: 승용차 렌트·리스료 ──
    rent = jy[(jy["debit"] > 0) & memo.loc[jy.index].str.contains(r"렌트|리스") & memo.loc[jy.index].str.contains(r"차|승용|SUV|세단|카")
              & ~jy["account"].str.contains("부가세|미지급|예금|현금|카드")]
    if len(rent) and not any(c["기준"] == "T-2" for c in cands):
        tot = rent["debit"].sum()
        add("T-2", "세무 리스크 경고", ", ".join(sorted(set(rent["account"]))) + " (차량 렌트·리스)",
            f"차량 렌트·리스료 {len(rent)}건 {won(tot)}원(예: {rent['memo'].iloc[0]}) — 승용차면 업무용승용차 관련비용: 운행기록부·업무전용자동차보험 확인, "
            "렌트·리스료 중 감가상각비 상당액이 연 800만원을 넘으면 손금불산입", tot)

    # ── X-4 거래처원장 잔액 대조 ──
    if evidence_dir:
        bf = [f for f in Path(evidence_dir).iterdir() if f.suffix.lower() in (".xlsx", ".xls") and "거래처별잔액" in nfc(f.name)]
        if bf:
            B = read_table(bf[0], ["계정과목", "거래처", "잔액"])
            if B is not None:
                c_acc, c_who, c_bal = col(B, "계정과목"), col(B, "거래처명", "거래처"), col(B, "잔액")
                n_bad = 0
                for _, r in B.iterrows():
                    acc, who = nfc(r[c_acc]).strip(), nfc(r[c_who]).strip()
                    if not acc or acc == "nan":
                        continue
                    nat = nature.get(acc, "")
                    pn = j["partner"].map(lambda v: nfc(v).strip())
                    rows = j[(j["account"] == acc) & (pn == (who if who != "nan" else ""))]
                    op = 0.0
                    led = (rows["debit"].sum() - rows["credit"].sum())
                    if nat in ("부채", "자본", "수익"):
                        led = -led
                    file_bal = num(r[c_bal])
                    if abs(file_bal - led) > 1 and abs(file_bal) + abs(led) > 0:
                        # 기초잔액(거래처별)이 장부 전표에 없을 수 있어 전기이월을 더해 다시 비교
                        c_open = col(B, "전기이월")
                        op = num(r[c_open]) if c_open else 0
                        if abs(file_bal - (led + op)) <= 1:
                            continue
                        n_bad += 1
                        if n_bad <= 10:
                            add("X-4", "확인 필요", f"{acc} / {who if who != 'nan' else '거래처 없음'}",
                                f"거래처원장 잔액 {won(file_bal)}원 vs 장부 전표로 계산한 잔액 {won(led + op)}원, 차이 {won(file_bal - led - op)}원 — 거래처 오기·누락 확인", abs(file_bal - led - op))
                notes.append(f"거래처원장 대조(X-4): {nfc(bf[0].name)} {len(B)}줄 중 장부와 다른 줄 {n_bad}개" + (" (10개까지만 지적)" if n_bad > 10 else ""))

    # ── X-4 ② 같은 거래처가 이름 두 개로 갈라짐(거래처 오기): 채권·채무·보증금 계정에서 '(주)' 위치·띄어쓰기만 다른 이름에 잔액이 나뉨 ──
    bal_acc = [a for a in accts if re.search(r"외상매출금|공사미수금|미수금|받을어음|외상매입금|미지급금|선수금|선급금|보증금|가수금|가지급금", a)]
    jp = j[j["account"].isin(bal_acc) & (j["partner"].astype(str).str.strip() != "")]
    done_x4 = set()
    for acc, g in jp.groupby("account"):
        names = defaultdict(dict)
        for p, v in zip(g["partner"], g["debit"] - g["credit"]):
            names[key(p)][nfc(p).strip()] = names[key(p)].get(nfc(p).strip(), 0) + v
        for k2, d in names.items():
            if len(d) < 2 or (acc, k2) in done_x4:
                continue
            nz = {n: v for n, v in d.items() if abs(v) > 0.5}
            if not nz:
                continue
            done_x4.add((acc, k2))
            add("X-4", "확인 필요", f"{acc} / {' · '.join(sorted(d))}",
                f"같은 거래처로 보이는 이름 {len(d)}개에 {acc}이 나뉘어 있음(" + ", ".join(f"{n} {won(v)}원" for n, v in sorted(d.items())) +
                ") — 거래처 코드를 하나로 맞추지 않으면 거래처별 잔액·대손·채권 회수 관리가 틀어짐. 한쪽 이름으로 대체 전표", sum(abs(v) for v in nz.values()))

    # ── 업종 체크리스트(건설·임대) ──
    found = {c["기준"] for c in cands} | {c["기준"] for c in out}
    checklist = list(res.get("업종 체크리스트") or [])
    for ind in inds:
        if ind not in CHECK:
            continue
        checklist = [x for x in checklist if x.get("업종") != ind]
        for item, k in CHECK[ind]:
            stt, why = ("지적 있음", f"{k} 지적 참고") if k in found else (("자료로 확인", "") if k is None else ("지적 없음", "규칙 점검에서 걸린 것 없음"))
            checklist.append({"업종": ind, "항목": item, "상태": stt, "근거": why})
    meta = {"업종": inds, "업종 체크리스트": checklist}
    if added:   # v4.3 업종 근거에 건설·임대 근거를 붙인다(추정 못 함 → 장부로 추정)
        basis = str(res.get("업종 근거") or "")
        meta["업종 근거"] = ("장부로 추정(" + "; ".join(added) + ")") if (not basis or basis.startswith("추정 못 함")) else basis + "; 건설·임대 신호(" + "; ".join(added) + ")"
    return out, notes, skipped, ok, meta
