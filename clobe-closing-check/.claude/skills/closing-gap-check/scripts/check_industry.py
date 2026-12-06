"""업종별 점검(스킬 v4.3): 업종을 고르면(또는 장부로 추정하면) 그 업종 결산 포인트를 체크리스트로 보여 주고,
업종 특유의 오류를 찾는다. check_ledger.py가 항상 부른다.

원칙(멘토 피드백: 놓침이 오탐보다 치명적)
- 업종 규칙은 '고른 업종'이 아니라 '장부에 그 신호가 있는지'로 켠다. 업종을 잘못 골라도, 안 골라도 오류는 똑같이 찾는다.
- 업종은 판정 문구·우선순위·체크리스트를 바꾼다. 고른(추정한) 업종 규칙의 지적은 '업종 핵심'으로 표시한다.
- 건설(C-1·C-2)·임대(L-1·L-2) 기준은 v4.4 check_sector.py가 이어서 본다(check_ledger.py가 이 파일 다음에 부름).

업종(5): 제조 / 연구소(기업부설연구소·연구개발전담부서) / IT(정보통신·소프트웨어) / 온라인·판매대행 / 건설
기준(references/criteria.md 'I 업종별 점검' 절)
- M-1 제조원가 흐름 누락: 원재료를 쓰는데 재공품·제품 기말 재고가 없음(원가계산·재고 실사 확인)
- M-2 판관비로 잡은 제조경비: 판관비(8xxxx) 비용의 적요가 공장·생산·라인·설비 등 → 제조원가로 분류 확인
- R-1 연구·인력개발비 세액공제 검토(놓친 혜택): 연구개발비 계정·연구소 신호가 있는데 세액공제를 검토할 자료
- R-2 연구과제 출연금 처리: 정부 연구과제 출연금을 수익으로만 처리 → 정부보조금 처리·세액공제 대상 제외 확인
- R-3 개발비 상각 누락: 개발비(무형자산) 잔액이 있는데 상각비가 없음
- S-1 프리랜서 사업소득 원천징수 누락: 사업자번호 없는 개인에게 용역·개발비를 주고 예수금(3.3%)이 없음
- S-2 유지보수·구독 선수수익 미이연: 기간이 결산일을 넘는 유지보수·구독·라이선스 매출을 한 번에 수익으로 잡음
- P-1 카드·현금영수증 매출 누락: 홈택스 판매(결제)대행·현금영수증 매출자료 > 장부 매출(증빙 폴더)
- P-2 플랫폼 정산 매출·수수료 차이: 오픈마켓·PG 정산내역의 매출·수수료 ≠ 장부(증빙 폴더)
- P-3 플랫폼 수수료 순액 기록 의심: 플랫폼 매출이 있는데 그 플랫폼 수수료 비용이 없음(정산액만 매출로 잡음)
- P-4 판매대행 본인·대리인 판단: 적요가 위탁·대행·중개인 매출을 총액으로 잡음 → 대리인이면 수수료만 수익
"""
import re
from pathlib import Path

import pandas as pd

INDUSTRIES = ["제조", "연구소", "IT", "온라인·판매대행", "건설"]
OK_W = "[확인 2026-11-30 회계위키]"
LAW = {
    "M-1": (f"재고자산은 판매해 수익을 인식한 기간에 매출원가로 인식 7.20 [확인 2026-11-14 회계위키] / 제조원가는 직접재료원가·직접노무원가·제조간접원가 7.7 [확인 2026-11-19 회계위키]",
             "재고자산 평가 법인세법 시행령 제74조 [원문 미확인]",
             "기말 재고 실사로 원재료·재공품·제품 금액을 확정하고 (차) 재공품·제품 / (대) 원재료·제조원가 계정, (차) 제품매출원가 / (대) 제품으로 대체"),
    "M-2": ("제조원가는 직접노무원가 등 제조와 관련된 원가를 포함 7.7 [확인 2026-11-19 회계위키] / 판매비와관리비 21.5 ⑵ [확인 2026-11-19 회계위키]",
             "관련 조문 [규정 없음] (분류만 바뀌고 과세소득은 같음. 재고에 배부되는 몫만 손익 차이)",
             "제조 관련 비용은 제조원가 같은 이름 계정(5xxxx)으로 대체: (차) 제조원가 ○○ / (대) 판관비 ○○"),
    "R-1": ("연구비는 발생 기간 비용, 개발비는 요건을 모두 충족할 때만 무형자산 11.19·11.20 " + OK_W,
             "연구·인력개발비 세액공제 조세특례제한법 제10조 제1항(중소기업 일반 연구·인력개발비 당기분 100분의 25 등), 제3항(세액공제신청) [확인 2026-11-30 세법DB] / "
             "대상 비용 시행령 제9조·별표 6, 기업부설연구소·연구개발전담부서 시행규칙 제7조 [요약 확인 2026-11-30 세법DB]",
             "장부 수정은 없음 — 연구소·전담부서 인정(KOITA) 여부, 연구전담요원 명단·인건비를 확인해 세액공제신청서·명세서 작성(신고조정)"),
    "R-2": ("정부보조금은 관련 자산 차감 또는 관련 비용과 상계 17.5 [확인 2026-11-14 회계위키]",
             "연구개발출연금 등을 받아 연구개발비로 쓴 금액은 세액공제 대상 비용에서 제외: 조세특례제한법 시행령 제9조 제1항 제1호 [요약 확인 2026-11-30 세법DB]",
             "출연금 성격 확인: 정부 연구과제 출연금이면 (차) 잡이익 등 / (대) 정부보조금(관련 비용 상계 또는 자산 차감)으로 바꾸고 세액공제 대상 연구개발비에서 뺌"),
    "R-3": ("무형자산 상각은 자산이 사용 가능한 때부터 시작 11.26 [확인 2026-11-23 회계위키] / 개발비 인식 요건 11.20 " + OK_W,
             "법인세법 제23조 제1항(감가상각비 결산조정) [확인 2026-11-13 국가법령정보센터]",
             "개발이 끝나 쓰기 시작했으면 (차) 무형자산상각비 / (대) 개발비. 아직 개발 중이면 상각하지 않음(완료 시점 확인)"),
    "S-1": ("비용은 원천징수 전 총액으로 계상, 원천징수세액은 예수금 [규정 없음 — 실무]",
             "원천징수대상 사업소득 원천징수의무 소득세법 제127조 제1항 제3호, 세율 100분의 3 제129조 제1항 제3호 [확인 2026-11-30 세법DB] / "
             "지방소득세 특별징수(소득세의 10%) [원문 미확인] / 원천징수 불이행 가산세 국세기본법 제47조의5 [원문 미확인]",
             "지급액에서 3.3% 원천징수했어야 함 — 원천징수이행상황신고서(사업소득 A25) 기한 후 신고·납부, 간이지급명세서(사업소득) 제출, 회사가 대신 낸 세액은 구상채권 또는 비용(대납 약정 시)"),
    "S-2": ("용역 수익은 진행기준(기간 경과)으로 인식 16.11 [확인 2026-11-23 회계위키] / 업그레이드 용역이 포함된 소프트웨어 판매는 용역대가를 나눠 인식 실16.20 " + OK_W,
             "임대료 등 기간 귀속 법인세법 시행령 제71조 제1항 [확인 2026-11-13 국가법령정보센터] / 용역제공 손익 귀속 시행령 제69조 [원문 미확인]",
             "(차) 해당 매출 / (대) 선수수익 — 결산일 뒤 기간분(월할)"),
    "P-1": ("수익은 재화 인도 시 인식 16.10 " + OK_W,
             "부가가치세 과세표준은 공급가액 합계(대금·수수료 등 명목 불문) 부가가치세법 제29조 제1항·제3항 [확인 2026-11-30 세법DB] / 신용카드·현금영수증 매출 누락은 수정신고·가산세 대상 [원문 미확인]",
             "홈택스 자료와 장부의 차이 월을 찾아 빠진 매출 입력: (차) 외상매출금(카드사·PG) / (대) 상품매출·부가세예수금, 부가세 신고서와도 대조"),
    "P-2": ("수익은 총액으로, 플랫폼 수수료는 비용(본인인 경우) 실16.19 " + OK_W,
             "부가가치세 과세표준은 수수료를 빼기 전 공급가액 부가가치세법 제29조 제3항 [확인 2026-11-30 세법DB]",
             "정산내역과 장부 차이를 기간별로 찾아 매출·수수료 전표 보완: (차) 지급수수료·부가세대급금 / (대) 외상매출금(플랫폼)"),
    "P-3": ("본인이면 매출 총액과 플랫폼 수수료(비용)를 따로 인식 실16.19 " + OK_W,
             "부가가치세 과세표준은 수수료를 빼기 전 공급가액 부가가치세법 제29조 제3항 [확인 2026-11-30 세법DB]",
             "정산 금액만 매출로 잡았다면 (차) 지급수수료·부가세대급금 / (대) 상품매출(수수료만큼 총액으로) — 플랫폼이 발행한 수수료 세금계산서 확인"),
    "P-4": ("본인·대리인 판단: 주된 책임·재고 위험·가격결정권 등이 없으면 대리인 → 수수료만 수익 실16.19 " + OK_W,
             "관련 조문 [규정 없음] (위탁판매 부가세 공급자는 위탁자 — 부가가치세법 제10조 제7항 [원문 미확인])",
             "대리인이면 (차) 상품매출 / (대) 매출원가·위탁자 미지급금 — 순액(수수료)만 수익으로 남김"),
}
NAME = {"M-1": "제조원가 흐름 누락(재공품·제품)", "M-2": "판관비로 잡은 제조경비", "R-1": "연구·인력개발비 세액공제 검토(놓친 혜택)",
        "R-2": "연구과제 출연금 처리 확인", "R-3": "개발비 상각 누락", "S-1": "프리랜서 사업소득 원천징수 누락",
        "S-2": "유지보수·구독 선수수익 미이연", "P-1": "카드·현금영수증 매출 누락", "P-2": "플랫폼 정산 매출·수수료 차이",
        "P-3": "플랫폼 수수료 순액 기록 의심", "P-4": "판매대행 본인·대리인 판단"}
RULE_IND = {"M-1": "제조", "M-2": "제조", "R-1": "연구소", "R-2": "연구소", "R-3": "연구소", "S-1": "IT", "S-2": "IT",
            "P-1": "온라인·판매대행", "P-2": "온라인·판매대행", "P-3": "온라인·판매대행", "P-4": "온라인·판매대행"}

# 업종별 결산 포인트(체크리스트). 자동 확인은 장부에서 볼 수 있는 것만, 나머지는 '자료로 확인'
CHECK = {
    "제조": [("원재료·재공품·제품 기말 재고 실사", "inv"), ("제조원가명세서(재료비·노무비·제조경비) 대체", "mfg"),
             ("생산직 인건비는 제조원가(E-2)", "E-2"), ("기계장치 감가상각(B-1)", "B-1"), ("기말 재고를 세금에 맞춘 조정 여부(B-18 원가율)", "B-18")],
    "연구소": [("기업부설연구소·연구개발전담부서 인정서(KOITA) 확인", None), ("연구전담요원 인건비를 연구개발비로 구분", "rnd"),
               ("연구·인력개발비 세액공제 검토(R-1)", "R-1"), ("정부 연구과제 출연금은 세액공제 대상에서 제외(R-2)", "R-2"),
               ("개발비 자산화 요건·상각(R-3)", "R-3")],
    "IT": [("프리랜서·외주 개발자 사업소득 3.3% 원천징수(S-1)", "S-1"), ("유지보수·구독 선수수익 기간 안분(S-2)", "S-2"),
           ("진행 중인 개발 용역의 수익(진행기준)·미청구 금액", None), ("미지급 급여·상여·퇴직급여(E-1·B-5)", "B-5"),
           ("연구소가 있으면 연구·인력개발비 세액공제(R-1)", "R-1")],
    "온라인·판매대행": [("카드·현금영수증·PG 매출자료와 장부 매출 대사(P-1)", "P-1"), ("오픈마켓·PG 정산내역의 매출·수수료(P-2)", "P-2"),
                     ("플랫폼 수수료를 매출에서 빼지 않고 비용으로(P-3)", "P-3"), ("12월 판매분 정산 미수금(외상매출금) 잔액", "ar"),
                     ("반품·할인·재고 평가손실", None), ("위탁·대행 매출이면 본인·대리인 판단(P-4)", "P-4")],
    "건설": [("공사진행률로 수익 인식, 미청구·초과청구공사", None), ("하도급·외주비 미지급, 기성 선수금 정리(B-16)", "B-16"),
             ("하자보수충당부채", None), ("현장 인건비는 공사원가(E-2)", "E-2")],
}


def won(x):
    return f"{x:,.0f}"


COMMON_CHECK = [("유형자산 감가상각(B-1)", "B-1"), ("미지급비용·경과 이자(B-2)", "B-2"), ("선급비용 기간 귀속(B-3)", "B-3"),
                ("대손충당금(B-4)", "B-4"), ("퇴직급여충당부채(B-5)", "B-5"), ("가지급금·가수금 정리(B-6)", "B-6"),
                ("법인세비용(B-8)", "B-8"), ("부가세예수금·대급금 정리(B-9)", "B-9")]   # v4.4: 업종 '기타'일 때 체크리스트


def parse_industry(text):
    """'제조', '서비스업 / 응용소프트웨어 개발', 'IT, 연구소' 같은 글에서 업종 목록을 읽는다."""
    t = str(text or "")
    out = []
    rules = [("건설", r"건설|공사|토목|건축|인테리어|전기공사|설비공사"),
             ("제조", r"제조|가공|생산|조립"),
             ("IT", r"\bIT\b|정보통신|소프트웨어|시스템|플랫폼 개발|프로그램|데이터|인터넷|앱|SI|SW"),
             ("연구소", r"연구소|연구개발|R&D|KOITA|전담부서"),
             ("온라인·판매대행", r"판매대행|전자상거래|통신판매|온라인|오픈마켓|쇼핑몰|위탁판매|중개|도소매|소매|도매")]
    for name, pat in rules:
        if re.search(pat, t, re.I) and name not in out:
            out.append(name)
    return out


def infer_industry(j, st, A):
    """장부 계정·적요로 업종 점수를 매긴다(업종을 고르지 않았을 때)."""
    accts = set(j["account"]) | set(st["nature"])
    memo = " ".join(j["memo"].astype(str).tolist()[:20000])
    rev = j[j["account"].map(lambda a: st["nature"].get(a) == "수익") & (j["credit"] > 0)]
    revacc = set(rev["account"])
    sc = {k: 0 for k in INDUSTRIES}
    why = {k: [] for k in INDUSTRIES}

    def hit(k, n, w):
        sc[k] += n
        why[k].append(w)
    if "제품매출" in revacc:
        hit("제조", 3, "제품매출")
    if any(a in accts for a in ("원재료", "재공품", "외주가공비", "임금")):
        hit("제조", 2, "원재료·외주가공비·임금 계정")
    if "account_code" in j.columns and j["account_code"].astype(str).str.match(r"5\d").any():
        hit("제조", 1, "제조원가(5xxxx) 계정코드")
    if any(re.search(r"용역매출|기술료|유지보수|라이선스|소프트웨어매출|SI매출", a) for a in revacc):
        hit("IT", 2, "용역·기술 매출")
    if re.search(r"유지보수|개발|고도화|구독|라이선스|서버|클라우드", memo):
        hit("IT", 1, "적요(개발·유지보수 등)")
    if any(re.search(r"연구개발비|경상연구|연구비|개발비", a) for a in accts):
        hit("연구소", 3, "연구개발비·개발비 계정")
    if re.search(r"연구소|연구원|R&D|KOITA|국책과제|정부과제|출연금", memo, re.I):
        hit("연구소", 2, "적요(연구소·과제)")
    plat = r"오픈마켓|스마트스토어|페이\(주\)|쿠팡|네이버|11번가|G마켓|지마켓|옥션|위메프|티몬|카카오|무신사|오늘의집|에이블리|지그재그|PG"
    if rev["partner"].astype(str).str.contains(plat).any() or rev["memo"].astype(str).str.contains(plat + r"|카드|현금영수증").sum() >= 12:
        hit("온라인·판매대행", 3, "플랫폼·카드 매출")
    if any(re.search(r"수수료수익|판매수수료수입|중개수수료", a) for a in revacc):
        hit("온라인·판매대행", 2, "수수료 수익 계정")
    if any(re.search(r"공사수익|공사원가|미청구공사|초과청구공사|분양", a) for a in accts):
        hit("건설", 4, "공사수익·공사원가 계정")
    picked = [k for k, v in sorted(sc.items(), key=lambda x: -x[1]) if v >= 3]
    return picked, {k: "·".join(why[k]) for k in picked}


def _partner_biz(ledger):
    try:
        from check_tax import _partner_biz as pb
        return pb(ledger)
    except Exception:
        return None


def run_industry(j, st, cfg, pre, ledger, evidence_dir, info, cands):
    out, notes, skipped, ok = [], [], [], []
    A, K, T = cfg["accounts"], cfg["keywords"], cfg["thresholds"]
    closing, opening, nature, has_bal, cdate = st["closing"], st["opening"], st["nature"], st["has_bal"], st["cdate"]
    y = cdate.year
    jy = j[j["date"].dt.year == y]
    accts = set(j["account"]) | set(nature)
    memo = j["memo"].fillna("").astype(str)

    # ── 업종: 고른 것 > 회사 정보(업태/종목) > 장부 추정 ──
    raw = None
    if info:
        for k in ("업종", "업태/종목", "업태", "종목"):
            if info.get(k):
                raw = info.get(k)
                break
    # v4.4: 사용자가 '기타'(예: "기타:운수")를 고르면 장부로 업종을 추정하지 않는다(업종 규칙은 장부 신호로 그대로 점검)
    other = None
    if info and info.get("업종") and re.search(r"기타", str(info["업종"])):
        rest = []
        for part in re.split(r"[,，]", str(info["업종"])):
            m = re.match(r"\s*기타\s*[:：(]?\s*(.*?)\)?\s*$", part)
            if m:
                other = m.group(1).strip()
            else:
                rest.append(part)
        raw = ",".join(rest)
    chosen = parse_industry(raw) if raw else []
    guess, gwhy = infer_industry(j, st, A)
    if other is not None and not chosen:
        inds, basis = [], f"기타({other or '업종 이름 없음'}) — 직접 고름, 장부로 업종을 추정하지 않음"
        if guess:
            notes.append(f"업종을 '기타'로 골라 업종 핵심 표시는 하지 않음. 장부에는 {', '.join(guess)} 신호가 있어 그 업종 규칙도 그대로 점검함 — " +
                         "; ".join(f"{g}: {gwhy[g]}" for g in guess))
    elif chosen:
        inds, basis = chosen, f"선택·회사 정보({raw})"
        extra = [g for g in guess if g not in chosen]
        if extra:
            notes.append(f"업종: {', '.join(chosen)}(회사 정보)로 점검. 장부에는 {', '.join(extra)} 신호도 있어 그 업종 기준도 함께 봄 — " +
                         "; ".join(f"{g}: {gwhy[g]}" for g in extra))
    elif guess:
        inds, basis = guess, "장부로 추정(" + "; ".join(f"{g}: {gwhy[g]}" for g in guess) + ")"
        notes.append(f"업종을 고르지 않아 장부로 {', '.join(guess)}(으)로 추정함 — 다르면 회사 정보 '업종'을 넣어 다시 점검하세요")
    else:
        inds, basis = [], "추정 못 함(업종 신호 부족)"

    def add(code, verdict, where, evidence, amount=None):
        acc, tax, fix = LAW[code]
        core = RULE_IND[code] in inds
        out.append({"기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where,
                    "근거 데이터": evidence + ("" if core else f" (선택한 업종 밖이지만 장부에 {RULE_IND[code]} 신호가 있어 점검)"),
                    "금액": None if amount is None else round(float(amount)), "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix,
                    "업종": RULE_IND[code], "업종 핵심": core})

    code_of = {}
    if "account_code" in j.columns:
        cc = j[["account", "account_code"]].dropna()
        for a, c in zip(cc["account"], cc["account_code"].astype(str).str.replace(r"\.0$", "", regex=True)):
            code_of.setdefault((a, c[:1]), c)

    # ── M-1 제조원가 흐름: 원재료를 쓰는데 재공품·제품 기말 재고가 없음 ──
    raw_acc = [a for a in accts if a in ("원재료", "부재료")]
    wip_fg = [a for a in accts if a in ("재공품", "제품", "반제품")]
    goods_rev = sum(j[j["account"] == a]["credit"].sum() - j[j["account"] == a]["debit"].sum() for a in A["goods_sales"] if "제품" in a)
    b7 = any(c["기준"] == "B-7" for c in cands)
    if raw_acc and goods_rev > 0 and not b7 and not pre:
        fg_bal = sum(abs(closing.get(a, 0)) for a in wip_fg) if has_bal else None
        raw_out = j[j["account"].isin(raw_acc)]["credit"].sum()
        # 재공품·제품 계정 자체가 없으면(원재료 → 매출원가 직접 대체하는 작은 회사) 오류로 보지 않고 체크리스트에만 남긴다
        if wip_fg and fg_bal is not None and fg_bal < 0.5:
            add("M-1", "확인 필요", "재공품·제품",
                f"제품매출 {won(goods_rev)}원, 원재료 출고(대변) {won(raw_out)}원인데 재공품·제품 기말 잔액이 0원 — "
                "기말에 만들다 만 것·팔지 않은 제품이 정말 없는지 재고 실사로 확인", None)

    # ── M-2 판관비로 잡은 제조경비 ──
    words = K.get("mfg_memo_words", ["공장", "생산", "라인", "설비", "작업장", "현장"])
    if "account_code" in j.columns and any(str(c).startswith("5") for c in j["account_code"].astype(str)):
        sga = j[j["account_code"].astype(str).str.match(r"8\d") & (j["debit"] > 0) & memo.str.contains("|".join(map(re.escape, words)))]
        sga = sga[~sga["account"].str.contains("급여|상여|퇴직|기업업무추진|기부")]   # 인건비는 E-2, 접대·기부는 따로
        for a, g in sga.groupby("account"):
            amt = g["debit"].sum()
            twin = code_of.get((a, "5"))
            ex = g["memo"].drop_duplicates().head(3).tolist()
            add("M-2", "확인 필요", f"{a}(판관비 {g['account_code'].astype(str).iloc[0][:5]})",
                f"판관비 {a} {len(g)}건 {won(amt)}원의 적요가 공장·생산 관련(예: {', '.join(ex)}) — " +
                (f"제조원가 {a}({twin})로 대체 검토" if twin else "제조원가 계정으로 대체 검토"), amt)

    # ── R-1 연구·인력개발비 세액공제 검토 ──
    rnd_acc = [a for a in accts if re.search(r"연구개발비|경상연구|연구비", a) and nature.get(a, "비용") == "비용"]
    rnd_amt = float(jy[jy["account"].isin(rnd_acc)]["debit"].sum()) if rnd_acc else 0.0
    rnd_memo = jy[memo.loc[jy.index].str.contains(r"연구소|연구원|R&D|KOITA|연구전담|연구개발", case=False)]
    if rnd_amt > 0 or "연구소" in inds or len(rnd_memo):
        rate = T.get("rnd_credit_rate_sme", 0.25)
        if rnd_amt > 0:
            add("R-1", "확인 필요", "연구·인력개발비",
                f"연구개발비 계정({', '.join(rnd_acc)}) 당기 {won(rnd_amt)}원 — 연구소·전담부서 인정 요건을 갖췄다면 중소기업 일반 당기분 방식으로 "
                f"세액공제 추정 {won(rnd_amt * rate)}원({rate:.0%}, 증가분 방식과 비교해 큰 쪽 선택). 공제 대상 비용만 다시 집계 필요", rnd_amt * rate)
        else:
            add("R-1", "확인 필요", "연구·인력개발비",
                ("업종에 연구소가 있는데 " if "연구소" in inds else f"적요에 연구 관련 표현이 {len(rnd_memo)}건 있는데 ") +
                "연구개발비 계정이 없음 — 연구전담요원 인건비가 급여로만 잡히면 세액공제 대상 금액을 구분할 수 없음(인정서·전담요원 명단 확인)", None)

    # ── R-2 연구과제 출연금 ──
    rev_rows = jy[jy["account"].map(lambda a: nature.get(a) == "수익") & (jy["credit"] > 0)]
    grant = rev_rows[rev_rows["memo"].astype(str).str.contains(r"출연금|국책과제|정부과제|연구과제|R&D\s*과제|과제\s*지원금", case=False)]
    if len(grant):
        add("R-2", "확인 필요", f"{', '.join(sorted(set(grant['account'])))}",
            f"연구과제 출연금으로 보이는 수익 {len(grant)}건 {won(grant['credit'].sum())}원(예: {grant['memo'].iloc[0]}) — 정부보조금 처리와 세액공제 대상 제외 확인",
            grant["credit"].sum())

    # ── R-3 개발비 상각 ──
    dev = [a for a in accts if a == "개발비" or (a.endswith("개발비") and nature.get(a) == "자산")]
    if dev and has_bal and not pre:
        bal = sum(closing.get(a, 0) for a in dev)
        amort = j[j["account"].str.contains("무형자산상각|개발비상각")]["debit"].sum()
        if bal > 0 and amort == 0:
            add("R-3", "확인 필요", ", ".join(dev),
                f"개발비 기말 {won(bal)}원이 있는데 무형자산상각비가 없음 — 개발이 끝나 쓰기 시작했다면 상각 누락", None)

    # ── S-1 프리랜서 사업소득 원천징수 ──
    fl_acc = K.get("freelancer_accounts", ["지급수수료", "외주용역비", "외주비", "용역비", "강사료", "개발비", "외주개발비", "디자인비", "번역료"])
    bizmap = _partner_biz(ledger)
    filed = None
    if evidence_dir:
        try:
            from check_filings import load
            filed = load(evidence_dir).get("withheld")
        except Exception:
            filed = None
    pay = jy[jy["account"].isin(fl_acc) & (jy["debit"] > 0)]
    if nature:
        pay = pay[pay["account"].map(lambda a: nature.get(a, "비용") == "비용").astype(bool)]   # v4.4: 지급 줄이 없으면 빈 object 열이 되어 열 선택으로 읽히던 버그
    vat_v = set(jy[jy["account"].str.contains("부가세대급금") & (jy["debit"] > 0)]["voucher"])
    for p, g in pay.groupby("partner"):
        p = str(p).strip()
        if not p:
            continue
        if bizmap is not None and p in bizmap:
            person = bizmap[p] == ""
        else:
            person = bool(re.fullmatch(r"[가-힣]{2,4}", p)) and not re.search(r"상사|산업|물산|기업|상회|센터|사무소|협회|은행|카드", p)
        if not person:
            continue
        # v4.13: 카드사·PG·배달앱 정산 차감 수수료(가맹점수수료)는 사람에게 준 돈이 아님(블라인드 2 오탐)
        if any(w in p for w in K.get("settlement_partner", [])) or g["memo"].str.contains("가맹점수수료|카드수수료|결제수수료|PG수수료|정산수수료").all():
            continue
        g = g[~g["voucher"].isin(vat_v)]   # 세금계산서(부가세)가 있으면 사업자
        if g.empty:
            continue
        vs = set(g["voucher"])
        wh = jy[jy["voucher"].isin(vs) & jy["account"].str.contains("예수금") & (jy["credit"] > 0)]
        if not wh.empty:
            continue
        total = float(g["debit"].sum())
        months = sorted(set(g["date"].dt.strftime("%Y-%m")))
        a25 = None
        if filed is not None and len(filed):
            a25 = filed[filed["소득코드"].astype(str).isin(["A25"]) & filed["지급연월"].astype(str).isin(months)]
        base = (f"{p}(사업자번호 없음{'' if bizmap is not None and p in bizmap else ' — 이름으로 판단'})에게 {', '.join(sorted(set(g['account'])))} "
                f"{len(g)}회 {won(total)}원({months[0]}~{months[-1]}, 예: {g['memo'].iloc[0]}) 지급, 같은 전표에 예수금 없음")
        if a25 is not None and len(a25):
            ok.append({"기준": "S-1", "내용": base, "정상으로 본 이유": f"원천징수이행상황에 사업소득(A25) {len(a25)}개월 신고가 있음"})
            continue
        rate = T.get("freelancer_wht_rate", 0.03)
        add("S-1", "누락 의심" if a25 is not None else "확인 필요", f"{p} ({', '.join(sorted(set(g['account'])))})",
            base + f" — 사업소득이면 원천징수 추정 {won(total * rate)}원(3%, 지방소득세 별도)" +
            ("" if a25 is not None else ". 신고내역조회가 없어 신고 여부는 확인 못 함") +
            ". 근로자·일용직이면 급여로, 기타소득(일시적 강의 등)이면 기타소득으로 확인", total * rate)

    # ── S-2 유지보수·구독 선수수익 ──
    per = re.compile(r"(20\d\d)[.\-/년]\s*(\d{1,2})\s*월?\s*[~∼\-]\s*(20\d\d)[.\-/년]\s*(\d{1,2})")
    subs = rev_rows[rev_rows["memo"].astype(str).str.contains(r"유지보수|구독|라이선스|라이센스|연간|1년|12개월|서비스 이용료", case=False)]
    deferred = [a for a in accts if "선수수익" in a]
    def_cr = j[j["account"].isin(deferred) & (j["credit"] > 0)]
    for _, r in subs.iterrows():
        m = per.search(str(r["memo"]))
        if m:
            y1, m1, y2, m2 = map(int, m.groups())
            months = (y2 - y1) * 12 + (m2 - m1) + 1
            after = (y2 - y) * 12 + (m2 - cdate.month)
        elif re.search(r"연간|1년|12개월", str(r["memo"])):
            months, after = 12, 12 - (cdate.month - r["date"].month) - 1 if r["date"].year == y else 0
        else:
            continue
        if months <= 0 or after <= 0:
            continue
        if (def_cr["voucher"] == r["voucher"]).any() or (r["partner"] and (def_cr["partner"] == r["partner"]).any()):
            continue
        est = r["credit"] * min(after, months) / months
        add("S-2", "누락 의심" if m else "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
            f"{r['account']} {won(r['credit'])}원, 적요 '{r['memo']}' — 기간 {months}개월 중 결산일 뒤 {min(after, months)}개월분 선수수익 추정 {won(est)}원(월할)", est)

    # ── 온라인·판매대행 ──
    # v4.11: 일반 단어 '마켓'·'스토어'는 도매 거래처 상호(○○마켓)에도 붙어 오탐(블라인드 B02) → 오픈마켓·스마트스토어로 좁힘
    plat_re = K.get("platform_words_re", r"오픈마켓|스마트스토어|쿠팡|네이버|11번가|G마켓|지마켓|옥션|위메프|티몬|카카오|무신사|오늘의집|에이블리|지그재그|페이\(주\)")
    sales_acc = [a for a in accts if nature.get(a) == "수익" and "매출" in a and "원가" not in a]
    sal = jy[jy["account"].isin(sales_acc)]
    vat_by_v = jy[jy["account"].str.contains("부가세예수금")].groupby("voucher")["credit"].sum()

    # P-3 플랫폼 수수료 순액 기록
    plat_rows = sal[sal["partner"].astype(str).str.contains(plat_re) | sal["memo"].astype(str).str.contains(plat_re)]
    fee = jy[jy["account"].str.contains("수수료|광고") & (jy["debit"] > 0)]   # P-3: 광고비만 있어도 그 플랫폼과 거래는 비용으로 잡는 회사
    for p, g in plat_rows.groupby("partner"):
        p = str(p).strip()
        if not p:
            continue
        stem = re.sub(r"\(주\)|㈜|주식회사|\s", "", p)[:2]
        has_fee = fee["partner"].astype(str).str.contains(re.escape(stem)).any() or fee["memo"].astype(str).str.contains(re.escape(stem)).any()
        amt = g["credit"].sum() - g["debit"].sum()
        if amt > 0 and not has_fee:
            add("P-3", "확인 필요", f"{p} 매출",
                f"플랫폼 {p} 매출 {won(amt)}원이 있는데 그 플랫폼 수수료 비용이 장부에 없음 — 정산 금액(수수료 차감 후)만 매출로 잡았을 수 있음", None)

    # P-4 본인·대리인
    agent = sal[sal["memo"].astype(str).str.contains(r"위탁|수탁|대행|중개|구매대행")]
    if len(agent):
        add("P-4", "확인 필요", ", ".join(sorted(set(agent["account"]))),
            f"적요가 위탁·대행·중개인 매출 {len(agent)}건 {won(agent['credit'].sum())}원(예: {agent['memo'].iloc[0]}) — "
            "재고 위험·가격결정권이 없으면 대리인이라 수수료만 수익(순액)", agent["credit"].sum())

    if evidence_dir:
        _p1(jy, sal, vat_by_v, evidence_dir, add, notes, skipped, ok, y, T, "온라인·판매대행" in inds)
        _p2(jy, sal, vat_by_v, fee, evidence_dir, add, notes, skipped, ok, T, cdate, pre)

    # ── 업종 체크리스트 ──
    found = {c["기준"] for c in cands} | {c["기준"] for c in out}
    checklist = []
    for ind in inds:
        for item, key in CHECK.get(ind, []):
            st_txt, why = "자료로 확인", ""
            if key in found:
                st_txt, why = "지적 있음", f"{key} 지적 참고"
            elif key == "inv":
                inv = [a for a in A["inventory"] if a in accts]
                if has_bal and inv:
                    st_txt, why = "자료로 확인", "기말 잔액 " + ", ".join(f"{a} {won(closing.get(a, 0))}원" for a in inv)
            elif key == "mfg":
                if "account_code" in j.columns:
                    m5 = jy[jy["account_code"].astype(str).str.startswith("5") & (jy["debit"] > 0)]["debit"].sum()
                    st_txt, why = ("장부에서 확인", f"제조원가(5xxxx) 비용 {won(m5)}원") if m5 > 0 else ("지적 있음", "제조원가 계정 사용 없음")
            elif key == "rnd":
                st_txt, why = ("장부에서 확인", "연구개발비 계정 " + won(rnd_amt) + "원") if rnd_amt > 0 else ("확인 필요", "연구개발비 계정 없음")
            elif key == "ar":
                pr = j[j["account"].isin(A["receivables"]) & j["partner"].astype(str).str.contains(plat_re)]
                if len(pr):
                    b = pr.groupby("partner").apply(lambda g: g["debit"].sum() - g["credit"].sum())
                    st_txt, why = "장부에서 확인", ", ".join(f"{k} {won(v)}원" for k, v in b.items())
            elif key in LAW or key in ("E-2", "B-1", "B-5", "B-16", "B-18"):
                st_txt, why = "지적 없음", "규칙 점검에서 걸린 것 없음"
            checklist.append({"업종": ind, "항목": item, "상태": st_txt, "근거": why})
    if other is not None and not chosen:   # 기타: 업종 공통 결산 포인트
        for item, key in COMMON_CHECK:
            checklist.append({"업종": f"기타({other})" if other else "기타", "항목": item,
                              "상태": "지적 있음" if key in found else "지적 없음", "근거": f"{key} 지적 참고" if key in found else "규칙 점검에서 걸린 것 없음"})
    meta = {"업종": inds, "업종 근거": basis, "업종 체크리스트": checklist}
    if other is not None and not chosen:
        meta["기타 업종"] = other
    return out, notes, skipped, ok, meta


def _p1(jy, sal, vat_by_v, folder, add, notes, skipped, ok, y, T, need):
    """P-1 홈택스 신용카드등 매출자료(판매(결제)대행·현금영수증)와 장부 매출(부가세 포함)을 달마다 맞춘다.
    need: 온라인·판매대행 업종이면 자료가 없을 때 '점검하지 못한 기준'에 남긴다(다른 업종은 조용히 넘어감)."""
    from check_evidence import files, nfc
    fs = files(folder, ["신용카드등", "카드매출", "현금영수증_매출", "현금영수증매출", "판매대행"])
    if not fs:
        if need:
            skipped.append({"기준": "P-1", "이유": "증빙 폴더에 홈택스 신용카드등 매출자료(판매(결제)대행·현금영수증)가 없어 소비자 매출을 대사하지 못함"})
        return
    ev, agents = {}, {}
    for f in fs:
        try:
            xl = pd.ExcelFile(f)
        except Exception:
            continue
        for sh in xl.sheet_names:
            raw = pd.read_excel(xl, sh, header=None, dtype=object)
            # v4.10: 승인연월·거래연월(현금영수증)·매출액합계처럼 이름이 달라도 읽음(evidence_cols 같은 뜻 목록)
            import evidence_cols as EC
            hi = EC.header_row(raw, ["승인년월"])
            if hi is None:
                continue
            df = raw.iloc[hi + 1:].copy()
            df.columns = [nfc(c) for c in raw.iloc[hi].values]
            mcol = EC.find_col(df.columns, "승인년월")
            vcol = next((c for c in df.columns if c in ("매출액계", "매출액합계", "합계", "결제금액")), None) or next((c for c in df.columns if "합계" in c or "매출액" in c), None)
            acol = next((c for c in df.columns if "대행사" in c), None)
            if not vcol:
                continue
            for i, (mm, v) in enumerate(zip(df[mcol], df[vcol])):
                s = EC.ym(mm) or str(mm)
                if re.match(r"20\d\d-\d\d", s) and s.startswith(str(y)):
                    try:
                        amt = float(str(v).replace(",", ""))
                    except ValueError:
                        continue
                    ev[int(s[5:7])] = ev.get(int(s[5:7]), 0) + amt
                    if acol is not None:
                        ag = str(df[acol].iloc[i]).strip()
                        agents.setdefault(ag, {}).setdefault(int(s[5:7]), 0)
                        agents[ag][int(s[5:7])] += amt
    if not ev:
        skipped.append({"기준": "P-1", "이유": "신용카드등 매출자료의 열(승인년월·매출액계)을 읽지 못함"})
        return
    kind = sal["memo"].astype(str).str.contains("카드|현금영수증|PG|결제")
    base = sal[kind] if kind.sum() >= 6 else sal
    led = {}
    for _, r in base.iterrows():
        m = r["date"].month
        led[m] = led.get(m, 0) + r["credit"] - r["debit"]
    vat = base.drop_duplicates("voucher")["voucher"].map(vat_by_v).fillna(0)
    for (_, r), v in zip(base.drop_duplicates("voucher").iterrows(), vat):
        led[r["date"].month] = led.get(r["date"].month, 0) + v
    tol = T.get("industry_evidence_tolerance", 0.005)
    bad = []
    for m in sorted(ev):
        d = ev[m] - led.get(m, 0)
        if d > max(1000, ev[m] * tol):
            bad.append((m, ev[m], led.get(m, 0), d))
    scope = "적요에 카드·현금영수증이 있는 매출" if base is not sal else "매출 전체"
    # 대행사(PG)마다 장부에 그 이름의 매출이 있는지: 없으면 판매 채널 하나가 통째로 빠진 것
    missing = []
    for ag, mv in agents.items():
        stem = re.sub(r"\(주\)|㈜|주식회사|\s", "", ag)[:2]
        if stem and not (sal["partner"].astype(str).str.contains(re.escape(stem)).any() or sal["memo"].astype(str).str.contains(re.escape(stem)).any()):
            missing.append((ag, mv))
    if bad:
        tot = sum(b[3] for b in bad)
        miss_txt = "".join(f" 홈택스 판매(결제)대행사 '{ag}' 매출 {won(sum(mv.values()))}원({min(mv)}~{max(mv)}월)이 장부에 그 이름으로 전혀 없음 — 새 판매 채널 매출을 빠뜨렸을 가능성이 큼."
                           for ag, mv in missing)
        add("P-1", "누락 의심", f"{y}년 " + ", ".join(f"{b[0]}월" for b in bad),
            f"홈택스 판매(결제)대행·현금영수증 매출이 장부({scope}, 부가세 포함)보다 큼: " +
            "; ".join(f"{b[0]}월 홈택스 {won(b[1])}원 / 장부 {won(b[2])}원 / 차이 {won(b[3])}원" for b in bad[:6]) +
            f" — 합계 차이 {won(tot)}원(부가세 포함), 공급가액 추정 {won(tot / 1.1)}원." + miss_txt, tot / 1.1)
    else:
        ok.append({"기준": "P-1", "내용": f"홈택스 판매(결제)대행·현금영수증 매출 {len(ev)}개월 합계 {won(sum(ev.values()))}원",
                   "정상으로 본 이유": f"달마다 장부({scope}, 부가세 포함)가 같거나 큼"})


PLATFORM_ALIASES = {   # v4.10: 정산내역 파일 이름(플랫폼) → 장부 적요·거래처에 쓰는 별칭·운영사
    "배달의민족": ["배민", "우아한형제들"], "요기요": ["위대한상상"], "쿠팡이츠": ["쿠팡"], "쿠팡": ["쿠팡"],
    "스마트스토어": ["스마트스토어", "네이버파이낸셜", "네이버"], "네이버": ["스마트스토어", "네이버파이낸셜"],
    "11번가": ["십일번가", "11st"], "지마켓": ["G마켓", "지마켓", "이베이코리아"], "옥션": ["이베이코리아"],
}


def _p2(jy, sal, vat_by_v, fee, folder, add, notes, skipped, ok, T, cdate, pre):
    """P-2 오픈마켓·PG 정산내역(파일 이름에 '정산')의 매출·수수료 합계를 장부와 맞춘다."""
    from check_evidence import files, nfc
    fs = files(folder, ["정산"])
    if not fs:
        return
    tol = T.get("industry_evidence_tolerance", 0.005)
    for f in fs:
        plat = nfc(f.stem).split("_")[0]
        stem = plat[:2]
        try:
            xl = pd.ExcelFile(f)
        except Exception:
            continue
        sales_ev, fee_ev, fee_after = None, 0.0, 0.0
        for sh in xl.sheet_names:
            # v4.10: 표 위에 스토어명·조회기간 줄이 있어도 머리 행을 찾음. 결제금액·주문금액도 매출로, 정산예정일·입금일도 정산일로 봄
            import evidence_cols as EC
            df = EC.read_sheet(xl, sh, [("순매출",), ("수수료",)])
            if df is None:
                df = pd.read_excel(xl, sh, dtype=object)
            df.columns = [nfc(c) for c in df.columns]
            sc = next((c for c in df.columns if c in ("순매출", "순판매액", "순매출액")), None) or EC.find_col(df.columns, "순매출")
            if sc and sales_ev is None:
                sales_ev = pd.to_numeric(df[sc], errors="coerce").fillna(0).sum()
            dcol = next((c for c in df.columns if "정산일" in c or "지급" in c and "일" in c), None) or EC.find_col(df.columns, "정산일")
            dts = pd.to_datetime(df[dcol].astype(str).str[:10], errors="coerce") if dcol else None
            for c in df.columns:
                if "수수료" in c:
                    v = pd.to_numeric(df[c], errors="coerce").fillna(0).abs()
                    fee_ev += v.sum()
                    if dts is not None:
                        fee_after += v[dts > cdate].sum()
        # v4.10: 장부에는 플랫폼 별칭·운영사 이름으로 적는 일이 많다(배달의민족 → 배민·우아한형제들)
        pat = "|".join(re.escape(x) for x in [plat, stem] + next((v for k, v in PLATFORM_ALIASES.items() if k in plat or plat in k), []))
        rows = sal[sal["memo"].astype(str).str.contains(pat) | sal["partner"].astype(str).str.contains(pat)]
        led_sales = rows["credit"].sum() - rows["debit"].sum() + rows.drop_duplicates("voucher")["voucher"].map(vat_by_v).fillna(0).sum()
        fee_only = fee[fee["account"].str.contains("수수료")]
        frows = fee_only[fee_only["partner"].astype(str).str.contains(pat) | fee_only["memo"].astype(str).str.contains(pat)]
        vat_in = jy[jy["voucher"].isin(set(frows["voucher"])) & jy["account"].str.contains("부가세대급금")]["debit"].sum()
        led_fee = frows["debit"].sum() + vat_in
        msgs = []
        if sales_ev is not None and abs(sales_ev - led_sales) > max(1000, sales_ev * tol):
            msgs.append(f"매출 정산내역 {won(sales_ev)}원 / 장부 {won(led_sales)}원(부가세 포함) / 차이 {won(sales_ev - led_sales)}원")
        fee_gap = fee_ev - led_fee
        accrue = fee_after > 0 and abs(fee_gap - fee_after) <= max(1000, fee_after * 0.05)
        if fee_ev and abs(fee_gap) > max(1000, fee_ev * tol * 4):
            if accrue:
                msgs.append(f"결산일 뒤에 정산되는 판매분의 수수료 {won(fee_after)}원(부가세 포함)이 장부에 없음 — 수수료 정산내역 {won(fee_ev)}원 / 장부 {won(led_fee)}원")
            else:
                msgs.append(f"수수료 정산내역 {won(fee_ev)}원 / 장부 {won(led_fee)}원(부가세 포함) / 차이 {won(fee_gap)}원")
        if msgs:
            sales_gap = (sales_ev - led_sales) if sales_ev is not None else 0
            sales_bad = sales_ev is not None and abs(sales_gap) > max(1000, sales_ev * tol)
            amt = abs(sales_gap) / 1.1 if sales_bad else abs(fee_gap) / 1.1
            tail = (" — 12월 판매분 수수료는 발생주의로 결산 때 비용 계상: (차) 지급수수료·부가세대급금 / (대) 외상매출금(플랫폼) 또는 미지급비용"
                    if accrue and not sales_bad else " — 기간 경계(12월 판매분 1월 정산)·취소분인지 먼저 확인")
            add("P-2", ("결산정리 필요" if pre else "누락 의심") if accrue and not sales_bad else "확인 필요", f"{plat} 정산내역", "; ".join(msgs) + tail, amt)
        elif sales_ev is not None:
            ok.append({"기준": "P-2", "내용": f"{plat} 정산내역 매출 {won(sales_ev)}원·수수료 {won(fee_ev)}원", "정상으로 본 이유": "장부 매출·수수료(부가세 포함)와 같음"})
