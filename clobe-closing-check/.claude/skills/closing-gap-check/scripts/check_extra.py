"""보류 기준(v3.9, 기본 꺼짐) — 장부(전표·적요·잔액)와 신고내역조회만으로 기계적으로 판단할 수 있는
추가 결산 포인트. 팀이 채택을 정할 때까지 `check_ledger.py --extra`일 때만 부른다. 숫자는 여기서 계산하고, Claude 검토는 기존과 같이 유지·제외만 한다.

  B-11 결산월 귀속분 미계상(적요 'N월분'이 매달 다음 달에 잡히는데 결산월분이 없음 / 'N월' 시퀀스가 결산월만 빠짐)
  B-12 차입금·예금 약정(만기 1년 이내 장기차입금 유동성 대체, 적요의 이율·만기 일시상환으로 경과이자·미수이자)
  B-13 결산 사건 키워드(중단·단종·소유권 이전·스톡옵션·하자보수 → 손상·평가·금융리스·주식보상·충당부채 사용)
  B-14 수익 기간 이연(수익 적요의 '(YYYY.MM~YYYY.MM)'이 결산일을 넘는데 선수수익 없음)
  B-15 유형·무형자산 정합성(건설중인자산 준공 후 미대체, 처분 시 누계액 미제거, 무형자산 상각 0)
  B-16 거래처 동시 잔액(같은 거래처에 매출채권과 선수금이 함께 남음)
  A-4  계정–적요 의미 불일치(세금과공과에 중간예납·취득세, 잡이익에 자산 보조금, 기부금↔기업업무추진비, 급여에 연말정산 환급)
  V-1  부가세 신고서–매입매출장 대조(신고내역조회의 과세표준·영세율·매출세액·매입세액 vs 같은 기간 매입매출장)
  V-2  이자수익 원천징수(선납세금) 누락
  B-10 보강: 적요에 'USD 금액 (@환율)'이 있는 거래처의 매출채권·매입채무도 외화환산 대상
"""
import re
from pathlib import Path

import pandas as pd

OK_W = "[확인 2026-11-23 회계위키]"
NOCHK = "[원문 미확인]"
NONE = "[규정 없음]"

LAW = {
    "B-11": (f"발생기준(재무회계개념체계) {NOCHK} / 미지급비용·미수수익은 결산일까지 발생분: 일반기업회계기준 제2장 재무상태표 항목 {NOCHK}",
             f"법인세법 제40조 제1항(손익의 귀속사업연도) [확인 2026-11-13 국가법령정보센터]",
             "(차) 해당 비용 / (대) 미지급비용 — 수익이면 (차) 미수수익 / (대) 해당 수익. 금액은 결산월분 청구서·고지서로 확정"),
    "B-12": (f"일반기업회계기준 제2장 문단 2.24(보고기간종료일로부터 1년 이내 상환 채무는 유동부채) {OK_W} / 경과이자는 발생기준 {NOCHK}",
             "법인세법 시행령 제70조 제1항 제2호(결산 때 경과기간 이자를 손비로 계상하면 그 사업연도 손금) [확인 2026-11-15 세법DB]",
             "(차) 장기차입금 / (대) 유동성장기부채 · (차) 이자비용 / (대) 미지급비용 · (차) 미수수익 / (대) 이자수익"),
    "B-13": (f"리스: 소유권 이전이면 금융리스 13.6⑴ {OK_W} / 재고 진부화·장기체화는 저가법 7.16 {OK_W} / "
             f"충당부채는 최초 목적에만 사용 14.15 {OK_W} / 개발 중단 무형자산 손상·주식기준보상 {NOCHK}",
             f"관련 조문 {NONE} (세무조정 대상 여부는 별도 검토)",
             "금융리스: (차) 리스자산 / (대) 리스부채 · 재고: (차) 재고자산평가손실 / (대) 재고자산평가충당금 · "
             "하자보수: (차) 하자보수충당부채 / (대) 하자보수비 · 중단 개발비: (차) 무형자산손상차손 / (대) 개발비"),
    "B-14": (f"용역 수익은 진행기준(기간 경과)으로 인식: 일반기업회계기준 16.11 {OK_W}",
             "법인세법 시행령 제71조 제1항(임대료 등 기간 귀속) [확인 2026-11-13 국가법령정보센터]",
             "(차) 해당 수익 / (대) 선수수익 — 결산일 뒤 기간분"),
    "B-15": (f"건설중인자산은 사용가능한 때 본계정 대체·상각 시작 10.34 [확인 2026-11-14 회계위키] / 처분 시 장부금액 제거 10.44 {OK_W} / "
             f"무형자산 상각은 사용가능한 때부터 11.26 {OK_W} / 취득세 등은 취득원가 10.8⑺ {OK_W}",
             "법인세법 제23조 제1항(감가상각비 결산조정) [확인 2026-11-13 국가법령정보센터]",
             "(차) 건물 등 / (대) 건설중인자산 · (차) 감가상각누계액 / (대) 유형자산처분손실 · (차) 무형자산상각비 / (대) 개발비 등"),
    "B-16": (f"상계는 법적 권리·순액 결제 의도가 있을 때 2.42 [확인 2026-11-14 회계위키] / 계약금 충당 정리 {NONE}",
             f"관련 조문 {NONE}", "(차) 선수금 / (대) 외상매출금 — 계약상 계약금을 기성 대금에 충당했으면 대체"),
    "A-4": (f"정부보조금은 관련 자산의 차감계정 17.5 {OK_W} / 취득세는 자산 원가 10.8⑺ {OK_W} / 계정 분류는 거래 실질 {NONE}",
            "기업업무추진비 법인세법 제25조, 기부금 제24조 [확인 2026-11-13 국가법령정보센터] / 중간예납·원천징수는 선납세금(기납부세액) 법인세법 제63조·제73조 [원문 미확인]",
            "실제 내용 계정으로 대체(예: (차) 선납세금 / (대) 세금과공과금, (차) 잡이익 / (대) 정부보조금(기계장치 차감))"),
    "V-1": ("발생기준·완전성 [규정 없음 — 신고서와 장부의 일치 확인]",
            "부가가치세법 제48조(예정신고)·제49조(확정신고) [확인 2026-11-14 세법DB] / 간주임대료 부가가치세법 시행령 제65조 [원문 미확인]",
            "신고서와 매입매출장 차이 원인을 찾아 빠진 매출·매입 전표 입력(또는 수정신고 검토)"),
    "V-2": ("이자수익은 원천징수 전 총액으로 인식 [규정 없음 — 실무]",
            "법인세법 제73조(내국법인 이자소득 원천징수), 제64조(기납부세액 공제) [원문 미확인]",
            "(차) 선납세금 / (대) 이자수익 — 원천징수세액만큼 총액으로 바로잡음"),
    "B-10": (f"일반기업회계기준 제23장 문단 23.9(화폐성 외화항목은 마감환율로 환산) [확인 2026-11-14 회계위키]",
             "법인세법 시행령 제76조 제2항 [확인 2026-11-14 세법DB]",
             "기말 매매기준율로 환산해 외화환산이익·손실 계상(선수금·선급금 같은 비화폐성 항목은 제외)"),
}
NAME = {"B-11": "결산월 귀속분 미계상", "B-12": "차입금·예금 약정 결산 처리", "B-13": "결산 사건 회계처리 누락",
        "B-14": "수익 기간 이연(선수수익) 누락", "B-15": "유형·무형자산 대체·상각·처분 오류", "B-16": "거래처 채권·선수금 미정리",
        "A-4": "계정과목–적요 불일치", "V-1": "부가세 신고서–장부 불일치", "V-2": "이자수익 원천징수 누락", "B-10": "외화환산 누락(외화 거래처)"}
PRE_TODO = {"B-11", "B-12", "B-13", "B-14", "B-15"}
PRE_NAME = {"B-11": "결산월 귀속분 계상", "B-12": "유동성 대체·경과이자 계상", "B-13": "결산 사건 회계처리",
            "B-14": "선수수익 이연", "B-15": "자산 대체·상각"}

INTANGIBLE = ("개발비", "소프트웨어", "특허권", "상표권", "산업재산권", "영업권", "라이선스", "실용신안권", "디자인권", "회원권")
INS = r"국민연금|건강보험|고용보험|산재보험|장기요양|4대보험"
VAT_PER = {"1기예정": (1, 3), "1기확정": (4, 6), "2기예정": (7, 9), "2기확정": (10, 12)}


def won(x):
    return f"{x:,.0f}"


def run_extra(j, st, cfg, pre, ledger, evidence_dir=None, only=None):
    """j: 전표(date, voucher, account, debit, credit, partner, memo). st: check_ledger.run()의 잔액 상태.
    반환: (후보, 데이터 참고사항, 점검하지 못한 기준, 정상으로 본 예외)"""
    cands, notes, skipped, ok = [], [], [], []
    closing, opening, nature = st["closing"], st["opening"], st["nature"]
    has_bal, cdate = st["has_bal"], st["cdate"]
    A = cfg["accounts"]
    y = cdate.year
    memo = j["memo"].fillna("").astype(str)
    accts = set(j["account"]) | set(nature)

    def add(code, verdict, where, evidence, amount=None):
        if only is not None and code not in only:
            return   # v4.14: 기본 점검에서는 B-12·A-4만 켬(나머지는 --extra)
        if code in ("B-16", "V-2"):
            return   # v4.2: check_close.py가 기본으로 점검(중복 방지)
        kind = NAME[code]
        if pre and code in PRE_TODO and verdict == "누락 의심":
            verdict, kind = "결산정리 필요", PRE_NAME[code]
        acc, tax, fix = LAW[code]
        cands.append({"기준": code, "오류 유형": kind, "판정": verdict, "위치": where, "근거 데이터": evidence,
                      "금액": None if amount is None else round(float(amount)), "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})

    def bal(a):
        return closing.get(a, 0) if has_bal else None

    def nat(a):
        return nature.get(a, "")

    def has_acct(word):
        return any(word in a for a in accts)

    def ymd(d):
        return f"{d:%Y-%m-%d}"

    # ── B-14 수익 기간 이연 ─────────────────────────────
    per = re.compile(r"(20\d\d)[.\-/년]\s*(\d{1,2})\s*월?\s*[~∼\-]\s*(20\d\d)[.\-/년]\s*(\d{1,2})")
    deferred = [a for a in accts if "선수수익" in a]
    def_cr = j[j["account"].isin(deferred) & (j["credit"] > 0)]
    rev_rows = j[j["account"].map(lambda a: nat(a) == "수익") & (j["credit"] > 0)]
    for _, r in rev_rows.iterrows():
        m = per.search(str(r["memo"]))
        if not m:
            continue
        y1, m1, y2, m2 = map(int, m.groups())
        months = (y2 - y1) * 12 + (m2 - m1) + 1
        after = (y2 - y) * 12 + (m2 - cdate.month)
        if months <= 0 or after <= 0:
            continue
        if ((def_cr["voucher"] == r["voucher"]).any() or
                (r["partner"] and (def_cr["partner"] == r["partner"]).any())):
            continue
        est = r["credit"] * after / months
        add("B-14", "누락 의심", f"전표 {r['voucher']} ({ymd(r['date'])}, {r['account']})",
            f"{r['account']} {won(r['credit'])}원, 적요 기간 {y1}.{m1:02d}~{y2}.{m2:02d}({months}개월) 중 결산일 뒤 {after}개월분이 남는데 "
            f"선수수익 처리 없음. 이연 추정 {won(est)}원(월할)", est)

    # ── B-15 유형·무형자산 정합성 ───────────────────────
    cip = [a for a in accts if "건설중인자산" in a]
    for a in cip:
        b_ = bal(a)
        rows = j[(j["account"] == a)]
        done = rows[rows["memo"].astype(str).str.contains("준공|사용승인|보존등기|완공|사용개시|사용 개시")]
        if b_ and b_ > 0 and not done.empty:
            d0 = done["date"].min()
            add("B-15", "누락 의심", a, f"{a} 기말 {won(b_)}원인데 {ymd(d0)} 적요에 준공·사용승인 표시(전표 {', '.join(sorted(set(done['voucher'])))}) — "
                f"본계정 대체와 사용 시작 후 감가상각이 없음", b_)
    tang = set(A["tangible_assets"]) | {a for a in accts if nat(a) == "자산" and any(t in a for t in A["tangible_assets"])}
    tang -= {a for a in accts if "누계액" in a}
    disp = j[j["account"].isin(tang) & (j["credit"] > 0) & memo.str.contains("매각|처분|폐기|양도")]
    for v, g in disp.groupby("voucher"):
        same = j[(j["voucher"] == v) & (j["date"] == g["date"].iloc[0])]
        if (same["account"].str.contains("감가상각누계액") & (same["debit"] > 0)).any():
            continue
        loss = same[same["account"].str.contains("처분손실") & (same["debit"] > 0)]["debit"].sum()
        asset = g["account"].iloc[0]
        add("B-15", "확인 필요", f"전표 {v} ({ymd(g['date'].iloc[0])}, {asset})",
            f"{asset} 처분 전표에 감가상각누계액 제거(차변)가 없음 — 처분한 자산의 상각누계액이 남아 처분손실"
            + (f" {won(loss)}원" if loss else "") + "이 크게 잡혔을 수 있음", loss or g["credit"].sum())
    amort = sum(j[(j["account"].str.contains("상각비")) & ~j["account"].str.contains("감가상각비|대손상각비")]["debit"])
    for a in sorted(x for x in accts if any(w in x for w in INTANGIBLE) and nat(x) == "자산" and "누계" not in x):
        b_ = bal(a)
        if not b_ or b_ <= 0:
            continue
        direct = j[(j["account"] == a) & (j["credit"] > 0)]["credit"].sum()
        if amort == 0 and direct == 0:
            add("B-15", "누락 의심", f"{a}, 무형자산상각비", f"무형자산 {a} 기말 {won(b_)}원(기초 {won(opening.get(a, 0))}원)인데 당기 상각 기록 없음", b_)

    # ── B-12 차입금·예금 약정 ─────────────────────────
    has_cur = has_acct("유동성")
    mat = re.compile(r"만기\s*[:：]?\s*(20\d\d)[.\-/년]\s*(\d{1,2})(?:[.\-/월]\s*(\d{1,2}))?|(20\d\d)[.\-/](\d{1,2})(?:[.\-/](\d{1,2}))?\s*만기")
    rate = re.compile(r"연\s*(\d+(?:\.\d+)?)\s*%")
    lump = re.compile(r"일시|만기\s*(?:지급|상환)|원리금")
    for a in sorted(x for x in accts if "장기차입금" in x):
        if not bal(a) or bal(a) <= 0 or has_cur:
            continue
        rows_all = j[(j["account"] == a) | ((j["account"].str.contains("이자비용")) & memo.str.contains("만기"))]
        hits = []
        for _, r in rows_all.iterrows():
            m = mat.search(str(r["memo"]))
            if m:
                g = [x for x in m.groups() if x]
                due = pd.Timestamp(int(g[0]), int(g[1]), int(g[2]) if len(g) > 2 else 28)
                if cdate < due <= cdate + pd.DateOffset(years=1):
                    hits.append((due, r["voucher"], r["memo"]))
        rep = j[(j["account"] == a) & (j["debit"] > 0)]
        if hits:
            due, v, mm = sorted(hits)[0]
            add("B-12", "누락 의심", a, f"{a} 기말 {won(bal(a))}원, 적요 '{mm}'(전표 {v})의 만기 {ymd(due)}가 결산일로부터 1년 이내인데 "
                "유동성장기부채 계정이 없음(유동부채로 대체 필요)", bal(a))
        elif len(rep) >= 3 and rep["debit"].round(-3).nunique() == 1:
            mon = rep["debit"].iloc[0]
            nxt = min(mon * 12, bal(a))
            add("B-12", "누락 의심", a, f"{a} 기말 {won(bal(a))}원, 매번 같은 금액 {won(mon)}원을 {len(rep)}회 분할상환 중인데 유동성장기부채 계정이 없음. "
                f"다음 12개월 상환 추정 {won(nxt)}원", nxt)
    # 적요의 이율·만기 일시상환: 차입(대변)·예금(차변) 원금 전표
    for side, kind, inc_word in (("credit", "차입", "이자비용"), ("debit", "예금", "이자수익")):
        src = j[(j[side] > 0) & memo.str.contains(r"연\s*\d") & memo.str.contains("만기|일시|원리금")]
        src = src[src["account"].map(lambda a: ("차입금" in a) if kind == "차입" else (("예금" in a and "보통" not in a) or "적금" in a))]
        for _, r in src.iterrows():
            m = rate.search(str(r["memo"]))
            if not m or not lump.search(str(r["memo"])):
                continue
            pr, rt = r[side], float(m.group(1)) / 100
            later = j[(j["account"].str.contains(inc_word)) & (j["date"] > r["date"]) &
                      ((j["partner"] == r["partner"]) & (r["partner"] != "") | memo.str.contains(re.escape(str(r["account"]))))]
            accr_acc = "미지급비용" if kind == "차입" else "미수수익"
            accr = sum(closing.get(x, 0) for x in accts if accr_acc in x) if has_bal else 0
            if not later.empty or (r["date"] >= cdate):
                continue
            days = (cdate - r["date"]).days
            est = pr * rt * days / 365
            if accr >= est * 0.9:
                continue
            add("B-12", "누락 의심", f"{r['account']}, {'이자비용, 미지급비용' if kind == '차입' else '이자수익, 미수수익'}",
                f"{ymd(r['date'])} {kind} 원금 {won(pr)}원(적요 '{r['memo']}', 전표 {r['voucher']})은 만기 일시 지급 조건인데 결산일까지 "
                f"{days}일 경과분 {'이자' if kind == '차입' else '이자수익'}이 없음. 경과 추정 {won(est)}원(연 {m.group(1)}% × {days}/365)", est)

    # ── B-13 결산 사건 키워드 ─────────────────────────
    def kw(pattern):
        return j[memo.str.contains(pattern)]
    stop = kw(r"중단|개발\s*중지|프로젝트\s*종료|폐기 결정")
    dev = [a for a in accts if "개발비" in a and nat(a) == "자산"]
    if not stop.empty and dev and bal(dev[0]) and bal(dev[0]) > 0 and not has_acct("손상차손"):
        r = stop.iloc[0]
        add("B-13", "확인 필요", f"{dev[0]}, 무형자산손상차손",
            f"적요에 개발 중단 표시('{r['memo']}', 전표 {r['voucher']}, {ymd(r['date'])})가 있는데 개발비 기말 {won(bal(dev[0]))}원에 손상 처리가 없음", bal(dev[0]))
    obs = kw(r"단종|진부|장기\s*체화|불용|폐기 예정")
    inv = [a for a in A["inventory"] if bal(a)]
    if not obs.empty and inv and not (has_acct("평가손실") or has_acct("폐기손실") or has_acct("평가충당금")):
        r = obs.iloc[0]
        add("B-13", "확인 필요", f"{', '.join(inv)}, 재고자산평가손실",
            f"적요에 단종·진부화 표시('{r['memo']}', 전표 {r['voucher']})가 있는데 재고 평가·폐기 손실 처리가 없음(재고 기말 {won(sum(bal(a) for a in inv))}원)",
            sum(bal(a) for a in inv))
    lease = j[j["account"].str.contains("임차료|리스료") & (j["debit"] > 0) & memo.str.contains(r"소유권\s*이전|염가\s*매수|인수\s*조건")]
    if not lease.empty and not has_acct("리스부채"):
        r = lease.iloc[0]
        tot = j[j["account"].str.contains("임차료|리스료") & memo.str.contains(re.escape(str(r["memo"])[:6]))]["debit"].sum()
        add("B-13", "확인 필요", f"전표 {r['voucher']} ({ymd(r['date'])}, {r['account']})",
            f"적요 '{r['memo']}' — 소유권 이전 조건 리스는 금융리스인데 임차료로 처리(같은 리스 당기 합계 {won(tot)}원), 리스부채 계정 없음", tot)
    so = kw(r"주식매수선택권|스톡옵션|스톡 옵션")
    if not so.empty and not (has_acct("주식선택권") or has_acct("주식보상")):
        r = so.iloc[0]
        add("B-13", "확인 필요", "주식보상비용, 주식선택권", f"적요에 주식매수선택권 부여 표시('{r['memo']}', 전표 {r['voucher']})가 있는데 주식보상비용 인식 없음")
    for a in sorted(x for x in accts if "충당부채" in x and "퇴직" not in x):
        stem = a.replace("충당부채", "")
        exp = j[(j["account"].str.contains(stem + "비")) & (j["debit"] > 0)]
        moved = j[(j["account"] == a)][["debit", "credit"]].sum().sum()
        if stem and not exp.empty and moved == 0 and abs(opening.get(a, 0)) > 0:
            add("B-13", "누락 의심", f"{a}, {exp['account'].iloc[0]}",
                f"{a} 기초 {won(abs(opening.get(a, 0)))}원이 있는데 {exp['account'].iloc[0]} {won(exp['debit'].sum())}원을 비용으로만 처리하고 충당부채는 변동 없음"
                "(사용·재추정 없음)", exp["debit"].sum())

    # ── B-16 거래처 동시 잔액(당기 전표 기준) ──────────
    recv = set(A["receivables"])
    adv = {a for a in accts if a in ("선수금",) or a.endswith("선수금")}
    if adv and (j["partner"] != "").any():
        def pbal(names, debit_side):
            x = j[j["account"].isin(names) & (j["partner"] != "")]
            s = x.groupby("partner")[["debit", "credit"]].sum()
            return (s["debit"] - s["credit"]) if debit_side else (s["credit"] - s["debit"])
        rb, ab = pbal(recv, True), pbal(adv, False)
        for p in sorted(set(rb.index) & set(ab.index)):
            if rb[p] > 0 and ab[p] > 0:
                amt = min(rb[p], ab[p])
                add("B-16", "정리 필요", f"{p} 외상매출금·선수금",
                    f"거래처 {p}: 당기 전표 기준 매출채권 {won(rb[p])}원과 선수금 {won(ab[p])}원이 함께 남음 — 계약금을 기성 대금에 충당했다면 대체 필요", amt)

    # ── A-4 계정–적요 불일치 사전 ─────────────────────
    rules = [
        (r"세금과공과", r"중간예납|원천징수|법인세", "누락 의심", "법인세 중간예납·원천징수는 비용이 아니라 선납세금"),
        (r"세금과공과|지급수수료", r"취득세|등록면허세|등록세|보존등기|소유권이전", "확인 필요", "자산 취득 관련 세금·등기비는 자산 취득원가(10.8⑺)"),
        (r"잡이익|영업외수익", r"보조금|지원금", "확인 필요", "자산 취득용 정부보조금이면 자산 차감 표시(17.5)"),
        (r"^기부금", r"선물|거래처|임차인|접대|고객", "확인 필요", "거래 상대에게 준 선물이면 기업업무추진비"),
        (r"기업업무추진비|접대비", r"후원|기부|사회복지|장학|성금", "확인 필요", "대가 없는 후원이면 기부금"),
        (r"급여|임금", r"연말정산\s*환급|연말정산 환급", "확인 필요", "연말정산 환급액은 예수금(원천세)에서 정리하고 급여 비용이 아님"),
        (r"복리후생비|회의비", r"발주처", "확인 필요", "발주처에 준 것이면 기업업무추진비"),
        # v4.14: 세 블라인드 시험에서 반복해 놓친 적요–계정 불일치(일반 표현)
        (r"임차료|관리비|지급수수료|소모품비|수선비", r"보증금", "확인 필요", "보증금은 돌려받을 돈이라 비용이 아니라 임차보증금(자산)"),
        (r"잡이익|잡수익|영업외수익", r"보증금", "확인 필요", "보증금을 받거나 돌려받은 것은 수익이 아님 — 받은 보증금은 돌려줄 부채(예수·가맹·임대보증금), 돌려받은 것은 임차보증금(자산) 감소"),
        # v4.16: 블라인드 4에서 놓친 적요–계정 불일치(일반 표현)
        (r"광고선전비|판매촉진비|판촉비", r"기부|후원|성금|기탁|장학|불우", "확인 필요", "대가 없이 준 돈이면 기부금(손금 한도 확인)"),
        (r"^선급금", r"선적|B/L|BL\s*No|미착|On\s*Board|선하증권", "확인 필요", "선적이 끝난 수입품 대금이면 선급금이 아니라 미착품(재고자산)"),
        (r"^퇴직급여(?!충당)", r"DB형|확정급여형|DB\s*부담|DB\s*퇴직연금", "확인 필요", "DB형 퇴직연금 부담금은 비용이 아니라 퇴직연금운용자산(퇴직급여충당부채에서 차감 표시)"),
        (r"이자비용", r"원금", "확인 필요", "원금 상환은 비용이 아니라 차입금 감소(적요에 이자 표시가 없으면 원금만 비용 처리한 것)"),
        (r"잡이익|잡수익|영업외수익", r"(?:차량|기계|비품|설비|장비|집기).{0,10}(?:매각|처분|매도|판매)|(?:매각|처분|매도).{0,10}(?:차량|기계|비품|설비|장비)", "확인 필요",
         "유형자산을 판 것이면 장부가액·감가상각누계액을 없애고 차액만 유형자산처분손익"),
        (r"복리후생비|회의비", r"후원|기부|성금|불우|장학|기탁", "확인 필요", "대가 없이 준 돈이면 기부금(손금 한도 확인)"),
        (r"복리후생비|회의비", r"클라이언트|광고주|고객사|바이어|협력사 대표", "확인 필요", "거래 상대에게 쓴 것이면 기업업무추진비"),
    ]
    seen = set()
    for acc_pat, memo_pat, verdict, why in rules:
        x = j[j["account"].str.contains(acc_pat) & memo.str.contains(memo_pat) & ((j["debit"] > 0) | (j["credit"] > 0))]
        for _, r in x.iterrows():
            if (r["voucher"], r["account"]) in seen:
                continue
            if acc_pat.startswith("복리후생") and "거래처" in str(r["memo"]):
                continue   # A-2가 이미 '거래처'를 본다
            if "보조금" in memo_pat and not re.search(r"기계|설비|취득|구축|장비", str(r["memo"])):
                continue   # v4.16: 이 거름은 보조금 규칙에만(전에는 잡이익 규칙 전체에 걸려 보증금 규칙이 꺼져 있었음)
            if acc_pat == r"이자비용" and "이자" in str(r["memo"]):
                continue
            seen.add((r["voucher"], r["account"]))
            amt = r["debit"] or r["credit"]
            add("A-4", verdict, f"전표 {r['voucher']} ({ymd(r['date'])}, {r['account']})",
                f"{r['account']} {won(amt)}원, 적요 '{r['memo']}' — {why}", amt)

    # ── V-2 이자수익 원천징수 ─────────────────────────
    inc = j[j["account"].str.contains("이자수익") & (j["credit"] > 0)]
    if len(inc) >= 2:
        prepaid = set(j[j["account"].str.contains("선납세금") & (j["debit"] > 0)]["voucher"].astype(str) + "|" +
                      j[j["account"].str.contains("선납세금") & (j["debit"] > 0)]["date"].astype(str))
        withp = inc[(inc["voucher"].astype(str) + "|" + inc["date"].astype(str)).isin(prepaid)]
        without = inc[~(inc["voucher"].astype(str) + "|" + inc["date"].astype(str)).isin(prepaid)]
        if len(withp) >= 1:
            for _, r in without[without["credit"] >= 1_000_000].iterrows():
                add("V-2", "확인 필요", f"전표 {r['voucher']} ({ymd(r['date'])}, 이자수익)",
                    f"이자수익 {won(r['credit'])}원에 선납세금(원천징수) 기록이 없음 — 같은 장부의 다른 이자 {len(withp)}건은 선납세금을 잡음. "
                    f"순액으로 계상했다면 총액 추정 {won(r['credit'] / 0.846)}원(법인세 14%+지방세 1.4% 원천징수 가정)", r["credit"] / 0.846 - r["credit"])

    # ── B-10 보강: 외화 거래처 ─────────────────────────
    # v4.16: 외환차손익(결제할 때 생김)은 환산과 별개 — 기말 환산 기록은 '환산' 계정만 본다(블라인드 4 E01·E05)
    fx_gl = sum(j[j["account"].isin([a for a in A["fx_gain_loss"] if "환산" in a]) | j["account"].str.contains("환산")][["debit", "credit"]].sum())
    fxm = memo.str.contains(r"USD|EUR|JPY|CNY|\$|@\s*1[,\d]")
    if fx_gl == 0 and fxm.any():
        mon = [a for a in A["receivables"] + ["외상매입금", "미수금", "미지급금"] if a in accts]
        x = j[j["account"].isin(mon) & fxm & (j["partner"] != "")]
        if not x.empty:
            s = x.groupby(["account", "partner"])[["debit", "credit"]].sum()
            allx = j[j["account"].isin(mon) & j["partner"].isin(set(x["partner"]))].groupby(["account", "partner"])[["debit", "credit"]].sum()
            open_items = []
            for (a, p), _ in s.iterrows():
                v = allx.loc[(a, p)]
                net = (v["debit"] - v["credit"]) if nat(a) == "자산" or a in A["receivables"] or a == "미수금" else (v["credit"] - v["debit"])
                if net > 0:
                    open_items.append((a, p, net))
            if open_items:
                tot = sum(n for *_, n in open_items)
                add("B-10", "확인 필요", ", ".join(sorted({a for a, *_ in open_items})) + ", 외화환산이익, 외화환산손실",
                    "적요에 외화 금액(USD 등·@환율)이 있는 거래처의 화폐성 잔액이 남았는데 외화환산 기록 없음: "
                    + ", ".join(f"{p} {a} {won(n)}원" for a, p, n in open_items[:5]) + f" (합계 {won(tot)}원, 당기 전표 기준)", tot)

    # ── B-11 결산월 귀속분 미계상 ─────────────────────
    mpat = re.compile(r"(?:(20\d\d)\s*년\s*)?(\d{1,2})\s*월\s*분?")
    cm = cdate.month
    tgt = j[j["account"].map(lambda a: nat(a) in ("비용", "수익")) & ~j["account"].isin(A["salary"])]
    tgt = tgt.assign(_m=tgt["memo"].astype(str).map(lambda s: mpat.search(s)))
    tgt = tgt[tgt["_m"].notna()]
    accrued_bal = sum(closing.get(a, 0) for a in A["accrued_expenses"]) if has_bal else 0
    flagged = set()
    b11 = []
    for (acc, prt), g in tgt.groupby(["account", "partner"]):
        lag1 = same = 0
        has_close = has_prev = False
        last_amt = {}
        for _, r in g.iterrows():
            mm = r["_m"]
            n = int(mm.group(2))
            if not 1 <= n <= 12:
                continue
            ry = int(mm.group(1)) if mm.group(1) else (r["date"].year - (1 if n > r["date"].month else 0))
            if ry == y and n == cm:
                has_close = True
            if ry == y - 1 and n == cm and r["date"].year == y:
                has_prev = True   # 전년 결산월분을 당기 1월에 잡음 → 매년 같은 방식이면 12개월분이 이미 비용(수익)
            diff = (r["date"].year - ry) * 12 + r["date"].month - n
            if diff == 1:
                lag1 += 1
            elif diff == 0:
                same += 1
            if ry == y:
                last_amt[n] = last_amt.get(n, 0) + (r["debit"] if nat(acc) == "비용" else r["credit"])
        if has_close or acc in flagged:
            continue
        pattern = "다음 달" if lag1 >= 8 else ("같은 달" if same >= 8 and max(last_amt or {0: 0}) == cm - 1 else None)
        if not pattern:
            continue
        if pattern == "같은 달" and acc in set(A["recurring_expenses"]) | set(A["interest_expense"]):
            continue   # B-2①이 같은 신호를 이미 봄
        est = last_amt.get(cm - 1, 0)
        if est <= 0:
            continue
        if nat(acc) == "비용" and accrued_bal >= est * 0.9 and pattern == "다음 달":
            continue
        flagged.add(acc)
        stems = " ".join(mpat.sub(" ", str(t)) for t in g["memo"])
        b11.append({"acc": acc, "prt": prt, "est": est, "pattern": pattern, "cnt": lag1 if pattern == "다음 달" else same,
                    "ins": bool(re.search(INS, stems)), "prev": has_prev})
    ins = [x for x in b11 if x["ins"]]
    if ins and all(x["prev"] for x in ins):
        ok.append({"기준": "B-11", "내용": f"4대보험 회사부담분 결산월({cm}월)분 — " + ", ".join(f"{x['acc']} 직전 {cm - 1}월분 {won(x['est'])}원" for x in ins),
                   "정상으로 본 이유": f"전년 {cm}월분을 당기 1월에 계상하는 방식을 매년 같게 써서 당기에도 12개월분이 비용에 들어가 있음(손익 영향은 전년·당기 {cm}월분 차이). "
                                "엄밀한 발생주의로는 결산월분을 미지급비용으로 계상하는 것이 원칙이므로 금액이 크면 계상 검토"})
        b11 = [x for x in b11 if not x["ins"]]
        ins = []
    if len(ins) >= 2:   # 4대보험 회사부담분은 계정이 나뉘어도 한 가지 일이라 한 건으로
        tot = sum(x["est"] for x in ins)
        add("B-11", "누락 의심", ", ".join(x["acc"] for x in ins) + ", 미지급비용",
            f"4대보험 회사부담분이 매달 다음 달에 납부·계상되는데 결산월({cm}월)분이 당기에 없음: "
            + ", ".join(f"{x['acc']} 직전 {cm - 1}월분 {won(x['est'])}원" for x in ins) + f" (합계 {won(tot)}원, 실제 금액은 {cm}월분 고지서로 확정)", tot)
        b11 = [x for x in b11 if not x["ins"]]
    for x in b11:
        acc, prt = x["acc"], x["prt"]
        who = f"{prt} " if prt else ""
        add("B-11", "확인 필요" if x["prev"] else "누락 의심", f"{acc}{', 미지급비용' if nat(acc) == '비용' else ', 미수수익'}",
            f"{who}{acc} 적요가 매달 'N월분'으로 {x['pattern']}에 잡히는데({x['cnt']}회) 결산월({cm}월)분이 당기에 없음. "
            f"추정: 직전 {cm - 1}월분 {won(x['est'])}원(실제 금액은 {cm}월분 청구서·고지서로 확정)"
            + (f". 전년 {cm}월분은 당기 1월에 잡아 손익에는 12개월분이 들어 있으나 결산일 {'미지급비용' if nat(acc) == '비용' else '미수수익'}이 빠짐" if x["prev"] else ""), x["est"])

    # ── V-1 부가세 신고서–매입매출장 ───────────────────
    if evidence_dir and (only is None or "V-1" in only):
        try:
            v1(cands, notes, skipped, ok, add, ledger, evidence_dir, y)
        except (ValueError, KeyError) as e:   # v4.16: 신고내역 파일 시트 이름이 달라도 점검 전체가 멈추지 않게
            notes.append(f"V-1 부가세 신고서 대조를 하지 못함: {e}")
    return cands, notes, skipped, ok


def v1(cands, notes, skipped, ok, add, ledger, evidence_dir, y):
    try:
        from check_filings import find_file
    except ImportError:
        find_file = None
    ff = find_file(evidence_dir, "신고내역조회") if find_file else None
    try:
        sheets = pd.ExcelFile(ledger).sheet_names
    except (OSError, ValueError):
        sheets = []
    if not ff or "매입매출장" not in sheets:
        skipped.append({"기준": "V-1", "이유": "신고내역조회의 부가세 신고 또는 장부의 매입매출장 시트가 없어 부가세 신고서와 장부를 대조하지 못함"})
        return
    fl = pd.read_excel(ff, sheet_name="국세 신고내역")
    fl = fl[(fl["세목"].astype(str).str.contains("부가가치세")) & fl["과세표준"].notna()]
    mm = pd.read_excel(ledger, sheet_name="매입매출장")
    d = pd.to_datetime(mm["일자"], errors="coerce")
    mm = mm.assign(y=d.dt.year, m=d.dt.month, code=pd.to_numeric(mm["유형코드"], errors="coerce"))
    for c in ("공급가액", "부가세"):
        mm[c] = pd.to_numeric(mm[c], errors="coerce").fillna(0)
    n_cmp = 0
    for _, r in fl.iterrows():
        m = re.match(r"(\d{4})\s*년\s*(\d)\s*기\s*(예정|확정)", str(r["과세기간(귀속)"]))
        if not m or int(m.group(1)) != y:
            continue
        a, b = VAT_PER[f"{m.group(2)}기{m.group(3)}"]
        x = mm[(mm["y"] == y) & (mm["m"] >= a) & (mm["m"] <= b)]
        s, p = x[x["code"] < 50], x[x["code"] >= 50]
        zero = s[s["유형"].astype(str).isin(["영세", "수출"])]["공급가액"].sum()
        taxable = s[~s["유형"].astype(str).isin(["영세", "수출", "면세"])]["공급가액"].sum()
        out_tax = s["부가세"].sum()
        in_tax = p[~p["유형"].astype(str).isin(["불공", "면세"])]["부가세"].sum()
        f = {k: float(pd.to_numeric(r.get(k), errors="coerce") or 0) for k in ("과세표준", "영세율과세표준", "매출세액", "매입세액")}
        n_cmp += 1
        label = f"{y}년 {m.group(2)}기 {m.group(3)}({a}~{b}월)"
        dz = f["영세율과세표준"] - zero
        dt = f["과세표준"] - taxable
        if abs(dt - f["영세율과세표준"]) <= 1000 and abs(dt) > 1000:
            dt = 0   # 신고 과세표준에 영세율분을 포함해 적은 경우
        diffs = []
        if abs(dt) > 1000 or abs(f["매출세액"] - out_tax) > 1000:
            diffs.append(("매출 과세표준", f["과세표준"], taxable, dt))
        if abs(dz) > 1000:
            diffs.append(("영세율 과세표준", f["영세율과세표준"], zero, dz))
        if abs(f["매입세액"] - in_tax) > 1000:
            diffs.append(("매입세액", f["매입세액"], in_tax, f["매입세액"] - in_tax))
        for what, fv, lv, dv in diffs:
            add("V-1", "누락 의심" if dv > 0 else "확인 필요", f"부가세 신고 {label} {what}",
                f"신고서 {what} {fv:,.0f}원, 매입매출장 같은 기간 {lv:,.0f}원, 차이 {dv:,.0f}원 — "
                + ("신고가 더 큼: 장부에 빠진 매출·매입(또는 간주임대료 등 장부 밖 과세표준)이 있는지 확인" if dv > 0 else
                   "장부가 더 큼: 신고 누락(수정신고 대상) 또는 장부 중복 확인"), abs(dv))
    notes.append(f"부가세 신고서 대조(V-1): {y}년 신고 {n_cmp}건을 매입매출장 같은 기간 합계와 맞춤(신고 과세표준에 영세율분이 포함된 경우도 같게 봄)")
