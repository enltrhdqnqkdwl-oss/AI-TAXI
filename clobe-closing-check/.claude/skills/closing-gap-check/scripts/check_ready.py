"""자료 준비 점검(스킬 v4.6): 결산 점검을 시작하기 전에 자료가 '빠짐없이' 모였는지 본다.

왜 만들었나(2026-12-01): 클로브 피드백 — 실무에서는 결산 점검 전에 자료가 다 준비됐는지부터 확인한다.
파일이 '있나'만 보던 준비 확인을 '빠짐없이 다 있나'로 넓힌다. 장부는 고치지 않고 읽기만 한다.

보는 것
1. 장부 자체: 전표가 빈 달, 결산월 전표, 차변·대변 합계, 기초잔액·잔액 불일치, 결산정리 흔적(결산 전 장부인지)
2. 증빙이 기간을 다 덮나: 통장·카드·세금계산서(매출·매입)·급여대장이 1월~결산월을 다 덮는지, 결산일 가까이까지 왔는지
3. 빠진 계좌·카드: 통장 기말 잔액 합계 vs 장부 예금 기말, 장부에 나오는 카드사 vs 올린 카드 이용내역
4. 결산 자료: 장부 신호로 필요한 자료(고정자산 대장, 재고 실사표, 퇴직금 추계액, 차입금 약정, 채권 명세,
   임대현황표, 공사현장 대장)를 정하고 증빙 폴더에 있는지 본다
결과: 항목별 상태(준비됨 / 확인 필요 / 없음)와 없으면 못 보는 기준, 전체 판정, 수임처에 보낼 자료 요청 문구 초안

사용: python check_ready.py 장부.xlsx 준비점검.json [--format 형식.json] [--evidence-dir 폴더] [--company-info ...] [--stage "결산 전"]
     [--prev 지난번준비점검.json]   ← 자료가 일부만 왔을 때: 받은 것은 빼고 남은 것만 다시 부탁하는 '재요청 문구'(v4.15)
"""
import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import check_ledger as CL  # noqa: E402
from check_evidence import read_bank, read_card, read_invoices, files, nfc  # noqa: E402


def won(x):
    return f"{x:,.0f}"


def months_text(ms):
    """이어진 달은 묶어서(v4.14, 카톡 요청 문구용): [1..12] → '1~12월', [3, 5, 6, 7] → '3월, 5~7월'"""
    ms = sorted({int(m) for m in ms})
    out, i = [], 0
    while i < len(ms):
        k = i
        while k + 1 < len(ms) and ms[k + 1] == ms[k] + 1:
            k += 1
        out.append(f"{ms[i]}~{ms[k]}월" if k > i else f"{ms[i]}월")
        i = k + 1
    return ", ".join(out)


NON_SALES = r"이자|잡이익|잡수입|배당|처분이익|환산이익|외환차익|보험차익|환입|채무면제|자산수증|평가이익"


def size_of(j, nature, cdate, A):
    """매출(영업외 수익을 뺀 수익 계정)과 법인세비용차감전이익. 계정 성격을 모르면 None"""
    if not nature:
        return None, None
    jy = j[j["date"].dt.year == cdate.year]
    mv = jy.groupby("account")[["debit", "credit"]].sum()
    rev = {a: float(mv.loc[a, "credit"] - mv.loc[a, "debit"]) for a in mv.index if nature.get(a) == "수익"}
    exp = {a: float(mv.loc[a, "debit"] - mv.loc[a, "credit"]) for a in mv.index if nature.get(a) == "비용" and a not in A["income_tax_expense"]}
    sales = sum(v for a, v in rev.items() if not re.search(NON_SALES, a))
    return round(sales), round(sum(rev.values()) - sum(exp.values()))


def analyze(ledger, evidence_dir=None, fmt=None, config=None, company_info=None, stage=None):
    """자료 준비 점검 한 회사분. 결과 dict(판정·항목·자료 요청 문구·매출·이익·지적 수)를 돌려준다."""
    class a:   # main()과 같은 이름을 쓰려고
        pass
    a.ledger, a.evidence_dir = ledger, evidence_dir
    fmt = fmt or CL.detect_format(ledger)
    cfg = CL.merged_config(config or str(HERE.parent / "config.json"), fmt)
    info = CL.load_company_info(company_info, ledger) if company_info else {}
    if stage:
        info = dict(info or {}, **{"결산 단계": stage})
    res = CL.run(ledger, cfg, info or None)
    j, st = CL.LAST_JOURNAL, CL.LAST_STATE
    closing, nature, has_bal, cdate, pre = st["closing"], st["nature"], st["has_bal"], st["cdate"], st["pre"]
    A = cfg["accounts"]
    y, cm = cdate.year, cdate.month
    jy = j[j["date"].dt.year == y]
    need_months = list(range(1, cm + 1))
    accts = set(j["account"]) | set(nature)
    ev = Path(a.evidence_dir) if a.evidence_dir else None
    company = str(info.get("회사명") or info.get("상호") or "") if info else ""
    if not company:
        m = re.search(r"분개장_([^_]+)_", nfc(Path(a.ledger).name))
        company = m.group(1) if m else nfc(Path(a.ledger).stem)

    items = []

    def add(group, name, status, why, blocks="", ask=""):
        items.append({"구분": group, "항목": name, "상태": status, "근거": why, "없으면 못 보는 것": blocks, "요청": ask})

    def bal(acc):
        return abs(float(closing.get(acc, 0) or 0))

    # ── 1. 장부 자체 ──
    cnt = jy.groupby(jy["date"].dt.month).size().to_dict()
    empty = [m for m in need_months if not cnt.get(m)]
    add("장부", "전표 기간", "없음" if cm in empty else ("확인 필요" if empty else "준비됨"),
        (f"전표가 없는 달: {months_text(empty)}" if empty else f"1~{cm}월 전표 모두 있음") + f" (전표 {len(jy):,}줄)",
        "결산월 전표가 없으면 결산 점검 전체", f"{months_text(empty)} 전표 입력" if empty else "")
    dsum, csum = float(j["debit"].sum()), float(j["credit"].sum())
    add("장부", "차변·대변 합계", "준비됨" if abs(dsum - csum) < 1 else "없음",
        f"차변 {won(dsum)} / 대변 {won(csum)}" + ("" if abs(dsum - csum) < 1 else f" — 차이 {won(dsum - csum)}"),
        "잔액이 틀리면 잔액 기반 기준 전체", "" if abs(dsum - csum) < 1 else "전표 내보내기가 잘리지 않았는지 다시 내보내기")
    mism = [n for n in res["데이터 참고사항"] if str(n).startswith("잔액 불일치")]
    if not has_bal:
        add("장부", "기초잔액(계정별 잔액)", "없음", "계정별 기초·기말 잔액을 읽지 못함", "감가상각·충당금·법인세 등 잔액 기반 기준", "기초잔액(전기 이월) 자료")
    else:
        add("장부", "기초잔액·잔액 맞음", "확인 필요" if mism else "준비됨",
            f"잔액 불일치 {len(mism)}개 계정 (예: {mism[0][8:60]})" if mism else "기초잔액 + 전표 = 기말 잔액이 맞음",
            "잔액이 틀린 계정의 판단", "전기 결산 확정 잔액과 기초잔액 대조" if mism else "")
    traces = float(jy.loc[jy["account"].isin(A["depreciation_expense"] + A["income_tax_expense"]), "debit"].sum())   # 결산정리 흔적
    stage_note = "결산 전 장부(결산정리 분개 전)로 점검" if pre else ("결산정리 흔적 없음 — 결산 전 장부라면 결산 단계를 '결산 전'으로" if traces == 0 else "결산정리 분개가 들어간 장부")
    add("장부", "결산 단계", "준비됨" if pre or traces > 0 else "확인 필요", stage_note, "", "")

    # ── 2·3. 증빙 기간·빠진 계좌·카드 ──
    def cover(name, dates, blocks, ask_name):
        if dates is None or len(dates) == 0:
            add("증빙", name, "없음", "파일이 없거나 읽지 못함", blocks, f"{ask_name} (1~{cm}월)")
            return
        d = pd.to_datetime(pd.Series(dates))
        d = d[d.dt.year == y]
        got = sorted(set(d.dt.month))
        miss = [m for m in need_months if m not in got]
        last = d.max()
        late = (cdate - last).days if pd.notna(last) else 999
        if miss:
            add("증빙", name, "확인 필요", f"빠진 달: {months_text(miss)} (마지막 {last:%Y-%m-%d})", blocks, f"{ask_name} {months_text(miss)}분")
        elif late > 10:
            add("증빙", name, "확인 필요", f"마지막 거래 {last:%Y-%m-%d} — 결산일까지 {late}일 비어 있음", blocks, f"{ask_name} {last:%m/%d} 이후 ~ 결산일")
        else:
            add("증빙", name, "준비됨", f"1~{cm}월 다 있음 (마지막 {last:%Y-%m-%d})", blocks, "")

    if ev is None:
        add("증빙", "증빙 폴더", "없음", "증빙 폴더를 주지 않음 — 장부만으로 점검", "통장·카드·세금계산서·원천세·인건비 대조(X·W·E)", "통장·카드·세금계산서·신고내역조회·급여대장")
    else:
        b, bnames = read_bank(ev)
        cover("통장 거래내역", None if b is None else b["date"], "X-1 통장–장부 대조", "통장 거래내역")
        if b is not None and has_bal:
            last_bal = b.sort_values("date").groupby("file")["bal"].last().sum()
            led = sum(bal(x) for x in accts if ("예금" in x and not any(k in x for k in ("정기", "적금", "예수", "외화"))) or x in ("당좌예금", "보통예금"))
            if led > 0 and abs(led - last_bal) > max(1000, led * 0.01):
                add("증빙", "계좌 빠짐 확인", "확인 필요", f"통장 기말 잔액 합계 {won(last_bal)} vs 장부 예금 기말 {won(led)} — 차이 {won(led - last_bal)} (빠진 계좌가 있거나 기간이 덜 옴)",
                    "X-1 빠진 계좌의 거래", "장부의 모든 예금 계좌 거래내역(계좌번호 확인)")
            elif led > 0:
                add("증빙", "계좌 빠짐 확인", "준비됨", f"통장 기말 잔액 합계 = 장부 예금 기말 ({won(led)})", "", "")
        # 장부 거래처에 나오는 은행 이름(예: 신한은행(연구비)) vs 통장 파일
        def keys(name):   # 'NH농협은행' → NH농협·NH·농협 (파일 이름에 하나라도 있으면 같은 은행·카드로 봄)
            base = re.sub(r"은행|카드|\s", "", name)
            ks = {base, re.sub(r"[A-Za-z]", "", base)} | set(re.findall(r"[A-Za-z]+", base))
            return {k for k in ks if len(k) >= 2}
        def listed(field):   # 수임처 기본정보의 '주거래 계좌'·'법인카드'(예: 'IBK기업은행 024-… / 신한은행 110-…(연구비 전용)')
            v = str((info or {}).get(field) or "")
            return [re.split(r"\s", s.strip())[0] for s in v.split("/") if s.strip() and s.strip() != "nan"]
        banks = sorted({re.sub(r"\(.*\)", "", p).strip() for p in j.loc[j["account"].str.contains("예금"), "partner"].astype(str) if re.search(r"은행|IBK|KB|NH|농협|신협|새마을", p)})
        src = {bk: "장부 예금 거래처" for bk in banks}
        for bk in listed("주거래 계좌"):
            if not any(keys(bk) & keys(x) for x in src):
                src[bk] = "수임처 기본정보 주거래 계좌"
        for bk, where in src.items():
            if not any(k in n for k in keys(bk) for n in bnames):
                add("증빙", f"통장: {bk}", "없음", f"{where}에 '{bk}'가 있는데 그 은행 거래내역 파일이 없음", "X-1 그 계좌의 거래", f"{bk} 거래내역 (1~{cm}월)")
        c, cnames = read_card(ev)
        cover("법인카드 이용내역", None if c is None else c["date"], "X-2 카드–장부 대조", "법인카드 이용내역")
        cardcos = sorted({re.sub(r"\(.*\)|\s.*", "", p).strip() for p in j["partner"].astype(str) if "카드" in p and "가맹" not in p})
        csrc = {co: "장부 거래처" for co in cardcos}
        for co in listed("법인카드"):
            if not any(keys(co) & keys(x) for x in csrc):
                csrc[co] = "수임처 기본정보 법인카드"
        for co, where in csrc.items():
            if keys(co) and not any(k in n for k in keys(co) for n in cnames):
                add("증빙", f"카드: {co}", "없음", f"{where}에 '{co}'가 있는데 그 카드 이용내역이 없음", "X-2 그 카드의 사용분", f"{co} 법인카드 이용내역 (1~{cm}월)")
        for side in ("매출", "매입"):
            x = read_invoices(ev, side)
            cover(f"전자세금계산서 {side}", None if x is None else x["date"], f"X-3 {side} 세금계산서 대조", f"홈택스 전자세금계산서 {side} 목록")
        from check_payroll import _read_payroll
        p = _read_payroll(ev) if (jy["account"].isin(A["salary"])).any() else None
        if (jy["account"].isin(A["salary"])).any():
            if p is None:
                add("증빙", "급여대장", "없음", "장부에 급여가 있는데 급여대장이 없음", "E-1 인건비 누락 · E-2 제조원가 분류 · W-2 원천세 대조", f"급여대장 (1~{cm}월)")
            elif isinstance(p, str):   # v4.10: 파일은 있으나 열을 못 읽음
                add("증빙", "급여대장", "확인 필요", f"{p}는 있으나 지급일·지급 금액 열을 찾지 못함", "E-1 인건비 누락 · E-2 제조원가 분류 · W-2 원천세 대조",
                    "급여대장을 지급일·귀속연월·지급합계 열이 있는 형식으로")
            else:
                gm = sorted({int(s[5:7]) for s in p["귀속"] if s[:4] == str(y)})
                miss = [m for m in need_months if m not in gm]
                add("증빙", "급여대장", "확인 필요" if miss else "준비됨", f"빠진 귀속월: {months_text(miss)}" if miss else f"1~{cm}월 귀속분 다 있음",
                    "E-1 인건비 누락", f"급여대장 {months_text(miss)} 귀속분" if miss else "")
        has_filing = bool(files(ev, ("신고내역조회",)))
        add("증빙", "신고내역조회(원천세)", "준비됨" if has_filing else "없음", "홈택스 신고내역조회 있음" if has_filing else "원천세·지급명세서 신고 내역이 없음",
            "W-1 지급명세서 · W-2 원천세 · W-3 지방소득세", "" if has_filing else "홈택스 신고내역조회(원천세·지급명세서)")

    # ── 4. 결산 자료(장부 신호로 필요한 것만) ──
    def need(name, signal, words, blocks, ask):
        if not signal:
            return
        have = bool(ev) and bool(files(ev, words, exts=(".xlsx", ".xls", ".csv", ".pdf")))
        add("결산 자료", name, "준비됨" if have else "없음", ("있음" if have else "필요한데 없음") + f" — {signal}", blocks, "" if have else ask)

    tang = [x for x in accts if any(t in x for t in A["tangible_assets"]) and "누계액" not in x and bal(x) > 0
            and x not in A.get("tangible_excluded", []) and nature.get(x, "자산") == "자산"]   # '건물관리비'(비용) 제외
    need("고정자산 대장", f"유형자산 {', '.join(sorted(tang)[:4])}" if tang else "", ("고정자산", "감가상각", "자산대장"),
         "B-1 감가상각 금액 확정(내용연수·취득일·누계액)", "고정자산 대장(자산별 취득일·취득가·내용연수·상각방법·누계액)")
    inv = [x for x in A["inventory"] if x in accts and bal(x) > 0]
    need("재고 실사표", f"재고 {', '.join(inv)}" if inv else "", ("재고", "실사", "수불"), "B-7 매출원가 대체", "기말 재고 실사표(품목·수량·금액)")
    rl = [x for x in A["retirement_liability"] if x in accts]
    if (jy["account"].isin(A["salary"])).any():
        need("퇴직금 추계액", "급여가 있음" + (f", {rl[0]} 있음" if rl else ""), ("퇴직", "추계"), "B-5 퇴직급여 금액 확정", "직원별 퇴직금 추계액(DB형) 또는 DC 부담금 내역")
    loans = [x for x in A["borrowings"] if bal(x) > 0]
    need("차입금 약정·이자 내역", f"{', '.join(loans)} 기말 {won(sum(bal(x) for x in loans))}" if loans else "", ("차입", "대출", "약정", "이자"),
         "B-2 경과 이자 · 장기차입금 유동성 대체", "차입금 약정서(이율·이자 지급일·만기)와 대출 이자 내역")
    recv = [x for x in A["receivables"] if bal(x) > 0]
    need("거래처별 채권 잔액", f"{', '.join(recv)} 기말 {won(sum(bal(x) for x in recv))}" if recv else "", ("거래처별잔액", "채권", "연령"),
         "B-4 대손충당금 · X-4 거래처원장 대조", "거래처별 채권·채무 잔액(거래처원장)")
    rent = [x for x in accts if re.search(r"임대료수입|임대수입|임대수익|관리비수입", x)]
    need("임대현황표", "임대료 매출 계정이 있음" if rent else "", ("임대현황", "임대차", "임차인"), "L-1 임차인별 임대료 대조 · L-2 간주임대료", "임대현황표(임차인·보증금·월세·관리비·입주일)")
    con = [x for x in accts if re.search(r"공사수입|공사수익|공사미수|공사선수", x)]
    need("공사현장 관리대장", "공사 매출 계정이 있음" if con else "", ("공사현장", "현장목록"), "C-1 준공 현장 매출 · C-2 진행기준", "공사현장 관리대장(현장·도급액·청구액·상태·준공일)")

    # ── 판정·요청 문구 ──
    bad_book = [x for x in items if x["구분"] == "장부" and x["상태"] == "없음"]
    lacking = [x for x in items if x["상태"] != "준비됨"]
    verdict = ("장부부터 확인" if bad_book else "자료 요청 후 점검 (지금도 있는 자료로 점검은 가능)" if lacking else "바로 점검 가능")
    asks = [x["요청"] for x in items if x["요청"]]
    # v4.14: 카드사·은행을 집어 요청한 줄이 있으면 일반 줄('법인카드 이용내역 (…)'·'통장 거래내역 (…)')은 빼서 같은 자료를 두 번 요청하지 않음
    named_card = any(re.match(r"\S+ 법인카드 이용내역 \(", t) for t in asks)
    named_bank = any(re.match(r"\S+ 거래내역 \(", t) and not t.startswith("통장 ") for t in asks)
    asks = [t for t in asks if not (named_card and t.startswith("법인카드 이용내역 (")) and not (named_bank and t.startswith("통장 거래내역 ("))]
    msg = ""
    if asks:
        msg = (f"안녕하세요. {company} {y}년 결산을 준비하고 있습니다.\n정확한 결산을 위해 아래 자료를 보내 주시면 감사하겠습니다.\n\n"
               + "\n".join(f"{i}. {t}" for i, t in enumerate(dict.fromkeys(asks), 1))
               + "\n\n이미 보내 주신 자료가 있다면 알려 주세요. 감사합니다.")
    sales, profit = size_of(j, nature, cdate, A)
    PRI = {"누락 의심": 1, "오류 의심": 1, "중복 의심": 1, "세무 리스크 경고": 2, "결산정리 필요": 2, "확인 필요": 3}
    found = sorted(res["후보"], key=lambda f: PRI.get(f["판정"], 9))
    out = {"회사": company, "결산일": f"{cdate:%Y-%m-%d}", "판정": verdict, "매출": sales, "법인세비용차감전이익": profit,
           "지적 수": len(res["후보"]), "먼저 볼 지적": list(dict.fromkeys(f"{f['오류 유형']}({f['판정']})" for f in found))[:2],
           "준비됨": sum(x["상태"] == "준비됨" for x in items), "확인 필요": sum(x["상태"] == "확인 필요" for x in items), "없음": sum(x["상태"] == "없음" for x in items),
           "항목": items, "자료 요청 문구": msg}
    return out


def _req_name(n):
    m = re.match(r"카드: (.+)$", n)
    if m:
        return f"{m.group(1)} 이용내역"
    m = re.match(r"통장: (.+)$", n)
    if m:
        return f"{m.group(1)} 거래내역"
    return re.sub(r"\(원천세\)$", "", n)


def remind_msg(out, prev):
    """v4.15 재요청 문구: 지난번 준비 점검(prev)에서 요청한 자료 중 받은 것은 고맙다고, 남은 것만 '한 번만 더' 부탁.
    일부 달만 온 자료는 남은 달만 다시 요청('(나머지 달만 부탁드려요)'). 체험 페이지 v11.9 '재요청 문구 작성하기'와 같은 규칙."""
    now = [x for x in out["항목"] if x["요청"]]
    asks = [t for t in dict.fromkeys(x["요청"] for x in now)]
    named_card = any(re.match(r"\S+ 법인카드 이용내역 \(", t) for t in asks)
    named_bank = any(re.match(r"\S+ 거래내역 \(", t) and not t.startswith("통장 ") for t in asks)
    asks = [t for t in asks if not (named_card and t.startswith("법인카드 이용내역 (")) and not (named_bank and t.startswith("통장 거래내역 ("))]
    p_items = [x for x in (prev or {}).get("항목", []) if x.get("요청")]
    pn = [x["항목"] for x in p_items]
    lump = "증빙" in pn   # 지난번에 증빙을 통째로 요청했으면 지금 준비된 증빙은 모두 받은 것
    now_names = {x["항목"] for x in now}
    got = [_req_name(x["항목"]) for x in out["항목"] if x["상태"] == "준비됨" and x["구분"] != "장부" and x["항목"] != "계좌 빠짐 확인"
           and ((lump and x["구분"] == "증빙") or x["항목"] in pn)]
    got += [_req_name(n) for n in pn if n != "증빙" and n not in now_names]
    got = list(dict.fromkeys(got))
    if any(g.endswith("카드 이용내역") and g != "법인카드 이용내역" for g in got):   # '신한카드 이용내역'이 있으면 일반 '법인카드 이용내역'은 같은 자료
        got = [g for g in got if g != "법인카드 이용내역"]
    if any(g.endswith(" 거래내역") and g != "통장 거래내역" for g in got):
        got = [g for g in got if g != "통장 거래내역"]
    part ={x["요청"] for x in now if any(p["항목"] == x["항목"] and p["요청"] != x["요청"] for p in p_items)}
    y = (out.get("결산일") or "")[:4]
    hi = f"안녕하세요. {out.get('회사') or ''} {y}년 결산 자료 보내 주셔서 감사합니다.\n".replace("  ", " ")
    thanks = f"보내 주신 {', '.join(got)} 잘 받았습니다.\n" if got else ""
    if not asks:
        return hi + thanks + "요청드린 자료를 모두 받았습니다. 받은 자료로 결산을 진행하겠습니다. 감사합니다."
    return (hi + thanks + "확인해 보니 아래 자료가 아직 없어 한 번만 더 부탁드립니다.\n\n"
            + "\n".join(f"{i}. {t}" + (" (나머지 달만 부탁드려요)" if t in part else "") for i, t in enumerate(asks, 1))
            + "\n\n이미 보내 주셨다면 파일 이름만 알려 주세요. 다시 확인하겠습니다. 감사합니다.")


def main():
    ap = argparse.ArgumentParser(description="결산 점검 전 자료 준비 점검")
    ap.add_argument("ledger")
    ap.add_argument("out")
    ap.add_argument("--format", default=None)
    ap.add_argument("--config", default=None)
    ap.add_argument("--company-info", default=None)
    ap.add_argument("--evidence-dir", default=None)
    ap.add_argument("--stage", default=None)
    ap.add_argument("--prev", default=None, help="지난번 자료 준비 점검 결과 json — 주면 남은 자료만 다시 부탁하는 재요청 문구도 만듦(v4.15)")
    a = ap.parse_args()
    out = analyze(a.ledger, a.evidence_dir, a.format, a.config, a.company_info, a.stage)
    if a.prev:
        out["재요청 문구"] = remind_msg(out, json.loads(Path(a.prev).read_text(encoding="utf-8")))
    company, items, verdict, msg, cdate = out["회사"], out["항목"], out["판정"], out["자료 요청 문구"], out["결산일"]
    Path(a.out).write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    mark = {"준비됨": "✅", "확인 필요": "⚠️", "없음": "❌"}
    print(f"[자료 준비 점검] {company} 결산일 {cdate} — {verdict} (준비됨 {out['준비됨']} · 확인 필요 {out['확인 필요']} · 없음 {out['없음']})")
    for x in items:
        print(f"  {mark[x['상태']]} [{x['구분']}] {x['항목']}: {x['근거']}" + (f"  → 없으면: {x['없으면 못 보는 것']}" if x["상태"] != "준비됨" and x["없으면 못 보는 것"] else ""))
    if msg and not a.prev:
        print("\n[자료 요청 문구 초안]\n" + msg)
    if a.prev:
        print("\n[재요청 문구 초안]\n" + out["재요청 문구"])


if __name__ == "__main__":
    main()
