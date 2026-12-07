"""누적형 진단(스킬 v4.8): 같은 회사의 지난 점검 결과를 GitHub에 쌓아 두고, 다음 점검 때 지난 기와 비교한다.

왜 만들었나(2026-12-06): 발표 때 말한 '누적형 진단'. 한 번 점검하고 끝나는 게 아니라 같은 회사를 해마다 이어서 본다.
- H-1 매달 있던 거래 빠짐: 지난 기에 매달 있던 거래(계정 + 거래처)가 올해 어떤 달에 없음
- H-3 지난 점검 이월 확인: 올해 기초잔액이 지난 기 기말과 다르거나, 지난 점검의 수정분개가 기초잔액에 반영되지 않음
- 지난 점검 표시: 올해 지적이 지난 점검에서도 나왔으면 후보에 '지난 점검'을 붙인다(반복 오류)
- 지난 회계정책: 지난 점검에서 쓴 조정입력(내용연수·상각방법·대손 설정률 등)을 넘겨 1-1단계에서 다시 쓰고, 바뀌면 알린다
- 누적 학습(내부용, 보고서·화면에 안 냄): 모든 기록을 모아 기준별·업종별·테마별로 맞음/오탐 비율과 자주 나오는 오류를 세고,
  기준 업데이트 제안(오탐이 많은 기준, 새 규칙 후보, 계정 묶음 추가 후보)을 만든다

저장(GitHub): 장부 원본은 올리지 않는다. 점검 결과 요약(회사명·결산일·업종·지적 목록과 처리 여부·계정별 기말 잔액·
매달 반복 거래·회계정책)만 `누적기록/기록/*.json`에 새 파일로 쌓고, 저장소의 `closing-history` 브랜치에 올린다(main과 따로).

사용:
  python history.py sync  [--history-dir 폴더]                 # GitHub의 기록을 내려받음(새 파일만)
  python history.py save  장부.xlsx 검토결과.json [--report 보고서.xlsx] [--adjust-input 조정입력.json]
                          [--format ...] [--company-info ...] [--stage ...] [--industry ...] [--history-dir 폴더] [--push]
  python history.py learn [--history-dir 폴더] [--out 학습요약.json]   # 누적 학습(내부용)
  python history.py push  [--history-dir 폴더]                 # 쌓인 기록을 GitHub에 올림
check_ledger.py는 누적기록 폴더에 기록이 있으면 자동으로 비교한다(`--no-history`로 끔).
"""
import argparse
import json
import os
import re
import statistics
import subprocess
import sys
import tempfile
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

VERSION = "v4.9"
RECORD_FORMAT = "closing-history/1"
BRANCH = "closing-history"
REC_DIR = "기록"
DEFAULT_DIR = HERE.parents[3] / "누적기록"   # clobe-closing-check/누적기록

LAW = {
    "H-1": ("재무회계개념체계(발생기준) [원문 미확인] / 참고: K-IFRS 재무보고를 위한 개념체계 문단 1.17(현금 수취·지급 기간과 달라도 "
            "영향이 발생한 기간에 인식) [확인 2026-11-15 회계위키]",
            "법인세법 제40조 제1항 [확인 2026-11-13 국가법령정보센터]",
            "빠진 달의 거래를 증빙(계약서·청구서·통장)으로 확인해 입력하고, 결산월분이 아직 안 나갔으면 (차) 해당 비용 / (대) 미지급비용"),
    "H-3": ("일반기업회계기준 제5장 문단 5.19(전기 오류는 당기 전기오류수정손익, 중대한 오류는 기초금액에 반영) [확인 2026-11-15 회계위키]",
            "관련 세법 조문 [규정 없음]",
            "지난 기 확정 결산서(재무상태표)와 올해 기초잔액을 대조해 이월을 바로잡고, 지난 점검의 수정분개를 반영하지 않았으면 "
            "전기오류수정손익(중대하면 기초 이익잉여금)으로 반영"),
}
NAME = {"H-1": "매달 있던 거래 빠짐(지난 기 대비)", "H-3": "지난 점검 이월 확인(기초잔액)"}
THEME = [("결산정리", "B"), ("기록 오류", "A"), ("세무 리스크", "WTV"), ("증빙 대조", "XE"), ("업종별", "MRSPCL"), ("누적 비교", "H")]
NON_PL = ("예금", "현금", "미지급", "미수", "예수", "부가세", "선급", "선수", "가지급", "가수", "차입", "카드", "충당", "누계액", "자본", "잉여금")


def nfc(s):
    return unicodedata.normalize("NFC", str(s or "")).strip()


def core(s):
    return re.sub(r"\(주\)|㈜|주식회사|\s", "", nfc(s))


def won(x):
    return f"{x:,.0f}"


def months_text(ms):
    """이어진 달은 묶어서(v4.14): [1..12] → '1~12월', [3, 5, 6, 7] → '3월, 5~7월'"""
    ms = sorted({int(m) for m in ms})
    out, i = [], 0
    while i < len(ms):
        k = i
        while k + 1 < len(ms) and ms[k + 1] == ms[k] + 1:
            k += 1
        out.append(f"{ms[i]}~{ms[k]}월" if k > i else f"{ms[i]}월")
        i = k + 1
    return ", ".join(out)


# ── 회사 찾기·기록 읽기 ──
def company_of(comp, ledger):
    comp = comp or {}
    name = nfc(next((comp[k] for k in ("회사명", "상호", "회사") if comp.get(k)), ""))
    if not name:
        m = re.search(r"분개장_([^_]+)_", nfc(Path(ledger).name))
        name = m.group(1) if m else nfc(Path(ledger).stem)
    biz = re.sub(r"\D", "", str(next((comp[k] for k in ("사업자등록번호", "사업자번호") if comp.get(k)), "")))
    return name, core(name), biz


def load_records(hdir):
    out = []
    d = Path(hdir) / REC_DIR
    if not d.is_dir():
        return out
    for p in sorted(d.glob("*.json")):
        try:
            r = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if r.get("형식") == RECORD_FORMAT:
            r["_file"] = p.name
            out.append(r)
    return out


def same_company(r, ckey, biz):
    return (biz and r.get("사업자번호") == biz) or (ckey and r.get("회사 키") == ckey)


def latest_per_period(records):
    """같은 회사·같은 결산일 기록이 여러 개면(담당자 확인을 채워 다시 저장 등) 가장 늦게 저장한 것만."""
    best = {}
    for r in records:
        k = (r.get("사업자번호") or r.get("회사 키"), r.get("결산일"))
        if k not in best or r.get("저장 시각", "") > best[k].get("저장 시각", ""):
            best[k] = r
    return list(best.values())


def prior_record(records, ckey, biz, cdate_str):
    mine = [r for r in latest_per_period(records) if same_company(r, ckey, biz) and r.get("결산일", "") < cdate_str]
    return max(mine, key=lambda r: (r["결산일"], r.get("저장 시각", ""))) if mine else None


# ── 장부 요약(기록에 넣는 것) ──
def pl_side(acc, nature):
    nat = nature.get(acc, "")
    if nat in ("비용", "수익"):
        return nat
    if nat:
        return None
    if any(k in acc for k in NON_PL):
        return None
    return "수익" if re.search(r"매출|수익|수입", acc) else "비용"


def pair_months(j, nature, year):
    """(계정, 거래처) → {월: 금액}. 비용은 차변−대변, 수익은 대변−차변. 손익 계정만."""
    out = defaultdict(lambda: defaultdict(float))
    jy = j[j["date"].dt.year == year]
    for (acc, partner, m), g in jy.groupby([jy["account"], jy["partner"].fillna("").astype(str), jy["date"].dt.month]):
        side = pl_side(acc, nature)
        if side is None:
            continue
        v = float(g["debit"].sum() - g["credit"].sum())
        out[(acc, nfc(partner))][int(m)] += v if side == "비용" else -v
    return out


def recurring_pairs(j, nature, year, share=0.8):
    jy = j[j["date"].dt.year == year]
    n_months = jy["date"].dt.month.nunique()
    need = max(6, round(n_months * share))
    rows = []
    for (acc, partner), mm in pair_months(j, nature, year).items():
        ms = sorted(m for m, v in mm.items() if v > 0)
        if len(ms) >= need:
            rows.append({"계정": acc, "거래처": partner, "달": ms, "월 금액": round(statistics.median(mm[m] for m in ms)),
                         "월별": {str(m): round(mm[m]) for m in ms}})
    return sorted(rows, key=lambda r: (r["계정"], r["거래처"]))


def odd_accounts(notes):
    for t in notes or []:
        if str(t).startswith("점검 목록에 없지만"):
            body = str(t).split(":", 1)[-1].split("→")[0]
            return [a.strip() for a in body.split(",") if a.strip()]
    return []


def guess_nature(acc):
    """잔액 시트에 없는 계정(수정분개로 새로 생기는 선급비용 등)의 성격을 이름으로 추정"""
    if any(k in acc for k in ("미지급", "예수", "선수", "충당부채", "차입", "부채", "가수")):
        return "부채"
    if any(k in acc for k in ("선급", "미수", "예금", "현금", "채권", "대여", "가지급", "재고", "상품", "제품", "원재료")):
        return "자산"
    return ""


def accounts_in(text, names):
    toks = {nfc(t) for t in re.split(r"[,/·()\[\]\s›>]+", nfc(text)) if t}
    return toks & names


# ── 비교(check_ledger.py가 부름) ──
def run_history(j, st, cfg, pre, ledger, findings, hdir=None, comp=None):
    """반환: (후보, 데이터 참고사항, 점검하지 못한 기준, 정상으로 본 예외, meta). meta['누적 학습']은 내부용."""
    hdir = Path(hdir) if hdir else DEFAULT_DIR
    cands, notes, skipped, ok, meta = [], [], [], [], {}
    records = load_records(hdir)
    if not records:
        return cands, notes, skipped, ok, meta
    cdate, nature, opening, has_bal = st["cdate"], st.get("nature") or {}, st.get("opening") or {}, st.get("has_bal")
    y, cm = cdate.year, cdate.month
    name, ckey, biz = company_of(comp, ledger)
    meta["누적 학습"] = learn(records)
    prev = prior_record(records, ckey, biz, f"{cdate:%Y-%m-%d}")
    if prev is None:
        notes.append(f"누적 진단: '{name}'의 지난 점검 기록이 없어 지난 기와 비교하지 않음(이번 결과를 저장하면 다음 점검부터 비교)")
        return cands, notes, skipped, ok, meta
    pdate = prev["결산일"]
    meta["지난 점검"] = {"결산일": pdate, "결산 단계": prev.get("결산 단계"), "기록": prev["_file"],
                       "지적 수": sum(1 for f in prev.get("지적", []) if f.get("검토") == "유지")}
    if prev.get("회계정책"):
        meta["지난 회계정책"] = prev["회계정책"]
    notes.append(f"누적 진단: 지난 점검({pdate}, {prev.get('결산 단계', '')}) 기록과 비교함 — {prev['_file']}")

    def add(code, verdict, where, evidence, amount=None):
        acc, tax, fix = LAW[code]
        cands.append({"기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where, "근거 데이터": evidence,
                      "금액": None if amount is None else round(float(amount)), "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})

    # H-1 매달 있던 거래 빠짐
    cur = pair_months(j, nature, y)
    by_acc = defaultdict(dict)
    for (acc, partner), mm in cur.items():
        by_acc[acc][partner] = mm
    b2 = {f["위치"] for f in findings if f.get("기준") == "B-2"}
    for rp in prev.get("반복 거래", []):
        acc, partner, med = rp["계정"], rp["거래처"], float(rp["월 금액"])
        expect = [m for m in rp["달"] if m <= cm]
        if len(expect) < 3 or med <= 0:
            continue
        mm = cur.get((acc, partner), {})
        missing = [m for m in expect if mm.get(m, 0) <= 0]
        if not missing:
            continue
        who = f"{partner} " if partner else ""
        monthly = {int(k): float(v) for k, v in (rp.get("월별") or {}).items()} or {m: med for m in rp["달"]}   # v4.8: 달마다 금액이 다른 거래(매출 등)
        p_exp = sum(monthly.get(m, med) for m in expect)
        p_miss = sum(monthly.get(m, med) for m in missing)
        if sum(v for m, v in mm.items() if m in expect) >= p_exp - 0.5 * p_miss:   # 빠진 달 몫까지 다른 달에 들어 있음
            ok.append({"기준": "H-1", "내용": f"{who}{acc} {months_text(missing)} 없음",
                       "정상으로 본 이유": f"다른 달에 합쳐 처리해 올해 합계가 지난 기 같은 달들 합계({won(p_exp)}원) 수준"})
            continue
        others = {p: v for p, v in by_acc.get(acc, {}).items() if p != partner}
        tol = float(cfg.get("thresholds", {}).get("history_partner_swap_tol", 0.2))
        # 거래처 변경: 빠진 달 대부분에 다른 거래처 거래가 있고, 그 달들 합계가 지난 기 같은 달 합계의 ±tol 안
        swap = [p for p, v in others.items()
                if sum(1 for m in missing if v.get(m, 0) > 0) >= max(1, len(missing) - 1)
                and (1 - tol) * p_miss <= sum(v.get(m, 0) for m in missing) <= (1 + tol) * p_miss]
        if swap:
            ok.append({"기준": "H-1", "내용": f"{who}{acc} {months_text(missing)} 없음",
                       "정상으로 본 이유": f"비슷한 금액이 다른 거래처({', '.join(swap[:2])})로 처리됨 — 거래처가 바뀐 것으로 봄"})
            continue
        if missing == [cm] and acc in b2:
            continue   # 결산월분은 B-2(미지급비용)가 이미 봄
        present = sorted(m for m, v in mm.items() if v > 0)
        base = f"지난 기({pdate[:4]}) {who}{acc} {len(rp['달'])}개월 매달 발생(월 {won(med)}원)"
        amt = f"지난 기 같은 달 금액 {won(p_miss)}원"
        if not present:
            add("H-1", "확인 필요", acc, f"{base} → 올해 한 번도 없음 (거래 종료·계정 변경인지 확인, {amt})", p_miss)
        elif missing == list(range(missing[0], cm + 1)) and missing[0] > present[0]:
            add("H-1", "확인 필요", acc, f"{base} → 올해 {missing[0]}월부터 없음 ({months_text(missing)}, 계약 종료인지 확인, {amt})", p_miss)
        else:
            add("H-1", "누락 의심", acc, f"{base} → 올해 {months_text(missing)} 없음 (다른 달은 있음, {amt})", p_miss)

    # H-3 지난 점검 이월 확인
    if not has_bal:
        skipped.append({"기준": "H-3", "이유": "계정별 기초잔액이 없어 지난 점검 기말과 대조하지 못함"})
    elif int(pdate[:4]) != y - 1:
        skipped.append({"기준": "H-3", "이유": f"지난 기록({pdate})이 바로 앞 기가 아니라 기초잔액 대조를 하지 않음"})
    else:
        # 지난 기록이 결산 전 장부면 '지난 기말 + 지난 점검 결산정리분개(계산분)'가 올해 기초여야 한다
        pre_prev = prev.get("결산 단계") == "결산 전"
        hint = " — 지난 기록은 결산 전 장부라 결산 때 실제로 넣은 금액과 다를 수 있음" if pre_prev else ""
        pnat = prev.get("계정 성격", {})
        expected, why = defaultdict(float), defaultdict(list)
        for f in prev.get("지적", []):
            if f.get("검토") != "유지" or f.get("담당자 확인") == "오탐":
                continue
            for line in f.get("분개") or []:
                acc, amt = line["계정"], float(line["금액"])
                nat = nature.get(acc) or pnat.get(acc) or guess_nature(acc)
                if nat not in ("자산", "부채"):
                    continue
                debit_up = nat == "자산"
                expected[acc] += amt if (line["차대"] == "차") == debit_up else -amt
                why[acc].append(f.get("번호", ""))
        pclose = prev.get("계정 기말", {})
        accs = sorted(a for a in set(pclose) | set(opening) | set(expected)
                      if (nature.get(a) or pnat.get(a) or guess_nature(a)) in ("자산", "부채"))
        for acc in accs:
            pc, op, exp = float(pclose.get(acc, 0) or 0), float(opening.get(acc, 0) or 0), expected.get(acc, 0.0)
            diff = op - pc
            if abs(diff) < 1 and abs(exp) < 1:
                continue
            tol = max(1.0, abs(exp) * 0.005)
            fixes = ", ".join(sorted(set(why[acc])))
            if abs(exp) >= 1 and abs(diff - exp) <= tol:
                ok.append({"기준": "H-3", "내용": f"{acc} 기초 {won(op)}원 ≠ 지난 기말 {won(pc)}원",
                           "정상으로 본 이유": f"지난 점검 수정분개({fixes}) {won(exp)}원이 올해 기초잔액에 반영됨"})
            elif abs(exp) >= 1 and abs(diff) < 1:
                add("H-3", "누락 의심", acc, f"지난 점검({pdate}) {'결산정리분개' if pre_prev else '수정분개'}({fixes})로 {won(exp)}원 바뀌어야 하는데 올해 기초 {won(op)}원 = 지난 기말 그대로", abs(exp))
            else:
                extra = f", 지난 점검 수정분개({fixes})로 설명되는 금액 {won(exp)}원" if abs(exp) >= 1 else ""
                add("H-3", "확인 필요", acc, f"지난 점검({pdate}) 기말 {won(pc)}원 ≠ 올해 기초 {won(op)}원 (차이 {won(diff)}원{extra}){hint}", abs(diff - exp))

    # 지난 점검 표시(반복 오류)
    names = set(nature) | set(j["account"]) | set(prev.get("계정 성격", {}))
    pk = [f for f in prev.get("지적", []) if f.get("검토") == "유지"]
    hit = set()
    for f in findings + cands:
        code = re.match(r"[A-Z]-\d+", f["기준"]).group(0) if re.match(r"[A-Z]-\d+", f["기준"]) else f["기준"]
        if code.startswith("H"):
            continue   # 누적 비교 지적은 해마다 새로 정해지는 것이라 반복 표시를 하지 않음
        fa = accounts_in(f["위치"], names)
        for i, p in enumerate(pk):
            if not str(p.get("기준", "")).startswith(code):
                continue
            pa = accounts_in(p.get("위치", ""), names)
            if (fa & pa) or nfc(p.get("위치")) == nfc(f["위치"]):
                if p.get("담당자 확인") == "오탐":
                    f["지난 점검"] = f"{pdate} 점검의 같은 지적({p['기준']} {p.get('위치', '')})을 담당자가 오탐으로 표시함 — 같은 이유면 제외 검토"
                else:
                    conf = f", 담당자 확인: {p['담당자 확인']}" if p.get("담당자 확인") else ""
                    again = " — 2년 이상 연속" if p.get("지난 점검") and "오탐" not in p["지난 점검"] else ""
                    f["지난 점검"] = f"{pdate} 점검에서도 같은 지적({p['기준']} {p.get('위치', '')}{conf}){again}"
                hit.add(i)
                break
    gone = [p for i, p in enumerate(pk) if i not in hit and p.get("담당자 확인") != "오탐" and not str(p.get("기준", "")).startswith("H")]
    if gone:
        ok.append({"기준": "누적", "내용": f"지난 점검({pdate}) 지적 {len(gone)}건: " + ", ".join(f"{p['기준']} {p.get('위치', '')}" for p in gone[:8])
                   + (" 외" if len(gone) > 8 else ""), "정상으로 본 이유": "올해 장부에서는 다시 나오지 않음(고친 것으로 보임)"})
    return cands, notes, skipped, ok, meta


# ── 저장 ──
def read_report_confirm(path):
    """보고서 '지적 사항' 시트의 담당자 확인(맞음/오탐/보류) → {번호: 값}"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if "지적 사항" not in wb.sheetnames:
        return {}
    rows = list(wb["지적 사항"].iter_rows(values_only=True))
    if not rows:
        return {}
    head = [str(h or "") for h in rows[0]]
    if "번호" not in head or "담당자 확인" not in head:
        return {}
    ni, ci = head.index("번호"), head.index("담당자 확인")
    return {str(r[ni]): str(r[ci]).strip() for r in rows[1:] if r[ni] and r[ci] and str(r[ci]).strip() in ("맞음", "오탐", "보류")}


def build_record(a):
    import check_ledger as CL
    rev = json.loads(Path(a.review).read_text(encoding="utf-8"))
    fmt = a.format or CL.detect_format(a.ledger)
    cfg = CL.merged_config(a.config or str(HERE.parent / "config.json"), fmt)
    info = CL.load_company_info(a.company_info, a.ledger) if a.company_info else {}
    if a.stage:
        info = dict(info or {}, **{"결산 단계": a.stage})
    res = CL.run(a.ledger, cfg, info or None)
    j, st = CL.LAST_JOURNAL, CL.LAST_STATE
    comp = dict(st.get("comp") or {}, **(info or {}))
    name, ckey, biz = company_of(comp, a.ledger)
    cdate = st["cdate"]
    ind = a.industry or rev.get("업종") or comp.get("업종") or comp.get("업태/종목") or ""
    ind = ", ".join(map(str, ind)) if isinstance(ind, (list, tuple)) else str(ind)
    conf = read_report_confirm(a.report) if a.report else {}
    findings = []
    for f in rev.get("후보", []):
        x = f.get("계산 결과") or {}
        findings.append({k: v for k, v in {
            "번호": f.get("번호"), "기준": f.get("기준"), "오류 유형": f.get("오류 유형"), "판정": f.get("판정"), "위치": f.get("위치"),
            "금액": f.get("금액"), "검토": f.get("검토"), "담당자 확인": conf.get(str(f.get("번호")), ""),
            "업종 핵심": bool(f.get("업종 핵심")), "지난 점검": f.get("지난 점검", ""),
            "분개": x.get("분개") or None}.items() if v not in (None, "", False)})
    nature = {k: str(v) for k, v in (st.get("nature") or {}).items()}
    closing = {k: round(float(v)) for k, v in (st.get("closing") or {}).items() if nature.get(k) in ("자산", "부채", "자본")}
    rec = {
        "형식": RECORD_FORMAT, "스킬 버전": VERSION, "저장 시각": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
        "회사명": name, "회사 키": ckey, "사업자번호": biz, "결산일": f"{cdate:%Y-%m-%d}",
        "결산 단계": res.get("결산 단계"), "업종": ind,
        "전표 줄 수": res.get("전표 줄 수"),
        "지적": findings,
        "담당자 확인 반영": bool(conf),
        "계정 성격": {k: v for k, v in nature.items() if k in closing},
        "계정 기말": closing,
        "반복 거래": recurring_pairs(j, nature, cdate.year, float(cfg["thresholds"].get("history_recurring_share", 0.8))),
        "점검 목록 밖 계정": odd_accounts(rev.get("데이터 참고사항")),
    }
    if a.adjust_input:
        rec["회계정책"] = json.loads(Path(a.adjust_input).read_text(encoding="utf-8"))
    prev = prior_record(load_records(a.history_dir), ckey, biz, rec["결산일"])
    if prev and prev.get("회계정책") and rec.get("회계정책"):
        rec["회계정책 변경"] = policy_changes(prev["회계정책"], rec["회계정책"])
    return rec


def policy_changes(old, new):
    out = []
    od, nd = old.get("감가상각", {}) or {}, new.get("감가상각", {}) or {}
    if od.get("방법") and nd.get("방법") and od["방법"] != nd["방법"]:
        out.append(f"감가상각 방법 {od['방법']} → {nd['방법']}")
    for asset in sorted(set(od.get("자산", {})) & set(nd.get("자산", {}))):
        for k in ("내용연수", "방법", "잔존가치"):
            a, b = od["자산"][asset].get(k), nd["자산"][asset].get(k)
            if a is not None and b is not None and a != b:
                out.append(f"{asset} {k} {a} → {b}")
    if old.get("대손 설정률") is not None and new.get("대손 설정률") is not None and old["대손 설정률"] != new["대손 설정률"]:
        out.append(f"대손 설정률 {old['대손 설정률']}% → {new['대손 설정률']}%")
    return out


def save(a):
    rec = build_record(a)
    d = Path(a.history_dir) / REC_DIR
    d.mkdir(parents=True, exist_ok=True)
    stamp = rec["저장 시각"].replace("-", "").replace(":", "").replace("T", "-")
    p = d / f"{rec['회사 키'] or 'unknown'}_{rec['결산일']}_{stamp}.json"
    if p.exists():
        sys.exit(f"[저장 거부] {p.name}이 이미 있습니다.")
    p.write_text(json.dumps(rec, ensure_ascii=False, indent=1), encoding="utf-8")
    kept = sum(1 for f in rec["지적"] if f.get("검토") == "유지")
    print(f"[누적 저장] {rec['회사명']} {rec['결산일']} — 지적 {kept}건(제외 {len(rec['지적']) - kept}건), 반복 거래 {len(rec['반복 거래'])}개, "
          f"담당자 확인 {'반영' if rec['담당자 확인 반영'] else '없음(보고서에 맞음/오탐을 채운 뒤 --report로 다시 저장하면 학습에 반영)'}")
    if rec.get("회계정책 변경"):
        print("[회계정책 변경] " + " / ".join(rec["회계정책 변경"]) + " — 주석 공시·소급 여부 확인")
    print(f"저장: {p}")
    if a.push:
        push(a.history_dir, a.remote, f"누적 기록: {rec['회사명']} {rec['결산일']}")


# ── 누적 학습(내부용) ──
def theme_of(code):
    return next((t for t, letters in THEME if code[:1] in letters), "기타")


def learn(records):
    recs = latest_per_period(records)
    by_code = defaultdict(Counter)
    co_code = defaultdict(set)
    by_ind = defaultdict(lambda: {"회사": set(), "기준": Counter(), "오탐": Counter(), "맞음": Counter()})
    by_theme = Counter()
    h1_acc, odd = defaultdict(set), defaultdict(set)
    for r in recs:
        who = r.get("사업자번호") or r.get("회사 키")
        inds = [x.strip() for x in re.split(r"[,/]", str(r.get("업종") or "미정")) if x.strip()] or ["미정"]
        for ind in inds:
            by_ind[ind]["회사"].add(who)
        for f in r.get("지적", []):
            code = re.match(r"[A-Z]-\d+", str(f.get("기준", ""))).group(0) if re.match(r"[A-Z]-\d+", str(f.get("기준", ""))) else str(f.get("기준"))
            c = by_code[code]
            c["지적"] += 1
            c[f.get("검토") or "미검토"] += 1
            if f.get("담당자 확인"):
                c[f["담당자 확인"]] += 1
            c["판정:" + str(f.get("판정"))] += 1
            if f.get("검토") == "유지":
                co_code[code].add(who)
                by_theme[theme_of(code)] += 1
                for ind in inds:
                    by_ind[ind]["기준"][code] += 1
                    if f.get("담당자 확인") in ("맞음", "오탐"):
                        by_ind[ind][f["담당자 확인"]][code] += 1
            if code == "H-1" and f.get("검토") == "유지":
                h1_acc[str(f.get("위치"))].add(who)
        for acc in r.get("점검 목록 밖 계정", []):
            odd[acc].add(who)
    codes = {}
    for code, c in sorted(by_code.items()):
        judged = c["맞음"] + c["오탐"]
        codes[code] = {"지적": c["지적"], "유지": c["유지"], "제외": c["제외"], "맞음": c["맞음"], "오탐": c["오탐"], "보류": c["보류"],
                       "회사 수": len(co_code[code]), "오탐률": round(c["오탐"] / judged, 2) if judged else None,
                       "제외율": round(c["제외"] / c["지적"], 2) if c["지적"] else None,
                       "판정": {k[3:]: v for k, v in c.items() if k.startswith("판정:")}}
    inds = {}
    for ind, v in sorted(by_ind.items()):
        n = len(v["회사"])
        inds[ind] = {"회사 수": n, "자주 나온 기준": [[k, cnt] for k, cnt in v["기준"].most_common(6)],
                     "오탐 많은 기준": [[k, cnt] for k, cnt in v["오탐"].most_common(3) if cnt >= 2]}
    tips = []
    for code, x in codes.items():
        judged = x["맞음"] + x["오탐"]
        if judged >= 5 and x["오탐률"] is not None and x["오탐률"] >= 0.4:
            tips.append({"종류": "조건 좁히기", "기준": code, "근거": f"담당자 확인 {judged}건 중 오탐 {x['오탐']}건({x['오탐률']:.0%})",
                         "할 일": "기준값(config.json thresholds) 또는 조건을 좁힐지 검토"})
        elif x["지적"] >= 5 and (x["제외율"] or 0) >= 0.6:
            tips.append({"종류": "조건 좁히기", "기준": code, "근거": f"지적 {x['지적']}건 중 검토에서 제외 {x['제외']}건",
                         "할 일": "검토 때 자주 빠지는 경우를 '정상으로 본 예외'로 옮길지 검토"})
        if judged >= 5 and x["맞음"] / judged >= 0.9 and x["판정"].get("확인 필요", 0) >= x["지적"] * 0.8:
            tips.append({"종류": "판정 올리기", "기준": code, "근거": f"'확인 필요'인데 담당자 확인 {judged}건 중 맞음 {x['맞음']}건",
                         "할 일": "판정을 '누락 의심'으로 올릴지 검토"})
    for acc, who in sorted(h1_acc.items()):
        if len(who) >= 3:
            tips.append({"종류": "새 규칙 후보", "기준": "H-1", "근거": f"매달 있던 '{acc}' 거래가 빠진 회사 {len(who)}곳",
                         "할 일": f"'{acc}'를 config.json recurring_expenses(B-2)에 넣거나 전용 규칙으로 만들지 검토"})
    for acc, who in sorted(odd.items()):
        if len(who) >= 3:
            tips.append({"종류": "계정 묶음 추가", "기준": "", "근거": f"점검 목록 밖 계정 '{acc}'가 {len(who)}개 회사에 있음",
                         "할 일": "config.json 계정 묶음에 넣을지 검토"})
    return {"기록 수": len(recs), "회사 수": len({r.get('사업자번호') or r.get('회사 키') for r in recs}),
            "기준별": codes, "업종별": inds, "테마별": dict(by_theme), "기준 업데이트 제안": tips,
            "주의": "내부용 — 보고서·답변 화면에 통계를 그대로 내지 않는다. 회사 수가 적으면(5곳 미만) 비율을 믿지 않는다."}


# ── GitHub(closing-history 브랜치) ──
def git(root, *args, env=None, check=True):
    r = subprocess.run(["git", "-c", "core.quotepath=false", "-C", str(root), *args], capture_output=True, env=env)
    if check and r.returncode != 0:
        raise RuntimeError(f"git {' '.join(args[:2])} 실패: {r.stderr.decode('utf-8', 'replace').strip()}")
    return r


def repo_root(hdir):
    Path(hdir).mkdir(parents=True, exist_ok=True)
    return Path(git(hdir, "rev-parse", "--show-toplevel").stdout.decode("utf-8").strip())


def fetch(root, remote):
    r = git(root, "fetch", "-q", remote, f"+refs/heads/{BRANCH}:refs/remotes/{remote}/{BRANCH}", check=False)
    if r.returncode != 0:
        err = r.stderr.decode("utf-8", "replace")
        if "couldn't find remote ref" in err or "could not find remote ref" in err.lower():
            return None
        raise RuntimeError(f"GitHub에서 기록을 받지 못했습니다: {err.strip()}")
    return git(root, "rev-parse", f"refs/remotes/{remote}/{BRANCH}").stdout.decode().strip()


def sync(hdir, remote="origin"):
    hdir = Path(hdir)
    root = repo_root(hdir)
    tip = fetch(root, remote)
    if not tip:
        print(f"[누적 기록] GitHub에 아직 {BRANCH} 브랜치가 없습니다(첫 저장 때 생김).")
        return 0
    names = git(root, "ls-tree", "-r", "-z", "--name-only", tip).stdout.decode("utf-8").split("\0")
    new = 0
    for n in filter(None, names):
        p = hdir / n
        if p.exists():
            continue
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(git(root, "show", f"{tip}:{n}").stdout)
        new += 1
    print(f"[누적 기록] GitHub에서 새 기록 {new}개를 받았습니다(전체 {len(load_records(hdir))}개).")
    return new


def push(hdir, remote="origin", msg="누적 기록 저장"):
    hdir = Path(hdir)
    root = repo_root(hdir)
    for attempt in (1, 2):
        parent = fetch(root, remote)
        with tempfile.TemporaryDirectory() as td:
            env = dict(os.environ, GIT_INDEX_FILE=str(Path(td) / "index"))
            git(root, *(["read-tree", parent] if parent else ["read-tree", "--empty"]), env=env)
            for f in sorted(hdir.rglob("*")):
                if not f.is_file() or f.name == ".gitignore":
                    continue
                rel = f.relative_to(hdir).as_posix()
                blob = git(root, "hash-object", "-w", str(f)).stdout.decode().strip()
                git(root, "update-index", "--add", "--cacheinfo", f"100644,{blob},{rel}", env=env)
            tree = git(root, "write-tree", env=env).stdout.decode().strip()
        if parent and tree == git(root, "rev-parse", f"{parent}^{{tree}}").stdout.decode().strip():
            print("[누적 기록] GitHub에 이미 같은 기록이 있습니다(올릴 것 없음).")
            return
        cenv = dict(os.environ)
        if not git(root, "config", "user.email", check=False).stdout.strip():   # 이름이 설정 안 된 컴퓨터에서도 기록은 올라가게
            cenv.update(GIT_AUTHOR_NAME="closing-gap-check", GIT_AUTHOR_EMAIL="closing-gap-check@users.noreply.github.com",
                        GIT_COMMITTER_NAME="closing-gap-check", GIT_COMMITTER_EMAIL="closing-gap-check@users.noreply.github.com")
        commit = git(root, "commit-tree", tree, *(["-p", parent] if parent else []), "-m", msg, env=cenv).stdout.decode().strip()
        r = git(root, "push", "-q", remote, f"{commit}:refs/heads/{BRANCH}", check=False)
        if r.returncode == 0:
            git(root, "update-ref", f"refs/remotes/{remote}/{BRANCH}", commit, check=False)
            print(f"[누적 기록] GitHub {BRANCH} 브랜치에 올렸습니다({commit[:7]}).")
            return
        if attempt == 2:
            raise RuntimeError(f"GitHub에 올리지 못했습니다: {r.stderr.decode('utf-8', 'replace').strip()}")


def from_page(src, hdir):
    """체험 페이지 저장소(db) 'records'를 ArtifactData list(out_dir)로 받은 JSON 파일들 → 누적기록/기록/ 새 파일(같은 회사·결산일·저장 시각이 이미 있으면 건너뜀)"""
    d = Path(hdir) / REC_DIR
    d.mkdir(parents=True, exist_ok=True)
    have = {(r.get("회사 키"), r.get("결산일"), r.get("저장 시각")) for r in load_records(hdir)}
    new = 0
    for p in sorted(Path(src).rglob("*.json")):
        try:
            r = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        r = r.get("data", r) if isinstance(r, dict) and "data" in r and "형식" not in r else r
        if not isinstance(r, dict) or r.get("형식") != RECORD_FORMAT or (r.get("회사 키"), r.get("결산일"), r.get("저장 시각")) in have:
            continue
        stamp = re.sub(r"\D", "", str(r.get("저장 시각", "")))[:14] or datetime.now().strftime("%Y%m%d%H%M%S")
        out = d / f"{r.get('회사 키') or 'unknown'}_{r.get('결산일')}_{stamp[:8]}-{stamp[8:]}.json"
        if out.exists():
            continue
        r.setdefault("출처", "체험 페이지")
        out.write_text(json.dumps(r, ensure_ascii=False, indent=1), encoding="utf-8")
        new += 1
    print(f"[페이지 → 기록] 새 기록 {new}개를 {d}에 넣었습니다. GitHub에 올리려면: history.py push")


def to_page(hdir, out):
    """누적기록/기록/*.json → ArtifactData batch로 페이지 'records'에 넣을 파일(문서 id = g + 파일 이름 해시)"""
    import hashlib
    o = Path(out)
    o.mkdir(parents=True, exist_ok=True)
    n = 0
    for r in load_records(hdir):
        if str(r.get("출처", "")).startswith(("체험 페이지", "예시")):
            continue   # 페이지에서 온 기록은 이미 페이지에 있음
        doc = {k: v for k, v in r.items() if not k.startswith("_")}
        rid = "g" + hashlib.sha1(r["_file"].encode("utf-8")).hexdigest()[:20]
        (o / f"{rid}.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
        n += 1
    print(f"[기록 → 페이지] {n}개를 {o}에 만들었습니다(파일 이름 = 페이지 records 문서 id). 회사 카드가 없으면 companies 문서도 함께 넣으세요.")


def main():
    ap = argparse.ArgumentParser(description="누적형 진단: 지난 점검 기록 저장·비교·학습")
    sub = ap.add_subparsers(dest="cmd", required=True)
    fp = sub.add_parser("from-page")
    fp.add_argument("src")
    fp.add_argument("--history-dir", default=str(DEFAULT_DIR))
    tp = sub.add_parser("to-page")
    tp.add_argument("out")
    tp.add_argument("--history-dir", default=str(DEFAULT_DIR))
    for c in ("sync", "save", "learn", "push"):
        p = sub.add_parser(c)
        p.add_argument("--history-dir", default=str(DEFAULT_DIR))
        p.add_argument("--remote", default="origin")
        if c == "save":
            p.add_argument("ledger")
            p.add_argument("review")
            p.add_argument("--report", default=None, help="담당자 확인(맞음/오탐/보류)을 채운 보고서 — 학습에 반영")
            p.add_argument("--adjust-input", default=None, help="1-1단계에서 쓴 조정입력.json(회계정책) — 다음 점검 때 다시 씀")
            p.add_argument("--format", default=None)
            p.add_argument("--config", default=None)
            p.add_argument("--company-info", default=None)
            p.add_argument("--stage", default=None)
            p.add_argument("--industry", default=None)
            p.add_argument("--push", action="store_true", help="저장 후 GitHub에 올림")
        if c == "learn":
            p.add_argument("--out", default=None)
    a = ap.parse_args()
    if a.cmd == "from-page":
        from_page(a.src, a.history_dir)
        return
    if a.cmd == "to-page":
        to_page(a.history_dir, a.out)
        return
    if a.cmd == "sync":
        sync(a.history_dir, a.remote)
    elif a.cmd == "push":
        push(a.history_dir, a.remote)
    elif a.cmd == "save":
        save(a)
    else:
        res = learn(load_records(a.history_dir))
        text = json.dumps(res, ensure_ascii=False, indent=1)
        if a.out:
            if Path(a.out).exists():
                sys.exit(f"[저장 거부] {a.out}이 이미 있습니다.")
            Path(a.out).write_text(text, encoding="utf-8")
            print(f"저장: {a.out}")
        else:
            print(text)


if __name__ == "__main__":
    main()
