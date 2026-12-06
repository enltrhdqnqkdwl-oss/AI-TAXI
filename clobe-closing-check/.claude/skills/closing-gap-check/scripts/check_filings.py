"""원천세 신고자료 점검(스킬 v3.8): 신고내역조회·급여대장으로 지급명세서 누락, 원천세 신고 금액, 지방소득세 신고를 본다.

장부(분개장)가 아니라 회사가 준 증빙 폴더를 본다. check_ledger.py가 --evidence-dir를 받으면 이 모듈을 불러
결과를 같은 '후보' 목록에 더한다. 혼자 실행하면 결과만 화면에 보여 준다.

사용: python check_filings.py <증빙 폴더> [--year 2025] [--as-of 2026-01-16]

기준(references/criteria.md 'W 원천세 신고' 절)
- W-1 지급명세서·간이지급명세서: 원천징수이행상황 명세(소득코드 × 지급연월)로 내야 할 명세서를 정하고 신고내역과 맞춘다.
- W-2 원천세 신고 금액: 급여대장의 달별 과세 지급액(지급합계 - 비과세 식대)·인원과 원천징수이행상황 A01을 맞춘다. 일용직은 A03.
- W-3 지방소득세(특별징수): 원천세를 낸 지급월마다 지방소득세 특별징수 신고가 있는지 본다.
"""
import argparse
import calendar
import json
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

try:
    sys.stdout.reconfigure(encoding="utf-8")
except (AttributeError, ValueError):
    pass

LAW = {
    "daily": "소득세법 제164조 제1항 단서(일용근로자 근로소득은 지급일이 속하는 달의 다음 달 말일까지) [확인 2026-11-16 세법DB]",
    "simple": "소득세법 제164조의3 제1항(간이지급명세서: 지급일이 속하는 달의 다음 달 말일까지) [확인 2026-11-16 세법DB]",
    "simple_wage": "소득세법 제164조의3 제1항 제1호(일용근로자가 아닌 근로자의 근로소득). 2026년 지급분까지는 반기 마지막 달의 다음 달 말일까지 제출(매월 기준 가산세는 2027년 지급분부터: 법인세법 부칙(법률 제19193호, 2022.12.31. 공포) 제11조 제2항(2025.12.23 개정) [확인 2026-11-19 세법DB 부칙 원문] / 2027년 지급분까지 반기 제출 시 가산세 없음: 법인세법 제75조의7 제3항 제1호 [확인 2026-11-16 세법DB])",
    "annual": "소득세법 제164조 제1항(지급명세서: 다음 연도 2월 말일, 사업·근로·퇴직소득은 3월 10일) [확인 2026-11-16 세법DB]",
    "deemed": "소득세법 제164조 제7항(사업소득 간이지급명세서를 내면 그 부분은 지급명세서를 낸 것으로 봄) [확인 2026-11-16 세법DB]",
    "penalty": "법인세법 제75조의7 제1항(지급명세서 미제출 지급금액의 1%, 기한 후 3개월 이내 0.5%. 일용근로소득 지급명세서·간이지급명세서는 0.25%, 기한 후 1개월 이내 0.125%) [확인 2026-11-16 세법DB]",
    "withhold": "소득세법 제128조 제1항(원천징수세액은 징수일이 속하는 달의 다음 달 10일까지 납부) [확인 2026-11-16 세법DB]",
    "local": "지방세법 제103조의13 제2항(특별징수한 지방소득세는 징수일이 속하는 달의 다음 달 10일까지 납부) [확인 2026-11-16 세법DB]",
}
# 소득코드 → (명세서 종류, 주기, 근거 키, 가산세 묶음). 가산세율·감경 기간·기한은 config.json thresholds(w_*)에 있다.
RULES = {
    "A03": ("일용근로소득 지급명세서", "month", "daily", "simple"),
    "A25": ("사업소득 간이지급명세서", "month", "simple", "simple"),
    "A01": ("근로소득 간이지급명세서", "half", "simple_wage", "simple"),
    "A01Y": ("근로소득 지급명세서", "year_wage", "annual", "statement"),
    "A20": ("퇴직소득 지급명세서", "year_wage", "annual", "statement"),
    "A50": ("이자·배당소득 지급명세서", "year_interest", "annual", "statement"),
}
INTEREST_CODES = ("A50", "A60")  # 이자·배당
HERE = Path(__file__).resolve().parent.parent


def thresholds(cfg=None):
    cfg = cfg or json.loads((HERE / "config.json").read_text(encoding="utf-8"))
    return cfg["thresholds"]


def penalty(T, group):
    """가산세 묶음 → (미제출 가산세율, 기한 후 감경 가산세율, 감경 기간(개월))"""
    return (T[f"w_penalty_{group}_rate"], T[f"w_penalty_{group}_late_rate"], T[f"w_penalty_{group}_late_months"])


def mmdd(y, text):
    m, d = (int(x) for x in str(text).split("-"))
    return date(y, m, d)


def month_end(y, m):
    return date(y, m, calendar.monthrange(y, m)[1])


def next_business(d):
    while d.weekday() >= 5:     # 토·일이면 다음 월요일(공휴일은 반영하지 않음)
        d += timedelta(days=1)
    return d


def add_months(y, m, k):
    t = y * 12 + (m - 1) + k
    return t // 12, t % 12 + 1


def read_table(path, sheet, key):
    """머리 행이 몇째 줄이든 key 열이 있는 줄부터 표로 읽는다."""
    raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=str)
    h = next((i for i, r in raw.iterrows() if key in [str(v).strip() for v in r.values]), None)
    if h is None:
        return None
    df = pd.read_excel(path, sheet_name=sheet, header=h, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def money(v):
    try:
        return int(float(str(v).replace(",", "")))
    except (TypeError, ValueError):
        return 0


def find_sheet(path, words):
    names = pd.ExcelFile(path).sheet_names
    return next((n for n in names if all(w in n for w in words)), None)


def find_file(folder, prefix, ext=".xlsx"):
    """폴더에서 이름이 prefix로 시작하는 첫 파일(v3.8). 맥은 한글 파일 이름을 자모 분리형(NFD)으로 돌려주므로
    NFC로 맞춰 비교한다(glob('급여대장*.xlsx')는 맥에서 못 찾음)."""
    p = unicodedata.normalize("NFC", prefix)
    hits = [f for f in Path(folder).iterdir() if f.is_file()
            and unicodedata.normalize("NFC", f.name).startswith(p) and f.suffix.lower() == ext]
    if not hits:   # v4.10: '홈택스_신고내역조회_2025.xlsx'처럼 앞에 다른 말이 붙은 이름도 찾음
        hits = [f for f in Path(folder).iterdir() if f.is_file()
                and p in unicodedata.normalize("NFC", f.name) and f.suffix.lower() == ext]
    return sorted(hits, key=lambda f: unicodedata.normalize("NFC", f.name))[0] if hits else None


def _flex_withheld(filing, sh, notes):
    """v4.10: 원천세 시트의 열 이름이 다를 때(소득구분 '근로소득(간이세액)', 귀속연월만 있음 등) 표준 열로 읽는다."""
    from evidence_cols import read_sheet, canon, income_code
    wh = read_sheet(filing, sh, ["소득코드", "총지급액"])
    if wh is None:
        return None
    canon(wh, ["소득코드", "지급연월", "총지급액", "인원", "귀속연월", "접수일시"])
    wh["소득코드"] = wh["소득코드"].map(income_code)
    if "지급연월" not in wh.columns and "귀속연월" in wh.columns:
        wh["지급연월"] = wh["귀속연월"]
        notes.append("원천세 신고내역에 지급연월 열이 없어 귀속연월을 지급연월로 봄(12월 귀속 1월 지급처럼 다르면 차이가 날 수 있음)")
    if "지급연월" in wh.columns:
        wh["지급연월"] = wh["지급연월"].astype(str).str[:7]
    if "인원" not in wh.columns:
        wh["인원"] = 0
    return wh


def _flex_filed(filing, notes):
    """v4.10: '국세' 신고내역(신고서종류) 시트가 없으면 세목·접수일이 있는 시트를 합쳐 쓴다. 지급명세서 제출 기록은 없을 수 있다."""
    from evidence_cols import read_sheet, canon
    parts = []
    for s in pd.ExcelFile(filing).sheet_names:
        d = read_sheet(filing, s, ["세목", "접수일시"])
        if d is not None:
            canon(d, ["접수일시", "지급연월", "귀속연월"])
            if "지급연월" not in d.columns and "귀속연월" in d.columns:
                d["지급연월"] = d["귀속연월"]
            parts.append(d)
    if not parts:
        return None
    notes.append("신고내역조회에 '국세' 신고서종류 시트가 없어 세목별 시트(" + ", ".join(pd.ExcelFile(filing).sheet_names) + ")를 합쳐 읽음")
    return pd.concat(parts, ignore_index=True)


def load(evidence_dir):
    d = Path(evidence_dir)
    filing = find_file(d, "신고내역조회")
    payroll = find_file(d, "급여대장")
    out = {"filing_file": filing, "payroll_file": payroll, "load_notes": []}
    if filing:
        out["filed"] = read_table(filing, find_sheet(filing, ["국세"]) or 0, "신고서종류")
        sh = find_sheet(filing, ["원천징수"]) or find_sheet(filing, ["원천세"])
        out["withheld"] = read_table(filing, sh, "소득코드") if sh else None
        if out["withheld"] is None and sh:
            out["withheld"] = _flex_withheld(filing, sh, out["load_notes"])
        if out["filed"] is None:
            out["filed"] = _flex_filed(filing, out["load_notes"])
        sh = find_sheet(filing, ["지방세"])
        out["local"] = read_table(filing, sh, "세목") if sh else None
    if payroll:
        from evidence_cols import read_payroll   # v4.10: 지급합계 열 이름이 달라도 읽음
        out["payroll"], memo = read_payroll(payroll)
        if memo:
            out["load_notes"].append(memo)
        sh = find_sheet(payroll, ["일용"])
        out["daily"] = read_table(payroll, sh, "지급액") if sh else None
        sh = find_sheet(payroll, ["직원명부"])
        out["roster"] = read_table(payroll, sh, "성명") if sh else None
    return out


def due_date(kind, y, m, T):
    if kind == "month":
        ny, nm = add_months(y, m, T["w_due_monthly_after_months"])
        return next_business(month_end(ny, nm))
    if kind == "half":
        return next_business(mmdd(y, T["w_due_half_first_mmdd"]) if m <= 6 else mmdd(y + 1, T["w_due_half_second_mmdd"]))
    if kind == "year_wage":
        return next_business(mmdd(y + 1, T["w_due_annual_wage_mmdd"]))
    if kind == "year_interest":
        return next_business(month_end(y + 1, T["w_due_annual_interest_month"]))
    raise ValueError(kind)


def period_label(kind, y, m):
    if kind == "month":
        return f"{y}-{m:02d}"
    if kind == "half":
        return f"{y}년 {'상반기' if m <= 6 else '하반기'}"
    return f"{y}"


def guess_year(withheld):
    ys = [str(v)[:4] for v in withheld["지급연월"].dropna()]
    return int(max(set(ys), key=ys.count)) if ys else None


def run_filings(evidence_dir, year=None, as_of=None, cfg=None):
    """반환: (후보 목록, 데이터 참고사항, 점검하지 못한 기준, 정상으로 본 예외). cfg가 없으면 스킬의 config.json"""
    T = thresholds(cfg)
    data = load(evidence_dir)
    cands, notes, skipped, ok = [], [], [], []
    if data.get("withheld") is None or data.get("filed") is None:
        skipped.append({"기준": "W-1, W-2, W-3", "이유": "증빙 폴더에 신고내역조회(국세 신고내역·원천징수이행상황 명세) 파일이 없어 원천세 신고를 점검하지 못함"})
        return cands, notes, skipped, ok
    wh, filed = data["withheld"], data["filed"]
    notes.extend(data.get("load_notes", []))
    wh = wh[wh["소득코드"].notna() & (wh["소득코드"].astype(str).str.strip() != "A99")].copy()
    wh["소득코드"] = wh["소득코드"].astype(str).str.strip()
    wh["총지급액"] = wh["총지급액"].map(money)
    year = year or guess_year(wh)
    if as_of is None:
        dates = pd.to_datetime(filed["접수일시"], errors="coerce").dropna()
        as_of = dates.max().date() if len(dates) else date(year + 1, 1, 1)
        notes.append(f"자료 기준일을 받지 않아 마지막 신고 접수일({as_of:%Y-%m-%d})을 기준일로 봄 — 그 뒤 기한인 명세서는 '제출 예정'으로 표시")
        lag = (date.today() - as_of).days
        if lag > 45:  # v3.9: 오늘 점검하는데 기준일이 몇 달 전이면 '제출 예정'이 실제로는 기한이 지난 것일 수 있다
            notes.append(f"자료 기준일이 오늘보다 {lag}일 앞섬({as_of:%Y-%m-%d}) — '제출 예정' 명세서 중 오늘까지 기한이 지난 것은 오늘 기준이면 "
                         "'누락 의심'일 수 있음. 오늘 기준으로 보려면 자료 기준일(--as-of)을 오늘로 넣고 다시 점검")
    wh = wh[wh["지급연월"].astype(str).str[:4] == str(year)]
    notes.append(f"원천세 신고자료 점검: {year}년 지급분, 기준일 {as_of:%Y-%m-%d}, 기한이 토·일이면 다음 월요일로 봄(공휴일은 반영 안 함)")

    # 제출한 명세서: (종류, 귀속) → 가장 이른 접수일
    got = {}
    for _, r in filed.iterrows():
        k = (str(r.get("신고서종류", "")).strip(), str(r.get("과세기간(귀속)", "")).strip())
        t = pd.to_datetime(r.get("접수일시"), errors="coerce")
        if pd.notna(t) and (k not in got or t.date() < got[k]):
            got[k] = t.date()

    # ── W-1 내야 할 명세서 만들기 ──
    need = {}   # (종류, 귀속) → [규칙 키, 기한, 지급금액, 지급월 목록]

    def want(rule_key, y, m, amount):
        name, kind = RULES[rule_key][0], RULES[rule_key][1]
        k = (name, period_label(kind, y, m))
        x = need.setdefault(k, [rule_key, due_date(kind, y, m, T), 0, []])
        x[2] += amount
        x[3].append(f"{y}-{m:02d}")

    for _, r in wh.iterrows():
        y, m = int(str(r["지급연월"])[:4]), int(str(r["지급연월"])[5:7])
        c, amt = r["소득코드"], r["총지급액"]
        if c == "A03":
            want("A03", y, m, amt)
        elif c == "A25":
            want("A25", y, m, amt)
        elif c == "A01":
            # A02(중도퇴사 정산)는 퇴사자의 그해 누계라 A01과 겹친다 → 지급액은 A01만 더한다
            want("A01", y, m, amt)
            want("A01Y", y, m, amt)
        elif c == "A20":
            want("A20", y, m, amt)
        elif c in INTEREST_CODES:
            want("A50", y, m, amt)
    if (wh["소득코드"] == "A25").any():
        notes.append("사업소득은 간이지급명세서를 내면 연간 지급명세서를 낸 것으로 보므로 따로 보지 않음(" + LAW["deemed"] + ")")

    for (name, period), (rk, due, amt, months) in sorted(need.items(), key=lambda kv: (kv[1][1], kv[0])):
        _, _, law_key, group = RULES[rk]
        rate, late_rate, grace = penalty(T, group)
        months = sorted(set(months))
        where = f"{name} {period}"
        base = f"원천징수이행상황 지급월 {', '.join(months)} 지급액 {amt:,}원, 제출기한 {due:%Y-%m-%d}"
        law = LAW[law_key] + " / " + LAW["penalty"]
        sent = got.get((name, period))
        if sent and sent <= due:
            ok.append({"기준": "W-1", "내용": f"{where} — 지급액 {amt:,}원",
                       "정상으로 본 이유": f"기한 안에 제출함({sent:%Y-%m-%d} 접수, 기한 {due:%Y-%m-%d})"})
            continue
        if sent:
            late_days = (sent - due).days
            g_end = (pd.Timestamp(due) + pd.DateOffset(months=grace)).date()
            r_ = late_rate if sent <= g_end else rate
            pen = int(amt * r_)
            cands.append(_cand("W-1", "지급명세서 지연 제출", "세무 리스크 경고", where,
                               f"{base}, {sent:%Y-%m-%d} 접수({late_days}일 늦음), 추정 가산세 {pen:,}원(지급액 × {r_ * 100:g}%)",
                               pen, law, "가산세를 법인세 신고 때 함께 납부하고, 다음 기한부터 제출 일정을 관리"))
        elif due < as_of:
            g_end = (pd.Timestamp(due) + pd.DateOffset(months=grace)).date()
            pen_lo, pen_hi = int(amt * late_rate), int(amt * rate)
            when = (f"기한 후 {grace}개월 안({g_end:%Y-%m-%d}까지)에 내면 {pen_lo:,}원, 그 뒤면 {pen_hi:,}원"
                    if as_of <= g_end else f"감면 기간({g_end:%Y-%m-%d})도 지나 {pen_hi:,}원")
            cands.append(_cand("W-1", "지급명세서 제출 누락", "누락 의심", where,
                               f"{base}, 신고내역에 제출 기록 없음(기준일 {as_of:%Y-%m-%d}), 추정 가산세: {when}",
                               amt, law, "지급 내역을 확인해 바로 기한 후 제출. 가산세는 법인세 신고 때 납부"))
        else:
            cands.append(_cand("W-1", "지급명세서 제출", "제출 예정", where,
                               f"{base}, 기준일({as_of:%Y-%m-%d}) 현재 기한 전이라 아직 제출 기록 없음",
                               amt, law, f"{due:%Y-%m-%d}까지 제출"))

    if "신고서종류" not in filed.columns:   # v4.10: 지급명세서 제출 기록이 없는 신고내역 → W-1을 '누락'으로 단정하지 않음
        cands[:] = [c for c in cands if c.get("기준") != "W-1"]
        skipped.append({"기준": "W-1", "이유": "신고내역조회에 신고서종류(지급명세서 제출 기록) 열이 없어 지급명세서 제출 여부를 점검하지 못함 — 홈택스 '지급명세서 제출내역'을 함께 주세요"})

    # ── W-2 원천세 신고 금액 vs 급여대장 ──
    pay = data.get("payroll")
    if pay is None:
        skipped.append({"기준": "W-2", "이유": "증빙 폴더에 급여대장이 없어 원천세 신고 금액을 대조하지 못함"})
    else:
        pay = pay[pay["지급일"].notna()].copy()
        pay["지급월"] = pd.to_datetime(pay["지급일"], errors="coerce").dt.strftime("%Y-%m")
        pay = pay[pay["지급월"].str[:4] == str(year)]
        meal = next((c for c in pay.columns if "식대" in c), None)
        pay["과세"] = pay["지급합계"].map(money) - (pay[meal].map(money) if meal else 0)
        a01 = wh[wh["소득코드"] == "A01"].groupby("지급연월").agg(총지급액=("총지급액", "sum"), 인원=("인원", lambda s: sum(map(money, s))))
        a02_months = set(wh[wh["소득코드"] == "A02"]["지급연월"])
        # v4.0: 반기 납부(지급연월 '2025-07~2025-12')는 그 기간 급여대장 합계와 맞춘다
        span = {}
        for key in a01.index:
            ms = re.findall(r"(\d{4})-(\d{2})", str(key))
            if len(ms) == 2:
                (y1, m1), (y2, m2) = [(int(a), int(b)) for a, b in ms]
                span[key] = {f"{y}-{m:02d}" for y in range(y1, y2 + 1) for m in range(1, 13)
                             if (y, m) >= (y1, m1) and (y, m) <= (y2, m2)}
        for key, months in span.items():
            g = pay[pay["지급월"].isin(months)]
            if g.empty:
                continue
            book, heads = int(g["과세"].sum()), g["사번"].nunique() if "사번" in g else g["성명"].nunique()
            rep = int(a01.loc[key, "총지급액"])
            if rep != book:
                cands.append(_cand("W-2", "원천세 신고 금액 차이", "확인 필요", f"원천징수이행상황 {key} 근로소득(A01, 반기)",
                                   f"급여대장 {key} 지급 과세 지급액 합계 {book:,}원, 반기 신고 {rep:,}원, 차이 {book - rep:,}원",
                                   book - rep, LAW["withhold"], "급여대장과 반기 신고서를 대조해 차이 원인을 찾고, 신고가 틀렸으면 수정신고"))
        covered = set().union(*span.values()) if span else set()
        for mon, g in sorted(pay.groupby("지급월")):
            if mon in covered:
                continue
            book, heads = int(g["과세"].sum()), g["사번"].nunique() if "사번" in g else len(g)
            if mon not in a01.index:
                cands.append(_cand("W-2", "원천세 신고 누락", "누락 의심", f"원천징수이행상황 {mon} 근로소득(A01)",
                                   f"급여대장 {mon} 지급 {heads}명 과세 지급액 {book:,}원인데 그 달 근로소득 원천세 신고가 없음",
                                   book, LAW["withhold"], "그 달 원천징수이행상황신고서를 기한 후 신고하고 원천세·지방소득세를 납부"))
                continue
            rep, rep_n = int(a01.loc[mon, "총지급액"]), int(a01.loc[mon, "인원"])
            if rep == book and rep_n == heads:
                continue
            extra = " (그 달 중도퇴사 정산(A02)이 있어 퇴사자 분이 A02로 갔을 수 있음)" if mon in a02_months else ""
            cands.append(_cand("W-2", "원천세 신고 금액 차이", "확인 필요", f"원천징수이행상황 {mon} 근로소득(A01)",
                               f"급여대장 {mon} 지급 {heads}명 과세 지급액 {book:,}원, 신고 {rep_n}명 {rep:,}원, 차이 {book - rep:,}원{extra}",
                               book - rep, LAW["withhold"], "급여대장과 신고서를 대조해 차이 원인(누락 직원·금액 오류)을 찾고, 신고가 틀렸으면 수정신고"))
        dl = data.get("daily")
        if dl is not None and len(dl):
            dl = dl[dl["귀속연월"].astype(str).str[:4] == str(year)]
            a03 = wh[wh["소득코드"] == "A03"].groupby("귀속연월")["총지급액"].sum()
            for mon, g in sorted(dl.groupby("귀속연월")):
                book = int(g["지급액"].map(money).sum())
                rep = int(a03.get(mon, 0))
                if book != rep:
                    cands.append(_cand("W-2", "일용근로 원천세 신고 차이", "확인 필요" if rep else "누락 의심",
                                       f"원천징수이행상황 {mon} 일용근로(A03)",
                                       f"급여대장 일용직 {mon} {g['성명'].nunique()}명 지급액 {book:,}원, 신고 {rep:,}원",
                                       book - rep, LAW["withhold"], "일용직 지급분을 원천징수이행상황신고서와 일용근로소득 지급명세서에 반영"))

    # ── W-3 지방소득세 특별징수 ──
    loc = data.get("local")
    if loc is None:
        skipped.append({"기준": "W-3", "이유": "신고내역조회에 지방세 신고내역 시트가 없어 지방소득세 신고를 점검하지 못함"})
    else:
        loc_months = {m.group(1) for v in loc.astype(str).values.ravel() for m in [re.search(r"지급\s*(\d{4}-\d{2})", v)] if m}
        tax_months = sorted(set(filed[(filed["세목"].astype(str) == "원천세") & (filed["납부(환급)세액"].map(money) > 0)]
                                ["지급연월"].dropna().astype(str)))
        loc_text = " ".join(loc.astype(str).values.ravel())
        for mon in [x for x in tax_months if x.startswith(str(year))]:
            # v4.0: 반기 납부는 지급연월이 '2025-07~2025-12'·'2025-상반기'처럼 기간으로 나옴 → 마지막 달로 기한을 잡는다
            ms = re.findall(r"(\d{4})-(\d{2})", mon)
            if ms:
                y, m = int(ms[-1][0]), int(ms[-1][1])
            elif re.search(r"상반기|하반기", mon):
                y, m = int(mon[:4]), 6 if "상반기" in mon else 12
            else:
                continue
            if mon in loc_months or mon in loc_text or f"{y}-{m:02d}" in loc_months:
                continue
            if True:
                ny, nm = add_months(y, m, 1)
                due = next_business(date(ny, nm, T["w_due_local_day"]))
                cands.append(_cand("W-3", "지방소득세 특별징수 신고 누락", "누락 의심" if due < as_of else "제출 예정",
                                   f"지방소득세(특별징수) 지급 {mon}",
                                   f"원천세는 지급 {mon}분을 신고·납부했는데 지방세 신고내역에 그 달 특별징수 신고가 없음(기한 {due:%Y-%m-%d})",
                                   None, LAW["local"], "위택스에서 그 달 특별징수분 지방소득세를 신고·납부"))
    return cands, notes, skipped, ok


def _cand(code, kind, verdict, where, evidence, amount, law, fix):
    return {"기준": code, "오류 유형": kind, "판정": verdict, "위치": where, "근거 데이터": evidence, "금액": amount,
            "회계 근거": "해당 없음(세무 신고 의무)", "세법 근거": law, "바른 처리 예": fix}


def main():
    ap = argparse.ArgumentParser(description="원천세 신고자료 점검(지급명세서·원천세·지방소득세)")
    ap.add_argument("evidence_dir")
    ap.add_argument("--year", type=int)
    ap.add_argument("--as-of", help="자료 기준일 YYYY-MM-DD")
    a = ap.parse_args()
    as_of = datetime.strptime(a.as_of, "%Y-%m-%d").date() if a.as_of else None
    c, n, s, ok = run_filings(a.evidence_dir, a.year, as_of)
    print(json.dumps({"후보": c, "정상으로 본 예외": ok, "점검하지 못한 기준": s, "데이터 참고사항": n},
                     ensure_ascii=False, indent=2, default=str))


if __name__ == "__main__":
    main()
