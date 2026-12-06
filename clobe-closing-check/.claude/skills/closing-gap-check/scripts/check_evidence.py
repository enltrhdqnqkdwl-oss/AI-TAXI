"""증빙 원장 대조(스킬 v4.0): 통장·법인카드·전자세금계산서 목록을 장부와 맞춘다.
check_ledger.py가 --evidence-dir를 받으면 부른다. 해당 파일이 폴더에 없으면 그 기준은 '점검하지 못한 기준'에 남긴다.

기준(references/criteria.md 'X 증빙 원장 대조' 절)
- X-1 통장–장부: 은행 거래내역(은행마다 열 이름이 다름)의 입출금을 장부 예금 계정 전표와 맞춘다.
  같은 금액·3일 이내로 1:1로 맞추고, 남은 출금은 같은 날 여러 건 합계(급여 일괄 이체 등)로 다시 맞춘다.
  통장에만 있는 거래는 장부 누락 의심, 장부에만 있는 예금 전표는 확인 필요, 기말 잔액 차이도 본다.
- X-2 카드–장부: 법인카드 이용내역(승인·취소)을 장부 카드 미지급금 전표와 맞춘다. 같은 날 승인·취소 짝은 뺀다.
  기록 오류 A-1(중복 의심)은 카드 내역에 승인번호가 다른 결제가 그만큼 있으면 정상(별개 결제)으로 돌린다.
- X-3 세금계산서–장부: 홈택스 전자세금계산서 매출·매입 목록을 장부 매입매출장(전자 발급분)과 맞춘다.
  선수금을 부가세 포함 금액(11의 배수)으로 받았는데 그 거래처에 세금계산서가 없으면 발급 누락을 확인하게 한다.
숫자는 여기서 계산하고, 금액 칸에는 장부·증빙에서 읽은 값만 쓴다.
"""
import csv
import re
import unicodedata
from pathlib import Path

import pandas as pd

import evidence_cols as EC

NOCHK = "[원문 미확인]"
NONE = "[규정 없음]"
LAW = {
    "X-1": (f"거래 기록의 완전성·실재성 — 예금 잔액은 은행 잔액과 대사해 차이를 정리 {NONE} (실무 대사 절차)",
            f"법인세법 제112조(장부의 비치·기장) {NOCHK}",
            "통장에만 있는 거래는 내용 계정으로 전표 입력(예: 예금이자 → (차) 보통예금·선납세금 / (대) 이자수익), 장부에만 있는 전표는 증빙 확인 후 취소·정정"),
    "X-2": (f"비용은 발생한 기간에 인식 — 카드 사용분은 사용일에 비용·미지급금 {NONE} (실무 대사 절차)",
            f"법인세법 제116조(지출증명서류의 수취·보관) {NOCHK}",
            "(차) 해당 비용(+부가세대급금) / (대) 미지급금(카드사) — 카드 이용내역 승인일 기준으로 입력"),
    "X-3": (f"수익·비용의 완전성 — 세금계산서 발급·수취분이 장부에 모두 있어야 함 {NONE}",
            f"부가가치세법 제32조(세금계산서 발급), 제15조·제16조(공급시기), 제17조(대가를 받고 세금계산서를 먼저 발급하는 특례), "
            f"제60조(세금계산서 미발급 등 가산세) {NOCHK}",
            "홈택스에만 있는 세금계산서는 매입매출전표 입력, 선수금에 세금계산서가 없으면 공급시기·계약 조건을 확인해 발급(또는 공급시기 도래 전이면 그대로 둠)"),
}
NAME = {"X-1": "통장–장부 불일치", "X-2": "카드–장부 불일치", "X-3": "세금계산서–장부 불일치"}
MAX_ROWS = 8   # 한 방향에서 건별로 올리는 최대 건수(나머지는 묶어서 한 건)


def won(x):
    return f"{x:,.0f}"


def nfc(s):
    return unicodedata.normalize("NFC", str(s))


def files(folder, words, exts=(".xlsx", ".xls", ".csv")):
    out = []
    for f in sorted(Path(folder).iterdir(), key=lambda p: nfc(p.name)):
        n = nfc(f.name)
        if f.is_file() and f.suffix.lower() in exts and any(w in n for w in words):
            out.append(f)
    return out


def money(v):
    try:
        s = str(v).replace(",", "").strip()
        return float(s) if s not in ("", "nan", "None") else 0.0
    except (TypeError, ValueError):
        return 0.0


def read_grid(f):
    """표 위에 제목·조회기간 머리 행이 있는 내려받기 파일을 2차원 목록으로."""
    if f.suffix.lower() == ".csv":
        for enc in ("cp949", "utf-8-sig", "utf-8"):
            try:
                with open(f, encoding=enc, newline="") as fh:
                    return list(csv.reader(fh))
            except UnicodeDecodeError:
                continue
        return []
    raw = pd.read_excel(f, sheet_name=0, header=None, dtype=object)
    return [[None if pd.isna(v) else v for v in r] for r in raw.values.tolist()]


def table(f, must):
    """must의 모든 조건을 칸 이름이 만족하는 첫 행을 머리글로 본 DataFrame. 조건이 튜플이면 그중 하나만 있으면 된다."""
    g = read_grid(f)
    for i, r in enumerate(g):
        cells = [nfc(c).strip() if c is not None else "" for c in r]
        if all(any(w in c for c in cells for w in (m if isinstance(m, tuple) else (m,))) for m in must):
            seen, head = {}, []
            for c in cells:
                seen[c] = seen.get(c, 0) + 1
                head.append(c if seen[c] == 1 else f"{c}_{seen[c]}")
            rows = [x + [None] * (len(head) - len(x)) for x in g[i + 1:] if any(v not in (None, "") for v in x)]
            return pd.DataFrame([x[:len(head)] for x in rows], columns=head)
    return None


def _flex_table(f, need):
    """v4.10: table()이 글자 그대로 못 찾을 때, 같은 뜻의 열 이름 목록(evidence_cols.ALIASES)으로 머리 행을 찾는다."""
    if f.suffix.lower() == ".csv":
        return None
    try:
        xl = pd.ExcelFile(f)
    except (OSError, ValueError):
        return None
    for sh in xl.sheet_names:
        df = EC.read_sheet(xl, sh, need)
        if df is not None:
            return df
    return None


def col(df, *cands, exclude=()):
    for c in cands:
        for name in df.columns:
            if c in name and not any(e in name for e in exclude):
                return name
    return None


def to_date(s):
    return pd.to_datetime(pd.Series(s).astype(str).str.replace(".", "-", regex=False).str.replace("/", "-", regex=False).str[:10],
                          errors="coerce")


# ── X-1 통장 ─────────────────────────────────────────────
def read_bank(folder):
    out, names = [], []
    for f in files(folder, ("은행", "거래내역", "입출금")):
        if "카드" in nfc(f.name):
            continue
        df = table(f, ["잔액", ("입금", "맡기신"), ("출금", "찾으신")])
        if df is None:
            continue
        c_out = col(df, "출금", "찾으신")
        c_in = col(df, "입금", "맡기신")
        c_dt = col(df, "거래일")
        c_bal = col(df, "잔액", exclude=("전",))
        if not (c_out and c_in and c_dt):
            continue
        c_who = col(df, "내용", "보낸분", "받는분", "상대", "의뢰인", "수취인", "기재내용", "기록사항", exclude=("거래내용",)) or col(df, "거래내용")
        c_memo = col(df, "적요", "거래내용")
        b = pd.DataFrame({
            "date": to_date(df[c_dt]).values,
            "amt": [money(i) - money(o) for i, o in zip(df[c_in], df[c_out])],
            "who": df[c_who].fillna("").astype(str).values if c_who else "",
            "memo": df[c_memo].fillna("").astype(str).values if c_memo else "",
            "bal": [money(v) for v in df[c_bal]] if c_bal else 0.0,
        })
        b = b[b["date"].notna() & (b["amt"] != 0)]
        if b.empty:
            continue
        b["file"] = nfc(f.name)
        out.append(b)
        names.append(nfc(f.name))
    return (pd.concat(out, ignore_index=True) if out else None), names


def bank_accounts(j):
    return sorted(a for a in set(j["account"]) if ("예금" in a and not any(x in a for x in ("정기", "적금", "예수", "외화")))
                  or a in ("당좌예금", "보통예금"))


def match_one_to_one(left, right, key="amt", days=3):
    """left 각 행에 같은 금액·days일 이내의 right 행을 하나씩(가까운 날짜 먼저) 짝짓는다. 반환: {left idx: right idx}"""
    pairs, used = {}, set()
    by_amt = {}
    for ri, r in right.iterrows():
        by_amt.setdefault(round(r[key]), []).append((ri, r["date"]))
    cand = []
    for li, l in left.iterrows():
        for ri, rd in by_amt.get(round(l[key]), []):
            gap = abs((rd - l["date"]).days)
            if gap <= days:
                cand.append((gap, li, ri))
    for gap, li, ri in sorted(cand):
        if li in pairs or ri in used:
            continue
        pairs[li] = ri
        used.add(ri)
    return pairs


def near_pairs(left, right, lkey="amt", rkey="amt"):
    """1:1로 안 맞고 남은 두 목록에서 '같은 거래인데 한쪽을 잘못 적은' 짝을 찾는다.
    ① 같은 금액, 날짜만 4~31일 차이 ② 3일 이내, 같은 방향, 금액이 1% 이내로 다르거나 숫자 자리만 바뀜(1,640,000 ↔ 1,604,000).
    반환: [(left idx, right idx, 종류)]"""
    def digits(x):
        return "".join(sorted(str(int(round(abs(x))))))
    out, ul, ur = [], set(), set()
    for kind in ("date", "amount"):
        cand = []
        for li, l in left.iterrows():
            if li in ul:
                continue
            for ri, r in right.iterrows():
                if ri in ur or (l[lkey] > 0) != (r[rkey] > 0):
                    continue
                gap = abs((r["date"] - l["date"]).days)
                a, b = abs(l[lkey]), abs(r[rkey])
                if kind == "date" and abs(a - b) < 1 and 3 < gap <= 31:
                    cand.append((gap, li, ri))
                elif kind == "amount" and gap <= 3 and abs(a - b) >= 1 and (abs(a - b) <= 0.01 * max(a, b) or digits(a) == digits(b)):
                    cand.append((abs(a - b), li, ri))
        for _, li, ri in sorted(cand):
            if li in ul or ri in ur:
                continue
            ul.add(li)
            ur.add(ri)
            out.append((li, ri, kind))
    return out


SMALL = 10_000   # 이보다 작은 통장에만 있는 출금(송금수수료 등)은 한 건으로 묶는다
SUBSET_MAX = 16  # 같은 날 통장 거래 중 일부 합계를 찾을 때 볼 최대 건수(2^16 조합)


def subset_sum(pool, target):
    """pool(금액 열 amt)에서 합계가 target인 2건 이상 조합의 인덱스. 건수가 많으면 큰 금액 순 SUBSET_MAX건만 본다."""
    if len(pool) < 2:
        return None
    p = pool.reindex(pool["amt"].abs().sort_values(ascending=False).index).head(SUBSET_MAX)
    idx, vals = list(p.index), [round(v) for v in p["amt"]]
    t = round(target)
    best = None
    for mask in range(1, 1 << len(vals)):
        if bin(mask).count("1") < 2:
            continue
        s = sum(v for k, v in enumerate(vals) if mask >> k & 1)
        if s == t:
            pick = [idx[k] for k in range(len(vals)) if mask >> k & 1]
            if best is None or len(pick) < len(best):
                best = pick
    return best


def x1(j, folder, cdate, add, notes, skipped, ok):
    bank, names = read_bank(folder)
    if bank is None:
        skipped.append({"기준": "X-1", "이유": "증빙 폴더에 은행 거래내역(입금·출금·잔액 열이 있는 파일)이 없어 통장과 장부를 대조하지 못함"})
        return
    y = cdate.year
    bank = bank[bank["date"].dt.year == y].copy()
    accts = bank_accounts(j)
    led = j[j["account"].isin(accts) & (j["date"].dt.year == y)].copy()
    led["amt"] = led["debit"] - led["credit"]
    # v4.10: 한 전표에서 예금을 여러 줄로 나눠 적은 것(4대보험을 국민연금·건강·고용 줄로 등)은 전표 합계 한 줄로 본다.
    #       통장은 한 번에 나가므로 줄 단위로 맞추면 가짜 차이가 생긴다(블라인드 시험 오탐 33건).
    n_lines = len(led)
    led = (led.groupby(["voucher", "account"], as_index=False, sort=False)
              .agg(date=("date", "first"), amt=("amt", "sum"),
                   memo=("memo", lambda m: " / ".join(dict.fromkeys(str(x) for x in m if str(x).strip()))),
                   partner=("partner", "first")))
    merged = n_lines - len(led)
    led = led[led["amt"] != 0]
    if led.empty:
        skipped.append({"기준": "X-1", "이유": f"장부에 예금 계정({', '.join(accts) or '없음'}) 전표가 없어 통장과 대조하지 못함"})
        return
    pairs = match_one_to_one(bank, led)
    b_left = bank.drop(index=list(pairs))
    l_left = led.drop(index=list(pairs.values()))
    # 같은 날(±1일)·같은 방향 여러 건의 합계가 장부 한 줄과 같으면 일괄 처리(급여 이체 등)로 본다
    batch = 0
    for li, l in l_left.sort_values("date").iterrows():
        pool = b_left[(abs((b_left["date"] - l["date"]).dt.days) <= 1) & ((b_left["amt"] > 0) == (l["amt"] > 0))]
        if len(pool) < 2:
            continue
        groups = [pool[pool["memo"] == m] for m in pool["memo"].unique()] + [pool]
        hit = next((g.index for g in groups if len(g) >= 2 and abs(g["amt"].sum() - l["amt"]) < 1), None)
        if hit is None:
            hit = subset_sum(pool, l["amt"])   # 같은 날 출금 중 일부만 합친 일괄 처리(관리비 묶음 등)
        if hit is not None:
            b_left = b_left.drop(index=hit)
            l_left = l_left.drop(index=li)
            batch += 1
    # 장부 한 줄 = 다른 날(31일 이내) 통장 여러 건 합계: 일괄 처리인데 날짜를 다르게 잡음
    for li, l in l_left.sort_values("date").iterrows():
        pool = b_left[(abs((b_left["date"] - l["date"]).dt.days) <= 31) & ((b_left["amt"] > 0) == (l["amt"] > 0))]
        for d, g0 in pool.groupby("date"):
            pick = g0.index if len(g0) >= 2 and abs(g0["amt"].sum() - l["amt"]) < 1 else subset_sum(g0, l["amt"])
            g = g0.loc[pick] if pick is not None else g0.iloc[0:0]
            if len(g) >= 2:
                add("X-1", "확인 필요", f"전표 {l['voucher']} ({l['date']:%Y-%m-%d}, {l['account']})",
                    f"장부 {won(abs(l['amt']))}원(적요 '{l['memo']}')은 통장 {d:%Y-%m-%d} {len(g)}건 합계와 같은데 날짜가 {abs((d - l['date']).days)}일 다름 "
                    f"({', '.join(sorted(set(g['who']) - {''}))}) — 비용 귀속월·지급일 확인", abs(l["amt"]))
                b_left = b_left.drop(index=g.index)
                l_left = l_left.drop(index=li)
                batch += 1
                break
    near = near_pairs(b_left, l_left)
    notes.append(f"통장 대조(X-1): {', '.join(names)} {len(bank)}건을 장부 예금 계정({', '.join(accts)}) {len(led)}줄과 맞춤 — "
                 f"{f'(한 전표 안 여러 줄 {merged}줄을 전표 합계로 합침) ' if merged else ''}1:1 {len(pairs)}건, 같은 날 일괄 처리 {batch}건, 금액·날짜를 다르게 적은 짝 {len(near)}건, "
                 f"통장에만 {len(b_left) - len(near)}건, 장부에만 {len(l_left) - len(near)}건")
    def kind(r):
        return f"{'입금' if r['amt'] > 0 else '출금'} {won(abs(r['amt']))}원"
    for bi, li, k in near:
        b, l = b_left.loc[bi], l_left.loc[li]
        if k == "amount":
            txt = (f"통장 {b['date']:%Y-%m-%d} {kind(b)}(적요 '{b['memo']}', 상대 '{b['who'] or '없음'}')를 장부 전표 {l['voucher']}"
                   f"({l['date']:%Y-%m-%d}, 적요 '{l['memo']}')에 {won(abs(l['amt']))}원으로 적음 — 차이 {won(abs(b['amt']) - abs(l['amt']))}원(입력 오류 의심)")
            add("X-1", "오류 의심", f"전표 {l['voucher']} ({l['date']:%Y-%m-%d}, {l['account']})", txt, abs(abs(b["amt"]) - abs(l["amt"])))
        else:
            txt = (f"통장 {b['date']:%Y-%m-%d} {kind(b)}(적요 '{b['memo']}')를 장부는 {l['date']:%Y-%m-%d}(전표 {l['voucher']}, 적요 '{l['memo']}')에 잡음 — "
                   f"날짜 {abs((b['date'] - l['date']).days)}일 차이(기간 귀속·이자 계산일 확인)")
            add("X-1", "확인 필요", f"전표 {l['voucher']} ({l['date']:%Y-%m-%d}, {l['account']})", txt, abs(b["amt"]))
    b_left = b_left.drop(index=[p[0] for p in near])
    l_left = l_left.drop(index=[p[1] for p in near])
    small = b_left[(b_left["amt"] < 0) & (b_left["amt"].abs() < SMALL)]
    if len(small) >= 2:
        b_left = b_left.drop(index=small.index)
        memos = ", ".join(sorted(set(small["memo"]) - {""})) or "적요 없음"
        add("X-1", "누락 의심", "통장 소액 출금",
            f"통장에만 있는 {SMALL:,}원 미만 출금 {len(small)}건 합계 {won(-small['amt'].sum())}원({memos}) — 지급수수료 등으로 입력", -small["amt"].sum())
    rows = b_left.reindex(b_left["amt"].abs().sort_values(ascending=False).index)
    for _, r in rows.head(MAX_ROWS).iterrows():
        txt = f"{r['date']:%Y-%m-%d} 통장 {kind(r)}(적요 '{r['memo']}', 상대 '{r['who'] or '없음'}', {r['file']})인데 장부 예금 전표에 같은 금액이 없음"
        amt = abs(r["amt"])
        if r["amt"] > 0 and re.search("이자|결산", r["memo"] + r["who"]):
            gross = r["amt"] / 0.846
            txt += (f". 예금이자로 보이면 원천징수 전 총액 추정 {won(gross)}원(법인세 14%+지방소득세 1.4% 가정) — "
                    f"(차) 보통예금 {won(r['amt'])} · 선납세금 / (대) 이자수익")
        add("X-1", "누락 의심", f"통장 {r['date']:%Y-%m-%d} ({r['memo'] or r['who']})", txt, amt)
    if len(rows) > MAX_ROWS:
        rest = rows.iloc[MAX_ROWS:]
        add("X-1", "누락 의심", "통장(나머지)", f"통장에만 있는 거래 {len(rest)}건 더 있음(입금 {won(rest[rest['amt'] > 0]['amt'].sum())}원, "
            f"출금 {won(-rest[rest['amt'] < 0]['amt'].sum())}원) — 통장 내역으로 하나씩 확인", rest["amt"].abs().sum())
    lrows = l_left.reindex(l_left["amt"].abs().sort_values(ascending=False).index)
    for _, r in lrows.head(MAX_ROWS).iterrows():
        add("X-1", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
            f"장부 {r['account']} {'증가' if r['amt'] > 0 else '감소'} {won(abs(r['amt']))}원(적요 '{r['memo']}')인데 3일 안에 같은 금액의 통장 거래가 없음",
            abs(r["amt"]))
    if len(lrows) > MAX_ROWS:
        rest = lrows.iloc[MAX_ROWS:]
        add("X-1", "확인 필요", "예금 전표(나머지)", f"장부에만 있는 예금 전표 {len(rest)}건 더 있음(합계 {won(rest['amt'].abs().sum())}원)",
            rest["amt"].abs().sum())
    # 기말 잔액: 파일마다 마지막 거래 후 잔액의 합 vs 장부 예금 기말
    last = bank.sort_values("date").groupby("file").tail(1)
    bank_end = float(last["bal"].sum())
    if bank_end:
        opening = 0.0
        if "_opening" in j.attrs:
            opening = sum(j.attrs["_opening"].get(a, 0) for a in accts)
        led_end = opening + float(j[j["account"].isin(accts)]["debit"].sum() - j[j["account"].isin(accts)]["credit"].sum())
        diff = bank_end - led_end
        if abs(diff) >= 1 and "_opening" in j.attrs:
            add("X-1", "오류 의심", f"{', '.join(accts)} 기말 잔액",
                f"통장 기말 잔액 {won(bank_end)}원 vs 장부 기말 {won(led_end)}원, 차이 {won(diff)}원 — 위 통장·장부 한쪽에만 있는 거래로 차이를 설명하고 정리",
                abs(diff))
        elif "_opening" in j.attrs:
            ok.append({"기준": "X-1", "내용": f"예금 기말 잔액 {won(led_end)}원", "정상으로 본 이유": "통장 마지막 거래 후 잔액 합계와 같음"})


# ── X-2 카드 ─────────────────────────────────────────────
def read_card(folder):
    out, names, unread = [], [], []
    for f in files(folder, ("카드",)):
        n = nfc(f.name)
        if "매입내역" in n or "매출" in n:   # 홈택스 사업용카드 매입내역·카드 매출자료는 별도(공급가액 기준)
            continue
        # v4.10: 승인번호가 없는 카드사 양식도 읽음(이용일·이용금액만 있으면 됨). 열 이름은 evidence_cols의 같은 뜻 목록으로 찾음
        df = table(f, ["승인번호", "이용"])
        if df is None:
            df = _flex_table(f, ["이용일", "이용금액"])
        if df is None:
            unread.append(n)
            continue
        c_dt = col(df, "이용일") or EC.find_col(df.columns, "이용일")
        c_amt = col(df, "이용금액", exclude=("해외",)) or EC.find_col(df.columns, "이용금액")
        if not (c_dt and c_amt):
            unread.append(n)
            continue
        c_store, c_no, c_user = (EC.find_col(df.columns, k) for k in ("가맹점명", "승인번호", "이용자"))
        c = pd.DataFrame({
            "date": to_date(df[c_dt]).values,
            "amt": [money(v) for v in df[c_amt]],
            "store": df[c_store].fillna("").astype(str).values if c_store else "",
            "no": df[c_no].fillna("").astype(str).values if c_no else "",
            "user": df[c_user].fillna("").astype(str).values if c_user else "",
        })
        c = c[c["date"].notna() & (c["amt"] != 0)]
        c["file"] = n
        out.append(c)
        names.append(n)
    read_card.unread = unread
    return (pd.concat(out, ignore_index=True) if out else None), names


def x2(j, folder, cdate, add, notes, skipped, ok, cands):
    card, names = read_card(folder)
    if card is None:
        un = getattr(read_card, "unread", [])
        skipped.append({"기준": "X-2", "이유": (f"법인카드 이용내역({', '.join(un)})은 있으나 이용일·이용금액 열을 찾지 못해 대조하지 못함 — 열 이름 확인" if un else
                                               "증빙 폴더에 법인카드 이용내역(이용일·이용금액 열)이 없어 카드와 장부를 대조하지 못함")})
        return
    y = cdate.year
    card = card[card["date"].dt.year == y].copy()
    # 승인·취소 짝(같은 가맹점·같은 금액, 취소가 30일 이내) 빼기
    drop = set()
    for ci, c in card[card["amt"] < 0].iterrows():
        m = card[(card["amt"] == -c["amt"]) & (card["store"] == c["store"]) & ~card.index.isin(drop)
                 & ((c["date"] - card["date"]).dt.days.between(0, 30))]
        if not m.empty:
            drop |= {ci, m.index[0]}
    use = card.drop(index=list(drop))
    liab = j[(j["date"].dt.year == y) & j["partner"].str.contains("카드") &
             j["account"].str.contains("미지급")].copy()
    liab["amt"] = liab["credit"] - liab["debit"]
    usage = liab[liab["amt"] > 0]
    if usage.empty:
        skipped.append({"기준": "X-2", "이유": "장부에 카드사 거래처의 미지급금 대변 전표가 없어 카드 사용분과 대조하지 못함(카드 사용을 다른 계정으로 잡는지 확인)"})
        return
    pairs = match_one_to_one(use, usage)
    c_left = use.drop(index=list(pairs))
    l_left = usage.drop(index=list(pairs.values()))
    near = near_pairs(c_left, l_left)
    notes.append(f"카드 대조(X-2): {', '.join(names)} {len(card)}건(승인·취소 짝 {len(drop) // 2}쌍 제외)을 장부 카드 미지급금 {len(usage)}줄과 맞춤 — "
                 f"맞음 {len(pairs)}건, 금액·날짜를 다르게 적은 짝 {len(near)}건, 카드에만 {len(c_left) - len(near)}건, 장부에만 {len(l_left) - len(near)}건")
    for ci, li, k in near:
        c, l = c_left.loc[ci], l_left.loc[li]
        if k == "amount":
            add("X-2", "오류 의심", f"전표 {l['voucher']} ({l['date']:%Y-%m-%d}, {l['account']})",
                f"카드 {c['date']:%Y-%m-%d} {won(c['amt'])}원(가맹점 '{c['store']}', 승인번호 {c['no']})을 장부에 {won(l['amt'])}원으로 적음 — "
                f"차이 {won(c['amt'] - l['amt'])}원(입력 오류 의심)", abs(c["amt"] - l["amt"]))
        else:
            add("X-2", "확인 필요", f"전표 {l['voucher']} ({l['date']:%Y-%m-%d}, {l['account']})",
                f"카드 {c['date']:%Y-%m-%d} {won(c['amt'])}원(가맹점 '{c['store']}', 승인번호 {c['no']})을 장부는 {l['date']:%Y-%m-%d}에 잡음 — "
                f"날짜 {abs((c['date'] - l['date']).days)}일 차이(같은 금액의 다른 사용일 수 있어 승인번호로 확인)", c["amt"])
    c_left = c_left.drop(index=[p[0] for p in near])
    l_left = l_left.drop(index=[p[1] for p in near])
    for _, r in c_left.reindex(c_left["amt"].abs().sort_values(ascending=False).index).head(MAX_ROWS).iterrows():
        add("X-2", "누락 의심", f"카드 {r['date']:%Y-%m-%d} ({r['store']})",
            f"{r['date']:%Y-%m-%d} 카드 {'사용' if r['amt'] > 0 else '취소'} {won(abs(r['amt']))}원(가맹점 '{r['store']}', 이용자 {r['user'] or '없음'}, 승인번호 {r['no']})인데 "
            "장부 카드 미지급금에 3일 안의 같은 금액이 없음", abs(r["amt"]))
    if len(c_left) > MAX_ROWS:
        rest = c_left.iloc[MAX_ROWS:]
        add("X-2", "누락 의심", "카드(나머지)", f"카드에만 있는 사용 {len(rest)}건 더 있음(합계 {won(rest['amt'].sum())}원)", rest["amt"].abs().sum())
    for _, r in l_left.head(MAX_ROWS).iterrows():
        add("X-2", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
            f"장부 카드 미지급금 {won(r['amt'])}원(거래처 {r['partner']}, 적요 '{r['memo']}')인데 카드 이용내역에 3일 안의 같은 금액이 없음", r["amt"])
    # A-1 중복 의심을 카드 승인번호로 다시 본다
    for f in list(cands):
        if f.get("기준") != "A-1":
            continue
        vs = re.findall(r"\d{4}-\d{5}", str(f.get("위치", "")))
        rows = j[j["voucher"].isin(vs)]
        cl = rows[rows["partner"].str.contains("카드") & rows["account"].str.contains("미지급") & (rows["credit"] > 0)]
        if len(vs) < 2 or len(cl) < 2 or not (card["no"] != "").any():   # v4.10: 승인번호 없는 양식이면 이 확인을 건너뜀
            continue
        hits = set()
        for _, r in cl.iterrows():
            m = card[(card["amt"].round() == round(r["credit"])) & (abs((card["date"] - r["date"]).dt.days) <= 3) & (card["amt"] > 0)]
            hits |= set(m["no"])
        if len(hits) >= len(cl):
            cands.remove(f)
            ok.append({"기준": "A-1", "내용": f"{f['위치']} — {f['근거 데이터']}",
                       "정상으로 본 이유": f"카드 이용내역에 승인번호가 다른 결제 {len(hits)}건({', '.join(sorted(hits))})이 있어 별개 결제로 봄(X-2 카드 대조)"})


# ── X-3 세금계산서 ───────────────────────────────────────
def read_vat_book(ledger):
    try:
        xl = pd.ExcelFile(ledger)
    except (OSError, ValueError):
        return None
    sh = next((s for s in xl.sheet_names if "매입매출" in s), None)
    if not sh:
        return None
    raw = pd.read_excel(xl, sh, header=None, dtype=object)
    h = next((i for i, r in raw.iterrows() if "유형코드" in [str(v).strip() for v in r.values]), None)
    if h is not None:
        m = pd.read_excel(xl, sh, header=h, dtype=object)
        m.columns = [str(c).strip() for c in m.columns]
    else:
        # v4.10: 유형코드(숫자) 대신 유형(과세·카과·면세 글자)과 구분(매출·매입)만 있는 매입매출장도 읽음
        m = EC.read_sheet(xl, sh, ["공급가액", "유형"])
        if m is None:
            return None
        EC.canon(m, ["일자", "사업자번호", "유형"])
        side_col = next((c for c in m.columns if EC.nfc(c) in ("구분", "매입매출구분", "매출/매입")), None)
        if side_col is None or "유형" not in m.columns:
            return None
        m["유형코드"] = [EC.VAT_CODE.get(EC.nfc(a), {}).get(EC.nfc(b)) for a, b in zip(m[side_col], m["유형"])]
    if "일자" not in m.columns:
        EC.canon(m, ["일자"])
    if "일자" not in m.columns:
        return None
    m["date"] = to_date(m["일자"]).values
    m["code"] = pd.to_numeric(m["유형코드"], errors="coerce")
    for c in ("공급가액", "부가세", "합계"):
        if c in m.columns:
            m[c] = m[c].map(money)
    m["biz"] = m["사업자번호"].fillna("").astype(str).str.replace("-", "") if "사업자번호" in m.columns else ""
    m["e"] = m["전자"].fillna("").astype(str).str.upper().eq("Y") if "전자" in m.columns else True
    return m[m["date"].notna()]


def read_invoices(folder, side):
    out = []
    for f in files(folder, ("세금계산서",), exts=(".xlsx", ".xls")):
        n = nfc(f.name)
        if side not in n:
            continue
        df = table(f, ["승인번호", "공급가액"])
        if df is None:
            continue
        biz = col(df, "공급받는자사업자" if side == "매출" else "공급자사업자") or col(df, "사업자번호", "등록번호")   # v4.10
        name_cols = [c for c in df.columns if c.startswith("상호")]
        nm = name_cols[1 if side == "매출" and len(name_cols) > 1 else 0] if name_cols else None
        x = pd.DataFrame({
            "date": to_date(df[col(df, "작성일자")]).values,
            "amt": [money(v) for v in df["공급가액"]],
            "tax": [money(v) for v in df[col(df, "세액")]] if col(df, "세액") else 0.0,
            "biz": df[biz].fillna("").astype(str).str.replace("-", "").values if biz else "",
            "name": df[nm].fillna("").astype(str).values if nm else "",
            "kind": df[col(df, "분류", "구분")].fillna("").astype(str).values if col(df, "분류", "구분") else "",
            "no": df["승인번호"].fillna("").astype(str).values,
        })
        x = x[x["date"].notna()]
        x["file"] = n
        out.append(x)
    return pd.concat(out, ignore_index=True) if out else None


def x3(j, folder, ledger, cdate, add, notes, skipped, ok):
    y = cdate.year
    book = read_vat_book(ledger)
    sales, buys = read_invoices(folder, "매출"), read_invoices(folder, "매입")
    if sales is None and buys is None:
        skipped.append({"기준": "X-3", "이유": "증빙 폴더에 전자세금계산서 목록(매출·매입)이 없어 세금계산서와 장부를 대조하지 못함"})
        return
    if book is None:
        skipped.append({"기준": "X-3", "이유": "장부에 매입매출장 시트가 없거나 유형(유형코드)·공급가액 열을 읽지 못해 세금계산서와 대조하지 못함"})
        return
    for side, inv, codes in (("매출", sales, (11, 12)), ("매입", buys, (51, 52, 54, 55))):
        if inv is None:
            skipped.append({"기준": "X-3", "이유": f"전자세금계산서 {side} 목록이 없어 {side} 쪽은 대조하지 못함"})
            continue
        inv = inv[inv["date"].dt.year == y].copy()
        # v4.10: 홈택스 목록에 (면세) 계산서가 함께 있으면 장부의 면세 유형(13·53)도 맞춘다
        if inv["kind"].astype(str).str.contains("계산서").any() and (~inv["kind"].astype(str).str.contains("세금")).any():
            codes = tuple(codes) + ((13,) if side == "매출" else (53,))
        bk = book[(book["date"].dt.year == y) & book["code"].isin(codes) & book["e"]].copy()
        # v4.10: 매입매출장에 사업자번호가 없으면 거래처 이름(㈜·공백·괄호 제거)으로 맞춘다
        by_name = not (bk["biz"].astype(str).str.strip() != "").any() if len(bk) else False
        if by_name:
            nm = lambda x: re.sub(r"\(주\)|㈜|주식회사|\(.*?\)|\s", "", str(x))
            inv["biz"] = inv["name"].map(nm)
            bk["biz"] = bk[next((c for c in bk.columns if "거래처" in c), "biz")].map(nm) if any("거래처" in c for c in bk.columns) else ""
            notes.append(f"세금계산서 대조(X-3, {side}): 매입매출장에 사업자번호가 없어 거래처 이름으로 맞춤")
        inv["key"] = inv["biz"] + "|" + inv["amt"].round().astype(int).astype(str)
        bk["key"] = bk["biz"] + "|" + bk["공급가액"].round().astype(int).astype(str)
        used, miss = set(), []
        for ii, r in inv.iterrows():
            m = bk[(bk["key"] == r["key"]) & ~bk.index.isin(used)]
            m = m[abs((m["date"] - r["date"]).dt.days) <= 31]
            if m.empty:
                miss.append(r)
            else:
                used.add(abs((m["date"] - r["date"]).dt.days).idxmin())
        extra = bk[~bk.index.isin(used)]
        # v4.10: 홈택스엔 (면세) 계산서인데 장부는 같은 거래처를 과세로 나눠 적음(공급가액+부가세 ≈ 계산서 금액) → 매입세액 부당 공제 의심
        if side == "매입":
            hit_inv, hit_bk = [], set()
            for r in miss:
                if "계산서" not in str(r["kind"]) or "세금" in str(r["kind"]):
                    continue
                m = extra[(extra["biz"] == r["biz"]) & (extra["code"] == 51) & ~extra.index.isin(hit_bk)
                          & (abs((extra["date"] - r["date"]).dt.days) <= 31)]
                m = m[abs(m["공급가액"] * 1.1 - r["amt"]) <= max(1000, 0.1 * r["amt"])]
                if not m.empty:
                    k = abs((m["date"] - r["date"]).dt.days).idxmin()
                    hit_bk.add(k)
                    hit_inv.append((r, extra.loc[k]))
            if hit_inv:
                vat = sum(b.get("부가세", 0) or 0 for _, b in hit_inv)
                names = sorted({r["name"] for r, _ in hit_inv})
                add("X-3", "오류 의심", f"매입매출장 {', '.join(names)} ({len(hit_inv)}건)",
                    f"홈택스에는 (면세) 전자계산서로 받은 {', '.join(names)} 매입 {len(hit_inv)}건(계산서 합계 {won(sum(r['amt'] for r, _ in hit_inv))}원)을 "
                    f"장부 매입매출장은 과세로 나눠 부가세 {won(vat)}원을 매입세액으로 공제함 — 면세 매입은 공제 대상이 아님(부가세대급금 → 원가로 대체, 부가세 수정신고 검토)",
                    vat)
                ids = {id(r) for r, _ in hit_inv}
                miss = [r for r in miss if id(r) not in ids]
                extra = extra[~extra.index.isin(hit_bk)]
        # 같은 사업자번호·31일 이내인데 공급가액만 조금 다르거나(1% 이내) 숫자 자리가 바뀐 짝
        paired, keep = set(), []
        for r in miss:
            m = extra[(extra["biz"] == r["biz"]) & ~extra.index.isin(paired) & (abs((extra["date"] - r["date"]).dt.days) <= 31)]
            m = m[m["공급가액"].map(lambda v: abs(v - r["amt"]) >= 1 and (abs(v - r["amt"]) <= 0.01 * max(abs(v), abs(r["amt"]))
                                                   or sorted(str(int(abs(round(v))))) == sorted(str(int(abs(round(r["amt"])))))))]
            if m.empty:
                keep.append(r)
                continue
            b = m.iloc[0]
            paired.add(m.index[0])
            add("X-3", "오류 의심", f"매입매출장 {b['date']:%Y-%m-%d} ({b.get('거래처', '')})",
                f"홈택스 {side} {r['date']:%Y-%m-%d} {r['name']} 공급가액 {won(r['amt'])}원(승인번호 {r['no']})을 장부에 {won(b['공급가액'])}원으로 적음 — "
                f"차이 {won(r['amt'] - b['공급가액'])}원(입력 오류 의심)", abs(r["amt"] - b["공급가액"]))
        miss, extra = keep, extra[~extra.index.isin(paired)]
        notes.append(f"세금계산서 대조(X-3, {side}): 홈택스 {len(inv)}건을 장부 매입매출장 전자 발급분 {len(bk)}건과 맞춤 — "
                     f"맞음 {len(used)}건, 금액을 다르게 적은 짝 {len(paired)}건, 홈택스에만 {len(miss)}건, 장부에만 {len(extra)}건")
        # v4.10: 같은 거래처가 3건 이상 빠졌으면 한 건으로 묶는다(정기 수수료 세금계산서 등)
        groups = {}
        for r in miss:
            groups.setdefault(r["biz"] or r["name"], []).append(r)
        for g in [g for g in groups.values() if len(g) >= 3]:
            add("X-3", "누락 의심", f"{side} 세금계산서 {g[0]['name']} ({len(g)}건)",
                f"홈택스 {side} {g[0]['kind'] or '세금계산서'} {g[0]['name']} {len(g)}건(공급가액 합계 {won(sum(r['amt'] for r in g))}원, "
                f"{min(r['date'] for r in g):%Y-%m-%d}~{max(r['date'] for r in g):%Y-%m-%d})이 장부 매입매출장에 없음 — 정기 거래(수수료 등)를 통째로 빠뜨렸는지 확인",
                sum(r["amt"] for r in g))
        miss = [r for g in groups.values() if len(g) < 3 for r in g]
        for r in miss[:MAX_ROWS]:
            add("X-3", "누락 의심", f"{side} 세금계산서 {r['date']:%Y-%m-%d} ({r['name']})",
                f"홈택스 {side} {r['kind'] or '세금계산서'} {r['date']:%Y-%m-%d} {r['name']} 공급가액 {won(r['amt'])}원(승인번호 {r['no']})이 "
                f"장부 매입매출장에 없음(같은 사업자번호·공급가액, 31일 이내)", abs(r["amt"]))
        for _, r in extra.head(MAX_ROWS).iterrows():
            add("X-3", "확인 필요", f"매입매출장 {r['date']:%Y-%m-%d} ({r.get('거래처', '')})",
                f"장부 {side} 전자 발급분 {r.get('거래처', '')} 공급가액 {won(r['공급가액'])}원(유형 {r.get('유형', '')})이 홈택스 {side} 목록에 없음",
                abs(r["공급가액"]))
    # 선수금에 세금계산서가 없음
    if sales is not None:
        adv = j[(j["date"].dt.year == y) & j["account"].str.contains("선수금") & (j["credit"] > 0)]
        for _, r in adv.iterrows():
            amt = r["credit"]
            if round(amt) % 11:
                continue
            sup = amt / 1.1
            name = re.sub(r"\(주\)|㈜|주식회사|\s", "", r["partner"])
            near = sales[(abs((sales["date"] - r["date"]).dt.days) <= 31) &
                         sales["name"].map(lambda s: bool(name) and name in re.sub(r"\(주\)|㈜|주식회사|\s", "", s))]
            if (abs(near["amt"] - sup) < 1).any() or (abs(near["amt"] - amt) < 1).any():
                continue
            add("X-3", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
                f"{r['partner']} 선수금 {won(amt)}원은 부가세 포함 금액(공급가액 {won(sup)}원 + 세액 {won(amt - sup)}원)으로 보이는데 "
                f"앞뒤 31일 안에 그 거래처 매출 세금계산서가 없음 — 계약상 착수금 지급일이 공급시기(중간지급조건부 등)이면 발급 누락",
                amt - sup)


def run_evidence(j, evidence_dir, ledger, cdate, cfg, cands, opening=None, pre=False):
    """반환: (후보, 데이터 참고사항, 점검하지 못한 기준, 정상으로 본 예외). cands는 이미 나온 후보(A-1 재판정에 씀)."""
    new, notes, skipped, ok = [], [], [], []
    if opening is not None:
        j.attrs["_opening"] = opening

    def add(code, verdict, where, evidence, amount=None):
        acc, tax, fix = LAW[code]
        new.append({"기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where, "근거 데이터": evidence,
                    "금액": None if amount is None else round(float(amount)), "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix})
    x1(j, evidence_dir, cdate, add, notes, skipped, ok)
    x2(j, evidence_dir, cdate, add, notes, skipped, ok, cands)
    x3(j, evidence_dir, ledger, cdate, add, notes, skipped, ok)
    return new, notes, skipped, ok
