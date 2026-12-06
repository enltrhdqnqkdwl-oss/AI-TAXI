"""누적형 진단 시험용 여러 해 장부 만들기(2026-12-06)

클로브가 준 위하고 분개장(2025, 결산 전) 3개사로 앞뒤 해 장부를 가상으로 만든다. 원본은 읽기만 한다.
- 2024(전년): 2025 전표를 1년 앞으로 옮기고, 2024 기말 = 2025 기초가 되도록 2024 기초잔액을 거꾸로 계산
  심은 것(2025 점검 때 나와야 함): ① 2024에만 매달 있던 통신비(가상 거래처) → H-1 '올해 한 번도 없음'
                                    ② 2024 외상매출금 한 거래처 기말 +1,500,000 → H-3 '기초 ≠ 지난 기말'
- 2026(다음 해): 2025 전표를 1년 뒤로 옮기고, 2026 기초 = 2025 기말 + 2025 점검의 결산정리분개(계산분)
  심은 것(2026 점검 때 나와야 함): ③ 매달 있던 거래 하나의 7월 전표 삭제 → H-1 누락 의심
                                    ④ 매달 있던 거래 하나를 10월부터 삭제 → H-1 확인 필요(계약 종료?)
                                    ⑤ 매달 있던 거래 하나의 거래처를 5월부터 새 거래처로 → 예외(거래처 변경)
                                    ⑥ 2025 결산정리분개 하나를 기초잔액에 반영 안 함 → H-3 누락 의심
                                    ⑦ 외상매출금 한 거래처 기초 +1,000,000 → H-3 확인 필요
사용:
  python 누적시험장부_만들기.py prev   # 2024 장부
  python 누적시험장부_만들기.py next <회사> <2025 점검후보_계산.json> <2025 반복거래 json>   # 2026 장부
"""
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

SRC = Path(r"C:\Users\dwsdu\Downloads\서울시립대특강_기업과제_로데이터_v2.4\01_클로브\과제1_신고자료검증")
COMPANIES = {"누리솔루션": "A_누리솔루션", "바른살림": "B_바른살림", "세온정밀": "C_세온정밀"}
OUT = Path(__file__).resolve().parent
STAMP = "20261206"
HEAD_ROW = 4          # 분개장 머리글 줄(1부터)
COLS = ["전표일자", "전표번호", "전표유형", "구분", "계정코드", "계정과목", "차변", "대변", "거래처코드", "거래처", "적요", "사원", "부서", "입력일시"]


def src_path(co):
    return next((SRC / COMPANIES[co]).glob("분개장_*.xlsx"))


def out_path(co, year, kind):
    return OUT / co / f"{co}_분개장{year}{kind}_{STAMP}_v1.0.xlsx"


def read(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["분개장"]
    rows = []
    for r in ws.iter_rows(min_row=HEAD_ROW + 1, values_only=True):
        if not r or not r[0]:
            continue
        rows.append(dict(zip(COLS, list(r) + [None] * (len(COLS) - len(r)))))
    acc = {}
    for r in wb["계정과목"].iter_rows(min_row=2, values_only=True):
        if r and r[0]:
            acc[str(r[0])] = (r[1], r[2])
    opening = defaultdict(float)   # (계정코드, 거래처코드|None) → 차변 + / 대변 −
    names = {}
    for r in wb["기초잔액"].iter_rows(min_row=3, values_only=True):
        if not r or not r[0]:
            continue
        key = (str(r[0]), str(r[2]) if r[2] else None)
        opening[key] += float(r[4] or 0) - float(r[5] or 0)
        names[key] = (r[1], r[3])
    partners = [r for r in wb["거래처"].iter_rows(min_row=2, values_only=True) if r and r[0]]
    return wb, rows, acc, opening, names, partners


def shift_year(s, d):
    return None if s is None else re.sub(r"^(\d{4})", lambda m: str(int(m.group(1)) + d), str(s))


def moves(rows, partner_codes):
    mv = defaultdict(float)
    for r in rows:
        code = str(r["계정코드"])
        p = str(r["거래처코드"]) if code in partner_codes and r["거래처코드"] else None
        mv[(code, p)] += float(r["차변"] or 0) - float(r["대변"] or 0)
    return mv


def re_code(acc):
    return next(c for c, (n, k) in acc.items() if k == "자본" and "잉여금" in str(n))


def balance_sheet(acc):
    return {c for c, (n, k) in acc.items() if k in ("자산", "부채", "자본")}


def write(src, out, year, rows, opening, names, acc, new_partners=(), drop_vouchers=()):
    wb = openpyxl.load_workbook(src)
    ws = wb["분개장"]
    ws.cell(row=2, column=5, value=f"기간 : {year}-01-01 ~ {year}-12-31")
    if ws.max_row > HEAD_ROW:
        ws.delete_rows(HEAD_ROW + 1, ws.max_row - HEAD_ROW)
    for r in sorted(rows, key=lambda x: (str(x["전표일자"]), str(x["전표번호"]))):
        ws.append([r[c] for c in COLS])
    # 매입매출장: 날짜 옮기고 지운 전표는 뺌
    sm = wb["매입매출장"]
    keep = []
    d = year - int(str(next(iter(sm.iter_rows(min_row=2, max_row=2, values_only=True)))[0])[:4])
    for r in sm.iter_rows(min_row=2, values_only=True):
        if not r or not r[0]:
            continue
        nd = shift_year(r[0], d)
        if (nd, str(r[1])) in drop_vouchers:
            continue
        keep.append([nd] + list(r[1:]))
    if sm.max_row > 1:
        sm.delete_rows(2, sm.max_row - 1)
    for r in keep:
        sm.append(r)
    ob = wb["기초잔액"]
    ob.cell(row=1, column=1, value=f"전기분 재무상태표({year - 1}-12-31) 및 거래처별 초기이월")
    if ob.max_row > 2:
        ob.delete_rows(3, ob.max_row - 2)
    for (code, p), v in sorted(opening.items(), key=lambda kv: (kv[0][0], kv[0][1] or "")):
        if abs(v) < 0.5:
            continue
        an, pn = names.get((code, p), (acc.get(code, ("", ""))[0], None))
        ob.append([code, an, p, pn, round(v) if v > 0 else 0, round(-v) if v < 0 else 0])
    pw = wb["거래처"]
    for p in new_partners:
        pw.append(list(p))
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        sys.exit(f"[저장 거부] {out.name}이 이미 있습니다.")
    wb.save(out)
    tot = sum(v for v in opening.values())
    print(f"저장: {out.name} — 전표 {len(rows)}줄, 기초잔액 {sum(1 for v in opening.values() if abs(v) >= 0.5)}줄, 기초 차대 차이 {tot:,.0f}")


def make_prev(co):
    """2024: 2025 전표를 1년 앞으로 + 2024에만 있던 통신비, 기초는 거꾸로 계산"""
    src = src_path(co)
    wb, rows, acc, opening, names, partners = read(src)
    pc = {k[0] for k in opening if k[1]}
    prev = []
    for r in rows:
        x = dict(r)
        x["전표일자"], x["입력일시"] = shift_year(r["전표일자"], -1), shift_year(r["입력일시"], -1)
        prev.append(x)
    # ① 2024에만 매달 있던 통신비(가상 거래처 (주)한빛텔레콤, 보통예금 출금)
    tel = next((c for c, (n, k) in acc.items() if n == "통신비"), None) or next(c for c, (n, k) in acc.items() if n == "지급수수료")
    bank = next(c for c, (n, k) in acc.items() if n == "보통예금")
    for m in range(1, 13):
        for side, code, amt in (("차변", tel, 88000), ("대변", bank, 88000)):
            prev.append({"전표일자": f"2024-{m:02d}-20", "전표번호": "00090", "전표유형": "일반전표", "구분": side, "계정코드": code,
                         "계정과목": acc[code][0], "차변": amt if side == "차변" else 0, "대변": amt if side == "대변" else 0,
                         "거래처코드": "00990", "거래처": "(주)한빛텔레콤", "적요": f"{m}월 인터넷·전화 요금", "사원": None, "부서": None,
                         "입력일시": f"2024-{m:02d}-21 10:00:00"})
    mv = moves(prev, pc)
    op = defaultdict(float)
    bs = balance_sheet(acc)
    for k in set(opening) | set(mv):
        if k[0] in bs:
            op[k] = opening.get(k, 0) - mv.get(k, 0)
    rc = re_code(acc)
    op[(rc, None)] = 0
    op[(rc, None)] = -sum(op.values())      # 이익잉여금으로 차대를 맞춤(= 2025 기초 이익잉여금 − 2024 당기순이익)
    # ② 2024 외상매출금 한 거래처 기말을 +1,500,000 (2025 기초와 어긋나게)
    ar = sorted(k for k in op if acc.get(k[0], ("",))[0] == "외상매출금" and k[1])
    if ar:
        op[ar[0]] += 1500000
        op[(rc, None)] -= 1500000
    for k, v in op.items():
        if k[0] in ("10100", "10300") and v < 0:
            print(f"  [주의] {co} 2024 기초 {acc[k[0]][0]} 음수 {v:,.0f}")
    write(src, out_path(co, 2024, "가상"), 2024, prev, op, names, acc,
          new_partners=[("00990", "(주)한빛텔레콤", "000-81-00990", "가상", "일반")])
    return {"회사": co, "연도": 2024, "심은 것": [
        {"번호": "①", "기대": "2025 점검에서 H-1 확인 필요(올해 한 번도 없음)", "내용": f"2024에만 (주)한빛텔레콤 {acc[tel][0]} 매달 88,000원"},
        {"번호": "②", "기대": "2025 점검에서 H-3 확인 필요(외상매출금 차이 1,500,000원)",
         "내용": f"2024 외상매출금 {names.get(ar[0], ('', ar[0][1]))[1] if ar else ''} 기말 +1,500,000원"}]}


def make_next(co, calc_json, recurring_json):
    """2026: 2025 전표를 1년 뒤로 + 반복 거래 3개 편집, 기초 = 2025 기말 + 결산정리분개(하나 빼고) + 외상매출금 +1,000,000"""
    src = src_path(co)
    wb, rows, acc, opening, names, partners = read(src)
    pc = {k[0] for k in opening if k[1]}
    name2code = {}
    for c, (n, k) in acc.items():
        name2code.setdefault(n, c)
    rec = json.loads(Path(recurring_json).read_text(encoding="utf-8"))
    pairs = sorted([r for r in rec if r["거래처"] and len(r["달"]) >= 11], key=lambda r: -r["월 금액"])
    if len(pairs) < 3:
        pairs = sorted([r for r in rec if len(r["달"]) >= 11], key=lambda r: -r["월 금액"])
    p1, p2, p3 = pairs[0], pairs[1], pairs[2]
    vid = lambda r: (str(r["전표일자"]), str(r["전표번호"]))
    hit = lambda r, p: r["계정과목"] == p["계정"] and (r["거래처"] or "") == p["거래처"]
    drop = set()
    for r in rows:
        m = int(str(r["전표일자"])[5:7])
        if hit(r, p1) and m == 7:
            drop.add(vid(r))      # ③
        if hit(r, p2) and m >= 10:
            drop.add(vid(r))      # ④
    swap_v = {vid(r) for r in rows if hit(r, p3) and int(str(r["전표일자"])[5:7]) >= 5}
    nxt = []
    for r in rows:
        if vid(r) in drop:
            continue
        x = dict(r)
        if vid(r) in swap_v and (r["거래처"] or "") == p3["거래처"]:
            x["거래처코드"], x["거래처"] = "00991", "(주)새로운파트너"     # ⑤
        x["전표일자"], x["입력일시"] = shift_year(r["전표일자"], 1), shift_year(r["입력일시"], 1)
        nxt.append(x)
    # 기초 = 2025 기말(기초 + 2025 전표) + 결산정리분개, 손익은 이익잉여금으로
    mv = moves(rows, pc)
    bs = balance_sheet(acc)
    rc = re_code(acc)
    op = defaultdict(float)
    pl = 0.0
    for k in set(opening) | set(mv):
        v = opening.get(k, 0) + mv.get(k, 0)
        if k[0] in bs:
            op[(k[0], k[1])] += v
        else:
            pl += v
    calc = json.loads(Path(calc_json).read_text(encoding="utf-8"))
    adj = [f for f in calc["후보"] if (f.get("계산 결과") or {}).get("분개")]
    # ⑥ 반영 안 할 결산정리분개: 자산·부채 계정이 든 것 중 금액이 가장 큰 것
    def bs_lines(f):
        return [l for l in f["계산 결과"]["분개"] if acc.get(name2code.get(l["계정"], ""), ("", ""))[1] in ("자산", "부채")]
    cands = [f for f in adj if bs_lines(f)]
    skip = max(cands, key=lambda f: max(l["금액"] for l in bs_lines(f))) if cands else None
    used = []
    for f in adj:
        if f is skip:
            continue
        for l in f["계산 결과"]["분개"]:
            code = name2code.get(l["계정"])
            sgn = l["금액"] if l["차대"] == "차" else -l["금액"]
            if code and code in bs:
                key = next((k for k in op if k[0] == code), (code, None))
                op[key] += sgn
            else:
                pl += sgn       # 손익 계정·장부에 없는 계정 → 이익잉여금
        used.append(f["번호"])
    op[(rc, None)] += pl
    # ⑦ 외상매출금 한 거래처 기초 +1,000,000
    ar = sorted(k for k in op if acc.get(k[0], ("",))[0] == "외상매출금" and k[1] and op[k] > 0)
    if ar:
        op[ar[-1]] += 1000000
        op[(rc, None)] -= 1000000
    write(src, out_path(co, 2026, "가상"), 2026, nxt, op, names, acc,
          new_partners=[("00991", "(주)새로운파트너", "000-81-00991", "가상", "일반")], drop_vouchers={(shift_year(a, 0), b) for a, b in drop})
    sl = ", ".join(f"{l['차대']} {l['계정']} {l['금액']:,}" for l in skip["계산 결과"]["분개"]) if skip else ""
    return {"회사": co, "연도": 2026, "심은 것": [
        {"번호": "③", "기대": f"H-1 누락 의심 — {p1['계정']}", "내용": f"{p1['거래처']} {p1['계정']}(월 {p1['월 금액']:,}원) 7월 전표 삭제"},
        {"번호": "④", "기대": f"H-1 확인 필요(10월부터 없음) — {p2['계정']}", "내용": f"{p2['거래처']} {p2['계정']}(월 {p2['월 금액']:,}원) 10~12월 전표 삭제"},
        {"번호": "⑤", "기대": "예외(거래처 변경) — 지적 아님", "내용": f"{p3['거래처']} {p3['계정']} 거래처를 5월부터 (주)새로운파트너로"},
        {"번호": "⑥", "기대": "H-3 누락 의심(결산정리분개 미반영)", "내용": f"2025 점검 {skip['번호']} {skip['기준']} 분개({sl})를 2026 기초에 반영 안 함" if skip else "해당 없음"},
        {"번호": "⑦", "기대": "H-3 확인 필요(외상매출금 차이 1,000,000원)", "내용": f"외상매출금 {names.get(ar[-1], ('', ar[-1][1]))[1] if ar else ''} 기초 +1,000,000원"},
        {"번호": "-", "기대": "예외(반영됨)", "내용": f"나머지 2025 결산정리분개 {', '.join(used)}는 2026 기초에 반영"}]}


if __name__ == "__main__":
    if sys.argv[1] == "prev":
        res = [make_prev(co) for co in COMPANIES]
    else:
        res = [make_next(sys.argv[2], sys.argv[3], sys.argv[4])]
    print(json.dumps(res, ensure_ascii=False, indent=1))
