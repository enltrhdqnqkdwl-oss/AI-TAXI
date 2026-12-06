# -*- coding: utf-8 -*-
"""블라인드 결산 점검 시험 장부 생성 실행기
사용법: <venv python> generate.py
- 각 회사 모듈의 build(err=False)=사실(증빙 기준), build(err=True)=오류를 심은 장부
- 장부/정답지/증빙/검증결과를 시험결과/블라인드_20261206/ 아래에 새로 만든다 (기존 파일 덮어쓰기 거부)
"""
import os, sys, json, importlib
from collections import Counter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import *

MODS = sys.argv[1:] or ["b01", "b02", "b03", "b04", "b05"]
DRY = os.environ.get("DRY") == "1"


VAT_NOTE = {"B01-E05", "B02-E01", "B02-E03", "B03-E06", "B04-E01", "B05-E01", "B05-E02", "B05-E03", "B05-E08"}


def safe_path(p):
    if os.path.exists(p) and not DRY:
        raise SystemExit(f"이미 존재: {p} (덮어쓰기 금지)")
    return p


def sig(e):
    return (e["date"], tuple(e["lines"]))


def run(modname):
    M = importlib.import_module(modname)
    T = M.build(False)
    B = M.build(True)
    res = dict(code=M.CODE, name=M.NAME)
    # 1) 차대 일치
    for X, nm in ((T, "사실"), (B, "시험")):
        od = sum(o[2] for o in X.opening); oc = sum(o[3] for o in X.opening)
        jd = sum(l[1] for e in X.entries for l in e["lines"]); jc = sum(l[2] for e in X.entries for l in e["lines"])
        res[f"{nm}_기초차대"] = (od, oc, od == oc)
        res[f"{nm}_전표차대"] = (jd, jc, jd == jc)
        res[f"{nm}_전표별불일치"] = sum(1 for e in X.entries if sum(l[1] for l in e["lines"]) != sum(l[2] for l in e["lines"]))
    # 2) 오류 이외 전표 동일성 (자동 산출 결산분개 제외)
    ct = Counter(sig(e) for e in T.entries if not e["tag"] and not e["auto"])
    cb = Counter(sig(e) for e in B.entries if not e["tag"] and not e["auto"])
    res["오류외_전표차이"] = sum(((ct - cb) + (cb - ct)).values())
    # 3) 보통예금 최저잔액 (사실 장부)
    for X, nm in ((T, "사실"), (B, "시험")):
        bal = sum(o[2] - o[3] for o in X.opening if o[0] == "보통예금"); mn = bal
        for e in X.entries:
            bal += sum(l[1] - l[2] for l in e["lines"] if l[0] == "보통예금"); mn = min(mn, bal)
        res[f"{nm}_보통예금최저"] = mn
        cash = sum(o[2] - o[3] for o in X.opening if o[0] == "현금"); mc = cash
        for e in X.entries:
            cash += sum(l[1] - l[2] for l in e["lines"] if l[0] == "현금"); mc = min(mc, cash)
        res[f"{nm}_현금최저"] = mc
    # 4) 사실 장부 비정상 잔액 점검 (거래처별)
    abn = []
    for X, nm in ((T, "사실"), (B, "시험")):
        keys = set(o[0] for o in X.opening) | set(l[0] for e in X.entries for l in e["lines"])
        for k in keys:
            g = CHART[k][2]
            parts = set([o[1] for o in X.opening if o[0] == k] + [l[3] for e in X.entries for l in e["lines"] if l[0] == k])
            if k in ("외상매출금", "외상매입금", "미지급금", "임대보증금", "가지급금", "가수금"):
                for p in parts:
                    b = X.bal(k, p)
                    if (g == "자산" and b < 0) or (g == "부채" and b > 0):
                        abn.append((nm, k, p, b))
            else:
                b = X.bal(k)
                contra = k.startswith("감누") or k == "대손충당금"
                if (g == "자산" and not contra and b < 0) or (contra and b > 0) or (g in ("부채", "자본") and b > 0):
                    abn.append((nm, k, None, b))
        res[f"{nm}_비정상잔액"] = [a for a in abn if a[0] == nm]
    res["손익"] = dict(사실_세전=T.meta.get("pretax"), 사실_법인세=T.meta.get("tax"), 시험_세전=B.meta.get("pretax"), 시험_법인세=B.meta.get("tax"))
    res["사실_매출"] = -sum(T.bal(k) for k in ("상품매출", "제품매출", "용역매출", "임대료수입", "관리비수입", "매출"))
    res["시험_줄수"] = B.nlines(); res["시험_전표수"] = len(B.entries); res["사실_줄수"] = T.nlines()
    # 5) 정답지
    E, TR = M.answer(B, T)
    note = " (파생 증상: 해당 분기 부가세는 사실대로 신고·납부되어 장부 정리액과 납부액 차이가 미지급세금/세무서 잔액으로 남음 — 별도 오류 아님)"
    for x in E:
        if x["id"] in VAT_NOTE:
            x["설명"] += note
    res["미지급세금_세무서_차이(시험-사실)"] = B.bal("미지급세금", "세무서") - T.bal("미지급세금", "세무서")
    allrefs = set(ref_of(e) for e in B.entries)
    missing = [(x["id"], r) for x in E + TR for r in x["위치"]["전표"] if r not in allrefs]
    res["정답지_전표위치_없음"] = missing
    res["정답지_빈전표위치_오류"] = [x["id"] for x in E if not x["위치"]["전표"]]
    res["checks"] = M.checks(B, T)
    return M, T, B, E, TR, res


def save(M, T, B, E, TR, res):
    base = ROOT
    bd = os.path.join(base, "장부", M.CODE); os.makedirs(bd, exist_ok=True)
    write_book(B, safe_path(os.path.join(bd, f"{M.SHORT}_분개장_2025_v1.0.xlsx")))
    with open(safe_path(os.path.join(bd, f"{M.SHORT}_회사정보_v1.0.json")), "w", encoding="utf-8") as f:
        json.dump(M.info(B), f, ensure_ascii=False, indent=2)
    if hasattr(M, "evidence"):
        ed = os.path.join(bd, "증빙"); os.makedirs(ed, exist_ok=True)
        if [x for x in os.listdir(ed) if x != "_archive"] and not DRY:
            raise SystemExit(f"증빙 폴더 비어있지 않음: {ed}")
        M.evidence(T, ed)
    ad = os.path.join(base, "정답지"); os.makedirs(ad, exist_ok=True)
    ans = {"회사코드": M.CODE, "상호": M.NAME, "업종": M.info(B)["업종"],
           "오류": [{"id": x["id"], "범주": x["범주"], "유형": x["유형"], "설명": x["설명"], "위치": x["위치"], "금액": int(x["금액"]),
                    "발견에 필요한 자료": x["자료"], "실무 중요도": x["중요도"]} for x in E],
           "함정": [{"id": x["id"], "설명": x["설명"], "위치": x["위치"], "왜 정상인가": x["왜정상"]} for x in TR]}
    with open(safe_path(os.path.join(ad, f"{M.CODE}_정답지_v1.0.json")), "w", encoding="utf-8") as f:
        json.dump(ans, f, ensure_ascii=False, indent=2)
    return ans


if __name__ == "__main__":
    out = []
    for mn in MODS:
        M, T, B, E, TR, res = run(mn)
        print("=" * 70)
        for k, v in res.items():
            if k == "checks":
                print("checks:", [(a, b) for a, b in v])
            else:
                print(k, ":", v)
        if not DRY:
            ans = save(M, T, B, E, TR, res)
            out.append(dict(res=res, ans=ans, info=M.info(B), evidence=sorted(x for x in os.listdir(os.path.join(ROOT, "장부", M.CODE, "증빙")) if x != "_archive") if hasattr(M, "evidence") else []))
    if not DRY:
        os.makedirs(os.path.join(ROOT, "출제기"), exist_ok=True)
        with open(safe_path(os.path.join(ROOT, "출제기", "검증결과_v1.0.json")), "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, indent=1, default=str)
