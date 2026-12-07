# -*- coding: utf-8 -*-
"""블라인드4 산출물 검증: 차대 일치, 기초 차대, 매입매출장-분개장 부가세 정합, 정답 위치 실재."""
import json, os, glob
from collections import defaultdict
from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def read_book(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    res = {}
    ws = wb["분개장"]
    rows = list(ws.iter_rows(values_only=True))
    res["head"] = rows[:4]
    res["journal"] = [r for r in rows[4:] if r and r[0]]
    res["vat"] = [r for r in list(wb["매입매출장"].iter_rows(values_only=True))[1:] if r and r[0]]
    res["coa"] = [r for r in list(wb["계정과목"].iter_rows(values_only=True))[1:] if r and r[0]]
    res["partners"] = [r for r in list(wb["거래처"].iter_rows(values_only=True))[1:] if r and r[0]]
    ob = list(wb["기초잔액"].iter_rows(values_only=True))
    res["open_head"] = ob[:2]
    res["opening"] = [r for r in ob[2:] if r and r[0]]
    res["sheets"] = wb.sheetnames
    return res


def evidence_text(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    out = []
    for ws in wb.worksheets:
        for r in ws.iter_rows(values_only=True):
            out.append(" ".join(str(x) for x in r if x is not None))
    return "\n".join(out)


def check_company(code):
    d = os.path.join(ROOT, "장부", code)
    book_path = glob.glob(os.path.join(d, "*_분개장_2025_v1.0.xlsx"))[0]
    info_path = glob.glob(os.path.join(d, "*_회사정보_v1.0.json"))[0]
    bk = read_book(book_path)
    rep = {"회사코드": code, "장부": os.path.basename(book_path)}
    # 형식
    fmt = []
    if bk["sheets"] != ["분개장", "매입매출장", "계정과목", "거래처", "기초잔액"]:
        fmt.append(f"시트 구성 {bk['sheets']}")
    h = bk["head"]
    if not str(h[0][0]).startswith("회사명 : ") or str(h[1][0]) != "기간 : 2025-01-01 ~ 2025-12-31" or any(h[2] or []):
        fmt.append("1~3행 머리 형식")
    if list(h[3][:8]) != ["전표일자", "전표번호", "계정코드", "계정과목", "차변", "대변", "거래처", "적요"]:
        fmt.append("4행 머리글")
    if str(bk["open_head"][0][0]) != "기초잔액 (2025-01-01)":
        fmt.append("기초잔액 1행")
    info = json.load(open(info_path, encoding="utf-8"))
    need = ["상호", "사업자번호", "대표자", "업태", "종목", "사업장", "결산일", "결산 단계", "회계연도", "퇴직연금 유형",
            "중소기업 여부", "상시근로자 수", "비고"]
    miss = [k for k in need if k not in info]
    if miss:
        fmt.append(f"회사정보 키 누락 {miss}")
    rep["형식 문제"] = fmt
    # 차대
    vouchers = defaultdict(lambda: [0, 0, []])
    coa = {r[0]: r[1] for r in bk["coa"]}
    bad_name = 0
    for r in bk["journal"]:
        key = (r[0], r[1])
        vouchers[key][0] += r[4] or 0
        vouchers[key][1] += r[5] or 0
        vouchers[key][2].append(r)
        if coa.get(r[2]) != r[3]:
            bad_name += 1
    unbal = [f"{k[0]}|{k[1]}" for k, v in vouchers.items() if v[0] != v[1]]
    rep["전표 수"] = len(vouchers)
    rep["분개 줄 수"] = len(bk["journal"])
    rep["차대 불일치 전표"] = unbal
    rep["계정코드-과목명 불일치 줄"] = bad_name
    # 전표번호 일련성
    by_date = defaultdict(list)
    for k in vouchers:
        by_date[k[0]].append(k[1])
    seq_bad = [dte for dte, nos in by_date.items() if sorted(nos) != list(range(50001, 50001 + len(nos)))]
    rep["전표번호 일련번호 이상 일자"] = seq_bad
    # 거래처 등록
    pnames = {r[1] for r in bk["partners"]}
    unreg = sorted({r[6] for r in bk["journal"] if r[6] and r[6] not in pnames})
    rep["미등록 거래처"] = unreg
    # 기초
    od = sum(r[3] or 0 for r in bk["opening"])
    oc = sum(r[4] or 0 for r in bk["opening"])
    rep["기초 차변합"], rep["기초 대변합"], rep["기초 차대 일치"] = od, oc, od == oc
    # 부가세 정합
    idx = json.load(open(os.path.join(ROOT, "출제기", "위치색인", f"{code}_위치색인_v1.0.json"), encoding="utf-8"))
    excl = set(idx.get("vat_exclude", []))
    mism, excl_hit = [], []
    vat_keys = set()
    for r in bk["vat"]:
        dte, no, side, pt, sup, vat, tot, memo, kind = r[:9]
        key = (dte, no)
        vat_keys.add(key)
        if sup + vat != tot:
            mism.append(f"{dte}|{no} 공급가+세액≠합계")
        lines = vouchers.get(key)
        if not lines:
            mism.append(f"{dte}|{no} 분개장에 전표 없음")
            continue
        if side == "매출":
            lv = sum((l[5] or 0) - (l[4] or 0) for l in lines[2] if l[2] == 255)
        else:
            lv = sum((l[4] or 0) - (l[5] or 0) for l in lines[2] if l[2] == 135)
        exp = 0 if kind == "불공" else vat
        if lv != exp:
            if f"{dte}|{no}" in excl:
                excl_hit.append(f"{dte}|{no}")
            else:
                mism.append(f"{dte}|{no} 매입매출장 {exp} vs 분개장 {lv}")
    orphan = []
    for k, v in vouchers.items():
        if k in vat_keys:
            continue
        if any(l[2] in (135, 255) for l in v[2]) and not any("부가세" in str(l[7]) for l in v[2]):
            orphan.append(f"{k[0]}|{k[1]}")
    rep["매입매출장 행 수"] = len(bk["vat"])
    rep["부가세 불일치(심은 오류 제외)"] = mism
    rep["부가세 불일치(심은 오류, 예상됨)"] = excl_hit
    rep["심은 부가세 오류 중 미발현"] = sorted(excl - set(excl_hit))
    rep["매입매출장 없는 부가세 분개"] = orphan
    # 정답 위치
    ans = json.load(open(os.path.join(ROOT, "정답지", f"{code}_정답지_v1.0.json"), encoding="utf-8"))
    keys_e = ["id", "범주", "유형", "위치", "설명", "금액", "바른 처리", "발견에 필요한 자료", "실무 중요도"]
    keys_t = ["id", "위치", "겉모습", "정상인 이유"]
    js = []
    if set(ans) != {"회사코드", "상호", "업종", "오류", "함정"}:
        js.append("최상위 키")
    for e in ans["오류"]:
        if list(e) != keys_e or not isinstance(e["금액"], int):
            js.append(f"{e['id']} 키/금액형식")
    for t in ans["함정"]:
        if list(t) != keys_t:
            js.append(f"{t['id']} 키")
    rep["정답지 형식 문제"] = js
    rep["오류 수"], rep["함정 수"] = len(ans["오류"]), len(ans["함정"])
    ev_dir = os.path.join(d, "증빙")
    ev_cache = {}
    loc_fail = []
    acc_used = {r[2] for r in bk["journal"]} | {r[0] for r in bk["opening"]}
    for group in ("오류", "함정"):
        for item in idx[group]:
            for c in item["checks"]:
                if c["type"] == "voucher":
                    v = vouchers.get((c["date"], c["no"]))
                    if not v or not any(l[2] == c["code"] for l in v[2]):
                        loc_fail.append(f"{item['id']} 전표 {c['date']}|{c['no']} 계정 {c['code']}")
                elif c["type"] == "account":
                    if c["code"] not in coa or c["code"] not in acc_used:
                        loc_fail.append(f"{item['id']} 계정 {c['code']}")
                elif c["type"] == "evidence":
                    p = os.path.join(ev_dir, c["file"])
                    if not os.path.exists(p):
                        loc_fail.append(f"{item['id']} 증빙 없음 {c['file']}")
                        continue
                    if p not in ev_cache:
                        ev_cache[p] = evidence_text(p)
                    if c["text"] not in ev_cache[p]:
                        loc_fail.append(f"{item['id']} 증빙 문구 없음 {c['file']}:{c['text']}")
    # 정답지 위치 문자열 속 전표번호도 확인
    import re
    for e in ans["오류"] + ans["함정"]:
        for dte, no in re.findall(r"(2025-\d\d-\d\d) 전표번호 (\d+)", e["위치"]):
            if (dte, int(no)) not in vouchers:
                loc_fail.append(f"{e['id']} 위치 문자열 전표 {dte}|{no} 없음")
    rep["정답 위치 확인 실패"] = loc_fail
    rep["증빙 파일"] = sorted(os.listdir(ev_dir)) if os.path.isdir(ev_dir) else []
    rep["통과"] = not (fmt or unbal or bad_name or seq_bad or unreg or od != oc or mism or js or loc_fail or orphan
                     or (excl - set(excl_hit)))
    return rep


def main():
    out = {"검증일": "2026-12-07", "회사": []}
    for code in ["E01", "E02", "E03", "E04", "E05"]:
        out["회사"].append(check_company(code))
    out["전체 통과"] = all(c["통과"] for c in out["회사"])
    with open(os.path.join(ROOT, "출제기", "검증결과_v1.0.json"), "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    for c in out["회사"]:
        print(c["회사코드"], "통과" if c["통과"] else "실패", "전표", c["전표 수"], "줄", c["분개 줄 수"], "오류", c["오류 수"],
              "함정", c["함정 수"], "증빙", len(c["증빙 파일"]))
        for k in ("형식 문제", "차대 불일치 전표", "전표번호 일련번호 이상 일자", "미등록 거래처", "부가세 불일치(심은 오류 제외)",
                  "매입매출장 없는 부가세 분개", "정답지 형식 문제", "정답 위치 확인 실패", "심은 부가세 오류 중 미발현"):
            if c[k]:
                print("  ", k, c[k][:8])
        if c["계정코드-과목명 불일치 줄"]:
            print("   계정명 불일치", c["계정코드-과목명 불일치 줄"])
    print("전체 통과:", out["전체 통과"])


if __name__ == "__main__":
    main()
