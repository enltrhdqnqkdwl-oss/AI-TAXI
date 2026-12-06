# -*- coding: utf-8 -*-
"""산출물 파일만 읽어서 하는 독립 검증 (생성기 내부 객체를 쓰지 않음)"""
import os, json, glob
from collections import defaultdict
import openpyxl

ROOT = os.environ.get("BLIND_OUT") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
out = {}
for cdir in sorted(glob.glob(os.path.join(ROOT, "장부", "B0*"))):
    code = os.path.basename(cdir)
    xl = glob.glob(os.path.join(cdir, "*_분개장_2025_v1.0.xlsx"))[0]
    wb = openpyxl.load_workbook(xl, read_only=True)
    ws = wb["분개장"]
    rows = list(ws.iter_rows(min_row=5, values_only=True))
    hdr = list(ws.iter_rows(min_row=4, max_row=4, values_only=True))[0]
    vd = defaultdict(lambda: [0, 0])
    dr = cr = 0
    acct = defaultdict(int)
    for r in rows:
        d, no, c, n, a, b, p, m = r
        a = a or 0; b = b or 0
        dr += a; cr += b
        vd[f"{d:%m%d}-{no}"][0] += a; vd[f"{d:%m%d}-{no}"][1] += b
        acct[(c, n)] += a - b
    ob = list(wb["기초잔액"].iter_rows(min_row=3, values_only=True))
    od = sum(r[3] or 0 for r in ob); oc = sum(r[4] or 0 for r in ob)
    for r in ob:
        acct[(r[0], r[1])] += (r[3] or 0) - (r[4] or 0)
    tb = sum(acct.values())
    ans = json.load(open(os.path.join(ROOT, "정답지", f"{code}_정답지_v1.0.json"), encoding="utf-8"))
    refs = [r for x in ans["오류"] + ans["함정"] for r in x["위치"]["전표"]]
    miss = [r for r in refs if r not in vd]
    accts = set(n for (c, n) in acct)
    acct_miss = []
    for x in ans["오류"] + ans["함정"]:
        for a in x["위치"]["계정"]:
            base = a.split("(")[0]
            if base not in accts:
                acct_miss.append((x["id"], a))
    res = dict(머리글=hdr, 줄수=len(rows), 전표수=len(vd), 차변합계=dr, 대변합계=cr, 차대일치=dr == cr,
               전표별불일치=[k for k, v in vd.items() if v[0] != v[1]], 기초차변=od, 기초대변=oc, 기초일치=od == oc,
               시산표합계0=tb == 0, 오류수=len(ans["오류"]), 함정수=len(ans["함정"]), 정답지전표참조=len(refs), 없는전표참조=miss,
               장부에없는계정명=acct_miss, 시트=wb.sheetnames)
    ev = os.path.join(cdir, "증빙")
    if os.path.isdir(ev):
        bank = [f for f in os.listdir(ev) if "거래내역" in f and f.endswith(".xlsx")][0]
        bw = openpyxl.load_workbook(os.path.join(ev, bank), read_only=True)["거래내역"]
        br = [r for r in bw.iter_rows(values_only=True)]
        last = [r for r in br if r and isinstance(r[-1], (int, float))][-1][-1]
        led = acct[("103", "보통예금")]
        res["증빙파일"] = sorted(x for x in os.listdir(ev) if x != "_archive")
        res["통장기말잔액"] = last; res["장부보통예금"] = led; res["차이(통장-장부)"] = last - led
    out[code] = res
    print(code, json.dumps(res, ensure_ascii=False, default=str))
os.makedirs(os.path.join(ROOT, "출제기"), exist_ok=True)
json.dump(out, open(os.path.join(ROOT, "출제기", "파일검증결과_v1.0.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
