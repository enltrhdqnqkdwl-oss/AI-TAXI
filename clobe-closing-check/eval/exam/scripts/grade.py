"""탐지 스킬 결과 자동 채점.

사용:
  한 세트:  python grade.py --pair <정답지.xlsx> <점검후보.json 또는 검토결과.json> [--out-dir 폴더]
  여러 세트: python grade.py --pair A1 R1 --pair A2 R2 ... --out-dir 폴더
  폴더 묶음: python grade.py --sets <예시장부 상위 폴더> --result-name 검토결과.json --out-dir 폴더
             (각 세트 폴더의 _정답지/ 정답지와, 그 세트 폴더 아래 어디든 있는 결과 파일을 짝지음)

규칙
- 지적 1건 = 경보 1건. 검토결과.json(후보에 '검토' 칸이 있음)이면 "검토": "유지"만 센다.
- 기준 번호가 같고, 위치(쉼표로 나눔) 중 하나라도 정답 위치(주·보조)와 맞으면 정답.
- 정답지 '심은 오류'의 "없음" 줄(깨끗한 장부)은 오류로 세지 않는다.
- 정답지·결과 파일은 읽기만 하고, 채점결과는 새 파일(JSON + 엑셀)로 저장한다. 같은 이름이 있으면 버전을 올린다.
"""
import argparse
import glob
import json
import os
import re
import sys
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

from openpyxl import Workbook, load_workbook               # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill    # noqa: E402

import ledger_format as F                                   # noqa: E402

CODE = re.compile(r"^[ABEK]-\d{1,2}$")   # E: 증빙 대조(심사 v2.1), K: 계정 체크리스트(심사 v2.2)
WORD = re.compile(r"[0-9A-Za-z가-힣]")


# ── 읽기 ────────────────────────────────────────────────────
def _cols(head, prefix):
    return [i for i, h in enumerate(head) if isinstance(h, str) and re.fullmatch(prefix + r"\d+", h)]


def read_answer(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    errors, traps = [], []
    ws = wb["심은 오류"]
    rows = ws.iter_rows(values_only=True)
    head = list(next(rows))
    pri, aux = _cols(head, "위치"), _cols(head, "보조위치")
    i_code, i_name = head.index("번호"), head.index("오류 유형")
    i_var = head.index("방식") if "방식" in head else None
    for r in rows:
        code = (r[i_code] or "") if r else ""
        if not CODE.match(str(code).strip()):          # "없음"(깨끗한 장부)·안내 문장 줄은 오류가 아님
            continue
        errors.append({"code": str(code).strip(), "name": r[i_name], "variant": r[i_var] if i_var is not None else "",
                       "locs": [str(r[i]).strip() for i in pri + aux if r[i] not in (None, "")]})
    if "심은 함정" in wb.sheetnames:
        ws = wb["심은 함정"]
        rows = ws.iter_rows(values_only=True)
        head = list(next(rows))
        pri, aux = _cols(head, "위치"), _cols(head, "보조위치")
        i_rel = head.index("관련 번호")
        for r in rows:
            if not r or not r[0]:
                continue
            traps.append({"code": r[0], "related": str(r[i_rel]).strip(), "name": r[head.index("내용")],
                          "judgement": "사람 판단" in str(r[head.index("구분")] if "구분" in head else ""),
                          "locs": [str(r[i]).strip() for i in pri + aux if r[i] not in (None, "")]})
    wb.close()
    return errors, traps


def read_result(path):
    res = json.load(open(path, encoding="utf-8"))
    cands = res["후보"] if isinstance(res, dict) else res
    reviewed = any("검토" in c for c in cands)
    alarms = [c for c in cands if not reviewed or str(c.get("검토", "")).strip() == "유지"]
    return alarms, reviewed, len(cands)


# ── 위치 맞추기 ─────────────────────────────────────────────
def loc_hit(token, text):
    """정답 위치(token)가 탐지 결과 위치 글(text) 안에 '따로 떨어진 낱말'로 들어 있는가.
    예: '급여'는 '퇴직급여' 안에서는 안 맞고, '전표 J0218 (2026-07-01, 보험료)'의 'J0218'은 맞는다."""
    # 띄어쓰기는 지우지 않고 한 칸으로만 맞춘다(지우면 '전표 J0213'이 '전표J0213'이 되어 낱말 경계가 사라짐)
    t = re.sub(r"\s+", " ", str(token)).strip()
    s = re.sub(r"\s+", " ", str(text or ""))
    if not t:
        return False
    start = 0
    while True:
        i = s.find(t, start)
        if i < 0:
            return False
        before = s[i - 1] if i > 0 else ""
        after = s[i + len(t)] if i + len(t) < len(s) else ""
        if not (before and WORD.match(before)) and not (after and WORD.match(after)):
            return True
        start = i + 1


def any_hit(locs, text):
    return any(loc_hit(x, text) for x in locs)


# ── 채점 ────────────────────────────────────────────────────
def grade_one(answer_path, result_path):
    errors, traps = read_answer(answer_path)
    alarms, reviewed, n_cand = read_result(result_path)
    found = {}
    fooled = {}
    rows = []
    for a in alarms:
        code = str(a.get("기준", "")).strip()
        loc = a.get("위치", "")
        verdict, target = "잘못 경보", ""
        for k, e in enumerate(errors):
            if e["code"] == code and any_hit(e["locs"], loc):
                verdict = "정답(중복)" if k in found else "정답"
                found.setdefault(k, a.get("번호", ""))
                target = f"{e['code']} {e['name']}"
                break
        else:
            for k, t in enumerate(traps):
                if t["related"] == code and any_hit(t["locs"], loc):
                    verdict, target = "잘못 경보(함정)", f"함정 {t['code']}"
                    fooled.setdefault(k, a.get("번호", ""))
                    break
        rows.append({"번호": a.get("번호", ""), "기준": code, "판정": a.get("판정", ""), "위치": loc,
                     "채점": verdict, "맞춘 대상": target})
    n_err, n_found = len(errors), len(found)
    n_alarm = len(alarms)
    n_ok = sum(r["채점"].startswith("정답") for r in rows)
    return {
        "정답지": os.path.abspath(answer_path), "탐지 결과": os.path.abspath(result_path),
        "결과 종류": "검토결과(유지만 셈)" if reviewed else "점검후보(전부 셈)",
        "후보 수": n_cand, "경보 수": n_alarm,
        "심은 오류 수": n_err, "찾은 것": n_found, "놓친 것": n_err - n_found,
        "경보 중 정답": n_ok, "정답 중복": sum(r["채점"] == "정답(중복)" for r in rows),
        "잘못 경보": n_alarm - n_ok, "함정 수": len(traps), "함정에 속은 수": len(fooled),
        "탐지율": None if n_err == 0 else round(n_found / n_err, 4),
        "경보 정확도": None if n_alarm == 0 else round(n_ok / n_alarm, 4),
        "깨끗한 장부": n_err == 0,
        "놓친 오류": [{"번호": e["code"], "이름": e["name"], "방식": e["variant"] or "", "정답 위치": ", ".join(e["locs"])}
                   for k, e in enumerate(errors) if k not in found],
        "찾은 오류": [{"번호": e["code"], "이름": e["name"], "찾은 경보": found[k]} for k, e in enumerate(errors) if k in found],
        "잘못 경보 목록": [r for r in rows if r["채점"].startswith("잘못")],
        "함정 결과": [{"함정": t["code"], "관련 번호": t["related"], "결과": "속음" if k in fooled else "통과",
                    "사람 판단 함정": t["judgement"]} for k, t in enumerate(traps)],
        "경보 판정": rows,
        "기준별": per_code(errors, found, rows),
    }


def per_code(errors, found, rows):
    out = {}
    for k, e in enumerate(errors):
        d = out.setdefault(e["code"], {"심음": 0, "찾음": 0, "놓침": 0, "잘못 경보": 0})
        d["심음"] += 1
        d["찾음" if k in found else "놓침"] += 1
    for r in rows:
        if r["채점"].startswith("잘못"):
            out.setdefault(r["기준"], {"심음": 0, "찾음": 0, "놓침": 0, "잘못 경보": 0})["잘못 경보"] += 1
    return out


def total(sets):
    keys = ["심은 오류 수", "찾은 것", "놓친 것", "경보 수", "경보 중 정답", "정답 중복", "잘못 경보", "함정 수", "함정에 속은 수"]
    t = {k: sum(s[k] for s in sets) for k in keys}
    t["세트 수"] = len(sets)
    t["깨끗한 장부 수"] = sum(s["깨끗한 장부"] for s in sets)
    t["깨끗한 장부의 잘못 경보"] = sum(s["잘못 경보"] for s in sets if s["깨끗한 장부"])
    t["탐지율"] = None if t["심은 오류 수"] == 0 else round(t["찾은 것"] / t["심은 오류 수"], 4)
    t["경보 정확도"] = None if t["경보 수"] == 0 else round(t["경보 중 정답"] / t["경보 수"], 4)
    codes = {}
    for s in sets:
        for c, d in s["기준별"].items():
            x = codes.setdefault(c, {"심음": 0, "찾음": 0, "놓침": 0, "잘못 경보": 0})
            for k in x:
                x[k] += d[k]
    t["기준별"] = dict(sorted(codes.items(), key=lambda kv: (kv[0][0] != "B", int(kv[0].split("-")[1]))))
    return t


# ── 저장 ────────────────────────────────────────────────────
def free_name(folder, ymd, ext):
    major, minor = 1, 0
    while True:
        n = F.file_name(F.TASK_GRADE, ymd, f"v{major}.{minor}", ext)
        if not os.path.exists(os.path.join(folder, n)):
            return n
        minor += 1


def pct(x):
    return "" if x is None else f"{x * 100:.1f}%"


def write_xlsx(path, sets, tot):
    wb = Workbook()
    wb.remove(wb.active)
    bold, fill = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")

    def sheet(name, head, rows, widths):
        ws = wb.create_sheet(name)
        ws.append(head)
        for c in ws[1]:
            c.font, c.fill = bold, fill
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"
        return ws

    head = ["세트", "결과 종류", "심은 오류", "찾은 것", "놓친 것", "경보 수", "경보 중 정답", "잘못 경보", "함정에 속은 수",
            "탐지율", "경보 정확도"]
    rows = [[os.path.basename(os.path.dirname(os.path.dirname(s["정답지"]))) or s["정답지"], s["결과 종류"],
             s["심은 오류 수"], s["찾은 것"], s["놓친 것"], s["경보 수"], s["경보 중 정답"], s["잘못 경보"], s["함정에 속은 수"],
             "오류 없는 장부" if s["깨끗한 장부"] else pct(s["탐지율"]), pct(s["경보 정확도"])] for s in sets]
    rows.append(["합계", f"{tot['세트 수']}세트", tot["심은 오류 수"], tot["찾은 것"], tot["놓친 것"], tot["경보 수"],
                 tot["경보 중 정답"], tot["잘못 경보"], tot["함정에 속은 수"], pct(tot["탐지율"]), pct(tot["경보 정확도"])])
    ws = sheet("요약", head, rows, [26, 18, 10, 9, 9, 9, 12, 10, 14, 14, 12])
    for c in ws[ws.max_row]:
        c.font = bold
    sheet("기준별", ["기준", "심음", "찾음", "놓침", "잘못 경보", "탐지율"],
          [[c, d["심음"], d["찾음"], d["놓침"], d["잘못 경보"], pct(d["찾음"] / d["심음"]) if d["심음"] else ""]
           for c, d in tot["기준별"].items()], [8, 8, 8, 8, 10, 10])
    sheet("놓친 오류", ["세트", "번호", "이름", "방식", "정답 위치"],
          [[os.path.basename(os.path.dirname(os.path.dirname(s["정답지"]))), m["번호"], m["이름"], m["방식"], m["정답 위치"]]
           for s in sets for m in s["놓친 오류"]], [24, 8, 26, 12, 60])
    sheet("잘못 경보", ["세트", "후보 번호", "기준", "판정", "위치", "채점", "맞춘 대상"],
          [[os.path.basename(os.path.dirname(os.path.dirname(s["정답지"]))), r["번호"], r["기준"], r["판정"], r["위치"],
            r["채점"], r["맞춘 대상"]] for s in sets for r in s["잘못 경보 목록"]], [24, 10, 8, 14, 50, 16, 24])
    sheet("함정", ["세트", "함정", "관련 번호", "결과", "사람 판단 함정"],
          [[os.path.basename(os.path.dirname(os.path.dirname(s["정답지"]))), t["함정"], t["관련 번호"], t["결과"],
            "예" if t["사람 판단 함정"] else ""] for s in sets for t in s["함정 결과"]], [24, 18, 10, 8, 14])
    sheet("경보 판정", ["세트", "후보 번호", "기준", "판정", "위치", "채점", "맞춘 대상"],
          [[os.path.basename(os.path.dirname(os.path.dirname(s["정답지"]))), r["번호"], r["기준"], r["판정"], r["위치"],
            r["채점"], r["맞춘 대상"]] for s in sets for r in s["경보 판정"]], [24, 10, 8, 14, 50, 16, 24])
    for ws in wb:
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)


def find_sets(root, result_name):
    pairs = []
    for ans in sorted(glob.glob(os.path.join(root, "**", F.ANSWER_DIR, "*정답지_*.xlsx"), recursive=True)):
        set_dir = os.path.dirname(os.path.dirname(ans))
        res = [p for p in glob.glob(os.path.join(set_dir, "**", result_name), recursive=True)
               if F.ANSWER_DIR not in p]
        if res:
            pairs.append((ans, sorted(res)[-1]))
        else:
            print(f"[건너뜀] 결과 파일({result_name}) 없음: {set_dir}")
    return pairs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pair", nargs=2, action="append", metavar=("정답지", "결과JSON"), default=[])
    ap.add_argument("--sets", help="세트 폴더들이 들어 있는 상위 폴더(여러 세트 한 번에)")
    ap.add_argument("--result-name", default="검토결과.json", help="--sets에서 찾을 결과 파일 이름")
    ap.add_argument("--out-dir", help="채점결과 저장 폴더(기본: 한 세트면 그 정답지 폴더)")
    ap.add_argument("--date", default=date.today().strftime("%Y%m%d"))
    a = ap.parse_args()
    pairs = [tuple(p) for p in a.pair]
    if a.sets:
        pairs += find_sets(a.sets, a.result_name)
    if not pairs:
        sys.exit("채점할 짝(정답지, 결과 JSON)이 없습니다. --pair 또는 --sets를 쓰세요.")
    sets = [grade_one(ans, res) for ans, res in pairs]
    tot = total(sets)
    out_dir = a.out_dir or (os.path.dirname(os.path.abspath(pairs[0][0])) if len(pairs) == 1 else None)
    if not out_dir:
        sys.exit("여러 세트를 채점할 때는 --out-dir을 지정하세요.")
    os.makedirs(out_dir, exist_ok=True)
    jn = free_name(out_dir, a.date, "json")
    xn = jn[:-5] + ".xlsx"
    with open(os.path.join(out_dir, jn), "w", encoding="utf-8") as f:
        json.dump({"합계": tot, "세트": sets}, f, ensure_ascii=False, indent=2)
    write_xlsx(os.path.join(out_dir, xn), sets, tot)

    for s in sets:
        name = os.path.basename(os.path.dirname(os.path.dirname(s["정답지"])))
        rate = "오류 없는 장부" if s["깨끗한 장부"] else pct(s["탐지율"])
        print(f"- {name}: 오류 {s['심은 오류 수']}개 중 {s['찾은 것']}개 찾음({rate}), 경보 {s['경보 수']}건 중 "
              f"정답 {s['경보 중 정답']} / 잘못 {s['잘못 경보']}(함정 {s['함정에 속은 수']})")
    print(f"\n[합계] {tot['세트 수']}세트: 탐지율 {pct(tot['탐지율'])} ({tot['찾은 것']}/{tot['심은 오류 수']}), "
          f"경보 정확도 {pct(tot['경보 정확도'])} ({tot['경보 중 정답']}/{tot['경보 수']}), "
          f"잘못 경보 {tot['잘못 경보']}건(함정에 속음 {tot['함정에 속은 수']}), "
          f"깨끗한 장부 {tot['깨끗한 장부 수']}개의 잘못 경보 {tot['깨끗한 장부의 잘못 경보']}건")
    print("[기준별] " + ", ".join(f"{c} {d['찾음']}/{d['심음']}" + (f"(잘못 {d['잘못 경보']})" if d["잘못 경보"] else "")
                                for c, d in tot["기준별"].items()))
    print(f"[저장] {os.path.join(out_dir, jn)}\n       {os.path.join(out_dir, xn)}")


if __name__ == "__main__":
    main()
