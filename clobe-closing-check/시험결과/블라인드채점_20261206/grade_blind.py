"""블라인드 채점 집계기: 정답지 + 스킬 결과 + 판정표(채점 에이전트 작성)로 지표를 낸다.

판정표 형식 (<결과 폴더>/<회사>/판정표.json):
{"오류판정": [{"id": "B01-E01", "결과": "찾음|부분|놓침", "매칭 후보": ["F-03"], "이유": "..."}],
 "후보판정": [{"번호": "F-03", "결과": "정답 일치|실제 문제|함정에 속음|오탐", "매칭": "B01-E01", "이유": "..."}]}

사용:
  python grade_blind.py <블라인드 출제 폴더> <결과 폴더> <요약.md>
"""
import json
import sys
from collections import Counter, defaultdict
from pathlib import Path


def pct(a, b):
    return f"{a / b * 100:.1f}%" if b else "-"


def main():
    exam, res, out_md = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
    if out_md.exists():
        sys.exit(f"[저장 거부] {out_md} 이미 있음")
    errs, cands = [], []
    per_company = []
    for key in sorted((exam / "정답지").glob("*_정답지_v*.json")):
        ans = json.loads(key.read_text(encoding="utf-8"))
        code = ans["회사코드"]
        comp_dirs = [d for d in res.iterdir() if d.is_dir() and d.name.startswith(code)]
        if not comp_dirs:
            print(f"[경고] {code} 결과 없음")
            continue
        verdict = json.loads((comp_dirs[0] / "판정표.json").read_text(encoding="utf-8"))
        cand = json.loads((comp_dirs[0] / "점검후보.json").read_text(encoding="utf-8"))["후보"]
        vmap = {v["id"]: v for v in verdict["오류판정"]}
        cmap = {v["번호"]: v for v in verdict["후보판정"]}
        missing = [e["id"] for e in ans["오류"] if e["id"] not in vmap] + \
                  [c["번호"] for c in cand if c["번호"] not in cmap]
        if missing:
            sys.exit(f"[판정 누락] {code}: {missing}")
        for e in ans["오류"]:
            errs.append({**e, "회사": code, "결과": vmap[e["id"]]["결과"]})
        for c in cand:
            cands.append({**c, "회사": code, "판정결과": cmap[c["번호"]]["결과"]})
        found = sum(vmap[e["id"]]["결과"] == "찾음" for e in ans["오류"])
        cc = Counter(cmap[c["번호"]]["결과"] for c in cand)
        per_company.append((code, ans.get("업종", ""), len(ans["오류"]), found, len(cand),
                            cc["함정에 속음"] + cc["오탐"], len(ans.get("함정", [])), cc["함정에 속음"]))

    n = len(errs)
    hit = sum(e["결과"] == "찾음" for e in errs)
    part = sum(e["결과"] == "부분" for e in errs)
    cc = Counter(c["판정결과"] for c in cands)
    wrong = cc["함정에 속음"] + cc["오탐"]
    L = ["# 블라인드 시험 채점 요약 (스킬 1단계 규칙 점검만)", "",
         "| 지표 | 값 |", "|---|---|",
         f"| 심은 오류 | {n}건 |",
         f"| **찾은 비율(재현율)** | **{pct(hit, n)}** ({hit}/{n}) |",
         f"| 부분(위치는 맞고 진단이 다름) 포함 시 | {pct(hit + part, n)} |",
         f"| 지적 후보 수 | {len(cands)}건 (회사당 평균 {len(cands) / max(len(per_company), 1):.1f}) |",
         f"| **헛짚은 비율(오탐율)** | **{pct(wrong, len(cands))}** ({wrong}/{len(cands)}) |",
         f"| 정답지 밖이지만 실제 문제 | {cc['실제 문제']}건 |",
         f"| 함정에 속음 | {cc['함정에 속음']}건 |", ""]
    L += ["## 회사별", "", "| 회사 | 업종 | 오류 | 찾음 | 재현율 | 후보 | 헛짚음 | 함정 | 함정에 속음 |", "|---|---|---|---|---|---|---|---|---|"]
    for code, ind, ne, nf, nc, nw, nt, ntr in per_company:
        L.append(f"| {code} | {ind} | {ne} | {nf} | {pct(nf, ne)} | {nc} | {nw} | {nt} | {ntr} |")
    for key in ["범주", "발견에 필요한 자료", "실무 중요도"]:
        g = defaultdict(lambda: [0, 0])
        for e in errs:
            g[e.get(key, "?")][0] += 1
            g[e.get(key, "?")][1] += e["결과"] == "찾음"
        L += ["", f"## {key}별 재현율", "", f"| {key} | 오류 | 찾음 | 재현율 |", "|---|---|---|---|"]
        for k, (a, b) in sorted(g.items(), key=lambda x: -x[1][0]):
            L.append(f"| {k} | {a} | {b} | {pct(b, a)} |")
    L += ["", "## 놓친 오류", "", "| id | 범주 | 유형 | 자료 | 중요도 | 결과 |", "|---|---|---|---|---|---|"]
    for e in errs:
        if e["결과"] != "찾음":
            L.append(f"| {e['id']} | {e.get('범주')} | {e.get('유형')} | {e.get('발견에 필요한 자료')} | {e.get('실무 중요도')} | {e['결과']} |")
    L += ["", "## 헛짚은 지적", "", "| 회사 | 번호 | 기준 | 판정 | 결과 |", "|---|---|---|---|---|"]
    for c in cands:
        if c["판정결과"] in ("함정에 속음", "오탐"):
            L.append(f"| {c['회사']} | {c['번호']} | {c.get('기준')} {c.get('오류 유형')} | {c.get('판정')} | {c['판정결과']} |")
    out_md.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L[:12]))


if __name__ == "__main__":
    main()
