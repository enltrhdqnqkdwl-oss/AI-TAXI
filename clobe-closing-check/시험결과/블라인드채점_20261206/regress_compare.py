"""회귀 확인: 이전 스킬 scripts 폴더와 현재 scripts 폴더를 같은 장부에 돌려 후보를 비교한다.

사용: python regress_compare.py <이전 scripts 폴더> <현재 scripts 폴더> <출력.md> <장부 루트>...
"""
import json
import subprocess
import sys
import tempfile
from pathlib import Path

SKIP = ("정답지", "채점표", "급여대장", "_archive", "회사정보", "수정후장부", "결산점검")


def run(scripts, ledger, out):
    d = ledger.parent
    cmd = [sys.executable, str(Path(scripts) / "check_ledger.py"), str(ledger), str(out)]
    info = [p for p in d.glob("*회사정보*.json")]
    if info:
        cmd += ["--company-info", str(info[0])]
    ev = d / "증빙" if (d / "증빙").is_dir() else (d if any("급여대장" in p.name for p in d.iterdir()) else None)
    if ev:
        cmd += ["--evidence-dir", str(ev)]
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
    if p.returncode != 0:
        return None, p.stderr[-400:]
    j = json.loads(out.read_text(encoding="utf-8"))
    return j, ""


def key(c):
    return (c.get("기준"), c.get("판정"), str(c.get("위치")), c.get("금액"))


def main():
    old, new, out_md = sys.argv[1], sys.argv[2], Path(sys.argv[3])
    ledgers = []
    for root in sys.argv[4:]:
        ledgers += [p for p in Path(root).rglob("*.xlsx") if not any(s in str(p) for s in SKIP)]
    L = ["# 회귀 비교", "", f"- 이전: `{old}`", f"- 현재: `{new}`", f"- 장부 {len(ledgers)}개", "",
         "| 장부 | 이전 후보 | 현재 후보 | 사라짐 | 새로 생김 |", "|---|---|---|---|---|"]
    details, same = [], 0
    with tempfile.TemporaryDirectory() as t:
        for i, lg in enumerate(sorted(ledgers)):
            a, ea = run(old, lg, Path(t) / f"a{i}.json")
            b, eb = run(new, lg, Path(t) / f"b{i}.json")
            name = str(lg).split("clobe-closing-check/")[-1]
            if a is None or b is None:
                L.append(f"| {name} | {'오류' if a is None else len(a['후보'])} | {'오류' if b is None else len(b['후보'])} | - | - |")
                details.append(f"### {name}\n- 이전 오류: {ea}\n- 현재 오류: {eb}")
                continue
            ka, kb = {key(c): c for c in a["후보"]}, {key(c): c for c in b["후보"]}
            gone, came = [k for k in ka if k not in kb], [k for k in kb if k not in ka]
            if not gone and not came:
                same += 1
                continue
            L.append(f"| {name} | {len(ka)} | {len(kb)} | {len(gone)} | {len(came)} |")
            details.append(f"### {name}\n" + "\n".join(f"- 사라짐 {k[0]} {k[1]} {k[2]} {k[3]} — {ka[k]['근거 데이터'][:120]}" for k in gone)
                           + ("\n" if gone else "") + "\n".join(f"- 새로 생김 {k[0]} {k[1]} {k[2]} {k[3]} — {kb[k]['근거 데이터'][:120]}" for k in came))
    L += ["", f"**변화 없음: {same}/{len(ledgers)}개**", "", "## 바뀐 장부 상세", ""] + details
    out_md.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L[:8] + [f"변화 없음 {same}/{len(ledgers)}"]))


if __name__ == "__main__":
    main()
