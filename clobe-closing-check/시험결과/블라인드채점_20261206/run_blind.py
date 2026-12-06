"""블라인드 시험 실행기: 독립 출제자가 만든 장부에 스킬 1단계(규칙 점검)를 돌린다.

정답지는 열지 않는다(채점은 grade_blind.py가 따로 한다).

사용:
  python run_blind.py <블라인드 출제 폴더> <결과 폴더>
  예) python run_blind.py ../블라인드_20261206 ./결과
"""
import json
import subprocess
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE.parents[1] / ".claude" / "skills" / "closing-gap-check" / "scripts"


def main():
    exam = Path(sys.argv[1]).resolve()
    out = Path(sys.argv[2]).resolve()
    out.mkdir(parents=True, exist_ok=True)
    rows = []
    for comp in sorted((exam / "장부").iterdir()):
        if not comp.is_dir():
            continue
        ledgers = [p for p in comp.glob("*.xlsx") if "분개장" in p.name]
        infos = list(comp.glob("*회사정보*.json"))
        if not ledgers:
            print(f"[건너뜀] {comp.name}: 분개장 없음")
            continue
        ev = comp / "증빙"
        others = [p for p in ev.iterdir() if p.is_file()] if ev.is_dir() else []
        res_dir = out / comp.name
        res_dir.mkdir(exist_ok=True)
        cmd = [sys.executable, str(SKILL / "check_ledger.py"), str(ledgers[0]), str(res_dir / "점검후보.json")]
        if infos:
            cmd += ["--company-info", str(infos[0])]
        if others:
            cmd += ["--evidence-dir", str(ev)]
        t0 = time.time()
        p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
        sec = round(time.time() - t0, 1)
        (res_dir / "실행로그.txt").write_text(" ".join(cmd) + "\n\n" + p.stdout + "\n" + p.stderr, encoding="utf-8")
        n = None
        if p.returncode == 0 and (res_dir / "점검후보.json").exists():
            d = json.loads((res_dir / "점검후보.json").read_text(encoding="utf-8"))
            n = len(d.get("후보", []))
        rows.append({"회사": comp.name, "증빙": bool(others), "종료코드": p.returncode, "초": sec, "후보 수": n})
        print(f"{comp.name}: 종료 {p.returncode}, {sec}초, 후보 {n}")
    (out / "실행요약.json").write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
