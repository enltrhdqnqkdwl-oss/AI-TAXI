"""팀원별 최고점 비교와 챔피언 교체.

사용 (clobe-closing-check 폴더에서):
  python eval/leaderboard.py              원격 best/* 브랜치의 BEST.json을 읽어 순위표를 보여 준다
  python eval/leaderboard.py --promote    (main에서) 1등 스킬 폴더와 점수 기록을 main으로 가져와 커밋한다. push는 직접.
"""
import argparse
import json
import subprocess
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

EVAL = Path(__file__).resolve().parent
PROJECT = EVAL.parent
CFG = json.loads((EVAL / "config.json").read_text(encoding="utf-8"))
RUBRIC = json.loads((EVAL / "rubric.json").read_text(encoding="utf-8"))
REPO_PREFIX = None


def git(*args, check=False):
    p = subprocess.run(["git", "-C", str(PROJECT), *args], capture_output=True, text=True, encoding="utf-8")
    if check and p.returncode != 0:
        sys.exit(f"[git 오류] git {' '.join(args)}\n{p.stderr}")
    return p.stdout.strip() if p.returncode == 0 else None


def prefix():
    # 저장소 루트에서 이 프로젝트 폴더까지의 경로 (예: clobe-closing-check/)
    return git("rev-parse", "--show-prefix") or ""


def board():
    git("fetch", "--quiet", "origin")
    ver = RUBRIC["version"]
    rows = []
    for m in CFG["members"]:
        ref = f"origin/{m['branch']}"
        raw = git("show", f"{ref}:{prefix()}scores/{m['id']}/BEST.json")
        best = (json.loads(raw).get(ver) if raw else None)
        rows.append({"member": m["id"], "branch": m["branch"], "exists": git("rev-parse", "--verify", "--quiet", ref) is not None,
                     "best": best})
    raw = git("show", f"origin/{CFG['main_branch']}:{prefix()}scores/main/BEST.json")
    champ = json.loads(raw).get(ver) if raw else None
    return ver, rows, champ


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--promote", action="store_true")
    a = ap.parse_args()
    ver, rows, champ = board()
    print(f"심사 버전 {ver} 순위표")
    print(f"- main(현재 챔피언): {champ['total'] if champ else '기록 없음'}점")
    ranked = sorted(rows, key=lambda r: -(r["best"]["total"] if r["best"] else -1))
    for i, r in enumerate(ranked, 1):
        b = r["best"]
        print(f"{i}. {r['member']} ({r['branch']}{'' if r['exists'] else ', 원격에 없음'}): "
              + (f"{b['total']}/200 (환산 {b['scale100']}), 커밋 {b['commit']}, 심사 {b['run_id']}" if b else "기록 없음"))
    if not a.promote:
        return
    top = ranked[0]
    if not top["best"]:
        sys.exit("[중단] 최고점 기록이 있는 팀원이 없습니다.")
    if champ and top["best"]["total"] <= champ["total"]:
        sys.exit(f"[중단] 1등 {top['best']['total']}점이 현재 main 챔피언 {champ['total']}점보다 높지 않습니다.")
    if git("rev-parse", "--abbrev-ref", "HEAD") != CFG["main_branch"]:
        sys.exit("[중단] main 브랜치에서 실행하세요: git switch main && git pull")
    if git("status", "--porcelain"):
        sys.exit("[중단] 커밋 안 된 변경이 있습니다. 먼저 정리하세요.")
    ref = f"origin/{top['branch']}"
    commit = top["best"]["commit"]
    git("checkout", commit, "--", CFG["skill_dir"], check=True)
    git("checkout", ref, "--", f"scores/{top['member']}", check=True)
    git("add", "-A", CFG["skill_dir"], f"scores/{top['member']}", check=True)
    msg = (f"챔피언 교체: {top['member']} {top['best']['total']}/200 (심사 {ver}, 커밋 {commit})\n\n"
           f"이전 챔피언: {champ['total'] if champ else '없음'}점")
    git("commit", "-m", msg, check=True)
    print(f"[완료] {top['member']}의 스킬(커밋 {commit})을 main에 가져와 커밋했습니다.")
    print("다음: main에서 /judge로 챔피언 점수를 확인한 뒤 git push")


if __name__ == "__main__":
    main()
