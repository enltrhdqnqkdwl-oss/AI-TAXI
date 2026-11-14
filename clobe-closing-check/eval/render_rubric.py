"""rubric.json(원본) → RUBRIC.md(사람이 읽는 표). 심사 기준을 바꾼 뒤 main에서 실행한다.

사용: python eval/render_rubric.py
"""
import json
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

EVAL = Path(__file__).resolve().parent
R = json.loads((EVAL / "rubric.json").read_text(encoding="utf-8"))


def scoring(c):
    if "checks" in c:
        return "<br>".join(f"{k['id']} ({k['points']}점) {k['text']}" for k in c["checks"])
    if "tiers_max" in c:
        return " · ".join(f"≤{m if m < 999999 else '그 이상'}→{p}" for m, p in c["tiers_max"])
    return " · ".join(f"≥{t}→{p}" for t, p in c["tiers"] if p > 0) + " · 그 아래 0"


def main():
    method = {"auto": "기계 측정", "rate": "원문 대조 비율", "check": "체크 항목"}
    L = [f"# 심사 기준 v{R['version']} — 총 {R['total']}점", "",
         "> 이 파일은 `eval/rubric.json`에서 자동으로 만든다. 고칠 때는 rubric.json을 고치고 `python eval/render_rubric.py`를 실행한다.",
         "", R["scale_note"], "", "## 심사위원", "", "| 심사위원 | 에이전트 | 배점 | 무엇을 보나 |", "|---|---|---|---|"]
    for j, v in R["judges"].items():
        L.append(f"| {j}. {v['name']} | `{v['agent']}` | {v['points']} | {v['focus']} |")
    L += ["", "## 채점 규칙", ""] + [f"{i}. {r}" for i, r in enumerate(R["rules"], 1)]
    for j, v in R["judges"].items():
        L += ["", f"## {j}. {v['name']} ({v['points']}점)", "",
              "| 번호 | 항목 | 배점 | 방식 | 채점 | 왜 중요한가 |", "|---|---|---|---|---|---|"]
        for c in [c for c in R["criteria"] if c["judge"] == j]:
            how = scoring(c)
            if c.get("measure"):
                how = f"{c['measure']}<br>{how}"
            L.append(f"| {c['id']} | {c['name']} | {c['points']} | {method[c['method']]} | {how} | {c['why']} |")
    (EVAL / "RUBRIC.md").write_text("\n".join(L) + "\n", encoding="utf-8")
    print("저장:", EVAL / "RUBRIC.md")


if __name__ == "__main__":
    main()
