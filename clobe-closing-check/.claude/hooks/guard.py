"""PreToolUse 훅: 판단 기준 보호 + 정답지 열람 확인 + 심사 시스템 보호.

1. 판단 기준 보호: closing-gap-check의 references/criteria.md, config.json,
   판단기준/ 폴더의 파일을 고치려 하면 사용자에게 확인을 받는다(ask).
2. 정답지 열람 확인: 파일명·경로·명령에 '정답지'가 들어간 파일을 읽으려 하면
   사용자에게 확인을 받는다(ask). 채점 단계에서만 허용하면 된다.
3. 심사 시스템 보호: eval/(단, eval/_runs/ 제외), 심사위원 에이전트(judge-*.md), /judge 명령, 이 훅 파일은
   - main이 아닌 브랜치에서는 고칠 수 없다(deny). 심사 기준은 둘이 함께 main에서만 바꾼다.
   - main에서는 사용자 확인을 받는다(ask).
   개발 브랜치는 `git merge origin/main`으로만 심사 시스템을 최신으로 맞춘다(git 명령은 막지 않음).

훅이 판단하지 못하는 입력이면 아무것도 출력하지 않고 통과시킨다. 윈도우·맥 공통(경로 구분자 / \\ 모두 처리).
"""
import json
import os
import re
import subprocess
import sys

WRITE_TOOLS = {"Write", "Edit", "MultiEdit", "NotebookEdit"}
READ_TOOLS = {"Read", "Grep", "Glob"}
SHELL_TOOLS = {"Bash", "PowerShell", "mcp__terminal__run_in_terminal"}

PROTECTED = [
    r"closing-gap-check[\\/]+references[\\/]+criteria\.md",
    r"closing-gap-check[\\/]+config\.json",
    r"(^|[\\/])판단기준[\\/]",
]
JUDGE = [
    r"(^|[\\/\s\"'])eval[\\/]+(?!_runs[\\/])",
    r"\.claude[\\/]+agents[\\/]+judge-[\w-]+\.md",
    r"\.claude[\\/]+commands[\\/]+judge\.md",
    r"\.claude[\\/]+hooks[\\/]+guard\.py",
]
SHELL_WRITE = re.compile(
    r"(>|Set-Content|Add-Content|Out-File|Clear-Content|Remove-Item|Move-Item|Rename-Item|Copy-Item|"
    r"\brm\b|\bmv\b|\bcp\b|\bdel\b|sed\s+-i|\btee\b|open\([^)]*['\"][wa]|write_text|\.save\()",
    re.IGNORECASE,
)
# 셸 명령이 심사 파일에 '쓰는' 경우만 잡는다(예: > eval/x, rm eval/x, sed -i ... eval/x). 2>&1 같은 출력 돌리기는 통과.
SHELL_JUDGE_WRITE = re.compile(
    r"(>{1,2}\s*[\"']?[^\s|;&]*(eval[\\/]+(?!_runs)|judge-[\w-]+\.md|judge\.md|guard\.py))|"
    r"((\brm\b|\bmv\b|\bcp\b|\bdel\b|sed\s+-i|\btee\b|Set-Content|Add-Content|Out-File|Remove-Item|Move-Item|"
    r"Rename-Item|Copy-Item)[^|;&]*(eval[\\/]+(?!_runs)|judge-[\w-]+\.md|commands[\\/]+judge\.md|hooks[\\/]+guard\.py))",
    re.IGNORECASE,
)
ANSWER = "정답지"


def decide(kind, reason):
    print(json.dumps({"hookSpecificOutput": {
        "hookEventName": "PreToolUse",
        "permissionDecision": kind,
        "permissionDecisionReason": reason,
    }}, ensure_ascii=True))
    sys.exit(0)


def ask(reason):
    decide("ask", reason)


def protected(text):
    return any(re.search(p, text) for p in PROTECTED)


def judge_file(text):
    return any(re.search(p, text) for p in JUDGE)


def branch():
    root = os.environ.get("CLAUDE_PROJECT_DIR") or os.getcwd()
    try:
        p = subprocess.run(["git", "-C", root, "rev-parse", "--abbrev-ref", "HEAD"], capture_output=True,
                           text=True, encoding="utf-8", timeout=5)
        return p.stdout.strip() if p.returncode == 0 else ""
    except (OSError, subprocess.SubprocessError):
        return ""


def guard_judge():
    b = branch()
    if b and b != "main":
        decide("deny", f"[심사 시스템 보호] 지금 브랜치는 '{b}'입니다. 심사 시스템(eval/, judge 에이전트, /judge, 훅)은 "
                       "main에서 둘이 합의해 고칩니다. 개발 브랜치에서는 `git merge origin/main`으로 최신만 받으세요.")
    ask("[심사 시스템 보호] 심사 기준·심사위원을 바꾸는 수정입니다. 팀원과 합의했고 심사 버전(eval/rubric.json version)을 "
        "올리는 작업일 때만 허용하세요.")


def main():
    raw = sys.stdin.buffer.read().decode("utf-8", errors="replace")
    try:
        data = json.loads(raw)
    except ValueError:
        return
    tool = data.get("tool_name", "")
    ti = data.get("tool_input") or {}

    if tool in WRITE_TOOLS:
        path = str(ti.get("file_path") or ti.get("notebook_path") or "")
        if judge_file(path):
            guard_judge()
        if protected(path):
            ask(f"[판단 기준 보호] '{path}'는 팀이 근거를 확인해 정한 판단 기준 파일입니다. "
                "사용자가 직접 요청한 수정일 때만 허용하세요.")
        return

    if tool in READ_TOOLS:
        target = " ".join(str(ti.get(k) or "") for k in ("file_path", "path", "pattern", "glob"))
        if ANSWER in target:
            ask("[정답지 열람 확인] 정답지는 채점 단계에서만 봅니다. 탐지 스킬 실행 중이면 거부하세요.")
        return

    if tool in SHELL_TOOLS:
        cmd = str(ti.get("command") or "")
        if SHELL_JUDGE_WRITE.search(cmd):
            guard_judge()
        if protected(cmd) and SHELL_WRITE.search(cmd):
            ask("[판단 기준 보호] 명령이 판단 기준 파일을 바꿀 수 있습니다. 사용자가 직접 요청한 수정일 때만 허용하세요.")
        if ANSWER in cmd:
            ask("[정답지 열람 확인] 명령이 정답지 파일을 다룹니다. 채점 단계나 예시 장부 생성 단계가 아니면 거부하세요.")


if __name__ == "__main__":
    main()
