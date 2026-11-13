"""PreToolUse 훅: 판단 기준 보호 + 정답지 열람 확인.

1. 판단 기준 보호: closing-gap-check의 references/criteria.md, config.json,
   판단기준/ 폴더의 파일을 고치려 하면 사용자에게 확인을 받는다(ask).
   시험 점수에 맞춰 기준을 슬쩍 바꾸는 일을 막기 위한 것이다.
2. 정답지 열람 확인: 파일명·경로·명령에 '정답지'가 들어간 파일을 읽으려 하면
   사용자에게 확인을 받는다(ask). 채점 단계에서만 허용하면 된다.

훅이 판단하지 못하는 입력이면 아무것도 출력하지 않고 통과시킨다.
"""
import json
import re
import sys

WRITE_TOOLS = {"Write", "Edit", "MultiEdit", "NotebookEdit"}
READ_TOOLS = {"Read", "Grep", "Glob"}
SHELL_TOOLS = {"Bash", "PowerShell", "mcp__terminal__run_in_terminal"}

PROTECTED = [
    r"closing-gap-check[\\/]+references[\\/]+criteria\.md",
    r"closing-gap-check[\\/]+config\.json",
    r"(^|[\\/])판단기준[\\/]",
]
SHELL_WRITE = re.compile(
    r"(>|Set-Content|Add-Content|Out-File|Clear-Content|Remove-Item|Move-Item|Rename-Item|Copy-Item|"
    r"\brm\b|\bmv\b|\bcp\b|\bdel\b|sed\s+-i|\btee\b|open\([^)]*['\"][wa]|write_text|\.save\()",
    re.IGNORECASE,
)
ANSWER = "정답지"


def ask(reason):
    print(json.dumps({"hookSpecificOutput": {
        "hookEventName": "PreToolUse",
        "permissionDecision": "ask",
        "permissionDecisionReason": reason,
    }}, ensure_ascii=True))
    sys.exit(0)


def protected(text):
    return any(re.search(p, text) for p in PROTECTED)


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
        if protected(cmd) and SHELL_WRITE.search(cmd):
            ask("[판단 기준 보호] 명령이 판단 기준 파일을 바꿀 수 있습니다. 사용자가 직접 요청한 수정일 때만 허용하세요.")
        if ANSWER in cmd:
            ask("[정답지 열람 확인] 명령이 정답지 파일을 다룹니다. 채점 단계나 예시 장부 생성 단계가 아니면 거부하세요.")


if __name__ == "__main__":
    main()
