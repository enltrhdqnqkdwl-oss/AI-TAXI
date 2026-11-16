---
description: 공통 심사 실행 — 새 숨김 시험지로 스킬을 채점하고 심사위원 4명(200점)의 점수표를 만든다
argument-hint: "[--seed 숫자] (같은 시험지로 다시 심사할 때만)"
---

# /judge — 공통 심사 (심사 버전은 eval/rubric.json의 version)

너는 **심사 진행자**다. 아래 순서를 그대로 따른다. 순서를 바꾸거나 건너뛰지 않는다. 스킬 파일(`.claude/skills/closing-gap-check/`)과 심사 시스템 파일(`eval/`, `.claude/agents/judge-*.md`)은 **고치지 않는다**. 정답지(`_정답지`)는 열지 않는다.

## 0. 준비 확인
1. `git status`와 `git branch --show-current`로 브랜치를 확인한다. 개발 브랜치(`best/...`)라면 `git fetch origin` 후 `git merge origin/main`이 끝났는지 확인하고, 안 됐으면 사용자에게 먼저 병합하자고 말하고 멈춘다.
2. 스킬 폴더에 커밋 안 된 변경이 있으면 "커밋하지 않으면 최고점으로 인정되지 않는다"고 알리고, 계속할지 묻는다.
3. 파이썬 확인: 아래 순서로 `-c "import pandas, openpyxl"`가 되는 첫 번째 명령을 `PY`로 정한다.
   - 저장소 루트의 가상환경: 맥 `../.venv/bin/python`, 윈도우 `../.venv/Scripts/python.exe`
   - 윈도우 `python` 또는 `py`, 맥 `python3` 또는 `python`
   하나도 안 되면 저장소 루트에서 가상환경을 만드는 명령을 안내하고 멈춘다(`CONTRIBUTING.md`의 '처음 한 번' 참고). 아래 명령의 `python`은 `PY`로 바꿔 쓴다.

## 1. 사실 수집 (기계 채점)
```bash
python eval/run_eval.py $ARGUMENTS
```
출력의 `심사 폴더:` 경로를 `<RUN>`으로 기억한다. 몇 분 걸린다.

## 2. 처음부터 끝까지 시연 (E2E)
`<RUN>/e2e/`에 있는 샘플 장부 1개를, **실제 사용자가 요청한 것처럼** `.claude/skills/closing-gap-check/SKILL.md`의 절차대로 처리한다.
- 모든 결과 파일(점검후보.json, 검토결과.json, 보고서 .xlsx)은 `<RUN>/e2e/` 안에 만든다.
- SKILL.md가 사용자에게 물으라고 하는 지점에서는 묻지 말고 이렇게 정한다: 형식 연결표 초안은 그대로 승인, 장부에 없는 회사 정보는 "모름"으로 두기. 그 결정을 기록한다.
- (심사 v2.0) 샘플은 클로브가 준 장부와 같은 위하고 형식·결산 전 장부다. `<RUN>/e2e/`에 회사정보 JSON이 있으면 사용자가 그 파일을 함께 준 것으로 보고 회사 정보로 쓴다.
- 보고서 스크립트가 "[검증 실패]"를 내면 SKILL.md대로 고쳐서 다시 실행하고, 실행 횟수를 센다.
- 이 단계에서는 `facts.json`의 detection 값과 정답지를 보지 않는다(검토가 정답에 끌려가지 않도록).
- 끝나면 `<RUN>/e2e/진행기록.json`을 만든다:
```json
{"검증_시도": 1, "사용자에게_물을_지점에서_정한_것": ["형식 연결표 초안 승인"], "막힌_곳": [], "걸린_시간_분": 5}
```
그다음:
```bash
python eval/run_eval.py --e2e <RUN>
```

## 3. 심사위원 4명 동시 호출
Agent 도구로 아래 4명을 **한 메시지에서 동시에** 부른다. 프롬프트는 모두 같은 형식:
> 심사 폴더: `<RUN의 절대 경로>` / 스킬 폴더: `<프로젝트>/.claude/skills/closing-gap-check` / 심사 기준: `<프로젝트>/eval/rubric.json`. 네 정의 파일의 절차대로 채점하고 마지막 답은 JSON 코드 블록 하나만 줘.

- `judge-detection` (A, 70점)
- `judge-evidence` (B, 50점) — 회계위키 MCP가 연결돼 있어야 한다
- `judge-report` (C, 45점)
- `judge-engineering` (D, 35점)

각 답의 JSON을 그대로 `<RUN>/judge-A.json`, `judge-B.json`, `judge-C.json`, `judge-D.json`으로 저장한다(내용을 고치지 않는다). JSON이 깨졌으면 그 심사위원만 한 번 다시 부른다.

## 4. 합산
```bash
python eval/aggregate.py <RUN>
```

## 5. 보고
사용자에게 아래만 짧게 알린다.
- 총점 /200(환산 점수), 심사위원별 점수, 이전 최고점과 비교
- 유효·완전 여부(무효·불완전이면 이유)
- 점수를 가장 많이 올릴 개선 3개(심사위원 제안 중 점수 큰 순)
- 새 최고점이면: `scores/` 변경을 커밋하고 자기 브랜치에 push하자고 제안(명령 예: `git add scores && git commit -m "심사 <RUN ID>: <총점>점" && git push`). 사용자가 승인하면 실행한다.
