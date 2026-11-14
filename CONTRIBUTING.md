# 같이 작업하는 법 — 심사 점수로 올려 가는 스킬 개발

> 한 줄 요약: **각자 자기 브랜치에서 스킬을 고치고 → `/judge`로 공통 심사를 받고 → 최고점이 나올 때만 push → 둘 중 높은 점수가 main(챔피언)이 된다.**

## 브랜치 3개

| 브랜치 | 누가 | 무엇이 들어 있나 | 언제 push |
|---|---|---|---|
| `main` | 둘이 합의 | 심사 시스템(eval/, 심사위원 4명, /judge), 문서, **챔피언 스킬** | 챔피언 교체·심사 업그레이드 때만 |
| `best/enltrhdqnqkdwl-oss` | 맥 사용자 | 이 팀원의 **최고점 스킬** + 점수 기록 | 새 최고점이 나왔을 때만 |
| `best/ehcho07` | 윈도우 사용자 | 이 팀원의 **최고점 스킬** + 점수 기록 | 새 최고점이 나왔을 때만 |

규칙
- 스킬은 `clobe-closing-check/.claude/skills/closing-gap-check/` **한 폴더**다. 최종 제출물도 이 폴더다.
- 심사 시스템(`clobe-closing-check/eval/`, `.claude/agents/judge-*.md`, `.claude/commands/judge.md`, `.claude/hooks/guard.py`)은 **main에서만** 고친다. 자기 브랜치에서 고치려 하면 훅이 막는다.
- 자기 브랜치에는 자기 것만 push한다. 상대 브랜치는 읽기만 한다.

## 처음 한 번만 (각자 PC에서)

### 1) git 설정과 내려받기
윈도우 (Git Bash 또는 PowerShell)
```bash
git config --global core.autocrlf false
git config --global core.quotepath false
git config --global core.longpaths true
git config --global pull.rebase true
git config --global rebase.autoStash true
git clone https://github.com/enltrhdqnqkdwl-oss/AI-TAXI.git
```
맥
```bash
git config --global core.precomposeunicode true
git config --global core.quotepath false
git config --global pull.rebase true
git config --global rebase.autoStash true
git clone https://github.com/enltrhdqnqkdwl-oss/AI-TAXI.git
```

### 2) 내 브랜치로 옮기기
```bash
cd AI-TAXI
git switch best/<내 깃허브 ID>
```

### 3) 파이썬 패키지 (저장소 루트에 가상환경 하나)
윈도우 (python.org에서 설치할 때 "Add python.exe to PATH" 체크. `python`을 치면 스토어가 열리면 설정 → 앱 실행 별칭에서 python 끄기)
```bash
python -m venv .venv
.venv\Scripts\python -m pip install -r clobe-closing-check\.claude\skills\closing-gap-check\requirements.txt
```
맥
```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r clobe-closing-check/.claude/skills/closing-gap-check/requirements.txt
```

### 4) Claude Code는 `clobe-closing-check` 폴더로 연다
그래야 스킬·심사위원·`/judge`·훅·회계위키 MCP가 잡힌다. 처음 열 때 "프로젝트 MCP 서버(accountingwiki) 사용" 창이 뜨면 승인한다.

## 매번 작업할 때 (개선 1회 = 아래 1~5)

```bash
# 1. 최신 심사 시스템 받기 (main이 바뀌었을 수 있음)
git fetch origin
git merge origin/main

# 2. 스킬 고치기 (.claude/skills/closing-gap-check/ 안에서만)

# 3. 커밋 (커밋 안 된 스킬은 최고점으로 인정되지 않음)
git add clobe-closing-check/.claude/skills
git commit -m "개선: 무엇을 왜 고쳤는지"
```
4. Claude Code에서 **`/judge`** 실행 (10~20분). 결과: 총점/200, 심사위원별 점수, 다음 개선 제안 3개.
5. 결과에 따라
   - **새 최고점** → 점수 기록을 커밋하고 push
     ```bash
     git add clobe-closing-check/scores
     git commit -m "심사 <심사ID>: <총점>점"
     git push
     ```
   - **최고점이 아님** → push하지 않는다. 계속 고쳐서 다시 1~4. 이번 변경을 버리려면 `git log`로 최고점 커밋을 찾아 `git reset --hard <커밋>` (되돌릴 수 없으니 주의).

## 챔피언 교체 (둘이 합의해서, 예: 주 1회·점검 전날)
```bash
git switch main
git pull
python clobe-closing-check/eval/leaderboard.py             # 순위표
python clobe-closing-check/eval/leaderboard.py --promote   # 1등 스킬을 main으로 가져와 커밋
```
그다음 main에서 `/judge`로 챔피언 점수를 기록하고 `git push`. 각자 자기 브랜치로 돌아가 `git merge origin/main`.

## 심사 업그레이드
main 챔피언이 **같은 심사 버전에서 연속 3회 환산 95점(190/200) 이상**이면, 둘이 합의해 `eval/rubric.json`과 `eval/exam/`을 더 엄격하게 바꾸고 `version`을 올린다. 자세한 절차: `clobe-closing-check/eval/README.md`.

## 윈도우·맥 주의
- 줄바꿈은 `.gitattributes`가 LF로 통일한다. 엑셀 등 바이너리는 자동 병합이 안 되니 같은 파일을 동시에 고치지 않는다.
- 새로 만드는 폴더·스크립트 이름은 영어로(한글 파일명은 산출물에만). 맥(NFD)과 윈도우(NFC)의 한글 정규화 차이를 피하기 위해서다.
- 파이썬 명령: 윈도우 `python`(또는 `.venv\Scripts\python`), 맥 `python3`(또는 `.venv/bin/python`). 스크립트는 모두 UTF-8로 파일을 읽고 쓴다.
- 경로는 스크립트 안에서 `pathlib`로 다룬다. 문서의 명령 예시는 `/`를 쓰지만 윈도우 PowerShell에서도 대부분 그대로 된다.

## 회계위키 MCP 사용법

회계기준(일반기업회계기준·K-IFRS) 원문과 질의회신을 조회하는 MCP 서버입니다. 레포의 `.mcp.json`에 등록돼 있어 따로 설치·로그인할 필요가 없습니다. 심사위원 B(회계·세법 근거)가 이 서버로 원문을 대조합니다.

- 주소: `https://accountingwiki.co.kr/api/mcp` (인증 없음)
- 등록 위치: 레포 루트 `.mcp.json`, `clobe-closing-check/.mcp.json`

| 도구 | 언제 쓰나 |
|---|---|
| `find_evidence` | 질문에 대한 기준서 문단·질의회신·실무해설을 한 번에 모을 때 (먼저 쓴다) |
| `get_paragraphs` | 기준서 장·문단 번호를 알 때 원문 가져오기 (예: 제10장 10.33) |
| `get_standard` | 기준서 목차(구조) 보기 |
| `search` → `fetch` | 키워드로 찾은 뒤 전문 가져오기 |
| `get_qna` · `list_audit_cases` | 질의회신 · 감리지적사례 |
| `verify_quote` | 보고서에 기준서 문구를 인용하기 전 원문 일치 확인 |

- 실무 표현("감가상각비 미계상")으로 찾으면 핵심 문단이 뒤로 밀릴 수 있다. 장·문단 번호를 `get_paragraphs`로 직접 지정하는 편이 정확하다.
- 인용할 때는 출처 URL과 확인일을 같이 적는다. 회계위키 내용은 실무 참고용이며 공식 해석이 아니다.
- claude.ai 웹 채팅에서 쓰려면 claude.ai 설정 → 커넥터 → 사용자 지정 커넥터에 위 주소를 각자 등록한다.

## 충돌이 났을 때
- `git merge origin/main` 중 충돌: 심사 시스템 파일이면 main 쪽을 고른다(`git checkout --theirs <파일>`), 스킬 파일이면 내 쪽을 고른다(`git checkout --ours <파일>`). 그다음 `git add` → `git commit`.
- 꼬였으면 `git merge --abort`로 병합 전 상태로 돌아간다.
