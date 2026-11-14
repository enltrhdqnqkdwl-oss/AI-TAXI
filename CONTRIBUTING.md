# 같이 작업하는 법

브랜치는 `main` 하나만 씁니다. 각자 `main`에서 바로 작업하고, 올리기 전에 항상 먼저 받아옵니다.

## 처음 한 번만 (각자 PC에서)

### 윈도우 (PowerShell 또는 Git Bash)

```bash
git config --global core.autocrlf false
git config --global core.quotepath false
git config --global core.longpaths true
git config --global pull.rebase true
git config --global rebase.autoStash true
git clone https://github.com/enltrhdqnqkdwl-oss/AI-TAXI.git
```

### 맥

```bash
git config --global core.precomposeunicode true
git config --global core.quotepath false
git config --global pull.rebase true
git config --global rebase.autoStash true
git clone https://github.com/enltrhdqnqkdwl-oss/AI-TAXI.git
```

## 매번 작업할 때

```bash
git pull                      # 1. 시작 전에 받아오기
# ... 작업 ...
git add -A
git commit -m "무엇을 했는지"
git pull                      # 2. 올리기 직전에 한 번 더 받아오기
git push                      # 3. 올리기
```

`git push`가 거절되면(상대가 먼저 올린 경우) `git pull` 후 다시 `git push` 하면 됩니다.

## 회계위키 MCP 사용법

회계기준(일반기업회계기준·K-IFRS) 원문과 질의회신을 조회하는 MCP 서버입니다. 레포의 `.mcp.json`에 등록돼 있어 따로 설치·로그인할 필요가 없습니다.

- 주소: `https://accountingwiki.co.kr/api/mcp` (인증 없음)
- 등록 위치: 레포 루트 `.mcp.json`, `clobe-closing-check/.mcp.json`

### 쓰는 법
1. `git pull`로 최신 내용을 받는다.
2. Claude Code(데스크톱 앱 Code 탭 또는 CLI)를 **`AI-TAXI` 폴더나 `.mcp.json`이 있는 스킬 폴더**로 연다.
3. "이 프로젝트의 MCP 서버를 사용할까요?" 창이 뜨면 승인한다(처음 한 번).
4. 세션에서 "회계위키 도구 보여?"라고 물어 연결을 확인한다.

### 주요 도구
| 도구 | 언제 쓰나 |
|---|---|
| `find_evidence` | 질문에 대한 기준서 문단·질의회신·실무해설을 한 번에 모을 때 (먼저 쓴다) |
| `get_paragraphs` | 기준서 장·문단 번호를 알 때 원문 가져오기 (예: 제10장 10.33) |
| `get_standard` | 기준서 목차(구조) 보기 |
| `search` → `fetch` | 키워드로 찾은 뒤 전문 가져오기 |
| `get_qna` · `list_audit_cases` | 질의회신 · 감리지적사례 |
| `verify_quote` | 보고서에 기준서 문구를 인용하기 전 원문 일치 확인 |

### 팁·주의
- 실무 표현("감가상각비 미계상")으로 찾으면 핵심 문단이 뒤로 밀릴 수 있다. 결과가 약하면 기준서 용어로 바꾸거나, 장·문단 번호를 `get_paragraphs`로 직접 지정한다.
- 인용할 때는 응답 끝의 출처 URL과 확인일을 같이 적는다. 회계위키 내용은 실무 참고용이며 공식 해석이 아니다.
- claude.ai 웹 채팅이나 다른 폴더에서 연 세션에서는 이 설정이 적용되지 않는다. 웹 채팅에서 쓰려면 claude.ai 설정 → 커넥터 → 사용자 지정 커넥터에 위 주소를 각자 등록한다.
- 새 스킬 폴더를 만들어 그 폴더를 직접 열고 작업할 거라면 `.mcp.json`을 그 폴더에도 복사한다.

## 주의할 점

- **엑셀(.xlsx) 등 바이너리 파일은 자동 병합이 안 됩니다.** 같은 파일을 둘이 동시에 고치지 않도록 미리 말해 두세요.
  산출물은 덮어쓰지 않고 새 버전 파일명(`_v1.1`, `_v2.0`)으로 저장하는 규칙이라 충돌이 거의 나지 않습니다.
- 줄바꿈은 `.gitattributes`가 LF로 통일합니다. 윈도우 메모장·VS Code 모두 LF 파일을 그대로 열고 저장할 수 있습니다.
- 훅은 `python` 명령으로 실행됩니다. 윈도우에서는 Python 설치 시 "Add python.exe to PATH"를 체크하세요.
- 충돌이 나서 `rebase` 중에 멈추면: 충돌 파일을 고친 뒤 `git add 파일` → `git rebase --continue`.
  꼬였으면 `git rebase --abort`로 원래 상태로 돌아갈 수 있습니다.
