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

## 주의할 점

- **엑셀(.xlsx) 등 바이너리 파일은 자동 병합이 안 됩니다.** 같은 파일을 둘이 동시에 고치지 않도록 미리 말해 두세요.
  산출물은 덮어쓰지 않고 새 버전 파일명(`_v1.1`, `_v2.0`)으로 저장하는 규칙이라 충돌이 거의 나지 않습니다.
- 줄바꿈은 `.gitattributes`가 LF로 통일합니다. 윈도우 메모장·VS Code 모두 LF 파일을 그대로 열고 저장할 수 있습니다.
- 훅은 `python` 명령으로 실행됩니다. 윈도우에서는 Python 설치 시 "Add python.exe to PATH"를 체크하세요.
- 충돌이 나서 `rebase` 중에 멈추면: 충돌 파일을 고친 뒤 `git add 파일` → `git rebase --continue`.
  꼬였으면 `git rebase --abort`로 원래 상태로 돌아갈 수 있습니다.
