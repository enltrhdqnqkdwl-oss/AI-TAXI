# 점수 기록 (scores/)

`/judge`를 실행하면 `eval/aggregate.py`가 여기에 기록한다. 직접 고치지 않는다.

```
scores/
├─ main/                  main(챔피언) 스킬의 점수
├─ enltrhdqnqkdwl-oss/    팀원별 폴더 — 자기 브랜치(best/<ID>)에서만 기록된다
│  ├─ BEST.json           심사 버전별 최고점(유효·완전·커밋된 스킬일 때만 갱신)
│  ├─ history.csv         모든 심사 기록(무효·불완전 포함)
│  └─ runs/<심사ID>_<총점>.md   심사표: 항목별 점수, 근거, 심사위원 개선 제안
└─ ehcho07/
```

- 팀원마다 자기 폴더에만 쓰기 때문에 브랜치끼리 합쳐도 충돌이 나지 않는다.
- 순위표: `python eval/leaderboard.py` (원격 `best/*` 브랜치의 BEST.json을 비교)
