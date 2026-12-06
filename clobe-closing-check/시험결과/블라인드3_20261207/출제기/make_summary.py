# -*- coding: utf-8 -*-
"""정답지 요약 md 생성: python make_summary.py <시험지 루트>"""
import json
import os
import sys
from collections import Counter

root = sys.argv[1]
keys = []
for c in ['D01', 'D02', 'D03', 'D04', 'D05']:
    with open(os.path.join(root, '정답지', f'{c}_정답지_v1.0.json'), encoding='utf-8') as f:
        keys.append(json.load(f))
L = ["# 블라인드3 정답지 요약 (v1.0, 2026-12-07)", "",
     "출제자 전용 문서. 점검 도구나 피시험자에게 보여주지 말 것. 세부 설명·수정분개는 회사별 `Dxx_정답지_v1.0.json`이 기준이다.", ""]
allE = [e for k in keys for e in k['오류']]
allT = [t for k in keys for t in k['함정']]
L += ["## 전체 통계", "", f"- 오류 {len(allE)}개, 함정 {len(allT)}개", ""]
for fld in ('범주', '발견에 필요한 자료', '실무 중요도'):
    cnt = Counter(e[fld] for e in allE)
    L.append(f"- {fld}: " + ", ".join(f"{k} {v}" for k, v in sorted(cnt.items())))
L.append("")
L += ["| 회사 | 상호 | 업종 | 오류 | 함정 | 증빙 폴더 |", "|---|---|---|---|---|---|"]
ev = {c: os.path.isdir(os.path.join(root, '장부', c, '증빙')) for c in ['D01', 'D02', 'D03', 'D04', 'D05']}
for k in keys:
    L.append(f"| {k['회사코드']} | {k['상호']} | {k['업종']} | {len(k['오류'])} | {len(k['함정'])} | {'있음' if ev[k['회사코드']] else '없음'} |")
L.append("")
for k in keys:
    L += [f"## {k['회사코드']} {k['상호']} ({k['업종']})", "", "### 오류", "",
          "| ID | 범주 | 유형 | 위치 | 금액(원) | 자료 | 중요도 |", "|---|---|---|---|---:|---|---|"]
    for e in k['오류']:
        L.append(f"| {e['id']} | {e['범주']} | {e['유형']} | {e['위치']} | {e['금액']:,} | {e['발견에 필요한 자료']} | {e['실무 중요도']} |")
    L += ["", "### 함정(정상 거래)", "", "| ID | 위치 | 겉모습 |", "|---|---|---|"]
    for t in k['함정']:
        L.append(f"| {t['id']} | {t['위치']} | {t['겉모습']} |")
    L.append("")
L += ["## 채점 참고", "",
      "- 위치의 전표번호(MMDD-5000N)는 분개장의 전표일자·전표번호로 찾는다. 계정·거래처 단위 위치는 해당 계정·거래처 잔액이나 흐름을 지적하면 맞힌 것으로 본다.",
      "- 금액은 정답지 금액과 같거나, 같은 근거로 계산한 근사값(일할·월할 차이 등)이면 인정할 수 있다. D04-E01(퇴직급여충당부채)은 추계액 자료가 없어 금액이 개략치이므로 '미설정' 지적 자체를 기준으로 본다.",
      "- 함정을 오류로 보고하면 오탐으로 센다.", ""]
with open(os.path.join(root, '정답지', '블라인드3_정답지_요약_v1.0.md'), 'w', encoding='utf-8') as f:
    f.write("\n".join(L))
print('ok')
