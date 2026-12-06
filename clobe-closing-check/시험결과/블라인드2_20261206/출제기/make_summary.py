# -*- coding: utf-8 -*-
"""정답지 JSON → 정답지/블라인드2_정답지_요약_v1.0.md"""
import sys, os, json
OUT = sys.argv[1]
L = ['# 블라인드2 정답지 요약 (v1.0)', '', '작성일 2026-12-07 · 2025 회계연도(결산 후) 가상회사 5곳 · 채점자 전용(점검 도구에 제공 금지)', '']
tot_e = tot_t = 0
rows = []
for c in ['C01', 'C02', 'C03', 'C04', 'C05']:
    a = json.load(open(os.path.join(OUT, '정답지', f'{c}_정답지_v1.0.json'), encoding='utf-8'))
    ev = os.path.isdir(os.path.join(OUT, '장부', c, '증빙'))
    rows.append(f"| {c} | {a['상호']} | {a['업종']} | {len(a['오류'])} | {len(a['함정'])} | {'있음' if ev else '없음'} |")
    tot_e += len(a['오류']); tot_t += len(a['함정'])
L += ['## 회사 개요', '', '| 코드 | 상호 | 업종 | 오류 | 함정 | 증빙 폴더 |', '|---|---|---|---|---|---|'] + rows + [f'| 합계 | | | {tot_e} | {tot_t} | |', '']
for c in ['C01', 'C02', 'C03', 'C04', 'C05']:
    a = json.load(open(os.path.join(OUT, '정답지', f'{c}_정답지_v1.0.json'), encoding='utf-8'))
    L += [f"## {c} {a['상호']} — {a['업종']}", '', '### 오류', '',
          '| id | 범주 | 유형 | 위치 | 금액 | 발견 자료 | 중요도 |', '|---|---|---|---|---:|---|---|']
    for e in a['오류']:
        L.append(f"| {e['id']} | {e['범주']} | {e['유형']} | {e['위치']} | {e['금액']:,} | {e['발견에 필요한 자료']} | {e['실무 중요도']} |")
    L += ['', '### 함정(정상 거래)', '', '| id | 위치 | 겉모습 | 정상인 이유 |', '|---|---|---|---|']
    for t in a['함정']:
        L.append(f"| {t['id']} | {t['위치']} | {t['겉모습']} | {t['정상인 이유']} |")
    L.append('')
from collections import Counter
cat = Counter(); need = Counter(); imp = Counter()
for c in ['C01', 'C02', 'C03', 'C04', 'C05']:
    a = json.load(open(os.path.join(OUT, '정답지', f'{c}_정답지_v1.0.json'), encoding='utf-8'))
    for e in a['오류']:
        cat[e['범주']] += 1; need[e['발견에 필요한 자료']] += 1; imp[e['실무 중요도']] += 1
L += ['## 분포', '', '- 범주: ' + ', '.join(f'{k} {v}' for k, v in cat.items()),
      '- 발견 자료: ' + ', '.join(f'{k} {v}' for k, v in need.items()),
      '- 실무 중요도: ' + ', '.join(f'{k} {v}' for k, v in sorted(imp.items())), '',
      '## 채점 메모', '', '- 위치의 "전표 MMDD-5000N"은 분개장 전표일자(월일)와 전표번호. 금액은 오류의 주된 영향액(원).',
      '- 한 오류가 여러 증상(예: 예수금 음수, 거래처 잔액 이상, 통장 차이)으로 나타날 수 있으니 같은 원인을 지적하면 1건으로 인정.',
      '- 함정을 오류로 보고하면 오탐으로 처리.', '']
with open(os.path.join(OUT, '정답지', '블라인드2_정답지_요약_v1.0.md'), 'w', encoding='utf-8') as f:
    f.write('\n'.join(L))
print('ok', tot_e, tot_t)
