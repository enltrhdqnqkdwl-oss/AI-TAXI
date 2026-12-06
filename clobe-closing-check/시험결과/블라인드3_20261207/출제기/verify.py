# -*- coding: utf-8 -*-
"""블라인드3 검증: python verify.py <시험지 루트> -> <루트>/출제기/검증결과_v1.0.json"""
import glob
import json
import os
import re
import sys

import openpyxl
import pandas as pd

root = sys.argv[1]
out_path = os.path.join(root, '출제기', '검증결과_v1.0.json')
CATS = {'결산정리 누락', '기록 오류', '세무', '증빙 대사'}
res = {"검증일": "2026-12-07", "회사": {}, "전체": {}}
all_ok = True
tot_e = tot_t = 0
for code in ['D01', 'D02', 'D03', 'D04', 'D05']:
    r = {"검사": {}, "문제": []}
    d = os.path.join(root, '장부', code)
    xl = glob.glob(os.path.join(d, '*_분개장_2025_v1.0.xlsx'))
    info = glob.glob(os.path.join(d, '*_회사정보_v1.0.json'))
    if len(xl) != 1 or len(info) != 1:
        r['문제'].append('분개장/회사정보 파일 없음')
        res['회사'][code] = r
        all_ok = False
        continue
    xl = xl[0]
    wb = openpyxl.load_workbook(xl, read_only=True)
    sheets = wb.sheetnames
    r['검사']['시트'] = sheets == ['분개장', '매입매출장', '계정과목', '거래처', '기초잔액']
    ws = wb['분개장']
    rows = list(ws.iter_rows(min_row=1, max_row=4, values_only=True))
    r['검사']['1행 회사명'] = str(rows[0][0]).startswith('회사명 : ')
    r['검사']['2행 기간'] = rows[1][0] == '기간 : 2025-01-01 ~ 2025-12-31'
    r['검사']['3행 빈줄'] = all(v is None for v in rows[2])
    j = pd.read_excel(xl, sheet_name='분개장', header=3)
    r['검사']['분개장 머리글(header=3)'] = list(j.columns) == ['전표일자', '전표번호', '계정코드', '계정과목', '차변', '대변', '거래처', '적요']
    j['차변'] = j['차변'].fillna(0)
    j['대변'] = j['대변'].fillna(0)
    g = j.groupby(['전표일자', '전표번호'])[['차변', '대변']].sum()
    unb = g[(g['차변'] - g['대변']).abs() > 0.5]
    r['검사']['전표별 차대 균형'] = len(unb) == 0
    r['검사']['장부 전체 차대 균형'] = abs(j['차변'].sum() - j['대변'].sum()) < 0.5
    nums_ok = True
    for dt_, grp in j.groupby('전표일자'):
        ns = sorted(set(grp['전표번호']))
        if ns != list(range(50001, 50001 + len(ns))):
            nums_ok = False
    r['검사']['전표번호 날짜별 50001부터 연속'] = nums_ok
    r['검사']['한 줄에 차변·대변 동시 기재 없음'] = int(((j['차변'] != 0) & (j['대변'] != 0)).sum()) == 0
    r['줄 수'] = int(len(j))
    r['전표 수'] = int(len(g))
    r['검사']['줄 수 1,500~4,000'] = 1500 <= len(j) <= 4000
    acc = pd.read_excel(xl, sheet_name='계정과목')
    r['검사']['계정과목 머리글'] = list(acc.columns) == ['계정코드', '계정과목', '구분']
    r['검사']['계정과목 구분값'] = set(acc['구분']) <= {'자산', '부채', '자본', '수익', '비용', '제조원가'}
    codes = set(acc['계정코드'])
    r['검사']['분개장 계정코드가 계정과목에 있음'] = set(j['계정코드']) <= codes
    nm = dict(zip(acc['계정코드'], acc['계정과목']))
    r['검사']['계정코드-계정과목 이름 일치'] = all(nm[c] == n for c, n in zip(j['계정코드'], j['계정과목']))
    pt = pd.read_excel(xl, sheet_name='거래처')
    r['검사']['거래처 머리글'] = list(pt.columns)[:3] == ['거래처코드', '거래처명', '구분']
    pnames = set(pt['거래처명'])
    r['검사']['분개장 거래처가 거래처 시트에 있음'] = set(j['거래처'].dropna()) <= pnames
    vt = pd.read_excel(xl, sheet_name='매입매출장')
    r['검사']['매입매출장 머리글'] = list(vt.columns) == ['전표일자', '전표번호', '구분', '거래처', '공급가액', '부가세', '합계', '적요', '유형']
    keys = set(zip(j['전표일자'], j['전표번호']))
    r['검사']['매입매출장 전표가 분개장에 있음'] = all(k in keys for k in zip(vt['전표일자'], vt['전표번호']))
    r['검사']['매입매출장 합계=공급가액+부가세'] = bool(((vt['공급가액'] + vt['부가세'] - vt['합계']).abs() < 0.5).all())
    ob = pd.read_excel(xl, sheet_name='기초잔액', header=1)
    t1 = list(openpyxl.load_workbook(xl, read_only=True)['기초잔액'].iter_rows(min_row=1, max_row=1, values_only=True))[0][0]
    r['검사']['기초잔액 1행 제목'] = t1 == '기초잔액 (2025-01-01)'
    r['검사']['기초잔액 머리글'] = list(ob.columns) == ['계정코드', '계정과목', '거래처', '차변', '대변']
    r['기초 차변합'] = float(ob['차변'].fillna(0).sum())
    r['기초 대변합'] = float(ob['대변'].fillna(0).sum())
    r['검사']['기초잔액 차대 균형'] = abs(r['기초 차변합'] - r['기초 대변합']) < 0.5
    r['검사']['기초잔액 계정코드가 계정과목에 있음'] = set(ob['계정코드']) <= codes
    # 회사정보
    with open(info[0], encoding='utf-8') as f:
        ci = json.load(f)
    r['검사']['회사정보 필수항목'] = all(k in ci for k in ('상호', '사업자번호', '업태', '종목', '결산일', '결산 단계', '퇴직연금 유형', '중소기업 여부'))
    # 정답지
    kp = os.path.join(root, '정답지', f'{code}_정답지_v1.0.json')
    with open(kp, encoding='utf-8') as f:
        key = json.load(f)
    errs, traps = key['오류'], key['함정']
    tot_e += len(errs)
    tot_t += len(traps)
    r['오류 수'] = len(errs)
    r['함정 수'] = len(traps)
    r['검사']['오류 7~10개'] = 7 <= len(errs) <= 10
    r['검사']['함정 2~4개'] = 2 <= len(traps) <= 4
    fields = ['id', '범주', '유형', '위치', '설명', '금액', '바른 처리', '발견에 필요한 자료', '실무 중요도']
    r['검사']['오류 항목 형식'] = all(list(e.keys()) == fields for e in errs)
    r['검사']['함정 항목 형식'] = all(list(t.keys()) == ['id', '위치', '겉모습', '정상인 이유'] for t in traps)
    r['검사']['범주 값'] = all(e['범주'] in CATS for e in errs)
    r['검사']['발견 자료 값'] = all(e['발견에 필요한 자료'] in ('장부만', '증빙 필요') for e in errs)
    r['검사']['중요도 값'] = all(e['실무 중요도'] in ('상', '중', '하') for e in errs)
    r['검사']['금액 양의 정수'] = all(isinstance(e['금액'], int) and e['금액'] > 0 for e in errs)
    has_ev = os.path.isdir(os.path.join(d, '증빙'))
    r['증빙 폴더'] = has_ev
    if not has_ev:
        r['검사']['증빙 없는 회사에 증빙 필요 오류 없음'] = all(e['발견에 필요한 자료'] == '장부만' and e['범주'] != '증빙 대사' for e in errs)
    else:
        r['증빙 파일'] = sorted(os.listdir(os.path.join(d, '증빙')))
    # 위치 실재 확인
    locs = {f"{pd.Timestamp(a).strftime('%m%d')}-{int(b)}" for a, b in keys}
    loc_res = []
    for it in errs + traps:
        w = it['위치']
        toks = re.findall(r'\b(\d{4}-5\d{4})\b', w)
        accs = [int(x) for x in re.findall(r'계정 (\d{3})', w)]
        miss_t = [t for t in toks if t not in locs]
        miss_a = [a for a in accs if a not in codes]
        pnm = re.findall(r'거래처 ([^/,]+?)(?: \(|$| /|,)', w)
        miss_p = [p.strip() for p in pnm if p.strip() not in pnames and not re.search(r'\d+곳', p)]
        ok = not miss_t and not miss_a and not miss_p and (toks or accs or pnm or '적요' in w or '매입매출장' in w)
        loc_res.append({"id": it['id'], "전표": toks, "계정": accs, "거래처": [p.strip() for p in pnm], "확인": ok,
                        "없는 전표": miss_t, "없는 계정": miss_a, "없는 거래처": miss_p})
        # 위치 전표 중 하나 이상은 해당 내용과 연결되는지(적요/계정 존재) 확인은 출제기 태그로 보장
    r['위치 확인'] = loc_res
    r['검사']['정답지 위치가 장부에 실제로 있음'] = all(x['확인'] for x in loc_res)
    r['검사']['ID 중복 없음'] = len({x['id'] for x in errs + traps}) == len(errs + traps)
    bad = [k for k, v in r['검사'].items() if not v]
    r['통과'] = not bad
    r['실패 항목'] = bad
    all_ok &= not bad
    res['회사'][code] = r
res['전체'] = {"오류 합계": tot_e, "함정 합계": tot_t, "오류 40~45": 40 <= tot_e <= 45, "함정 12~16": 12 <= tot_t <= 16,
              "증빙 폴더 회사 수": sum(1 for c in res['회사'].values() if c.get('증빙 폴더')),
              "증빙 2~3곳": 2 <= sum(1 for c in res['회사'].values() if c.get('증빙 폴더')) <= 3}
res['전체']['모두 통과'] = bool(all_ok and res['전체']['오류 40~45'] and res['전체']['함정 12~16'] and res['전체']['증빙 2~3곳'])
os.makedirs(os.path.dirname(out_path), exist_ok=True)
with open(out_path, 'w', encoding='utf-8') as f:
    json.dump(res, f, ensure_ascii=False, indent=2, default=lambda o: o.item())
for c, r in res['회사'].items():
    print(c, '통과' if r.get('통과') else '실패', r.get('실패 항목'), r.get('줄 수'))
    for x in r.get('위치 확인', []):
        if not x['확인']:
            print('   위치문제', x)
print(res['전체'])
