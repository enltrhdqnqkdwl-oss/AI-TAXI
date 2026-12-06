# -*- coding: utf-8 -*-
"""생성물 자체 검증. 사용법: python verify.py <블라인드2 폴더>  → 출제기/검증결과_v1.0.json"""
import sys, os, json, re, glob
from collections import defaultdict, Counter
import pandas as pd
from openpyxl import load_workbook

OUT = sys.argv[1]
res = {'검증일': '2026-12-07', '회사': {}, '전체': {}}
H_JE = ['전표일자', '전표번호', '계정코드', '계정과목', '차변', '대변', '거래처', '적요']
H_VAT = ['전표일자', '전표번호', '구분', '거래처', '공급가액', '부가세', '합계', '적요', '유형']
H_ACC = ['계정코드', '계정과목', '구분']
H_OB = ['계정코드', '계정과목', '거래처', '차변', '대변']
KEYS = ['회사코드', '상호', '업종', '오류', '함정']
EKEYS = ['id', '범주', '유형', '위치', '설명', '금액', '바른 처리', '발견에 필요한 자료', '실무 중요도']
TKEYS = ['id', '위치', '겉모습', '정상인 이유']
tot_e = tot_t = 0
cat = Counter()
need = Counter()
allok = True
for code in ['C01', 'C02', 'C03', 'C04', 'C05']:
    r = {}
    ok = True
    fails = []
    d = os.path.join(OUT, '장부', code)
    xl = glob.glob(os.path.join(d, '*_분개장_2025_v1.0.xlsx'))[0]
    info = glob.glob(os.path.join(d, '*_회사정보_v1.0.json'))[0]
    r['장부파일'] = os.path.basename(xl)
    wb = load_workbook(xl, read_only=True)
    r['시트'] = wb.sheetnames
    _c = bool(wb.sheetnames == ['분개장', '매입매출장', '계정과목', '거래처', '기초잔액'])
    if not _c: fails.append(1)
    ok &= _c
    ws = wb['분개장']
    rows = list(ws.iter_rows(min_row=1, max_row=4, values_only=True))
    r['분개장_1행'] = rows[0][0]
    r['분개장_2행'] = rows[1][0]
    hdr_ok = str(rows[0][0]).startswith('회사명 : ') and rows[1][0] == '기간 : 2025-01-01 ~ 2025-12-31' and all(v is None for v in rows[2]) and list(rows[3][:8]) == H_JE
    r['분개장_머리글(4행) 정상'] = hdr_ok
    _c = bool(hdr_ok)
    if not _c: fails.append(2)
    ok &= _c
    je = pd.read_excel(xl, sheet_name='분개장', header=3)
    _c = bool(list(je.columns) == H_JE)
    if not _c: fails.append(3)
    ok &= _c
    je['차변'] = je['차변'].fillna(0); je['대변'] = je['대변'].fillna(0)
    r['분개장 줄수'] = len(je)
    r['줄수 1500~4000'] = 1500 <= len(je) <= 4000
    _c = bool(r['줄수 1500~4000'])
    if not _c: fails.append(4)
    ok &= _c
    g = je.groupby(['전표일자', '전표번호'])[['차변', '대변']].sum()
    unbal = g[(g['차변'] - g['대변']).abs() > 0.5]
    r['전표 수'] = len(g)
    r['차대 불일치 전표 수'] = len(unbal)
    _c = bool(len(unbal) == 0)
    if not _c: fails.append(5)
    ok &= _c
    r['전체 차변합'] = int(je['차변'].sum()); r['전체 대변합'] = int(je['대변'].sum())
    _c = bool(r['전체 차변합'] == r['전체 대변합'])
    if not _c: fails.append(6)
    ok &= _c
    seq_ok = True
    for dt_, grp in je.groupby('전표일자'):
        nos = sorted(set(grp['전표번호']))
        if nos != list(range(50001, 50001 + len(nos))):
            seq_ok = False
    r['전표번호 일자별 50001부터 연속'] = seq_ok
    _c = bool(seq_ok)
    if not _c: fails.append(7)
    ok &= _c
    vat = pd.read_excel(xl, sheet_name='매입매출장')
    r['매입매출장 머리글 정상'] = list(vat.columns) == H_VAT
    keys = set(zip(je['전표일자'], je['전표번호']))
    r['매입매출장 행수'] = len(vat)
    r['매입매출장 전표 존재'] = all((a, b) in keys for a, b in zip(vat['전표일자'], vat['전표번호']))
    r['매입매출장 합계=공급가+부가세'] = bool(((vat['공급가액'] + vat['부가세']) == vat['합계']).all())
    r['매입매출장 유형'] = dict(Counter(vat['유형']))
    _c = bool(r['매입매출장 머리글 정상'] and r['매입매출장 전표 존재'] and r['매입매출장 합계=공급가+부가세'])
    if not _c: fails.append(8)
    ok &= _c
    acc = pd.read_excel(xl, sheet_name='계정과목')
    r['계정과목 머리글 정상'] = list(acc.columns) == H_ACC
    names = dict(zip(acc['계정코드'], acc['계정과목']))
    r['계정코드 모두 계정과목에 존재'] = bool(set(je['계정코드']).issubset(set(acc['계정코드'])))
    r['분개장 계정과목명 일치'] = bool(all(names[c] == n for c, n in zip(je['계정코드'], je['계정과목'])))
    pp = acc[acc['계정과목'].isin(['토지', '건물', '기계장치', '차량운반구', '공구와기구', '비품', '시설장치'])]
    dep_ok = True
    for c, n in zip(pp['계정코드'], pp['계정과목']):
        if n == '토지':
            continue
        if names.get(c + 1) != '감가상각누계액':
            dep_ok = False
    r['유형자산 다음 코드=감가상각누계액'] = dep_ok
    _c = bool(r['계정과목 머리글 정상'] and r['계정코드 모두 계정과목에 존재'] and r['분개장 계정과목명 일치'] and dep_ok)
    if not _c: fails.append(9)
    ok &= _c
    pt = pd.read_excel(xl, sheet_name='거래처')
    r['거래처 머리글'] = list(pt.columns)
    _c = bool(list(pt.columns)[:3] == ['거래처코드', '거래처명', '구분'])
    if not _c: fails.append(10)
    ok &= _c
    pnames = set(pt['거래처명'])
    jp = set(je['거래처'].dropna())
    r['분개장 거래처 모두 거래처시트에 존재'] = jp.issubset(pnames)
    _c = bool(r['분개장 거래처 모두 거래처시트에 존재'])
    if not _c: fails.append(11)
    ok &= _c
    ws5 = wb['기초잔액']
    r5 = list(ws5.iter_rows(min_row=1, max_row=2, values_only=True))
    r['기초잔액 제목'] = r5[0][0]
    _c = bool(r5[0][0] == '기초잔액 (2025-01-01)' and list(r5[1][:5]) == H_OB)
    if not _c: fails.append(12)
    ok &= _c
    ob = pd.read_excel(xl, sheet_name='기초잔액', header=1)
    r['기초 차변합'] = int(ob['차변'].fillna(0).sum()); r['기초 대변합'] = int(ob['대변'].fillna(0).sum())
    _c = bool(r['기초 차변합'] == r['기초 대변합'])
    if not _c: fails.append(13)
    ok &= _c
    pcodes = acc[acc['계정과목'].isin(['외상매출금', '외상매입금', '단기차입금', '장기차입금', '임차보증금'])]['계정코드']
    obp = ob[ob['계정코드'].isin(pcodes)]
    r['기초 채권·채무·차입금·보증금 거래처별 기재'] = bool(obp['거래처'].notna().all())
    _c = bool(r['기초 채권·채무·차입금·보증금 거래처별 기재'])
    if not _c: fails.append(14)
    ok &= _c
    with open(info, encoding='utf-8') as f:
        inf = json.load(f)
    r['회사정보 필수항목'] = all(k in inf for k in ['상호', '사업자번호', '업태', '종목', '결산일', '결산 단계', '퇴직연금 유형', '중소기업 여부'])
    _c = bool(r['회사정보 필수항목'] and inf['결산일'] == '2025-12-31' and inf['결산 단계'] == '결산 후')
    if not _c: fails.append(15)
    ok &= _c
    # 정답지
    with open(os.path.join(OUT, '정답지', f'{code}_정답지_v1.0.json'), encoding='utf-8') as f:
        ans = json.load(f)
    with open(os.path.join(OUT, '출제기', f'_refs_{code}.json'), encoding='utf-8') as f:
        refs = json.load(f)
    r['정답지 키 정상'] = list(ans.keys()) == KEYS and all(list(e.keys()) == EKEYS for e in ans['오류']) and all(list(t.keys()) == TKEYS for t in ans['함정'])
    _c = bool(r['정답지 키 정상'])
    if not _c: fails.append(16)
    ok &= _c
    loc_res = []
    keyset = set((str(a).replace('-', '')[4:8], int(b)) for a, b in keys)
    for item in ans['오류'] + ans['함정']:
        locs = re.findall(r'전표 (\d{4})-(\d{5})', item['위치'])
        miss = [f'{a}-{b}' for a, b in locs if (a, int(b)) not in keyset]
        rf = refs.get(item['id'], {})
        miss_a = [a for a in rf.get('계정', []) if a not in set(acc['계정과목'])]
        miss_p = [p for p in rf.get('거래처', []) if p not in pnames]
        good = not miss and not miss_p and not miss_a and (locs or rf)
        loc_res.append({'id': item['id'], '전표참조': [f'{a}-{b}' for a, b in locs], '계정참조': rf.get('계정', []), '거래처참조': rf.get('거래처', []),
                        '존재': bool(good), **({'없는 참조': miss + miss_a + miss_p} if not good else {})})
        _c = bool(bool(good))
        if not _c: fails.append(17)
        ok &= _c
    r['정답지 위치 확인'] = loc_res
    r['오류 수'] = len(ans['오류']); r['함정 수'] = len(ans['함정'])
    _c = bool(7 <= r['오류 수'] <= 10 and 2 <= r['함정 수'] <= 4)
    if not _c: fails.append(18)
    ok &= _c
    tot_e += r['오류 수']; tot_t += r['함정 수']
    for e in ans['오류']:
        cat[e['범주']] += 1; need[e['발견에 필요한 자료']] += 1
        _c = bool(e['범주'] in ('결산정리 누락', '기록 오류', '세무', '증빙 대사') and e['발견에 필요한 자료'] in ('장부만', '증빙 필요') and e['실무 중요도'] in ('상', '중', '하'))
        if not _c: fails.append(19)
        ok &= _c
    # 증빙
    ed = os.path.join(d, '증빙')
    ev = []
    if os.path.isdir(ed):
        for fp in sorted(glob.glob(os.path.join(ed, '*.xlsx'))):
            w2 = load_workbook(fp, read_only=True)
            s0 = w2[w2.sheetnames[0]]
            first = [x for x in next(s0.iter_rows(min_row=1, max_row=1, values_only=True)) if x is not None]
            ev.append({'파일': os.path.basename(fp), '시트': w2.sheetnames, '제목줄': first[:2], '행수': s0.max_row})
        has_ev_err = any(e['발견에 필요한 자료'] == '증빙 필요' for e in ans['오류'])
        r['증빙 필요 오류 있음'] = has_ev_err
    else:
        r['증빙 필요 오류 있음'] = any(e['발견에 필요한 자료'] == '증빙 필요' for e in ans['오류'])
        _c = bool(not r['증빙 필요 오류 있음'])
        if not _c: fails.append(20)
        ok &= _c
    r['증빙 파일'] = ev
    r['실패 검사 번호'] = fails
    r['통과'] = bool(ok)
    allok &= bool(ok)
    res['회사'][code] = r
res['전체'] = {'오류 합계': tot_e, '함정 합계': tot_t, '오류 40~45': 40 <= tot_e <= 45, '함정 12~16': 12 <= tot_t <= 16,
               '범주별 오류 수': dict(cat), '발견 자료별 오류 수': dict(need),
               '증빙 폴더 회사': [c for c in res['회사'] if res['회사'][c]['증빙 파일']]}
allok &= res['전체']['오류 40~45'] and res['전체']['함정 12~16'] and 2 <= len(res['전체']['증빙 폴더 회사']) <= 3
res['전체']['모두 통과'] = bool(allok)
with open(os.path.join(OUT, '출제기', '검증결과_v1.0.json'), 'w', encoding='utf-8') as f:
    json.dump(res, f, ensure_ascii=False, indent=1, default=str)
print(json.dumps(res['전체'], ensure_ascii=False))
for c, r in res['회사'].items():
    bad = [x for x in r['정답지 위치 확인'] if not x['존재']]
    print(c, '통과' if r['통과'] else '실패', r['실패 검사 번호'], r['분개장 줄수'], '차대불일치', r['차대 불일치 전표 수'], '위치오류', bad)
