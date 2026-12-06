# -*- coding: utf-8 -*-
"""사용법: python main.py <출력폴더(블라인드2_20261206)> [C01 C02 ...]
난수 시드는 회사별로 고정(재현 가능)."""
import sys, os, json, importlib
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import engine
from engine import *

OUT = sys.argv[1]
which = sys.argv[2:] or ['C01', 'C02', 'C03', 'C04', 'C05']
os.makedirs(os.path.join(OUT, '정답지'), exist_ok=True)
os.makedirs(os.path.join(OUT, '출제기'), exist_ok=True)
summary = {}
for code in which:
    mod = importlib.import_module(code.lower())
    b, ind, ev = mod.build()
    d = os.path.join(OUT, '장부', code)
    os.makedirs(d, exist_ok=True)
    b.write_ledger(os.path.join(d, f'{b.name}_분개장_2025_v1.0.xlsx'))
    b.write_info(os.path.join(d, f'{b.name}_회사정보_v1.0.json'))
    b.write_answer(os.path.join(OUT, '정답지', f'{code}_정답지_v1.0.json'), ind)
    with open(os.path.join(OUT, '출제기', f'_refs_{code}.json'), 'w', encoding='utf-8') as f:
        json.dump(b.refs, f, ensure_ascii=False, indent=1)
    if ev:
        ed = os.path.join(d, '증빙')
        os.makedirs(ed, exist_ok=True)
        for (bank, style, acct, fname) in ev.get('bank', []):
            write_bank(b, bank, style, os.path.join(ed, f'{b.name}_{fname}_2025_v1.0.xlsx'), acct)
        for (card, style, no, fname) in ev.get('card', []):
            write_card(b, card, style, os.path.join(ed, f'{b.name}_{fname}_2025_v1.0.xlsx'), no)
        for kind in ev.get('hometax', []):
            write_hometax(b, kind, os.path.join(ed, f'{b.name}_홈택스_전자세금계산서_{kind}_2025_v1.0.xlsx'))
        if ev.get('payroll'):
            write_payroll(b, os.path.join(ed, f'{b.name}_급여대장_2025_v1.0.xlsx'), ev['payroll'])
        if ev.get('wh'):
            write_wh(b, os.path.join(ed, f'{b.name}_원천세신고내역_2025_v1.0.xlsx'))
        for fn in ev.get('extra', []):
            fn(b, ed)
    nlines = sum(len(e['lines']) for e in b.entries)
    rev = sum(l[2] - l[1] for e in b.entries for l in e['lines'] if b.accts[l[0]][1] == '수익' and l[0] < 900)
    summary[code] = {'상호': b.name, '업종': ind, '분개장 줄수': nlines, '전표수': len(b.entries), '매출': rev,
                     '세전이익': b.pretax(), '오류': len(b.errors), '함정': len(b.traps), '증빙': bool(ev)}
    print(code, b.name, summary[code])
    for c in (101, 103, 108, 251, 253, 254, 255, 135, 262, 261):
        print('   ', c, b.accts[c][0], f'{b.bal(c):,}')
    for c in (103, 108, 251, 253, 254):
        for p in b.partners_of(c):
            v = b.bal(c, p)
            if (b.accts[c][1] == '자산' and v < 0) or (b.accts[c][1] == '부채' and v > 0):
                print('    [음수잔액]', c, p, f'{v:,}')
with open(os.path.join(OUT, '출제기', '_summary.json'), 'w', encoding='utf-8') as f:
    json.dump(summary, f, ensure_ascii=False, indent=1)
