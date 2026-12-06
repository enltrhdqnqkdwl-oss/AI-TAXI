# -*- coding: utf-8 -*-
"""출제자 점검용: 시산표·거래처 잔액·최저 예금잔액 출력. python diag.py D01"""
import importlib
import os
import sys
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

code = sys.argv[1]
r = importlib.import_module(code.lower()).build()
b = r['book']
tb = defaultdict(int)
pb = defaultdict(int)
for c, p, dr, cr in b.opening:
    tb[c] += dr - cr
    pb[(c, p)] += dr - cr
for v in b.v:
    for c, dr, cr, p, m in v['lines']:
        tb[c] += dr - cr
        pb[(c, p)] += dr - cr
for c in sorted(tb):
    print(f"{c} {b.accmap[c][0]:<12} {tb[c]:>18,}")
print('sum', sum(tb.values()))
print('--- partner balances (108,251,253,259,262,232,134)')
for (c, p), v in sorted(pb.items(), key=lambda x: (x[0][0], str(x[0][1]))):
    if c in (108, 251, 253, 259, 262, 232, 134, 293, 106) and v != 0:
        print(c, p, f"{v:,}")
run = defaultdict(int)
for c, p, dr, cr in b.opening:
    if c in (103, 106, 101):
        run[(c, p)] += dr - cr
low = dict(run)
for v in sorted(b.v, key=lambda x: (x['date'], x['seq'])):
    for c, dr, cr, p, m in v['lines']:
        if c in (103, 106, 101):
            run[(c, p)] += dr - cr
            low[(c, p)] = min(low.get((c, p), 0), run[(c, p)])
print('low cash', {k: f"{v:,}" for k, v in low.items()})
rev = sum(-tb[c] for c in tb if b.accmap[c][1] == '수익')
print('revenue', f"{rev:,}", 'NI', f"{b.pl_profit():,}")
