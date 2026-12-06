# -*- coding: utf-8 -*-
"""블라인드3 시험지 생성: python build.py <출력폴더> [D01 D02 ...]"""
import importlib
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


def fmt_obj(b, o):
    if isinstance(o, str):
        return b.fmt(o)
    if isinstance(o, dict):
        return {k: fmt_obj(b, v) for k, v in o.items()}
    if isinstance(o, list):
        return [fmt_obj(b, v) for v in o]
    return o


def main():
    out = sys.argv[1]
    codes = sys.argv[2:] or ['D01', 'D02', 'D03', 'D04', 'D05']
    summary = []
    for code in codes:
        mod = importlib.import_module(code.lower())
        r = mod.build()
        b = r['book']
        d = os.path.join(out, '장부', code)
        os.makedirs(d, exist_ok=True)
        b.write_xlsx(os.path.join(d, f"{b.short}_분개장_2025_v1.0.xlsx"))
        with open(os.path.join(d, f"{b.short}_회사정보_v1.0.json"), 'w', encoding='utf-8') as f:
            json.dump(r['info'], f, ensure_ascii=False, indent=2)
        if r.get('evidence'):
            r['evidence'](b, os.path.join(d, '증빙'))
        key = {"회사코드": code, "상호": b.name, "업종": r['industry'],
               "오류": sorted(fmt_obj(b, r['errors']), key=lambda e: e['id']),
               "함정": sorted(fmt_obj(b, r['traps']), key=lambda e: e['id'])}
        os.makedirs(os.path.join(out, '정답지'), exist_ok=True)
        with open(os.path.join(out, '정답지', f"{code}_정답지_v1.0.json"), 'w', encoding='utf-8') as f:
            json.dump(key, f, ensure_ascii=False, indent=2)
        prof = b.pl_profit()
        summary.append((code, b.name, r['industry'], len(r['errors']), len(r['traps']), b.line_count(), len(b.v),
                        bool(r.get('evidence')), prof))
        print(code, b.name, 'lines', b.line_count(), 'vouchers', len(b.v), 'E', len(r['errors']), 'T', len(r['traps']),
              'NI', f"{prof:,}")
    with open(os.path.join(out, '출제기', '_build_summary.json') if os.path.isdir(os.path.join(out, '출제기'))
              else os.path.join(out, '_build_summary.json'), 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=1, default=str)


if __name__ == '__main__':
    main()
