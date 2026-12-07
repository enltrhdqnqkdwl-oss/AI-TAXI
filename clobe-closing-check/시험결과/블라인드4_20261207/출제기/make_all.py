# -*- coding: utf-8 -*-
"""E01~E05 장부·증빙·정답지 일괄 생성 + 정답지 요약 작성."""
import os, importlib
from engine import ROOT


def main():
    lines = ["# 블라인드4 정답지 요약 (v1.0, 2026-12-07)", "",
             "각 회사 세부 정답(위치·수정분개)은 `정답지/E0x_정답지_v1.0.json` 참조.", ""]
    total_e = total_t = 0
    for code in ["e01", "e02", "e03", "e04", "e05"]:
        mod = importlib.import_module(f"gen_{code}")
        ans, b = mod.build()
        total_e += len(ans["오류"])
        total_t += len(ans["함정"])
        ev = "있음(" + ", ".join(b.evidence.values()) + ")" if b.evidence else "없음(장부만)"
        lines += [f"## {ans['회사코드']} {ans['상호']} — {ans['업종']}", "",
                  f"- 전표 {len(b.vouchers):,}건 / 분개 {sum(len(v['lines']) for v in b.vouchers):,}줄, 증빙 {ev}",
                  f"- 오류 {len(ans['오류'])}건, 함정 {len(ans['함정'])}건", "",
                  "| id | 범주 | 유형 | 금액 | 발견 자료 | 중요도 |", "|---|---|---|---:|---|---|"]
        for e in ans["오류"]:
            lines.append(f"| {e['id']} | {e['범주']} | {e['유형']} | {e['금액']:,} | {e['발견에 필요한 자료']} | {e['실무 중요도']} |")
        lines += ["", "| id | 위치 | 겉모습 |", "|---|---|---|"]
        for t in ans["함정"]:
            lines.append(f"| {t['id']} | {t['위치']} | {t['겉모습']} |")
        lines.append("")
        print(code, "done", len(ans["오류"]), len(ans["함정"]))
    lines.insert(4, f"합계: 오류 {total_e}건, 함정 {total_t}건 (5개사)\n")
    with open(os.path.join(ROOT, "정답지", "블라인드4_정답지_요약_v1.0.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


if __name__ == "__main__":
    main()
