"""1단계 규칙 점검 — 판단 기준 v4.0의 13개 기준(B-1~B-10, A-1~A-3)으로 장부를 점검해 '후보 목록' JSON을 만든다.

사용법 (윈도우·맥 같음):
    python check_ledger.py <장부.xlsx> <점검후보.json> [--format <형식파일.json>] [--company-info <회사정보.json>] [--config <config.json>]

- 금액 계산은 모두 이 스크립트(rules.py)가 한다. Claude는 숫자를 직접 계산하지 않는다.
- 기준값은 config.json, 근거 문구와 확인 상태는 references/citations.json에서만 읽는다.
- 정보가 없어 점검하지 못한 기준은 '점검하지 못한 기준'에 이유와 함께 남긴다(오류 없음과 구분).
- 결과 순서는 항상 같다: 기준 순서 → 위치 → 근거 데이터. 같은 이름 결과 파일이 있으면 덮어쓰지 않는다.
"""
import argparse
import json
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import VERSION, fail, load_citations, load_config, load_ledger, pick, read_json, utf8_console, write_new  # noqa: E402
from rules import CRITERIA_ORDER, OUT_OF_SCOPE, RULES, Context  # noqa: E402


def run(ledger, cfg, company_info=None):
    skipped, notes = [], []
    j, b, comp = load_ledger(ledger, cfg, skipped, notes)
    if company_info:
        comp.update(company_info)
        notes.append("장부 밖에서 받은 회사 정보를 사용함: " + ", ".join(f"{k}={v}" for k, v in sorted(company_info.items())))
    c = Context(j, b, comp, cfg, load_citations())
    c.skipped, c.notes = skipped, notes
    c.prepare(pick(comp, cfg["company_keys"]["closing_date"]))
    for rule in RULES:
        rule(c)
    rank = {k: i for i, k in enumerate(CRITERIA_ORDER)}
    c.findings.sort(key=lambda f: (rank[f["기준"]], str(f["위치"]), str(f["근거 데이터"])))
    for i, f in enumerate(c.findings, 1):
        f["번호"] = f"F-{i:02d}"
    c.exceptions.sort(key=lambda x: (rank.get(x["기준"], 99), x["내용"]))
    return {
        "판단 기준 버전": VERSION, "장부": str(ledger), "결산일": f"{c.cdate:%Y-%m-%d}",
        "전표 줄 수": int(len(j)), "계정 수": int(len(c.all_acc)),
        "후보": c.findings, "정상으로 본 예외": c.exceptions,
        "점검하지 못한 기준": c.skipped + OUT_OF_SCOPE, "데이터 참고사항": c.notes,
    }


def main():
    utf8_console()
    ap = argparse.ArgumentParser(description="결산 장부 규칙 점검 (판단 기준 v" + VERSION + ")")
    ap.add_argument("ledger")
    ap.add_argument("out")
    ap.add_argument("--format", default=None, help="inspect_ledger.py로 만든 형식 파일")
    ap.add_argument("--config", default=None, help="기본: 스킬 폴더의 config.json")
    ap.add_argument("--company-info", default=None,
                    help='장부에 없는 회사 정보 JSON. 예: {"퇴직연금 유형": "DC형", "대표이사": "홍길동", "결산일": "2026-12-31"}')
    a = ap.parse_args()
    if Path(a.out).exists():
        fail(f"[덮어쓰기 금지] '{a.out}'가 이미 있습니다. 다른 이름으로 다시 실행하세요.")
    cfg = load_config(a.config, a.format)
    info = read_json(a.company_info) if a.company_info else None
    res = run(a.ledger, cfg, info)
    write_new(a.out, json.dumps(res, ensure_ascii=False, indent=2, default=str))
    cnt = Counter(f["기준"] for f in res["후보"])
    print(f"후보 {len(res['후보'])}건 {dict(sorted(cnt.items(), key=lambda kv: CRITERIA_ORDER.index(kv[0])))} / "
          f"예외 {len(res['정상으로 본 예외'])}건 / 점검 못 함 {len(res['점검하지 못한 기준'])}건 / 참고 {len(res['데이터 참고사항'])}건")
    print(f"저장: {a.out}")


if __name__ == "__main__":
    main()
