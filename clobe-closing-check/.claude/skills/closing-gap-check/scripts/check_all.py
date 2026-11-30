"""규칙 점검 전체(스킬 v4.4 후보): check_ledger.py를 그대로 돌린 뒤 check_sector.py(건설·임대 업종 점검과 공통 보강)를 덧붙인다.

check_ledger.py와 인자가 같다. check_ledger.py에 직접 연결하기 전까지 이 파일로 실행한다.
사용: python check_all.py 장부.xlsx 점검후보.json [--format ...] [--company-info ...] [--stage "결산 전"] [--evidence-dir 폴더] [--as-of YYYY-MM-DD] [--industry ...]
"""
import argparse
import json
import sys
from collections import defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import check_ledger as CL  # noqa: E402
from check_sector import run_sector  # noqa: E402


def main():
    CL.main()   # 같은 sys.argv로 기존 점검(후보 JSON 저장)
    ap = argparse.ArgumentParser(add_help=False)
    ap.add_argument("ledger")
    ap.add_argument("out")
    for o in ("--format", "--config", "--company-info", "--industry", "--stage", "--evidence-dir", "--as-of"):
        ap.add_argument(o, default=None)
    a, _ = ap.parse_known_args()
    fmt = a.format or CL.detect_format(a.ledger)
    cfg = CL.merged_config(a.config or str(HERE.parent / "config.json"), fmt)
    info = CL.load_company_info(a.company_info, a.ledger) if a.company_info else None
    if a.stage:
        info = dict(info or {}, **{"결산 단계": a.stage})
    if a.industry:
        info = dict(info or {}, **{"업종": a.industry})
    res = json.loads(Path(a.out).read_text(encoding="utf-8"))
    c, n, s, ok, meta = run_sector(CL.LAST_JOURNAL, CL.LAST_STATE, cfg, res.get("결산 단계") == "결산 전", a.ledger, a.evidence_dir, info or {}, res)
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    res.update(meta)
    for i, f in enumerate(res["후보"], 1):
        f["번호"] = f"F-{i:02d}"
    Path(a.out).write_text(json.dumps(res, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    cnt = defaultdict(int)
    for f in res["후보"]:
        cnt[f["기준"]] += 1
    print(f"[v4.4 보강 포함] 후보 {len(res['후보'])}건 {dict(cnt)} / 예외 {len(res['정상으로 본 예외'])}건 / "
          f"점검 못 함 {len(res['점검하지 못한 기준'])}건 / 참고 {len(res['데이터 참고사항'])}건")


if __name__ == "__main__":
    main()
