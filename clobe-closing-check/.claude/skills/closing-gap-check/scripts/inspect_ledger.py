"""처음 보는 장부의 형식을 살펴보고, 시트·열 연결표(형식 파일) 초안을 만든다.

사용법:
    python inspect_ledger.py <장부.xlsx> <형식초안.json>

결과:
- 화면에 시트 목록, 각 시트의 열 이름과 앞 3줄을 보여준다.
- 이름 후보(config.json의 synonyms)로 연결표를 추정해 <형식초안.json>에 저장한다.
- 찾지 못한 항목은 "찾지 못함" 목록에 넣는다.
Claude는 이 초안을 사용자에게 보여주고 확인을 받은 뒤 formats/ 폴더에 저장한다.
check_ledger.py --format <형식파일>로 점검할 때 이 연결표가 config.json 기본값을 덮어쓴다.
"""
import json
import sys
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent.parent

for _s in (sys.stdout, sys.stderr):  # 윈도우 콘솔에서도 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")


def norm(s):
    return str(s).replace(" ", "").replace("_", "").lower()


def best(cands, names):
    """후보 이름 목록에서 실제 이름과 가장 잘 맞는 것을 고른다: 완전일치 > 포함."""
    nn = {norm(n): n for n in names}
    for c in cands:
        if norm(c) in nn:
            return nn[norm(c)], "일치"
    for c in cands:
        for k, n in nn.items():
            if norm(c) in k:
                return n, "비슷함"
    return None, None


def find_header_row(df_raw, cands_all):
    """시트 맨 위 10줄 중 열 이름 후보가 가장 많이 있는 줄을 머리글로 본다."""
    best_row, best_hit = 0, -1
    for i in range(min(10, len(df_raw))):
        row = [norm(x) for x in df_raw.iloc[i].tolist() if pd.notna(x)]
        hit = sum(1 for c in cands_all if norm(c) in row)
        if hit > best_hit:
            best_row, best_hit = i, hit
    return best_row


def main():
    ledger, out = sys.argv[1], sys.argv[2]
    cfg = json.loads((HERE / "config.json").read_text(encoding="utf-8"))
    syn = cfg["synonyms"]
    xl = pd.ExcelFile(ledger)
    print(f"시트 {len(xl.sheet_names)}개: {xl.sheet_names}\n")

    proposal = {"sheets": {}, "journal_columns": {}, "balance_columns": {}, "header_rows": {},
                "근거": {}, "찾지 못함": []}

    for role, cands in syn["sheets"].items():
        name, how = best(cands, xl.sheet_names)
        if name:
            proposal["sheets"][role] = name
            proposal["근거"][f"시트:{role}"] = how
        else:
            proposal["찾지 못함"].append(f"시트:{role}")

    for sh in xl.sheet_names:
        raw = pd.read_excel(xl, sh, header=None, nrows=15)
        print(f"== 시트 '{sh}' ({raw.shape[0]}줄 이상, {raw.shape[1]}열)")
        print(raw.head(4).to_string(index=False, header=False, max_colwidth=18))
        print()

    for role, key in (("journal", "journal_columns"), ("balances", "balance_columns")):
        sh = proposal["sheets"].get(role)
        if not sh:
            continue
        cands_all = [c for v in syn[key].values() for c in v]
        raw = pd.read_excel(xl, sh, header=None, nrows=15)
        hr = find_header_row(raw, cands_all)
        proposal["header_rows"][role] = hr
        cols = [str(c) for c in pd.read_excel(xl, sh, header=hr, nrows=0).columns]
        used = set()
        for field, cands in syn[key].items():
            name, how = best(cands, [c for c in cols if c not in used])
            if name:
                proposal[key][field] = name
                proposal["근거"][f"{role}:{field}"] = how
                used.add(name)
            else:
                proposal["찾지 못함"].append(f"{role}:{field}")

    Path(out).write_text(json.dumps(proposal, ensure_ascii=False, indent=2), encoding="utf-8")
    print("== 연결표 초안")
    print(json.dumps({k: proposal[k] for k in ("sheets", "journal_columns", "balance_columns", "header_rows")},
                     ensure_ascii=False, indent=1))
    if proposal["찾지 못함"]:
        print("찾지 못함:", proposal["찾지 못함"])
    print(f"\n저장: {out}  (사용자 확인 후 formats/ 에 저장해 --format 으로 사용)")


if __name__ == "__main__":
    main()
