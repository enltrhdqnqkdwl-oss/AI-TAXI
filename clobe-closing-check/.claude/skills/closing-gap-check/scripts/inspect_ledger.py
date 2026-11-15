"""0단계 형식 확인 — 처음 보는 장부의 시트·열을 살펴보고 연결표(형식 파일) 초안을 만든다.

사용법 (윈도우·맥 같음):
    python inspect_ledger.py <장부.xlsx> <형식초안.json>

- 화면에 시트 목록, 각 시트 앞 4줄, 연결표 초안을 보여 준다.
- 이름 후보(config.json synonyms)로 연결하고, 연결 방식(일치/비슷함)을 '근거'에, 못 찾은 항목을 '찾지 못함'에 적는다.
- Claude는 '비슷함'·'찾지 못함'만 사용자에게 확인받고, 확정한 연결표를 formats/<거래처>.json으로 저장한다.
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import fail, load_config, utf8_console, write_new  # noqa: E402

for _s in (sys.stdout, sys.stderr):  # 윈도우 콘솔에서도 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")


def norm(s):
    return str(s).replace(" ", "").replace("_", "").lower()


def best(cands, names):
    """후보 이름 중 실제 이름과 가장 잘 맞는 것: 완전 일치 > 포함."""
    nn = {norm(n): n for n in names}
    for c in cands:
        if norm(c) in nn:
            return nn[norm(c)], "일치"
    for c in cands:
        for k in sorted(nn):
            if norm(c) in k:
                return nn[k], "비슷함"
    return None, None


def find_header_row(raw, cands_all):
    """맨 위 10줄 중 열 이름 후보가 가장 많은 줄을 머리글로 본다."""
    import pandas as pd
    best_row, best_hit = 0, -1
    for i in range(min(10, len(raw))):
        row = [norm(x) for x in raw.iloc[i].tolist() if pd.notna(x)]
        hit = sum(1 for c in cands_all if norm(c) in row)
        if hit > best_hit:
            best_row, best_hit = i, hit
    return best_row


def main():
    utf8_console()
    if len(sys.argv) != 3:
        fail("사용법: python inspect_ledger.py <장부.xlsx> <형식초안.json>")
    import pandas as pd
    ledger, out = sys.argv[1], sys.argv[2]
    if Path(out).exists():
        fail(f"[덮어쓰기 금지] '{out}'가 이미 있습니다. 다른 이름으로 다시 실행하세요.")
    syn = load_config()["synonyms"]
    try:
        xl = pd.ExcelFile(ledger)
    except (FileNotFoundError, ValueError) as e:
        fail(f"[형식 오류] 장부를 열 수 없습니다: {ledger} ({e})")
    print(f"시트 {len(xl.sheet_names)}개: {xl.sheet_names}\n")
    prop = {"sheets": {}, "journal_columns": {}, "balance_columns": {}, "header_rows": {}, "근거": {}, "찾지 못함": []}
    for role, cands in syn["sheets"].items():
        name, how = best(cands, xl.sheet_names)
        if name:
            prop["sheets"][role] = name
            prop["근거"][f"시트:{role}"] = how
        else:
            prop["찾지 못함"].append(f"시트:{role}")
    for sh in xl.sheet_names:
        raw = pd.read_excel(xl, sh, header=None, nrows=15)
        print(f"== 시트 '{sh}' ({raw.shape[0]}줄 이상, {raw.shape[1]}열)")
        print(raw.head(4).to_string(index=False, header=False, max_colwidth=18))
        print()
    for role, key in (("journal", "journal_columns"), ("balances", "balance_columns")):
        sh = prop["sheets"].get(role)
        if not sh:
            continue
        cands_all = [c for v in syn[key].values() for c in v]
        hr = find_header_row(pd.read_excel(xl, sh, header=None, nrows=15), cands_all)
        prop["header_rows"][role] = hr
        cols = [str(c) for c in pd.read_excel(xl, sh, header=hr, nrows=0).columns]
        used = set()
        for field, cands in syn[key].items():
            name, how = best(cands, [c for c in cols if c not in used])
            if name:
                prop[key][field] = name
                prop["근거"][f"{role}:{field}"] = how
                used.add(name)
            else:
                prop["찾지 못함"].append(f"{role}:{field}")
    write_new(out, json.dumps(prop, ensure_ascii=False, indent=2))
    print("== 연결표 초안")
    print(json.dumps({k: prop[k] for k in ("sheets", "journal_columns", "balance_columns", "header_rows")}, ensure_ascii=False, indent=1))
    unsure = [k for k, v in prop["근거"].items() if v == "비슷함"]
    if unsure:
        print("사용자 확인 필요(비슷함):", unsure)
    if prop["찾지 못함"]:
        print("찾지 못함:", prop["찾지 못함"])
    print(f"\n저장: {out}  (사용자 확인 후 formats/ 에 저장해 --format 으로 사용)")


if __name__ == "__main__":
    main()
