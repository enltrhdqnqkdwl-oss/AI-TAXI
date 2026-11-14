"""공통 도구: 콘솔 UTF-8, 설정·근거 읽기, 장부 읽기, 결과 파일 저장(덮어쓰기 금지).

윈도우·맥 공통. 경로는 pathlib로만 다루고, 파일은 모두 UTF-8로 읽고 쓴다.
"""
import json
import sys
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
VERSION = "4.0"


def utf8_console():
    """윈도우 콘솔(cp949)에서도 한글 출력이 깨지지 않게 한다."""
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def fail(msg):
    """파이썬 오류 추적 대신 한국어 안내를 보여 주고 종료(종료 코드 1)."""
    print(msg, file=sys.stderr)
    sys.exit(1)


def read_json(path):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except FileNotFoundError:
        fail(f"[파일 없음] {path}")
    except json.JSONDecodeError as e:
        fail(f"[JSON 오류] {path}: {e}")


def write_new(path, text):
    """결과 파일은 새로 만든다. 같은 이름이 있으면 덮어쓰지 않고 멈춘다."""
    p = Path(path)
    if p.exists():
        fail(f"[덮어쓰기 금지] '{p}'가 이미 있습니다. 다른 이름(예: 버전을 올린 이름)으로 다시 실행하세요.")
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text, encoding="utf-8")


def load_config(cfg_path=None, fmt_path=None):
    cfg = read_json(cfg_path or SKILL_DIR / "config.json")
    cfg.setdefault("header_rows", {})
    if fmt_path:
        fmt = read_json(fmt_path)
        for k in ("sheets", "journal_columns", "balance_columns", "header_rows"):
            if k in fmt:
                cfg[k] = {**cfg.get(k, {}), **fmt[k]}
        if "company_keys" in fmt:
            cfg["company_keys"].update(fmt["company_keys"])
    return cfg


def threshold(cfg, key):
    """config.json thresholds의 값. {"value": …} 형식과 숫자만 적은 예전 형식을 모두 읽는다."""
    t = cfg.get("thresholds", {})
    if key not in t:
        fail(f"[설정 오류] config.json thresholds에 '{key}'가 없습니다. 기준값은 코드가 아니라 config.json에 둡니다.")
    v = t[key]
    return v["value"] if isinstance(v, dict) else v


def load_citations():
    return read_json(SKILL_DIR / "references" / "citations.json")


def cite_text(items):
    """근거 목록 → '문구 [상태]; 문구 [상태]'"""
    return "; ".join(f"{x['text']} [{x['status']}]" for x in items)


def load_ledger(ledger, cfg, skipped, notes):
    """장부 엑셀 → (전표 DataFrame, 잔액 DataFrame 또는 None, 회사 정보 dict)."""
    import pandas as pd
    sh, jc, bc, hr = cfg["sheets"], cfg["journal_columns"], cfg["balance_columns"], cfg["header_rows"]
    try:
        xl = pd.ExcelFile(ledger)
    except FileNotFoundError:
        fail(f"[파일 없음] 장부 파일을 찾지 못했습니다: {ledger}")
    except ValueError as e:
        fail(f"[형식 오류] 엑셀 파일로 읽을 수 없습니다: {ledger} ({e})")
    if sh["journal"] not in xl.sheet_names:
        fail(f"[형식 오류] 전표 시트 '{sh['journal']}'가 없습니다. 장부 시트: {xl.sheet_names}. "
             "inspect_ledger.py로 형식 파일을 만들어 --format 으로 지정하세요.")

    j = pd.read_excel(xl, sh["journal"], header=hr.get("journal", 0))
    lack = [jc[k] for k in ("date", "account", "debit", "credit") if jc.get(k) not in j.columns]
    if lack:
        fail(f"[형식 오류] 전표 시트에 필수 열이 없습니다: {lack}. 실제 열: {[str(c) for c in j.columns]}")
    j = j.rename(columns={v: k for k, v in jc.items() if v in j.columns})
    for opt in ("voucher", "partner", "memo"):
        if opt not in j.columns:
            j[opt] = ""
            skipped.append({"기준": "A-1" if opt == "partner" else "참고",
                            "이유": f"전표에 '{jc.get(opt, opt)}' 열이 없어 이 정보 없이 점검함"})
    j = j[j["account"].notna()].copy()
    j["date"] = pd.to_datetime(j["date"], errors="coerce")
    bad_dates = int(j["date"].isna().sum())
    j = j[j["date"].notna()].copy()
    if bad_dates:
        notes.append(f"날짜를 읽을 수 없는 전표 줄 {bad_dates}개를 제외함")
    for c in ("debit", "credit"):
        raw = j[c]
        num = pd.to_numeric(raw, errors="coerce")
        bad = int((num.isna() & raw.notna() & (raw.astype(str).str.strip() != "")).sum())
        if bad:
            notes.append(f"'{jc[c]}' 열에서 숫자로 읽을 수 없는 금액 {bad}칸을 0으로 봄 — 장부 원본 확인 필요")
        j[c] = num.fillna(0)
    for c in ("partner", "memo", "voucher"):
        j[c] = j[c].fillna("").astype(str)
    j["account"] = j["account"].astype(str).str.strip()
    if j.empty:
        fail("[형식 오류] 전표 시트에 읽을 수 있는 전표가 한 줄도 없습니다(날짜·계정과목이 있는 줄 0개). 장부 내용을 확인하세요.")
    j = j.sort_values(["date", "voucher", "account"], kind="mergesort").reset_index(drop=True)

    b = None
    if sh.get("balances") in xl.sheet_names:
        b = pd.read_excel(xl, sh["balances"], header=hr.get("balances", 0))
        lack = [v for v in bc.values() if v not in b.columns]
        if lack:
            skipped.append({"기준": "잔액 기반 점검", "이유": f"계정별 잔액 시트에 열이 없음: {lack}"})
            b = None
        else:
            b = b.rename(columns={v: k for k, v in bc.items()})
            b = b[b["account"].notna()].copy()
            for c in ("opening", "closing"):
                b[c] = pd.to_numeric(b[c], errors="coerce").fillna(0)
            b["account"] = b["account"].astype(str).str.strip()
            b["nature"] = b["nature"].fillna("").astype(str).str.strip()
    else:
        skipped.append({"기준": "B-1, B-4①, B-5②, B-6, A-3 및 잔액 조건",
                        "이유": "계정별 잔액(기초·기말) 시트가 없어 잔액 기반 점검을 하지 못함"})

    comp = {}
    if sh.get("company") in xl.sheet_names:
        c = pd.read_excel(xl, sh["company"], header=None)
        for _, row in c.iterrows():
            if len(row) >= 2 and pd.notna(row.iloc[0]):
                comp[str(row.iloc[0]).strip()] = row.iloc[1]
    return j, b, comp


def pick(comp, keys):
    import pandas as pd
    for k in keys if isinstance(keys, list) else [keys]:
        if k in comp and pd.notna(comp[k]) and str(comp[k]).strip():
            return comp[k]
    return None
