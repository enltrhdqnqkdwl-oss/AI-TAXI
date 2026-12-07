"""결산 장부 규칙 점검 스크립트.

사용법:
    python check_ledger.py <장부.xlsx> <결과.json> [--format <형식파일.json>] [--company-info <회사정보.json>] [--config <config.json>]

<결과.json>은 중간 결과라 같은 이름이 있으면 새로 덮어쓴다(원본 장부·보고서는 덮어쓰지 않는다).

판단 기준 v3.8의 13개 기준(결산정리 누락 B-1~B-10, 기록 오류 A-1~A-3)과 증빙 대조(원천세 신고자료 W-1~W-3, 인건비 E-1·E-2 — 증빙 폴더를 줄 때)을 데이터 조건으로 점검해
(스킬 v3.5: 위하고처럼 기초잔액만 있는 장부 읽기, 회사 정보 '결산 단계: 결산 전'이면 결산 때 할 일을 '결산정리 필요'로 표시)
'후보 목록'을 JSON으로 저장한다. 기준 전문은 references/criteria.md, 변경 이력은 CHANGELOG.md. 최종 판단(예외 확인, 설명, 수정분개)은
SKILL.md 절차에 따라 Claude가 이 결과를 검토해서 한다.
금액 계산은 모두 이 스크립트가 하고, Claude는 숫자를 직접 계산하지 않는다.

정보가 없어 점검하지 못한 기준은 '점검하지 못한 기준'에 이유와 함께 남긴다.
(조용히 건너뛰면 '오류 없음'으로 오해받기 때문)
"""
import argparse
import json
import re
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent.parent

# 윈도우 콘솔(cp949)에서도 한글 출력이 깨지지 않게 한다.
for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

# 근거 상태 표시: [확인 날짜 출처] = 원문 대조 끝 / [원문 미확인] = 대조 못 함 / [규정 없음] = 직접 규정을 찾지 못함
OK_W = "[확인 2026-11-14 회계위키]"
OK_L13 = "[확인 2026-11-13 국가법령정보센터]"
OK_L14 = "[확인 2026-11-14 세법DB]"
OK_L15 = "[확인 2026-11-15 세법DB]"
OK_W15 = "[확인 2026-11-15 회계위키]"
OK_L19 = "[확인 2026-11-19 세법DB]"
# 발생기준: 일반기업회계기준의 재무회계개념체계 원문은 회계위키에 없어 미확인. 같은 원칙을 적은 K-IFRS 개념체계 1.17을 참고로 함께 적는다.
ACCRUAL = ("재무회계개념체계(발생기준) [원문 미확인] / 참고: K-IFRS 재무보고를 위한 개념체계 문단 1.17"
           f"(현금 수취·지급 기간과 달라도 영향이 발생한 기간에 인식) {OK_W15}")
LAW = {
    "B-1": (f"일반기업회계기준 제10장 문단 10.32, 10.34 {OK_W} / 중소기업은 내용연수·잔존가치를 법인세법 등에 따를 수 있음: 31.10 {OK_W}",
            f"법인세법 제23조 제1항(결산조정) {OK_L13}", "(차) 감가상각비 / (대) 감가상각누계액"),
    "B-2": (ACCRUAL, f"법인세법 제40조 제1항 {OK_L13}, 시행령 제71조 제1항(임대료) {OK_L13}",
            "(차) 해당 비용 / (대) 미지급비용"),
    "B-3": (ACCRUAL, f"법인세법 제40조 제1항 {OK_L13}, 제43조(기업회계기준 적용) {OK_L19} / 보험료 미경과분을 직접 정한 법·시행령·시행규칙 조문 [규정 없음 — 2026-11-19 세법DB 검색]",
            "(차) 선급비용 / (대) 해당 비용(미경과분)"),
    "B-4": (f"일반기업회계기준 제6장 문단 6.17의2(대손추산액을 대손충당금으로 설정) {OK_W}",
            f"법인세법 제34조 제1항(결산조정) {OK_L13}", "(차) 대손상각비 / (대) 대손충당금"),
    "B-5": (f"일반기업회계기준 제21장 문단 21.8 {OK_W} (DC형은 충당부채 대신 기여금을 비용: 21.6, 21.7 {OK_W})",
            f"법인세법 제33조 제1항(결산조정) {OK_L13}", "(차) 퇴직급여 / (대) 퇴직급여충당부채"),
    "B-6": ("가지급금·가수금 정리를 직접 정한 일반기업회계기준 문단 [규정 없음]",
            f"법인세법 제28조 제1항 제4호 나목, 제52조, 시행령 제88조 제1항 제6호, 제89조 제3항 {OK_L13}",
            "실제 내용(대여금·선급금·미지급금 등) 계정으로 대체"),
    "A-1": ("중복 입력을 직접 정한 회계기준 문단 [규정 없음]", "이중 계상 시 과다 손금 — 직접 조문 [규정 없음]", "중복 전표 취소"),
    "A-2": (f"일반기업회계기준 제10장 문단 10.14, 10.16 {OK_W}",
            f"법인세법 시행령 제31조 제3항 제1호 {OK_L13} / 법인세법 제25조 {OK_L13}", "자산 계정 또는 기업업무추진비로 재분류"),
    "A-3": (f"일반기업회계기준 제2장 문단 2.41~2.43(참고) {OK_W}", "관련 세법 조문 [규정 없음]", "반대로 입력한 전표를 찾아 수정"),
    "B-7": (f"일반기업회계기준 제7장 문단 7.20(재고자산은 판매해 수익을 인식한 기간에 매출원가로 인식) {OK_W}",
            f"법인세법 시행령 제19조 제1호(판매한 상품 또는 제품에 대한 원료의 매입가액과 그 부대비용은 손비) {OK_L19}, 법인세법 제40조 제1항(귀속 사업연도) {OK_L13}",
            "(차) 상품매출원가 / (대) 상품 — 금액은 기말 재고 실사 후 확정"),
    "B-8": (f"일반기업회계기준 제22장 문단 22.7(미납 법인세부담액은 당기법인세부채), 22.46(당기법인세부담액은 법인세비용에 반영) {OK_W} / "
            f"중소기업은 법인세비용을 법령상 납부할 금액으로 할 수 있음: 31.12 {OK_W}",
            f"법인세법 제21조 제1호(법인세는 손금불산입 — 세무조정에서 가산) {OK_L14}",
            "(차) 법인세비용 / (대) 미지급법인세 — 금액은 세무조정 후 산출세액으로 확정"),
    "B-9": (f"일반기업회계기준 제2장 문단 2.42(법적 상계권리가 있고 순액 결제하면 상계 표시) {OK_W}",
            f"부가가치세법 제5조 제1항(제2기 7.1.~12.31.), 제37조 제2항(납부세액 = 매출세액 - 매입세액), 제48조(예정신고), "
            f"제49조(확정신고: 과세기간 끝난 후 25일 이내) {OK_L14}",
            "(차) 부가세예수금 / (대) 부가세대급금, 미지급세금(또는 미수금) — 신고서 금액과 대조"),
    "B-10": (f"일반기업회계기준 제23장 문단 23.9(화폐성 외화항목은 마감환율로 환산), 23.10(외환차이는 당기손익) {OK_W}",
             f"법인세법 시행령 제76조 제2항(일반 법인은 취득일 환율 또는 기말 환율 중 신고한 방법으로 평가 — 회계와 세무가 다를 수 있음) {OK_L14}",
             "(차) 외화 계정 / (대) 외화환산이익 또는 (차) 외화환산손실 / (대) 외화 계정 — 기말 매매기준율로 금액 확정"),
}
LAW_B5_DC = (f"일반기업회계기준 제21장 문단 21.6(DC형은 납부할 기여금을 퇴직급여 비용으로 인식), "
             f"21.7(미납 기여금은 미지급비용, 자산 원가에 포함하는 경우는 예외) {OK_W}",
             f"법인세법 시행령 제44조의2 제3항(확정기여형 퇴직연금 부담금은 전액 손금) {OK_L14}",
             "(차) 퇴직급여 / (대) 미지급비용 (또는 보통예금, 기여금 납부분)")
LAW_B4_SHORT = (f"일반기업회계기준 제6장 문단 6.17의2(회수가 불확실한 채권은 대손추산액만큼 대손충당금 설정) {OK_W}",
                f"법인세법 제34조 제1항(결산조정) {OK_L13}",
                "(차) 대손상각비 / (대) 대손충당금 — 미회수 채권을 개별 평가해 부족분 추가 설정")
LAW_B2_INT = (ACCRUAL,
              f"법인세법 시행령 제70조 제1항 제2호(지급이자는 지급일 기준이 원칙, 결산 때 경과기간 이자를 손비로 계상하면 그 사업연도 손금) {OK_L15}",
              "(차) 이자비용 / (대) 미지급비용 — 금액은 약정 이자율·지급 주기로 경과일수만큼 계산해 확정")
LAW_B1_NEW = (LAW["B-1"][0] + f" / 감가상각은 자산이 사용가능한 때부터 시작: 10.34 {OK_W}",
              f"법인세법 제23조 제1항(결산조정) {OK_L13} / 시행령 제26조 제9항(사업연도 중 취득해 사업에 사용한 자산은 사용한 날부터 "
              f"월수로 상각, 1개월 미만은 1개월) {OK_L15}",
              "(차) 감가상각비 / (대) 감가상각누계액 — 사용 시작일부터 결산일까지 월할 계산")
MONTH_RANGE = re.compile(r"(\d{1,2})\s*[~∼\-]\s*(\d{1,2})\s*월분")
MONTH_ONE = re.compile(r"(\d{1,2})\s*월분")


def covers_month(memo, m):
    """적요에 'N월분' 또는 'A~B월분'으로 결산월까지의 이자라고 적혀 있는가."""
    for a, b in MONTH_RANGE.findall(memo):
        if int(a) <= m <= int(b):
            return True
    if any(int(x) == m for x in MONTH_ONE.findall(MONTH_RANGE.sub("", memo))):
        return True
    # v4.13: '12월 대출이자'·'12월 운전자금대출 이자'처럼 '분' 없이 그 달 이자라고 적은 것도 그 달분으로 봄(블라인드 2 오탐)
    return any(int(x) == m for x in re.findall(r"(?<!\d)(\d{1,2})\s*월(?!\s*\d{1,2}\s*일)[^,(]{0,12}이자", memo))


NAME = {
    "B-1": "감가상각비 미계상", "B-2": "미지급비용 미계상", "B-3": "선급비용 기간귀속 오류",
    "B-4": "대손충당금 미설정", "B-5": "퇴직급여충당부채 미설정", "B-6": "가지급금·가수금 미정리",
    "A-1": "중복 입력", "A-2": "계정과목 분류 오류", "A-3": "비정상 잔액",
    "B-7": "재고자산·매출원가 대체 누락", "B-8": "법인세비용 미계상",
    "B-9": "부가세예수금·대급금 미정리", "B-10": "외화환산 누락",
}


# v3.5 결산 전 모드: 회사 정보의 '결산 단계'가 '결산 전'이면, 결산 때 하는 처리(B 기준 일부)는
# '누락 의심'이 아니라 '결산정리 필요'(결산 때 할 일)로 바꿔 보여준다. 기록 오류(A 기준)·가지급금(B-6)·
# 선급비용(B-3)·부가세(B-9)는 결산 전에도 같은 의미라 그대로 둔다.
STAGE_KEYS = ["결산 단계", "결산단계", "결산 상태"]
PRE_TODO = {"B-1", "B-2", "B-4", "B-5", "B-7", "B-8", "B-10"}
PRE_NAME = {
    "B-1": "감가상각비 계상", "B-2": "미지급비용 계상", "B-4": "대손충당금 설정", "B-5": "퇴직급여 계상",
    "B-7": "매출원가 대체", "B-8": "법인세비용 계상", "B-10": "외화환산",
}
PRE_VERDICT = "결산정리 필요"
LAST_JOURNAL = None   # 마지막으로 읽은 전표(check_payroll.py 인건비 대조에 넘김)


def merged_config(cfg_path, fmt_path):
    cfg = json.loads(Path(cfg_path).read_text(encoding="utf-8"))
    cfg.setdefault("header_rows", {})
    if fmt_path:
        fmt = json.loads(Path(fmt_path).read_text(encoding="utf-8"))
        for k in ("sheets", "journal_columns", "balance_columns", "account_columns", "header_rows"):
            if k in fmt:
                cfg[k] = {**cfg.get(k, {}), **fmt[k]}
        if "company_keys" in fmt:
            cfg["company_keys"].update(fmt["company_keys"])
        # v3.5: 위하고처럼 기초잔액만 있는 장부를 읽기 위한 설정(형식 파일에만 둔다)
        for k in ("balances_mode", "voucher_per_day", "nature_map", "nonop_label", "nonop_income_words"):
            if k in fmt:
                cfg[k] = fmt[k]
    return cfg


def norm_nature(label, name, cfg):
    """장부의 계정 구분 표기를 자산·부채·자본·수익·비용 중 하나로 맞춘다(v3.5)."""
    label = str(label or "").strip()
    m = cfg.get("nature_map", {})
    if label in m:
        return m[label]
    if label == cfg.get("nonop_label", "영업외"):
        return "수익" if any(w in name for w in cfg.get("nonop_income_words", ["수익", "차익", "이익"])) else "비용"
    for k in ("자산", "부채", "자본", "수익", "비용"):
        if label.startswith(k):
            return k
    return label


OPEN_BY_PARTNER = {}  # v4.11: (계정, 거래처) → 기초잔액(차변 - 대변)


def load_opening_dc(xl, cfg, skipped, notes):
    """기초잔액(차변·대변, 거래처별 여러 줄)과 계정과목 시트(구분)로 계정별 잔액 표를 만든다(v3.5).
    기말 잔액 칸이 없으므로 closing은 비워 두고 run()에서 기초+전표로 계산한다."""
    sh, hr = cfg["sheets"], cfg["header_rows"]
    # config.json 기본값(계정 성격·기초·기말 잔액 열)이 섞여 들어오므로 이 형식에서 쓰는 열만 고른다.
    bc = {k: cfg["balance_columns"][k] for k in ("account", "debit", "credit") if k in cfg["balance_columns"]}
    ac = {k: v for k, v in cfg.get("account_columns", {}).items() if k in ("account", "nature")}
    if sh.get("balances") not in xl.sheet_names or sh.get("accounts") not in xl.sheet_names:
        skipped.append({"기준": "B-1, B-4①, B-5②, B-6, A-3 및 잔액 조건",
                        "이유": "기초잔액 또는 계정과목 시트가 없어 잔액 기반 점검을 하지 못함"})
        return None
    ob = pd.read_excel(xl, sh["balances"], header=hr.get("balances", 0))
    at = pd.read_excel(xl, sh["accounts"], header=hr.get("accounts", 0))
    lack = [v for v in bc.values() if v not in ob.columns] + [v for v in ac.values() if v not in at.columns]
    if lack:
        skipped.append({"기준": "잔액 기반 점검", "이유": f"기초잔액·계정과목 시트에 열이 없음: {lack}"})
        return None
    ob = ob.rename(columns={v: k for k, v in bc.items()})
    at = at.rename(columns={v: k for k, v in ac.items()})
    at = at[at["account"].notna()].copy()
    at["account"] = at["account"].astype(str).str.strip()
    nat = {}
    for _, r in at.iterrows():
        n = norm_nature(r["nature"], r["account"], cfg)
        if r["account"] in nat and nat[r["account"]] != n:
            notes.append(f"같은 이름 계정의 구분이 서로 다름: {r['account']} ({nat[r['account']]}, {n}) — 앞의 것으로 봄")
            continue
        nat[r["account"]] = n
    ob = ob[ob["account"].notna()].copy()
    ob["account"] = ob["account"].astype(str).str.strip()
    for c in ("debit", "credit"):
        ob[c] = pd.to_numeric(ob[c], errors="coerce").fillna(0)
    net = (ob.groupby("account")["debit"].sum() - ob.groupby("account")["credit"].sum()).to_dict()
    # v4.11: 거래처별 기초잔액(차변 - 대변). 거래처 칸이 있는 장부만 — B-4 정산 채권, A-3 거래처별 반대 잔액에 씀
    OPEN_BY_PARTNER.clear()
    pc = next((c for c in ob.columns if str(c).strip() in ("거래처", "거래처명")), None)
    if pc is not None:
        for (a_, p_), v_ in (ob.assign(_p=ob[pc].fillna("").astype(str).str.strip())
                             .groupby(["account", "_p"]).apply(lambda g: g["debit"].sum() - g["credit"].sum())).items():
            OPEN_BY_PARTNER[(a_, p_)] = float(v_)
    rows = []
    for acc in sorted(set(nat) | set(net)):
        n = nat.get(acc, "")
        if acc not in nat:
            notes.append(f"기초잔액에 있지만 계정과목 시트에 없는 계정: {acc}")
        v = net.get(acc, 0)
        rows.append({"account": acc, "nature": n, "opening": v if n in ("자산", "비용") else -v, "closing": float("nan")})
    dup = at.groupby("account").size()
    dup = sorted(dup[dup > 1].index)
    if dup:
        notes.append("이름이 같은 계정이 계정코드만 달리 여러 개 있어 이름 기준으로 합쳐 점검함(제조원가·판관비 등): " + ", ".join(dup))
    notes.append("기말 잔액 칸이 없는 장부라 기말 잔액을 '기초잔액 + 당기 전표'로 계산함")
    return pd.DataFrame(rows)


def load(ledger, cfg, skipped, notes):
    sh, jc, bc, hr = cfg["sheets"], cfg["journal_columns"], cfg["balance_columns"], cfg["header_rows"]
    xl = pd.ExcelFile(ledger)
    if sh["journal"] not in xl.sheet_names:
        sys.exit(f"[형식 오류] 전표 시트 '{sh['journal']}'가 없습니다. 장부 시트: {xl.sheet_names}. "
                 f"inspect_ledger.py로 형식 파일을 만들어 --format 으로 지정하세요.")

    j = pd.read_excel(xl, sh["journal"], header=hr.get("journal", 0))
    need = ["date", "account", "debit", "credit"]
    lack = [jc[k] for k in need if jc.get(k) not in j.columns]
    if lack:
        sys.exit(f"[형식 오류] 전표 시트에 필수 열이 없습니다: {lack}. 실제 열: {list(j.columns)}")
    j = j.rename(columns={v: k for k, v in jc.items() if v in j.columns})
    for opt in ("voucher", "partner", "memo"):
        if opt not in j.columns:
            j[opt] = ""
            skipped.append({"기준": "A-1" if opt == "partner" else "참고", "이유": f"전표에 '{jc.get(opt, opt)}' 열이 없어 이 정보 없이 점검함"})
    j = j[j["account"].notna()].copy()
    j["date"] = pd.to_datetime(j["date"], errors="coerce")
    bad_dates = int(j["date"].isna().sum())
    j = j[j["date"].notna()]
    bad_nums = 0
    for c in ("debit", "credit"):
        num = pd.to_numeric(j[c], errors="coerce")
        bad_nums += int((num.isna() & j[c].notna() & (j[c].astype(str).str.strip() != "")).sum())
        j[c] = num.fillna(0)
    if bad_nums:
        skipped.append({"기준": "참고", "이유": f"차변·대변 칸 중 숫자로 읽지 못한 칸 {bad_nums}개를 0원으로 보고 점검함"})
    for c in ("partner", "memo", "voucher"):
        j[c] = j[c].fillna("").astype(str)
    j["account"] = j["account"].astype(str).str.strip()
    if cfg.get("voucher_per_day"):
        # v3.5: 위하고처럼 전표번호가 날마다 00001부터 다시 시작하면 날짜를 붙여야 한 전표로 구분된다.
        nos = [re.sub(r"\.0$", "", v.strip()) for v in j["voucher"]]
        j["voucher"] = [f"{d:%m%d}-{n.zfill(5)}" if n else "" for d, n in zip(j["date"], nos)]
        notes.append("전표번호가 날짜별 순번이라 '월일-번호'(예: 1231-50001)로 전표를 구분함")

    b = None
    if cfg.get("balances_mode") == "opening_dc":
        b = load_opening_dc(xl, cfg, skipped, notes)
    elif sh.get("balances") in xl.sheet_names:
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
        skipped.append({"기준": "B-1, B-4①, B-5②, B-6, A-3 및 잔액 조건", "이유": "계정별 잔액(기초·기말) 시트가 없어 잔액 기반 점검을 하지 못함"})

    comp = {}
    if sh.get("company") in xl.sheet_names:
        c = pd.read_excel(xl, sh["company"], header=None)
        for _, row in c.iterrows():
            if len(row) >= 2 and pd.notna(row.iloc[0]):
                comp[str(row.iloc[0]).strip()] = row.iloc[1]
    return j, b, comp, bad_dates


def pick(comp, keys):
    for k in keys if isinstance(keys, list) else [keys]:
        if k in comp and pd.notna(comp[k]) and str(comp[k]).strip():
            return comp[k]
    return None


def run(ledger, cfg, company_info=None):
    skipped, findings, exceptions, notes = [], [], [], []
    j, b, comp, bad_dates = load(ledger, cfg, skipped, notes)
    if company_info:
        comp.update(company_info)
        notes.append("장부 밖에서 받은 회사 정보를 사용함: " + ", ".join(f"{k}={v}" for k, v in company_info.items()))
    if bad_dates:
        notes.append(f"날짜를 읽을 수 없는 전표 줄 {bad_dates}개를 제외함")
    A, K, T, ck = dict(cfg["accounts"]), cfg["keywords"], cfg["thresholds"], cfg["company_keys"]

    # 계정 이름 자동 연결: 목록 이름을 포함하는 계정(예: '화재보험료' ⊃ '보험료')을 같은 묶음으로 본다.
    # 연결한 내역은 데이터 참고사항에 남겨 담당자가 확인할 수 있게 한다.
    label = {"tangible_assets": "유형자산", "prepaid_targets": "선급비용 점검 대상 비용", "recurring_expenses": "매달 발생하는 비용",
             "receivables": "매출채권", "repair_expense": "수선비", "welfare_like": "복리후생비류", "interest_expense": "이자비용",
             "suspense_payment": "가지급금", "suspense_receipt": "가수금"}
    all_names = set(j["account"]) | (set(b["account"]) if b is not None else set())
    auto = []
    # v3.9: 계정 성격을 아는 장부면 묶음과 성격이 다른 계정은 연결하지 않는다(예: '건물관리비'(비용)가 '건물'(유형자산)에 붙던 오연결)
    bnat = (dict(zip(b["account"], b["nature"].astype(str))) if b is not None and "nature" in b.columns else {})
    want_nat = {"tangible_assets": "자산", "receivables": "자산", "suspense_payment": "자산", "suspense_receipt": "부채",
                "prepaid_targets": "비용", "recurring_expenses": "비용", "repair_expense": "비용", "welfare_like": "비용",
                "interest_expense": "비용"}
    blocked = []
    for g in A.get("fuzzy_groups", []):
        listed = A[g]
        extra = sorted(a for a in all_names if a not in listed and any(n in a for n in listed)
                       and not any(x in a for x in A.get("fuzzy_exclude", [])))
        mism = [a for a in extra if bnat.get(a) and g in want_nat and bnat[a] != want_nat[g]]
        if mism:
            blocked.append(f"{label.get(g, g)} ✕ {', '.join(f'{a}({bnat[a]})' for a in mism)}")
            extra = [a for a in extra if a not in mism]
        if extra:
            A[g] = list(listed) + extra
            auto.append(f"{label.get(g, g)} ← {', '.join(extra)}")
    if auto:
        notes.append("이름이 비슷해 자동으로 점검 대상에 연결한 계정: " + " / ".join(auto)
                     + " (잘못 연결됐으면 담당자 확인 후 config.json에서 조정)")
    if blocked:
        notes.append("이름은 비슷하지만 계정 성격이 달라 연결하지 않은 계정: " + " / ".join(blocked))

    def is_contra(name):
        return any(k in name for k in A["contra_keywords"])

    mv = j.groupby("account")[["debit", "credit"]].sum()
    debit_sum, credit_sum = mv["debit"].to_dict(), mv["credit"].to_dict()

    has_bal = b is not None
    nature, opening, closing = {}, {}, {}
    if has_bal:
        nature = dict(zip(b["account"], b["nature"]))
        opening = dict(zip(b["account"], b["opening"]))
        sheet_closing = dict(zip(b["account"], b["closing"]))
        for acc in sorted(set(nature) | set(mv.index)):  # 정렬: 실행마다 결과 순서가 같도록
            nat = nature.get(acc, "")
            move = debit_sum.get(acc, 0) - credit_sum.get(acc, 0)
            dn = nat in ("자산", "비용")
            calc = opening.get(acc, 0) + (move if dn else -move)
            alt = opening.get(acc, 0) - (move if dn else -move)  # 차감계정을 반대 기준으로 적은 장부 대비
            if acc not in nature:
                notes.append(f"계정별 잔액 시트에 없는 계정이 전표에 있음: {acc}")
                closing[acc] = calc
                continue
            sc = sheet_closing.get(acc, 0)
            if pd.isna(sc):  # v3.5: 기말 잔액 칸이 없는 장부(위하고 기초잔액) → 기초+전표 계산값을 그대로 쓴다
                closing[acc] = calc
                continue
            if is_contra(acc) and abs(alt - sc) <= 0.5:
                closing[acc] = sc
            else:
                closing[acc] = calc
                if abs(calc - sc) > 0.5:
                    notes.append(f"잔액 불일치: {acc} 시트 기말 {sc:,.0f} / 기초+전표 계산 {calc:,.0f}")
        if not ck:
            pass

    tot_d, tot_c = j["debit"].sum(), j["credit"].sum()
    if abs(tot_d - tot_c) > 0.5:
        notes.append(f"전표 전체 차변 합계 {tot_d:,.0f}와 대변 합계 {tot_c:,.0f}가 다름")

    # 목록에 없지만 점검 대상과 비슷한 이름의 계정 (계정 이름 대응 누락 방지)
    listed = set()
    for k, v in A.items():
        if isinstance(v, list) and k not in ("contra_keywords", "watch_keywords"):
            listed.update(v)
    all_acc = set(mv.index) | set(nature)
    odd = sorted(a for a in all_acc if a not in listed and not is_contra(a) and A["fx_keyword"] not in a
                 and any(w in a for w in A["watch_keywords"]))
    if odd:
        notes.append("점검 목록에 없지만 점검 대상과 비슷한 이름의 계정: " + ", ".join(odd)
                     + " → config.json 계정 묶음에 넣을지 확인 필요")

    def bal(names):
        return sum(closing.get(n, 0) for n in names)

    def dsum(names):
        return sum(debit_sum.get(n, 0) for n in names)

    def add(code, verdict, where, evidence, amount=None, law=None):
        acc, tax, fix = law or LAW[code]
        findings.append({
            "기준": code, "오류 유형": NAME[code], "판정": verdict, "위치": where,
            "근거 데이터": evidence, "금액": None if amount is None else round(float(amount)),
            "회계 근거": acc, "세법 근거": tax, "바른 처리 예": fix,
        })

    cd_raw = pick(comp, ck["closing_date"])
    if cd_raw is None:
        cdate = j["date"].max()
        notes.append(f"결산일 정보가 없어 마지막 전표일({cdate:%Y-%m-%d})을 결산일로 봄")
    else:
        cdate = pd.to_datetime(cd_raw)
    accrued = bal(A["accrued_expenses"]) if has_bal else None
    cm = int(cdate.month)  # 결산 월(보통 12월). 'N월에만 없음' 판단에 쓴다.

    # B-1 감가상각비
    # 위치 표기 약속: 위치 = 수정해야 할 계정·전표. B-1은 빠진 감가상각비와 변동 없는 누계액을 한 건으로 묶는다.
    if has_bal:
        tang = [a for a in A["tangible_assets"] if closing.get(a, 0) > 0]
        stale = [acc for acc in closing
                 if A["accumulated_depreciation_keyword"] in acc and acc in opening
                 and debit_sum.get(acc, 0) == 0 and credit_sum.get(acc, 0) == 0 and opening[acc] != 0]
        no_dep = dsum(A["depreciation_expense"]) == 0
        # v3.3 예외: 기말 잔액이 있는 유형자산이 모두 기초 0원이고 결산월에만 취득했으면 사용 전일 수 있다(10.34).
        # 이때는 '누락 의심'이 아니라 '확인 필요'로 낮추고, 낮춘 이유를 정상으로 본 예외에도 남긴다.
        acq = j[j["account"].isin(tang) & (j["debit"] > 0)]
        new_only = bool(tang) and not acq.empty and all(abs(opening.get(a, 0)) < 0.5 for a in tang) \
            and set(acq["date"].dt.month) == {cm} and set(acq["date"].dt.year) == {cdate.year}
        if tang and no_dep:
            ev = f"유형자산({', '.join(tang)}) 기말 합계 {bal(tang):,.0f}원인데 감가상각비 0원"
            if stale:
                ev += f", 감가상각누계액 {len(stale)}개 계정 모두 기초와 같음(당기 상각 없음)"
            verdict, law = "누락 의심", None
            if new_only:
                # v3.4: 결산월 취득이라도 적요에 사용 시작 표시(설치·가동 등)가 있으면 '누락 의심' 그대로 둔다.
                # 표시가 없으면 '확인 필요'로 낮추되, 취득일·결산일까지 일수와 월할 상각 규정을 함께 적어 약한 판정이 묻히지 않게 한다.
                used_kw = sorted({w for w in K.get("asset_in_use", []) for m in acq["memo"] if w in m})
                first, lastd = acq["date"].min(), acq["date"].max()
                ev += (f", 유형자산 모두 결산월({cm}월) 취득(취득일 {first:%Y-%m-%d}~{lastd:%Y-%m-%d}, 결산일까지 "
                       f"{(cdate - first).days}일)")
                law = LAW_B1_NEW
                if used_kw:
                    ev += f", 취득 적요에 사용 시작 표시('{', '.join(used_kw)}') — 1개월 미만도 1개월분 상각 대상"
                else:
                    verdict = "확인 필요"
                    ev += " — 사용 시작일 확인. 사업에 사용했다면 1개월 미만도 1개월분 상각 대상(시행령 제26조 제9항)"
                    exceptions.append({"기준": "B-1", "내용": f"유형자산({', '.join(tang)}) 모두 결산월 취득, 감가상각비 0원",
                                       "정상으로 본 이유": f"감가상각은 자산이 사용가능한 때부터 시작(문단 10.34 {OK_W}). 적요에 사용 시작 표시가 없어 "
                                                       "결산일까지 사용 전일 수 있으므로 판정을 '누락 의심'에서 '확인 필요'로 낮춤(지적 사항에는 남김)"})
            add("B-1", verdict, ", ".join([A["depreciation_expense"][0]] + stale), ev, bal(tang), law=law)
        else:
            for acc in stale:
                add("B-1", "누락 의심", acc, f"감가상각누계액 기말 = 기초 ({abs(opening[acc]):,.0f}원), 당기 상각 없음")
    else:
        rows = j[j["account"].isin(A["tangible_assets"])]
        if not rows.empty and dsum(A["depreciation_expense"]) == 0:
            add("B-1", "확인 필요", "유형자산 계정", "유형자산 거래는 있는데 감가상각비 0원 (기말 잔액 정보 없음)")

    # B-2 미지급비용
    for acc in A["recurring_expenses"]:
        rows = j[(j["account"] == acc) & (j["debit"] > 0)]
        if rows.empty:
            continue
        months = set(rows["date"].dt.month)
        early = len([m for m in months if m != cm])
        if early >= T["recurring_min_months"] and cm not in months and (accrued in (None, 0)):
            avg = rows[rows["date"].dt.month != cm]["debit"].sum() / early
            tail = ", 미지급비용 0원" if accrued == 0 else " (미지급비용 잔액 정보 없음)"
            add("B-2", "누락 의심", acc, f"결산월 외 {early}개월 발생, 결산월({cm}월) 없음{tail} (월평균 {avg:,.0f}원)", avg)
    flagged_b2 = {f["위치"] for f in findings if f["기준"] == "B-2"}
    if has_bal and bal(A["borrowings"]) > 0 and accrued == 0:
        rows = j[j["account"].isin(A["interest_expense"]) & (j["debit"] > 0)]
        months = set(rows["date"].dt.month)
        n = len(months)
        # 결산월에 이자를 냈어도 그 지급이 결산월분까지의 이자인지는 따로 본다(v3.4).
        # - 결산일 당일 지급이거나 적요에 결산월분까지('12월분', '10~12월분')라고 적혀 있으면 정상으로 보고 예외에 남긴다.
        # - 그 밖에는 지급일 뒤~결산일 경과 이자가 남았을 수 있어 '확인 필요'로 올리고, 직전 지급 간격으로 경과 이자를 추정해 적는다.
        if n < 12 and cm not in months and not (set(A["interest_expense"]) & flagged_b2):
            add("B-2", "확인 필요", "이자비용",
                f"차입금 기말 {bal(A['borrowings']):,.0f}원, 이자비용 발생 {n}개월, 미지급비용 0원 (분기·연 단위 지급인지 확인)")
        elif n < 12 and cm in months and not (set(A["interest_expense"]) & flagged_b2):
            last = rows[rows["date"].dt.month == cm]["date"].max()
            gap = (cdate - last).days
            last_rows = rows[rows["date"] == last]
            last_amt = float(last_rows["debit"].sum())
            memo = " ".join(sorted(set(last_rows["memo"]) - {""}))
            prev = rows[rows["date"] < last]["date"]
            period = max((last - prev.max()).days, 1) if not prev.empty else 30
            base = f"이자비용 {n}개월만 발생, 미지급비용 0원 — 결산월 마지막 이자 지급 {last:%Y-%m-%d} {last_amt:,.0f}원"
            if gap <= 0 or covers_month(memo, cm):
                why = ("결산일 당일 지급이라 미지급 이자가 남지 않음" if gap <= 0 else
                       f"적요('{memo}')에 결산월({cm}월)분까지의 이자라고 적혀 있어 결산일까지 이자를 다 낸 것으로 봄")
                exceptions.append({"기준": "B-2", "내용": base, "정상으로 본 이유": why})
            else:
                est = last_amt * gap / period
                add("B-2", "확인 필요", "이자비용",
                    f"차입금 기말 {bal(A['borrowings']):,.0f}원, {base}, 결산일까지 {gap}일 남음. 적요('{memo or '없음'}')에 "
                    f"결산월분까지 냈다는 표시가 없음. 직전 지급 간격 {period}일 기준 경과 이자 추정 {est:,.0f}원 (추정치 — 약정서로 확정)",
                    est, law=LAW_B2_INT)
        elif n >= 12 and not (set(A["interest_expense"]) & flagged_b2):
            # v4.1: 매달 이자를 내는 차입금도 결산월 마지막 지급일 뒤~결산일 경과 이자가 남는다. 대출처(거래처)마다 본다.
            who = rows["partner"].where(rows["partner"] != "", "거래처 없음")
            for p, g in rows.groupby(who):
                g_cm = g[g["date"].dt.month == cm]
                if g["date"].dt.month.nunique() < T["recurring_min_months"] or g_cm.empty:
                    continue
                last = g_cm["date"].max()
                gap = (cdate - last).days
                last_rows = g[g["date"] == last]
                last_amt = float(last_rows["debit"].sum())
                memo = " ".join(sorted(set(last_rows["memo"]) - {""}))
                # 같은 대출처에 대출이 여럿이면 지급일이 섞이므로, 금액이 비슷한(±30%) 지급끼리 간격을 잰다
                same = g[(g["debit"] - last_amt).abs() <= 0.3 * last_amt]
                prev = same[same["date"] < last]["date"]
                period = max((last - prev.max()).days, 1) if not prev.empty else 30
                base = f"{p} 이자를 매달 냄 — 결산월 마지막 지급 {last:%Y-%m-%d} {last_amt:,.0f}원"
                if gap <= T["accrued_interest_min_days"] or covers_month(memo, cm):
                    exceptions.append({"기준": "B-2", "내용": base, "정상으로 본 이유":
                                       f"결산일까지 {gap}일만 남아 경과 이자가 작음" if gap <= T["accrued_interest_min_days"]
                                       else f"적요('{memo}')에 결산월({cm}월)분까지의 이자라고 적혀 있음"})
                    continue
                est = last_amt * gap / period
                add("B-2", "확인 필요", f"이자비용 ({p})",
                    f"차입금 기말 {bal(A['borrowings']):,.0f}원, {base}, 결산일까지 {gap}일 남음, 미지급비용 0원. "
                    f"직전 지급 간격 {period}일 기준 경과 이자 추정 {est:,.0f}원 (추정치 — 약정서로 확정)", est, law=LAW_B2_INT)

    # B-3 선급비용
    # ① 보험료·임차료 등 큰 금액(월평균 6배 이상) ② 비용 계정 적요에 다음 해 기간 표기
    # ③ 그 지출이 선급비용으로 처리되지 않음: 같은 전표에 선급비용 줄이 없고, 같은 거래처의 선급비용 차변 기록도 없음
    pat = re.compile(K["next_period_pattern"])
    pp = A["prepaid_expenses"]
    pp_vouchers = set(j[j["account"].isin(pp)]["voucher"]) - {""}
    pp_partners = set(j[j["account"].isin(pp) & (j["debit"] > 0)]["partner"]) - {""}
    # v4.11: 결산 때 '(차) 선급비용 / (대) 보험료'처럼 비용을 선급비용으로 돌린 전표가 있으면 그 비용 계정은 처리된 것(블라인드 B01·B02 오탐)
    pp_dv = set(j[j["account"].isin(pp) & (j["debit"] > 0)]["voucher"]) - {""}
    pp_adj = {}
    for _, r0 in j[j["voucher"].isin(pp_dv) & (j["credit"] > 0) & ~j["account"].isin(pp)].iterrows():
        pp_adj.setdefault(r0["account"], []).append(r0)
    expense_accts = {a for a, n in nature.items() if n == "비용"} if has_bal else set(A["prepaid_targets"])
    seen = set()
    for acc in sorted(expense_accts | set(A["prepaid_targets"])):
        rows = j[(j["account"] == acc) & (j["debit"] > 0)]
        if rows.empty:
            continue
        avg = rows["debit"].sum() / 12
        for idx, r in rows.iterrows():
            big = acc in A["prepaid_targets"] and avg > 0 and r["debit"] >= T["prepaid_multiple"] * avg
            nextp = any(int(m_.group(1)) > cdate.year and not re.search(r"(만기|상환|만료|약정)\s*[:：]?\s*$", r["memo"][max(0, m_.start() - 6):m_.start()])
                        for m_ in pat.finditer(r["memo"]))  # v3.9: '만기 2026.09.30'은 기간 표기가 아님
            # v4.1: 연 단위로 내는 보험료(자동차·화재·보증 등)는 월평균의 몇 배가 아니어도 결산일 뒤 기간분이 남는다
            # (보험료 계정에 매달 4대보험이 섞이면 월평균이 커져 배수 조건으로는 안 잡힘). 납입일부터 1년 보장으로 보고 남은 일수를 계산.
            left_days = (r["date"] + pd.DateOffset(years=1) - cdate).days
            annual = (any(w in r["memo"] for w in K.get("annual_insurance", []))
                      and not re.search(r"국민연금|건강보험|고용보험|산재보험|장기요양", r["memo"])
                      and left_days > T.get("accrued_interest_min_days", 3) and r["date"] <= cdate)
            if not (big or nextp or annual) or idx in seen:
                continue
            seen.add(idx)
            if (r["voucher"] and r["voucher"] in pp_vouchers) or (r["partner"] and r["partner"] in pp_partners):
                continue  # 선급비용으로 나눠 처리한 흔적이 있음 → 정상
            adj = [a for a in pp_adj.get(acc, []) if a["date"] >= r["date"]]
            if adj:
                a0 = adj[0]
                exceptions.append({"기준": "B-3", "내용": f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {acc}) {r['debit']:,.0f}원",
                                   "정상으로 본 이유": f"전표 {a0['voucher']}({a0['date']:%Y-%m-%d})에서 {acc} {a0['credit']:,.0f}원을 선급비용으로 대체함 "
                                                   f"('{a0['memo']}') — 대체 금액이 맞는지는 기간 계산으로 확인"})
                continue
            why = []
            if big:
                why.append(f"월평균 {avg:,.0f}원의 {r['debit'] / avg:.1f}배")
            if nextp:
                why.append("적요에 다음 해 기간 표기")
            if annual and not (big or nextp):
                why.append(f"적요 '{r['memo']}'가 1년 단위 보험료로 보임 — 납입일부터 1년 보장이면 결산일 뒤 {left_days}일분 "
                           f"미경과 추정 {r['debit'] * left_days / 365:,.0f}원(보험증권의 보장기간으로 확정)")
            tail = "선급비용 처리 기록 없음" if has_bal else "선급비용 잔액 정보 없음"
            add("B-3", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {acc})",
                f"{r['debit']:,.0f}원, " + ", ".join(why) + f", {tail}", r["debit"])

    # B-4 대손충당금
    if has_bal:
        recv = [a for a in A["receivables"] if closing.get(a, 0) > 0]
        allow = sum(abs(v) for k, v in closing.items() if A["allowance_keyword"] in k)
        if recv and allow == 0 and dsum(A["bad_debt_expense"]) == 0:
            # v3.9: 받아 둔 임대보증금 등이 매출채권보다 많으면 회수가 담보돼 설정액이 0원일 수 있어 '확인 필요'로 낮춤
            dep = sum(v for k, v in closing.items() if "보증금" in k and nature.get(k) == "부채" and v > 0)
            secured = dep >= bal(recv) > 0
            # v4.11: 카드사·PG·배달앱 정산 채권은 며칠 뒤 들어오는 돈이라 대손 위험이 거의 없다(블라인드 B05 오탐).
            # 거래처별 잔액(기초 거래처 정보가 없으면 당기 증감)으로 정산 채권을 빼고, 남는 일반 채권이 없으면 예외로 둔다.
            sp = K.get("settlement_partner", [])
            rj0 = j[j["account"].isin(recv)]
            pnet = (rj0.groupby("partner")["debit"].sum() - rj0.groupby("partner")["credit"].sum())
            for (a_, p_), v_ in OPEN_BY_PARTNER.items():
                if a_ in recv and p_:
                    pnet[p_] = pnet.get(p_, 0) + v_
            settle = float(sum(v for p_, v in pnet.items() if v > 0 and any(w in p_ for w in sp)))
            general = bal(recv) - settle
            if sp and settle > 0 and general <= 0.05 * bal(recv):
                exceptions.append({"기준": "B-4", "내용": f"매출채권 기말 {bal(recv):,.0f}원, 대손충당금 0원",
                                   "정상으로 본 이유": f"매출채권 대부분({settle:,.0f}원)이 카드사·PG·플랫폼 정산 대기 금액이라 대손 위험이 낮음 — "
                                                   "정산 지연·미입금 건이 있는지만 확인"})
                recv = []
        if recv and allow == 0 and dsum(A["bad_debt_expense"]) == 0:
            add("B-4", "확인 필요" if secured else "누락 의심", "대손충당금",
                f"매출채권({', '.join(recv)}) 기말 {bal(recv):,.0f}원, 대손충당금 0원, 대손상각비 0원"
                + (f" — 받은 보증금 {dep:,.0f}원이 매출채권보다 많아 회수가 담보됐을 수 있음(개별 회수 가능성 확인)" if secured else ""), bal(recv))
    if (j["partner"] != "").any():
        rj = j[j["account"].isin(A["receivables"])]
        stale_total = 0
        for p, g in rj.groupby("partner"):
            if not p:
                continue
            net = g["debit"].sum() - g["credit"].sum()
            if net > 0 and g["credit"].sum() == 0 and (cdate - g["date"].min()).days >= T["receivable_stale_days"]:
                stale_total += net
                add("B-4", "확인 필요", f"거래처 {p}",
                    f"매출채권 {net:,.0f}원, 기간 중 회수 기록 없음 (첫 발생 {g['date'].min():%Y-%m-%d})", net)
        # B-4③ 대손충당금 부족(v3.2): 대손충당금은 있지만, 기간 중 회수 기록이 없는 채권 합계보다 적음
        if has_bal and stale_total > 0:
            allow_bal = sum(abs(v) for k, v in closing.items() if A["allowance_keyword"] in k)
            if 0 < allow_bal < stale_total:
                add("B-4", "확인 필요", "대손충당금",
                    f"대손충당금 기말 {allow_bal:,.0f}원 < 기간 중 회수 기록 없는 매출채권 합계 {stale_total:,.0f}원 "
                    "(장기 미회수 채권의 개별 평가가 반영됐는지 확인)", stale_total, law=LAW_B4_SHORT)
    else:
        skipped.append({"기준": "B-4②", "이유": "거래처 정보가 없어 거래처별 미회수 채권을 보지 못함"})

    # B-5 퇴직급여충당부채 (DC형: 충당부채는 안 잡지만 기여금은 퇴직급여 비용으로 잡아야 함 — 문단 21.6, 21.7)
    pension = str(pick(comp, ck["pension_type"]) or "").upper()
    sal, ret = dsum(A["salary"]), dsum(A["retirement_expense"])
    rl = A["retirement_liability"]
    unchanged = all(debit_sum.get(a, 0) == 0 and credit_sum.get(a, 0) == 0 for a in rl)
    if sal > 0 and "DC" in pension:
        if ret == 0:
            add("B-5", "확인 필요", ", ".join(A["retirement_expense"]),
                f"급여 {sal:,.0f}원 지급, 퇴직연금 유형 '{pension}'인데 퇴직급여(DC 기여금) 0원",
                sal, law=LAW_B5_DC)   # v3.8: 근거 금액 = 당기 급여 합계(빈칸 대신)
        elif unchanged:
            exceptions.append({"기준": "B-5", "내용": "퇴직급여충당부채 변동 없음",
                               "정상으로 본 이유": f"퇴직연금 유형 '{pension}', 퇴직급여(기여금) {ret:,.0f}원 계상 "
                                               f"(DC형은 기여금만 비용, 충당부채 미인식: 문단 21.6 {OK_W})"})
    elif sal > 0 and ret == 0:
        if unchanged:
            add("B-5", "확인 필요", ", ".join(rl),
                f"급여 {sal:,.0f}원 지급, 퇴직급여 0원, 충당부채 변동 없음, 퇴직연금 유형 '{pension or '정보 없음'}'", sal)
            if not pension:
                skipped.append({"기준": "B-5 예외", "이유": "퇴직연금 유형 정보가 없어 DC형 예외 여부를 판단하지 못함"})
        elif all(credit_sum.get(a, 0) == 0 for a in rl) and sum(debit_sum.get(a, 0) for a in rl) > 0:
            # v3.5: 기중에 퇴직금을 충당부채에서 지급(차변)만 하고 당기 설정(대변)이 없는 경우도 설정 누락이다.
            used = sum(debit_sum.get(a, 0) for a in rl)
            add("B-5", "확인 필요", ", ".join(rl),
                f"급여 {sal:,.0f}원 지급, 퇴직급여 0원, 퇴직급여충당부채는 기중 퇴직금 지급(차변) {used:,.0f}원만 있고 "
                f"당기 설정(대변) 없음, 퇴직연금 유형 '{pension or '정보 없음'}'", sal)

    # B-6 가지급금·가수금
    ceo = str(pick(comp, ck["ceo_name"]) or "").strip()
    if not ceo:
        skipped.append({"기준": "B-6②", "이유": "대표자 이름 정보가 없어 특수관계인 여부를 적요의 '대표·주주' 같은 단어로만 판단함"})
    rp_words = K["related_party"] + ([ceo] if ceo else [])
    for acc in A["suspense_payment"] + A["suspense_receipt"]:
        if has_bal:
            amt = closing.get(acc, 0)
        else:
            amt = debit_sum.get(acc, 0) - credit_sum.get(acc, 0)
            if acc in A["suspense_receipt"]:
                amt = -amt
        if abs(amt) < 0.5:
            continue
        rows = j[j["account"] == acc]
        text = " ".join(rows["partner"].tolist() + rows["memo"].tolist())
        rp = acc in A["suspense_payment"] and any(w and w in text for w in rp_words)
        basis = "기말 잔액" if has_bal else "당기 증감(기초 잔액 정보 없음)"
        add("B-6", "세무 리스크 경고" if rp else "정리 필요", acc,
            f"{basis} {amt:,.0f}원" + (" / 상대방·적요에 특수관계인 표현 있음" if rp else ""), amt)

    # B-7 재고자산·매출원가 대체 누락: 상품·제품 매출이 있는데 매출원가가 0원
    goods_rev = sum(credit_sum.get(a, 0) - debit_sum.get(a, 0) for a in A["goods_sales"])
    if goods_rev > 0:
        cogs_amt = dsum(A["cogs"])
        if cogs_amt == 0:
            inv = [a for a in A["inventory"] if a in all_acc]
            inv_out = sum(credit_sum.get(a, 0) for a in inv)
            # 매출 종류에 맞는 매출원가 계정: 제품매출이 있으면 제품매출원가, 아니면 상품매출원가
            existing = next((a for a in A["cogs"] if a in all_acc), None)
            product = credit_sum.get("제품매출", 0) > credit_sum.get("상품매출", 0)
            cogs_name = existing or ("제품매출원가" if product else "상품매출원가")
            ev = f"상품·제품 매출 {goods_rev:,.0f}원인데 매출원가 0원"
            if inv:
                ev += f", 재고자산({', '.join(inv)}) 당기 출고(대변) {inv_out:,.0f}원"
            # v3.3: 바른 처리 예를 매출 종류·장부의 실제 계정 이름에 맞춘다(제품매출이면 제품매출원가 / 제품 또는 원재료).
            pref = ("제품", "원재료", "재공품", "상품") if product else ("상품", "제품")
            inv_name = next((a for p in pref for a in inv if p in a), inv[0] if inv else ("제품" if product else "상품"))
            acc_l, tax_l, _ = LAW["B-7"]
            add("B-7", "누락 의심", ", ".join([cogs_name] + inv), ev, goods_rev,
                law=(acc_l, tax_l, f"(차) {cogs_name} / (대) {inv_name} — 장부의 계정 이름 기준, 금액은 기말 재고 실사 후 확정"))

    # B-8 법인세비용 미계상: 법인세비용차감전이익이 있는데 법인세비용 0원
    if has_bal:
        rev = sum(credit_sum.get(a, 0) - debit_sum.get(a, 0) for a, n in nature.items() if n == "수익")
        exp = sum(debit_sum.get(a, 0) - credit_sum.get(a, 0) for a, n in nature.items()
                  if n == "비용" and a not in A["income_tax_expense"])
        pretax = rev - exp
        tax_amt = dsum(A["income_tax_expense"])
        if pretax > 0 and tax_amt == 0:
            payable = [a for a in A["income_tax_payable"] if a in all_acc]
            add("B-8", "확인 필요", ", ".join([A["income_tax_expense"][0]] + (payable or [A["income_tax_payable"][0]])),
                f"법인세비용차감전이익 {pretax:,.0f}원인데 법인세비용 0원 (이월결손금·세액감면으로 낼 세금이 없는지 확인)", pretax)
    else:
        skipped.append({"기준": "B-8", "이유": "계정 성격(수익·비용) 정보가 없어 법인세비용차감전이익을 계산하지 못함"})

    # B-9 부가세예수금·대급금 미정리
    #  ① 기말에 예수금·대급금이 상계되지 않고 둘 다 남음 → 정리 필요
    #  ② 기말 잔액이 하반기(7~12월) 발생분보다 큼 → 상반기 이전 신고분 정리 누락 의심
    out_acc = [a for a in A["vat_output"] if a in all_acc]
    in_acc = [a for a in A["vat_input"] if a in all_acc]
    if out_acc or in_acc:
        if has_bal:
            out_bal, in_bal = bal(out_acc), bal(in_acc)
        else:
            out_bal = sum(credit_sum.get(a, 0) - debit_sum.get(a, 0) for a in out_acc)
            in_bal = sum(debit_sum.get(a, 0) - credit_sum.get(a, 0) for a in in_acc)
        h2 = j["date"].dt.month >= T["vat_h2_start_month"]  # 부가가치세법 제5조 제1항: 제2기 7.1.~12.31.
        out_h2 = j[h2 & j["account"].isin(out_acc)]["credit"].sum()
        in_h2 = j[h2 & j["account"].isin(in_acc)]["debit"].sum()
        where = ", ".join(out_acc + in_acc)
        # 하반기 발생분을 '의미 있게'(vat_tolerance_ratio 넘게) 넘을 때만 상반기분 미정리로 본다.
        # 중복 전표 같은 작은 잔여 금액 때문에 판정이 바뀌지 않게 하기 위함.
        r_tol, m_tol = T["vat_tolerance_ratio"], T["vat_tolerance_min"]
        tol_o, tol_i = max(m_tol, out_h2 * r_tol), max(m_tol, in_h2 * r_tol)
        if out_bal > out_h2 + tol_o or in_bal > in_h2 + tol_i:
            parts, h2_txt = [], f"{T['vat_h2_start_month']}~12월"
            if out_bal > out_h2 + tol_o:
                parts.append(f"부가세예수금 기말 {out_bal:,.0f}원 > {h2_txt} 발생 {out_h2:,.0f}원")
            if in_bal > in_h2 + tol_i:
                parts.append(f"부가세대급금 기말 {in_bal:,.0f}원 > {h2_txt} 발생 {in_h2:,.0f}원")
            add("B-9", "누락 의심", where, ", ".join(parts) + " (상반기 이전 신고·납부분이 정리되지 않음)",
                max(out_bal, in_bal))
        elif out_bal > 0.5 and in_bal > 0.5:
            add("B-9", "정리 필요", where,
                f"기말 부가세예수금 {out_bal:,.0f}원과 부가세대급금 {in_bal:,.0f}원이 상계되지 않고 남아 있음",
                abs(out_bal - in_bal))

    # B-10 외화환산 누락: 외화 계정 잔액이 있는데 외화환산손익 기록이 없음
    fx_accts = sorted(a for a in all_acc if A["fx_keyword"] in a and a not in A["fx_gain_loss"])
    if fx_accts:
        fx_bal = {a: (closing.get(a, 0) if has_bal else debit_sum.get(a, 0) - credit_sum.get(a, 0)) for a in fx_accts}
        live = [a for a, v in fx_bal.items() if abs(v) > 0.5]
        fx_pl = sum(debit_sum.get(a, 0) + credit_sum.get(a, 0) for a in A["fx_gain_loss"])
        if live and fx_pl == 0:
            add("B-10", "확인 필요", ", ".join(live + A["fx_gain_loss"]),
                "외화 계정(" + ", ".join(f"{a} {fx_bal[a]:,.0f}원" for a in live) + ") 잔액이 있는데 외화환산이익·손실 기록 없음")

    # A-1 중복 입력
    # 판단기준표 A-1 예외(매월 같은 금액인 정기 거래)를 코드로 반영:
    #  ① 두 전표 적요의 "N월분"이 서로 다르면 정기 거래
    #  ② 같은 계정·거래처·금액이 recurring_min_months개월 이상 반복되고 두 전표가 서로 다른 달이면 정기 거래
    # 같은 전표 쌍에서 여러 줄(비용 줄·부가세 줄 등)이 걸리면 하나로 묶는다.
    days = T["duplicate_days"]
    # v4.11: '12월 임대료'·'1월 202호 임대료'처럼 '분' 없이 달만 적은 적요도 서로 다른 달이면 정기 거래로 봄(블라인드 B04 오탐)
    month_tag = re.compile(r"(?<!\d)(\d{1,2})\s*월(?:\s*분)?(?!\s*\d{1,2}\s*일)")
    # v4.14: 적요의 식별번호(B/L·송장·주문·계약 번호 등 영문+숫자, 6자리 이상 숫자, 'No./#/번호' 뒤 번호)가
    # 두 전표에서 서로 겹치지 않으면 서로 다른 거래로 봄. 번호가 같거나 한쪽이라도 번호가 없으면 그대로 중복 의심.
    def id_tags(memo):
        s = str(memo)
        out = set()
        for t in re.findall(r"[A-Za-z0-9][A-Za-z0-9/\-]{3,}", s):
            t = t.strip("/-")
            if re.fullmatch(r"\d{4}-\d{1,2}(?:-\d{1,2})?|\d{1,2}/\d{1,2}", t):
                continue
            if (re.search(r"[A-Za-z]", t) and len(re.findall(r"\d", t)) >= 3) or re.fullmatch(r"\d{6,}", t):
                out.add(t.upper())
        out |= {"#" + n for n in re.findall(r"(?:No\.?|#|번호)\s*:?\s*(\d{3,})", s, re.I)}
        return out
    pairs, regular = {}, {}
    for (acc, p), g in j[j["debit"] > 0].groupby(["account", "partner"]):
        for amt, g2 in g.groupby("debit"):
            if len(g2) < 2:
                continue
            g2 = g2.sort_values("date")
            ds, vs, ms = g2["date"].tolist(), g2["voucher"].tolist(), g2["memo"].tolist()
            n_months = g2["date"].dt.to_period("M").nunique()
            for i in range(1, len(ds)):
                if (ds[i] - ds[i - 1]).days > days or (vs[i] and vs[i] == vs[i - 1]):
                    continue
                key = (vs[i - 1], vs[i]) if vs[i] else (f"{ds[i - 1]:%Y-%m-%d}", f"{ds[i]:%Y-%m-%d}", p)
                t1, t2 = month_tag.search(ms[i - 1]), month_tag.search(ms[i])
                reason = None
                i1, i2 = id_tags(ms[i - 1]), id_tags(ms[i])
                if t1 and t2 and t1.group(1) != t2.group(1):
                    reason = f"적요가 '{t1.group(1)}월분'·'{t2.group(1)}월분'으로 서로 다른 달의 거래"
                elif i1 and i2 and not (i1 & i2):
                    reason = f"적요의 식별번호가 서로 다름({', '.join(sorted(i1))} / {', '.join(sorted(i2))}) — 두 거래"
                elif n_months >= T["recurring_min_months"] and ds[i].to_period("M") != ds[i - 1].to_period("M"):
                    reason = f"같은 금액이 {n_months}개월에 걸쳐 매달 반복되는 정기 거래이고 두 전표가 서로 다른 달"
                if reason:
                    if key not in regular or amt > regular[key][2]:
                        regular[key] = (acc, p, amt, reason)
                else:
                    pairs.setdefault(key, {"lines": [], "dates": (ds[i - 1], ds[i]), "partner": p})
                    pairs[key]["lines"].append((acc, amt))
    for key, (acc, p, amt, reason) in regular.items():
        if key in pairs:
            continue
        where = f"전표 {key[0]}, {key[1]}" if len(key) == 2 else f"{key[0]}·{key[1]} {p}"
        exceptions.append({"기준": "A-1", "내용": f"{where} — {acc} / {p or '거래처 없음'} / {amt:,.0f}원",
                           "정상으로 본 이유": reason + " (판단기준표 A-1 예외)"})
    for key, v in pairs.items():
        lines = sorted(v["lines"], key=lambda x: (-x[1], x[0]))  # 금액이 같으면 계정명 순
        d1, d2 = v["dates"]
        where = f"전표 {key[0]}, {key[1]}" if len(key) == 2 else f"{key[0]}·{key[1]} 전표"
        detail = " + ".join(f"{a} {m:,.0f}원" for a, m in lines)
        add("A-1", "중복 의심", where,
            f"{detail} / {v['partner'] or '거래처 없음'} / {d1:%m-%d}·{d2:%m-%d}", lines[0][1])

    # A-2 계정과목 분류
    for _, r in j[j["account"].isin(A["repair_expense"]) & (j["debit"] >= T["repair_amount"])].iterrows():
        add("A-2", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d})",
            f"{r['account']} {r['debit']:,.0f}원 ({T['repair_amount'] // 10000:,}만원 이상: 자본적 지출 여부 확인)", r["debit"])
    for _, r in j[j["account"].isin(A["welfare_like"]) & (j["debit"] > 0)].iterrows():
        hit = [w for w in K["entertainment"] if w in r["memo"] or w in r["partner"]]
        # v4.11: '직원 추석 선물'처럼 받는 사람이 직원이면 복리후생비가 맞다(블라인드 B01 오탐). 거래처 표시가 함께 있으면 그대로 올림
        if hit and hit != ["거래처"] and not ("거래처" in r["memo"] or "고객" in r["memo"]) \
                and any(w in r["memo"] for w in K.get("employee_words", [])):
            exceptions.append({"기준": "A-2", "내용": f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}) {r['account']} {r['debit']:,.0f}원 '{r['memo']}'",
                               "정상으로 본 이유": "적요에 받는 사람이 직원으로 적혀 있어 복리후생비로 봄(기업업무추진비 아님)"})
            continue
        if hit:
            add("A-2", "확인 필요", f"전표 {r['voucher']} ({r['date']:%Y-%m-%d}, {r['account']})",
                f"{r['debit']:,.0f}원, 적요·거래처에 '{', '.join(hit)}' (기업업무추진비 여부 확인)", r["debit"])

    # A-3 비정상 잔액 (차감계정 제외)
    if has_bal:
        for acc, v in closing.items():
            nat = nature.get(acc, "")
            if nat in ("자산", "부채") and v < -0.5 and not is_contra(acc):
                # v3.3: 원인 후보 전표 — 차변·대변을 바꿔 입력했다고 보면 기말 잔액이 정상 방향(0 이상)이 되는 전표
                side = "credit" if nat == "자산" else "debit"
                rows = j[(j["account"] == acc) & (j[side] > 0)]
                allc = sorted(((float(r[side]), str(r["voucher"]), r["date"]) for _, r in rows.iterrows()
                               if v + 2 * float(r[side]) >= -0.5), key=lambda x: (-x[0], x[1], x[2]))
                cands = allc[:3]
                ev = f"{nat} 계정인데 기말 잔액이 반대 방향 ({v:,.0f}원)"
                if cands:
                    # v3.4: 후보는 '이 전표 하나를 반대로 입력했다면'이라는 가정 계산(추정)임을 밝히고, 후보 수를 함께 적는다.
                    ev += (f" / 원인 후보 전표(추정 — 이 전표 하나를 반대로 입력했다고 가정한 계산, 후보 {len(allc)}건 중 금액 큰 순 "
                           f"{len(cands)}건, 바로잡은 뒤 잔액): ") + "; ".join(
                        f"{vc or '번호 없음'} {d:%Y-%m-%d} {'대변' if side == 'credit' else '차변'} {amt:,.0f}원 → {v + 2 * amt:,.0f}원"
                        for amt, vc, d in cands)
                    if len(allc) > 1:
                        ev += " / 후보가 여러 건이라 원 증빙으로 어느 전표인지 확정 필요"
                    ev += " / 금액 오타·전표 누락이 원인이면 후보와 다를 수 있음"
                else:
                    ev += " / 전표 한 건을 반대로 입력한 것으로는 설명되지 않음(금액 오타·전표 누락·여러 건 오류 가능 — 계정 원장 확인)"
                add("A-3", "오류 의심", acc, ev, v)

    # v3.5 결산 단계: '결산 전'이면 결산 때 할 처리를 '결산정리 필요'로 바꾼다(판단 조건·금액·근거는 그대로).
    stage_raw = str(pick(comp, ck.get("closing_stage", STAGE_KEYS)) or "").replace(" ", "")
    pre = stage_raw in ("결산전", "결산정리전", "가결산")
    if pre:
        n_pre = 0
        for f in findings:
            if f["기준"] in PRE_TODO and (f["판정"] == "누락 의심" or (f["기준"] in ("B-5", "B-8") and f["판정"] == "확인 필요")):
                f["판정"], f["오류 유형"] = PRE_VERDICT, PRE_NAME[f["기준"]]
                n_pre += 1
        notes.append(f"결산 단계 '결산 전'으로 점검함: 결산 때 할 처리 {n_pre}건을 '{PRE_VERDICT}'(결산정리 할 일)로 표시함. "
                     "기록 오류(A 기준)·가지급금·선급비용·부가세 지적은 결산 전에도 같은 의미라 그대로 둠")
    else:
        # 결산 단계를 모를 때: 결산 처리 흔적이 전혀 없으면 결산 전 장부일 수 있다고 알리기만 한다(판정은 바꾸지 않음).
        marks = dsum(A["depreciation_expense"]) + dsum(A["bad_debt_expense"]) + dsum(A["income_tax_expense"])
        acc_dep_moves = sum(debit_sum.get(a, 0) + credit_sum.get(a, 0) for a in all_acc
                            if A["accumulated_depreciation_keyword"] in a)
        # 감가상각(B-1)·대손충당금(B-4)·법인세비용(B-8)이 모두 지적될 때만 알린다. 결산 후 장부에 일부 누락이 섞인 경우와 구분하기 위함.
        # v3.6 보완(심사 20261116-224043 fmt_02): 세 가지가 모두 빠진 결산 후 장부도 있으므로, 다른 결산정리 흔적
        # (퇴직급여충당부채 설정, 매출원가 대체, 결산일 부가세 상계, 외화환산)이 하나라도 있으면 알리지 않는다.
        # 선급비용 대체는 매달 나눠 하는 회사도 많아 결산 흔적으로 보지 않는다.
        on_close = j[j["date"] == cdate]
        traces = {
            "퇴직급여충당부채 설정": sum(credit_sum.get(a, 0) for a in A["retirement_liability"]),
            "매출원가 대체": dsum(A["cogs"]),
            "결산일 부가세 상계": pd.to_numeric(on_close.loc[on_close["account"].isin(A["vat_output"]), "debit"],
                                          errors="coerce").fillna(0).sum(),
            "외화환산": sum(debit_sum.get(a, 0) + credit_sum.get(a, 0) for a in A["fx_gain_loss"]),
        }
        closing_done = [k for k, v in traces.items() if v > 0]
        if marks == 0 and acc_dep_moves == 0 and not closing_done and {"B-1", "B-4", "B-8"} <= {f["기준"] for f in findings}:
            notes.append("감가상각비·대손충당금·법인세비용 처리가 모두 없음 — 결산정리 전 장부일 수 있음. "
                         "결산 전 장부라면 회사 정보에 \"결산 단계\": \"결산 전\"을 넣어 다시 점검하면 '결산정리 할 일'로 표시됨")

    global LAST_JOURNAL   # v3.7: --evidence-dir 인건비 대조(check_payroll.py)가 같은 전표를 다시 읽지 않도록
    LAST_JOURNAL = j
    global LAST_STATE     # v3.9: 추가 결산 포인트(check_extra.py)가 같은 잔액을 쓰도록
    LAST_STATE = {"closing": closing, "opening": opening, "nature": nature, "has_bal": has_bal, "cdate": cdate, "pre": pre,
                  "comp": {k: v for k, v in comp.items() if isinstance(v, (list, dict, tuple)) or pd.notna(v)}
                  if isinstance(comp, dict) else {}}   # v4.8: 누적 진단이 회사를 찾음 / v4.10: 회사정보에 목록 값(사업장 등)이 있어도 멈추지 않음
    return {
        "장부": str(ledger), "결산일": f"{cdate:%Y-%m-%d}", "결산 단계": "결산 전" if pre else (stage_raw or "결산 후(기본)"),
        "전표 줄 수": int(len(j)), "계정 수": int(len(all_acc)),
        "후보": findings, "정상으로 본 예외": exceptions,
        "점검하지 못한 기준": skipped, "데이터 참고사항": notes,
    }


WEHAGO_SHEETS = {"분개장", "기초잔액", "계정과목"}


def detect_format(ledger):
    """형식 파일을 안 줬을 때, 위하고 분개장 내보내기(분개장·기초잔액·계정과목 시트)면 formats/wehago.json을 고른다(v3.5)."""
    try:
        sheets = set(pd.ExcelFile(ledger).sheet_names)
    except (OSError, ValueError):
        return None
    weh = HERE / "formats" / "wehago.json"
    return weh if WEHAGO_SHEETS <= sheets and weh.exists() else None


def _core_name(s):
    # v3.8: 맥 파일 이름(자모 분리형 NFD)과 엑셀 상호(NFC)를 같은 글자로 비교
    return re.sub(r"\(주\)|㈜|주식회사|\s", "", unicodedata.normalize("NFC", str(s or "")))


def load_company_info(path, ledger):
    """회사 정보: JSON 파일, 또는 수임처 기본정보 엑셀(한 줄 = 한 회사, '상호' 열)에서 장부 파일명과 상호가 맞는 줄(v3.5)."""
    p = Path(path)
    if p.suffix.lower() not in (".xlsx", ".xls", ".xlsm"):
        return json.loads(p.read_text(encoding="utf-8"))
    for _, df in pd.read_excel(p, sheet_name=None, header=None, dtype=str).items():
        head_i = next((i for i, r in df.iterrows() if "상호" in [str(v).strip() for v in r.values]), None)
        if head_i is None:
            continue
        head = [str(v).strip() for v in df.iloc[head_i].values]
        rows = [dict(zip(head, r.values)) for _, r in df.iloc[head_i + 1:].iterrows() if pd.notna(r.values[head.index("상호")])]
        stem = _core_name(Path(ledger).stem)
        hit = [r for r in rows if _core_name(r["상호"]) and _core_name(r["상호"]) in stem]
        if len(hit) != 1 and len(rows) == 1:
            hit = rows
        if len(hit) != 1:
            sys.exit(f"[중단] 회사 정보 엑셀에서 장부({Path(ledger).name})와 맞는 회사를 하나로 고르지 못했습니다. "
                     f"상호 목록: {[r['상호'] for r in rows]} → 장부 파일명에 상호를 넣거나 JSON으로 주세요.")
        return {k: str(v).strip() for k, v in hit[0].items() if k and k != "nan" and pd.notna(v) and str(v).strip()}
    sys.exit(f"[중단] 회사 정보 엑셀({p.name})에서 '상호' 열이 있는 표를 찾지 못했습니다.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ledger")
    ap.add_argument("out")
    ap.add_argument("--format", default=None)
    ap.add_argument("--config", default=str(HERE / "config.json"))
    ap.add_argument("--company-info", default=None,
                    help='장부에 없는 회사 정보. JSON 파일(예: {"퇴직연금 유형": "DC형", "대표이사": "홍길동", "결산일": "2026-12-31"}) '
                         '또는 수임처 기본정보 엑셀(상호 열로 장부 파일명과 맞는 회사를 고름)')
    ap.add_argument("--industry", default=None,
                    help='업종(제조, 연구소, IT, 온라인·판매대행, 건설, 임대 — 쉼표로 여럿, 해당 없으면 "기타:업종명"). 없으면 회사 정보 업태/종목, 그것도 없으면 장부로 추정(v4.3)')
    ap.add_argument("--stage", default=None, help='결산 단계. 예: "결산 전"(결산정리 전 장부면 결산 때 할 일을 \'결산정리 필요\'로 표시)')
    ap.add_argument("--evidence-dir", default=None,
                    help="회사 증빙 폴더(신고내역조회·급여대장). 주면 원천세 신고자료(W-1~W-3)도 점검")
    ap.add_argument("--as-of", default=None, help="자료 기준일 YYYY-MM-DD(없으면 회사 정보 '자료 기준일' → 마지막 신고 접수일)")
    ap.add_argument("--extra", action="store_true", help="보류 중인 추가 결산 포인트(check_extra.py: B-11~B-15, A-4, V-1)도 함께 점검(기본 꺼짐)")
    ap.add_argument("--history-dir", default=None, help="누적 기록 폴더(기본: clobe-closing-check/누적기록). 같은 회사의 지난 점검과 비교(v4.8)")
    ap.add_argument("--no-history", action="store_true", help="누적 진단(지난 점검 비교)을 끔")
    a = ap.parse_args()
    auto_fmt = None
    if not a.format:
        auto_fmt = detect_format(a.ledger)
        if auto_fmt:
            print(f"[알림] 위하고 분개장 형식으로 보고 {auto_fmt.name}을 사용합니다(--format으로 바꿀 수 있음)")
    cfg = merged_config(a.config, a.format or auto_fmt)
    info = load_company_info(a.company_info, a.ledger) if a.company_info else None
    if a.stage:
        info = dict(info or {}, **{"결산 단계": a.stage})
    if a.industry:
        info = dict(info or {}, **{"업종": a.industry})
    res = run(a.ledger, cfg, info)
    if auto_fmt:
        res["데이터 참고사항"].insert(0, f"시트 구성(분개장·기초잔액·계정과목)을 보고 위하고 형식({auto_fmt.name})으로 읽음")
    if a.evidence_dir:
        sys.path.insert(0, str(HERE / "scripts"))
        from check_filings import run_filings   # 같은 scripts 폴더
        as_of_raw = a.as_of or (info or {}).get("자료 기준일")
        as_of = pd.to_datetime(as_of_raw).date() if as_of_raw else None
        year = int(str(res["결산일"])[:4]) if res.get("결산일") else None
        c, n, s, ok = run_filings(a.evidence_dir, year, as_of, cfg)
        res["후보"] += c
        res["데이터 참고사항"] += n
        res["점검하지 못한 기준"] += s
        res["정상으로 본 예외"] += ok
        res["증빙 폴더"] = Path(a.evidence_dir).name
        from check_payroll import run_payroll   # v3.7 인건비 대조(E-1·E-2)
        c, n, s, ok = run_payroll(LAST_JOURNAL, a.evidence_dir, year, pd.to_datetime(res["결산일"]), cfg,
                                  pre=res.get("결산 단계") == "결산 전")
        res["후보"] += c
        res["데이터 참고사항"] += n
        res["점검하지 못한 기준"] += s
        res["정상으로 본 예외"] += ok
        from check_evidence import run_evidence   # v4.0 통장·카드·세금계산서 대조(X-1~X-3)
        st = LAST_STATE or {}
        c, n, s, ok = run_evidence(LAST_JOURNAL, a.evidence_dir, a.ledger, pd.to_datetime(res["결산일"]), cfg, res["후보"],
                                   opening=st.get("opening") if st.get("has_bal") else None,
                                   pre=res.get("결산 단계") == "결산 전")
        res["후보"] += c
        res["데이터 참고사항"] += n
        res["점검하지 못한 기준"] += s
        res["정상으로 본 예외"] += ok
    # v4.1: 세무 리스크(W-4 개인 이자 원천징수, T-1 비지정기부금, T-2 업무용승용차) — 장부만으로 보고, W-4 신고 대조는 증빙이 있을 때
    sys.path.insert(0, str(HERE / "scripts"))
    from check_tax import run_tax
    c, n, s, ok = run_tax(LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전", a.ledger, a.evidence_dir)
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    # v4.11: 조건 넓히기(B-1 자산별·B-2 결산월 급여·B-4 추가 설정·A-2 자산성 지출·A-3 거래처별)와 세무 규칙(V-3·T-3·T-4)
    from check_more import run_more
    c, n, s, ok = run_more(LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전", a.ledger, res["후보"], LAW, NAME, PRE_VERDICT)
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    # v4.2: 결산 실무 실수(B-6 동시 잔액, B-16·V-2 보류 해제, B-17 채권→가지급금, B-18 매출원가율 급변) — 장부만으로
    from check_close import run_close
    c, n, s, ok = run_close(LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전")
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    # v4.11: 규칙 조건 넓히기 — B-1 자산별 상각 누락, B-4 대손충당금 추가설정 누락, A-3 거래처별 비정상 잔액
    from check_widen import run_widen
    c, n, s, ok = run_widen(a.ledger, LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전", res["후보"])
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    # v4.3: 업종별 점검(I-M·I-R·I-S·I-P) — 업종은 고른 것 > 회사 정보 업태/종목 > 장부 추정. 규칙은 업종과 상관없이 장부 신호로 켠다
    from check_industry import run_industry
    c, n, s, ok, meta = run_industry(LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전", a.ledger,
                                     a.evidence_dir, info, res["후보"])
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    res.update(meta)
    # v4.4: 건설(C-1·C-2)·임대(L-1·L-2) 업종 점검과 공통 보강(A-1 오탐 제외, A-2·A-4·B-2·T-2 확장, X-4 거래처 오기)
    from check_sector import run_sector
    c, n, s, ok, meta = run_sector(LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전", a.ledger,
                                   a.evidence_dir, info or {}, res)
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    res.update(meta)
    # 추가 결산 포인트(check_extra.py): 나머지 기준은 --extra를 줄 때만 점검한다(B-16·V-2는 v4.2에서 기본으로 옮김).
    # v4.14: B-12(유동성 대체·약정 경과이자)·A-4(계정–적요 불일치)는 세 블라인드 시험에서 반복해 놓쳐 기본으로 켬
    sys.path.insert(0, str(HERE / "scripts"))
    from check_extra import run_extra
    default_extra = {"B-12", "A-4", "B-10"}   # v4.16: B-10 보강(외화 거래처) 추가
    c, n, s, ok = run_extra(LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전", a.ledger, a.evidence_dir,
                            only=None if a.extra else default_extra)
    if not a.extra:   # 보류 기준 전체용 참고·예외는 --extra일 때만
        n = []
        s = [x for x in s if any(code in str(x.get("기준", "")) for code in default_extra)]
        ok = [x for x in ok if any(code in str(x.get("기준", "")) for code in default_extra)]
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    # v4.16: 회사정보(기말환율·상환 조건·퇴직금 추계액·기말 재고·이자 후취·대손 설정률)와 재고실사표를 장부 잔액과 대조, 선납세금 미상계
    from check_notes import run_notes
    c, n, s, ok = run_notes(LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전",
                            info or (LAST_STATE or {}).get("comp"), a.evidence_dir, res["후보"], LAW, NAME)
    res["후보"] += c
    res["데이터 참고사항"] += n
    res["점검하지 못한 기준"] += s
    res["정상으로 본 예외"] += ok
    # v4.8: 누적형 진단 — 같은 회사의 지난 점검 기록과 비교(H-1 매달 있던 거래 빠짐, H-3 이월 확인, 반복 지적 표시)
    if not a.no_history:
        from history import run_history
        c, n, s, ok, meta = run_history(LAST_JOURNAL, LAST_STATE, cfg, res.get("결산 단계") == "결산 전", a.ledger,
                                        res["후보"], a.history_dir, (LAST_STATE or {}).get("comp") or info)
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
    print(f"후보 {len(res['후보'])}건 {dict(cnt)} / 예외 {len(res['정상으로 본 예외'])}건 / "
          f"점검 못 함 {len(res['점검하지 못한 기준'])}건 / 참고 {len(res['데이터 참고사항'])}건")
    print(f"저장: {a.out}")
    if res["전표 줄 수"] == 0:
        print("[경고] 읽은 전표가 0줄입니다. 시트·열 연결(형식 파일)이 맞는지 확인하세요. 이 결과는 '오류 없음'이 아닙니다.")
    for x in res["점검하지 못한 기준"]:
        if "숫자로 읽지 못한" in x["이유"]:
            print(f"[경고] {x['이유']}")
    for t in res["데이터 참고사항"]:
        if t.startswith(("잔액 불일치", "전표 전체 차변")):
            print(f"[경고] {t} — 결과를 믿기 어려울 수 있습니다")


if __name__ == "__main__":
    main()
