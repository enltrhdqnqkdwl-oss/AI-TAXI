"""엑셀 쓰기·읽기. 열 이름과 시트 이름은 모두 ledger_format.py에서 가져온다."""
from datetime import datetime, date

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import accounts as A
import ledger_format as F

FIXED_TIME = datetime(2026, 12, 31, 0, 0, 0)   # 파일 속성 시각 고정(같은 조건 → 같은 파일 내용)
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")
BOLD = Font(bold=True)
N_PRI = 4          # 주 위치 칸 수(담당자가 고칠 곳)
N_AUX = 3          # 보조 위치 칸 수(판단 근거 계정 — 인정만)
N_LOC = N_PRI + N_AUX
DET_ROWS = 500     # 채점표 붙여넣기 줄 수


def _new_wb():
    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.creator = "clobe-sample-ledger"
    wb.properties.created = FIXED_TIME
    wb.properties.modified = FIXED_TIME
    return wb


def _header(ws, labels, widths=None):
    ws.append(labels)
    for i, _ in enumerate(labels, 1):
        c = ws.cell(row=1, column=i)
        c.font, c.fill = BOLD, HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _save(wb, path):
    wb.save(path)


# ── 가상 장부 ───────────────────────────────────────────────
def _fmt(fmt):
    return fmt or F.default_format()


def _table_head(ws, title, labels, widths):
    """제목줄 변형이면 1행 제목, 2행 빈 줄, 3행 머리글. 아니면 1행 머리글."""
    if title:
        ws.append([title])
        ws.cell(1, 1).font = Font(bold=True, size=12)
        ws.append([])
    ws.append(labels)
    hr = ws.max_row
    for i in range(1, len(labels) + 1):
        c = ws.cell(row=hr, column=i)
        c.font, c.fill = BOLD, HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = f"A{hr + 1}"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def used_accounts(L):
    used = {l.account for e in L.entries for l in e.lines}
    cl = L.closing()
    return [a for a in A.ORDER if a in used or L.opening.get(a, 0) or cl[a]], cl


def wehago_label(acct, industry=""):
    """계정 → 위하고 계정과목 시트의 '구분'."""
    nat = A.nature(acct)
    if acct in F.WEHAGO_NONOP:
        return "영업외"
    if nat == "비용":
        return "비용(제조)" if industry == "제조업" and "원가" in acct else "비용(판관)"
    return nat


def wehago_nature(label, acct):
    """'구분' → 계정 성격(읽기용, 탐지 스킬의 wehago 형식과 같은 규칙)."""
    label = str(label or "")
    if label == "영업외":
        return "수익" if any(w in acct for w in ("수익", "차익", "이익")) else "비용"
    return "비용" if label.startswith("비용") else label


def write_wehago(L, path, f):
    """위하고 분개장 내보내기 모양으로 장부를 쓴다(ledger_format.py의 WEHAGO 설명 참고)."""
    wb = _new_wb()
    c = L.company
    ws = wb.create_sheet(f["journal_sheet"])
    ws.append(["분개장"])
    ws.cell(1, 1).font = Font(bold=True, size=12)
    ws.append([f"회사명 : {c.get('name', '')}"])
    ws.append([f"기간 : {c.get('period', '')}"])
    _labels = [lab for _, lab in f["journal_cols"]]
    ws.append(_labels)
    for i in range(1, len(_labels) + 1):
        ws.cell(4, i).font, ws.cell(4, i).fill = BOLD, HEAD_FILL
    for i, w in enumerate([12, 10, 10, 24, 15, 15, 22, 40], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    keys = [k for k, _ in f["journal_cols"]]
    money_cols = [keys.index(k) + 1 for k in ("dr", "cr") if k in keys]
    r = 4
    for e in L.sorted_entries():
        no = int(e.jv.split("-")[1])
        for l in e.lines:
            val = {"date": e.date, "jv": no, "code": F.wehago_code(l.account, A.ORDER), "account": l.account,
                   "dr": l.dr or None, "cr": l.cr or None, "party": l.party or None, "memo": l.memo or None}
            ws.append([val[k] for k in keys])
            r += 1
            ws.cell(r, 1).number_format = F.DATE_FORMAT
            for ci in money_cols:
                ws.cell(r, ci).number_format = F.MONEY_FORMAT

    accts, _ = used_accounts(L)
    code = {a: F.wehago_code(a, A.ORDER) for a in A.ORDER}

    # 매입매출장: 부가세가 붙은 거래(매출 = 부가세예수금, 매입 = 부가세대급금)
    ws = wb.create_sheet(F.WEHAGO_VAT_SHEET)
    ws.append(F.WEHAGO_VAT_COLUMNS)
    for e in L.sorted_entries():
        for kind, acct, side in (("매출", "부가세예수금", "cr"), ("매입", "부가세대급금", "dr")):
            vat = sum(getattr(l, side) for l in e.lines if l.account == acct)
            if not vat or any(l.account in ("부가세예수금", "부가세대급금") and getattr(l, "dr" if side == "cr" else "cr")
                              for l in e.lines):
                continue     # 부가세 신고·상계 분개는 매입매출장에 넣지 않는다
            total = e.total()
            party = next((l.party for l in e.lines if l.party), "")
            memo = next((l.memo for l in e.lines if l.memo), "")
            ws.append([e.date, int(e.jv.split("-")[1]), kind, party, total - vat, vat, total, memo])
            ws.cell(ws.max_row, 1).number_format = F.DATE_FORMAT

    ws = wb.create_sheet(f["account_sheet"])
    ws.append(F.WEHAGO_ACCOUNT_COLUMNS)
    ind = c.get("industry", "")
    for a in accts:
        ws.append([code[a], a, wehago_label(a, ind)])
    if ind == "제조업":   # 실제 위하고처럼 제조원가용 같은 이름 계정이 코드만 달리 한 줄 더 있다
        for k, a in enumerate(x for x in F.WEHAGO_MFG_DUP if x in accts):
            ws.append([501 + k, a, "비용(제조)"])

    # 거래처: 장부에 나오는 거래처. 외상매출금이 있으면 매출처, 외상매입금이면 매입처
    ws = wb.create_sheet(F.WEHAGO_PARTY_SHEET)
    ws.append(F.WEHAGO_PARTY_COLUMNS)
    kinds = {}
    for e in L.entries:
        for l in e.lines:
            if l.party:
                k = "매출처" if l.account == "외상매출금" else "매입처" if l.account == "외상매입금" else "기타"
                if kinds.get(l.party) in (None, "기타"):
                    kinds[l.party] = k
    for p in L.opening_parties.get("외상매출금", {}):
        kinds[p] = "매출처"
    for p in L.opening_parties.get("외상매입금", {}):
        kinds.setdefault(p, "매입처")
    for i, p in enumerate(sorted(kinds), 1):
        ws.append([f"{i:05d}", p, kinds[p]])

    ws = wb.create_sheet(f["balance_sheet"])
    ws.append([f"기초잔액 ({c.get('period', '')[:10]})"])
    ws.append(F.WEHAGO_BALANCE_COLUMNS)
    for a in accts:
        v = L.opening.get(a, 0)
        if not v:
            continue
        # 잔액은 성격 기준 부호(+ = 정상 쪽). 차변 성격이 +이거나 대변 성격이 -이면 차변 칸
        on_debit = (A.nature(a) in A.DEBIT_NATURE) == (v > 0)
        parts = L.opening_parties.get(a) or {}
        rows = sorted(parts.items()) if parts and sum(parts.values()) == v else [(None, v)]
        for party, amt in rows:   # 채권·채무는 실제 위하고처럼 거래처마다 한 줄
            ws.append([code[a], a, party, abs(amt) if on_debit else None, None if on_debit else abs(amt)])
    _save(wb, path)


def write_ledger(L, path, fmt=None):
    f = _fmt(fmt)
    if f.get("wehago"):
        return write_wehago(L, path, f)
    syn = f["synonyms"]
    wb = _new_wb()
    comp_name = L.company.get("name", "")
    if not f["drop_company"]:
        ws = wb.create_sheet(f["company_sheet"])
        _table_head(ws, f"{f['company_sheet']} — {comp_name}" if f["title"] else None, ["항목", "내용"], [16, 70])
        for key, label in F.COMPANY_FIELDS:
            if key == "stage" and not L.company.get(key):
                continue
            ws.append([label, L.company.get(key, "")])

    ws = wb.create_sheet(f["journal_sheet"])
    widths = {"date": 12, "jv": 10, "account": 24, "dr": 15, "cr": 15, "party": 22, "memo": 40}
    cols = f["journal_cols"]
    _table_head(ws, f"{f['journal_sheet']} ({L.company.get('period', '')}) {comp_name}" if f["title"] else None,
                [lab for _, lab in cols], [widths.get(k, 14) for k, _ in cols])
    di = [i for i, (k, _) in enumerate(cols, 1) if k == "date"]
    mi = [i for i, (k, _) in enumerate(cols, 1) if k in ("dr", "cr")]
    r = ws.max_row          # max_row는 부를 때마다 시트 전체를 세므로(느림) 줄 번호를 직접 센다
    for e in L.sorted_entries():
        for l in e.lines:
            val = {"date": e.date, "jv": e.jv, "account": syn.get(l.account, l.account), "dr": l.dr or None,
                   "cr": l.cr or None, "party": l.party or None, "memo": l.memo or None}
            ws.append([val[k] for k, _ in cols])
            r += 1
            for i in di:
                ws.cell(r, i).number_format = F.DATE_FORMAT
            for i in mi:
                ws.cell(r, i).number_format = F.MONEY_FORMAT

    ws = wb.create_sheet(f["balance_sheet"])
    bcols = f["balance_cols"]
    _table_head(ws, f"{f['balance_sheet']} — {comp_name}" if f["title"] else None,
                [lab for _, lab in bcols], [26, 10, 18, 18])
    accts, cl = used_accounts(L)
    for a in accts:
        val = {"account": syn.get(a, a), "nature": A.nature(a), "open": L.opening.get(a, 0), "close": cl[a]}
        ws.append([val[k] for k, _ in bcols])
        for i, (k, _) in enumerate(bcols, 1):
            if k in ("open", "close"):
                ws.cell(ws.max_row, i).number_format = F.MONEY_FORMAT
    _save(wb, path)


def company_info_json(L):
    """회사 정보 시트를 뺀 변형일 때 장부 옆에 둘 회사 정보(탐지 스킬의 --company-info 형식)."""
    c = L.company
    out = {"퇴직연금 유형": c.get("pension", ""), "대표이사": c.get("ceo", ""), "결산일": c.get("closing_date", "")}
    if c.get("stage"):
        out["결산 단계"] = c["stage"]
    return out


def _to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return datetime.strptime(str(v)[:10], "%Y-%m-%d").date()


def read_ledger(path, fmt=None):
    """장부 파일을 (변형된) 양식대로 읽어 검사용 자료(view)로 만든다. 계정 이름은 안쪽 이름으로 되돌린다."""
    f = _fmt(fmt)
    if f.get("wehago"):
        return read_wehago(path, f)
    back = {v: k for k, v in f["synonyms"].items()}
    wb = load_workbook(path, data_only=True, read_only=True)
    comp = {}
    if not f["drop_company"]:
        lab2key = {lab: k for k, lab in F.COMPANY_FIELDS}
        for row in wb[f["company_sheet"]].iter_rows(values_only=True):
            if row and row[0] in lab2key:
                comp[lab2key[row[0]]] = row[1]

    def table(sheet, cols):
        rows = wb[sheet].iter_rows(values_only=True)
        first = cols[0][1]
        for row in rows:                      # 머리글 줄 찾기(제목줄 변형 대비)
            if row and first in row:
                head = list(row)
                break
        idx = {k: head.index(lab) for k, lab in cols}
        for row in rows:
            if row is None or all(v is None for v in row):
                continue
            yield {k: row[i] for k, i in idx.items()}

    lines = []
    for r in table(f["journal_sheet"], f["journal_cols"]):
        a = back.get(r["account"], r["account"])
        lines.append({"date": _to_date(r["date"]), "jv": str(r["jv"]), "account": a,
                      "dr": int(r["dr"] or 0), "cr": int(r["cr"] or 0),
                      "party": r.get("party") or "", "memo": r.get("memo") or ""})
    bal = {}
    for r in table(f["balance_sheet"], f["balance_cols"]):
        bal[back.get(r["account"], r["account"])] = {"nature": r["nature"], "open": int(r["open"] or 0),
                                                     "close": int(r["close"] or 0)}
    wb.close()
    return {"lines": lines, "balances": bal, "company": comp}


def read_wehago(path, f):
    """위하고 모양 장부를 검사용 자료(view)로 읽는다. 기말 잔액 = 기초잔액 + 당기 전표(성격 기준)."""
    wb = load_workbook(path, data_only=True, read_only=True)
    rows = list(wb[f["journal_sheet"]].iter_rows(values_only=True))
    head = list(rows[3])
    idx = {k: head.index(lab) for k, lab in f["journal_cols"]}
    lines = []
    for row in rows[4:]:
        if row is None or all(v is None for v in row):
            continue
        r = {k: row[i] for k, i in idx.items()}
        d = _to_date(r["date"])
        lines.append({"date": d, "jv": F.wehago_jv(d, r["jv"]), "account": r["account"], "code": str(r.get("code") or ""),
                      "dr": int(r["dr"] or 0), "cr": int(r["cr"] or 0),
                      "party": r.get("party") or "", "memo": r.get("memo") or ""})
    nat = {}
    for row in list(wb[f["account_sheet"]].iter_rows(values_only=True))[1:]:
        if row and row[1] and row[1] not in nat:
            nat[row[1]] = wehago_nature(row[2], row[1])
    net = {}
    for row in list(wb[f["balance_sheet"]].iter_rows(values_only=True))[2:]:
        if row and row[1]:
            net[row[1]] = net.get(row[1], 0) + int(row[3] or 0) - int(row[4] or 0)
    wb.close()
    bal = {}
    for a in nat:
        n = nat[a]
        sign = 1 if n in A.DEBIT_NATURE else -1
        op = sign * net.get(a, 0)
        mv = sum(sign * (l["dr"] - l["cr"]) for l in lines if l["account"] == a)
        bal[a] = {"nature": n, "open": op, "close": op + mv}
    return {"lines": lines, "balances": bal, "company": {}}


PAYROLL_COLUMNS = ["귀속연월", "지급일", "사번", "성명", "부서", "기본급", "식대(비과세)", "지급합계"]


def write_payroll(rows, path, company):
    """증빙: 급여대장(클로브 제공 자료와 같은 시트·열 이름). rows는 바르게 처리한 장부 기준(오류를 심기 전)."""
    wb = _new_wb()
    ws = wb.create_sheet("급여대장")
    _header(ws, PAYROLL_COLUMNS, [10, 12, 8, 10, 10, 13, 12, 13])
    for x in rows:
        ws.append([x[k] for k in PAYROLL_COLUMNS])
        ws.cell(ws.max_row, 2).number_format = F.DATE_FORMAT
        for ci in (6, 7, 8):
            ws.cell(ws.max_row, ci).number_format = F.MONEY_FORMAT
    ws = wb.create_sheet("직원명부")
    _header(ws, ["사번", "성명", "부서"], [8, 10, 10])
    seen = set()
    for x in rows:
        if x["사번"] not in seen:
            seen.add(x["사번"])
            ws.append([x["사번"], x["성명"], x["부서"]])
    wb.properties.title = f"{company} 급여대장"
    _save(wb, path)


def payroll_view(rows):
    """검사기(checks.py)용 급여대장 자료: 귀속월·지급월·부서·금액."""
    return [{"귀속": x["귀속연월"], "지급월": f"{x['지급일']:%Y-%m}", "부서": x["부서"], "금액": x["지급합계"]} for x in rows]


def all_text(path):
    wb = load_workbook(path, read_only=True)
    out = [ws.title for ws in wb]
    hidden = [ws.title for ws in wb if ws.sheet_state != "visible"]
    for ws in wb:
        for row in ws.iter_rows(values_only=True):
            out += [str(v) for v in row if isinstance(v, str)]
    out += [str(wb.properties.title or ""), str(wb.properties.subject or ""), str(wb.properties.keywords or ""),
            str(wb.properties.description or "")]
    wb.close()
    return out, hidden


def view_from_ledger(L):
    lines = []
    for e in L.sorted_entries():
        for l in e.lines:
            lines.append({"date": e.date, "jv": e.jv, "account": l.account, "code": F.wehago_code(l.account, A.ORDER),
                          "dr": l.dr, "cr": l.cr, "party": l.party, "memo": l.memo})
    accts, cl = used_accounts(L)
    bal = {a: {"nature": A.nature(a), "open": L.opening.get(a, 0), "close": cl[a]} for a in accts}
    return {"lines": lines, "balances": bal, "company": dict(L.company)}


# ── 정답지 ──────────────────────────────────────────────────
LOC_HEAD = [f"위치{i}" for i in range(1, N_PRI + 1)] + [f"보조위치{i}" for i in range(1, N_AUX + 1)]
LOC_NOTE = ("위치 표기는 탐지 스킬의 location-convention.md를 따른다. 위치1~4 = 담당자가 고칠 곳(전표번호, "
            "전표가 없으면 수정분개에 들어갈 계정). 보조위치 = 판단 근거가 된 계정·전표로, 탐지 스킬이 여기를 "
            "적어도 맞은 것으로 인정한다.")


def _loc_cells(it):
    pri, aux = list(it["locs"]), list(it.get("aux", []))
    if len(pri) > N_PRI or len(aux) > N_AUX:
        raise ValueError(f"위치 칸이 모자람: {pri} / {aux}")
    return pri + [""] * (N_PRI - len(pri)) + aux + [""] * (N_AUX - len(aux))


def write_answer(path, errors, traps, verify_rows, cond_rows):
    wb = _new_wb()
    ws = wb.create_sheet("심은 오류")
    _header(ws, ["번호", "오류 유형", "방식", "기대 판정"] + LOC_HEAD + ["무엇을 어떻게 틀리게 했나", "바른 처리"],
            [7, 22, 10, 14] + [13] * N_LOC + [60, 60])
    for e in errors:
        ws.append([e["code"], e["name"], e["variant"] or "", e["expected"]] + _loc_cells(e)
                  + [e["how"], e["correct"]])
    if not errors:
        ws.append(["없음", "이 장부에는 심은 오류가 없다(깨끗한 장부). 탐지 스킬이 낸 경보는 모두 잘못 경보다."])
    ws.cell(ws.max_row + 2, 1, LOC_NOTE)

    ws = wb.create_sheet("심은 함정")
    _header(ws, ["함정", "관련 번호", "내용"] + LOC_HEAD + ["구분", "왜 정상인가"],
            [16, 9, 34] + [13] * N_LOC + [22, 80])
    for t in traps:
        kind = "사람 판단 함정('확인 필요'로 떠도 검토에서 제외해야 정상)" if t.get("judgement") else "기준에 안 걸리는 함정"
        ws.append([t["code"], t["related"], t["name"]] + _loc_cells(t) + [kind, t["why"]])

    ws = wb.create_sheet("검증 결과")
    _header(ws, ["검증 항목", "결과", "내용"], [36, 8, 110])
    for row in verify_rows:
        ws.append(row)

    ws = wb.create_sheet("생성 조건")
    _header(ws, ["항목", "값"], [22, 100])
    for row in cond_rows:
        ws.append(row)
    for sh in wb:
        for row in sh.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    _save(wb, path)


# ── 채점표 ──────────────────────────────────────────────────
def _in_list(item, lst):
    """쉼표로 나열한 위치 목록(lst)에 위치 하나(item)가 들어 있는가. 띄어쓰기는 무시."""
    return (f'ISNUMBER(SEARCH(","&SUBSTITUTE({item}," ","")&",",'
            f'","&SUBSTITUTE(SUBSTITUTE({lst}," ",""),"，",",")&","))')


def write_score(path, errors, traps, title):
    wb = _new_wb()
    loc_cols = [get_column_letter(4 + i) for i in range(N_LOC)]      # D..J
    res_col = get_column_letter(4 + N_LOC)                            # K
    det_a, det_b = f"탐지결과!$A$2:$A${DET_ROWS + 1}", f"탐지결과!$B$2:$B${DET_ROWS + 1}"

    ws = wb.create_sheet("요약")
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 70
    ws["A1"] = f"채점표 — {title}"
    ws["A1"].font = Font(bold=True, size=13)
    nrow = max(len(errors) + len(traps) + 1, 2)
    rng_kind = f"정답!$A$2:$A${nrow}"
    rng_res = f"정답!${res_col}$2:${res_col}${nrow}"
    det_d = f"탐지결과!$D$2:$D${DET_ROWS + 1}"
    rows = [
        ("심은 오류 수", f'=COUNTIF({rng_kind},"오류")', ""),
        ("찾은 것", f'=COUNTIFS({rng_kind},"오류",{rng_res},"찾음")', "번호가 같고 위치가 하나라도 정답지와 맞은 오류 수"),
        ("놓친 것", "=B3-B4", ""),
        ("탐지 스킬이 낸 경보 수", f'=COUNTIF({det_d},"?*")', "탐지결과 시트에 붙여넣은 줄 수(한 줄 = 지적 한 건)"),
        ("경보 중 정답", f'=COUNTIF({det_d},"정답")', ""),
        ("잘못 경보", f'=COUNTIF({det_d},"잘못 경보*")', "정답지에 없는 것을 오류라고 한 줄 수(함정에 속은 것 포함)"),
        ("함정에 속은 수", f'=COUNTIFS({rng_kind},"함정",{rng_res},"속음*")', "함정 중 오류로 잘못 지적된 것"),
        ("탐지율", '=IF(B3=0,"오류 없는 장부",B4/B3)', "찾은 것 ÷ 심은 오류 수 (오류 없는 장부면 잘못 경보 수만 본다)"),
        ("경보 정확도", '=IF(B6=0,"",B7/B6)', "경보 중 정답 ÷ 낸 경보 수"),
    ]
    for i, (a, b, c) in enumerate(rows, 3):
        ws.cell(i, 1, a).font = BOLD
        ws.cell(i, 2, b)
        ws.cell(i, 3, c)
    ws["B10"].number_format = "0.0%"
    ws["B11"].number_format = "0.0%"
    guide = [
        "사용법",
        "1) '탐지결과' 시트 A열(번호)·B열(위치)에 탐지 스킬 결과를 한 건에 한 줄씩 붙여넣는다. C열은 설명(자유).",
        "2) 번호는 판단기준표 번호(B-1~B-6, A-1~A-3). 위치는 전표번호(예: J0123)나 계정과목이고,",
        "   여러 개면 쉼표로 나열한다(예: 감가상각비, 감가상각누계액(비품)). 하나라도 정답 위치와 맞으면 정답.",
        "3) 위치 표기 약속은 탐지 스킬의 location-convention.md와 같다(주 위치 = 고칠 곳, 보조 위치 = 근거 계정도 인정).",
        "4) 판정과 이 요약은 수식으로 자동 계산된다. '정답' 시트에서 오류별 찾음/놓침을 볼 수 있다.",
        "5) 이 파일과 정답지는 탐지 스킬에게 보여주면 안 된다.",
    ]
    for i, g in enumerate(guide, 14):
        ws.cell(i, 1, g).font = BOLD if i == 14 else Font()

    ws = wb.create_sheet("정답")
    _header(ws, ["구분", "번호", "이름"] + LOC_HEAD + ["결과"], [7, 7, 30] + [13] * N_LOC + [16])
    r = 2
    for kind, items in (("오류", errors), ("함정", traps)):
        for it in items:
            num = it["code"] if kind == "오류" else it["related"]
            ws.append([kind, num, it["name"] if kind == "오류" else f'{it["code"]}: {it["name"]}'] + _loc_cells(it))
            terms = "+".join(f'IF({c}{r}="",0,SUMPRODUCT(({det_a}=$B{r})*{_in_list(f"{c}{r}", det_b)}))'
                             for c in loc_cols)
            ok, ng = ("찾음", "놓침") if kind == "오류" else ("속음(잘못 경보)", "통과")
            ws[f"{res_col}{r}"] = f'=IF(({terms})>0,"{ok}","{ng}")'
            r += 1

    ws = wb.create_sheet("탐지결과")
    _header(ws, ["번호", "위치(쉼표로 여러 개 가능)", "내용(자유)", "판정(자동)"], [8, 34, 60, 18])
    ans_a, ans_b = f"정답!$A$2:$A${nrow}", f"정답!$B$2:$B${nrow}"
    for rr in range(2, DET_ROWS + 2):
        def match(kind):
            return "+".join(
                f'SUMPRODUCT(({ans_a}="{kind}")*({ans_b}=$A{rr})*(정답!${c}$2:${c}${nrow}<>"")'
                f'*{_in_list(f"정답!${c}$2:${c}${nrow}", f"$B{rr}")})' for c in loc_cols)
        ws[f"D{rr}"] = (f'=IF(AND($A{rr}="",$B{rr}=""),"",IF($B{rr}="","잘못 경보(위치 없음)",'
                        f'IF(({match("오류")})>0,"정답",IF(({match("함정")})>0,"잘못 경보(함정)","잘못 경보"))))')
    _save(wb, path)
