"""점검 결과 보고서(엑셀) 작성 스크립트. 검증을 통과해야만 보고서를 만든다.

사용법:
    python write_report.py <점검후보.json> <검토결과.json> <보고서.xlsx>

<점검후보.json>은 check_ledger.py가 만든 원본, <검토결과.json>은 Claude가 후보마다
아래 필드를 채운 파일이다.
    "검토": "유지" 또는 "제외"                 (필수)
    "검토 의견": 한두 문장                      (필수)
    "수정분개 제안": 예) "(차) 감가상각비 / (대) 감가상각누계액, 금액은 상각 계산 후 확정"
    "참고 자료": 회계기준 확인 에이전트가 찾은 문단·질의회신 (선택)

검증 (하나라도 어기면 보고서를 만들지 않고 종료 코드 1):
1. 원본과 후보 번호 목록이 같다 (추가·삭제 금지)
2. 기준·판정·위치·근거 데이터·금액·근거 문구를 바꾸지 않았다
3. 검토는 유지/제외 중 하나이고 검토 의견이 비어 있지 않다
4. 수정분개 제안·검토 의견에 나온 1,000 이상 숫자는 그 후보의 금액 또는 근거 데이터에 있는 숫자여야 한다
"""
import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

FONT = "맑은 고딕"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD = PatternFill("solid", fgColor="1F4E78")
WRAP = Alignment(wrap_text=True, vertical="top")
COLOR = {"누락 의심": "C00000", "오류 의심": "C00000", "중복 의심": "C00000",
         "세무 리스크 경고": "C00000", "확인 필요": "B26A00", "정리 필요": "1F4E78"}
FIXED = ["기준", "오류 유형", "판정", "위치", "근거 데이터", "금액", "회계 근거", "세법 근거"]
NUM = re.compile(r"\d{1,3}(?:,\d{3})+|\d{4,}")


def nums(text):
    """글 속의 금액 숫자. 쉼표 없는 1900~2100 사이 네 자리 숫자는 연도로 보고 뺀다."""
    out = set()
    for x in NUM.findall(str(text or "")):
        if "," not in x and len(x) == 4 and 1900 <= int(x) <= 2100:
            continue
        out.add(int(x.replace(",", "")))
    return out


def validate(orig, rev):
    errs = []
    o = {f["번호"]: f for f in orig["후보"]}
    r = {f.get("번호"): f for f in rev["후보"]}
    if set(o) != set(r):
        errs.append(f"후보 번호가 원본과 다름: 추가 {sorted(set(r) - set(o))}, 빠짐 {sorted(set(o) - set(r))}")
    for k in sorted(set(o) & set(r)):
        a, b = o[k], r[k]
        for fld in FIXED:
            if a.get(fld) != b.get(fld):
                errs.append(f"{k}: '{fld}'를 바꿈 (원본 {a.get(fld)!r} → {b.get(fld)!r})")
        if b.get("검토") not in ("유지", "제외"):
            errs.append(f"{k}: '검토'는 유지/제외 중 하나여야 함 (현재 {b.get('검토')!r})")
        if not str(b.get("검토 의견", "")).strip():
            errs.append(f"{k}: '검토 의견'이 비어 있음")
        allowed = nums(a.get("근거 데이터")) | ({abs(int(a["금액"]))} if a.get("금액") is not None else set())
        for fld in ("수정분개 제안", "검토 의견"):
            extra = {n for n in nums(b.get(fld)) if n >= 1000} - allowed
            if extra:
                errs.append(f"{k}: '{fld}'에 점검 결과에 없는 금액 {sorted(extra)} (스크립트가 계산한 금액만 쓸 것)")
    for key in ("정상으로 본 예외", "점검하지 못한 기준", "데이터 참고사항"):
        if orig.get(key) != rev.get(key):
            errs.append(f"'{key}'를 바꿈 (원본 그대로 두어야 함)")
    return errs


def table(ws, headers, rows, widths):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = HEAD
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = widths[c - 1]
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = Font(name=FONT, size=10)
            cell.alignment = WRAP
            cell.border = BORDER
            if isinstance(v, (int, float)):
                cell.number_format = "#,##0"
    ws.freeze_panes = "A2"


def main():
    if len(sys.argv) != 4:
        sys.exit("사용법: python write_report.py <점검후보.json> <검토결과.json> <보고서.xlsx>")
    orig = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    rev = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
    out = sys.argv[3]
    errs = validate(orig, rev)
    if errs:
        print("[검증 실패] 보고서를 만들지 않았습니다. 검토결과.json을 고친 뒤 다시 실행하세요.")
        for e in errs:
            print(" -", e)
        sys.exit(1)

    keep = [f for f in rev["후보"] if f["검토"] == "유지"]
    drop = [f for f in rev["후보"] if f["검토"] == "제외"]
    wb = Workbook()
    s = wb.active
    s.title = "요약"
    s.column_dimensions["A"].width = 22
    s.column_dimensions["B"].width = 84
    s["A1"] = "결산 점검 결과 요약"
    s["A1"].font = Font(name=FONT, size=14, bold=True)
    by = {}
    for f in keep:
        by[f["판정"]] = by.get(f["판정"], 0) + 1
    info = [
        ("점검한 장부", rev["장부"]), ("결산일", rev["결산일"]),
        ("전표 줄 수 / 계정 수", f"{rev['전표 줄 수']} / {rev['계정 수']}"),
        ("지적 사항", f"{len(keep)}건 " + (", ".join(f"{k} {v}건" for k, v in by.items()) if by else "")),
        ("검토 후 제외한 후보", f"{len(drop)}건"),
        ("정상으로 본 예외", f"{len(rev['정상으로 본 예외'])}건"),
        ("점검하지 못한 기준", f"{len(rev['점검하지 못한 기준'])}건 — 이 항목은 '오류 없음'이 아니라 '확인 못 함'입니다"),
        ("데이터 참고사항", f"{len(rev['데이터 참고사항'])}건"),
        ("찾은 오류의 처리", "당기 결산 중 발견한 것은 결산 전에 수정분개. 전기 이전 오류는 일반기업회계기준 제5장 문단 5.19에 따라 전기오류수정손익(중대한 오류는 비교재무제표 재작성)."),
        ("점검 전제", "일반기업회계기준을 적용하는 중소 법인의 12월 결산 장부를 전제로 함. K-IFRS 적용 법인은 감가상각비 손금산입 특례(법인세법 제23조 제2항) 등 세법 처리가 다를 수 있음."),
        ("이 점검의 한계", "장부만 보며 통장·증빙과 대조하지 않음(거래 누락 자체는 못 찾음). 감가상각비·대손충당금·퇴직급여·기말 재고·법인세·외화환산의 적정 금액은 계산하지 않고, 처리했는지만 봄. 부가세는 신고서 금액과 대조하지 않음."),
        ("주의", "AI 점검 결과이며 최종 판단은 담당자가 합니다. '지적 사항' 시트의 담당자 확인 칸에 맞음/오탐/보류를 표시해 주세요."),
    ]
    for i, (k, v) in enumerate(info, 3):
        a, b = s.cell(row=i, column=1, value=k), s.cell(row=i, column=2, value=v)
        a.font = Font(name=FONT, bold=True)
        b.font = Font(name=FONT)
        a.alignment = b.alignment = WRAP
        a.border = b.border = BORDER

    w = wb.create_sheet("지적 사항")
    hd = ["번호", "기준", "오류 유형", "판정", "위치", "근거 데이터", "금액", "검토 의견", "수정분개 제안",
          "참고 자료", "회계 근거", "세법 근거", "담당자 확인", "담당자 메모"]
    rows = [[f["번호"], f["기준"], f["오류 유형"], f["판정"], f["위치"], f["근거 데이터"], f.get("금액"),
             f.get("검토 의견", ""), f.get("수정분개 제안", f["바른 처리 예"]), f.get("참고 자료", ""),
             f["회계 근거"], f["세법 근거"], "", ""] for f in keep]
    table(w, hd, rows, [7, 7, 18, 13, 26, 44, 14, 40, 36, 34, 30, 34, 11, 24])
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for r in range(2, len(rows) + 2):
        c = w.cell(row=r, column=4)
        c.font = Font(name=FONT, size=10, bold=True, color=COLOR.get(c.value, "000000"))
        w.cell(row=r, column=13).fill = yellow
        w.cell(row=r, column=14).fill = yellow
    if rows:
        dv = DataValidation(type="list", formula1='"맞음,오탐,보류"', allow_blank=True)
        w.add_data_validation(dv)
        dv.add(f"M2:M{len(rows) + 1}")
        w.auto_filter.ref = f"A1:N{len(rows) + 1}"

    sk = wb.create_sheet("점검하지 못한 기준")
    table(sk, ["기준", "이유"], [[x["기준"], x["이유"]] for x in rev["점검하지 못한 기준"]], [24, 90])
    e = wb.create_sheet("정상으로 본 예외")
    table(e, ["기준", "내용", "정상으로 본 이유"],
          [[x["기준"], x["내용"], x["정상으로 본 이유"]] for x in rev["정상으로 본 예외"]], [8, 30, 70])
    x = wb.create_sheet("제외한 후보")
    table(x, ["번호", "기준", "위치", "근거 데이터", "제외 이유"],
          [[f["번호"], f["기준"], f["위치"], f["근거 데이터"], f.get("검토 의견", "")] for f in drop], [7, 7, 26, 50, 50])
    n = wb.create_sheet("데이터 참고사항")
    table(n, ["내용"], [[t] for t in rev["데이터 참고사항"]], [110])

    wb.save(out)
    print(f"[검증 통과] 보고서 저장: {out} (지적 {len(keep)}건, 제외 {len(drop)}건, 점검 못 함 {len(rev['점검하지 못한 기준'])}건)")


if __name__ == "__main__":
    main()
