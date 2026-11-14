"""3단계 보고서 — 검토 결과를 검증하고, 통과해야만 엑셀 보고서를 만든다.

사용법 (윈도우·맥 같음):
    python write_report.py <점검후보.json> <검토결과.json> <보고서.xlsx>

<검토결과.json>은 점검후보.json을 복사해 후보마다 아래만 채운 파일이다.
    "검토": "유지" 또는 "제외"   (필수)
    "검토 의견": 한두 문장        (필수)
    "수정분개 제안": 예) "(차) 감가상각비 / (대) 감가상각누계액 — 금액은 상각 계산 후 확정"
    "참고 자료": 회계위키 문단·질의회신 (판정이 '확인 필요'인 항목에 붙인다. 못 찾으면 비워 둔다 → 보고서에 '미조회')

검증 (하나라도 어기면 보고서를 만들지 않고 종료 코드 1)
1. 후보 번호 목록이 원본과 같다(추가·삭제 금지)
2. 기준·판정·위치·근거 데이터·금액·근거 문구를 바꾸지 않았다
3. 검토는 유지/제외이고 검토 의견이 비어 있지 않다
4. 수정분개 제안·검토 의견의 1,000 이상 숫자는 그 후보의 금액·근거 데이터에 있는 숫자다
5. 정상으로 본 예외·점검하지 못한 기준·데이터 참고사항·판단 기준 버전을 바꾸지 않았다
같은 이름 보고서가 있으면 덮어쓰지 않는다.
"""
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import VERSION, fail, load_citations, read_json, utf8_console  # noqa: E402
from rules import CRITERIA_ORDER  # noqa: E402

FONT = "맑은 고딕"
FIXED = ["기준", "오류 유형", "판정", "위치", "근거 데이터", "금액", "회계 근거", "세법 근거"]
TOP_FIXED = ["정상으로 본 예외", "점검하지 못한 기준", "데이터 참고사항", "판단 기준 버전"]
NUM = re.compile(r"\d{1,3}(?:,\d{3})+|\d{4,}")
# 우선순위: 1 = 결산 전에 바로 고칠 것, 2 = 담당자 확인, 3 = 정리
PRIORITY = {"누락 의심": 1, "오류 의심": 1, "중복 의심": 1, "세무 리스크 경고": 1, "확인 필요": 2, "정리 필요": 3}
PRIORITY_TEXT = {1: "1 바로 수정", 2: "2 확인", 3: "3 정리"}
COLOR = {1: "C00000", 2: "B26A00", 3: "1F4E78"}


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
    r = {f.get("번호"): f for f in rev.get("후보", [])}
    if set(o) != set(r):
        errs.append(f"후보 번호가 원본과 다름: 추가 {sorted(set(r) - set(o), key=str)}, 빠짐 {sorted(set(o) - set(r))}")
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
    for key in TOP_FIXED:
        if orig.get(key) != rev.get(key):
            errs.append(f"'{key}'를 바꿈 (원본 그대로 두어야 함)")
    return errs


def sort_key(f):
    return (PRIORITY.get(f["판정"], 9), CRITERIA_ORDER.index(f["기준"]), f["번호"])


def build(rev, out):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="1F4E78")
    wrap = Alignment(wrap_text=True, vertical="top")

    def table(ws, headers, rows, widths):
        for c, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font = Font(name=FONT, bold=True, color="FFFFFF")
            cell.fill = head_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[cell.column_letter].width = widths[c - 1]
        for r, row in enumerate(rows, 2):
            for c, v in enumerate(row, 1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.font = Font(name=FONT, size=10)
                cell.alignment = wrap
                cell.border = border
                if isinstance(v, (int, float)):
                    cell.number_format = "#,##0"
        ws.freeze_panes = "A2"

    keep = sorted([f for f in rev["후보"] if f["검토"] == "유지"], key=sort_key)
    drop = [f for f in rev["후보"] if f["검토"] == "제외"]
    by_verdict = Counter(f["판정"] for f in keep)
    by_code = Counter(f["기준"] for f in keep)
    cit = load_citations()
    wb = Workbook()
    s = wb.active
    s.title = "요약"
    s.column_dimensions["A"].width = 22
    s.column_dimensions["B"].width = 90
    s["A1"] = "결산 점검 결과 요약"
    s["A1"].font = Font(name=FONT, size=14, bold=True)
    verdict_txt = ", ".join(f"{k} {v}건" for k, v in sorted(by_verdict.items(), key=lambda kv: PRIORITY.get(kv[0], 9)))
    code_txt = ", ".join(f"{k} {cit['criteria'][k]['name']} {by_code[k]}건" for k in CRITERIA_ORDER if by_code[k])
    info = [
        ("점검한 장부", rev["장부"]), ("결산일", rev["결산일"]),
        ("판단 기준", f"v{rev.get('판단 기준 버전', VERSION)} (결산정리 누락 B-1~B-10, 기록 오류 A-1~A-3)"),
        ("전표 줄 수 / 계정 수", f"{rev['전표 줄 수']} / {rev['계정 수']}"),
        ("지적 사항(판정별)", f"{len(keep)}건 " + (f"— {verdict_txt}" if keep else "")),
        ("지적 사항(기준별)", code_txt or "없음"),
        ("처리 순서", "'지적 사항' 시트는 우선순위 순(1 바로 수정 → 2 확인 → 3 정리)으로 정렬되어 있습니다."),
        ("검토 후 제외한 후보", f"{len(drop)}건"),
        ("정상으로 본 예외", f"{len(rev['정상으로 본 예외'])}건"),
        ("점검하지 못한 기준", f"{len(rev['점검하지 못한 기준'])}건 — 이 항목은 '오류 없음'이 아니라 '확인 못 함'입니다"),
        ("데이터 참고사항", f"{len(rev['데이터 참고사항'])}건 — 잔액 불일치·읽지 못한 금액이 있으면 결과를 먼저 의심하세요"),
        ("찾은 오류의 처리", cit["error_handling"]["text"]),
        ("점검 전제", "일반기업회계기준을 적용하는 중소 법인의 결산 장부를 전제로 함(제31장 중소기업 특례: 내용연수는 법인세법 등에 따를 수 있고(31.10), "
                    "법인세비용은 법인세법상 납부할 금액으로 할 수 있음(31.12)). K-IFRS 적용 법인·금융회사·연결재무제표는 범위 밖."),
        ("이 점검의 한계", "장부만 보며 통장·증빙과 대조하지 않음(거래 누락 자체는 못 찾음). 감가상각비·퇴직급여·기말 재고·법인세·외화환산의 "
                      "적정 금액은 계산하지 않고 처리했는지만 봄(대손충당금은 장기 미회수 채권 대비 부족 여부까지 봄). 부가세는 신고서와 대조하지 않음. "
                      "연차수당·성과상여금 미계상은 점검하지 않음."),
        ("근거 표시", "근거마다 [확인 날짜 출처] / [원문 미확인] / [규정 없음] / [해당 없음]을 붙였습니다. '원문 미확인'은 담당자가 원문을 확인하세요."),
        ("주의", "AI 점검 결과이며 최종 판단은 담당자가 합니다. '지적 사항' 시트의 담당자 확인 칸에 맞음/오탐/보류를 표시해 주세요."),
    ]
    for i, (k, v) in enumerate(info, 3):
        a, b = s.cell(row=i, column=1, value=k), s.cell(row=i, column=2, value=v)
        a.font = Font(name=FONT, bold=True)
        b.font = Font(name=FONT)
        a.alignment = b.alignment = wrap
        a.border = b.border = border

    w = wb.create_sheet("지적 사항")
    hd = ["우선순위", "번호", "기준", "오류 유형", "판정", "위치", "근거 데이터", "금액", "검토 의견", "수정분개 제안",
          "참고 자료", "회계 근거", "세법 근거", "담당자 확인", "담당자 메모"]
    rows = []
    for f in keep:
        ref = str(f.get("참고 자료", "") or "").strip()
        if not ref and f["판정"] == "확인 필요":
            ref = "미조회(근거 확인 도구 응답 없음 또는 생략)"
        rows.append([PRIORITY_TEXT.get(PRIORITY.get(f["판정"], 9), "-"), f["번호"], f["기준"], f["오류 유형"], f["판정"],
                     f["위치"], f["근거 데이터"], f.get("금액"), f.get("검토 의견", ""), f.get("수정분개 제안") or f["바른 처리 예"],
                     ref, f["회계 근거"], f["세법 근거"], "", ""])
    table(w, hd, rows, [11, 7, 7, 18, 13, 26, 44, 14, 40, 36, 34, 34, 34, 11, 24])
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for r, f in enumerate(keep, 2):
        p = PRIORITY.get(f["판정"], 9)
        for col in (1, 5):
            w.cell(row=r, column=col).font = Font(name=FONT, size=10, bold=True, color=COLOR.get(p, "000000"))
        w.cell(row=r, column=14).fill = yellow
        w.cell(row=r, column=15).fill = yellow
    if rows:
        dv = DataValidation(type="list", formula1='"맞음,오탐,보류"', allow_blank=True)
        w.add_data_validation(dv)
        dv.add(f"N2:N{len(rows) + 1}")
        w.auto_filter.ref = f"A1:O{len(rows) + 1}"

    table(wb.create_sheet("점검하지 못한 기준"), ["기준", "이유"],
          [[x["기준"], x["이유"]] for x in rev["점검하지 못한 기준"]], [24, 90])
    table(wb.create_sheet("정상으로 본 예외"), ["기준", "내용", "정상으로 본 이유"],
          [[x["기준"], x["내용"], x["정상으로 본 이유"]] for x in rev["정상으로 본 예외"]], [8, 30, 70])
    table(wb.create_sheet("제외한 후보"), ["번호", "기준", "위치", "근거 데이터", "제외 이유"],
          [[f["번호"], f["기준"], f["위치"], f["근거 데이터"], f.get("검토 의견", "")] for f in drop], [7, 7, 26, 50, 50])
    table(wb.create_sheet("데이터 참고사항"), ["내용"], [[t] for t in rev["데이터 참고사항"]], [110])
    wb.save(out)
    return keep, drop


def main():
    utf8_console()
    if len(sys.argv) != 4:
        fail("사용법: python write_report.py <점검후보.json> <검토결과.json> <보고서.xlsx>")
    orig, rev, out = read_json(sys.argv[1]), read_json(sys.argv[2]), sys.argv[3]
    if Path(out).exists():
        fail(f"[덮어쓰기 금지] '{out}'가 이미 있습니다. 버전을 올린 파일명(예: _v1.1)으로 다시 실행하세요.")
    errs = validate(orig, rev)
    if errs:
        print("[검증 실패] 보고서를 만들지 않았습니다. 검토결과.json을 고친 뒤 다시 실행하세요.")
        for e in errs:
            print(" -", e)
        sys.exit(1)
    keep, drop = build(rev, out)
    print(f"[검증 통과] 보고서 저장: {out} (지적 {len(keep)}건, 제외 {len(drop)}건, 점검 못 함 {len(rev['점검하지 못한 기준'])}건)")


if __name__ == "__main__":
    main()
