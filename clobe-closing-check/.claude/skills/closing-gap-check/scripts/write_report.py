"""점검 결과 보고서(엑셀) 작성 스크립트. 검증을 통과해야만 보고서를 만든다. (스킬 v3.9)

사용법:
    python write_report.py <점검후보.json> <검토결과.json> <보고서.xlsx>
    python write_report.py <점검후보.json> <검토결과.json> --check     (보고서를 만들지 않고 검증만)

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
5. 검토 의견은 2문장 이하다(v3.6: 담당자가 바로 읽도록. 세법 효과 설명은 '세법 근거' 칸에 이미 있다)
"""
import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

for _s in (sys.stdout, sys.stderr):  # 윈도우 콘솔에서도 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

FONT = "맑은 고딕"
# 담당자가 먼저 볼 순서: 장부 수치로 결론 나는 것 → 세무 리스크 → 사람이 판단할 것 → 정리할 잔액
# v3.5: 결산 전 장부의 '결산정리 필요'(결산 때 할 일)는 세무 리스크와 같은 2순위 — 기록 오류를 먼저 바로잡고 결산정리를 한다
PRIORITY = {"누락 의심": 1, "오류 의심": 1, "중복 의심": 1, "세무 리스크 경고": 2, "결산정리 필요": 2, "제출 예정": 2,
            "확인 필요": 3, "정리 필요": 4}
PRIORITY_LABEL = {1: "1 (먼저)", 2: "2", 3: "3", 4: "4"}
CODE_ORDER = ["B-1", "B-2", "B-3", "B-4", "B-5", "B-6", "B-7", "B-8", "B-9", "B-10", "A-1", "A-2", "A-3", "E-1", "E-2",
              "W-1", "W-2", "W-3", "K-1", "K-2", "K-3"]
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD = PatternFill("solid", fgColor="1F4E78")
WRAP = Alignment(wrap_text=True, vertical="top")
COLOR = {"누락 의심": "C00000", "오류 의심": "C00000", "중복 의심": "C00000",
         "세무 리스크 경고": "C00000", "결산정리 필요": "375623", "제출 예정": "375623", "확인 필요": "B26A00", "정리 필요": "1F4E78"}
FIXED = ["기준", "오류 유형", "판정", "위치", "근거 데이터", "금액", "회계 근거", "세법 근거"]
NUM = re.compile(r"\d{1,3}(?:,\d{3})+|\d{4,}")
MAX_SENTENCES = 2
SENT_END = re.compile(r"(?<=[.!?])\s+")   # 마침표·물음표 뒤 띄어쓰기에서 문장을 나눈다(0.5%·J0094 같은 숫자 속 점은 안 나뉨)


def timing(f, pre):
    """v3.8: 지적 사항을 언제 처리하는지. 판정은 바꾸지 않고 처리 시점만 나눠 보여 준다."""
    v = f["판정"]
    if v == "결산정리 필요":
        return "결산 때"
    if v == "제출 예정":
        return "제출 기한 전"
    if f["기준"] == "K-3" or (f["기준"] == "K-2" and v == "세무 리스크 경고"):
        return "법인세 신고 때"   # v3.9: 손금불산입은 장부를 고치지 않고 세무조정으로 처리한다
    if f["기준"] == "B-9" and pre:
        return "2기 확정신고 뒤"   # 결산 전에는 제2기 확정신고(다음 해 1월 25일) 전이라 잔액이 남아 있는 게 보통이다
    if v == "정리 필요":
        return "결산 때"
    return "지금 확인"


def sentence_count(text):
    return len([s for s in SENT_END.split(str(text or "").strip()) if s.strip()])


VOUCHER = re.compile(r"(?<![\d,])\d{4}-\d{5}(?![\d,])|(?<![A-Za-z0-9])[A-Z]\d{3,}(?!\d)")   # 위하고 '월일-번호'·J0123 같은 전표번호


def nums(text):
    """글 속의 금액 숫자. 쉼표 없는 1900~2100 사이 네 자리 숫자는 연도로 보고 뺀다.
    v3.7: 전표번호(0825-50004, J0094)는 금액이 아니므로 먼저 지운다(의견에 전표를 적었다고 검증에 실패하지 않게)."""
    out = set()
    for x in NUM.findall(VOUCHER.sub(" ", str(text or ""))):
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
        elif sentence_count(b.get("검토 의견")) > MAX_SENTENCES:
            errs.append(f"{k}: '검토 의견'이 {sentence_count(b.get('검토 의견'))}문장 — {MAX_SENTENCES}문장 이하로 줄일 것"
                        "(왜 의심하는지 + 담당자가 확인할 것. 세법 효과 설명은 '세법 근거' 칸에 이미 있으니 빼기)")
        allowed = nums(a.get("근거 데이터")) | ({abs(int(a["금액"]))} if a.get("금액") is not None else set())
        for fld in ("수정분개 제안", "검토 의견"):
            extra = {n for n in nums(b.get(fld)) if n >= 1000} - allowed
            if extra:
                errs.append(f"{k}: '{fld}'에 점검 결과에 없는 금액 {sorted(extra)} — 쓸 수 있는 금액: "
                            f"{', '.join(f'{x:,}' for x in sorted(allowed)) or '없음'} (장부에서 직접 찾은 금액은 쓰지 말고, "
                            "정할 수 없으면 '금액은 … 후 확정'으로 쓸 것)")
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
        sys.exit("사용법: python write_report.py <점검후보.json> <검토결과.json> <보고서.xlsx | --check>")
    orig = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    rev = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
    out = sys.argv[3]
    check_only = out == "--check"
    if not check_only and Path(out).exists():
        sys.exit(f"[저장 거부] '{out}' 파일이 이미 있습니다. 덮어쓰지 않습니다. 파일명의 버전을 올려(v1.0 → v1.1) 다시 실행하세요.")
    errs = validate(orig, rev)
    if errs:
        print("[검증 실패] 보고서를 만들지 않았습니다. 검토결과.json을 고친 뒤 다시 실행하세요.")
        for e in errs:
            print(" -", e)
        sys.exit(1)
    if check_only:
        print(f"[검증 통과] 보고서는 만들지 않았습니다(--check). 후보 {len(rev['후보'])}건. 이제 보고서 파일명을 주어 다시 실행하세요.")
        return

    keep = [f for f in rev["후보"] if f["검토"] == "유지"]
    # 우선순위 → 기준 순 → 원래 번호 순으로 정렬(같은 입력이면 항상 같은 순서)
    keep.sort(key=lambda f: (PRIORITY.get(f["판정"], 9),
                             CODE_ORDER.index(f["기준"]) if f["기준"] in CODE_ORDER else 99, f["번호"]))
    drop = [f for f in rev["후보"] if f["검토"] == "제외"]
    wb = Workbook()
    s = wb.active
    s.title = "요약"
    s.column_dimensions["A"].width = 22
    s.column_dimensions["B"].width = 84
    s["A1"] = "결산 점검 결과 요약"
    s["A1"].font = Font(name=FONT, size=14, bold=True)
    by, by_code = {}, {}
    for f in keep:
        by[f["판정"]] = by.get(f["판정"], 0) + 1
        by_code[f["기준"]] = by_code.get(f["기준"], 0) + 1
    by = dict(sorted(by.items(), key=lambda kv: PRIORITY.get(kv[0], 9)))
    code_text = ", ".join(f"{c} {by_code[c]}건" for c in CODE_ORDER if c in by_code) or "없음"
    pre = rev.get("결산 단계") == "결산 전"
    # v3.9: 자료 요청은 스크립트 결과(점검후보.json)를 그대로 쓴다. 증빙 폴더가 없어 건너뛴 W·E도 '점검하지 못한 기준'에 넣어 요약과 맞춘다.
    reqs = orig.get("자료 요청", [])
    skipped = list(rev["점검하지 못한 기준"]) + ([] if rev.get("증빙 폴더") else [
        {"기준": "W-1~W-3, E-1·E-2", "이유": "증빙 폴더(신고내역조회·급여대장)를 주지 않아 원천세 신고자료와 인건비를 점검하지 않음"}])
    by_when = {}
    for f in keep:
        by_when[timing(f, pre)] = by_when.get(timing(f, pre), 0) + 1
    when_text = (", ".join(f"{k} {by_when[k]}건" for k in ("지금 확인", "제출 기한 전", "결산 때", "2기 확정신고 뒤", "법인세 신고 때")
                           if k in by_when) or "없음") + " — 지적 사항 시트 '처리 시점' 열로 거를 수 있음. '근거 금액'은 지적의 근거가 된 잔액·합계이며 고칠 금액이 아님"
    stage_text = ("결산 전 — 결산정리 전 장부로 점검함. 판정이 '결산정리 필요'인 항목은 오류가 아니라 결산 때 해야 할 처리 목록이며, "
                  "수정분개 제안은 결산정리분개 초안입니다(금액은 상각·평가·실사 후 확정)." if pre
                  else f"{rev.get('결산 단계', '결산 후(기본)')} — 결산을 마친 장부로 보고 점검함")
    info = [
        ("점검한 장부", Path(str(rev["장부"]).replace("\\", "/")).name), ("결산일", rev["결산일"]),
        ("결산 단계", stage_text),
        ("전표 줄 수 / 계정 수", f"{rev['전표 줄 수']} / {rev['계정 수']}"),
        ("지적 사항 (판정별)", f"{len(keep)}건 " + (", ".join(f"{k} {v}건" for k, v in by.items()) if by else "")),
        ("지적 사항 (기준별)", code_text),
        ("지적 사항 (처리 시점별)", when_text),
        ("보는 순서", "지적 사항 시트는 우선순위 1(누락·오류·중복 의심) → 2(세무 리스크" + (", 결산정리 필요" if pre else "")
         + (", 제출 예정" if any(f["판정"] == "제출 예정" for f in keep) else "")
         + ") → 3(확인 필요) → 4(정리 필요) 순으로 정렬돼 있습니다."),
        ("원천세 신고자료", f"증빙 폴더 '{rev['증빙 폴더']}'의 신고내역조회·급여대장으로 지급명세서(W-1), 원천세 신고 금액(W-2), "
         "지방소득세 특별징수(W-3)와 인건비(E-1 누락·E-2 제조원가 분류)를 함께 점검함. '제출 예정'은 자료 기준일 현재 기한 전인 할 일"
         if rev.get("증빙 폴더") else "증빙 폴더를 주지 않아 원천세 신고자료(W-1~W-3)와 인건비(E-1·E-2)는 점검하지 않음"),
        ("자료 요청", f"{len(reqs)}건 — 장부만으로는 판정할 수 없어 받아야 할 자료(계정 체크리스트). '자료 요청 목록' 시트 참고"
         if reqs else "0건 — 계정 체크리스트에서 따로 받아야 할 자료 없음"),
        ("검토 후 제외한 후보", f"{len(drop)}건"),
        ("정상으로 본 예외", f"{len(rev['정상으로 본 예외'])}건"),
        ("점검하지 못한 기준", f"{len(skipped)}건 — 이 항목은 '오류 없음'이 아니라 '확인 못 함'입니다"),
        ("데이터 참고사항", f"{len(rev['데이터 참고사항'])}건"),
        ("찾은 오류의 처리", "당기 결산 중 발견한 것은 결산 전에 수정분개(실무 안내 [규정 없음]). 전기 이전 오류는 당기 영업외손익 중 "
                         "전기오류수정손익으로 보고하고, 중대한 오류는 자산·부채·자본의 기초금액에 반영하며 비교재무제표를 작성하면 "
                         "해당 기간 항목을 재작성: 일반기업회계기준 제5장 문단 5.19 [확인 2026-11-15 회계위키]."),
        ("점검 전제", "일반기업회계기준을 적용하는 비상장 법인의 12월 결산 장부. 그중 외부감사 대상 중소기업(중소기업기본법)은 제31장 중소기업 특례(31.10 내용연수, 31.12 법인세비용)를 쓸 수 있어 이를 고려함(적용 범위 31.2: 상장법인·증권신고서 제출법인·사업보고서 제출대상법인·금융회사 등 제외) [확인 2026-11-15 회계위키]. K-IFRS 적용 기업·금융회사·개인사업자 장부는 범위 밖이라 결과를 참고용으로만 보고 해당 기준으로 다시 검토해야 함(예: K-IFRS 법인의 감가상각비 손금산입 특례, 법인세법 제23조 제2항 [확인 2026-11-15 세법DB]). 31.10·31.12 [확인 2026-11-14 회계위키]"),
        ("이 점검의 한계", "장부만 보며 통장·증빙과 대조하지 않음(거래 누락 자체는 못 찾음). 금액 부족은 대손충당금(B-4③)만 보고, 감가상각비·퇴직급여·기말 재고·법인세·외화환산의 적정 금액은 계산하지 않고 처리했는지만 봄. 부가세는 신고서 금액과 대조하지 않음. 미사용 연차수당(문단 21.5의2 [확인 2026-11-15 회계위키])·성과상여금(감리지적사례 KICPA-2025-14 [확인 2026-11-15 회계위키]) 같은 발생주의 추가 항목은 장부에 근무·성과 정보가 없어 점검하지 않음. 계정 체크리스트(K)는 시범 단계라 기업업무추진비(매입세액 공제·적격증빙·한도)와 기부금(자료 요청)만 있음. 비정상 잔액(A-3)의 원인 후보 전표와 결산월 이자(B-2)의 경과 이자는 장부로 계산한 추정치라 원 증빙·약정서로 확정해야 함. 이 도구의 정확도는 생성한 시험 장부로 검증했고, 기업이 제공한 가상 장부(위하고 형식 3개사, 결산 전)로는 읽기·점검이 되는지까지만 확인함(정답 대조 없음). 실제 회사 장부로는 아직 검증하지 않음."),
        ("주의", "AI 점검 결과이며 최종 판단은 담당자가 합니다. '지적 사항' 시트의 담당자 확인 칸에 맞음/오탐/보류를 표시해 주세요."),
    ]
    for i, (k, v) in enumerate(info, 3):
        a, b = s.cell(row=i, column=1, value=k), s.cell(row=i, column=2, value=v)
        a.font = Font(name=FONT, bold=True)
        b.font = Font(name=FONT)
        a.alignment = b.alignment = WRAP
        a.border = b.border = BORDER

    w = wb.create_sheet("지적 사항")
    # v3.8: '금액'은 고칠 금액이 아니라 지적의 근거가 된 잔액·합계라 '근거 금액'으로 부른다.
    #       '처리 시점'으로 지금 바로잡을 것과 결산 때·신고 뒤에 할 것을 나눈다.
    hd = ["우선순위", "번호", "기준", "오류 유형", "판정", "처리 시점", "위치", "근거 데이터", "근거 금액", "검토 의견",
          "수정분개 제안", "참고 자료", "회계 근거", "세법 근거", "담당자 확인", "담당자 메모"]

    def ref_text(f):
        v = str(f.get("참고 자료", "") or "").strip()
        if v:
            return v
        return "미조회" if f["판정"] == "확인 필요" else ""

    rows = [[PRIORITY_LABEL.get(PRIORITY.get(f["판정"], 9), "-"), f["번호"], f["기준"], f["오류 유형"], f["판정"],
             timing(f, pre), f["위치"], f["근거 데이터"], f.get("금액"), f.get("검토 의견", ""),
             f.get("수정분개 제안", f["바른 처리 예"]), ref_text(f), f["회계 근거"], f["세법 근거"], "", ""] for f in keep]
    table(w, hd, rows, [9, 7, 7, 18, 13, 16, 26, 44, 14, 40, 36, 34, 30, 34, 11, 24])
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for r in range(2, len(rows) + 2):
        c = w.cell(row=r, column=5)
        c.font = Font(name=FONT, size=10, bold=True, color=COLOR.get(c.value, "000000"))
        w.cell(row=r, column=15).fill = yellow
        w.cell(row=r, column=16).fill = yellow
    if rows:
        dv = DataValidation(type="list", formula1='"맞음,오탐,보류"', allow_blank=True)
        w.add_data_validation(dv)
        dv.add(f"O2:O{len(rows) + 1}")
        w.auto_filter.ref = f"A1:P{len(rows) + 1}"

    def or_none(rows_, width, text):
        """v3.4: 비어 있는 시트에도 '해당 없음' 한 줄을 넣어, 빈 시트가 '확인 안 함'인지 '해당 없음'인지 구분되게 한다."""
        return rows_ or [[text] + [""] * (width - 1)]

    if not rows:
        w.cell(row=2, column=1, value="해당 없음 — 점검한 기준에서 지적할 항목이 없습니다. '점검하지 못한 기준' 시트도 함께 확인하세요.").font = Font(name=FONT, size=10)
    sk = wb.create_sheet("점검하지 못한 기준")
    table(sk, ["기준", "이유"], or_none([[x["기준"], x["이유"]] for x in skipped], 2,
                                       "해당 없음 — 모든 기준을 점검함"), [24, 90])
    rq = wb.create_sheet("자료 요청 목록")
    table(rq, ["체크리스트", "계정", "체크 항목", "필요한 자료", "이유", "관련 금액"],
          or_none([[x["코드"], x["계정"], x["체크 항목"], x["필요한 자료"], x["이유"], x.get("관련 금액")] for x in reqs], 6,
                  "해당 없음 — 계정 체크리스트에서 따로 받아야 할 자료 없음"), [11, 14, 40, 34, 60, 14])
    e = wb.create_sheet("정상으로 본 예외")
    table(e, ["기준", "내용", "정상으로 본 이유"],
          or_none([[x["기준"], x["내용"], x["정상으로 본 이유"]] for x in rev["정상으로 본 예외"]], 3,
                  "해당 없음 — 예외로 넘긴 항목이 없음"), [8, 30, 70])
    x = wb.create_sheet("제외한 후보")
    table(x, ["번호", "기준", "위치", "근거 데이터", "제외 이유"],
          or_none([[f["번호"], f["기준"], f["위치"], f["근거 데이터"], f.get("검토 의견", "")] for f in drop], 5,
                  "해당 없음 — 검토 단계에서 제외한 후보가 없음"), [7, 7, 26, 50, 50])
    n = wb.create_sheet("데이터 참고사항")
    table(n, ["내용"], or_none([[t] for t in rev["데이터 참고사항"]], 1, "해당 없음 — 장부 형식·잔액에 특이사항 없음"), [110])

    wb.save(out)
    print(f"[검증 통과] 보고서 저장: {out} (지적 {len(keep)}건, 제외 {len(drop)}건, 점검 못 함 {len(skipped)}건, 자료 요청 {len(reqs)}건)")


if __name__ == "__main__":
    main()
