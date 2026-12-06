"""점검 결과 보고서(엑셀) 작성 스크립트. 검증을 통과해야만 보고서를 만든다. (스킬 v3.9)

v3.9: 지적 사항에 '판단 포인트'(어떤 신호로 결산 구멍이라고 봤는지)·'기준 출처'(과제 기본/팀 추가) 열,
'점검 기준 안내' 시트(추가 기준의 취지), 데이터 참고사항을 '먼저 확인할 것 → 판단에 쓴 가정 → 점검 범위 → 장부 읽는 방식'으로 묶어 표시.
v3.8(best/ehcho07, 합치기 2026-11-23): '근거 금액'·'처리 시점' 열과 처리 시점별 요약을 그대로 둔다.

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
CODE_ORDER = ["B-1", "B-2", "B-3", "B-4", "B-5", "B-6", "B-7", "B-8", "B-9", "B-10", "B-11", "B-12", "B-13", "B-14", "B-15", "B-16", "B-17", "B-18",
              "A-1", "A-2", "A-3", "A-4", "E-1", "E-2", "W-1", "W-2", "W-3", "V-1", "V-2",
              "W-4", "T-1", "T-2", "X-1", "X-2", "X-3",
              "M-1", "M-2", "R-1", "R-2", "R-3", "S-1", "S-2", "P-1", "P-2", "P-3", "P-4", "C-1", "C-2", "L-1", "L-2", "X-4", "H-1", "H-3"]   # v4.8: 누적 진단 / v4.3: 업종별 / v4.4: 건설·임대·거래처 오기   # v3.9: 더미 시험 발견 기준 / v4.0: 통장·카드·세금계산서 / v4.1: 세무 리스크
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


ORIGIN_PATH = Path(__file__).resolve().parent.parent / "references" / "criteria-origin.json"


def load_origin():
    """v3.9: 기준별 출처·판단 포인트·추가 취지(설명용). 파일이 없어도 보고서는 만든다."""
    try:
        return json.loads(ORIGIN_PATH.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"기준": {}, "출처 구분": {}}


ORIGIN_LABEL = {"과제": "과제 기본", "추가-결산정리": "팀 추가(결산정리)", "추가-기업요청": "팀 추가(클로브 요청)",
                "추가-특강": "팀 추가(현장 실수)", "추가-업종": "팀 추가(업종별)", "추가-실데이터": "팀 추가(실제 장부)", "추가-누적": "팀 추가(누적 진단)", "추가-블라인드": "팀 추가(블라인드 시험)", "보류": "보류 기준(--extra)"}


def base_code(code):
    """'B-4③'·'B-6②' 같은 세부 번호를 'B-4'로."""
    m = re.match(r"[A-Z]-\d+", str(code or ""))
    return m.group(0) if m else str(code or "")


# v3.9: 데이터 참고사항을 담당자가 읽을 순서로 묶는다. (정규식, 묶음, 한 줄 요약, 담당자가 할 일)
NOTE_GROUPS = ["① 결과를 믿기 전에 먼저 확인", "② 판단에 쓴 가정 (틀리면 결과가 달라짐)", "③ 점검 범위", "④ 장부를 읽은 방식 (참고)"]
NOTE_RULES = [
    (r"^잔액 불일치", 0, "기말 잔액이 장부와 계산값이 다름", "장부 내보내기가 잘렸는지 확인 — 다르면 모든 잔액 판단을 믿기 어려움"),
    (r"^전표 전체 차변", 0, "전표 차변·대변 합계가 다름", "전표가 빠졌거나 잘못 읽힘. 원본을 다시 내보낸 뒤 재점검"),
    (r"결산정리 전 장부일 수 있음", 0, "결산정리 전 장부로 보임", "회사 정보에 결산 단계 '결산 전'을 넣고 다시 점검(지적이 '할 일'로 바뀜)"),
    (r"^자료 기준일이 오늘보다", 0, "자료 기준일이 오늘보다 한참 앞섬", "오늘 점검이면 자료 기준일을 오늘로 넣고 다시 점검 — '제출 예정'이 '누락 의심'으로 바뀔 수 있음"),
    (r"^날짜를 읽을 수 없는", 0, "날짜를 못 읽은 전표 줄이 있음", "제외된 줄이 결산월이면 B-2·B-1 판단이 달라질 수 있음"),
    (r"^결산일 정보가 없어", 1, "결산일을 마지막 전표일로 가정", "12월 결산이 아니면 회사 정보에 결산일을 넣고 다시 점검"),
    (r"^자료 기준일을 받지 않아", 1, "기준일을 마지막 신고 접수일로 가정", "실제 점검일과 다르면 '제출 예정'/'누락 의심'이 바뀜 — 자료 기준일 입력"),
    (r"^이름이 비슷해 자동으로", 1, "비슷한 이름 계정을 점검 대상에 자동 연결", "잘못 묶인 계정이 있으면 알려 주세요(config.json 조정)"),
    (r"^점검 목록에 없지만", 1, "점검 목록 밖의 비슷한 이름 계정", "어느 묶음에 넣을지 정해 주면 다음부터 점검 대상에 포함"),
    (r"^이름은 비슷하지만 계정 성격이 달라", 1, "성격이 달라 자동 연결에서 뺀 계정", "점검 대상이 맞으면 config.json에 직접 추가"),
    (r"^같은 이름 계정의 구분이", 1, "같은 이름 계정의 자산·비용 구분이 다름", "계정과목 시트의 구분을 확인"),
    (r"^인건비 대조", 1, "급여 계상 시점(지급월/귀속월)을 가정", "회사 방침과 다르면 E-1 결과가 달라짐"),
    (r"^기초잔액에 있지만|^계정별 잔액 시트에 없는", 1, "잔액 시트와 계정과목 목록이 어긋남", "계정 성격을 이름으로 추정했으니 확인"),
    (r"^결산 단계 '결산 전'으로", 2, "결산 전 모드로 점검", "'결산정리 필요'는 오류가 아니라 결산 때 할 일"),
    (r"^원천세 신고자료 점검", 2, "원천세 신고자료 점검 범위", "공휴일은 반영하지 않음 — 기한 근처 항목은 달력으로 확인"),
    (r"^인건비 분류\(E-2\)", 2, "같은 원인의 E-2를 한 건으로 묶음", "달별 차이는 지적의 근거 데이터에 있음"),
    (r"^부가세 신고서 대조\(V-1\)", 2, "부가세 신고서와 매입매출장 대조 범위", ""),
    (r"^사업소득은 간이지급명세서", 2, "사업소득 연간 지급명세서는 따로 안 봄", ""),
    (r"^시트 구성", 3, "장부 형식 자동 인식", ""),
    (r"^전표번호가 날짜별", 3, "전표 구분 방식", ""),
    (r"^이름이 같은 계정이", 3, "같은 이름 계정을 합쳐 점검", ""),
    (r"^기말 잔액 칸이 없는", 3, "기말 잔액 = 기초 + 당기 전표", ""),
    (r"^장부 밖에서 받은 회사 정보", 3, "입력받은 회사 정보 사용", ""),
]


def group_notes(notes):
    """데이터 참고사항 → [(묶음, 한 줄 요약, 원문, 할 일)] (묶음 순서대로). 규칙에 없는 글은 ② 가정으로 둔다(숨기지 않음)."""
    out = []
    for t in notes:
        for pat, g, short, todo in NOTE_RULES:
            if re.search(pat, t):
                out.append((g, short or t.split(":")[0].split("(")[0].strip(), t, todo))
                break
        else:
            out.append((1, t[:30] + ("…" if len(t) > 30 else ""), t, "내용을 확인"))
    out.sort(key=lambda x: x[0])
    return [(NOTE_GROUPS[g], short, t, todo) for g, short, t, todo in out]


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
        if a.get("계산 결과"):   # v4.5: calc_adjust.py가 계산한 금액은 써도 됨(스크립트 계산값)
            allowed |= nums(json.dumps(a["계산 결과"], ensure_ascii=False))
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
    orig_by = {f["번호"]: f for f in orig["후보"]}   # v4.5: 계산 결과는 원본(calc_adjust.py 출력)에서 가져옴
    # 우선순위 → 기준 순 → 원래 번호 순으로 정렬(같은 입력이면 항상 같은 순서)
    # v4.3: 같은 우선순위 안에서는 고른(추정한) 업종의 핵심 기준을 먼저
    keep.sort(key=lambda f: (PRIORITY.get(f["판정"], 9), 0 if f.get("업종 핵심") else 1,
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
    by_when = {}
    for f in keep:
        by_when[timing(f, pre)] = by_when.get(timing(f, pre), 0) + 1
    when_text = (", ".join(f"{k} {by_when[k]}건" for k in ("지금 확인", "제출 기한 전", "결산 때", "2기 확정신고 뒤")
                           if k in by_when) or "없음") + " — 지적 사항 시트 '처리 시점' 열로 거를 수 있음. '근거 금액'은 지적의 근거가 된 잔액·합계이며 고칠 금액이 아님"
    stage_text = ("결산 전 — 결산정리 전 장부로 점검함. 판정이 '결산정리 필요'인 항목은 오류가 아니라 결산 때 해야 할 처리 목록이며, "
                  "수정분개 제안은 결산정리분개 초안입니다(금액은 상각·평가·실사 후 확정)." if pre
                  else f"{rev.get('결산 단계', '결산 후(기본)')} — 결산을 마친 장부로 보고 점검함")
    grouped = group_notes(rev["데이터 참고사항"])
    origin = load_origin()
    oc = origin.get("기준", {})
    n_task = sum(1 for v in oc.values() if v.get("출처") == "과제")
    n_add = sum(1 for v in oc.values() if v.get("출처") in ("추가-결산정리", "추가-기업요청", "추가-특강", "추가-업종", "추가-실데이터", "추가-누적"))
    n_new = len({base_code(f["기준"]) for f in keep} - set(oc))   # --extra로 나온 보류 기준
    held = {k: v for k, v in origin.get("보류 기준", {}).items() if not k.startswith("_")}
    oc = dict(oc, **{k: dict(v, 출처="보류") for k, v in held.items() if k in {base_code(f["기준"]) for f in keep}})
    info = [
        ("점검한 장부", Path(str(rev["장부"]).replace("\\", "/")).name), ("결산일", rev["결산일"]),
        ("결산 단계", stage_text),
        ("전표 줄 수 / 계정 수", f"{rev['전표 줄 수']} / {rev['계정 수']}"),
        ("지적 사항 (판정별)", f"{len(keep)}건 " + (", ".join(f"{k} {v}건" for k, v in by.items()) if by else "")),
        ("지적 사항 (기준별)", code_text),
        ("업종", (", ".join(rev["업종"]) if rev.get("업종") else ("기타" if "기타 업종" in rev else "정하지 못함")) + f" — {rev.get('업종 근거', '')}. "
         "업종별 기준(M·R·S·P·C·L)은 업종과 상관없이 장부 신호가 있으면 점검하고, 이 업종의 기준은 같은 우선순위 안에서 먼저 보여 줌. "
         "업종 결산 포인트는 '업종 체크리스트' 시트"),
        ("누적 진단", (f"지난 점검({rev['지난 점검']['결산일']})과 비교함 — 매달 있던 거래 빠짐(H-1)·기초잔액 이월(H-3)을 보고, "
                    f"지난 점검에서도 나온 지적 {sum(1 for f in keep if f.get('지난 점검'))}건은 지적 사항 시트 '지난 점검' 열에 표시")
         if rev.get("지난 점검") else "이 회사의 지난 점검 기록이 없어 지난 기와 비교하지 않음(이번 결과를 저장하면 다음 점검부터 비교)"),   # v4.8
        ("지적 사항 (처리 시점별)", when_text),
        ("보는 순서", "지적 사항 시트는 우선순위 1(누락·오류·중복 의심) → 2(세무 리스크" + (", 결산정리 필요" if pre else "")
         + (", 제출 예정" if any(f["판정"] == "제출 예정" for f in keep) else "")
         + ") → 3(확인 필요) → 4(정리 필요) 순으로 정렬돼 있습니다."),
        ("원천세 신고자료", f"증빙 폴더 '{rev['증빙 폴더']}'의 신고내역조회·급여대장으로 지급명세서(W-1), 원천세 신고 금액(W-2), "
         "지방소득세 특별징수(W-3)와 인건비(E-1 누락·E-2 제조원가 분류)를 함께 점검함. '제출 예정'은 자료 기준일 현재 기한 전인 할 일"
         if rev.get("증빙 폴더") else "증빙 폴더를 주지 않아 원천세 신고자료(W-1~W-3)와 인건비(E-1·E-2)는 점검하지 않음"),
        ("통장·카드·세금계산서", "같은 증빙 폴더의 은행 거래내역(X-1)·법인카드 이용내역(X-2)·홈택스 전자세금계산서 목록(X-3)을 장부와 맞춤. "
         "파일이 없는 대조는 '점검하지 못한 기준'에 남김" if rev.get("증빙 폴더") else "증빙 폴더를 주지 않아 통장·카드·세금계산서 대조(X-1~X-3)는 하지 않음"),
        ("점검 기준 구성", f"과제 기본 {n_task}개 + 팀 추가 {n_add}개" + (f" + 보류 기준 {n_new}개(--extra)" if n_new else "") + " — 추가한 기준의 취지와 기준별 판단 포인트는 '점검 기준 안내' 시트"),
        ("검토 후 제외한 후보", f"{len(drop)}건"),
        ("정상으로 본 예외", f"{len(rev['정상으로 본 예외'])}건"),
        ("점검하지 못한 기준", f"{len(rev['점검하지 못한 기준'])}건 — 이 항목은 '오류 없음'이 아니라 '확인 못 함'입니다"),
        ("데이터 참고사항", f"{len(rev['데이터 참고사항'])}건 — " + (", ".join(
            f"{g.split(' ')[0]} {sum(1 for x in grouped if x[0] == g)}건" for g in NOTE_GROUPS
            if any(x[0] == g for x in grouped)) or "없음") + (" · ①은 결과를 믿기 전에 꼭 확인" if any(
            x[0] == NOTE_GROUPS[0] for x in grouped) else "")),
        ("찾은 오류의 처리", "당기 결산 중 발견한 것은 결산 전에 수정분개(실무 안내 [규정 없음]). 전기 이전 오류는 당기 영업외손익 중 "
                         "전기오류수정손익으로 보고하고, 중대한 오류는 자산·부채·자본의 기초금액에 반영하며 비교재무제표를 작성하면 "
                         "해당 기간 항목을 재작성: 일반기업회계기준 제5장 문단 5.19 [확인 2026-11-15 회계위키]."),
        ("점검 전제", "일반기업회계기준을 적용하는 비상장 법인의 12월 결산 장부. 그중 외부감사 대상 중소기업(중소기업기본법)은 제31장 중소기업 특례(31.10 내용연수, 31.12 법인세비용)를 쓸 수 있어 이를 고려함(적용 범위 31.2: 상장법인·증권신고서 제출법인·사업보고서 제출대상법인·금융회사 등 제외) [확인 2026-11-15 회계위키]. K-IFRS 적용 기업·금융회사·개인사업자 장부는 범위 밖이라 결과를 참고용으로만 보고 해당 기준으로 다시 검토해야 함(예: K-IFRS 법인의 감가상각비 손금산입 특례, 법인세법 제23조 제2항 [확인 2026-11-15 세법DB]). 31.10·31.12 [확인 2026-11-14 회계위키]"),
        ("이 점검의 한계", "통장·카드·세금계산서 대조(X-1~X-3, v4.0)는 증빙 폴더에 그 파일이 있을 때만 하며, 같은 금액·3일 이내(일괄 이체는 같은 날 합계)로 맞추므로 여러 달을 한 번에 정산한 거래는 '한쪽에만 있음'으로 나올 수 있음. 통장 이자는 원천징수 15.4%를 가정해 총액을 추정함. 증빙에도 없는 거래(현금 매출 등)는 찾지 못함. v3.9 추가 기준(B-11~B-16, A-4, V-1, V-2)은 적요 표기(기간·만기·이율·'N월분' 등)와 계정 이름에 기대므로 적요를 짧게 쓰는 장부에서는 덜 잡힘. 금액 부족은 대손충당금(B-4③)만 보고, 감가상각비·퇴직급여·기말 재고·법인세·외화환산의 적정 금액은 계산하지 않고 처리했는지만 봄. 부가세는 신고서 금액과 대조하지 않음. 미사용 연차수당(문단 21.5의2 [확인 2026-11-15 회계위키])·성과상여금(감리지적사례 KICPA-2025-14 [확인 2026-11-15 회계위키]) 같은 발생주의 추가 항목은 장부에 근무·성과 정보가 없어 점검하지 않음. 비정상 잔액(A-3)의 원인 후보 전표와 결산월 이자(B-2)의 경과 이자는 장부로 계산한 추정치라 원 증빙·약정서로 확정해야 함. 이 도구의 정확도는 생성한 시험 장부로 검증했고, 기업이 제공한 가상 장부(위하고 형식 3개사, 결산 전)로는 읽기·점검이 되는지까지만 확인함(정답 대조 없음). 실제 회사 장부로는 아직 검증하지 않음."),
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
    # v3.9: '판단 포인트'(어떤 신호로 구멍이라고 봤는지)·'기준 출처'(과제 기본/팀 추가) 열.
    hd = ["우선순위", "번호", "기준", "오류 유형", "판정", "처리 시점", "판단 포인트", "기준 출처", "위치", "근거 데이터", "근거 금액",
          "검토 의견", "수정분개 제안", "참고 자료", "회계 근거", "세법 근거", "담당자 확인", "담당자 메모", "지난 점검"]   # v4.8: 반복 지적

    def point(f):
        return oc.get(base_code(f["기준"]), {}).get("판단 포인트", "")

    def src(f):
        return ORIGIN_LABEL.get(oc.get(base_code(f["기준"]), {}).get("출처", ""), "")

    def fix_text(f):   # v4.5: calc_adjust.py 계산 결과를 수정분개 제안 아래에 붙임
        base = f.get("수정분개 제안", f["바른 처리 예"])
        x = f.get("계산 결과") or orig_by.get(f["번호"], {}).get("계산 결과")
        if not x or not x.get("분개"):
            return base + (f"\n\n[계산] {x['계산 근거']}" if x else "")
        side = lambda s: ", ".join(f"{l['계정']} {l['금액']:,}" for l in x["분개"] if l["차대"] == s)
        return (f"{base}\n\n[계산 완료] (차) {side('차')} / (대) {side('대')} — {x['계산 근거']}"
                + (f" (가정: {x['가정']})" if x.get("가정") else ""))

    def ref_text(f):
        v = str(f.get("참고 자료", "") or "").strip()
        if v:
            return v
        return "미조회" if f["판정"] == "확인 필요" else ""

    rows = [[PRIORITY_LABEL.get(PRIORITY.get(f["판정"], 9), "-"), f["번호"], f["기준"], f["오류 유형"], f["판정"],
             timing(f, pre), point(f), src(f), f["위치"],
             f["근거 데이터"], f.get("금액"), f.get("검토 의견", ""), fix_text(f), ref_text(f),
             f["회계 근거"], f["세법 근거"], "", "", f.get("지난 점검", "")] for f in keep]
    table(w, hd, rows, [9, 7, 7, 18, 13, 16, 34, 14, 26, 44, 14, 40, 36, 34, 30, 34, 11, 24, 30])
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for r in range(2, len(rows) + 2):
        c = w.cell(row=r, column=5)
        c.font = Font(name=FONT, size=10, bold=True, color=COLOR.get(c.value, "000000"))
        w.cell(row=r, column=7).font = Font(name=FONT, size=10, bold=True)
        if str(w.cell(row=r, column=8).value).startswith("팀 추가"):
            w.cell(row=r, column=8).fill = PatternFill("solid", fgColor="E2EFDA")
        w.cell(row=r, column=17).fill = yellow
        w.cell(row=r, column=18).fill = yellow
    if rows:
        dv = DataValidation(type="list", formula1='"맞음,오탐,보류"', allow_blank=True)
        w.add_data_validation(dv)
        dv.add(f"Q2:Q{len(rows) + 1}")
        w.auto_filter.ref = f"A1:S{len(rows) + 1}"

    def or_none(rows_, width, text):
        """v3.4: 비어 있는 시트에도 '해당 없음' 한 줄을 넣어, 빈 시트가 '확인 안 함'인지 '해당 없음'인지 구분되게 한다."""
        return rows_ or [[text] + [""] * (width - 1)]

    if not rows:
        w.cell(row=2, column=1, value="해당 없음 — 점검한 기준에서 지적할 항목이 없습니다. '점검하지 못한 기준' 시트도 함께 확인하세요.").font = Font(name=FONT, size=10)
    ic = wb.create_sheet("업종 체크리스트")   # v4.3
    table(ic, ["업종", "결산 포인트", "상태", "근거"],
          or_none([[x["업종"], x["항목"], x["상태"], x["근거"]] for x in rev.get("업종 체크리스트", [])], 4,
                  "해당 없음 — 업종을 정하지 못함(회사 정보에 '업종'을 넣으면 체크리스트가 나옴)"), [14, 46, 12, 60])
    sk = wb.create_sheet("점검하지 못한 기준")
    table(sk, ["기준", "이유"], or_none([[x["기준"], x["이유"]] for x in rev["점검하지 못한 기준"]], 2,
                                       "해당 없음 — 모든 기준을 점검함"), [24, 90])
    e = wb.create_sheet("정상으로 본 예외")
    table(e, ["기준", "내용", "정상으로 본 이유"],
          or_none([[x["기준"], x["내용"], x["정상으로 본 이유"]] for x in rev["정상으로 본 예외"]], 3,
                  "해당 없음 — 예외로 넘긴 항목이 없음"), [8, 30, 70])
    x = wb.create_sheet("제외한 후보")
    table(x, ["번호", "기준", "위치", "근거 데이터", "제외 이유"],
          or_none([[f["번호"], f["기준"], f["위치"], f["근거 데이터"], f.get("검토 의견", "")] for f in drop], 5,
                  "해당 없음 — 검토 단계에서 제외한 후보가 없음"), [7, 7, 26, 50, 50])
    n = wb.create_sheet("데이터 참고사항")
    table(n, ["묶음", "한 줄 요약", "담당자가 할 일", "원문"],
          or_none([list(x[:2]) + [x[3], x[2]] for x in grouped], 4, "해당 없음 — 장부 형식·잔액에 특이사항 없음"), [30, 34, 48, 80])
    for r, x in enumerate(grouped, 2):
        if x[0] == NOTE_GROUPS[0]:
            for c in range(1, 5):
                n.cell(row=r, column=c).fill = PatternFill("solid", fgColor="FCE4D6")
            n.cell(row=r, column=2).font = Font(name=FONT, size=10, bold=True, color="C00000")
        elif x[0] == NOTE_GROUPS[1]:
            n.cell(row=r, column=2).font = Font(name=FONT, size=10, bold=True)
        elif x[0] == NOTE_GROUPS[3]:
            for c in range(1, 5):
                n.cell(row=r, column=c).font = Font(name=FONT, size=9, color="808080")

    g = wb.create_sheet("점검 기준 안내")
    found = {}
    for f in keep:
        found[base_code(f["기준"])] = found.get(base_code(f["기준"]), 0) + 1
    order = [c for c in CODE_ORDER if c in oc] + [c for c in oc if c not in CODE_ORDER]
    grow = [[c, oc[c].get("이름", ""), ORIGIN_LABEL.get(oc[c].get("출처", ""), ""), oc[c].get("판단 포인트", ""),
             oc[c].get("추가 취지", "") or "—", oc[c].get("보강", "") or "—", found.get(c, 0)] for c in order]
    st = origin.get("단계 구분")
    if st:
        grow.append(["단계", st.get("이름", ""), ORIGIN_LABEL.get(st.get("출처", ""), ""), "회사 정보의 결산 단계",
                     st.get("취지", ""), "—", "결산 전" if pre else "결산 후"])
    table(g, ["기준", "이름", "출처", "판단 포인트 (이 신호가 보이면 구멍으로 봄)", "추가한 취지", "기존 기준 보강", "이번 지적"],
          grow or [["해당 없음", "", "", "", "", "", ""]], [7, 20, 16, 46, 52, 46, 9])
    for r, row in enumerate(grow, 2):
        if "보류" in str(row[2]):
            for c in range(1, 8):
                g.cell(row=r, column=c).fill = PatternFill("solid", fgColor="FFF2CC")
        elif str(row[2]).startswith("팀 추가"):
            for c in range(1, 8):
                g.cell(row=r, column=c).fill = PatternFill("solid", fgColor="E2EFDA")

    # v4.5: 결산 계산(calc_adjust.py) — 감가상각 자산별 계산·이후 상각 일정, 법인세 연결 계산, 반영 후 다시 점검
    kc = orig.get("결산 계산")
    if kc:
        k = wb.create_sheet("결산 계산")
        info2 = [["수정분개 계산", f"{kc.get('수정분개 수', 0)}건"],
                 ["법인세비용차감전이익", f"수정 전 {kc['수정 전 법인세비용차감전이익']:,}원 → 수정 후 {kc['수정 후 법인세비용차감전이익']:,}원"
                  if kc.get("수정 전 법인세비용차감전이익") is not None else "계정 성격 정보가 없어 계산 못 함"],
                 ["수정 후 당기순이익", f"{kc['수정 후 당기순이익']:,}원" if kc.get("수정 후 당기순이익") is not None else ""]]
        for x in kc.get("입력이 필요한 지적", []):
            info2.append([f"입력 필요 {x['번호']} {x['기준']}", x["필요한 것"]])
        d = kc.get("다시 점검")
        if d:
            info2 += [["다시 점검", f"수정 후 장부로 다시 점검: 해결 {len(d['해결된 지적'])}건, 남음 {d['남은 지적 수']}건, 새로 생김 {len(d['새로 생긴 지적'])}건 ({d['설명']})"],
                      ["해결된 지적", ", ".join(d["해결된 지적"]) or "없음"], ["새로 생긴 지적", ", ".join(d["새로 생긴 지적"]) or "없음"],
                      ["수정 후 장부", Path(str(d["수정 후 장부"])).name]]
        dep = [r for f in orig["후보"] for r in ((f.get("계산 결과") or {}).get("자산별 감가상각") or [])]
        rows2 = info2 + [["", ""]]
        table(k, ["항목", "내용"], rows2, [26, 110])
        if dep:
            top = len(rows2) + 3
            hd2 = ["자산", "방법", "내용연수", "잔존가치", "취득원가", "올해 취득", "기초 감가상각누계액", "누계액 근거", "올해 상각액", "누계액 계정", "이후 상각 일정(연도: 상각액 → 기말 장부가액)"]
            for c, h in enumerate(hd2, 1):
                cell = k.cell(row=top, column=c, value=h)
                cell.font = Font(name=FONT, bold=True, color="FFFFFF")
                cell.fill = HEAD
            for i, r in enumerate(dep, top + 1):
                vals = [r["자산"], r["방법"], r["내용연수"], r["잔존가치"], r["취득원가"], r["올해 취득"], r["기초 감가상각누계액"], r["누계액 근거"],
                        r["올해 상각액"], r["누계액 계정"], "; ".join(f"{p['연도']}: {p['상각액']:,} → {p['기말 장부가액']:,}" for p in r["이후 상각 일정"])]
                for c, v in enumerate(vals, 1):
                    cell = k.cell(row=i, column=c, value=v)
                    cell.font = Font(name=FONT, size=10)
                    cell.alignment = WRAP

    wb.save(out)
    print(f"[검증 통과] 보고서 저장: {out} (지적 {len(keep)}건, 제외 {len(drop)}건, 점검 못 함 {len(rev['점검하지 못한 기준'])}건)")


if __name__ == "__main__":
    main()
