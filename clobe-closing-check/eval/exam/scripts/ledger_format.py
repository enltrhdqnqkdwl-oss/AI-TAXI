"""장부 양식 설정 — 열 이름·시트 구성·파일명 규칙을 이 파일 한 곳에서 관리한다.

클로브가 실제 장부 양식을 주면 이 파일만 고치면 된다.
- 왼쪽 키(date, jv 등)는 프로그램 내부 이름이라 바꾸지 않는다.
- 오른쪽 글자(엑셀에 보이는 이름)와 순서만 바꾼다.
- 열을 빼고 싶으면 그 줄을 지우면 된다(단, 판단기준 검사에 필요한 열은 남겨야 한다).
"""

# ── 가상 장부 파일 ─────────────────────────────────────────────
COMPANY_SHEET = "회사 정보"
COMPANY_FIELDS = [  # (내부 키, 엑셀에 보이는 항목명)
    ("name", "회사명"),
    ("industry", "업종"),
    ("ceo", "대표이사"),
    ("period", "회계기간"),
    ("closing_date", "결산일"),
    ("employees", "직원 수"),
    ("pension", "퇴직연금 유형"),
    ("balance_rule", "잔액 표시 기준"),
]

JOURNAL_SHEET = "전표"
JOURNAL_COLUMNS = [  # 한 줄 = 분개 한 줄. 같은 전표번호끼리 차변 합계 = 대변 합계
    ("date", "일자"),
    ("jv", "전표번호"),
    ("account", "계정과목"),
    ("dr", "차변"),
    ("cr", "대변"),
    ("party", "거래처"),
    ("memo", "적요"),
]

BALANCE_SHEET = "계정별 잔액"
BALANCE_COLUMNS = [
    ("account", "계정과목"),
    ("nature", "계정 성격"),
    ("open", "기초 잔액"),
    ("close", "기말 잔액"),
]

BALANCE_RULE_TEXT = ("자산·비용은 차변 잔액을 +로, 부채·자본·수익은 대변 잔액을 +로 표시. "
                     "기말 잔액 = 기초 잔액 + 당기 증가 - 당기 감소")

JV_PREFIX = "J"          # 전표번호 모양: J0001, J0002 ...
JV_DIGITS = 4
DATE_FORMAT = "yyyy-mm-dd"
MONEY_FORMAT = "#,##0"

# ── 파일명 규칙: [거래처]_[업무명]_[YYYYMMDD]_vX.Y.xlsx ─────────
# 정답이 들어 있는 파일은 모두 이름에 '정답'을 넣고 _정답지 폴더에 따로 둔다.
# (탐지 스킬 훅은 경로에 '정답지'가 있으면 열람을 막는다 → 폴더 이름으로 한 번 더 막힌다)
CLIENT = "클로브"
TASK_LEDGER = "예시장부"
TASK_COMPANY = "예시장부회사정보"      # 회사 정보 시트를 뺀 변형일 때 장부 옆에 두는 JSON(정답 아님)
TASK_ANSWER = "예시장부정답지"
TASK_SCORE = "예시장부정답채점표"
TASK_PLAN = "예시장부정답설계서"
TASK_GRADE = "예시장부정답채점결과"
LEDGER_DIR = "장부"
ANSWER_DIR = "_정답지"


def file_name(task, yyyymmdd, version, ext="xlsx"):
    return f"{CLIENT}_{task}_{yyyymmdd}_{version}.{ext}"


# ── 처음 보는 형식 시험용 변형 ─────────────────────────────────
# 설계서 "형식변형": ["시트이름", "열이름", "제목줄", "계정동의어", "회사정보빼기"] 또는 "랜덤"
VARIANT_KINDS = ["시트이름", "열이름", "제목줄", "계정동의어", "회사정보빼기"]
SHEET_ALT = {"journal": ["분개장", "일반전표", "전표내역"], "balance": ["합계잔액시산표", "잔액시산표"],
             "company": ["기본정보", "회사개요"]}
JOURNAL_COL_ALT = {"date": ["전표일자", "거래일자"], "jv": ["전표No", "번호"], "account": ["계정명", "계정과목명"],
                   "dr": ["차변금액"], "cr": ["대변금액"], "party": ["거래처명"], "memo": ["적요내용", "내용"]}
BALANCE_COL_ALT = {"account": ["계정명", "계정과목명"], "nature": ["계정구분", "구분"],
                   "open": ["전기이월", "기초잔액"], "close": ["기말잔액", "잔액"]}
# 계정 동의어: 안쪽 이름 → 장부에 쓸 이름. 묶음으로 함께 바뀐다(비품과 그 누계액 등).
ACCOUNT_SYNONYMS = [
    {"임차료": "지급임차료"},
    {"보험료": "화재보험료"},
    {"비품": "집기비품", "감가상각누계액(비품)": "감가상각누계액(집기비품)"},
    {"차량운반구": "차량", "감가상각누계액(차량운반구)": "감가상각누계액(차량)"},
    {"급여": "직원급여"},
    {"외상매출금": "매출채권"},
    {"외상매입금": "매입채무"},
    {"소모품비": "사무용품비"},
    {"수선비": "수선유지비"},
    {"기업업무추진비": "접대비"},
]


def default_format():
    return {"kinds": [], "company_sheet": COMPANY_SHEET, "journal_sheet": JOURNAL_SHEET,
            "balance_sheet": BALANCE_SHEET, "journal_cols": list(JOURNAL_COLUMNS),
            "balance_cols": list(BALANCE_COLUMNS), "title": False, "drop_company": False, "synonyms": {}}


def make_format(kinds, rng):
    """변형 종류 목록으로 실제 양식(시트·열·계정 이름)을 정한다. 같은 rng → 같은 양식."""
    if kinds == "랜덤":
        kinds = sorted(rng.sample(VARIANT_KINDS, rng.randint(2, 4)), key=VARIANT_KINDS.index)
    kinds = list(kinds or [])
    bad = [k for k in kinds if k not in VARIANT_KINDS]
    if bad:
        raise ValueError(f"형식변형은 {', '.join(VARIANT_KINDS)} 중에서 고르세요: {bad}")
    f = default_format()
    f["kinds"] = kinds
    if "시트이름" in kinds:
        f["journal_sheet"] = rng.choice(SHEET_ALT["journal"])
        f["balance_sheet"] = rng.choice(SHEET_ALT["balance"])
        f["company_sheet"] = rng.choice(SHEET_ALT["company"])
    if "열이름" in kinds:
        f["journal_cols"] = [(k, rng.choice(JOURNAL_COL_ALT[k]) if rng.random() < 0.8 else lab)
                             for k, lab in JOURNAL_COLUMNS]
        f["balance_cols"] = [(k, rng.choice(BALANCE_COL_ALT[k]) if rng.random() < 0.8 else lab)
                             for k, lab in BALANCE_COLUMNS]
    f["title"] = "제목줄" in kinds
    f["drop_company"] = "회사정보빼기" in kinds
    if "계정동의어" in kinds:
        for g in rng.sample(ACCOUNT_SYNONYMS, rng.randint(4, 6)):
            f["synonyms"].update(g)
    return f


def shown(acct, fmt):
    """안쪽 계정 이름 → 장부에 보이는 이름."""
    return (fmt or {}).get("synonyms", {}).get(acct, acct)
