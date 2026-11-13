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
CLIENT = "클로브"
TASK_LEDGER = "예시장부"
TASK_ANSWER = "예시장부정답지"
TASK_SCORE = "예시장부채점표"
TASK_PLAN = "예시장부설계서"   # 설계서(JSON)도 같은 규칙으로 저장


def file_name(task, yyyymmdd, version, ext="xlsx"):
    return f"{CLIENT}_{task}_{yyyymmdd}_{version}.{ext}"
