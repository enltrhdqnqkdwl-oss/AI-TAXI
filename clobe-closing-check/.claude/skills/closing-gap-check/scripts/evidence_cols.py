"""증빙 파일의 열 이름을 유연하게 찾는 공통 도구 (v4.10).

은행·카드사·홈택스·급여 프로그램마다 같은 뜻의 열 이름이 조금씩 다르다(승인년월/승인연월, 지급합계/지급총액 등).
v4.7까지는 열 이름을 글자 그대로 요구해서, 파일이 있는데도 '없음'으로 건너뛰는 일이 있었다(블라인드 시험 2026-12-06).
여기서는 ① 같은 뜻의 이름 목록(ALIASES)으로 머리 행과 열을 찾고 ② 표준 이름으로 바꿔 돌려준다.
"""
import re
import unicodedata

import pandas as pd

ALIASES = {
    # 급여대장
    "지급합계": ["지급합계", "지급총액", "총지급액", "지급계", "급여합계", "지급액계", "총급여", "급여총액"],
    "귀속연월": ["귀속연월", "귀속년월", "귀속월", "귀속"],
    "지급일": ["지급일", "지급일자", "급여지급일"],
    "차인지급액": ["차인지급액", "실지급액", "실수령액", "차감지급액"],
    "공제계": ["공제계", "공제합계", "공제총액", "공제액계"],
    # 원천세 신고내역
    "소득코드": ["소득코드", "소득구분", "소득종류"],
    "지급연월": ["지급연월", "지급년월"],
    "총지급액": ["총지급액", "지급액", "지급금액"],
    "인원": ["인원", "인원수"],
    "접수일시": ["접수일시", "접수일", "접수일자"],
    # 법인카드 이용내역
    "이용일": ["이용일", "이용일자", "승인일", "승인일자", "사용일", "사용일자", "거래일", "거래일자"],
    "이용금액": ["이용금액", "승인금액", "사용금액", "이용액", "결제금액", "금액"],
    "가맹점명": ["가맹점명", "가맹점", "이용처", "사용처", "상호"],
    "승인번호": ["승인번호", "승인No", "승인NO"],
    "이용자": ["이용자", "사용자", "카드사용자"],
    # 홈택스 카드·현금영수증 매출 (월 합계)
    "승인년월": ["승인년월", "승인연월", "승인월", "거래연월", "거래년월", "매출연월", "매출년월"],
    "매출액계": ["매출액계", "매출액합계", "합계", "합계금액", "결제금액", "매출금액"],
    # 매입매출장
    "유형코드": ["유형코드"],
    "유형": ["유형", "과세유형", "부가세유형"],
    "일자": ["일자", "전표일자", "작성일자", "거래일자"],
    "사업자번호": ["사업자번호", "사업자등록번호", "등록번호"],
    # 정산내역
    "순매출": ["순매출", "순판매액", "순매출액", "결제금액", "주문금액", "판매금액", "총판매금액"],
    "정산일": ["정산일", "정산예정일", "지급일", "입금일", "입금예정일"],
}

# 원천세 신고 소득구분(글자) → 소득코드
INCOME_CODE = [("일용", "A03"), ("중도퇴사", "A02"), ("연말정산", "A04"), ("근로", "A01"), ("퇴직", "A21"),
               ("사업", "A25"), ("기타", "A42"), ("이자", "A50"), ("배당", "A60")]

# 매입매출장 유형(글자) → 위하고 유형코드
VAT_CODE = {
    "매출": {"과세": 11, "영세": 12, "면세": 13, "건별": 14, "카과": 17, "현과": 22, "카영": 18, "현영": 23},
    "매입": {"과세": 51, "영세": 52, "면세": 53, "불공": 54, "수입": 55, "카과": 57, "현과": 61, "카면": 58},
}


def nfc(s):
    return unicodedata.normalize("NFC", "" if s is None else str(s)).strip()


def _key(s):
    """비교용: 공백·괄호 속 설명을 뺀다('수수료(공급가액)' → '수수료', '지급합계 ' → '지급합계')."""
    return re.sub(r"\s+", "", re.sub(r"\(.*?\)", "", nfc(s)))


def find_col(columns, name, exact_first=True):
    """표준 이름 name에 해당하는 실제 열 이름. 같은 이름(공백·괄호 무시) → 이름 포함 순으로 찾는다."""
    names = ALIASES.get(name, [name])
    cols = list(columns)
    for a in names:
        for c in cols:
            if _key(c) == _key(a):
                return c
    if exact_first and len(names[0]) <= 2:   # '유형'·'인원'처럼 짧은 이름은 포함 검색을 하지 않는다
        names = [a for a in names if len(a) > 2]
    for a in names:
        if len(a) <= 2:
            continue
        for c in cols:
            if _key(a) in _key(c):
                return c
    return None


def header_row(raw, need):
    """raw(header=None으로 읽은 DataFrame)에서 need의 표준 이름이 모두 있는 첫 행 번호. need 항목이 튜플이면 그중 하나만 있으면 된다."""
    for i in range(min(len(raw), 30)):
        cells = [nfc(v) for v in raw.iloc[i].values if v is not None and not (isinstance(v, float) and pd.isna(v))]
        if not cells:
            continue
        if all(any(find_col(cells, n) for n in (m if isinstance(m, tuple) else (m,))) for m in need):
            return i
    return None


def read_sheet(path, sheet, need):
    """need가 있는 머리 행을 찾아 표로 읽는다(제목·조회기간 줄을 건너뜀). 못 찾으면 None."""
    raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=object)
    h = header_row(raw, need)
    if h is None:
        return None
    head, seen = [], {}
    for v in raw.iloc[h].values:
        c = nfc(v) if v is not None and not (isinstance(v, float) and pd.isna(v)) else ""
        seen[c] = seen.get(c, 0) + 1
        head.append(c if seen[c] == 1 else f"{c}_{seen[c]}")
    df = raw.iloc[h + 1:].copy()
    df.columns = head
    return df.dropna(how="all")


def canon(df, names):
    """names의 표준 이름으로 열 이름을 바꾼다(이미 표준 이름이면 그대로). 바꾼 내역 {표준: 원래} 반환."""
    done = {}
    for n in names:
        if n in df.columns:
            continue
        c = find_col([x for x in df.columns if x not in done.values()], n)
        if c is not None:
            df.rename(columns={c: n}, inplace=True)
            done[n] = c
    return done


def money(v):
    try:
        s = str(v).replace(",", "").strip()
        return float(s) if s not in ("", "nan", "None", "NaT") else 0.0
    except (TypeError, ValueError):
        return 0.0


def income_code(text):
    s = nfc(text)
    if re.fullmatch(r"A\d\d", s):
        return s
    return next((code for w, code in INCOME_CODE if w in s), s)


def ym(value, pay_date=None):
    """'1월'·'2025-01'·'2025.01'·'202501'·날짜 → 'YYYY-MM'. 월만 있으면 지급일의 연도(귀속월이 지급월보다 뒤면 전년)."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if hasattr(value, "year") and hasattr(value, "month"):
        return f"{value.year}-{value.month:02d}"
    s = nfc(value)
    m = re.match(r"(\d{4})\D?(\d{1,2})", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    m = re.match(r"(\d{1,2})\s*월", s)
    if m and pay_date is not None and pd.notna(pay_date):
        mon = int(m.group(1))
        y = pay_date.year - (1 if mon > pay_date.month else 0)
        return f"{y}-{mon:02d}"
    return None


EARN_STOP = ("국민연금", "건강보험", "장기요양", "고용보험", "소득세", "지방소득세", "공제", "차인", "실지급", "실수령")
ID_COLS = ("귀속", "지급일", "사번", "성명", "부서", "직급", "직위", "입사", "주민", "비고", "No", "번호")


def read_payroll(path):
    """급여대장을 표준 열(귀속연월 YYYY-MM, 지급일, 지급합계, 부서, 식대 열 이름 그대로)로 읽는다.
    지급합계 열이 없으면 차인지급액+공제계, 그것도 없으면 지급 항목(공제 항목 앞의 금액 열) 합계로 만든다.
    반환: (DataFrame 또는 None, 메모)"""
    xl = pd.ExcelFile(path)
    sheets = sorted(xl.sheet_names, key=lambda s: 0 if "급여대장" in nfc(s) else 1)
    for sh in sheets:
        df = read_sheet(xl, sh, ["지급일", ("지급합계", "차인지급액", "기본급")])
        if df is None:
            continue
        canon(df, ["귀속연월", "지급일", "지급합계", "차인지급액", "공제계"])
        memo = ""
        if "지급합계" not in df.columns:
            if "차인지급액" in df.columns and "공제계" in df.columns:
                df["지급합계"] = [money(a) + money(b) for a, b in zip(df["차인지급액"], df["공제계"])]
                memo = "급여대장에 지급합계 열이 없어 차인지급액+공제계로 계산"
            else:
                cols = list(df.columns)
                stop = next((k for k, c in enumerate(cols) if any(w in c for w in EARN_STOP)), len(cols))
                earn = [c for c in cols[:stop] if c and not any(w in c for w in ID_COLS)
                        and pd.to_numeric(df[c], errors="coerce").notna().mean() > 0.8]
                if not earn:
                    continue
                df["지급합계"] = df[earn].apply(lambda r: sum(money(v) for v in r), axis=1)
                memo = f"급여대장에 지급합계 열이 없어 {', '.join(earn)} 합계로 계산"
        df["지급일"] = pd.to_datetime(df["지급일"], errors="coerce")
        df = df[df["지급일"].notna()].copy()
        if "귀속연월" in df.columns:
            df["귀속연월"] = [ym(v, d) or ym(d) for v, d in zip(df["귀속연월"], df["지급일"])]
        else:
            df["귀속연월"] = [ym(d) for d in df["지급일"]]
            memo = (memo + "; " if memo else "") + "귀속연월 열이 없어 지급월을 귀속월로 봄"
        df["지급합계"] = df["지급합계"].map(money)
        return df, memo
    return None, ""
