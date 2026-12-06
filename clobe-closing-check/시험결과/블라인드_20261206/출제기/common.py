# -*- coding: utf-8 -*-
"""블라인드 결산 점검 시험 - 공통 프레임워크 (장부 객체, 급여, 감가상각, 부가세 정리, 엑셀 출력)"""
import os, json, random, calendar, datetime as dt, hashlib
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment

Y = 2025
ROOT = os.environ.get("BLIND_OUT") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TRUTH_VAT = {}  # 사실 장부의 분기별 부가세 실제 납부액 (오류 장부도 통장 실제 납부액으로 기록)

CHART_TXT = """
현금|101|현금|자산
보통예금|103|보통예금|자산
정기예금|104|정기예금|자산
외화예금|105|외화예금|자산
외상매출금|108|외상매출금|자산
대손충당금|109|대손충당금|자산
미수금|120|미수금|자산
선급금|131|선급금|자산
선급비용|133|선급비용|자산
가지급금|134|가지급금|자산
부가세대급금|135|부가세대급금|자산
선납세금|136|선납세금|자산
상품|146|상품|자산
제품|150|제품|자산
원재료|153|원재료|자산
퇴직연금운용자산|186|퇴직연금운용자산|자산
토지|201|토지|자산
건물|202|건물|자산
감누_건물|203|감가상각누계액|자산
기계장치|206|기계장치|자산
감누_기계|207|감가상각누계액|자산
차량운반구|208|차량운반구|자산
감누_차량|209|감가상각누계액|자산
비품|212|비품|자산
감누_비품|213|감가상각누계액|자산
시설장치|214|시설장치|자산
감누_시설|215|감가상각누계액|자산
소프트웨어|227|소프트웨어|자산
임차보증금|962|임차보증금|자산
외상매입금|251|외상매입금|부채
미지급금|253|미지급금|부채
예수금|254|예수금|부채
부가세예수금|255|부가세예수금|부채
가수금|257|가수금|부채
선수금|259|선수금|부채
단기차입금|260|단기차입금|부채
미지급세금|261|미지급세금|부채
미지급비용|262|미지급비용|부채
선수수익|263|선수수익|부채
유동성장기부채|264|유동성장기부채|부채
장기차입금|293|장기차입금|부채
임대보증금|294|임대보증금|부채
퇴직급여충당부채|295|퇴직급여충당부채|부채
자본금|331|자본금|자본
이월이익잉여금|375|이월이익잉여금|자본
상품매출|401|상품매출|수익
제품매출|404|제품매출|수익
용역매출|411|용역매출|수익
임대료수입|412|임대료수입|수익
관리비수입|413|관리비수입|수익
매출|414|매출|수익
상품매출원가|451|상품매출원가|비용
매출원가|452|매출원가|비용
제품매출원가|455|제품매출원가|비용
원재료비|501|원재료비|제조원가
임금|504|임금|제조원가
상여금(제)|505|상여금|제조원가
퇴직급여(제)|508|퇴직급여|제조원가
복리후생비(제)|511|복리후생비|제조원가
가스수도료(제)|515|가스수도료|제조원가
전력비(제)|516|전력비|제조원가
세금과공과(제)|517|세금과공과금|제조원가
감가상각비(제)|518|감가상각비|제조원가
임차료(제)|519|임차료|제조원가
수선비(제)|520|수선비|제조원가
보험료(제)|521|보험료|제조원가
소모품비(제)|530|소모품비|제조원가
외주가공비|533|외주가공비|제조원가
급여|801|급여|비용
상여금|803|상여금|비용
잡급|805|잡급|비용
퇴직급여|806|퇴직급여|비용
복리후생비|811|복리후생비|비용
여비교통비|812|여비교통비|비용
기업업무추진비|813|기업업무추진비|비용
통신비|814|통신비|비용
수도광열비|815|수도광열비|비용
전력비|816|전력비|비용
세금과공과금|817|세금과공과금|비용
감가상각비|818|감가상각비|비용
임차료|819|임차료|비용
수선비|820|수선비|비용
보험료|821|보험료|비용
차량유지비|822|차량유지비|비용
경상연구개발비|823|경상연구개발비|비용
운반비|824|운반비|비용
교육훈련비|825|교육훈련비|비용
도서인쇄비|826|도서인쇄비|비용
소모품비|830|소모품비|비용
지급수수료|831|지급수수료|비용
광고선전비|833|광고선전비|비용
대손상각비|835|대손상각비|비용
건물관리비|837|건물관리비|비용
외주용역비|838|외주용역비|비용
무형자산상각비|840|무형자산상각비|비용
이자수익|901|이자수익|수익
외환차익|907|외환차익|수익
외화환산이익|910|외화환산이익|수익
잡이익|930|잡이익|수익
이자비용|931|이자비용|비용
외화환산손실|935|외화환산손실|비용
기부금|953|기부금|비용
잡손실|980|잡손실|비용
법인세등|998|법인세등|비용
"""
CHART = {}
for _ln in CHART_TXT.strip().splitlines():
    k, c, n, g = _ln.split("|")
    CHART[k] = (c, n, g)


def D(m, d):
    last = calendar.monthrange(Y, m)[1]
    return dt.date(Y, m, min(d, last))


def EOM(m):
    return D(m, 31)


def wday(rng, m, lo=1, hi=31):
    """m월 lo~hi일 중 평일 하나"""
    last = calendar.monthrange(Y, m)[1]
    days = [d for d in range(lo, min(hi, last) + 1) if dt.date(Y, m, d).weekday() < 5]
    return dt.date(Y, m, rng.choice(days))


def adj_wd(d):
    """주말이면 다음 평일로 (연말 넘어가면 직전 평일)"""
    x = d
    while x.weekday() >= 5:
        x += dt.timedelta(days=1)
    if x.year != d.year:
        x = d
        while x.weekday() >= 5:
            x -= dt.timedelta(days=1)
    return x


def r10(x):
    return int(x) // 10 * 10


def r1000(x):
    return int(round(x / 1000.0)) * 1000


def vat_of(s):
    return int(s * 0.1)


def wh_tax(g):
    """간이세액 근사 (소득세)"""
    t = max(0.0, g * 0.92 - 1_400_000) * 0.075
    if g > 5_000_000:
        t += (g - 5_000_000) * 0.10
    return r10(t)


def corp_tax(pre):
    if pre <= 0:
        return 0
    t = min(pre, 200_000_000) * 0.09 + max(0, pre - 200_000_000) * 0.19
    return r10(t * 1.1)


def bizno(name):
    h = int(hashlib.md5(name.encode()).hexdigest(), 16)
    return f"{100 + h % 800:03d}-{10 + (h >> 10) % 80:02d}-{(h >> 20) % 100000:05d}"


class Book:
    def __init__(self, code, name, short, err, seed):
        self.code, self.name, self.short, self.err = code, name, short, err
        self.rng = random.Random(seed)
        self.entries, self.opening = [], []
        self.partners = {}
        self.card = []          # 법인카드 실제 이용내역(사실)
        self.payroll = []       # 급여대장(사실)
        self.wh_extra = defaultdict(list)  # 월별 기타 원천징수 사실 (월, 소득구분, 지급액, 세액)
        self.facts = defaultdict(list)     # 기타 사실 목록(카드매출, 배달앱 등)
        self.meta = {}

    # ---------- 기본 ----------
    def P(self, name, kind="기타"):
        if name:
            self.partners.setdefault(name, kind)
        return name

    def op(self, key, dr=0, cr=0, partner=None):
        assert key in CHART, key
        self.opening.append((key, partner, int(dr), int(cr)))

    def add(self, date, lines, tag=None, vat=None, auto=False):
        L = []
        for ln in lines:
            key, dr, cr = ln[0], int(ln[1] or 0), int(ln[2] or 0)
            partner = ln[3] if len(ln) > 3 else None
            memo = ln[4] if len(ln) > 4 else ""
            assert key in CHART, key
            if dr == 0 and cr == 0:
                continue
            assert dr >= 0 and cr >= 0, (key, dr, cr, memo)
            L.append((key, dr, cr, partner, memo))
        sd, sc = sum(l[1] for l in L), sum(l[2] for l in L)
        assert sd == sc and sd > 0, (date, L)
        e = dict(date=date, lines=L, tag=tag, vat=vat or [], auto=auto, no=None)
        self.entries.append(e)
        return e

    def bal(self, key, partner="*", upto=None):
        """차변-대변 (기초 포함)"""
        b = 0
        for k, p, dr, cr in self.opening:
            if k == key and (partner == "*" or p == partner):
                b += dr - cr
        for e in self.entries:
            if upto and e["date"] > upto:
                continue
            for k, dr, cr, p, _ in e["lines"]:
                if k == key and (partner == "*" or p == partner):
                    b += dr - cr
        return b

    def sum_side(self, key, side="dr", pred=None):
        s = 0
        for e in self.entries:
            for k, dr, cr, p, m in e["lines"]:
                if k == key and (pred is None or pred(e, p, m)):
                    s += dr if side == "dr" else cr
        return s

    # ---------- 매출/매입 헬퍼 ----------
    def sale(self, date, partner, supply, memo, rev, recv="외상매출금", kind="과세", tag=None, recv_partner=None):
        vat = vat_of(supply) if kind == "과세" else 0
        rp = recv_partner if recv_partner is not None else (partner if recv in ("외상매출금", "보통예금", "외화예금", "미수금") else None)
        lines = [(recv, supply + vat, 0, rp, memo), (rev, 0, supply, partner, memo)]
        if vat:
            lines.append(("부가세예수금", 0, vat, partner, memo))
        return self.add(date, lines, tag=tag, vat=[dict(구분="매출", 거래처=partner, 공급가액=supply, 부가세=vat, 유형=kind, 적요=memo)])

    def buy(self, date, partner, key, supply, memo, pay="외상매입금", kind="과세", deduct=True, tag=None, pay_partner=None):
        vat = vat_of(supply) if kind in ("과세", "카과") else 0
        lines = [(key, supply + (0 if deduct else vat), 0, partner, memo)]
        if vat and deduct:
            lines.append(("부가세대급금", vat, 0, partner, memo))
        pp = pay_partner if pay_partner is not None else (partner if pay != "현금" else None)
        lines.append((pay, 0, supply + vat, pp, memo))
        vk = kind if deduct else "불공"
        return self.add(date, lines, tag=tag, vat=[dict(구분="매입", 거래처=partner, 공급가액=supply, 부가세=vat, 유형=vk, 적요=memo)])

    def cardbuy(self, date, merchant, key, supply, memo, card_co, vat=True, deduct=True, tag=None, post=True, card_no="****-1234", lines_override=None):
        v = vat_of(supply) if vat else 0
        total = supply + v
        self.card.append(dict(이용일=date, 가맹점명=merchant, 이용금액=total, 공급가액=supply, 부가세=v, 카드번호=card_no))
        if not post:
            return None
        if lines_override:
            lines = lines_override
            vrec = []
            for l in lines:
                if l[0] == "부가세대급금":
                    vrec = [dict(구분="매입", 거래처=merchant, 공급가액=supply, 부가세=v, 유형="카과", 적요=memo)]
            return self.add(date, lines, tag=tag, vat=vrec)
        lines = [(key, supply + (0 if deduct else v), 0, merchant, memo)]
        vrec = []
        if v and deduct:
            lines.append(("부가세대급금", v, 0, merchant, memo))
            vrec = [dict(구분="매입", 거래처=merchant, 공급가액=supply, 부가세=v, 유형="카과", 적요=memo)]
        lines.append(("미지급금", 0, total, card_co, memo))
        return self.add(date, lines, tag=tag, vat=vrec)

    def card_month_total(self, m):
        return sum(c["이용금액"] for c in self.card if c["이용일"].month == m)

    # ---------- 급여 ----------
    def calc_pay(self, staff, bonus=None):
        rows = []
        for s in staff:
            base = s["base"]
            bon = (bonus or {}).get(s["name"], 0)
            np_ = r10(min(base, 6_370_000) * 0.045)
            hi = r10(base * 0.03545)
            ltc = r10(hi * 0.1295)
            ei = r10(base * 0.009)
            it = wh_tax(base + bon)
            lt = r10(it * 0.1)
            ded = np_ + hi + ltc + ei + it + lt
            rows.append(dict(사번=s["id"], 성명=s["name"], 부서=s["dept"], grp=s["grp"], 기본급=base, 상여=bon,
                             국민연금=np_, 건강보험=hi, 장기요양=ltc, 고용보험=ei, 소득세=it, 지방소득세=lt,
                             공제계=ded, 차인지급액=base + bon - ded))
        return rows

    def post_pay(self, date, rows, label, sal_key, bonus_key=None, tag=None, post=True, record=True, pay_acct="보통예금", pay_partner=None, memo_extra=""):
        """rows: calc_pay 결과. sal_key: grp->계정 함수 또는 계정"""
        if record:
            self.payroll.append(dict(귀속=label, 지급일=date, rows=rows))
        if not post:
            return None
        agg = defaultdict(int)
        bagg = defaultdict(int)
        for r in rows:
            k = sal_key(r) if callable(sal_key) else sal_key
            agg[k] += r["기본급"]
            if r["상여"]:
                bk = bonus_key(r) if callable(bonus_key) else bonus_key
                bagg[bk] += r["상여"]
        memo = f"{label} 급여{memo_extra}"
        L = [(k, v, 0, None, memo) for k, v in agg.items()]
        L += [(k, v, 0, None, f"{label} 상여") for k, v in bagg.items()]
        for col, nm in (("소득세", "소득세"), ("지방소득세", "지방소득세"), ("국민연금", "국민연금"), ("건강보험", "건강보험"), ("장기요양", "장기요양보험"), ("고용보험", "고용보험")):
            L.append(("예수금", 0, sum(r[col] for r in rows), None, f"{label} {nm}"))
        L.append((pay_acct, 0, sum(r["차인지급액"] for r in rows), pay_partner, memo))
        return self.add(date, L, tag=tag)

    def pay_withholding(self, date, label, rows_list, extra=(), tax_office="세무서", gu="구청", tag=None):
        it = sum(r["소득세"] for rows in rows_list for r in rows) + sum(x[1] for x in extra)
        lt = sum(r["지방소득세"] for rows in rows_list for r in rows) + sum(x[2] for x in extra)
        self.P(tax_office, "관공서"); self.P(gu, "관공서")
        return self.add(date, [("예수금", it, 0, tax_office, f"{label} 원천세 납부"), ("예수금", lt, 0, gu, f"{label} 지방소득세 납부"),
                               ("보통예금", 0, it, tax_office, f"{label} 원천세 납부"), ("보통예금", 0, lt, gu, f"{label} 지방소득세 납부")], tag=tag)

    def pay_insurance(self, date, label, rows, comp_map, sj_rate, tag=None, comp_to_yesu=False):
        """comp_map: grp -> (국민연금계정, 건강계정, 고용산재계정)"""
        emp_np = sum(r["국민연금"] for r in rows)
        emp_hl = sum(r["건강보험"] + r["장기요양"] for r in rows)
        emp_ei = sum(r["고용보험"] for r in rows)
        comp = defaultdict(int)
        cnp = chl = cei = 0
        for r in rows:
            a_np, a_hl, a_ei = comp_map[r["grp"]]
            c_np = r["국민연금"]; c_hl = r["건강보험"] + r["장기요양"]
            c_ei = r10(r["기본급"] * 0.0115) + r10(r["기본급"] * sj_rate)
            comp[a_np] += c_np; comp[a_hl] += c_hl; comp[a_ei] += c_ei
            cnp += c_np; chl += c_hl; cei += c_ei
        for n in ("국민연금공단", "국민건강보험공단", "근로복지공단"):
            self.P(n, "관공서")
        L = [("예수금", emp_np, 0, "국민연금공단", f"{label} 국민연금 근로자분"),
             ("예수금", emp_hl, 0, "국민건강보험공단", f"{label} 건강·장기요양 근로자분"),
             ("예수금", emp_ei, 0, "근로복지공단", f"{label} 고용보험 근로자분")]
        if comp_to_yesu:
            L += [("예수금", cnp, 0, "국민연금공단", f"{label} 국민연금"),
                  ("예수금", chl, 0, "국민건강보험공단", f"{label} 건강·장기요양"),
                  ("예수금", cei, 0, "근로복지공단", f"{label} 고용·산재보험")]
        else:
            nm = {0: "국민연금 회사부담", 1: "건강·장기요양 회사부담", 2: "고용·산재 회사부담"}
            for k, v in comp.items():
                L.append((k, v, 0, None, f"{label} 4대보험 회사부담"))
        L += [("보통예금", 0, emp_np + cnp, "국민연금공단", f"{label} 국민연금"),
              ("보통예금", 0, emp_hl + chl, "국민건강보험공단", f"{label} 건강·장기요양보험"),
              ("보통예금", 0, emp_ei + cei, "근로복지공단", f"{label} 고용·산재보험")]
        self.meta.setdefault("ins_comp", {})[label] = cnp + chl + cei
        return self.add(date, L, tag=tag)

    # ---------- 부가세 ----------
    def vat_settle(self, date, label, tag=None, auto=True):
        y = -self.bal("부가세예수금", upto=date)
        x = self.bal("부가세대급금", upto=date)
        self.P("세무서", "관공서")
        L = [("부가세예수금", y, 0, None, f"{label} 부가세 정리"), ("부가세대급금", 0, x, None, f"{label} 부가세 정리")]
        if y >= x:
            L.append(("미지급세금", 0, y - x, "세무서", f"{label} 부가세 납부세액"))
        else:
            L.append(("미수금", x - y, 0, "세무서", f"{label} 부가세 환급세액"))
        e = self.add(date, L, tag=tag or "auto:vat", auto=auto)
        self.meta.setdefault("vat_settle", []).append(dict(label=label, date=date, 매출세액=y, 매입세액=x, 납부=y - x))
        return y - x

    def vat_paid(self, label, amt):
        """부가세 납부 전표 금액 = 실제 신고·납부액(사실). 오류 장부는 정리액과 차이가 미지급세금 잔액으로 남는다."""
        key = (self.code, label)
        if not self.err:
            TRUTH_VAT[key] = amt
            return amt
        return TRUTH_VAT[key]

    # ---------- 법인세 ----------
    def pl(self):
        s = 0
        for k, (c, n, g) in CHART.items():
            if g in ("수익", "비용", "제조원가") and k != "법인세등":
                s += -self.bal(k)
        return s

    def post_tax(self, date, tag="auto:tax", post=True):
        pre = self.pl()
        tax = corp_tax(pre)
        self.meta["pretax"] = pre
        self.meta["tax"] = tax
        if not post or tax == 0:
            return tax
        pp = self.bal("선납세금")
        L = [("법인세등", tax, 0, None, "2025 법인세등 추산")]
        if tax >= pp:
            L += [("선납세금", 0, pp, None, "선납세금 대체"), ("미지급세금", 0, tax - pp, "세무서", "2025 법인세등 미지급")]
        else:
            L += [("선납세금", 0, pp, None, "선납세금 대체"), ("미수금", pp - tax, 0, "세무서", "법인세 환급예상")]
        self.add(date, L, tag=tag, auto=True)
        return tax

    # ---------- 마무리 ----------
    def finalize(self):
        self.entries.sort(key=lambda e: e["date"])  # stable
        cnt = defaultdict(int)
        for e in self.entries:
            cnt[e["date"]] += 1
            e["no"] = 50000 + cnt[e["date"]]
        for e in self.entries:
            for l in e["lines"]:
                if l[3]:
                    self.partners.setdefault(l[3], "기타")
        for k, p, dr, cr in self.opening:
            if p:
                self.partners.setdefault(p, "기타")

    def refs(self, tag):
        return [f"{e['date']:%m%d}-{e['no']}" for e in self.entries if e["tag"] == tag]

    def tagged(self, tag):
        return [e for e in self.entries if e["tag"] == tag]

    def nlines(self):
        return sum(len(e["lines"]) for e in self.entries)


def ref_of(e):
    return f"{e['date']:%m%d}-{e['no']}"


def depr_amount(cost, life, start, salvage=0, accum=0):
    """정액법 월할. start: 취득일(2025 이전이면 12개월)"""
    if start.year < Y:
        months = 12
    else:
        months = 12 - start.month + 1
    amt = int((cost - salvage) / life * months / 12)
    return max(0, min(amt, cost - salvage - accum))


# ---------------- 엑셀 출력 ----------------
def write_book(B, path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "분개장"
    ws.append(["분개장"])
    ws.append([f"회사명 : {B.name}"])
    ws.append([f"기간 : {Y}-01-01 ~ {Y}-12-31"])
    ws.append(["전표일자", "전표번호", "계정코드", "계정과목", "차변", "대변", "거래처", "적요"])
    for e in B.entries:
        d = dt.datetime(e["date"].year, e["date"].month, e["date"].day)
        for k, dr, cr, p, m in e["lines"]:
            c, n, g = CHART[k]
            ws.append([d, e["no"], c, n, dr or None, cr or None, p, m])
    for col, w in zip("ABCDEFGH", (12, 10, 9, 16, 15, 15, 22, 40)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=5, max_col=1):
        for c in row:
            c.number_format = "yyyy-mm-dd"
    ws2 = wb.create_sheet("매입매출장")
    ws2.append(["전표일자", "전표번호", "구분", "거래처", "공급가액", "부가세", "합계", "적요", "유형"])
    for e in B.entries:
        for v in e["vat"]:
            d = dt.datetime(e["date"].year, e["date"].month, e["date"].day)
            ws2.append([d, e["no"], v["구분"], v["거래처"], v["공급가액"], v["부가세"], v["공급가액"] + v["부가세"], v["적요"], v["유형"]])
    for row in ws2.iter_rows(min_row=2, max_col=1):
        for c in row:
            c.number_format = "yyyy-mm-dd"
    ws3 = wb.create_sheet("계정과목")
    ws3.append(["계정코드", "계정과목", "구분"])
    used = set(k for k, *_ in B.opening) | set(l[0] for e in B.entries for l in e["lines"])
    for k in sorted(used, key=lambda k: CHART[k][0]):
        c, n, g = CHART[k]
        ws3.append([c, n, g])
    ws4 = wb.create_sheet("거래처")
    ws4.append(["거래처코드", "거래처명", "구분"])
    for i, (n, kind) in enumerate(sorted(B.partners.items()), 1):
        ws4.append([f"{i:05d}", n, kind])
    ws5 = wb.create_sheet("기초잔액")
    ws5.append([f"기초잔액 ({Y}-01-01)"])
    ws5.append(["계정코드", "계정과목", "거래처", "차변", "대변"])
    for k, p, dr, cr in sorted(B.opening, key=lambda x: (CHART[x[0]][0], x[1] or "")):
        c, n, g = CHART[k]
        ws5.append([c, n, p, dr or None, cr or None])
    wb.save(path)


def write_simple_xlsx(path, sheets):
    """sheets: list of (title, header_lines(list of list), columns, rows)"""
    wb = openpyxl.Workbook()
    first = True
    for title, pre, cols, rows in sheets:
        ws = wb.active if first else wb.create_sheet(title)
        if first:
            ws.title = title
            first = False
        for p in pre:
            ws.append(p)
        ws.append(cols)
        for r in rows:
            ws.append([dt.datetime(x.year, x.month, x.day) if isinstance(x, dt.date) and not isinstance(x, dt.datetime) else x for x in r])
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, dt.datetime):
                    c.number_format = "yyyy-mm-dd"
        for i in range(1, len(cols) + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 16
    wb.save(path)


def bank_rows(B, acct="보통예금"):
    """사실(정상) 장부에서 통장 거래내역 생성"""
    bal = sum(dr - cr for k, p, dr, cr in B.opening if k == acct)
    rows = []
    for e in B.entries:
        net = sum(dr - cr for k, dr, cr, p, m in e["lines"] if k == acct)
        if net == 0:
            continue
        bl = [l for l in e["lines"] if l[0] == acct]
        cp = next((l[3] for l in bl if l[3]), None) or next((l[3] for l in e["lines"] if l[3] and l[0] != acct), "")
        memo = bl[0][4]
        bal += net
        rows.append((e["date"], memo[:20], cp or "", -net if net < 0 else None, net if net > 0 else None, bal))
    return sum(dr - cr for k, p, dr, cr in B.opening if k == acct), rows


def hometax_invoices(B, side):
    """사실 장부의 전자(세금)계산서 목록"""
    rng = random.Random(B.code + side)
    out = []
    for e in B.entries:
        for v in e["vat"]:
            if v["구분"] != side or v["유형"] not in ("과세", "영세", "면세", "불공"):
                continue
            kind = "전자계산서" if v["유형"] == "면세" else "전자세금계산서"
            ap = f"{e['date']:%Y%m%d}{rng.randint(41000000, 41999999)}{rng.randint(10000000, 99999999)}"
            out.append((e["date"], ap, kind, bizno(v["거래처"]), v["거래처"], v["공급가액"], v["부가세"], v["공급가액"] + v["부가세"], v["적요"][:20]))
    return out
