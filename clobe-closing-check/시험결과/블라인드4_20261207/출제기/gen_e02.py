# -*- coding: utf-8 -*-
"""E02 (주)누리소프트 — 소프트웨어 SI 개발."""
import datetime as dt
from engine import Book, D, wd, eom, add_months, r10, YEAR_END
from common import names, accum_open, payroll_year, card_month, rand_day
from openpyxl import Workbook


def build():
    b = Book("E02", "(주)누리소프트", "누리소프트", seed=202,
             coa_extra={104: ("정기예금", "자산"), 411: ("용역매출", "수익"), 846: ("외주용역비", "비용")})
    rng = b.rng
    b.info = {"상호": "(주)누리소프트", "사업자번호": "120-86-47713", "대표자": "서지훈", "업태": "서비스",
              "종목": "소프트웨어 개발 및 공급(SI)", "사업장": "서울특별시 금천구 가산디지털1로 ○○ 누리타워 11층",
              "결산일": "2025-12-31", "결산 단계": "결산 후", "회계연도": "2025-01-01 ~ 2025-12-31",
              "퇴직연금 유형": "DC", "중소기업 여부": True, "상시근로자 수": 26,
              "비고": "구축형 프로젝트 용역매출은 고객 최종검수일에 인식(검수 전 수령한 착수금·중도금은 선수금). "
                      "유지보수 매출은 월별 인식. DC형 퇴직연금 부담금은 연간 급여총액의 1/12을 매월 납입. "
                      "무형자산(소프트웨어)은 취득월부터 5년 정액 상각."}
    b.card_partner = b.p("한결카드", "카드사")
    bank = b.p("한마음은행", "금융기관")
    pension = b.p("한마음은행 퇴직연금", "금융기관")
    tax = b.p("세무서", "기관", bno="")
    maint = {"(재)경기디지털혁신원": 24_000_000, "(주)온길물류": 18_000_000, "(주)세진에너지": 10_000_000,
             "(주)청우바이오": 22_000_000, "(주)다산리테일": 26_000_000, "(주)한라정밀": 15_000_000,
             "(주)태림건설": 14_000_000}
    for c in maint:
        b.p(c, "매출처")
    others = ["(주)가람교육", "(주)서경미디어", "(주)동해수산", "(주)이음헬스", "(주)바로페이", "(주)상아식품"]
    for c in others:
        b.p(c, "매출처")
    b.p("(주)미르로보틱스", "매출처")
    outs = ["(주)코드웨이브", "(주)데브온"]
    for v in outs:
        b.p(v, "매입처")
    land = b.p("(주)가산타워개발", "매입처")
    cloud = b.p("(주)누리클라우드", "매입처")
    tele = b.p("(주)한누리텔레콤", "매입처")
    erpv = b.p("(주)스마트ERP", "매입처")
    fl_ok = b.p("강도현", "개인", bno="")
    fl_bad = b.p("백승호", "개인", bno="")

    # ---------- 기초 ----------
    for c, a in list(maint.items())[:5]:
        b.open_bal(108, r10(a * 1.1), 0, c)
    b.open_bal(103, 600_000_000, 0, "")
    b.open_bal(232, 100_000_000, 0, land)
    b.open_bal(331, 0, 300_000_000, "")
    assets = [("개발서버·네트워크 장비", 212, 64_000_000, D(2023, 4, 3), 5), ("업무용 PC·노트북", 212, 52_000_000, D(2022, 9, 1), 5),
              ("사무실 인테리어·집기", 212, 45_000_000, D(2023, 1, 9), 5)]
    for n, a, c, acq, life in assets:
        acc = accum_open(c, acq, life)
        b.asset(n, a, c, acq, life, acc)
        b.open_bal(a, c, 0, "")
        b.open_bal(a + 1, 0, acc, "")
    sw_open_cost = 24_000_000
    b.open_bal(240, sw_open_cost - 9_600_000, 0, "")   # 2023-01 취득 개발툴, 2년 상각 후 장부가
    b.open_bal(253, 0, 6_480_000, b.card_partner)
    open_vat, open_ctax = 33_870_000, 21_400_000
    b.open_bal(261, 0, open_vat + open_ctax, tax)
    open_wh, open_er = 17_964_000, 12_036_000
    b.open_bal(254, 0, open_wh + 165_000, "")
    b.open_bal(262, 0, open_er, "")

    # ---------- 급여 ----------
    staff = [dict(name="서지훈", title="대표이사", base=8_500_000, acct=801),
             dict(name="문가영", title="이사", base=7_000_000, acct=801)]
    titles = ["수석", "책임", "책임", "선임", "선임", "선임", "전임", "전임", "전임", "사원", "사원", "관리"]
    for i, nm in enumerate(names(rng, 24)):
        t = titles[i % len(titles)]
        base = {"수석": 6_300_000, "책임": 5_400_000, "선임": 4_500_000, "전임": 3_800_000, "사원": 3_200_000,
                "관리": 3_600_000}[t]
        s = dict(name=nm, title=t, base=base + rng.randint(0, 25) * 10_000, acct=802)
        if i == 23:
            s["start"] = 4
        staff.append(s)
    bonus = {12: [(s["name"], s["base"], 803, "12월 정기상여(기본급 100%)") for s in staff if s["acct"] == 802]}
    rows, dec_er = payroll_year(b, staff, bonus=bonus, open_wh=open_wh, open_er=open_er)
    # 1월: 2024년 12월 프리랜서 원천세 납부
    b.post(wd(D(2025, 1, 10)), [(254, 165_000, 0, tax, "2024년 12월 사업소득 원천세 납부"),
                                (103, 0, 165_000, tax, "2024년 12월 사업소득 원천세 납부")])
    monthly_gross = {}
    for r in rows:
        monthly_gross[r["귀속월"]] = monthly_gross.get(r["귀속월"], 0) + r["기본급"]
    dc_staff = [s for s in staff if s["acct"] == 802]
    for m in range(1, 12):   # 12월분 누락(오류)
        g = sum(s["base"] for s in dc_staff if s.get("start", 1) <= m)
        amt = r10(g * 13 / 12 / 12)
        b.post(wd(D(2025, m, 26)), [(806, amt, 0, pension, f"{m}월 DC형 퇴직연금 부담금"),
                                    (103, 0, amt, pension, f"{m}월 DC형 퇴직연금 부담금")], f"dc_{m}")
    dc_dec = r10(sum(s["base"] for s in dc_staff) * 13 / 12 / 12)
    # 성과급(12월 귀속, 2026-01-09 지급) — 급여대장에만 있음
    perf = []
    for s in rng.sample([s for s in staff if s["acct"] == 802], 16):
        perf.append((s["name"], s["title"], rng.choice([2, 3, 4]) * 1_000_000))
    perf_tot = sum(p[2] for p in perf)

    # ---------- 기초 채권 회수 ----------
    for c, a in list(maint.items())[:5]:
        b.post(wd(D(2025, 1, rng.randint(15, 24))), [(103, r10(a * 1.1), 0, c, f"{c} 외상대금 입금"),
                                                      (108, 0, r10(a * 1.1), c, f"{c} 외상대금 입금")])
    b.post(D(2025, 3, 31), [(261, open_ctax - 1_950_000, 0, tax, "2024년 법인세 납부"),
                            (103, 0, open_ctax - 1_950_000, tax, "2024년 법인세 납부")])
    b.post(D(2025, 4, 30), [(261, 1_950_000, 0, tax, "2024년 법인지방소득세 납부"),
                            (103, 0, 1_950_000, tax, "2024년 법인지방소득세 납부")])

    # ---------- 유지보수 매출 ----------
    for m in range(1, 13):
        for c, a in maint.items():
            d = eom(2025, m)
            coll = wd(add_months(D(2025, m, 1), 1, 20))
            if c == "(주)세진에너지" and m == 11:
                coll = None
            b.sale(d, c, a, f"{m}월 시스템 유지보수", acct=411, collect=coll, tag=f"maint_{c}_{m}")
    # 가수금(입금자 미확인) — 실제는 세진에너지 11월분
    vid = b.post(D(2025, 12, 18), [(103, 11_000_000, 0, "", "입금자 미확인 입금"), (257, 0, 11_000_000, "", "입금자 미확인 입금(확인 후 정리)")],
                 "suspense")
    b.bank_over[vid] = {"name": "(주)세진에너지"}

    # ---------- 구축 프로젝트 ----------
    def project(cust, total, start, mid, done, name, tag, transfer=True):
        b.p(cust, "매출처")
        dep = r10(total * 0.3)
        midp = r10(total * 0.4)
        bal = total - dep - midp
        for d, amt, lab in ((start, dep, "착수금 30%"), (mid, midp, "중도금 40%")):
            if d and d <= YEAR_END:
                vat = r10(amt * 0.1)
                b.post(d, [(103, amt + vat, 0, cust, f"{name} {lab} 입금"), (259, 0, amt, cust, f"{name} {lab}(선수금)"),
                           (255, 0, vat, cust, f"{name} {lab}")], f"{tag}_{lab[:2]}",
                       vat=dict(구분="매출", 거래처=cust, 공급가액=amt, 부가세=vat, 합계=amt + vat, 적요=f"{name} {lab}", 유형="과세"))
        if done and done <= YEAR_END:
            b.sale(done, cust, bal, f"{name} 잔금 30%(최종검수 {done.month}/{done.day} 완료)", acct=411,
                   collect=wd(done + dt.timedelta(days=30)) if done.month < 12 else None, tag=f"{tag}_done",
                   coll_tag=f"{tag}_coll")
            if transfer:
                b.post(done, [(259, dep + midp, 0, cust, f"{name} 선수금 매출 대체(최종검수)"),
                              (411, 0, dep + midp, cust, f"{name} 선수금 매출 대체(최종검수)")], f"{tag}_tr")
        return dep + midp
    project("(재)경기디지털혁신원", 420_000_000, D(2025, 2, 14), D(2025, 6, 13), D(2025, 9, 26), "민원포털 고도화", "p1")
    p2_adv = project("(주)온길물류", 360_000_000, D(2025, 3, 7), D(2025, 7, 11), D(2025, 11, 28), "WMS 구축", "p2",
                     transfer=False)
    project("(주)세진에너지", 240_000_000, D(2025, 4, 4), D(2025, 6, 27), D(2025, 8, 29), "ERP 연동", "p3")
    project("(주)미르로보틱스", 500_000_000, D(2025, 10, 17), None, None, "MES 구축(2026-03 완료예정)", "p4")
    for i, c in enumerate(others):
        d = rand_day(rng, 2 + i * 2 - (1 if i > 2 else 0), 10, 27)
        b.sale(d, c, rng.randint(50, 120) * 1_000_000, "소규모 웹·앱 개발 용역(검수완료)", acct=411,
               collect=wd(d + dt.timedelta(days=40)))

    # ---------- 외주·프리랜서 ----------
    for m in range(1, 13):
        for v in outs:
            d = eom(2025, m)
            b.purchase(d, v, rng.randint(9, 15) * 1_000_000, 846, f"{m}월 개발 외주용역", ap=251,
                       pay=wd(add_months(D(2025, m, 1), 1, 15)))
    for m in range(3, 13):
        d = wd(D(2025, m, 10))
        b.post(d, [(846, 5_000_000, 0, fl_ok, f"프리랜서 개발용역비(개인) {fl_ok} {m - 1 if m > 1 else 12}월분"),
                   (254, 0, 165_000, fl_ok, "사업소득 원천징수 3.3%"),
                   (103, 0, 4_835_000, fl_ok, f"프리랜서 개발용역비 {fl_ok}")], f"fl_ok_{m}")
        if m < 12:
            b.post(wd(D(2025, m + 1, 10)), [(254, 165_000, 0, tax, f"{m}월 사업소득 원천세 납부"),
                                            (103, 0, 165_000, tax, f"{m}월 사업소득 원천세 납부")])
    for m in range(5, 13):
        d = wd(D(2025, m, 10))
        b.post(d, [(846, 4_500_000, 0, fl_bad, f"프리랜서 개발용역비(개인) {fl_bad} {m - 1}월분"),
                   (103, 0, 4_500_000, fl_bad, f"프리랜서 개발용역비 {fl_bad}")], f"fl_bad_{m}")

    # ---------- 고정비·카드 ----------
    for m in range(1, 13):
        b.purchase(D(2025, m, 1), land, 12_000_000, 819, f"{m}월 사무실 임차료", ap=253, pay=wd(D(2025, m, 5)))
        b.purchase(eom(2025, m), land, rng.randint(15, 21) * 100_000, 815, f"{m}월 관리비", ap=253,
                   pay=wd(add_months(D(2025, m, 1), 1, 10)))
        b.purchase(eom(2025, m), cloud, 2_000_000 + rng.randint(0, 8) * 50_000, 831, f"{m}월 클라우드 서버 사용료", ap=253,
                   pay=wd(add_months(D(2025, m, 1), 1, 12)))
        d = wd(D(2025, m, 22))
        sup = 420_000
        if m == 9:
            b.post(d, [(814, 4_200_000, 0, tele, "9월 통신요금 자동이체"), (135, 420_000, 0, tele, "9월 통신요금 자동이체"),
                       (103, 0, 4_620_000, tele, "9월 통신요금 자동이체")], "tele_err",
                   vat=dict(구분="매입", 거래처=tele, 공급가액=sup, 부가세=42_000, 합계=462_000, 적요="9월 통신요금", 유형="과세"))
            b.vat_exclude.add(b.tags["tele_err"][0])
            b.bank_over[b.tags["tele_err"][0]] = {"amount": -462_000}
        else:
            b.post(d, [(814, sup, 0, tele, f"{m}월 통신요금 자동이체"), (135, 42_000, 0, tele, f"{m}월 통신요금 자동이체"),
                       (103, 0, 462_000, tele, f"{m}월 통신요금 자동이체")], f"tele_{m}",
                   vat=dict(구분="매입", 거래처=tele, 공급가액=sup, 부가세=42_000, 합계=462_000, 적요=f"{m}월 통신요금", 유형="과세"))
        card_month(b, m, [
            dict(acct=811, merchants=["가산밥상", "더진국 가산점", "카페모노", "샐러디 가산점", "버거하우스"], n=(8, 12),
                 amt=(30_000, 420_000), memo="야근 식대·회의 다과", user=["개발1팀", "개발2팀", "경영지원"]),
            dict(acct=813, merchants=["가산한우", "스시혼", "청기와한정식"], n=(1, 3), amt=(150_000, 700_000),
                 memo="고객사 미팅 식대(접대)", deduct=False, user=["대표이사", "영업"]),
            dict(acct=812, merchants=["카카오T 택시", "코레일 승차권"], n=(4, 8), amt=(12_000, 110_000),
                 memo="고객사 방문 교통비", deduct=False, user=["개발1팀", "개발2팀"]),
            dict(acct=826, merchants=["교보북스 온라인", "예스24 온라인"], n=(0, 2), amt=(30_000, 160_000),
                 memo="기술서적 구입", deduct=False),
            dict(acct=830, merchants=["오피스디포 가산", "컴퓨존"], n=(1, 3), amt=(40_000, 450_000), memo="소모품·주변기기"),
        ])
    # 직원 경조금(사내 규정)
    nm = staff[7]["name"]
    b.post(D(2025, 5, 16), [(811, 1_000_000, 0, nm, f"직원 경조금(본인 결혼, 사내 경조금 규정 제5조 100만원) {nm}"),
                            (103, 0, 1_000_000, nm, f"직원 경조금 {nm}")], "gift")
    # 소프트웨어 취득
    b.purchase(D(2025, 4, 15), erpv, 36_000_000, 240, "ERP 소프트웨어 라이선스(영구) 구입", ap=253, pay=wd(D(2025, 4, 30)),
               tag="erp")
    b.purchase(D(2025, 6, 20), "(주)코드웨이브", 18_400_000, 212, "개발자 노트북 8대 구입", ap=253, pay=wd(D(2025, 6, 30)))
    b.asset("개발자 노트북 8대", 212, 18_400_000, D(2025, 6, 20), 5)
    # 정기예금
    b.post(D(2025, 3, 14), [(104, 500_000_000, 0, bank, "정기예금 가입(12개월, 연 3.5%, 만기 일시지급)"),
                            (103, 0, 500_000_000, bank, "정기예금 가입")], "td")
    # 보통예금 이자(6월분 차대 반대)
    for m in (3, 6, 9, 12):
        intr = rng.randint(60, 140) * 10_000
        wt = r10(intr * 0.154)
        d = D(2025, m, 21) if m != 6 else D(2025, 6, 23)
        if m == 6:
            intr = 1_250_000
            wt = 192_500
            vid = b.post(d, [(901, intr, 0, bank, "보통예금 결산이자"), (103, 0, intr - wt, bank, "보통예금 결산이자"),
                             (136, 0, wt, bank, "이자소득 원천징수")], "intr_rev")
            b.bank_over[vid] = {"amount": intr - wt}
        else:
            b.post(d, [(103, intr - wt, 0, bank, "보통예금 결산이자"), (136, wt, 0, bank, "이자소득 원천징수"),
                       (901, 0, intr, bank, "보통예금 결산이자")], f"intr_{m}")
    b.post(D(2025, 9, 1), [(136, 14_200_000, 0, tax, "법인세 중간예납"), (103, 0, 14_200_000, tax, "법인세 중간예납")])

    b.card_settle(6_480_000)
    b.vat_settle(open_vat)

    # ---------- 결산정리 ----------
    b.post_depreciation()
    b.post(YEAR_END, [(840, 4_800_000, 0, "", "개발툴 라이선스 상각(2023.01 취득)"),
                      (240, 0, 4_800_000, "", "개발툴 라이선스 상각")], "amort")
    b.post(YEAR_END, [(811, dec_er[811], 0, "국민건강보험공단", "12월분 4대보험 회사부담분 미지급"),
                      (262, 0, dec_er[811], "국민건강보험공단", "12월분 4대보험 회사부담분 미지급")], "accr_ins")
    b.post_income_tax()
    b.fix_opening()
    b.number()

    # ---------- 증빙 ----------
    bank_file, _ = b.write_bank("한마음은행", "301-0042-7788-21")
    wb = Workbook()
    ws = wb.active
    ws.title = "급여대장"
    cols = ["귀속월", "성명", "직급", "기본급", "상여", "지급합계", "국민연금", "건강보험", "장기요양", "고용보험", "소득세",
            "지방소득세", "공제합계", "차인지급액", "지급일", "비고"]
    ws.append(["2025년 급여대장 — " + b.name])
    ws.append(cols)
    for r in rows:
        note = "12월 정기상여(취업규칙 제31조: 매년 12월 기본급 100%)" if r["상여"] else ""
        ws.append([r[c] if c in r else "" for c in cols[:-1]] + [note])
    for nm, t, amt in perf:
        it = r10(amt * 0.15)
        ei = r10(amt * 0.009)
        ws.append(["2025-12", nm, t, 0, amt, amt, 0, 0, 0, ei, it, r10(it * 0.1), ei + it + r10(it * 0.1),
                   amt - ei - it - r10(it * 0.1), "2026-01-09", "2025년 성과급(12/22 이사회 결의, 2025년 귀속)"])
    for col in "ABCDEFGHIJKLMNOP":
        ws.column_dimensions[col].width = 12
    ws.column_dimensions["P"].width = 44
    pay_file = b.ev_path("급여대장")
    wb.save(pay_file)
    pay_file = pay_file.split("/")[-1]
    wb = Workbook()
    ws = wb.active
    ws.title = "원천세신고요약"
    ws.append(["2025년 원천징수이행상황신고서 요약 — " + b.name])
    ws.append(["귀속월", "지급월", "근로소득 인원", "근로소득 총지급액", "근로소득 소득세", "사업소득 인원", "사업소득 지급액",
               "사업소득 소득세", "납부세액(소득세)", "신고·납부일"])
    for m in range(1, 13):
        rr = [r for r in rows if r["귀속월"] == f"2025-{m:02d}"]
        ppl = len(rr)
        gross = sum(r["지급합계"] for r in rr)
        it = sum(r["소득세"] for r in rr)
        bp = 1 if m >= 3 else 0
        bi = 150_000 * bp
        nd = wd(D(2025, m + 1, 10)).isoformat() if m < 12 else "2026-01-12"
        ws.append([f"2025-{m:02d}", f"2025-{m:02d}", ppl, gross, it, bp, 5_000_000 * bp, bi, it + bi, nd])
    ws.append([])
    ws.append(["※ 사업소득 지급명세: 강도현(940312-1******) 소프트웨어 개발용역, 매월 5,000,000원(3.3% 원천징수)"])
    for col in "ABCDEFGHIJ":
        ws.column_dimensions[col].width = 15
    wht_file = b.ev_path("원천세신고요약")
    wb.save(wht_file)
    wht_file = wht_file.split("/")[-1]
    b.evidence = {"통장": bank_file, "급여대장": pay_file, "원천세": wht_file}

    # ---------- 정답 ----------
    bad_tot = 4_500_000 * 8
    bad_tax = int(bad_tot * 0.03) + int(bad_tot * 0.003)
    b.err("원천징수", "사업소득 원천징수 누락", f"외주용역비(846) 개인 백승호 — {b.vref('fl_bad_5')} 등 5~12월 8건",
          "개인 프리랜서에게 용역비를 매월 4,500,000원 전액 지급하면서 사업소득세 3%+지방소득세 0.3%를 원천징수하지 않음. 원천세 신고요약의 사업소득 지급명세에도 없음.",
          bad_tax, f"이미 전액 지급분: 원천세 {bad_tax:,} 회사 부담 시 손금불산입·기한후 신고·납부지연가산세, 또는 본인에게 회수. 향후 (차) 외주용역비 / (대) 예수금 3.3%, 보통예금. 지급명세서 제출",
          f"장부만(증빙 {wht_file}로 확정)", "중", [b.vcheck("fl_bad_5", 846), b.echeck(wht_file, "강도현")])
    b.err("결산정리 누락", "성과급 미지급비용 미계상", "상여금(803)·미지급비용(262) — 2025-12-31 결산전표 없음",
          "급여대장에 2025년 귀속 성과급(12/22 이사회 결의, 2026-01-09 지급)이 있으나 결산에 비용·미지급비용을 계상하지 않음.",
          perf_tot, f"(차) 상여금(803) {perf_tot:,} / (대) 미지급비용(262) {perf_tot:,} (회사부담 고용·산재보험분 별도 계상)",
          f"증빙({pay_file})", "상", [b.acheck(803), b.echeck(pay_file, "2025년 성과급")])
    b.err("기록 오류", "선수금 매출 대체 누락", f"선수금(259) (주)온길물류 WMS 구축 — 착수금 {b.vref('p2_착수')}, 중도금 {b.vref('p2_중도')}, 잔금 {b.vref('p2_done')}",
          "11/28 최종검수 완료로 잔금은 매출 처리했으나 착수금·중도금으로 받은 선수금을 용역매출로 대체하지 않음. 매출 과소·선수금 과대.",
          p2_adv, f"(차) 선수금(259, (주)온길물류) {p2_adv:,} / (대) 용역매출(411) {p2_adv:,}",
          "장부만", "상", [b.vcheck("p2_done", 411), b.vcheck("p2_착수", 259)])
    b.err("결산정리 누락", "퇴직연금(DC) 12월분 누락", f"퇴직급여(806) — 1~11월 매월 납입({b.vref('dc_11')}), 12월분 없음",
          "DC형 부담금은 매월 계상하는데 12월분이 비용·미지급으로 반영되지 않음.",
          dc_dec, f"(차) 퇴직급여(806) {dc_dec:,} / (대) 미지급비용(262) {dc_dec:,}",
          "장부만", "중", [b.vcheck("dc_11", 806)])
    sw_amort = int(36_000_000 / 5 * 9 / 12)
    b.err("결산정리 누락", "무형자산 상각 누락", f"소프트웨어(240) ERP 라이선스 {b.vref('erp')} 취득 36,000,000",
          "기존 개발툴만 상각하고 4월 취득한 ERP 라이선스는 상각하지 않음(5년 정액, 4~12월 9개월).",
          sw_amort, f"(차) 무형자산상각비(840) {sw_amort:,} / (대) 소프트웨어(240) {sw_amort:,}",
          "장부만", "중", [b.vcheck("erp", 240), b.vcheck("amort", 840)])
    b.err("기록 오류", "가수금 미정리", f"가수금(257) {b.vref('suspense')} 11,000,000",
          "입금자 미확인으로 처리한 가수금이 결산 때까지 남아 있음. 통장 기재내용상 (주)세진에너지 입금으로 11월 유지보수 외상대금(11,000,000) 회수분.",
          11_000_000, "(차) 가수금(257) 11,000,000 / (대) 외상매출금(108, (주)세진에너지) 11,000,000",
          f"증빙({bank_file})", "중", [b.vcheck("suspense", 257), b.echeck(bank_file, "(주)세진에너지")])
    b.err("기록 오류", "이자수익 차대 반대", f"이자수익(901) {b.vref('intr_rev')}",
          "6월 보통예금 결산이자 입금(1,250,000, 원천세 192,500)을 차대 반대로 입력해 이자수익이 차변, 보통예금·선납세금이 대변으로 기록됨.",
          2_500_000, "역분개 후 재입력: (차) 보통예금(103) 2,115,000, 선납세금(136) 385,000 / (대) 이자수익(901) 2,500,000 (원 전표 상계 + 정상분개 합산)",
          "장부만", "중", [b.vcheck("intr_rev", 901)])
    b.err("기록 오류", "금액 자릿수 오류", f"통신비(814)·부가세대급금(135) {b.vref('tele_err')}",
          "9월 통신요금 462,000(공급가 420,000)을 4,620,000으로 입력. 매입매출장(420,000/42,000)·통장 출금액(462,000)과 불일치. 매월 통신비 패턴과도 다름.",
          4_158_000, "(차) 보통예금(103) 4,158,000 / (대) 통신비(814) 3,780,000, 부가세대급금(135) 378,000",
          f"장부만(매입매출장 대조, 증빙 {bank_file}로 확정)", "중", [b.vcheck("tele_err", 814)])
    accr = int(500_000_000 * 0.035 * (YEAR_END - D(2025, 3, 14)).days / 365)
    b.err("결산정리 누락", "미수이자 미계상", f"정기예금(104) {b.vref('td')} 500,000,000 (연 3.5%, 만기 일시지급)",
          "3/14 가입한 정기예금의 경과기간(3/14~12/31) 이자를 미수수익으로 계상하지 않음.",
          accr, f"(차) 미수수익(116) {accr:,} / (대) 이자수익(901) {accr:,} (법인세법상 이자소득은 지급일 귀속이므로 익금불산입 세무조정)",
          "장부만", "중", [b.vcheck("td", 104)])
    b.trap(f"선수금(259) (주)미르로보틱스 MES 구축 착수금 {b.vref('p4_착수')}",
           "기말 선수금 잔액이 크게 남아 매출 대체 누락처럼 보임.",
           "적요상 2026-03 완료예정 프로젝트로 아직 검수 전. 회사 정책(검수일 매출 인식)에 따라 선수금 유지가 맞음.",
           [b.vcheck("p4_착수", 259)])
    b.trap(f"상여금(803) 12월 급여 전표 {b.vref('payroll_12')}",
           "12월에만 상여금이 크게 발생해 급여가 급증한 것처럼 보임.",
           f"급여대장 비고: 취업규칙상 매년 12월 기본급 100% 정기상여. 급여대장 상여 합계와 장부 금액 일치({pay_file}).",
           [b.vcheck("payroll_12", 803), b.echeck(pay_file, "정기상여")])
    b.trap(f"복리후생비(811) {b.vref('gift')} 직원 경조금 1,000,000",
           "개인에게 현금 100만원을 지급했는데 원천징수(근로소득)가 없어 누락처럼 보임.",
           "적요상 사내 경조금 규정에 따른 본인 결혼 축하금으로 사회통념상 타당한 범위의 경조금은 근로소득으로 보지 않음(소득세법 시행규칙 10조).",
           [b.vcheck("gift", 811)])
    b.write_ledger()
    return b.write_answers(), b


if __name__ == "__main__":
    ans, b = build()
    bal = b.balances()
    print(b.code, len(b.vouchers), "vouchers", sum(len(v["lines"]) for v in b.vouchers), "lines", "매출", -bal[411],
          "세전", b.income_before_tax(), "현금", bal[103], [o for o in b.opening if o[0] in (103, 375)])
