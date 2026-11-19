"""예시 장부 세트(장부·정답지·채점표) 생성 + 검증.

사용:  python make_ledger.py --plan 설계서.json --out 출력폴더 [--date 20261113] [--version v1.0]

검증을 모두 통과해야만 출력 폴더에 파일을 저장한다. 같은 이름 파일이 있으면 덮어쓰지 않고 멈춘다.
"""
import argparse
import hashlib
import json
import os
import secrets
import shutil
import sys
import tempfile
import time
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

import accounts as A               # noqa: E402
import checks                       # noqa: E402
import excel_io as X                # noqa: E402
import ledger_format as F           # noqa: E402
import plants as P                  # noqa: E402
from generator import Generator     # noqa: E402

FORBIDDEN = ["오류", "함정", "정답", "누락", "중복", "틀린", "잘못", "실수", "미계상", "미설정", "error", "trap", "answer"]
DEFAULTS = {"업종": "랜덤", "직원수": "랜덤", "연매출": "랜덤", "퇴직연금": "자동", "현실감": "상세",
            "오류": {"개수": "랜덤"}, "함정": {"개수": "랜덤"}, "고정시험지": False, "시드": None, "시험지명": "", "형식변형": [],
            # 심사 v2.0: "결산 전"이면 결산정리 분개가 없는 장부(plants.PRE_TODO_AUTO 자동으로 심음).
            # 결산단계표시 False면 회사 정보에 결산 단계를 적지 않는다(탐지 스킬이 스스로 알아채는지 시험)
            "결산단계": "결산 후", "결산단계표시": True,
            # 심사 v2.1: true면 장부 폴더에 급여대장 증빙(급여대장_YYYY_회사.xlsx)을 함께 만든다(E-1·E-2를 심을 수 있음)
            "증빙": False,
            # 심사 v2.2: true면 계정 체크리스트 오류(K-1·K-2)와 함정(경조금20만이하)을 심을 수 있고, 검사기가 K 기준도 본다
            "계정점검": False}


RANDOM = "랜덤"


def normalize(plan):
    """설계서 값 확인. '랜덤'인 항목은 시드가 정해진 뒤 resolve_profile에서 정한다."""
    p = dict(DEFAULTS)
    p.update({k: v for k, v in plan.items() if v is not None or k == "시드"})
    if p["업종"] != RANDOM and p["업종"] not in A.INDUSTRIES:
        raise ValueError(f"업종은 {', '.join(A.INDUSTRIES)} 또는 랜덤이어야 합니다: {p['업종']}")
    if p["직원수"] != RANDOM:
        p["직원수"] = int(p["직원수"])
    if p["연매출"] != RANDOM:
        p["연매출"] = int(p["연매출"])
    return p


def resolve_profile(p, seed):
    """'랜덤' 항목(업종·직원수·연매출)을 시드로 정한다. 같은 시드 → 같은 값."""
    import random
    rng = random.Random(f"{seed}-profile")
    p = dict(p)
    p["랜덤으로 정한 항목"] = [k for k in ("업종", "직원수", "연매출") if p[k] == RANDOM]
    if p["업종"] == RANDOM:
        p["업종"] = rng.choice(list(A.INDUSTRIES))
    if p["연매출"] == RANDOM:
        # 3억~50억, 작은 회사가 더 자주 나오도록 로그 균등 분포. 천만원 단위
        p["연매출"] = int(round(3e8 * (50 / 3) ** rng.random() / 1e7)) * 10_000_000
    if p["직원수"] == RANDOM:
        # 직원 1인당 매출 1억~2.5억 정도로 맞춤
        p["직원수"] = max(2, min(40, round(p["연매출"] / rng.uniform(1e8, 2.5e8))))
    validate(p)
    return p


def validate(p):
    if not (1 <= p["직원수"] <= 300):
        raise ValueError("직원수는 1~300명 사이로 지정하세요.")
    if not (100_000_000 <= p["연매출"] <= 50_000_000_000):
        raise ValueError("연매출은 1억~500억 사이로 지정하세요.")
    if p["퇴직연금"] not in ("자동", "DB형", "DC형", "없음"):
        raise ValueError("퇴직연금은 자동·DB형·DC형·없음 중 하나여야 합니다.")
    if p["현실감"] not in ("상세", "단순"):
        raise ValueError("현실감은 상세 또는 단순이어야 합니다.")
    if p["결산단계"] not in ("결산 후", "결산 전"):
        raise ValueError("결산단계는 '결산 후' 또는 '결산 전'이어야 합니다.")


def resolve_seed(p):
    if p.get("시드") not in (None, ""):
        return int(p["시드"]), "설계서에 지정한 시드"
    if p["고정시험지"]:
        key = {k: p[k] for k in ("업종", "직원수", "연매출", "퇴직연금", "현실감", "오류", "함정")}
        if p.get("배치번호"):
            key["배치번호"] = p["배치번호"]
        h = hashlib.sha256(json.dumps(key, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()
        return int(h[:8], 16), "고정 시험지: 조건으로 계산한 시드"
    return secrets.randbits(31), "무작위 시드(아래 값을 설계서에 넣으면 똑같이 다시 만들 수 있음)"


def build(p, seed, fmt=None):
    errors, traps, pension = P.select(p, seed)
    profile = {"industry": p["업종"], "employees": p["직원수"], "revenue": p["연매출"],
               "pension": pension, "detail": p["현실감"] == "상세"}
    import random
    gen = Generator(profile, random.Random(f"{seed}-gen"))
    if p["결산단계"] == "결산 전" and p["결산단계표시"]:
        gen.L.company["stage"] = "결산 전"
    if p["증빙"]:
        gen.opt["evidence"] = True
    if p["결산단계"] == "결산 전":
        # 결산 전 장부에는 기말 외화환산(결산정리 분개)이 있을 수 없다. 무작위 외화예금을 끄고,
        # B-10을 일부러 심을 때만 B10.setup이 다시 켠다(아래 setup이 뒤에 실행됨)
        gen.opt["fx"] = False
    for pl in errors + traps:
        pl.setup(gen)
    gen.build_operating()
    for pl in traps + errors:
        pl.prepare(gen)
    gen.finalize()
    correct = gen.L.clone()
    L = gen.L
    order = {c: i for i, c in enumerate(P.INJECT_ORDER)}
    for pl in sorted(errors, key=lambda x: order[x.code]):
        pl.inject(L, gen)
    for t in traps:
        t.finish(L, gen)
    per_day = bool((fmt or {}).get("wehago"))
    L.number(per_day)
    correct.number(per_day)
    return gen, L, correct, errors, traps


def resolve_locs(pl, L, attr="locs"):
    out = []
    for kind, v in getattr(pl, attr):
        out.append(L.get(v).jv if kind == "jv" else v)
    return out


def overlap(a, b):
    return bool(set(a) & set(b))


def model_year():
    from model import YEAR
    return YEAR


def verify(ledger_path, L, correct, errors, traps, err_locs, trap_locs, fmt=None, payroll=None, kcheck=False):
    """검증 결과 [(항목, 통과/실패, 내용)]"""
    rows = []
    view = X.read_ledger(ledger_path, fmt)     # 파일에서 다시 읽어 검사한다(탐지 스킬이 보는 그대로)
    if payroll:
        view["payroll"] = payroll               # 증빙 시험지: 급여대장(바르게 처리한 장부 기준)
    view["kcheck"] = kcheck

    # 1) 전표별 차변=대변
    per = {}
    for l in view["lines"]:
        d, c = per.get(l["jv"], (0, 0))
        per[l["jv"]] = (d + l["dr"], c + l["cr"])
    bad = [j for j, (d, c) in per.items() if d != c]
    tot_dr = sum(l["dr"] for l in view["lines"])
    tot_cr = sum(l["cr"] for l in view["lines"])
    rows.append(("전표별 차변 합계 = 대변 합계", "통과" if not bad else "실패",
                 f"전표 {len(per)}건, 불일치 {len(bad)}건 {bad[:5]} / 전체 차변 {tot_dr:,} · 대변 {tot_cr:,}"))

    # 2) 기말 잔액 = 기초 + 전표 증감
    mv = {}
    for l in view["lines"]:
        nat = view["balances"].get(l["account"], {}).get("nature") or A.nature(l["account"])
        sign = 1 if nat in A.DEBIT_NATURE else -1
        mv[l["account"]] = mv.get(l["account"], 0) + sign * (l["dr"] - l["cr"])
    mism = [a for a, b in view["balances"].items() if b["open"] + mv.get(a, 0) != b["close"]]
    missing = sorted({l["account"] for l in view["lines"]} - set(view["balances"]))
    rows.append(("계정별 기말 잔액 = 기초 잔액 ± 전표", "통과" if not mism and not missing else "실패",
                 f"계정 {len(view['balances'])}개, 불일치 {mism} 잔액표에 없는 계정 {missing}"))

    # 3) 기초 시산표 균형, 기말 자산 = 부채 + 자본 + 당기순이익
    def sums(key):
        s = {n: 0 for n in ("자산", "부채", "자본", "수익", "비용")}
        for b in view["balances"].values():
            s[b["nature"]] += b[key]
        return s
    so, sc = sums("open"), sums("close")
    ok_open = so["자산"] == so["부채"] + so["자본"]
    ni = sc["수익"] - sc["비용"]
    ok_close = sc["자산"] == sc["부채"] + sc["자본"] + ni
    rows.append(("기초: 자산 = 부채 + 자본", "통과" if ok_open else "실패",
                 f"자산 {so['자산']:,} / 부채 {so['부채']:,} / 자본 {so['자본']:,}"))
    rows.append(("기말: 자산 = 부채 + 자본 + 당기순이익", "통과" if ok_close else "실패",
                 f"자산 {sc['자산']:,} / 부채 {sc['부채']:,} / 자본 {sc['자본']:,} / 당기순이익 {ni:,}"))

    # 4) 판단기준 검사: 오류 장부
    hits, exc = checks.run(view)
    matched = set()
    for pl, locs in zip(errors, err_locs):
        found = [h for h in hits if h["code"] == pl.code and overlap(h["locations"], locs)]
        for h in found:
            matched.add(id(h))
        rows.append((f"오류 {pl.code} {pl.name}: 판단 기준에 걸리는가", "통과" if found else "실패",
                     ("걸림 → " + " | ".join(f"[{h['verdict']}] {h['detail']}" for h in found)) if found
                     else "판단 기준에 걸리지 않음"))
    judged = []          # 판단필요 함정이 일부러 일으킨 '확인 필요' (정상인데 기준에는 걸리는 것)
    for t, locs in zip(traps, trap_locs):
        rel = P.TRAP_NAMES[t.code][0]
        caught = [h for h in hits if h["code"] == rel and overlap(h["locations"], locs)]
        notes = [x["reason"] for x in exc if x["code"] == rel and overlap(x["locations"], locs)]
        if t.judgement:
            ok = bool(caught) and all(h["verdict"] == "확인 필요" for h in caught)
            for h in caught:
                matched.add(id(h))
            judged.append((rel, locs))
            rows.append((f"함정 '{t.code}': '확인 필요'로만 걸리는가({rel}, 사람 판단 함정)", "통과" if ok else "실패",
                         ("걸림 → " + " | ".join(f"[{h['verdict']}] {h['detail']}" for h in caught)) if caught
                         else "기준에 걸리지 않음(이 함정은 '확인 필요'로 걸려야 의미가 있음)"))
            continue
        rows.append((f"함정 '{t.code}': 판단 기준에 걸리지 않는가({rel})", "실패" if caught else "통과",
                     ("걸림 → " + " | ".join(h["detail"] for h in caught)) if caught
                     else (" | ".join(notes) if notes else f"기준 미해당({rel} 조건에 걸리지 않음)")))
    extra = [h for h in hits if id(h) not in matched]
    rows.append(("심지 않은 곳에서 기준에 걸린 것 없음", "통과" if not extra else "실패",
                 " | ".join(f"{h['code']} {h['locations'][:3]} {h['detail']}" for h in extra) or "없음"))

    # 5) 정답(바르게 처리한) 장부는 어떤 기준에도 걸리지 않아야 함(판단필요 함정은 제외)
    cview = X.view_from_ledger(correct)
    if payroll:
        cview["payroll"] = payroll
    cview["kcheck"] = kcheck
    ch, _ = checks.run(cview)
    ch = [h for h in ch if not any(h["code"] == rel and overlap(h["locations"], locs) for rel, locs in judged)]
    rows.append(("바르게 처리한 장부(정답 장부)는 기준에 안 걸림", "통과" if not ch else "실패",
                 " | ".join(f"{h['code']} {h['detail']}" for h in ch) or "걸린 것 없음"))

    # 6) 의도한 부분만 틀렸는가: 정답 장부와 오류 장부의 차이 = 오류가 바꾼 전표
    a = {e.uid: e.sig() for e in correct.entries}
    b = {e.uid: e.sig() for e in L.entries}
    diff = {u for u in set(a) | set(b) if a.get(u) != b.get(u)}
    declared = set().union(*[pl.changed for pl in errors]) if errors else set()
    same_open = correct.opening == L.opening
    rows.append(("의도한 부분만 틀림(정답 장부와 차이 = 심은 오류)", "통과" if diff == declared and same_open else "실패",
                 f"바뀐 전표 {len(diff)}건, 오류가 바꾼다고 기록한 전표 {len(declared)}건, 기초 잔액 동일: {same_open}"))

    # 7) 장부 파일에 정답 힌트가 없는가
    texts, hidden = X.all_text(ledger_path)
    hint = sorted({w for t in texts for w in FORBIDDEN if w.lower() in t.lower()})
    rows.append(("장부 파일에 정답 힌트 없음", "통과" if not hint and not hidden else "실패",
                 f"금지어 발견: {hint or '없음'} / 숨긴 시트: {hidden or '없음'} / 시트: {[s for s in texts[:3]]}"))
    return rows, view


def shown_locs(locs, fmt):
    """계정 이름 위치를 장부에 보이는 이름(동의어 변형)으로 바꾼다. 전표번호·거래처는 그대로."""
    return [F.shown(x, fmt) for x in locs]


def run_one(raw, out, ymd, version, hide_answers=False):
    """장부 세트 1개를 만들고 검증해 저장한다. 성공하면 요약 dict, 실패하면 None.

    저장 구조:  <out>/장부/      ← 탐지 스킬에 줄 파일(장부, 회사정보 JSON)
                <out>/_정답지/   ← 정답지·채점표·설계서(모두 이름에 '정답')
    """
    import random
    t0 = time.time()
    p = normalize(raw)
    seed, seed_why = resolve_seed(p)
    p = resolve_profile(p, seed)
    fmt = F.make_format(p.get("형식변형") or [], random.Random(f"{seed}-format"))
    gen, L, correct, errors, traps = build(p, seed, fmt)

    err_locs = [resolve_locs(pl, L) for pl in errors]
    err_aux = [resolve_locs(pl, L, "aux") for pl in errors]
    trap_locs = [resolve_locs(t, L) for t in traps]
    trap_aux = [resolve_locs(t, L, "aux") for t in traps]
    ldir, adir = os.path.join(out, F.LEDGER_DIR), os.path.join(out, F.ANSWER_DIR)
    names = {"ledger": (ldir, F.file_name(F.TASK_LEDGER, ymd, version)),
             "answer": (adir, F.file_name(F.TASK_ANSWER, ymd, version)),
             "score": (adir, F.file_name(F.TASK_SCORE, ymd, version)),
             "plan": (adir, F.file_name(F.TASK_PLAN, ymd, version, "json"))}
    if fmt["drop_company"]:
        names["company"] = (ldir, F.file_name(F.TASK_COMPANY, ymd, version, "json"))
    if p["증빙"]:
        # 클로브 자료처럼 '급여대장_'으로 시작(탐지 스킬이 증빙 폴더에서 이 이름으로 찾음)
        names["payroll"] = (ldir, f"급여대장_{model_year()}_{F.CLIENT}_{ymd}_{version}.xlsx")
    clash = [os.path.join(d, n) for d, n in names.values() if os.path.exists(os.path.join(d, n))]
    if clash:
        print(f"[중단] 같은 이름 파일이 이미 있습니다(덮어쓰지 않음): {clash}\n→ --version을 올리거나 다른 폴더를 지정하세요.")
        sys.exit(2)

    tmp = tempfile.mkdtemp(prefix="sample_ledger_")
    lp = os.path.join(tmp, names["ledger"][1])
    X.write_ledger(L, lp, fmt)
    rows, view = verify(lp, L, correct, errors, traps,
                        [a + b for a, b in zip(err_locs, err_aux)], [a + b for a, b in zip(trap_locs, trap_aux)], fmt,
                        payroll=X.payroll_view(gen.payroll_rows) if p["증빙"] else None, kcheck=p["계정점검"])
    ok = all(r[1] == "통과" for r in rows)

    err_info = [{"code": pl.code, "name": pl.name, "variant": pl.variant,
                 "locs": shown_locs(locs, fmt), "aux": shown_locs(aux, fmt),
                 "expected": pl.expected or checks.VERDICT[pl.code], "how": pl.how, "correct": pl.correct}
                for pl, locs, aux in zip(errors, err_locs, err_aux)]
    trap_info = [{"code": t.code, "related": P.TRAP_NAMES[t.code][0], "name": P.TRAP_NAMES[t.code][1],
                  "locs": shown_locs(locs, fmt), "aux": shown_locs(aux, fmt), "why": t.why,
                  "judgement": t.judgement} for t, locs, aux in zip(traps, trap_locs, trap_aux)]
    resolved = dict(p)
    resolved.update({"시드": seed, "퇴직연금(결정)": gen.p["pension"],
                     "오류(결정)": [{"번호": e.code, "방식": e.variant, "월": e.month} for e in errors],
                     "함정(결정)": [{"종류": t.code, "월": t.month} for t in traps],
                     "형식(결정)": {k: v for k, v in fmt.items()}})
    cond_rows = [("시험지명", p.get("시험지명") or ""), ("시드", f"{seed} ({seed_why})"),
                 ("회사명", L.company["name"]), ("업종", p["업종"]), ("직원 수", p["직원수"]),
                 ("연매출(목표)", f"{p['연매출']:,}"), ("퇴직연금 유형", gen.p["pension"]), ("현실감", p["현실감"]),
                 ("형식 변형", ", ".join(fmt["kinds"]) or "없음(기본 양식)"),
                 ("결산 단계", p["결산단계"] + ("" if p["결산단계"] == "결산 후" else
                                            (" (회사 정보에 표시)" if p["결산단계표시"] else " (회사 정보에 표시 안 함)"))),
                 ("계정 이름 바꿈", ", ".join(f"{k}→{v}" for k, v in fmt["synonyms"].items()) or "없음"),
                 ("전표 수", len(L.entries)), ("분개 줄 수", len(view["lines"])),
                 ("설계서(결정 후)", json.dumps(resolved, ensure_ascii=False))]
    title = p.get("시험지명") or L.company["name"]
    X.write_answer(os.path.join(tmp, names["answer"][1]), err_info, trap_info, rows, cond_rows)
    X.write_score(os.path.join(tmp, names["score"][1]), err_info, trap_info, title)
    with open(os.path.join(tmp, names["plan"][1]), "w", encoding="utf-8") as f:
        json.dump(resolved, f, ensure_ascii=False, indent=2)
    if "company" in names:
        with open(os.path.join(tmp, names["company"][1]), "w", encoding="utf-8") as f:
            json.dump(X.company_info_json(L), f, ensure_ascii=False, indent=2)
    if "payroll" in names:
        X.write_payroll(gen.payroll_rows, os.path.join(tmp, names["payroll"][1]), L.company["name"])

    n_ok = sum(r[1] == "통과" for r in rows)
    secs = time.time() - t0
    if hide_answers:
        # 새 시험지(검증용): 오류·함정 내용과 개수를 화면에 띄우지 않는다
        print(f"회사: {L.company['name']} / {p['업종']} / 직원 {p['직원수']}명 / 분개 {len(view['lines']):,}줄 "
              f"/ 형식 변형: {', '.join(fmt['kinds']) or '없음'} / {secs:.1f}초")
        # 검사 항목 수는 오류·함정 개수를 드러내므로 통과 여부만 보여 준다
        print("검증: 모두 통과" if ok else f"검증: 실패 {len(rows) - n_ok}개")
    else:
        print(f"회사: {L.company['name']} / {p['업종']} / 직원 {p['직원수']}명 / 퇴직연금 {gen.p['pension']} / 시드 {seed}")
        print(f"전표 {len(L.entries):,}건, 분개 줄 {len(view['lines']):,}줄, {secs:.1f}초 / 형식 변형: "
              f"{', '.join(fmt['kinds']) or '없음'}\n")
        print("[검증 결과]")
        for item, res, detail in rows:
            print(f"  {'○' if res == '통과' else '×'} {item}: {res}\n      {detail}")
        print("\n[심은 오류]" + (" 없음(깨끗한 장부)" if not err_info else ""))
        for e in err_info:
            aux = f" (보조: {', '.join(e['aux'])})" if e["aux"] else ""
            print(f"  {e['code']} {e['name']}{'(' + e['variant'] + ')' if e['variant'] else ''} @ "
                  f"{', '.join(e['locs'])}{aux}\n      {e['how']}")
        print("[심은 함정]")
        for t in trap_info:
            tag = " [사람 판단 함정: '확인 필요'로 뜨는 게 맞고 검토에서 제외해야 함]" if t["judgement"] else ""
            print(f"  {t['code']}({t['related']}) @ {', '.join(t['locs'])}{tag}\n      {t['why']}")

    if not ok:
        print(f"[실패] 검증을 통과하지 못해 저장하지 않았습니다. 임시 파일: {tmp}")
        return None
    os.makedirs(ldir, exist_ok=True)
    os.makedirs(adir, exist_ok=True)
    for d, n in names.values():
        shutil.move(os.path.join(tmp, n), os.path.join(d, n))
    shutil.rmtree(tmp, ignore_errors=True)
    print(f"[저장 완료] {out}")
    if not hide_answers:
        for d, n in names.values():
            print(f"  - {os.path.basename(d)}/{n}")
    return {"out": out, "company": L.company["name"], "codes": [e.code for e in errors]}


def coverage_plans(raw, count, rng):
    """13개 기준이 여러 세트에 걸쳐 최소 한 번씩 나오도록 나눠 심는 설계서 목록.
    B-7은 도소매·제조업 상세 모드, B-9는 상세 모드가 필요해 그 세트의 업종·모드를 맞춘다."""
    codes = list(P.ERROR_ORDER)
    rng.shuffle(codes)
    plans, notes = [], []
    for i in range(count):
        mine = codes[i::count]
        extra_pool = [c for c in P.ERROR_ORDER if c not in mine]
        mine += rng.sample(extra_pool, min(len(extra_pool), rng.randint(0, 2)))   # 패턴이 뻔하지 않게 조금 더
        r = dict(raw)
        if "B-7" in mine:
            if r.get("업종") not in ("도소매업", "제조업"):
                if r.get("업종") not in (None, RANDOM):
                    notes.append(f"{i + 1}번: B-7 때문에 업종을 바꿈")
                r["업종"] = rng.choice(["도소매업", "제조업"])
            r["현실감"] = "상세"
        if "B-9" in mine:
            r["현실감"] = "상세"
        if r.get("업종") == "서비스업" or r.get("현실감") == "단순":
            mine = [c for c in mine if not P.allowed(c, r.get("업종"), r.get("현실감", "상세") == "상세")]
        r["오류"] = sorted(set(mine), key=P.ERROR_ORDER.index)
        r.setdefault("함정", {"개수": RANDOM})
        plans.append(r)
    placed = {c for r in plans for c in r["오류"]}
    missing = [c for c in P.ERROR_ORDER if c not in placed]
    return plans, missing, notes


def main():
    import random
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True, help="출력 폴더. --count가 2 이상이면 뒤에 _01, _02 ...가 붙는다")
    ap.add_argument("--date", default=date.today().strftime("%Y%m%d"))
    ap.add_argument("--version", default="v1.0")
    ap.add_argument("--count", type=int, default=1, help="한 번에 만들 장부 세트 수")
    ap.add_argument("--hide-answers", action="store_true", help="오류·함정 내용을 화면에 띄우지 않음(새 시험지용)")
    ap.add_argument("--coverage", action="store_true",
                    help="여러 세트에 13개 기준이 각각 최소 한 번 나오도록 나눠 심는다(정답은 숨김)")
    args = ap.parse_args()

    with open(args.plan, encoding="utf-8") as f:
        raw = json.load(f)
    if args.count <= 1 and not args.coverage:
        if run_one(raw, args.out, args.date, args.version, args.hide_answers) is None:
            sys.exit(1)
        return
    plans = []
    for i in range(1, args.count + 1):
        r = dict(raw)
        r["배치번호"] = i
        if r.get("시험지명"):
            r["시험지명"] = f"{r['시험지명']}_{i:02d}"
        if r.get("시드") not in (None, ""):
            r["시드"] = int(r["시드"]) + i
        plans.append(r)
    hide = args.hide_answers
    if args.coverage:
        hide = True
        plans, missing, notes = coverage_plans(raw, args.count, random.Random(secrets.randbits(32)))
        for i, r in enumerate(plans, 1):
            r["배치번호"] = i
            if raw.get("시험지명"):
                r["시험지명"] = f"{raw['시험지명']}_{i:02d}"
        for n in notes:
            print("[알림]", n)
        if missing:
            print(f"[알림] 업종·모드 지정 때문에 넣지 못한 기준: {missing}")
    failed, placed = 0, set()
    for i, r in enumerate(plans, 1):
        print(f"\n=== {i}/{len(plans)}")
        res = run_one(r, f"{args.out}_{i:02d}", args.date, args.version, hide)
        if res is None:
            failed += 1
        else:
            placed.update(res["codes"])
    print(f"\n[완료] {len(plans)}세트 중 {len(plans) - failed}세트 저장, 실패 {failed}세트")
    if args.coverage:
        lack = [c for c in P.ERROR_ORDER if c not in placed]
        print("[기준 배치] 13개 기준 모두 최소 1회 배치됨" if not lack else f"[기준 배치] 빠진 기준: {lack}")
    if failed:
        sys.exit(1)


if __name__ == "__main__":
    main()
