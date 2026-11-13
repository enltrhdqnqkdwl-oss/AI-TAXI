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
            "오류": {"개수": "랜덤"}, "함정": {"개수": "랜덤"}, "고정시험지": False, "시드": None, "시험지명": ""}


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


def build(p, seed):
    errors, traps, pension = P.select(p, seed)
    profile = {"industry": p["업종"], "employees": p["직원수"], "revenue": p["연매출"],
               "pension": pension, "detail": p["현실감"] == "상세"}
    import random
    gen = Generator(profile, random.Random(f"{seed}-gen"))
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
    L.number()
    correct.number()
    return gen, L, correct, errors, traps


def resolve_locs(pl, L, attr="locs"):
    out = []
    for kind, v in getattr(pl, attr):
        out.append(L.get(v).jv if kind == "jv" else v)
    return out


def overlap(a, b):
    return bool(set(a) & set(b))


def verify(ledger_path, L, correct, errors, traps, err_locs, trap_locs):
    """검증 결과 [(항목, 통과/실패, 내용)]"""
    rows = []
    view = X.read_ledger(ledger_path)          # 파일에서 다시 읽어 검사한다(탐지 스킬이 보는 그대로)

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
    for t, locs in zip(traps, trap_locs):
        rel = P.TRAP_NAMES[t.code][0]
        caught = [h for h in hits if h["code"] == rel and overlap(h["locations"], locs)]
        notes = [x["reason"] for x in exc if x["code"] == rel and overlap(x["locations"], locs)]
        rows.append((f"함정 '{t.code}': 판단 기준에 걸리지 않는가({rel})", "실패" if caught else "통과",
                     ("걸림 → " + " | ".join(h["detail"] for h in caught)) if caught
                     else (" | ".join(notes) if notes else f"기준 미해당({rel} 조건에 걸리지 않음)")))
    extra = [h for h in hits if id(h) not in matched]
    rows.append(("심지 않은 곳에서 기준에 걸린 것 없음", "통과" if not extra else "실패",
                 " | ".join(f"{h['code']} {h['locations'][:3]} {h['detail']}" for h in extra) or "없음"))

    # 5) 정답(바르게 처리한) 장부는 어떤 기준에도 걸리지 않아야 함
    ch, _ = checks.run(X.view_from_ledger(correct))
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


def run_one(raw, out, ymd, version, hide_answers=False):
    """장부 세트 1개를 만들고 검증해 저장한다. 성공하면 요약 dict, 실패하면 None."""
    p = normalize(raw)
    seed, seed_why = resolve_seed(p)
    p = resolve_profile(p, seed)
    gen, L, correct, errors, traps = build(p, seed)

    err_locs = [resolve_locs(pl, L) for pl in errors]
    err_aux = [resolve_locs(pl, L, "aux") for pl in errors]
    trap_locs = [resolve_locs(t, L) for t in traps]
    trap_aux = [resolve_locs(t, L, "aux") for t in traps]
    names = {k: F.file_name(t, ymd, version) for k, t in
             (("ledger", F.TASK_LEDGER), ("answer", F.TASK_ANSWER), ("score", F.TASK_SCORE))}
    names["plan"] = F.file_name(F.TASK_PLAN, ymd, version, "json")
    os.makedirs(out, exist_ok=True)
    clash = [n for n in names.values() if os.path.exists(os.path.join(out, n))]
    if clash:
        print(f"[중단] 같은 이름 파일이 이미 있습니다(덮어쓰지 않음): {clash}\n→ --version을 올리거나 다른 폴더를 지정하세요.")
        sys.exit(2)

    tmp = tempfile.mkdtemp(prefix="sample_ledger_")
    lp = os.path.join(tmp, names["ledger"])
    X.write_ledger(L, lp)
    rows, view = verify(lp, L, correct, errors, traps,
                        [a + b for a, b in zip(err_locs, err_aux)], [a + b for a, b in zip(trap_locs, trap_aux)])
    ok = all(r[1] == "통과" for r in rows)

    err_info = [{"code": pl.code, "name": pl.name, "variant": pl.variant, "locs": locs, "aux": aux,
                 "expected": pl.expected or checks.VERDICT[pl.code], "how": pl.how, "correct": pl.correct}
                for pl, locs, aux in zip(errors, err_locs, err_aux)]
    trap_info = [{"code": t.code, "related": P.TRAP_NAMES[t.code][0], "name": P.TRAP_NAMES[t.code][1],
                  "locs": locs, "aux": aux, "why": t.why} for t, locs, aux in zip(traps, trap_locs, trap_aux)]
    resolved = dict(p)
    resolved.update({"시드": seed, "퇴직연금(결정)": gen.p["pension"],
                     "오류(결정)": [{"번호": e.code, "방식": e.variant, "월": e.month} for e in errors],
                     "함정(결정)": [{"종류": t.code, "월": t.month} for t in traps]})
    cond_rows = [("시험지명", p.get("시험지명") or ""), ("시드", f"{seed} ({seed_why})"),
                 ("회사명", L.company["name"]), ("업종", p["업종"]), ("직원 수", p["직원수"]),
                 ("연매출(목표)", f"{p['연매출']:,}"), ("퇴직연금 유형", gen.p["pension"]), ("현실감", p["현실감"]),
                 ("전표 수", len(L.entries)), ("분개 줄 수", len(view["lines"])),
                 ("설계서(결정 후)", json.dumps(resolved, ensure_ascii=False))]
    title = p.get("시험지명") or L.company["name"]
    X.write_answer(os.path.join(tmp, names["answer"]), err_info, trap_info, rows, cond_rows)
    X.write_score(os.path.join(tmp, names["score"]), err_info, trap_info, title)
    with open(os.path.join(tmp, names["plan"]), "w", encoding="utf-8") as f:
        json.dump(resolved, f, ensure_ascii=False, indent=2)

    n_ok = sum(r[1] == "통과" for r in rows)
    if hide_answers:
        # 새 시험지(검증용): 오류·함정 내용과 개수를 화면에 띄우지 않는다
        print(f"회사: {L.company['name']} / {p['업종']} / 직원 {p['직원수']}명 / 전표 {len(L.entries)}건")
        # 검사 항목 수는 오류·함정 개수를 드러내므로 통과 여부만 보여 준다
        print("검증: 모두 통과" if ok else f"검증: 실패 {len(rows) - n_ok}개")
        for item, res, detail in rows:
            if res != "통과":
                print(f"  × {item}")
    else:
        print(f"회사: {L.company['name']} / {p['업종']} / 직원 {p['직원수']}명 / 퇴직연금 {gen.p['pension']} / 시드 {seed}")
        print(f"전표 {len(L.entries)}건, 분개 줄 {len(view['lines'])}줄\n")
        print("[검증 결과]")
        for item, res, detail in rows:
            print(f"  {'○' if res == '통과' else '×'} {item}: {res}\n      {detail}")
        print("\n[심은 오류]")
        for e in err_info:
            aux = f" (보조: {', '.join(e['aux'])})" if e["aux"] else ""
            print(f"  {e['code']} {e['name']}{'(' + e['variant'] + ')' if e['variant'] else ''} @ "
                  f"{', '.join(e['locs'])}{aux}\n      {e['how']}")
        print("[심은 함정]")
        for t in trap_info:
            print(f"  {t['code']}({t['related']}) @ {', '.join(t['locs'])}\n      {t['why']}")

    if not ok:
        print(f"[실패] 검증을 통과하지 못해 저장하지 않았습니다. 임시 파일: {tmp}")
        return None
    for n in names.values():
        shutil.move(os.path.join(tmp, n), os.path.join(out, n))
    shutil.rmtree(tmp, ignore_errors=True)
    print(f"[저장 완료] {out}")
    if not hide_answers:
        for n in names.values():
            print(f"  - {n}")
    return {"out": out, "company": L.company["name"]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True, help="출력 폴더. --count가 2 이상이면 뒤에 _01, _02 ...가 붙는다")
    ap.add_argument("--date", default=date.today().strftime("%Y%m%d"))
    ap.add_argument("--version", default="v1.0")
    ap.add_argument("--count", type=int, default=1, help="한 번에 만들 장부 세트 수")
    ap.add_argument("--hide-answers", action="store_true", help="오류·함정 내용을 화면에 띄우지 않음(새 시험지용)")
    args = ap.parse_args()

    with open(args.plan, encoding="utf-8") as f:
        raw = json.load(f)
    if args.count <= 1:
        if run_one(raw, args.out, args.date, args.version, args.hide_answers) is None:
            sys.exit(1)
        return
    failed = 0
    for i in range(1, args.count + 1):
        r = dict(raw)
        r["배치번호"] = i
        if r.get("시험지명"):
            r["시험지명"] = f"{r['시험지명']}_{i:02d}"
        if r.get("시드") not in (None, ""):
            r["시드"] = int(r["시드"]) + i
        print(f"\n=== {i}/{args.count}")
        if run_one(r, f"{args.out}_{i:02d}", args.date, args.version, args.hide_answers) is None:
            failed += 1
    print(f"\n[완료] {args.count}세트 중 {args.count - failed}세트 저장, 실패 {failed}세트")
    if failed:
        sys.exit(1)


if __name__ == "__main__":
    main()
