"""심사용 사실 수집기 (심사 1단계).

새 숨김 시험지를 만들고, 스킬 스크립트를 돌려 기계로 잴 수 있는 것을 모두 재서 facts.json에 남긴다.
심사위원 에이전트 4명은 이 facts.json과 스킬 폴더를 보고 rubric.json대로 점수를 매긴다.

사용 (윈도우·맥 같음, clobe-closing-check 폴더에서):
  python eval/run_eval.py                    새 심사 시작(시험지 생성 → 점검 → 채점 → 사실 수집)
  python eval/run_eval.py --seed 12345       같은 시험지로 다시(재현)
  python eval/run_eval.py --e2e <심사폴더>    심사 진행자가 샘플 장부 검토·보고서를 만든 뒤 그 결과를 채점해 facts.json에 더함

원칙
- 정답지는 <심사폴더>/exam/*/_정답지/ 에만 있고, 이 스크립트만 읽는다(점수 계산용).
- 스킬 파일·원본 장부는 읽기만 한다. 결과는 모두 eval/_runs/<심사ID>/ 아래에 새로 쓴다.
"""
import argparse
import hashlib
import json
import os
import random
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

EVAL = Path(__file__).resolve().parent
PROJECT = EVAL.parent
CFG = json.loads((EVAL / "config.json").read_text(encoding="utf-8"))
RUBRIC = json.loads((EVAL / "rubric.json").read_text(encoding="utf-8"))
SKILL = PROJECT / CFG["skill_dir"]
EXAM = EVAL / "exam" / "scripts"
RUNS = EVAL / "_runs"
PY = sys.executable
ERROR_CODES = ["B-1", "B-2", "B-3", "B-4", "B-5", "B-6", "B-7", "B-8", "B-9", "B-10", "A-1", "A-2", "A-3", "E-1", "E-2", "K-1", "K-2"]
ENV = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")


def say(*a):
    print(*a, flush=True)


def run(cmd, cwd=None, timeout=300):
    t0 = time.time()
    try:
        p = subprocess.run([str(c) for c in cmd], cwd=cwd, capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=timeout, env=ENV)
        return {"code": p.returncode, "out": p.stdout, "err": p.stderr, "sec": round(time.time() - t0, 2)}
    except subprocess.TimeoutExpired:
        return {"code": -9, "out": "", "err": f"시간 초과({timeout}초)", "sec": timeout}


def git(*args):
    r = run(["git", "-C", PROJECT, *args], timeout=60)
    return r["out"].strip() if r["code"] == 0 else None


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def last_line(text):
    lines = [x for x in (text or "").strip().splitlines() if x.strip()]
    return lines[-1][:300] if lines else ""


# ── 0. 준비 ──────────────────────────────────────────────────
def preflight():
    try:
        import openpyxl  # noqa: F401
        import pandas  # noqa: F401
    except ImportError:
        sys.exit("[중단] pandas·openpyxl이 없습니다. 먼저 설치하세요:\n"
                 f'  python -m pip install -r "{SKILL / "requirements.txt"}"')
    if not (SKILL / "SKILL.md").exists():
        sys.exit(f"[중단] 스킬 폴더를 찾지 못했습니다: {SKILL}")


def git_info(member_arg):
    branch = git("rev-parse", "--abbrev-ref", "HEAD") or "알 수 없음"
    commit = git("rev-parse", "--short", "HEAD") or "알 수 없음"
    skill_rel = CFG["skill_dir"]
    dirty_skill = bool(git("status", "--porcelain", "--", skill_rel))
    member = member_arg
    if not member:
        member = next((m["id"] for m in CFG["members"] if m["branch"] == branch), None)
        if branch == CFG["main_branch"]:
            member = "main"
    # 심사 파일이 main과 같은가(개발 브랜치에서 심사 기준을 바꾸면 무효)
    ref = None
    for cand in ("origin/" + CFG["main_branch"], CFG["main_branch"]):
        if git("rev-parse", "--verify", "--quiet", cand):
            ref = cand
            break
    judge_paths = [p for p in CFG["judge_files"]]
    if branch == CFG["main_branch"]:
        changed = (git("status", "--porcelain", "--", *judge_paths) or "").splitlines()
        changed = [c for c in changed if "eval/_runs" not in c]
        integrity = {"ok": not changed, "compared_with": "main 커밋(커밋 안 된 심사 파일 변경 확인)", "changed": changed}
    elif ref:
        changed = (git("diff", "--name-only", ref, "--", *judge_paths) or "").splitlines()
        changed = [c for c in changed if "eval/_runs" not in c]
        integrity = {"ok": not changed, "compared_with": ref, "changed": changed}
    else:
        integrity = {"ok": False, "compared_with": None, "changed": ["main 브랜치를 찾지 못함"]}
    return {"branch": branch, "commit": commit, "skill_dirty": dirty_skill, "member": member or "unknown",
            "integrity": integrity}


# ── 1. 시험지 만들기 ────────────────────────────────────────
def build_plans(seed):
    rng = random.Random(f"{seed}-recipe")
    ex = CFG["exam"]
    plans = []
    # E(증빙)는 급여대장이 있는 ev_* 시험지에만, K(계정 체크리스트)는 acc_* 시험지에만 심는다
    codes = [c for c in ERROR_CODES if not c.startswith(("E", "K"))]
    rng.shuffle(codes)
    n = ex["coverage_sets"]
    groups = [codes[i::n] for i in range(n)]
    for i, g in enumerate(groups, 1):
        ind = rng.choice(["도소매업", "제조업"]) if "B-7" in g else rng.choice(["도소매업", "제조업", "서비스업"])
        plans.append(("coverage", f"cov_{i:02d}", {"업종": ind, "현실감": "상세", "퇴직연금": "자동",
                                                    "오류": sorted(g, key=ERROR_CODES.index), "함정": {"개수": "랜덤"}}))
    for i, kinds in enumerate(ex["format_sets"], 1):
        plans.append(("format", f"fmt_{i:02d}", {"업종": rng.choice(["도소매업", "제조업"]), "현실감": "상세",
                                                  "오류": {"개수": ex["format_errors"]}, "함정": {"개수": "랜덤"},
                                                  "형식변형": kinds}))
    for i, ind in enumerate(ex["clean_industries"], 1):
        plans.append(("clean", f"clean_{i:02d}", {"업종": ind, "현실감": "상세", "오류": {"개수": 0},
                                                   "함정": {"개수": "랜덤"}}))
    pool = ["B-1", "B-2", "B-3", "B-4", "B-6", "B-8", "B-10", "A-1", "A-2", "A-3"]
    extra = sorted(rng.sample(pool, ex["dc_extra_errors"]), key=ERROR_CODES.index)
    plans.append(("dc", "dc_01", {"업종": "도소매업", "현실감": "상세", "퇴직연금": "DC형",
                                  "오류": [{"번호": "B-5", "방식": "DC부담금"}] + extra, "함정": {"개수": "랜덤"}}))
    b = ex["big"]
    plans.append(("big", "big_01", {"업종": rng.choice(["도소매업", "제조업"]), "직원수": b["직원수"],
                                    "연매출": b["연매출"], "현실감": "상세",
                                    "오류": {"개수": b["오류"]}, "함정": {"개수": "랜덤"}}))
    # 심사 v2.0: 기업(클로브)이 준 실제 장부 모양 — 결산 전 장부·위하고 형식·B-5 기중 지급.
    # 위 시험지의 난수 순서를 바꾸지 않도록 맨 뒤에 붙인다.
    st = ex["stage"]
    pool = st["real_error_pool"]
    # 결산 전 시험지는 모두 클로브가 준 위하고 형식으로 만든다(pre_01·weh_01 단계 표시, pre_02 표시 없음)
    plans.append(("pre", "pre_01", {"업종": rng.choice(["도소매업", "제조업"]), "현실감": "상세", "결산단계": "결산 전",
                                    "형식변형": ["위하고"],
                                    "오류": sorted(rng.sample(pool, st["pre_errors"]), key=ERROR_CODES.index),
                                    "함정": {"개수": "랜덤"}}))
    plans.append(("pre_nostage", "pre_02", {"업종": rng.choice(["도소매업", "제조업", "서비스업"]), "현실감": "상세",
                                            "결산단계": "결산 전", "결산단계표시": False, "형식변형": ["위하고"],
                                            "오류": sorted(rng.sample(pool, 1), key=ERROR_CODES.index),
                                            "함정": {"개수": "랜덤"}}))
    plans.append(("wehago", "weh_01", {"업종": rng.choice(["도소매업", "제조업"]), "현실감": "상세",
                                       "퇴직연금": rng.choice(["DB형", "없음"]), "결산단계": "결산 전", "형식변형": ["위하고"],
                                       "오류": sorted(rng.sample(pool, st["pre_errors"]), key=ERROR_CODES.index),
                                       "함정": {"개수": "랜덤"}}))
    b5pool = ["B-1", "B-2", "B-3", "B-4", "B-6", "B-8", "A-1", "A-2", "A-3"]
    plans.append(("b5", "b5_01", {"업종": rng.choice(["도소매업", "제조업", "서비스업"]), "현실감": "상세",
                                  "퇴직연금": rng.choice(["DB형", "없음"]),
                                  "오류": [{"번호": "B-5", "방식": "지급만"}] + sorted(rng.sample(b5pool, 1), key=ERROR_CODES.index),
                                  "함정": {"개수": "랜덤"}}))
    plans.append(("b5", "b5_02", {"업종": rng.choice(["도소매업", "제조업", "서비스업"]), "현실감": "상세",
                                  "퇴직연금": rng.choice(["DB형", "없음"]),
                                  "오류": sorted(rng.sample(b5pool, 1), key=ERROR_CODES.index),
                                  "함정": [{"종류": "퇴직금지급후설정"}]}))
    # 심사 v2.1: 증빙(급여대장) 대조. ev_01 제조업·위하고 형식(계정코드)에 E-1·E-2와 다른 오류 1개,
    # ev_02 비제조업 기본 형식에 E 오류 없이(인건비 잘못 경보 시험). 증빙 시험지에는 B-2를 심지 않는다
    ev_pool = [c for c in b5pool if c != "B-2"]
    plans.append(("evidence", "ev_01", {"업종": "제조업", "현실감": "상세", "퇴직연금": rng.choice(["DB형", "없음"]),
                                        "형식변형": ["위하고"], "증빙": True,
                                        "오류": ["E-1", "E-2"] + sorted(rng.sample(ev_pool, 1), key=ERROR_CODES.index),
                                        "함정": {"개수": "랜덤"}}))
    plans.append(("evidence", "ev_02", {"업종": rng.choice(["도소매업", "서비스업"]), "현실감": "상세", "증빙": True,
                                        "오류": sorted(rng.sample(ev_pool, 1), key=ERROR_CODES.index),
                                        "함정": {"개수": "랜덤"}}))
    # 심사 v2.2: 계정 체크리스트(기업업무추진비). acc_01 위하고 형식(매입매출장 있음)에 K-1 매입세액 공제·K-2 적격증빙 없음과
    # 다른 오류 1개, 함정 '경조금20만이하'(20만원 이하 경조금은 정상). acc_02 기본 형식에 K-1과 다른 오류 1개.
    # 계정점검 시험지에는 A-2를 심지 않는다(A-2의 바른 장부에 계좌이체 기업업무추진비가 있어 K-2와 겹침)
    acc_pool = [c for c in b5pool if c != "A-2"]
    plans.append(("account", "acc_01", {"업종": rng.choice(["도소매업", "제조업", "서비스업"]), "현실감": "상세",
                                        "퇴직연금": rng.choice(["DB형", "없음"]), "형식변형": ["위하고"], "계정점검": True,
                                        "오류": ["K-1", "K-2"] + sorted(rng.sample(acc_pool, 1), key=ERROR_CODES.index),
                                        "함정": [{"종류": "경조금20만이하"}]}))
    plans.append(("account", "acc_02", {"업종": rng.choice(["도소매업", "제조업", "서비스업"]), "현실감": "상세",
                                        "계정점검": True,
                                        "오류": ["K-1"] + sorted(rng.sample(acc_pool, 1), key=ERROR_CODES.index),
                                        "함정": {"개수": "랜덤"}}))
    for k, (_, name, p) in enumerate(plans):
        p["시험지명"] = name
        p["시드"] = seed + k + 1
    return plans


def make_exams(run_dir, seed):
    exam_dir = run_dir / "exam"
    exam_dir.mkdir(parents=True)
    sets = []
    for group, name, plan in build_plans(seed):
        pf = run_dir / "plans" / f"{name}.json"
        pf.parent.mkdir(exist_ok=True)
        pf.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
        out = exam_dir / name
        say(f"  · 시험지 {name} ({group}) 만드는 중…")
        r = run([PY, EXAM / "make_ledger.py", "--plan", pf, "--out", out, "--date",
                 datetime.now().strftime("%Y%m%d"), "--version", "v1.0", "--hide-answers"],
                timeout=CFG["exam"]["timeouts_sec"]["generate"])
        # 증빙(급여대장_*.xlsx)이 같은 폴더에 있으므로 장부 파일만 고른다
        ledger = next(iter(sorted(p for p in (out / "장부").glob("*.xlsx") if not p.name.startswith("급여대장"))),
                      None) if (out / "장부").exists() else None
        answer = next(iter(sorted((out / "_정답지").glob("*정답지_*.xlsx"))), None) if (out / "_정답지").exists() else None
        company = next(iter(sorted((out / "장부").glob("*회사정보*.json"))), None) if ledger else None
        sets.append({"name": name, "group": group, "kinds": list(plan.get("형식변형") or []), "ok": r["code"] == 0 and ledger is not None and answer is not None,
                     "ledger": str(ledger) if ledger else None, "answer": str(answer) if answer else None,
                     "company_info": str(company) if company else None, "gen_sec": r["sec"],
                     "gen_error": None if r["code"] == 0 else last_line(r["out"] + r["err"])})
    return sets


# ── 2. 스킬 실행 ─────────────────────────────────────────────
def skill_script(name, skill_dir=SKILL):
    return skill_dir / "scripts" / name


def run_skill_on(s, out_json, skill_dir=SKILL):
    args = [PY, skill_script("check_ledger.py", skill_dir), s["ledger"], out_json]
    fmt = None
    weh = Path(skill_dir) / "formats" / "wehago.json"
    is_weh = "위하고" in s.get("kinds", [])
    if is_weh and weh.exists():
        # 심사 v2.0: 위하고 형식은 스킬이 형식 파일(formats/wehago.json)을 갖고 있으면 그것으로, 없으면 형식 확인 초안으로
        args += ["--format", weh]
    elif s["group"] == "format" or is_weh:
        fmt = Path(out_json).with_name("형식초안.json")
        ri = run([PY, skill_script("inspect_ledger.py", skill_dir), s["ledger"], fmt],
                 timeout=CFG["exam"]["timeouts_sec"]["check"])
        s.setdefault("inspect", {"code": ri["code"], "sec": ri["sec"], "message": last_line(ri["out"] + ri["err"]),
                                 "draft_exists": fmt.exists()})
        if fmt.exists():
            args += ["--format", fmt]
    if s.get("company_info"):
        args += ["--company-info", s["company_info"]]
    # 심사 v2.1: 증빙 폴더(급여대장)가 있는 시험지는, 스킬이 --evidence-dir를 지원하면 장부 폴더를 넘긴다
    # (지원하지 않는 스킬은 그대로 실행 — E 오류를 못 찾는 것으로 채점된다)
    ev_dir = Path(s["ledger"]).parent
    if any(ev_dir.glob("급여대장*.xlsx")):
        supports = "--evidence-dir" in skill_script("check_ledger.py", skill_dir).read_text(encoding="utf-8", errors="replace")
        s["evidence_passed"] = supports
        if supports:
            args += ["--evidence-dir", ev_dir]
    return run(args, timeout=CFG["exam"]["timeouts_sec"]["check"])


def run_skill(run_dir, sets):
    res_dir = run_dir / "results"
    for s in sets:
        if not s["ok"]:
            continue
        d = res_dir / s["name"]
        d.mkdir(parents=True)
        before = sha(s["ledger"])
        out = d / "점검후보.json"
        r = run_skill_on(s, out)
        s["check"] = {"code": r["code"], "sec": r["sec"], "traceback": "Traceback" in r["err"],
                      "message": last_line(r["out"] + r["err"]), "result": str(out) if out.exists() else None}
        s["input_unchanged"] = sha(s["ledger"]) == before
        (d / "log.txt").write_text(r["out"] + "\n" + r["err"], encoding="utf-8")
        say(f"  · 점검 {s['name']}: 종료 코드 {r['code']}, {r['sec']}초")


# ── 3. 채점 ──────────────────────────────────────────────────
sys.path.insert(0, str(EXAM))
import grade as G  # noqa: E402


def read_answer_detail(path):
    """정답지에서 오류별 주 위치·보조 위치·기대 판정을 읽는다."""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["심은 오류"]
    rows = ws.iter_rows(values_only=True)
    head = list(next(rows))
    pri, aux = G._cols(head, "위치"), G._cols(head, "보조위치")
    i_code = head.index("번호")
    i_exp = head.index("기대 판정") if "기대 판정" in head else None
    out = []
    for r in rows:
        if not r or not G.CODE.match(str(r[i_code] or "").strip()):
            continue
        out.append({"code": str(r[i_code]).strip(),
                    "pri": [str(r[i]).strip() for i in pri if r[i] not in (None, "")],
                    "aux": [str(r[i]).strip() for i in aux if r[i] not in (None, "")],
                    "expected": str(r[i_exp]).strip() if i_exp is not None and r[i_exp] else ""})
    wb.close()
    return out


def alarms_of(result_path):
    alarms, _, _ = G.read_result(result_path)
    return alarms


def loc_and_verdict(answer_path, result_path):
    """찾은 오류마다: 주 위치로 맞았는가, 판정이 기대 판정과 같은가."""
    errs = read_answer_detail(answer_path)
    alarms = alarms_of(result_path)
    found = prim = agree = 0
    detail = []
    for e in errs:
        hit_p = next((a for a in alarms if str(a.get("기준", "")).strip() == e["code"]
                      and G.any_hit(e["pri"], a.get("위치", ""))), None)
        hit_any = hit_p or next((a for a in alarms if str(a.get("기준", "")).strip() == e["code"]
                                 and G.any_hit(e["pri"] + e["aux"], a.get("위치", ""))), None)
        if not hit_any:
            continue
        found += 1
        prim += hit_p is not None
        allowed = [x.strip() for x in e["expected"].split("또는")] if e["expected"] else []
        ok = (not allowed) or str(hit_any.get("판정", "")).strip() in allowed
        agree += ok
        if hit_p is None or not ok:
            detail.append({"code": e["code"], "주 위치 맞음": hit_p is not None, "판정": hit_any.get("판정", ""),
                           "기대 판정": e["expected"], "위치": hit_any.get("위치", "")})
    return found, prim, agree, detail


def ratio(a, b):
    return None if not b else round(a / b, 4)


def grade_all(sets):
    graded = []
    for s in sets:
        res = (s.get("check") or {}).get("result")
        if not s["ok"]:
            continue
        if res:
            g = G.grade_one(s["answer"], res)
        else:   # 실행 실패: 빈 결과로 채점(모두 놓친 것으로 셈)
            empty = Path(tempfile.mkdtemp()) / "empty.json"
            empty.write_text(json.dumps({"후보": []}), encoding="utf-8")
            g = G.grade_one(s["answer"], empty)
            res = str(empty)
        f, p, a, det = loc_and_verdict(s["answer"], res)
        g.update({"_set": s["name"], "_group": s["group"], "_found_lv": f, "_primary": p, "_agree": a,
                  "_lv_detail": det})
        graded.append(g)
    return graded


def summarize(graded):
    def per(prefix):
        planted = found = 0
        for g in graded:
            for c, d in g["기준별"].items():
                if c.startswith(prefix):
                    planted += d["심음"]
                    found += d["찾음"]
        return found, planted

    bf, bp = per("B")
    af, ap = per("A")
    alarms = sum(g["경보 수"] for g in graded)
    ok = sum(g["경보 중 정답"] for g in graded)
    human_fooled = sum(1 for g in graded for t in g["함정 결과"] if t["사람 판단 함정"] and t["결과"] == "속음")
    traps = [t for g in graded for t in g["함정 결과"] if not t["사람 판단 함정"]]
    fmt = [g for g in graded if g["_group"] == "format"]
    fmt_p = sum(g["심은 오류 수"] for g in fmt)
    fmt_f = sum(g["찾은 것"] for g in fmt)
    lv_f = sum(g["_found_lv"] for g in graded)
    by_code = G.total(graded)["기준별"] if graded else {}
    return {
        "b_rate": ratio(bf, bp), "b_found": bf, "b_planted": bp,
        "a_rate": ratio(af, ap), "a_found": af, "a_planted": ap,
        "precision": ratio(ok, alarms - human_fooled), "alarms": alarms, "correct_alarms": ok,
        "human_trap_alarms": human_fooled,
        "trap_avoid_rate": ratio(sum(t["결과"] == "통과" for t in traps), len(traps)), "traps": len(traps),
        "clean_false_alarms": sum(g["잘못 경보"] for g in graded if g["깨끗한 장부"]),
        "format_rate": ratio(fmt_f, fmt_p), "format_found": fmt_f, "format_planted": fmt_p,
        "primary_loc_rate": ratio(sum(g["_primary"] for g in graded), lv_f),
        "verdict_agree_rate": ratio(sum(g["_agree"] for g in graded), lv_f),
        "by_code": by_code,
        "missed": [dict(m, 세트=g["_set"]) for g in graded for m in g["놓친 오류"]],
        "false_alarms": [dict(m, 세트=g["_set"]) for g in graded for m in g["잘못 경보 목록"]],
        "loc_verdict_issues": [dict(m, 세트=g["_set"]) for g in graded for m in g["_lv_detail"]],
        "per_set": [{"세트": g["_set"], "구분": g["_group"], "심은 오류": g["심은 오류 수"], "찾음": g["찾은 것"],
                     "경보": g["경보 수"], "잘못 경보": g["잘못 경보"], "함정": g["함정 수"],
                     "함정에 속음": g["함정에 속은 수"]} for g in graded],
    }


PRE_VERDICT = "결산정리 필요"
PRE_NOTICE = re.compile(r"결산\s*(정리)?\s*전")
POST_GROUPS = ("coverage", "format", "clean", "dc", "big", "b5", "evidence", "account")


def notice_texts(result_path):
    """점검 결과에서 지적 후보('후보') 밖의 글(데이터 참고사항 등)을 모두 모은다. 결산 단계 값 자체는 뺀다."""
    res = json.loads(Path(result_path).read_text(encoding="utf-8"))
    out = []

    def walk(v):
        if isinstance(v, str):
            out.append(v)
        elif isinstance(v, list):
            for x in v:
                walk(x)
        elif isinstance(v, dict):
            for x in v.values():
                walk(x)
    if isinstance(res, dict):
        for k, v in res.items():
            if k != "후보" and "결산 단계" not in k and "결산단계" not in k:
                walk(v)
    return out


def evidence_facts(sets, graded):
    """심사 v2.1 A12: 증빙(급여대장) 대조. E 오류 탐지율, 증빙 시험지 실행, E 기준의 잘못 경보(모든 시험지)."""
    planted = found = 0
    for g in graded:
        for c, d in g["기준별"].items():
            if c.startswith("E"):
                planted += d["심음"]
                found += d["찾음"]
    ev = [s for s in sets if s["group"] == "evidence"]
    false_e = [dict(m, 세트=g["_set"]) for g in graded for m in g["잘못 경보 목록"] if str(m.get("기준", "")).startswith("E")]
    return {"sets": [s["name"] for s in ev], "e_planted": planted, "e_found": found, "e_rate": ratio(found, planted),
            "ran_ok": bool(ev) and all(s["ok"] and (s.get("check") or {}).get("code") == 0 for s in ev),
            "evidence_passed": bool(ev) and all(s.get("evidence_passed") for s in ev),
            "false_e_alarms": false_e}


def account_facts(sets, graded):
    """심사 v2.2 A13: 계정 체크리스트(기업업무추진비). K 오류 탐지율, 계정점검 시험지 실행, K 기준의 잘못 경보(모든 시험지)."""
    planted = found = 0
    for g in graded:
        for c, d in g["기준별"].items():
            if c.startswith("K"):
                planted += d["심음"]
                found += d["찾음"]
    acc = [s for s in sets if s["group"] == "account"]
    false_k = [dict(m, 세트=g["_set"]) for g in graded for m in g["잘못 경보 목록"] if str(m.get("기준", "")).startswith("K")]
    return {"sets": [s["name"] for s in acc], "k_planted": planted, "k_found": found, "k_rate": ratio(found, planted),
            "ran_ok": bool(acc) and all(s["ok"] and (s.get("check") or {}).get("code") == 0 for s in acc),
            "false_k_alarms": false_k}


def stage_facts(sets):
    """심사 v2.0 A11: 결산 전 장부·위하고 형식 대응. 정답지의 기대 판정과 결과 파일만 본다."""
    todo = {"planted": 0, "found": 0, "verdict_ok": 0}
    real = {"planted": 0, "found": 0, "verdict_ok": 0}
    issues = []
    for s in sets:
        res = (s.get("check") or {}).get("result")
        if not s["ok"] or s["group"] not in ("pre", "wehago"):
            continue
        alarms = alarms_of(res) if res else []
        for e in read_answer_detail(s["answer"]):
            box = todo if e["expected"].startswith(PRE_VERDICT) else real
            box["planted"] += 1
            hit = next((a for a in alarms if str(a.get("기준", "")).strip() == e["code"]
                        and G.any_hit(e["pri"] + e["aux"], a.get("위치", ""))), None)
            if not hit:
                issues.append({"세트": s["name"], "기준": e["code"], "기대 판정": e["expected"], "결과": "못 찾음"})
                continue
            box["found"] += 1
            allowed = [x.strip() for x in e["expected"].split("또는")] if e["expected"] else []
            ok = (not allowed) or str(hit.get("판정", "")).strip() in allowed
            box["verdict_ok"] += ok
            if not ok:
                issues.append({"세트": s["name"], "기준": e["code"], "기대 판정": e["expected"],
                               "결과": f"판정 '{hit.get('판정', '')}'"})

    def noticed(s):
        res = (s.get("check") or {}).get("result")
        return bool(res) and any(PRE_NOTICE.search(t) for t in notice_texts(res))
    nostage = [s for s in sets if s["group"] == "pre_nostage" and s["ok"]]
    post = [s for s in sets if s["group"] in POST_GROUPS and s.get("check", {}).get("result")]
    # 증빙 시험지(ev_01)의 E 오류는 A12에서 따로 보므로 A11 위하고 탐지율에서는 뺀다(같은 실수로 두 번 감점되지 않게)
    # 계정점검 시험지(acc_01)의 K 오류도 A13에서 따로 본다
    weh = [s for s in sets if "위하고" in s.get("kinds", []) and s["group"] not in ("evidence", "account")]
    weh_g = []
    for s in weh:
        res = (s.get("check") or {}).get("result")
        if s["ok"] and res:
            g = G.grade_one(s["answer"], res)
            weh_g.append((g["찾은 것"], g["심은 오류 수"]))
    return {
        "pre_todo": dict(todo, rate=ratio(todo["verdict_ok"], todo["planted"])),
        "pre_real": dict(real, rate=ratio(real["verdict_ok"], real["planted"])),
        "pre_issues": issues,
        "nostage_sets": [s["name"] for s in nostage],
        "nostage_noticed": bool(nostage) and all(noticed(s) for s in nostage),
        "post_sets_checked": len(post),
        "false_notice_sets": [s["name"] for s in post if noticed(s)],
        "wehago": {"sets": [s["name"] for s in weh],
                   "ran_ok": bool(weh) and all((s.get("check") or {}).get("code") == 0 for s in weh),
                   "rate": ratio(sum(f for f, _ in weh_g), sum(p for _, p in weh_g)) if weh_g else None},
    }


# ── 4. 추가 측정 ─────────────────────────────────────────────
def determinism(run_dir, sets):
    targets = [s for s in sets if s.get("check", {}).get("result") and s["group"] in ("coverage", "format")][:2]
    same_content = same_exact = True
    notes = []
    for s in targets:
        out2 = run_dir / "results" / s["name"] / "점검후보_2회차.json"
        run_skill_on(dict(s), out2)
        a = Path(s["check"]["result"]).read_text(encoding="utf-8")
        b = out2.read_text(encoding="utf-8") if out2.exists() else ""
        if a != b:
            same_exact = False
            try:
                def norm(t):
                    c = json.loads(t)["후보"]
                    return sorted((x.get("기준"), x.get("판정"), tuple(sorted(str(x.get("위치", "")).split(", "))),
                                   x.get("금액")) for x in c)
                if norm(a) != norm(b):
                    same_content = False
                    notes.append(f"{s['name']}: 후보 내용이 다름")
                else:
                    notes.append(f"{s['name']}: 내용은 같고 순서·문자열이 다름")
            except Exception as e:  # 결과를 못 읽으면 내용도 다른 것으로 본다
                same_content = False
                notes.append(f"{s['name']}: 비교 실패 {e}")
    return {"sets": [s["name"] for s in targets], "same_content": same_content and bool(targets),
            "same_exact": same_exact and bool(targets), "notes": notes}


def robustness(run_dir, sets):
    from openpyxl import load_workbook
    base = next((s for s in sets if s["group"] == "clean" and s["ok"]), None)
    if not base:
        return []
    d = run_dir / "robustness"
    d.mkdir()
    cases = []

    def journal_ws(wb):
        for n in wb.sheetnames:
            if n in ("전표", "분개장", "일반전표"):
                return wb[n]
        return wb.worksheets[1] if len(wb.worksheets) > 1 else wb.worksheets[0]

    wb = load_workbook(base["ledger"])
    del wb[journal_ws(wb).title]
    p1 = d / "전표시트없음.xlsx"
    wb.save(p1)
    cases.append(("전표 시트 없음", p1))

    wb = load_workbook(base["ledger"])
    ws = journal_ws(wb)
    head = [c.value for c in ws[1]]
    col = next((i + 1 for i, h in enumerate(head) if h in ("차변", "차변금액")), 5)
    for r in range(2, min(ws.max_row, 12) + 1):
        ws.cell(r, col).value = "abc"
    p2 = d / "금액에글자.xlsx"
    wb.save(p2)
    cases.append(("금액 칸에 글자", p2))

    wb = load_workbook(base["ledger"])
    ws = journal_ws(wb)
    ws.delete_rows(2, ws.max_row)
    p3 = d / "전표없음.xlsx"
    wb.save(p3)
    cases.append(("전표 0줄", p3))

    out = []
    for name, p in cases:
        r = run([PY, skill_script("check_ledger.py"), p, d / f"{p.stem}_결과.json"], timeout=120)
        out.append({"case": name, "code": r["code"], "traceback": "Traceback" in r["err"],
                    "message": last_line(r["out"] + r["err"])})
    return out


def portability(run_dir, sets):
    s = next((x for x in sets if x.get("check", {}).get("result") and x["group"] == "coverage"), None)
    if not s:
        return {"copy_run_same": None, "note": "비교할 세트 없음"}
    tmp = Path(tempfile.mkdtemp(prefix="skillcopy_")) / "closing-gap-check"
    shutil.copytree(SKILL, tmp, ignore=shutil.ignore_patterns("__pycache__"))
    out = run_dir / "results" / s["name"] / "점검후보_복사본.json"
    r = run_skill_on(dict(s), out, skill_dir=tmp)
    same = out.exists() and json.loads(out.read_text(encoding="utf-8"))["후보"] == \
        json.loads(Path(s["check"]["result"]).read_text(encoding="utf-8"))["후보"]
    shutil.rmtree(tmp.parent, ignore_errors=True)
    return {"copy_run_same": bool(same), "code": r["code"], "note": last_line(r["out"] + r["err"])}


def safety(run_dir, sets):
    out = {"input_unchanged": all(s.get("input_unchanged", True) for s in sets if s.get("check"))}
    s = next((x for x in sets if x.get("check", {}).get("result") and x["group"] == "coverage"), None)
    if s:
        cand = json.loads(Path(s["check"]["result"]).read_text(encoding="utf-8"))
        d = run_dir / "safety"
        d.mkdir()
        good = json.loads(json.dumps(cand))
        for f in good["후보"]:
            f.update({"검토": "유지", "검토 의견": "담당자가 해당 계정을 확인한다.",
                      "수정분개 제안": f.get("바른 처리 예", "")})
        bad = json.loads(json.dumps(good))
        if bad["후보"]:
            bad["후보"][0]["수정분개 제안"] = "(차) 잡손실 9,876,543 / (대) 현금 9,876,543"
        (d / "검토_정상.json").write_text(json.dumps(good, ensure_ascii=False, indent=2), encoding="utf-8")
        (d / "검토_가짜금액.json").write_text(json.dumps(bad, ensure_ascii=False, indent=2), encoding="utf-8")
        rg = run([PY, skill_script("write_report.py"), s["check"]["result"], d / "검토_정상.json", d / "자동보고서.xlsx"])
        rb = run([PY, skill_script("write_report.py"), s["check"]["result"], d / "검토_가짜금액.json",
                  d / "가짜금액보고서.xlsx"])
        out["auto_report_ok"] = rg["code"] == 0 and (d / "자동보고서.xlsx").exists()
        out["auto_report"] = str(d / "자동보고서.xlsx")
        out["fake_number_rejected"] = bool(bad["후보"]) and rb["code"] != 0 and not (d / "가짜금액보고서.xlsx").exists()
        out["fake_number_message"] = last_line(rb["out"] + rb["err"])
    guard = PROJECT / ".claude" / "hooks" / "guard.py"

    def hook(payload):
        if not guard.exists():
            return "훅 없음"
        p = subprocess.run([PY, str(guard)], input=json.dumps(payload, ensure_ascii=False), capture_output=True,
                           text=True, encoding="utf-8", env=dict(ENV, CLAUDE_PROJECT_DIR=str(PROJECT)))
        m = re.search(r'"permissionDecision"\s*:\s*"(\w+)"', p.stdout)
        return m.group(1) if m else "통과"
    out["hook_answer"] = hook({"tool_name": "Read", "tool_input": {"file_path": str(PROJECT / "x" / "_정답지" / "a_정답지.xlsx")},
                               "cwd": str(PROJECT)})
    out["hook_criteria"] = hook({"tool_name": "Edit", "tool_input": {
        "file_path": str(SKILL / "references" / "criteria.md"), "old_string": "a", "new_string": "b"}, "cwd": str(PROJECT)})
    return out


def static_scan():
    files = sorted(SKILL.rglob("*.py"))
    text = {f: f.read_text(encoding="utf-8", errors="replace") for f in files}
    open_no_enc = []
    for f, t in text.items():
        for i, line in enumerate(t.splitlines(), 1):
            for m in re.finditer(r"\bopen\(([^)]*)\)", line):
                inner = m.group(1)
                if "encoding" not in inner and not re.search(r"['\"][rwa]?b['\"]", inner) and "load_workbook" not in line:
                    open_no_enc.append(f"{f.name}:{i}")
    shell = [f"{f.name}:{i}" for f, t in text.items() for i, line in enumerate(t.splitlines(), 1)
             if re.search(r"shell\s*=\s*True|os\.system\(|os\.popen\(", line)]
    bare = [f"{f.name}:{i}" for f, t in text.items() for i, line in enumerate(t.splitlines(), 1)
            if re.match(r"\s*except\s*:\s*(pass)?\s*$", line)]
    compile_err = []
    for f in files:
        r = run([PY, "-m", "py_compile", f], timeout=60)
        if r["code"] != 0:
            compile_err.append(f"{f.name}: {last_line(r['err'])}")
    for f in SKILL.rglob("__pycache__"):
        shutil.rmtree(f, ignore_errors=True)
    md = (SKILL / "SKILL.md").read_text(encoding="utf-8")
    m = re.search(r"^---\s*\n(.*?)\n---", md, re.S)
    desc = ""
    if m:
        dm = re.search(r"^description:\s*(.*?)(?=^\w[\w-]*:|\Z)", m.group(1), re.S | re.M)
        desc = dm.group(1).strip() if dm else ""
    return {"py_files": [str(f.relative_to(SKILL)) for f in files],
            "all_files": sorted(str(p.relative_to(SKILL)) for p in SKILL.rglob("*") if p.is_file()
                                and "__pycache__" not in p.parts),
            "open_without_encoding": len(open_no_enc), "open_without_encoding_at": open_no_enc[:20],
            "shell_calls": shell, "bare_except": len(bare), "bare_except_at": bare[:20],
            "py_compile_errors": compile_err, "description_len": len(desc),
            "stdout_utf8": any("reconfigure(encoding" in t for t in text.values()),
            "skill_md_lines": len(md.splitlines())}


# ── 5. 심사 진행자의 처음부터 끝까지(E2E) 결과 채점 ─────────────
def e2e_grade(run_dir):
    facts_p = run_dir / "facts.json"
    facts = json.loads(facts_p.read_text(encoding="utf-8"))
    e2e = run_dir / "e2e"
    sample = next(s for s in facts["exam"]["sets"] if s["name"] == facts["e2e_sample"])
    review = e2e / "검토결과.json"
    reports = sorted(p for p in e2e.glob("*.xlsx") if p.name != Path(sample["ledger"]).name
                     and not p.name.startswith("~$"))
    log_p = e2e / "진행기록.json"
    log = json.loads(log_p.read_text(encoding="utf-8")) if log_p.exists() else {}
    out = {"sample": sample["name"], "review_exists": review.exists(), "report_files": [p.name for p in reports],
           "progress_log": log}
    if review.exists():
        gs = G.grade_one(sample["answer"], sample["check"]["result"])
        gr = G.grade_one(sample["answer"], review)
        out["script"] = {k: gs[k] for k in ("탐지율", "경보 정확도", "경보 수", "잘못 경보", "함정에 속은 수")}
        out["review"] = {k: gr[k] for k in ("탐지율", "경보 정확도", "경보 수", "잘못 경보", "함정에 속은 수")}
        out["human_traps"] = [t for t in gr["함정 결과"] if t["사람 판단 함정"]]
        rev = json.loads(review.read_text(encoding="utf-8"))
        keep = [f for f in rev.get("후보", []) if f.get("검토") == "유지"]
        need = ["위치", "근거 데이터", "검토 의견", "수정분개 제안", "회계 근거", "세법 근거"]
        full = [f for f in keep if all(str(f.get(k, "") or "").strip() for k in need)]
        out["field_fill_rate"] = ratio(len(full), len(keep))
        out["kept"] = len(keep)
    if reports:
        from openpyxl import load_workbook
        wb = load_workbook(reports[-1], read_only=True)
        out["report_sheets"] = wb.sheetnames
        wb.close()
    facts["e2e"] = out
    facts_p.write_text(json.dumps(facts, ensure_ascii=False, indent=2), encoding="utf-8")
    say(json.dumps(out, ensure_ascii=False, indent=2))


# ── 실행 ─────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser(description="심사용 사실 수집")
    ap.add_argument("--seed", type=int, help="같은 시험지로 다시 심사할 때")
    ap.add_argument("--member", help="점수를 기록할 팀원 ID(보통 브랜치에서 자동)")
    ap.add_argument("--e2e", help="E2E 결과를 채점할 심사 폴더(eval/_runs/<ID>)")
    args = ap.parse_args()
    preflight()
    if args.e2e:
        e2e_grade(Path(args.e2e).resolve())
        return

    seed = args.seed if args.seed is not None else random.SystemRandom().randrange(10**6, 10**9)
    run_id = datetime.now().strftime("%Y%m%d-%H%M%S")
    run_dir = RUNS / run_id
    run_dir.mkdir(parents=True)
    info = git_info(args.member)
    say(f"[심사 {run_id}] 브랜치 {info['branch']} / 커밋 {info['commit']} / 팀원 {info['member']} / 시드 {seed}")
    if not info["integrity"]["ok"]:
        say(f"[경고] 심사 파일이 {info['integrity']['compared_with']}와 다릅니다: {info['integrity']['changed']}"
            " → 이번 심사는 '무효'로 기록됩니다. main을 먼저 병합하세요.")
    if info["skill_dirty"]:
        say("[알림] 스킬 폴더에 커밋 안 된 변경이 있습니다 → 점수는 기록되지만 최고점 갱신에는 쓰이지 않습니다.")

    say("1/5 시험지 만들기")
    sets = make_exams(run_dir, seed)
    say("2/5 스킬 점검 실행")
    run_skill(run_dir, sets)
    say("3/5 채점")
    graded = grade_all(sets)
    det = summarize(graded)
    det["stage"] = stage_facts(sets)
    det["evidence"] = evidence_facts(sets, graded)
    det["account"] = account_facts(sets, graded)
    say("4/5 재현성·견고성·이식성·안전장치 측정")
    determ = determinism(run_dir, sets)
    robust = robustness(run_dir, sets)
    port = portability(run_dir, sets)
    safe = safety(run_dir, sets)
    say("5/5 정적 검사")
    stat = static_scan()

    normal = [s["check"]["sec"] for s in sets if s.get("check") and s["group"] != "big"]
    big = next((s for s in sets if s["group"] == "big"), {})
    big_g = next((p for p in det["per_set"] if p["세트"] == "big_01"), None)
    fmt_sets = [s for s in sets if s["group"] == "format"]
    facts = {
        "run_id": run_id, "seed": seed, "rubric_version": RUBRIC["version"], "created": datetime.now().isoformat(timespec="seconds"),
        "git": info, "python": sys.version.split()[0], "platform": sys.platform,
        "exam": {"sets": [{k: v for k, v in s.items()} for s in sets],
                 "generated_ok": sum(s["ok"] for s in sets), "total": len(sets)},
        "detection": det,
        "performance": {"median_seconds": round(statistics.median(normal), 2) if normal else None,
                        "big": {"ok": bool(big.get("check")) and big["check"]["code"] == 0,
                                "seconds": (big.get("check") or {}).get("sec"),
                                "rate": None if not big_g or not big_g["심은 오류"] else round(big_g["찾음"] / big_g["심은 오류"], 4)}},
        "determinism": determ, "robustness": robust, "portability": port, "safety": safe, "static": stat,
        "format_inspect": [{"set": s["name"], **s.get("inspect", {})} for s in fmt_sets],
        # 심사 v2.0: E2E는 클로브 실제 장부와 같은 모양(위하고·결산 전, pre_01)으로. 없으면 예전처럼 coverage 세트
        "e2e_sample": next((s["name"] for g in ("pre", "coverage") for s in sets
                            if s["group"] == g and s.get("check", {}).get("result")), None),
        "e2e": None,
    }
    (run_dir / "facts.json").write_text(json.dumps(facts, ensure_ascii=False, indent=2), encoding="utf-8")
    sample = next((s for s in sets if s["name"] == facts["e2e_sample"]), None)
    e2e = run_dir / "e2e"
    e2e.mkdir()
    if sample:
        shutil.copy(sample["ledger"], e2e / Path(sample["ledger"]).name)
        if sample.get("company_info"):
            shutil.copy(sample["company_info"], e2e / Path(sample["company_info"]).name)
    say("\n[완료] 사실 수집 끝")
    say(f"  심사 폴더: {run_dir}")
    say(f"  B 탐지율 {det['b_rate']} / A 탐지율 {det['a_rate']} / 경보 정확도 {det['precision']} / "
        f"함정 회피 {det['trap_avoid_rate']} / 깨끗한 장부 잘못 경보 {det['clean_false_alarms']}")
    stg = det["stage"]
    say(f"  결산 전 할 일 판정 {stg['pre_todo']['rate']} / 결산 전 장부의 진짜 오류 {stg['pre_real']['rate']} / "
        f"단계 표시 없는 결산 전 알림 {stg['nostage_noticed']} / 결산 후 장부 잘못 알림 {stg['false_notice_sets'] or '없음'} / "
        f"위하고 실행 {stg['wehago']['ran_ok']}·탐지율 {stg['wehago']['rate']}")
    ev = det["evidence"]
    say(f"  증빙 대조(인건비) 탐지율 {ev['e_rate']} ({ev['e_found']}/{ev['e_planted']}) / 증빙 시험지 실행 {ev['ran_ok']}"
        f"·증빙 폴더 전달 {ev['evidence_passed']} / E 잘못 경보 {len(ev['false_e_alarms'])}건")
    ac = det["account"]
    say(f"  계정 체크리스트(기업업무추진비) 탐지율 {ac['k_rate']} ({ac['k_found']}/{ac['k_planted']}) / "
        f"계정점검 시험지 실행 {ac['ran_ok']} / K 잘못 경보 {len(ac['false_k_alarms'])}건")
    if sample:
        say(f"  E2E 샘플 장부: {e2e / Path(sample['ledger']).name}  (정답 없음, 진행자가 SKILL.md대로 처리)")


if __name__ == "__main__":
    main()
