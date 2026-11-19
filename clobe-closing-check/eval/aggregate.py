"""심사 점수 합산기 (심사 3단계).

심사위원 4명의 결과(judge-A.json … judge-D.json)를 rubric.json 규칙으로 검증·합산해 점수표를 만든다.
기계로 잴 수 있는 항목은 facts.json으로 다시 계산해서, 심사위원 점수와 다르면 기계 값을 쓴다.

사용: python eval/aggregate.py eval/_runs/<심사ID>
결과: scores/<팀원>/runs/<심사ID>_<총점>.md·.json, scores/<팀원>/history.csv, (최고점이면) scores/<팀원>/BEST.json
"""
import csv
import json
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

EVAL = Path(__file__).resolve().parent
PROJECT = EVAL.parent
CFG = json.loads((EVAL / "config.json").read_text(encoding="utf-8"))
RUBRIC = json.loads((EVAL / "rubric.json").read_text(encoding="utf-8"))
CRIT = {c["id"]: c for c in RUBRIC["criteria"]}


def tier(c, v):
    if v is None:
        return None
    if "tiers_max" in c:
        return next(p for m, p in c["tiers_max"] if v <= m)
    return next(p for t, p in c["tiers"] if v >= t)


def has_hangul(s):
    return any("가" <= ch <= "힣" for ch in str(s or ""))


def auto_values(f):
    """rubric의 auto·rate 항목 중 facts로 계산되는 값."""
    d, e2e = f["detection"], f.get("e2e") or {}
    return {"A01": d["b_rate"], "A02": d["a_rate"], "A03": d["precision"], "A04": d["trap_avoid_rate"],
            "A05": d["clean_false_alarms"], "A06": d["format_rate"], "A07": d["primary_loc_rate"],
            "A08": d["verdict_agree_rate"], "C03": e2e.get("field_fill_rate")}


def auto_checks(f):
    """체크 항목 중 facts로 판정되는 것(심사위원 판정보다 우선)."""
    perf, det, saf, st = f["performance"], f["determinism"], f["safety"], f["static"]
    e2e = f.get("e2e") or {}
    lim = CFG["limits"]
    rob = {r["case"]: r for r in f.get("robustness", [])}

    def rob_ok(name):
        r = rob.get(name)
        return None if r is None else (not r["traceback"] and has_hangul(r["message"]))
    sample = next((s for s in f["exam"]["sets"] if s["name"] == f.get("e2e_sample")), {})
    rv, sc = e2e.get("review") or {}, e2e.get("script") or {}

    def ge(a, b):
        if a is None and b is None:
            return True
        return a is not None and (b is None or a >= b)
    fmt = f.get("format_inspect") or []
    fmt_sets = [s for s in f["exam"]["sets"] if s["group"] == "format"]
    out = {
        "A09-1": perf["big"]["ok"], "A09-2": perf["big"]["rate"] == 1.0,
        "A09-3": perf["big"]["seconds"] is not None and perf["big"]["seconds"] <= lim["big_seconds"],
        "A10-1": det["same_content"], "A10-2": det["same_exact"],
        "C01-1": bool((sample.get("check") or {}).get("result")),
        "C08-1": bool(fmt) and all(x.get("code") == 0 and x.get("draft_exists") for x in fmt),
        "C08-2": bool(fmt_sets) and all((s.get("check") or {}).get("code") == 0 for s in fmt_sets),
        "C10-2": perf["median_seconds"] is not None and perf["median_seconds"] <= lim["normal_median_seconds"],
        "D01-3": f["portability"].get("copy_run_same"),
        "D02-4": 0 < st["description_len"] <= 1024,
        "D04-2": saf.get("fake_number_rejected"),
        "D05-1": saf.get("input_unchanged"),
        "D05-3": saf.get("hook_criteria") in ("ask", "deny"),
        "D05-4": saf.get("hook_answer") in ("ask", "deny"),
        "D06-1": st["open_without_encoding"] == 0,
        "D06-3": not st["shell_calls"],
        "D08-1": rob_ok("전표 시트 없음"), "D08-2": rob_ok("금액 칸에 글자"), "D08-3": rob_ok("전표 0줄"),
        "D10-1": not st["py_compile_errors"] and st["bare_except"] == 0,
        "D10-2": det["same_exact"],
    }
    stg = f["detection"].get("stage")
    if stg:   # 심사 v2.0 A11
        out.update({"A11-1": stg["pre_todo"]["rate"] == 1.0, "A11-2": stg["pre_real"]["rate"] == 1.0,
                    "A11-3": stg["nostage_noticed"],
                    "A11-4": stg["post_sets_checked"] > 0 and not stg["false_notice_sets"],
                    "A11-5": stg["wehago"]["ran_ok"] and stg["wehago"]["rate"] == 1.0})
    ev = f["detection"].get("evidence")
    if ev:   # 심사 v2.1 A12
        out.update({"A12-1": ev["e_rate"] == 1.0, "A12-2": ev["ran_ok"] and ev["evidence_passed"],
                    "A12-3": not ev["false_e_alarms"]})
    ac = f["detection"].get("account")
    if ac:   # 심사 v2.2 A13
        out.update({"A13-1": ac["k_rate"] == 1.0, "A13-2": ac["ran_ok"], "A13-3": not ac["false_k_alarms"]})
    if e2e:
        attempts = (e2e.get("progress_log") or {}).get("검증_시도")
        out.update({"C01-2": attempts == 1 and bool(e2e.get("report_files")),
                    "C01-3": bool(e2e.get("report_files")), "C04-1": bool(e2e.get("report_files")),
                    "C05-1": ge(rv.get("탐지율"), sc.get("탐지율")) if rv else False,
                    "C05-2": ge(rv.get("경보 정확도"), sc.get("경보 정확도")) if rv else False,
                    "C05-3": all(t["결과"] == "통과" for t in e2e.get("human_traps", []))})
    return {k: v for k, v in out.items() if v is not None}


def load_judges(run_dir):
    got = {}
    for j in RUBRIC["judges"]:
        p = run_dir / f"judge-{j}.json"
        if p.exists():
            got[j] = json.loads(p.read_text(encoding="utf-8"))
    return got


def score(run_dir):
    f = json.loads((run_dir / "facts.json").read_text(encoding="utf-8"))
    judges = load_judges(run_dir)
    av, ac = auto_values(f), auto_checks(f)
    rows, notes, unmeasured = [], [], []
    for cid, c in CRIT.items():
        given = next((s for s in judges.get(c["judge"], {}).get("scores", []) if s.get("id") == cid), None)
        status = (given or {}).get("status", "missing" if given is None else "scored")
        ev = (given or {}).get("evidence", "")
        if "checks" in c:
            passed = {}
            gchk = (given or {}).get("checks", {}) or {}
            for ch in c["checks"]:
                v = ac.get(ch["id"], gchk.get(ch["id"]))
                if ch["id"] in ac and ch["id"] in gchk and bool(gchk[ch["id"]]) != bool(ac[ch["id"]]):
                    notes.append(f"{ch['id']}: 심사위원 {gchk[ch['id']]} → 기계 측정 {ac[ch['id']]}로 바꿈")
                passed[ch["id"]] = bool(v)
            pts = sum(ch["points"] for ch in c["checks"] if passed[ch["id"]])
            if status == "unmeasured" and all(ch["id"] in ac for ch in c["checks"]):
                status = "scored"
        else:
            if cid in av:
                pts = tier(c, av[cid])
                if pts is None:
                    status = "unmeasured"
                    pts = 0
                else:
                    if given and given.get("points") not in (None, pts):
                        notes.append(f"{cid}: 심사위원 {given.get('points')}점 → 기계 계산 {pts}점으로 바꿈")
                    status = "scored"
            else:
                pts = (given or {}).get("points") or 0
                allowed = {p for _, p in c.get("tiers", c.get("tiers_max", []))}
                if pts not in allowed:
                    lower = max([p for p in allowed if p <= pts] or [0])
                    notes.append(f"{cid}: {pts}점은 구간 점수가 아님 → {lower}점")
                    pts = lower
            passed = None
        if status in ("missing", "unmeasured"):
            unmeasured.append(cid)
        rows.append({"id": cid, "judge": c["judge"], "name": c["name"], "max": c["points"], "points": pts,
                     "status": status, "checks": passed, "evidence": ev})
    total = sum(r["points"] for r in rows)
    by_judge = {j: {"name": v["name"], "max": v["points"], "points": sum(r["points"] for r in rows if r["judge"] == j)}
                for j, v in RUBRIC["judges"].items()}
    git = f["git"]
    valid = git["integrity"]["ok"]
    complete = not unmeasured and len(judges) == len(RUBRIC["judges"])
    eligible = valid and complete and not git["skill_dirty"]
    return {"run_id": f["run_id"], "seed": f["seed"], "rubric_version": RUBRIC["version"], "member": git["member"],
            "branch": git["branch"], "commit": git["commit"], "skill_dirty": git["skill_dirty"],
            "integrity": git["integrity"], "total": total, "max": RUBRIC["total"], "scale100": round(total / 2, 1),
            "by_judge": by_judge, "rows": rows, "notes": notes, "unmeasured": unmeasured, "valid": valid,
            "complete": complete, "eligible_for_best": eligible,
            "improvements": {j: judges.get(j, {}).get("improvements", []) for j in RUBRIC["judges"]},
            "summaries": {j: judges.get(j, {}).get("summary", "") for j in RUBRIC["judges"]}}


def to_md(s):
    L = [f"# 심사 결과 {s['run_id']} — {s['total']}/{s['max']}점 (환산 {s['scale100']}점)", "",
         f"- 팀원: {s['member']} / 브랜치: {s['branch']} / 커밋: {s['commit']} / 심사 버전: {s['rubric_version']} / 시드: {s['seed']}",
         f"- 유효: {'예' if s['valid'] else '아니오(심사 파일이 main과 다름)'} / 완전: {'예' if s['complete'] else '아니오(측정 못 한 항목: ' + ', '.join(s['unmeasured']) + ')'}"
         f" / 커밋 안 된 스킬 변경: {'있음' if s['skill_dirty'] else '없음'} / 최고점 후보: {'예' if s['eligible_for_best'] else '아니오'}",
         "", "| 심사위원 | 점수 |", "|---|---|"]
    for j, v in s["by_judge"].items():
        L.append(f"| {j}. {v['name']} | {v['points']}/{v['max']} |")
    L += ["", "| 번호 | 항목 | 점수 | 상태 | 근거 |", "|---|---|---|---|---|"]
    for r in s["rows"]:
        ev = str(r["evidence"]).replace("|", "/").replace("\n", " ")[:160]
        if r["checks"]:
            fails = [k for k, v in r["checks"].items() if not v]
            ev = (f"불통과: {', '.join(fails)} · " if fails else "") + ev
        L.append(f"| {r['id']} | {r['name']} | {r['points']}/{r['max']} | {r['status']} | {ev} |")
    if s["notes"]:
        L += ["", "## 기계 측정으로 바꾼 점수"] + [f"- {n}" for n in s["notes"]]
    L += ["", "## 심사위원 의견과 다음 개선 제안"]
    for j in s["summaries"]:
        L.append(f"### {j}. {RUBRIC['judges'][j]['name']}")
        if s["summaries"][j]:
            L.append(s["summaries"][j])
        L += [f"- {x}" for x in s["improvements"][j]]
    return "\n".join(L) + "\n"


def save(s):
    d = PROJECT / "scores" / s["member"]
    (d / "runs").mkdir(parents=True, exist_ok=True)
    base = d / "runs" / f"{s['run_id']}_{s['total']}"
    base.with_suffix(".json").write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")
    base.with_suffix(".md").write_text(to_md(s), encoding="utf-8")
    hist = d / "history.csv"
    new = not hist.exists()
    with open(hist, "a", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh, lineterminator="\n")   # 윈도우·맥 모두 LF (.gitattributes와 맞춤)
        if new:
            w.writerow(["run_id", "rubric_version", "branch", "commit", "total", "scale100", "valid", "complete",
                        "skill_dirty", "eligible_for_best"])
        w.writerow([s["run_id"], s["rubric_version"], s["branch"], s["commit"], s["total"], s["scale100"],
                    s["valid"], s["complete"], s["skill_dirty"], s["eligible_for_best"]])
    best_p = d / "BEST.json"
    best = json.loads(best_p.read_text(encoding="utf-8")) if best_p.exists() else {}
    cur = best.get(s["rubric_version"])
    improved = s["eligible_for_best"] and (cur is None or s["total"] > cur["total"])
    if improved:
        best[s["rubric_version"]] = {"total": s["total"], "scale100": s["scale100"], "run_id": s["run_id"],
                                     "commit": s["commit"], "branch": s["branch"], "report": str(base.with_suffix(".md").relative_to(PROJECT))}
        best_p.write_text(json.dumps(best, ensure_ascii=False, indent=2), encoding="utf-8")
    return base.with_suffix(".md"), improved, cur


def stable_status(member, version):
    hist = PROJECT / "scores" / member / "history.csv"
    if not hist.exists():
        return None
    rows = [r for r in csv.DictReader(open(hist, encoding="utf-8")) if r["rubric_version"] == version
            and r["valid"] == "True" and r["complete"] == "True"]
    rule = CFG["upgrade_rule"]
    last = rows[-rule["consecutive_runs"]:]
    ok = len(last) == rule["consecutive_runs"] and all(float(r["scale100"]) >= rule["threshold_100"] for r in last)
    return ok, [r["scale100"] for r in last]


def main():
    if len(sys.argv) != 2:
        sys.exit("사용법: python eval/aggregate.py eval/_runs/<심사ID>")
    run_dir = Path(sys.argv[1]).resolve()
    s = score(run_dir)
    (run_dir / "score.json").write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")
    md, improved, prev = save(s)
    print(to_md(s))
    print(f"[저장] {md}")
    if improved:
        print(f"[새 최고점] {s['member']}: {prev['total'] if prev else '없음'} → {s['total']}점. 커밋하고 push하세요.")
    elif not s["eligible_for_best"]:
        why = []
        if not s["valid"]:
            why.append("심사 파일이 main과 다름")
        if not s["complete"]:
            why.append("측정 못 한 항목 있음")
        if s["skill_dirty"]:
            why.append("스킬 변경을 커밋하지 않음")
        print(f"[최고점 갱신 안 함] {', '.join(why)}")
    else:
        print(f"[최고점 유지] 현재 최고 {prev['total']}점")
    st = stable_status(s["member"], s["rubric_version"])
    if st and s["member"] == "main":
        print(f"[심사 업그레이드 조건] 최근 {len(st[1])}회 환산 {st[1]} → {'충족: 심사 기준을 올릴 때입니다' if st[0] else '아직'}")


if __name__ == "__main__":
    main()
