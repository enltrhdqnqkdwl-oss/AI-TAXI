"""원본 위치 보기(스킬 v3.8): 점검 결과의 지적마다 원본 엑셀의 시트·행을 찾아 HTML 한 장으로 보여 준다.

지적을 누르면 원본 장부(또는 증빙 파일)의 해당 행이 형광펜처럼 강조되고, 옆에 Word 메모처럼
이유(근거 데이터)·검토 의견·수정분개와 원본 위치(파일·시트·행, 엑셀 Ctrl+G로 갈 셀)가 나온다.
장부에 아예 없는 결산분개는 '빠진 줄'로 들어갈 자리를 보여 준다.

사용:
    python locate_source.py <장부.xlsx> <검토결과.json 또는 점검후보.json> <출력.html>
                            [--format <형식.json>] [--evidence-dir <증빙 폴더>] [--config <config.json>]

- 숫자를 새로 계산하지 않는다. 행은 원본에서 그대로 읽고, 이유·금액은 점검 결과 문구를 그대로 쓴다.
- 원본 장부·증빙은 읽기만 한다. 같은 이름의 출력 파일이 있으면 저장하지 않는다([저장 거부]).
- 검토결과.json을 주면 메모에 검토 의견·수정분개 제안이 들어가고, '제외'한 후보는 흐리게 표시한다.
"""
import argparse
import html
import json
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
from check_ledger import HERE, detect_format, merged_config  # noqa: E402  같은 형식 해석을 쓴다
from check_filings import find_file  # noqa: E402  맥 한글 파일 이름(NFD)도 찾는다
from write_report import CODE_ORDER, PRIORITY  # noqa: E402  보고서와 같은 정렬

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

VERSION = "v3.8"
CAP_HEAD, CAP_TAIL = 6, 3
PRE_CODES = {"B-1", "B-2", "B-4", "B-5", "B-7", "B-8", "B-10"}  # 결산 때 하는 처리(빠진 줄 = 결산분개 자리)
REL_JOURNAL = {"B-1": "debit", "B-2": "all", "B-5": "all", "B-7": "all", "B-8": "all", "B-10": "all"}
NFC = lambda s: unicodedata.normalize("NFC", str(s))  # noqa: E731


# ── 원본 읽기 ────────────────────────────────────────────────
def to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return date(1899, 12, 30) + timedelta(days=int(v))
    m = re.match(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", str(v or "").strip())
    return date(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else None


def num(v):
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).replace(",", "")) if str(v).strip() not in ("", "None") else 0
    except ValueError:
        return 0


def text(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def open_sheet(wb, name, must, fallback=0):
    """시트의 머리글 줄을 열 이름으로 찾고, (엑셀 행 번호, 값들)로 읽는다."""
    ws = wb[name]
    rows = list(ws.iter_rows(min_row=1, values_only=True))
    h = next((i for i, r in enumerate(rows[:15]) if r and all(m in [text(x) for x in r] for m in must)), fallback)
    hdr = [text(x) for x in (rows[h] if h < len(rows) else [])]
    data = [(i + 1, r) for i, r in enumerate(rows) if i > h and r and any(v not in (None, "") for v in r)]
    return {"file": None, "name": name, "hdr": hdr, "col": {c: i for i, c in enumerate(hdr) if c}, "data": data}


def pick_sheet(wb, words):
    return next((s for s in wb.sheetnames if all(w in s for w in words)), None)


def get(sh, r, colname):
    i = sh["col"].get(colname)
    return r[i] if i is not None and i < len(r) else None


# ── 블록(원본 발췌) 만들기 ───────────────────────────────────
def block(sh, title, rows, cols, ghost=None):
    """rows: [(엑셀 행 번호, 원본 줄)] → 화면에 보일 발췌. 많으면 앞 6줄·뒤 3줄만."""
    rows = sorted(rows, key=lambda x: x[0])
    shown = rows if len(rows) <= CAP_HEAD + CAP_TAIL + 1 else rows[:CAP_HEAD] + [None] + rows[-CAP_TAIL:]
    out = []
    for x in shown:
        if x is None:
            out.append({"gap": len(rows) - CAP_HEAD - CAP_TAIL})
            continue
        n, r = x
        out.append({"row": n, "cells": [text(get(sh, r, c)) if t != "num" else num(get(sh, r, c)) for c, _, t in cols]})
    ns = [n for n, _ in rows]
    rng = "" if not ns else (f"{min(ns)}행" if min(ns) == max(ns) else f"{min(ns)}~{max(ns)}행")
    key_col = next((c for c, _, t in cols if t == "key"), cols[0][0])
    letter = get_column_letter(sh["col"][key_col] + 1) if key_col in sh["col"] else "A"
    return {"file": sh["file"], "sheet": sh["name"], "title": title, "range": rng, "count": len(rows),
            "cols": [[lab, t] for _, lab, t in cols], "rows": out, "cell": f"{letter}{min(ns)}" if ns else ""}


def ghost(text_):
    return {"ghost": text_}


class Ledger:
    def __init__(self, path, cfg):
        self.cfg = cfg
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        jc = cfg["journal_columns"]
        self.jc = jc
        self.J = open_sheet(wb, cfg["sheets"]["journal"], [jc["date"], jc["account"]], cfg.get("header_rows", {}).get("journal", 0))
        self.J["file"] = Path(path).name
        self.rows = []
        for n, r in self.J["data"]:
            acc, d = get(self.J, r, jc["account"]), to_date(get(self.J, r, jc["date"]))
            if acc is None or d is None:
                continue
            no = get(self.J, r, jc.get("voucher", ""))
            if cfg.get("voucher_per_day"):
                vk = f"{d:%m%d}-{int(num(no)):05d}" if no not in (None, "") else ""
            else:
                vk = text(no)
            self.rows.append({"n": n, "r": r, "d": d, "acc": text(acc), "dr": num(get(self.J, r, jc["debit"])),
                              "cr": num(get(self.J, r, jc["credit"])), "party": text(get(self.J, r, jc.get("partner", ""))),
                              "memo": text(get(self.J, r, jc.get("memo", ""))), "vk": vk})
        self.vkeys = {x["vk"] for x in self.rows if x["vk"]}
        self.B = None
        bs = cfg["sheets"].get("balances")
        if bs and bs in wb.sheetnames:
            bc = cfg.get("balance_columns", {})
            self.B = open_sheet(wb, bs, [bc.get("account", "계정과목")], cfg.get("header_rows", {}).get("balances", 0))
            self.B["file"] = Path(path).name
            self.bc = bc
        self.accounts = {x["acc"] for x in self.rows}
        if self.B:
            self.accounts |= {text(get(self.B, r, self.bc.get("account", "계정과목"))) for _, r in self.B["data"]}

    def jcols(self):
        jc = self.jc
        return [(jc["date"], "일자", "txt"), (jc.get("voucher", ""), "번호", "txt"), (jc["account"], "계정과목", "key"),
                (jc["debit"], "차변", "num"), (jc["credit"], "대변", "num"), (jc.get("partner", ""), "거래처", "txt"),
                (jc.get("memo", ""), "적요", "txt")]

    def jblock(self, title, rows):
        return block(self.J, title, [(x["n"], x["r"]) for x in rows], self.jcols())

    def bblock(self, title, accs, party=None):
        if not self.B:
            return None
        bc = self.bc
        ac = bc.get("account", "계정과목")
        rows = [(n, r) for n, r in self.B["data"] if text(get(self.B, r, ac)) in accs
                and (party is None or text(get(self.B, r, "거래처")) == party)]
        if not rows:
            return None
        if self.cfg.get("balances_mode") == "opening_dc":
            cols = [(ac, "계정과목", "key"), ("거래처", "거래처", "txt"), (bc.get("debit", "차변"), "차변", "num"), (bc.get("credit", "대변"), "대변", "num")]
        else:
            cols = [(ac, "계정과목", "key"), (bc.get("nature", "계정 성격"), "성격", "txt"), (bc.get("opening", "기초 잔액"), "기초", "num"),
                    (bc.get("closing", "기말 잔액"), "기말", "num")]
        cols = [c for c in cols if c[0] in self.B["col"]]
        return block(self.B, title, rows, cols)


# ── 지적 → 원본 위치 ──────────────────────────────────────────
def ledger_blocks(L, f, cdate):
    code, where, ev, verdict = f["기준"], f.get("위치") or "", f.get("근거 데이터") or "", f.get("판정") or ""
    out = []
    toks = re.findall(r"[0-9A-Za-z][0-9A-Za-z\-]*", where + (" " + ev if code == "A-3" else ""))
    vks = list(dict.fromkeys(t for t in toks if t in L.vkeys))
    for v in vks:
        out.append(L.jblock(f"전표 {v}", [x for x in L.rows if x["vk"] == v]))
    if vks and code in ("A-1", "A-2", "B-3"):
        return out
    party = None
    targets = []
    for t in [s.strip() for s in where.split(",") if s.strip()]:
        m = re.match(r"거래처\s+(.+)", t)
        if m:
            party = m.group(1).strip()
        elif not re.match(r"전표\s", t):
            # 위치 약속: 고쳐야 할 계정(장부에 아직 없는 계정도 포함). '감가상각누계액(기계장치)'처럼 괄호까지가 계정 이름이면 그대로
            targets.append(t if t in L.accounts else re.sub(r"\s*\(.*$", "", t))
    related = [a.strip() for g in re.findall(r"\(([^)]*)\)", ev) for a in g.split(",") if a.strip() in L.accounts]
    A = L.cfg.get("accounts", {})
    if code == "B-2":
        related += [a for a in A.get("borrowings", []) if a in L.accounts]
    if code == "B-8":
        related += [a for a in ("선납세금",) if a in L.accounts]
    related = [a for a in dict.fromkeys(related) if a not in targets]
    if party:  # B-4 거래처별 미회수 채권
        rec = [a for a in A.get("receivables", []) if a in L.accounts]
        out.append(L.bblock(f"기초 잔액 · 거래처 {party}", rec, party))
        out.append(L.jblock(f"매출채권 전표 · 거래처 {party}", [x for x in L.rows if x["acc"] in rec and x["party"] == party]))
        return [b for b in out if b and (b.get("ghost") or b["count"])]
    out.append(L.bblock("기초 잔액" if L.cfg.get("balances_mode") == "opening_dc" else "계정별 잔액", targets + related))
    mode = REL_JOURNAL.get(code)
    for a in related if mode else []:
        rows = [x for x in L.rows if x["acc"] == a and (mode == "all" or x["dr"])]
        if rows:
            out.append(L.jblock(f"{a} 전표" + (" · 입고·취득(차변)" if mode == "debit" else ""), rows))
    has_rows = lambda a: any(x["acc"] == a or x["acc"].startswith(a + "(") for x in L.rows)  # noqa: E731  계정과 그 하위(괄호) 계정
    missing = []
    if code in PRE_CODES:  # 결산분개(바른 처리 예)의 계정 중 장부에 한 줄도 없는 계정 = 빠진 줄
        known = set(targets) | {n for v in A.values() if isinstance(v, list) for n in v}
        fix_accts = [re.sub(r"\(.*$", "", s).strip() for part in re.findall(r"\((?:차|대)\)\s*([^/—]+)", f.get("바른 처리 예") or "")
                     for s in part.split(",")]
        missing = [a for a in dict.fromkeys(fix_accts) if a in known and not has_rows(a)]
    if code == "B-9":
        rows = [x for x in L.rows if x["acc"] in targets]
        tidy = [x for x in rows if "정리" in x["memo"]]
        if rows:
            out.append(L.jblock(f"{', '.join(targets)} 정리 전표(적요 '정리')" if tidy else f"{', '.join(targets)} 최근 전표",
                                tidy or rows[-CAP_HEAD:]))
        targets = []
    for a in targets:
        rows = [x for x in L.rows if x["acc"] == a]
        if code == "B-6" and rows:
            for p in sorted({x["party"] for x in rows}):
                out.append(L.jblock(f"{a} 전표 · 거래처 {p or '없음'}", [x for x in rows if x["party"] == p]))
        elif rows and code not in ("B-1", "B-4", "B-8"):
            out.append(L.jblock(f"{a} 전표", rows))
        elif not rows and a not in missing and not has_rows(a):
            missing.append(a)
    if missing:
        tail = f" · 결산일({cdate})에 들어갈 결산분개 자리" if (verdict == "결산정리 필요" or code in PRE_CODES) else ""
        out.append(ghost(f"{', '.join(missing)} 전표 줄이 장부에 없음{tail}"))
    return [b for b in out if b and (b.get("ghost") or b["count"])]


def months_in(s):
    return list(dict.fromkeys(re.findall(r"20\d\d-\d\d", s)))


def filing_blocks(ev_dir, f):
    p = find_file(ev_dir, "신고내역조회")
    if not p:
        return [ghost("증빙 폴더에서 신고내역조회 파일을 찾지 못함")]
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    where, ev = f.get("위치") or "", f.get("근거 데이터") or ""
    out = []
    sh_w = pick_sheet(wb, ["원천징수"])
    if sh_w:
        W = open_sheet(wb, sh_w, ["지급연월", "소득코드"])
        W["file"] = p.name
        ms = months_in(ev.split("지급액")[0]) or months_in(where)
        if "일용" in where:
            ok = lambda s: "일용" in s  # noqa: E731
        elif "퇴직" in where:
            ok = lambda s: "퇴직" in s  # noqa: E731
        elif "이자" in where or "배당" in where:
            ok = lambda s: "이자" in s or "배당" in s  # noqa: E731
        elif "사업" in where:
            ok = lambda s: "사업" in s  # noqa: E731
        elif "근로" in where:
            ok = lambda s: "근로" in s and "일용" not in s  # noqa: E731
        else:
            ok = lambda s: "총합계" not in s  # noqa: E731
        rows = [(n, r) for n, r in W["data"] if text(get(W, r, "지급연월")) in ms and ok(text(get(W, r, "소득구분")))]
        cols = [("귀속연월", "귀속", "txt"), ("지급연월", "지급", "txt"), ("소득코드", "코드", "key"), ("소득구분", "소득구분", "txt"),
                ("인원", "인원", "num"), ("총지급액", "총지급액", "num")]
        if rows:
            out.append(block(W, "원천징수이행상황 · 명세서를 내야 하는 지급분", rows, [c for c in cols if c[0] in W["col"]]))
    sh_n = pick_sheet(wb, ["국세"])
    name = re.sub(r"\s*20\d\d.*$", "", where).strip()
    if sh_n and name:
        N = open_sheet(wb, sh_n, ["신고서종류"])
        N["file"] = p.name
        rows = [(n, r) for n, r in N["data"] if name in text(get(N, r, "신고서종류"))]
        cols = [("세목", "세목", "txt"), ("신고서종류", "신고서종류", "key"), ("과세기간(귀속)", "과세기간", "txt"), ("접수일시", "접수일시", "txt")]
        if rows:
            out.append(block(N, f"국세 신고내역 · 지난 '{name}' 제출 기록", rows, [c for c in cols if c[0] in N["col"]]))
    due = re.search(r"제출기한 (\d{4}-\d{2}-\d{2})", ev)
    out.append(ghost(f"'{where}' 제출 줄이 신고내역에 없음" + (f" · 제출기한 {due.group(1)}" if due else "")))
    return out


def payroll_blocks(ev_dir, L, f):
    where, ev = f.get("위치") or "", f.get("근거 데이터") or ""
    ms = months_in(where) + [m for m in months_in(ev) if m not in months_in(where)]
    out = []
    p = find_file(ev_dir, "급여대장")
    if p:
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        sh = pick_sheet(wb, ["급여대장"]) or wb.sheetnames[0]
        P = open_sheet(wb, sh, ["귀속연월", "지급합계"])
        P["file"] = p.name
        rows = [(n, r) for n, r in P["data"] if text(get(P, r, "귀속연월")) in ms]
        cols = [("귀속연월", "귀속", "txt"), ("지급일", "지급일", "txt"), ("성명", "성명", "key"), ("부서", "부서", "txt"), ("지급합계", "지급합계", "num")]
        if rows:
            out.append(block(P, f"급여대장 · 귀속 {', '.join(m for m in ms if any(text(get(P, r, '귀속연월')) == m for _, r in rows))}", rows,
                             [c for c in cols if c[0] in P["col"]]))
    sal = set(L.cfg.get("accounts", {}).get("salary", []))
    rows = [x for x in L.rows if x["acc"] in sal and f"{x['d']:%Y-%m}" in ms and x["dr"]]
    if rows:
        out.append(L.jblock("장부 급여 전표 · 같은 달", rows))
    if f.get("판정") in ("결산정리 필요", "누락 의심"):
        out.append(ghost(f"{where} 전표 줄이 장부에 없음"))
    return out


def anchors(L, f, ev_dir, cdate):
    code = f["기준"]
    if code.startswith("W"):
        return filing_blocks(ev_dir, f) if ev_dir else [ghost("증빙 폴더(--evidence-dir)를 주면 신고내역조회의 해당 줄을 보여 줌")]
    if code.startswith("E"):
        return payroll_blocks(ev_dir, L, f) if ev_dir else [ghost("증빙 폴더(--evidence-dir)를 주면 급여대장의 해당 줄을 보여 줌")]
    return ledger_blocks(L, f, cdate)


# ── HTML ───────────────────────────────────────────────────────
PAGE = r"""<!doctype html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>__TITLE__</title><style>
:root{--bg:#fff;--fg:#1f1e1b;--sub:#5f5e5a;--mut:#8a8984;--line:rgba(0,0,0,.12);--soft:#f7f6f3;--pick:#efede6;--hl:#fff3b8;--memo:#fffdf3;
 --pro:#efeafe;--pro-t:#5b3fa0;--pro-b:#a78bfa;--warn:#fdf1d8;--warn-t:#8a5a00;--warn-b:#e2a54c;--acc:#e6f1fb;--acc-t:#185fa5;--acc-b:#85b7eb;--dan:#fcebeb;--dan-t:#a32d2d;--dan-b:#f09595;--neu:#f0eee8;--neu-t:#5f5e5a;--neu-b:#999}
@media (prefers-color-scheme:dark){:root{--bg:#1b1a19;--fg:#ecebe8;--sub:#b7b5ae;--mut:#8f8d87;--line:rgba(255,255,255,.14);--soft:#24231f;--pick:#2e2c28;--hl:#4a4220;--memo:#2a271c;
 --pro:#2c2440;--pro-t:#c9b8ff;--warn:#3a2f17;--warn-t:#f2c37a;--acc:#16283b;--acc-t:#8cc4f5;--dan:#3a1d1d;--dan-t:#f2a3a3;--neu:#2b2a26;--neu-t:#c9c7c0;color-scheme:dark}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:"Malgun Gothic","Apple SD Gothic Neo",system-ui,sans-serif;font-size:14px;line-height:1.55;padding:18px 16px 40px}
.wrap{max-width:960px;margin:0 auto}h1{font-size:18px;margin:0 0 4px}.lead{color:var(--sub);font-size:13px;margin:0 0 14px}
button{font:inherit;color:inherit;background:transparent;cursor:pointer}
.list{border:1px solid var(--line);border-radius:12px;overflow:hidden;margin:0 0 14px}
.row{display:grid;grid-template-columns:48px 112px minmax(0,1fr) 140px;gap:8px;align-items:center;width:100%;text-align:left;padding:8px 12px;border:0;border-bottom:1px solid var(--line);font-size:13px}
.row:last-child{border-bottom:0}.row.on{background:var(--pick);box-shadow:inset 3px 0 0 var(--fg)}.row.ex{opacity:.55}
.b{display:inline-block;font-size:11px;padding:2px 8px;border-radius:8px;white-space:nowrap}
.main{display:grid;grid-template-columns:minmax(0,1fr) 280px;gap:14px;align-items:start}
@media (max-width:760px){.main{grid-template-columns:minmax(0,1fr)}.row{grid-template-columns:44px minmax(0,1fr) 110px}.row .ty{display:none}}
.blk{border:1px solid var(--line);border-radius:8px;margin:0 0 10px;overflow:hidden}
.bh{display:flex;gap:8px;align-items:baseline;flex-wrap:wrap;padding:6px 10px;font-size:12px;color:var(--sub);background:var(--soft);border-bottom:1px solid var(--line)}
.bh b{color:var(--fg)}.tw{overflow-x:auto}
table{width:100%;border-collapse:collapse;font-size:12px}th,td{padding:4px 6px;border-bottom:1px solid var(--line);white-space:nowrap;text-align:left}
th{font-weight:400;color:var(--mut);background:var(--soft)}td.n{text-align:right;font-variant-numeric:tabular-nums}td.rn{color:var(--mut);background:var(--soft);font-variant-numeric:tabular-nums}
tr.hl td:not(.rn){background:var(--hl)}
.ghost{border:1px dashed var(--pro-b);border-radius:8px;padding:8px 10px;font-size:12px;color:var(--pro-t);margin:0 0 10px}
.memo{border-left:4px solid var(--neu-b);background:var(--memo);padding:10px 12px;font-size:12.5px;line-height:1.6;box-shadow:0 1px 4px rgba(0,0,0,.08);position:sticky;top:8px}
.memo p{margin:0 0 8px}.memo .k{font-size:11px;color:var(--mut);display:block}.foot{margin-top:18px;font-size:12px;color:var(--mut)}
</style></head><body><div class="wrap">
<h1>__H1__</h1><p class="lead">__LEAD__</p>
<div class="list" id="list" role="listbox" aria-label="지적 사항"></div>
<div class="main"><div id="sheet"></div><aside class="memo" id="memo" aria-live="polite"></aside></div>
<p class="foot">__FOOT__</p></div>
<script id="data" type="application/json">__DATA__</script>
<script>
const D=JSON.parse(document.getElementById("data").textContent);
const V={"결산정리 필요":"pro","세무 리스크 경고":"warn","제출 예정":"warn","확인 필요":"acc","정리 필요":"neu","누락 의심":"dan","오류 의심":"dan","중복 의심":"dan"};
const esc=s=>String(s==null?"":s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const fmt=n=>(n===""||n==null||n===0)?"":Math.round(n).toLocaleString("ko-KR");
const tone=v=>V[v]||"acc";
const badge=v=>`<span class="b" style="background:var(--${tone(v)});color:var(--${tone(v)}-t)">${esc(v)}</span>`;
let cur=0;
function show(i){
  cur=i;const f=D.items[i];
  document.getElementById("list").innerHTML=D.items.map((x,k)=>`<button type="button" role="option" aria-selected="${k===i}" class="row${k===i?" on":""}${x.excluded?" ex":""}" data-i="${k}"><span style="color:var(--mut)">${esc(x.no)}</span><span>${badge(x.verdict)}</span><span class="ty" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(x.code)} ${esc(x.type)}${x.excluded?" · 제외":""}</span><span style="text-align:right;font-variant-numeric:tabular-nums">${x.amount==null?"-":fmt(x.amount)+"원"}</span></button>`).join("");
  document.getElementById("sheet").innerHTML=f.blocks.map(b=>{
    if(b.ghost)return `<div class="ghost">빠진 줄 · ${esc(b.ghost)}</div>`;
    const head=`<tr><th>행</th>${b.cols.map(c=>`<th${c[1]==="num"?' style="text-align:right"':""}>${esc(c[0])}</th>`).join("")}</tr>`;
    const body=b.rows.map(r=>r.gap?`<tr><td colspan="${b.cols.length+1}" style="text-align:center;color:var(--mut)">… ${r.gap}줄 생략 …</td></tr>`:`<tr class="hl"><td class="rn">${r.row}</td>${r.cells.map((v,k)=>b.cols[k][1]==="num"?`<td class="n">${fmt(v)}</td>`:`<td>${esc(v)}</td>`).join("")}</tr>`).join("");
    return `<div class="blk"><div class="bh"><b>${esc(b.sheet)} 시트 · ${esc(b.range)}</b><span>${esc(b.title)}</span><span>${esc(b.file)}</span></div><div class="tw"><table>${head}${body}</table></div></div>`;
  }).join("")||`<div class="ghost">원본에서 연결할 줄을 찾지 못함 · 위치: ${esc(f.where)}</div>`;
  const first=f.blocks.find(b=>!b.ghost&&b.cell);
  const m=document.getElementById("memo");m.style.borderLeftColor=`var(--${tone(f.verdict)}-b)`;
  m.innerHTML=`<p style="display:flex;justify-content:space-between;gap:6px;align-items:center"><span style="color:var(--sub)">메모 · ${esc(f.no)} ${esc(f.code)} ${esc(f.type)}</span>${badge(f.verdict)}</p>
  <p><span class="k">왜 걸렸나(근거 데이터)</span>${esc(f.why)}</p>
  ${f.review?`<p><span class="k">검토 의견${f.excluded?" · 제외":""}</span>${esc(f.review)}</p>`:""}
  <p><span class="k">${f.reviewFix?"수정분개 제안":"바른 처리 예"}</span>${esc(f.reviewFix||f.fix)}</p>
  <p><span class="k">위치</span>${esc(f.where)}</p>
  <p style="margin:0"><span class="k">원본 위치</span>${f.blocks.filter(b=>!b.ghost).map(b=>esc(b.file)+" › "+esc(b.sheet)+" 시트 "+esc(b.range)).join("<br>")||"-"}${first?`<br><span style="color:var(--mut)">엑셀에서 ${esc(first.sheet)} 시트를 열고 Ctrl+G → ${esc(first.cell)}</span>`:""}</p>`;
}
document.getElementById("list").addEventListener("click",e=>{const b=e.target.closest("button[data-i]");if(b)show(+b.dataset.i);});
document.addEventListener("keydown",e=>{if(e.key==="ArrowDown"&&cur<D.items.length-1)show(cur+1);if(e.key==="ArrowUp"&&cur>0)show(cur-1);});
show(0);
</script></body></html>"""


def main():
    ap = argparse.ArgumentParser(description="점검 결과의 지적마다 원본 엑셀 위치를 찾아 메모와 함께 보여 주는 HTML을 만든다")
    ap.add_argument("ledger")
    ap.add_argument("result", help="검토결과.json(검토 의견 포함) 또는 점검후보.json")
    ap.add_argument("out", help="저장할 HTML 파일(예: 거래처_원본위치_YYYYMMDD_v1.0.html)")
    ap.add_argument("--format", default=None)
    ap.add_argument("--config", default=str(HERE / "config.json"))
    ap.add_argument("--evidence-dir", default=None, help="W·E 지적의 원본(신고내역조회·급여대장)이 있는 증빙 폴더")
    a = ap.parse_args()
    out = Path(a.out)
    if out.exists():
        sys.exit(f"[저장 거부] 같은 이름의 파일이 있습니다: {out.name} → 버전을 올린 새 이름으로 다시 실행하세요.")
    res = json.loads(Path(a.result).read_text(encoding="utf-8"))
    fmt = a.format or detect_format(a.ledger)
    cfg = merged_config(a.config, fmt)
    L = Ledger(a.ledger, cfg)
    cdate = res.get("결산일") or (max(x["d"] for x in L.rows).isoformat() if L.rows else "")
    ev_dir = a.evidence_dir
    if not ev_dir and res.get("증빙 폴더"):
        cand = Path(a.ledger).parent
        ev_dir = str(cand) if NFC(cand.name) == NFC(res["증빙 폴더"]) else None
    items, linked, ghosts = [], 0, 0
    for f in res.get("후보", []):
        blocks = anchors(L, f, ev_dir, cdate)
        if any(not b.get("ghost") for b in blocks):
            linked += 1
        ghosts += sum(1 for b in blocks if b.get("ghost"))
        items.append({"no": f.get("번호", ""), "code": f["기준"], "type": f.get("오류 유형", ""), "verdict": f.get("판정", ""),
                      "where": f.get("위치", ""), "amount": f.get("금액"), "why": f.get("근거 데이터", ""), "fix": f.get("바른 처리 예", ""),
                      "review": f.get("검토 의견", ""), "reviewFix": f.get("수정분개 제안", ""), "excluded": f.get("검토") == "제외",
                      "blocks": blocks})
    order = {c: i for i, c in enumerate(CODE_ORDER)}
    items.sort(key=lambda x: (x["excluded"], PRIORITY.get(x["verdict"], 9), order.get(x["code"], 99), x["no"]))
    if not items:
        sys.exit("[중단] 점검 결과에 후보가 없어 만들 화면이 없습니다.")
    name = re.sub(r"_?\d{8}.*$", "", NFC(Path(a.ledger).stem)).replace("분개장_", "") or NFC(Path(a.ledger).stem)
    data = json.dumps({"items": items}, ensure_ascii=False, default=str).replace("</", "<\\/")
    page = (PAGE.replace("__TITLE__", html.escape(f"{name} 결산 점검 원본 위치"))
            .replace("__H1__", html.escape(f"{name} · 결산 점검 원본 위치"))
            .replace("__LEAD__", html.escape(f"지적을 누르면 원본 엑셀의 시트·행이 강조되고 오른쪽 메모에 이유와 수정분개가 나옵니다. "
                                             f"장부 {NFC(Path(a.ledger).name)} · 결산일 {cdate} · 지적 {len(items)}건"))
            .replace("__FOOT__", html.escape(f"closing-gap-check {VERSION} locate_source.py · {date.today():%Y-%m-%d} 생성 · "
                                             "행 번호는 원본 엑셀의 실제 행이며 금액·문구는 점검 결과를 그대로 옮겼습니다."))
            .replace("__DATA__", data))
    out.write_text(page, encoding="utf-8")
    print(f"[원본 위치] 지적 {len(items)}건 중 {linked}건을 원본 행에 연결, 빠진 줄 표시 {ghosts}건")
    print(f"저장: {out}")


if __name__ == "__main__":
    main()
