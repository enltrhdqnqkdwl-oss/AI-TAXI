"""여러 수임처 결산 순서 정하기(스킬 v4.7): 회사별 매출·이익·자료 준비 상태로 '어느 회사부터' 결산할지 표를 만든다.

왜 만들었나(2026-12-06): 클로브 피드백 — 실무에서는 매출과 이익이 큰 회사부터 결산한다.
상위 폴더에 회사별 폴더(장부 + 증빙)를 넣으면, 회사마다 check_ready.analyze()로 자료 준비 점검을 하고
매출(영업외 수익 제외) → 법인세비용차감전이익 순으로 줄 세운다. 장부는 읽기만 한다.

자료 상태
- 장부부터 확인: 결산월 전표 없음·차대 합계 다름 같은 장부 문제
- 자료 요청 먼저: 통장·카드·세금계산서·급여대장 등 증빙이 빠졌거나 기간이 덜 옴
- 점검 시작: 장부·증빙은 갖춰짐(고정자산 대장 같은 결산 자료는 따로 요청)

사용: python rank_companies.py 상위폴더 결산순서.xlsx [--info 수임처기본정보.xlsx] [--stage "결산 전"] [--sort 매출|이익]
수임처 기본정보 엑셀이 상위 폴더에 있으면(이름에 '수임처' 또는 '기본정보') 자동으로 쓴다.
"""
import argparse

import sys
import unicodedata
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from check_ready import analyze  # noqa: E402


def nfc(s):
    return unicodedata.normalize("NFC", str(s))


def find_companies(root):
    """장부(이름에 '분개장'이 있는 엑셀)가 든 폴더마다 한 회사로 본다. 장부가 상위 폴더에 바로 있으면 증빙 없이 한 회사."""
    out = []
    for f in sorted(Path(root).rglob("*.xls*"), key=lambda p: nfc(p)):
        if "분개장" in nfc(f.name) and not nfc(f.name).startswith("~$"):
            out.append((f, f.parent if f.parent != Path(root) else None))
    return out


def status_of(r):
    st = {x["구분"]: [] for x in r["항목"]}
    for x in r["항목"]:
        if x["상태"] != "준비됨" and x["항목"] != "결산 단계":   # 결산 단계는 자료가 아니라 입력값
            st[x["구분"]].append(x)
    if any(x["상태"] == "없음" for x in st.get("장부", [])):
        return "장부부터 확인", st
    if st.get("증빙"):
        return "자료 요청 먼저", st
    return "점검 시작", st


def main():
    ap = argparse.ArgumentParser(description="여러 수임처 결산 순서 정하기")
    ap.add_argument("root")
    ap.add_argument("out")
    ap.add_argument("--info", default=None)
    ap.add_argument("--stage", default=None)
    ap.add_argument("--sort", default="매출", choices=["매출", "이익"])
    a = ap.parse_args()
    root = Path(a.root)
    info = a.info
    if not info:
        cand = [f for f in root.glob("*.xls*") if any(w in nfc(f.name) for w in ("수임처", "기본정보"))]
        info = str(cand[0]) if cand else None
    rows, msgs = [], []
    comps = find_companies(root)
    if not comps:
        sys.exit("[자료 없음] 이름에 '분개장'이 있는 장부 엑셀을 찾지 못했습니다.")
    for led, ev in comps:
        try:
            r = analyze(str(led), str(ev) if ev else None, company_info=info, stage=a.stage)
        except SystemExit as e:
            rows.append({"회사": nfc(led.stem), "자료 상태": "장부부터 확인", "부족한 자료": f"장부를 읽지 못함: {e}"})
            continue
        stt, groups = status_of(r)
        lack = [f"{x['항목']}({x['근거'][:40]})" for g in ("장부", "증빙") for x in groups.get(g, [])]
        docs = [x["항목"] for x in groups.get("결산 자료", [])]
        rows.append({"회사": r["회사"], "결산일": r["결산일"], "매출": r["매출"], "법인세비용차감전이익": r["법인세비용차감전이익"],
                     "자료 상태": stt, "부족한 자료": " / ".join(lack) or "없음", "요청할 결산 자료": ", ".join(docs) or "없음",
                     "지적 수(장부만)": r["지적 수"], "먼저 볼 지적": ", ".join(r["먼저 볼 지적"])})
        if r["자료 요청 문구"]:
            msgs.append({"회사": r["회사"], "자료 요청 문구": r["자료 요청 문구"]})
    key = "매출" if a.sort == "매출" else "법인세비용차감전이익"
    other = "법인세비용차감전이익" if key == "매출" else "매출"
    rows.sort(key=lambda x: (-(x.get(key) if x.get(key) is not None else -1e18), -(x.get(other) if x.get(other) is not None else -1e18)))
    for i, x in enumerate(rows, 1):
        x["순서"] = i
    cols = ["순서", "회사", "결산일", "매출", "법인세비용차감전이익", "자료 상태", "부족한 자료", "요청할 결산 자료", "지적 수(장부만)", "먼저 볼 지적"]
    df = pd.DataFrame(rows)[[c for c in cols if c in pd.DataFrame(rows).columns]]
    outp = Path(a.out)
    if outp.exists():
        sys.exit(f"[저장 거부] 같은 이름 파일이 있습니다: {outp} — 버전을 올려 다시 실행하세요.")
    with pd.ExcelWriter(outp) as xw:
        df.to_excel(xw, sheet_name="결산 순서", index=False)
        pd.DataFrame(msgs or [{"회사": "", "자료 요청 문구": "요청할 자료 없음"}]).to_excel(xw, sheet_name="자료 요청 문구", index=False)
        pd.DataFrame([{"항목": "정렬 기준", "내용": f"{key} 큰 순 → {other} 큰 순"},
                      {"항목": "매출", "내용": "수익 계정 합계에서 이자·잡이익·처분이익·환산이익 같은 영업외 수익을 뺀 금액(장부 기준)"},
                      {"항목": "자료 상태", "내용": "장부부터 확인 → 장부 문제 / 자료 요청 먼저 → 증빙이 빠짐 / 점검 시작 → 장부·증빙 갖춰짐(결산 자료는 따로 요청)"},
                      {"항목": "지적 수(장부만)", "내용": "증빙 대조 없이 장부 규칙만 돌린 후보 수 — 회사 크기를 가늠하는 참고값"}]).to_excel(xw, sheet_name="읽는 법", index=False)
        for ws in xw.sheets.values():
            for colc in ws.columns:
                ws.column_dimensions[colc[0].column_letter].width = min(60, max(10, max(len(str(c.value or "")) for c in colc) * 1.6))
    print(f"[결산 순서] {len(rows)}개 회사 — {key} 큰 순 · 저장: {outp}")
    for x in rows:
        sales = f"{x['매출']:,}" if x.get("매출") is not None else "-"
        profit = f"{x['법인세비용차감전이익']:,}" if x.get("법인세비용차감전이익") is not None else "-"
        print(f"  {x['순서']}. {x['회사']} | 매출 {sales} | 이익 {profit} | {x['자료 상태']} | 부족: {x.get('부족한 자료', '')[:60]} | 결산 자료 요청: {x.get('요청할 결산 자료', '')}")


if __name__ == "__main__":
    main()
