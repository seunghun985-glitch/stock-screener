"""매일 자동 실행용: 한 시장을 스크리닝해 results/ 에 저장한다.

    python daily.py KR

- results/latest/KR.xlsx, KR.json, KR.png  : 가장 최근 결과(덮어씀)
- results/prev/KR.json : 직전 실행일의 점수(화면에서 변화 비교용)
- results/history/KR/2026-12-23.csv        : 그날의 전체 점수(누적)
데이터가 평소보다 크게 부족하면 저장하지 않고 실패로 끝내 이전 결과를 지킨다.
"""
import json
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

import screener

MIN_SCORED = {"US": 350, "KR": 500}   # 두 점수가 모두 나온 종목이 이보다 적으면 저장하지 않음
HIST_COLS = ["ticker", "name", "sector", "combined", "mom_pct", "fin_pct", "candidate", "price"]


def keep_previous(latest: Path, prev: Path) -> None:
    """다른 날 실행된 최신 결과를 prev로 옮긴다. 같은 날 다시 돌리면 기존 prev를 유지한다."""
    if not latest.exists():
        return
    old = json.loads(latest.read_text(encoding="utf-8"))
    if old["run"][:10] == f"{datetime.now():%Y-%m-%d}":
        return
    prev.parent.mkdir(parents=True, exist_ok=True)
    slim = {k: old[k] for k in ("market", "run", "rows")}
    prev.write_text(json.dumps(slim, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")


def main(market: str) -> int:
    cfg = screener.CONFIG
    load = screener.us_universe if market == "US" else screener.kr_universe
    df = screener.run_market(market, load(cfg["markets"][market]["universes"]), cfg, False)
    scored = 0 if df.empty else int(df[["mom_pct", "fin_pct"]].notna().all(axis=1).sum())
    if scored < MIN_SCORED[market]:
        print(f"::error::{market} 점수가 나온 종목이 {scored}개뿐이라 저장하지 않습니다 "
              f"(최소 {MIN_SCORED[market]}개). 데이터 제공처 오류일 수 있습니다.")
        return 1

    latest, hist = Path("results/latest"), Path("results/history") / market
    latest.mkdir(parents=True, exist_ok=True)
    hist.mkdir(parents=True, exist_ok=True)
    keep_previous(latest / f"{market}.json", Path("results/prev") / f"{market}.json")
    with tempfile.TemporaryDirectory() as tmp:
        screener.write_excel({market: df}, cfg, f"{tmp}/{market}.xlsx")
        screener.save_scatter(df, market, cfg, f"{tmp}/{market}.png")
        for ext in ("xlsx", "json", "png"):
            shutil.copy(f"{tmp}/{market}.{ext}", latest / f"{market}.{ext}")
    df[HIST_COLS].round(2).to_csv(hist / f"{datetime.now():%Y-%m-%d}.csv", index=False, encoding="utf-8-sig")
    print(f"{market}: 점수 {scored}개, 후보 {int(df['candidate'].sum())}개 저장")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2 or sys.argv[1] not in MIN_SCORED:
        sys.exit("사용법: python daily.py US|KR")
    sys.exit(main(sys.argv[1]))
