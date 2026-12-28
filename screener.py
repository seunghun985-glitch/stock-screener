#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
모멘텀 × 재무 상대점수 종목 스크리너
=====================================

시장(미국 / 한국)별로 종목을 모은 뒤
  ① 모멘텀 점수 : 중장기 추세(주봉 20주선·60주선, 26주·52주 수익률)
  ② 재무 점수   : 매출성장률, 매출총이익률, 판관비율, 총자산회전율
을 각각 0~100 백분위 상대점수로 만들고, 두 점수가 모두 상위권인 종목을 후보로 뽑는다.

사용 예:
    python screener.py --market US
    python screener.py --market KR --threshold 70
    python screener.py --market ALL --out 결과.xlsx
    python screener.py --universe-file 관심종목.csv     # 직접 만든 종목 리스트

데이터: yfinance(주가·재무), FinanceDataReader(한국 종목 리스트), 위키피디아(미국 지수 구성종목)
"""
from __future__ import annotations

import argparse
import io
import json
import math
import sys
import time
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")

# =============================================================================
# 설정 — 여기 숫자만 바꿔서 전략을 조정하면 된다
# =============================================================================
CONFIG = {
    "markets": {
        "US": {
            # SP500 / NDX(나스닥100) / NASDAQ_ALL(나스닥 전체, 3천여 개라 느림)
            "universes": ["SP500", "NDX"],
            "min_avg_traded_value": 20_000_000,   # 최근 12주 평균 일 거래대금 ($)
            "min_price": 5.0,
        },
        "KR": {
            "universes": ["KOSPI", "KOSDAQ"],
            "min_avg_traded_value": 1_000_000_000,  # 최근 12주 평균 일 거래대금 (원) = 10억
            "min_price": 1000,
        },
    },
    # ── 모멘텀 ──────────────────────────────────────────────
    "skip_weeks": 4,          # 최근 4주는 수익률 계산에서 제외(단기 되돌림 노이즈 제거)
    "momentum_weights": [     # (지표, 가중치, 높을수록 좋은가)
        ("risk_adj_52w", 0.30, True),   # 52주 수익률(최근 4주 제외) ÷ 변동성
        ("ret_26w_ex4", 0.20, True),    # 26주 수익률(최근 4주 제외)
        ("ma20_vs_ma60", 0.20, True),   # 20주선이 60주선보다 얼마나 위에 있나
        ("ma60_slope_8w", 0.15, True),  # 60주선의 8주간 기울기
        ("near_52w_high", 0.15, True),  # 현재가 ÷ 52주 최고가
    ],
    "require_uptrend": True,  # 후보 조건에 '현재가 > 60주선 그리고 60주선 상승' 추가
    # ── 재무 ────────────────────────────────────────────────
    "financial_weights": [
        ("rev_growth", 0.30, True),      # 매출성장률 (전년 대비)
        ("gross_margin", 0.15, True),    # 매출총이익률 수준
        ("gm_change", 0.10, True),       # 매출총이익률 전년 대비 변화(%p)
        ("sga_ratio", 0.10, False),      # 판관비 ÷ 매출 (낮을수록 좋음)
        ("sga_change", 0.10, False),     # 판관비율 전년 대비 변화(%p) (낮을수록 좋음)
        ("asset_turnover", 0.25, True),  # 총자산회전율 (최근 4분기 매출 ÷ 평균 총자산)
    ],
    # 한국은 yfinance의 판관비가 일부만 잡히는 종목이 많아 판관비 지표 비중을 절반으로 낮춘다
    # (빠진 비중은 나머지 지표에 비례해서 돌아간다)
    "financial_weight_scale": {"KR": {"sga_ratio": 0.5, "sga_change": 0.5}},
    "sector_neutral_financial": True,  # 재무 지표는 같은 업종 안에서 상대평가
    "sector_neutral_momentum": False,  # 모멘텀은 시장 전체에서 상대평가
    "min_sector_size": 8,              # 업종 종목이 이보다 적으면 시장 전체 기준으로 평가
    "min_weight_coverage": 0.6,        # 가중치 60% 이상 데이터가 있어야 점수 부여
    "kr_exclude_industry": "보험|은행|증권|신탁",  # 한국에서 제외할 업종(정규식)
    # ── 후보 선정 ───────────────────────────────────────────
    "threshold_pct": 70,       # 모멘텀·재무 둘 다 이 백분위 이상 (= 상위 30%)
    "combine_weight_momentum": 0.5,  # 최종 정렬용 합산 점수에서 모멘텀 비중
    # ── 실행 ────────────────────────────────────────────────
    "price_years": 2,
    "fund_workers": 6,
    "fund_cache_days": 7,      # 재무 데이터는 7일 동안 캐시 재사용
    "cache_dir": "cache",
}

# 결과 엑셀 한글 열 이름
COLUMN_LABELS = {
    "ticker": "티커", "name": "종목명", "market": "시장", "index_name": "지수", "sector": "업종",
    "combined": "합산점수", "mom_pct": "모멘텀 백분위", "fin_pct": "재무 백분위",
    "mom_score": "모멘텀 점수", "fin_score": "재무 점수", "quadrant": "구분", "trend_ok": "추세 통과",
    "price": "현재가", "ret_52w_ex4": "52주수익률(최근4주제외)", "ret_26w_ex4": "26주수익률(최근4주제외)",
    "vol_52w": "52주 변동성", "risk_adj_52w": "위험조정 52주수익률",
    "ma20": "20주선", "ma60": "60주선", "price_vs_ma20": "현재가/20주선", "price_vs_ma60": "현재가/60주선",
    "ma20_vs_ma60": "20주선/60주선", "ma60_slope_8w": "60주선 8주 기울기", "near_52w_high": "52주고가 대비",
    "avg_traded_value": "평균 일거래대금",
    "rev_growth": "매출성장률", "gross_margin": "매출총이익률", "gm_change": "GPM 변화(%p)",
    "sga_ratio": "판관비율", "sga_change": "판관비율 변화(%p)", "asset_turnover": "총자산회전율",
    "rev_ttm": "최근4분기 매출", "fin_period": "최근 재무기준일", "fin_basis": "재무 기준",
}
PCT_COLS = {"ret_52w_ex4", "ret_26w_ex4", "vol_52w", "price_vs_ma20", "price_vs_ma60", "ma20_vs_ma60",
            "ma60_slope_8w", "near_52w_high", "rev_growth", "gross_margin", "gm_change",
            "sga_ratio", "sga_change"}


def log(msg: str) -> None:
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


def chunks(seq, n):
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


# =============================================================================
# 1. 종목 리스트
# =============================================================================
def _read_html_tables(url: str) -> list[pd.DataFrame]:
    import requests
    html = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=30).text
    return pd.read_html(io.StringIO(html))


def _find_col(df: pd.DataFrame, *keys: str):
    for c in df.columns:
        if any(k.lower() in str(c).lower() for k in keys):
            return c
    return None


NDX_ASOF = "2026-11"
NDX_BUILTIN = {"Technology": "ADBE AMD GOOGL GOOG ADI AAPL AMAT APP ARM ASML ALAB ADSK AVGO CDNS CRWV CRWD DDOG DASH FTNT INTC INTU KLAC LRCX LITE MRVL META MCHP MU MSFT MSTR MPWR NBIS NVDA NXPI PLTR PANW PDD QCOM ROP SNDK STX SHOP SNPS TER TXN TRI WDC WDAY",
               "Consumer Discretionary": "ABNB AMZN BKNG CPRT COST EA MAR MELI NFLX ORLY PCAR ROST SBUX TTWO TSLA WMT WBD",
               "Health Care": "ALNY AMGN DXCM GEHC GILD IDXX ISRG REGN VRTX",
               "Industrials": "ADP AXON CTAS CSX FAST FER HON ODFL PAYX PYPL RKLB",
               "Utilities": "AEP CEG EXC XEL", "Energy": "BKR FANG", "Telecommunications": "CSCO CMCSA TMUS",
               "Consumer Staples": "CCEP KDP KHC MDLZ MNST PEP", "Basic Materials": "LIN"}
_ICB2GICS = {"Technology": "Information Technology", "Telecommunications": "Communication Services",
             "Basic Materials": "Materials"}


def _pick_table(tables, min_rows: int, *ticker_keys: str):
    """티커 열이 있고 행이 min_rows 이상인 표 중 가장 큰 것. (표, 티커열) 반환."""
    best = None
    for tb in tables:
        if isinstance(tb.columns, pd.MultiIndex):
            tb.columns = [" ".join(str(x) for x in c if "Unnamed" not in str(x)) for c in tb.columns]
        tc = _find_col(tb, *ticker_keys)
        if tc is not None and len(tb) >= min_rows and (best is None or len(tb) > len(best[0])):
            best = (tb, tc)
    return best


def us_universe(universes: list[str]) -> pd.DataFrame:
    rows = []
    if "SP500" in universes:
        log("S&P 500 구성종목 가져오는 중…")
        tables = _read_html_tables("https://en.wikipedia.org/wiki/List_of_S%26P_500_companies")
        picked = _pick_table(tables, 400, "Symbol", "Ticker")
        if picked is None:
            raise RuntimeError("S&P 500 구성종목 표를 찾지 못했습니다(위키피디아 형식 변경).")
        t, tcol = picked
        sec = _find_col(t, "GICS Sector") or _find_col(t, "Sector")
        ncol = _find_col(t, "Security", "Company", "Name")
        for _, r in t.iterrows():
            rows.append({"ticker": str(r[tcol]).strip().replace(".", "-"),
                         "name": r[ncol] if ncol else "",
                         "sector": r[sec] if sec else None, "index_name": "S&P500"})
        log(f"  S&P 500 {len(t)}개")
    if "NDX" in universes:
        log("나스닥 100 구성종목 가져오는 중…")
        try:
            tables = _read_html_tables("https://en.wikipedia.org/wiki/Nasdaq-100")
            picked = _pick_table(tables, 90, "Ticker", "Symbol")
            if picked is None:
                raise ValueError("구성종목 표를 찾지 못함")
            t, tcol = picked
            scol = (_find_col(t, "GICS Sector") or _find_col(t, "Industry") or _find_col(t, "Sector"))
            ncol = _find_col(t, "Company", "Security", "Name")
            for _, r in t.iterrows():
                rows.append({"ticker": str(r[tcol]).strip().replace(".", "-"),
                             "name": r[ncol] if ncol else "",
                             "sector": _ICB2GICS.get(r[scol], r[scol]) if scol else None, "index_name": "NASDAQ100"})
            log(f"  나스닥 100 {len(t)}개")
        except Exception as e:
            log(f"  위키피디아 표를 못 읽음({e}) → 내장 목록({NDX_ASOF} 기준) 사용")
            for sec, ts in NDX_BUILTIN.items():
                for tk in ts.split():
                    rows.append({"ticker": tk, "name": "", "sector": _ICB2GICS.get(sec, sec),
                                 "index_name": "NASDAQ100"})
    if "NASDAQ_ALL" in universes:
        log("나스닥 전체 종목 가져오는 중…")
        import FinanceDataReader as fdr
        t = fdr.StockListing("NASDAQ")
        for _, r in t.iterrows():
            rows.append({"ticker": str(r["Symbol"]).replace(".", "-"), "name": r.get("Name", ""),
                         "sector": r.get("Industry", None), "index_name": "NASDAQ"})
    df = pd.DataFrame(rows)
    df = (df.groupby("ticker", as_index=False)
            .agg({"name": "first", "sector": "first", "index_name": lambda s: "/".join(sorted(set(s)))}))
    df["market"] = "US"
    return df


KR_LISTING_CACHE = ("https://raw.githubusercontent.com/FinanceData/fdr_krx_data_cache/HEAD/"
                    "data/listing/desc/{day}.csv")


def _kr_listing_cached(max_days: int = 14) -> pd.DataFrame:
    """FinanceDataReader 제작자가 매일 공개하는 KRX 종목 목록(KRX-DESC와 같은 열). 가장 최근 날짜를 쓴다."""
    import io
    import requests
    for i in range(max_days):
        day = (datetime.now() - pd.Timedelta(days=i)).strftime("%Y-%m-%d")
        res = requests.get(KR_LISTING_CACHE.format(day=day), timeout=30)
        if res.status_code == 404:
            continue
        res.raise_for_status()
        t = pd.read_csv(io.StringIO(res.content.decode("utf-8-sig")), dtype=str)
        log(f"  공개 목록 사용: {day} 기준 {len(t)}개")
        return t
    raise RuntimeError(f"최근 {max_days}일 안의 공개 목록이 없습니다")


def kr_universe(universes: list[str]) -> pd.DataFrame:
    import FinanceDataReader as fdr
    log("코스피·코스닥 종목 리스트 가져오는 중…")
    t = None
    try:
        t = fdr.StockListing("KRX-DESC")   # Code, Name, Market, Sector, Industry …
    except Exception as e:
        log(f"  KRX-DESC 실패({e}) → 공개 목록으로 재시도")
    if t is None or t.empty:
        try:
            t = _kr_listing_cached()
        except Exception as e:
            raise RuntimeError(
                "한국 종목 리스트를 가져오지 못했습니다. 잠시 후 다시 실행하거나, "
                "관심종목 CSV(UNIVERSE_FILE)로 실행해 주세요. 원인: " + str(e))
    t = t.rename(columns={"Symbol": "Code"})
    t["Market"] = t["Market"].astype(str).str.upper()
    t = t[t["Market"].str.startswith(tuple(universes))]
    t["Code"] = t["Code"].astype(str).str.zfill(6)
    t = t[t["Code"].str.endswith("0")]                         # 우선주 제외
    t = t[~t["Name"].astype(str).str.contains("스팩|리츠|SPAC|증권$", regex=True)]
    # 관리종목·투자주의환기종목 제외 (KRX-DESC의 Sector 열에 소속부/지정 상태가 들어 있음)
    if "Sector" in t.columns:
        flag = t["Sector"].astype(str).str.contains("관리|투자주의|환기", regex=True)
        if flag.any():
            log(f"  관리·투자주의 종목 {int(flag.sum())}개 제외")
        t = t[~flag]
    # 실제 업종은 Industry 열 (Sector 열은 코스닥 소속부라 업종이 아님)
    sector_col = "Industry" if "Industry" in t.columns else None
    if sector_col:
        fin = t[sector_col].astype(str).str.contains(CONFIG.get("kr_exclude_industry", "보험|은행|증권|신탁"), regex=True)
        if fin.any():
            log(f"  보험·은행·증권 등 {int(fin.sum())}개 제외 (매출총이익 지표가 맞지 않음)")
        t = t[~fin]
    suffix = np.where(t["Market"].str.startswith("KOSPI"), ".KS", ".KQ")
    df = pd.DataFrame({
        "ticker": t["Code"] + suffix,
        "name": t["Name"].values,
        "sector": t[sector_col].values if sector_col else None,
        "index_name": np.where(t["Market"].str.startswith("KOSPI"), "KOSPI", "KOSDAQ"),
    })
    df["market"] = "KR"
    return df.drop_duplicates("ticker").reset_index(drop=True)


def file_universe(path: str) -> pd.DataFrame:
    """CSV: ticker[,name,sector,market]. market 생략 시 .KS/.KQ면 KR, 아니면 US."""
    df = pd.read_csv(path, dtype=str)
    df.columns = [c.strip().lower() for c in df.columns]
    for c in ("name", "sector", "market"):
        if c not in df.columns:
            df[c] = None
    df["market"] = df["market"].fillna(
        df["ticker"].str.upper().str.endswith((".KS", ".KQ")).map({True: "KR", False: "US"}))
    df["index_name"] = "사용자"
    return df[["ticker", "name", "sector", "index_name", "market"]]


# =============================================================================
# 2. 주가 → 모멘텀 지표
# =============================================================================
def fetch_weekly_prices(tickers: list[str], years: int) -> tuple[pd.DataFrame, pd.DataFrame]:
    import yfinance as yf
    closes, vols = [], []
    total = math.ceil(len(tickers) / 100)
    for i, chunk in enumerate(chunks(tickers, 100), 1):
        log(f"주가 다운로드 {i}/{total}")
        df = None
        for attempt in range(3):
            try:
                df = yf.download(chunk, period=f"{years}y", interval="1wk", auto_adjust=True,
                                 group_by="column", threads=True, progress=False)
                break
            except Exception as e:
                log(f"  재시도({attempt + 1}) {e}")
                time.sleep(5 * (attempt + 1))
        if df is None or df.empty:
            continue
        if isinstance(df.columns, pd.MultiIndex):
            closes.append(df["Close"]); vols.append(df["Volume"])
        else:
            closes.append(df[["Close"]].rename(columns={"Close": chunk[0]}))
            vols.append(df[["Volume"]].rename(columns={"Volume": chunk[0]}))
    close = pd.concat(closes, axis=1)
    vol = pd.concat(vols, axis=1)
    close = close.loc[:, ~close.columns.duplicated()].sort_index()
    vol = vol.loc[:, ~vol.columns.duplicated()].sort_index()
    return close, vol


def momentum_metrics(close: pd.DataFrame, volume: pd.DataFrame, skip: int) -> pd.DataFrame:
    out = {}
    for t in close.columns:
        s = close[t].dropna()
        s = s[s > 0]
        if len(s) < 70:            # 60주선 + 8주 기울기 계산에 필요한 최소 길이
            continue
        v = volume[t].reindex(s.index).fillna(0) if t in volume.columns else pd.Series(0, index=s.index)
        p = s.iloc[-1]
        ma20 = s.rolling(20).mean()
        ma60 = s.rolling(60).mean()
        base = s.iloc[-1 - skip]
        r52 = base / s.iloc[-1 - skip - 52] - 1 if len(s) > skip + 52 else np.nan
        r26 = base / s.iloc[-1 - skip - 26] - 1
        vol52 = np.log(s).diff().iloc[-52:].std() * np.sqrt(52)
        slope60 = ma60.iloc[-1] / ma60.iloc[-9] - 1
        out[t] = {
            "price": p,
            "ret_52w_ex4": r52,
            "ret_26w_ex4": r26,
            "vol_52w": vol52,
            "risk_adj_52w": r52 / vol52 if vol52 and vol52 > 0 else np.nan,
            "ma20": ma20.iloc[-1],
            "ma60": ma60.iloc[-1],
            "price_vs_ma20": p / ma20.iloc[-1] - 1,
            "price_vs_ma60": p / ma60.iloc[-1] - 1,
            "ma20_vs_ma60": ma20.iloc[-1] / ma60.iloc[-1] - 1,
            "ma60_slope_8w": slope60,
            "near_52w_high": p / s.iloc[-52:].max(),
            "avg_traded_value": float((s * v).iloc[-12:].mean() / 5),   # 주간 → 일평균
            "trend_ok": bool(p > ma60.iloc[-1] and slope60 > 0),
        }
    return pd.DataFrame.from_dict(out, orient="index")


# =============================================================================
# 3. 재무제표 → 재무 지표
# =============================================================================
REV = ["Total Revenue", "Operating Revenue", "Revenue"]
COGS = ["Cost Of Revenue", "Reconciled Cost Of Revenue"]
GP = ["Gross Profit"]
SGA = ["Selling General And Administration", "Selling General Administrative",
       "Selling General And Administrative Expense"]
ASSETS = ["Total Assets"]


def _row(df: pd.DataFrame | None, names: list[str]) -> pd.Series | None:
    if df is None or df.empty:
        return None
    for n in names:
        if n in df.index:
            s = pd.to_numeric(df.loc[n], errors="coerce")
            if isinstance(s, pd.DataFrame):
                s = s.iloc[0]
            s.index = pd.to_datetime(s.index)
            return s.sort_index(ascending=False)
    return None


def _statement_frame(inc: pd.DataFrame | None) -> pd.DataFrame:
    """최신순 정렬된 rev / gp / sga 표."""
    rev = _row(inc, REV)
    if rev is None:
        return pd.DataFrame()
    gp = _row(inc, GP)
    if gp is None or gp.isna().all():
        cogs = _row(inc, COGS)
        gp = rev - cogs if cogs is not None else pd.Series(np.nan, index=rev.index)
    sga = _row(inc, SGA)
    if sga is None:
        sga = pd.Series(np.nan, index=rev.index)
    f = pd.DataFrame({"rev": rev, "gp": gp, "sga": sga}).sort_index(ascending=False)
    return f[f["rev"].notna() & (f["rev"] > 0)]


def _ratio(a, b):
    return a / b if (b is not None and not pd.isna(b) and b != 0 and not pd.isna(a)) else np.nan


def _year_apart(d0, d1) -> bool:
    return 300 <= (d0 - d1).days <= 430


def compute_financials(q_inc, q_bal, a_inc, a_bal) -> dict:
    """분기 데이터 우선, 부족하면 연간 데이터로 대체."""
    res = {k: np.nan for k in ("rev_growth", "gross_margin", "gm_change", "sga_ratio",
                               "sga_change", "asset_turnover", "rev_ttm")}
    res.update(fin_period=None, fin_basis=None)
    q = _statement_frame(q_inc)
    a = _statement_frame(a_inc)
    nq = len(q)

    # 최근 4분기(TTM) 합계 — 있으면 수준 지표에 사용
    ttm = q.iloc[:4].sum(min_count=4) if nq >= 4 else None

    # 매출성장률
    if nq >= 8:
        res["rev_growth"] = q["rev"].iloc[:4].sum() / q["rev"].iloc[4:8].sum() - 1
        res["fin_basis"] = "분기 TTM"
    elif nq >= 5 and _year_apart(q.index[0], q.index[4]):
        res["rev_growth"] = q["rev"].iloc[0] / q["rev"].iloc[4] - 1
        res["fin_basis"] = "분기 YoY"
    elif len(a) >= 2:
        res["rev_growth"] = a["rev"].iloc[0] / a["rev"].iloc[1] - 1
        res["fin_basis"] = "연간"

    # 매출총이익률 / 판관비율 수준
    if ttm is not None:
        res["rev_ttm"] = ttm["rev"]
        res["gross_margin"] = _ratio(ttm["gp"], ttm["rev"])
        res["sga_ratio"] = _ratio(ttm["sga"], ttm["rev"])
        res["fin_period"] = q.index[0].strftime("%Y-%m-%d")
    elif len(a) >= 1:
        res["rev_ttm"] = a["rev"].iloc[0]
        res["gross_margin"] = _ratio(a["gp"].iloc[0], a["rev"].iloc[0])
        res["sga_ratio"] = _ratio(a["sga"].iloc[0], a["rev"].iloc[0])
        res["fin_period"] = a.index[0].strftime("%Y-%m-%d")

    # 변화량: 같은 분기 전년 대비, 없으면 연간 비교
    if nq >= 5 and _year_apart(q.index[0], q.index[4]):
        c0, c1 = q.iloc[0], q.iloc[4]
    elif len(a) >= 2:
        c0, c1 = a.iloc[0], a.iloc[1]
    else:
        c0 = c1 = None
    if c0 is not None:
        res["gm_change"] = _ratio(c0["gp"], c0["rev"]) - _ratio(c1["gp"], c1["rev"])
        res["sga_change"] = _ratio(c0["sga"], c0["rev"]) - _ratio(c1["sga"], c1["rev"])

    # 총자산회전율 = 최근 4분기 매출 ÷ 평균 총자산(최근 5개 분기말)
    qa = _row(q_bal, ASSETS)
    aa = _row(a_bal, ASSETS)
    if ttm is not None and qa is not None and qa.notna().sum() >= 2:
        res["asset_turnover"] = _ratio(ttm["rev"], qa.dropna().iloc[:5].mean())
    elif len(a) >= 1 and aa is not None and aa.notna().sum() >= 1:
        res["asset_turnover"] = _ratio(a["rev"].iloc[0], aa.dropna().iloc[:2].mean())
    return res


def _fund_cache_path(cache_dir: Path, ticker: str) -> Path:
    return cache_dir / "fund" / f"{ticker.replace('/', '_')}.json"


def fetch_fundamental_one(ticker: str, cache_dir: Path, cache_days: int, refresh: bool) -> dict:
    path = _fund_cache_path(cache_dir, ticker)
    if path.exists() and not refresh:
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            age = (datetime.now() - datetime.fromisoformat(data["_fetched"])).days
            if age < cache_days:
                return data["values"]
        except Exception:
            pass
    import yfinance as yf
    for attempt in range(3):
        try:
            tk = yf.Ticker(ticker)
            vals = compute_financials(tk.quarterly_income_stmt, tk.quarterly_balance_sheet,
                                      tk.income_stmt, tk.balance_sheet)
            vals = {k: (None if isinstance(v, float) and math.isnan(v) else v) for k, v in vals.items()}
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(json.dumps({"_fetched": datetime.now().isoformat(), "values": vals},
                                       ensure_ascii=False, default=float), encoding="utf-8")
            return vals
        except Exception as e:
            if "Rate" in type(e).__name__ or "429" in str(e):
                time.sleep(20 * (attempt + 1))
            else:
                time.sleep(2)
    return {}


def fetch_fundamentals(tickers: list[str], cfg: dict, refresh: bool) -> pd.DataFrame:
    cache_dir = Path(cfg["cache_dir"])
    rows, done = {}, 0
    with ThreadPoolExecutor(max_workers=cfg["fund_workers"]) as ex:
        futs = {ex.submit(fetch_fundamental_one, t, cache_dir, cfg["fund_cache_days"], refresh): t
                for t in tickers}
        for f in as_completed(futs):
            rows[futs[f]] = f.result() or {}
            done += 1
            if done % 50 == 0 or done == len(tickers):
                log(f"재무 데이터 {done}/{len(tickers)}")
    df = pd.DataFrame.from_dict(rows, orient="index")
    for c in ("rev_growth", "gross_margin", "gm_change", "sga_ratio", "sga_change",
              "asset_turnover", "rev_ttm"):
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


# =============================================================================
# 4. 상대점수
# =============================================================================
def pct_rank(df: pd.DataFrame, col: str, higher_better: bool,
             group: str | None = None, min_group: int = 8) -> pd.Series:
    """0~100 백분위. group이 주어지면 그 안에서 순위(작은 그룹은 전체 기준)."""
    overall = df[col].rank(pct=True, ascending=higher_better) * 100
    if group is None:
        return overall
    sizes = df.groupby(group)[col].transform("count")
    within = df.groupby(group)[col].rank(pct=True, ascending=higher_better) * 100
    return within.where(sizes >= min_group, overall)


def composite_score(df: pd.DataFrame, spec, group, min_group, min_cov) -> pd.Series:
    pcts, weights = {}, {}
    for col, w, hb in spec:
        if col in df.columns and df[col].notna().any():
            pcts[col] = pct_rank(df, col, hb, group, min_group)
            weights[col] = w
    if not pcts:
        return pd.Series(np.nan, index=df.index)
    P = pd.DataFrame(pcts)
    W = pd.Series(weights)
    avail = P.notna().mul(W, axis=1).sum(axis=1)
    score = P.fillna(0).mul(W, axis=1).sum(axis=1) / avail.replace(0, np.nan)
    total_w = sum(w for _, w, _ in spec)
    return score.where(avail >= min_cov * total_w)


def score_market(df: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    df = df.copy()
    df["sector"] = df["sector"].fillna("Unknown").astype(str)
    df["mom_score"] = composite_score(
        df, cfg["momentum_weights"], "sector" if cfg["sector_neutral_momentum"] else None,
        cfg["min_sector_size"], cfg["min_weight_coverage"])
    df["fin_score"] = composite_score(
        df, cfg["financial_weights"], "sector" if cfg["sector_neutral_financial"] else None,
        cfg["min_sector_size"], cfg["min_weight_coverage"])
    df["mom_pct"] = df["mom_score"].rank(pct=True) * 100
    df["fin_pct"] = df["fin_score"].rank(pct=True) * 100
    w = cfg["combine_weight_momentum"]
    df["combined"] = w * df["mom_pct"] + (1 - w) * df["fin_pct"]

    th = cfg["threshold_pct"]
    hi_m, hi_f = df["mom_pct"] >= th, df["fin_pct"] >= th
    df["quadrant"] = np.select(
        [hi_m & hi_f, hi_m & ~hi_f, ~hi_m & hi_f],
        ["★ 후보(둘 다 상위)", "모멘텀만 강함", "재무만 강함"], default="둘 다 약함")
    df.loc[df["mom_pct"].isna() | df["fin_pct"].isna(), "quadrant"] = "데이터 부족"
    cand = hi_m & hi_f
    if cfg["require_uptrend"]:
        cand &= df["trend_ok"].fillna(False).astype(bool)
        df.loc[hi_m & hi_f & ~cand, "quadrant"] = "둘 다 상위(추세 미통과)"
    df["candidate"] = cand
    return df.sort_values("combined", ascending=False)


# =============================================================================
# 5. 시장별 파이프라인
# =============================================================================
LAST_PX: dict[str, pd.DataFrame] = {}


def market_config(market: str, cfg: dict) -> dict:
    """시장별 재무 가중치 조정을 반영한 설정(가중치 합은 1로 맞춘다)."""
    scale = cfg.get("financial_weight_scale", {}).get(market)
    if not scale:
        return cfg
    spec = [(c, w * scale.get(c, 1.0), hb) for c, w, hb in cfg["financial_weights"]]
    total = sum(w for _, w, _ in spec)
    return {**cfg, "financial_weights": [(c, w / total, hb) for c, w, hb in spec]}


def run_market(market: str, universe: pd.DataFrame, cfg: dict, refresh: bool,
               limit: int | None = None) -> pd.DataFrame:
    mcfg = cfg["markets"].get(market, {"min_avg_traded_value": 0, "min_price": 0})
    uni = universe[universe["market"] == market].reset_index(drop=True)
    if limit:
        uni = uni.head(limit)
    log(f"[{market}] 대상 {len(uni)}개 종목")
    if uni.empty:
        return pd.DataFrame()

    close, vol = fetch_weekly_prices(uni["ticker"].tolist(), cfg["price_years"])
    LAST_PX[market] = close
    mom = momentum_metrics(close, vol, cfg["skip_weeks"])
    log(f"[{market}] 모멘텀 계산 완료 {len(mom)}개")

    liquid = mom[(mom["avg_traded_value"] >= mcfg["min_avg_traded_value"]) &
                 (mom["price"] >= mcfg["min_price"])]
    log(f"[{market}] 유동성 필터 통과 {len(liquid)}개 (일평균 거래대금 ≥ {mcfg['min_avg_traded_value']:,})")

    fin = fetch_fundamentals(liquid.index.tolist(), cfg, refresh)
    df = uni.set_index("ticker").join(liquid, how="inner").join(fin, how="left")
    df.index.name = "ticker"
    df = df.reset_index()
    scored = score_market(df, market_config(market, cfg))
    log(f"[{market}] 후보 {int(scored['candidate'].sum())}개")
    return scored


# =============================================================================
# 6. 엑셀 출력
# =============================================================================
CAND_COLS = ["ticker", "name", "index_name", "sector", "combined", "mom_pct", "fin_pct", "quadrant",
             "price", "ret_52w_ex4", "ret_26w_ex4", "price_vs_ma20", "price_vs_ma60", "ma20_vs_ma60",
             "ma60_slope_8w", "near_52w_high", "rev_growth", "gross_margin", "gm_change",
             "sga_ratio", "sga_change", "asset_turnover", "fin_period", "fin_basis"]
ALL_COLS = CAND_COLS[:8] + ["trend_ok", "mom_score", "fin_score"] + CAND_COLS[8:] + \
           ["vol_52w", "risk_adj_52w", "ma20", "ma60", "avg_traded_value", "rev_ttm"]


def _write_sheet(writer, df: pd.DataFrame, cols: list[str], sheet: str) -> None:
    from openpyxl.utils import get_column_letter
    cols = [c for c in cols if c in df.columns]
    out = df[cols].rename(columns=COLUMN_LABELS)
    out.to_excel(writer, sheet_name=sheet, index=False)
    ws = writer.sheets[sheet]
    ws.freeze_panes = "C2"
    for j, c in enumerate(cols, 1):
        letter = get_column_letter(j)
        ws.column_dimensions[letter].width = max(10, min(28, len(COLUMN_LABELS.get(c, c)) * 2 + 2))
        if c in PCT_COLS:
            fmt = "0.0%"
        elif c in ("combined", "mom_pct", "fin_pct", "mom_score", "fin_score"):
            fmt = "0.0"
        elif c in ("asset_turnover", "risk_adj_52w"):
            fmt = "0.00"
        elif c in ("price", "ma20", "ma60"):
            fmt = "#,##0.00"
        elif c in ("avg_traded_value", "rev_ttm"):
            fmt = "#,##0"
        else:
            continue
        for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
            row[0].number_format = fmt


def _write_guide(writer, cfg: dict, markets=()) -> None:
    lines = [("항목", "설명")]
    lines += [("모멘텀 점수", "아래 지표를 시장 전체에서 백분위로 바꾼 뒤 가중평균")]
    for c, w, hb in cfg["momentum_weights"]:
        lines.append((f"  {COLUMN_LABELS.get(c, c)}", f"가중치 {w:.0%} · {'높을수록' if hb else '낮을수록'} 좋음"))
    lines += [("재무 점수", "아래 지표를 " + ("같은 업종 안에서" if cfg["sector_neutral_financial"] else "시장 전체에서")
               + " 백분위로 바꾼 뒤 가중평균")]
    per = {m: market_config(m, cfg)["financial_weights"] for m in markets} or {"": cfg["financial_weights"]}
    for i, (c, _, hb) in enumerate(cfg["financial_weights"]):
        ws_ = " / ".join(f"{m} {spec[i][1]:.0%}".strip() for m, spec in per.items())
        lines.append((f"  {COLUMN_LABELS.get(c, c)}", f"가중치 {ws_} · {'높을수록' if hb else '낮을수록'} 좋음"))
    lines += [
        ("모멘텀/재무 백분위", "각 점수를 다시 시장 전체에서 0~100 백분위로 환산"),
        ("후보 조건", f"모멘텀·재무 백분위 모두 ≥ {cfg['threshold_pct']}"
                     + (" 그리고 현재가 > 60주선, 60주선 상승" if cfg["require_uptrend"] else "")),
        ("합산점수", f"모멘텀 백분위 × {cfg['combine_weight_momentum']:.0%} + 재무 백분위 × {1 - cfg['combine_weight_momentum']:.0%}"),
        ("최근 4주 제외", f"수익률은 최근 {cfg['skip_weeks']}주를 뺀 구간으로 계산(단기 되돌림 노이즈 제거)"),
        ("재무 기준", "분기 TTM(8분기 이상) > 분기 YoY(5분기) > 연간 순으로 가능한 데이터 사용"),
        ("실행 시각", datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    pd.DataFrame(lines[1:], columns=lines[0]).to_excel(writer, sheet_name="설명", index=False)
    ws = writer.sheets["설명"]
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 80


def write_excel(results: dict[str, pd.DataFrame], cfg: dict, path: str) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        for m, df in results.items():
            if df.empty:
                continue
            _write_sheet(w, df[df["candidate"]], CAND_COLS, f"{m}_후보")
            _write_sheet(w, df, ALL_COLS, f"{m}_전체")
        _write_guide(w, cfg, [m for m, d in results.items() if not d.empty])
    log(f"엑셀 저장: {path}")
    for m, df in results.items():
        if df.empty:
            continue
        jp = str(Path(path).with_suffix(".json")) if len(results) == 1 else str(Path(path).with_suffix("")) + f"_{m}.json"
        write_json(df, m, jp)


JSON_KEYS = {"ticker": "t", "name": "n", "index_name": "ix", "sector": "s", "combined": "c", "mom_pct": "m",
             "fin_pct": "f", "trend_ok": "tr", "price": "p", "ret_52w_ex4": "r52", "ret_26w_ex4": "r26",
             "price_vs_ma60": "p60", "ma20_vs_ma60": "m2060", "near_52w_high": "hi", "rev_growth": "g",
             "gross_margin": "gm", "gm_change": "gmc", "sga_ratio": "sga", "asset_turnover": "at",
             "fin_basis": "fb", "fin_period": "fp", "avg_traded_value": "tv", "risk_adj_52w": "ra",
             "ma60_slope_8w": "sl"}


def write_json(df: pd.DataFrame, market: str, path: str) -> None:
    """스크리너 화면 프로그램에 올리는 파일: 점수 + 종목별 주봉 종가(최근 2년)."""
    rows = []
    for rec in df[[c for c in JSON_KEYS if c in df.columns]].to_dict("records"):
        o = {}
        for k, v in rec.items():
            if v is None or (isinstance(v, float) and math.isnan(v)):
                continue
            if isinstance(v, (np.floating, float)):
                v = round(float(v), 4)
            elif isinstance(v, (np.bool_, bool)):
                v = bool(v)
            elif isinstance(v, np.integer):
                v = int(v)
            o[JSON_KEYS[k]] = v
        rows.append(o)
    px, dates = {}, []
    close = LAST_PX.get(market)
    if close is not None and not close.empty:
        tick = [t for t in df["ticker"] if t in close.columns]
        c = close[tick].iloc[-104:]
        dates = [d.strftime("%Y-%m-%d") for d in c.index]
        for t in tick:
            px[t] = [None if pd.isna(v) else float(f"{v:.4g}") for v in c[t].tolist()]
    out = {"market": market, "run": datetime.now().strftime("%Y-%m-%d %H:%M"), "rows": rows,
           "dates": dates, "px": px}
    Path(path).write_text(json.dumps(out, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    log(f"화면 프로그램용 파일 저장: {path} ({len(rows)}개 종목)")


def save_scatter(df: pd.DataFrame, market: str, cfg: dict, path: str) -> None:
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except ImportError:
        return
    d = df.dropna(subset=["mom_pct", "fin_pct"])
    if d.empty:
        return
    fig, ax = plt.subplots(figsize=(9, 8), dpi=120)
    other = d[~d["candidate"]]
    cand = d[d["candidate"]]
    ax.scatter(other["fin_pct"], other["mom_pct"], s=10, c="#b0b7c3", alpha=0.6, label="Others")
    ax.scatter(cand["fin_pct"], cand["mom_pct"], s=28, c="#d1495b", label="Candidates")
    for _, r in cand.head(25).iterrows():
        ax.annotate(str(r["ticker"]).split(".")[0], (r["fin_pct"], r["mom_pct"]), fontsize=7,
                    xytext=(3, 3), textcoords="offset points")
    th = cfg["threshold_pct"]
    ax.axhline(th, color="#555", lw=0.8, ls="--")
    ax.axvline(th, color="#555", lw=0.8, ls="--")
    ax.set_xlim(0, 101); ax.set_ylim(0, 101)
    ax.set_xlabel("Financial percentile"); ax.set_ylabel("Momentum percentile")
    ax.set_title(f"{market}: momentum vs financial ({len(cand)} candidates)")
    ax.legend(loc="lower left", fontsize=8)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)
    log(f"차트 저장: {path}")


# =============================================================================
# main
# =============================================================================
def main(argv=None):
    ap = argparse.ArgumentParser(description="모멘텀 × 재무 상대점수 스크리너")
    ap.add_argument("--market", default="ALL", choices=["US", "KR", "ALL"])
    ap.add_argument("--universe-file", help="직접 만든 종목 CSV (ticker,name,sector,market)")
    ap.add_argument("--threshold", type=float, help="후보 기준 백분위 (기본 70 = 상위 30%%)")
    ap.add_argument("--no-trend-filter", action="store_true", help="60주선 추세 조건 끄기")
    ap.add_argument("--refresh", action="store_true", help="재무 캐시 무시하고 새로 받기")
    ap.add_argument("--limit", type=int, help="시장별 앞쪽 N개 종목만 (빠른 테스트용)")
    ap.add_argument("--out", default=f"screen_{datetime.now():%Y%m%d}.xlsx")
    args = ap.parse_args(argv)

    cfg = dict(CONFIG)
    if args.threshold is not None:
        cfg["threshold_pct"] = args.threshold
    if args.no_trend_filter:
        cfg["require_uptrend"] = False

    markets = ["US", "KR"] if args.market == "ALL" else [args.market]
    if args.universe_file:
        universe = file_universe(args.universe_file)
        markets = [m for m in markets if m in set(universe["market"])]
    else:
        parts = []
        if "US" in markets:
            parts.append(us_universe(cfg["markets"]["US"]["universes"]))
        if "KR" in markets:
            parts.append(kr_universe(cfg["markets"]["KR"]["universes"]))
        universe = pd.concat(parts, ignore_index=True)

    results = {}
    for m in markets:
        results[m] = run_market(m, universe, cfg, args.refresh, args.limit)
        if not results[m].empty:
            save_scatter(results[m], m, cfg, str(Path(args.out).with_suffix("")) + f"_{m}.png")
    write_excel(results, cfg, args.out)

    for m, df in results.items():
        if df.empty:
            continue
        top = df[df["candidate"]].head(15)
        print(f"\n===== {m} 후보 상위 {len(top)} / 전체 후보 {int(df['candidate'].sum())} =====")
        if not top.empty:
            print(top[["ticker", "name", "sector", "combined", "mom_pct", "fin_pct"]]
                  .round(1).to_string(index=False))


if __name__ == "__main__":
    sys.exit(main())
