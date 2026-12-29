"""
build_master_data.py
한국증시(KOSPI/KOSDAQ) 전 종목의 기본 시세(시가총액, 현재가, 거래량, 거래대금) 및
9대 기간(1D, 3D, 1W, 2W, 1M, 3M, 6M, YTD, 1Y) 수익률을 병렬 수집하여
stock_master_data.csv 및 cache/stock_returns_YYYYMMDD.csv에 저장하는 엔진.
"""

import sys
try:
    import pkg_resources
except Exception:
    try:
        import setuptools.command
        import pkg_resources
    except Exception:
        import types
        pkg_mock = types.ModuleType("pkg_resources")
        pkg_mock.resource_filename = lambda *args, **kwargs: ""
        pkg_mock.resource_string = lambda *args, **kwargs: b""
        pkg_mock.Requirement = type("Requirement", (), {"parse": lambda s: s})
        pkg_mock.get_distribution = lambda *args, **kwargs: type("Dist", (), {"version": "1.0.0"})()
        sys.modules["pkg_resources"] = pkg_mock

import os
import json
import time
import sqlite3
import datetime
from concurrent.futures import ThreadPoolExecutor

import requests
import pandas as pd
import numpy as np

try:
    import FinanceDataReader as fdr
except Exception:
    fdr = None

if sys.stdout:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

from data_loader import (
    KST,
    CURRENT_DIR,
    CACHE_DIR,
    MASTER_FILE,
    META_FILE,
    RETURN_COLS,
    get_db_path,
    get_parquet_dirs,
    load_parquet_ohlcv,
    get_latest_business_date,
    is_krx_trading_day,
    fetch_kr_history_naver,
)


# 비상 폴백용 대표 우량주 리스트 (네트워크 완전 단절 시)
FALLBACK_BLUECHIPS = [
    ("005930", "삼성전자", "KOSPI"),
    ("000660", "SK하이닉스", "KOSPI"),
    ("373220", "LG에너지솔루션", "KOSPI"),
    ("207940", "삼성바이오로직스", "KOSPI"),
    ("005380", "현대차", "KOSPI"),
    ("000270", "기아", "KOSPI"),
    ("068270", "셀트리온", "KOSPI"),
    ("035420", "NAVER", "KOSPI"),
    ("035720", "카카오", "KOSPI"),
    ("105560", "KB금융", "KOSPI"),
    ("247540", "에코프로비엠", "KOSDAQ"),
    ("086520", "에코프로", "KOSDAQ"),
    ("196170", "알테오젠", "KOSDAQ"),
    ("028300", "HLB", "KOSDAQ"),
    ("277810", "레인보우로보틱스", "KOSDAQ"),
]


def _parse_naver_num(val) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def fetch_stock_universe_from_db() -> tuple:
    """1순위: 중앙 SQLite DB(krx_market_cache.db)에서 KOSPI/KOSDAQ 전 종목 시세 로드 (0.05초)."""
    db_path = get_db_path()
    if not db_path:
        return pd.DataFrame(), None
    try:
        conn = sqlite3.connect(db_path, timeout=3.0)
        c = conn.cursor()
        c.execute("SELECT MAX(date) FROM stock_daily_market;")
        row = c.fetchone()
        if not row or not row[0]:
            conn.close()
            return pd.DataFrame(), None
        latest_db_date = str(row[0])
        query = """
            SELECT ticker AS 종목코드, name AS 종목명, market AS 시장,
                   market_cap AS 시가총액, close AS 현재가,
                   trading_volume AS 거래량, trading_value AS 거래대금
            FROM stock_daily_market
            WHERE date = ?
              AND market IN ('KOSPI', 'KOSDAQ')
              AND close > 0
            ORDER BY market_cap DESC
        """
        df = pd.read_sql_query(query, conn, params=(latest_db_date,))
        conn.close()
        if not df.empty:
            df["종목코드"] = df["종목코드"].astype(str).str.strip().str.zfill(6)
            d_fmt = f"{latest_db_date[:4]}-{latest_db_date[4:6]}-{latest_db_date[6:]}" if len(latest_db_date) == 8 else latest_db_date
            print(f"[Universe] 중앙 SQLite DB 로드 성공: {len(df):,}개 종목 (기준일: {d_fmt})")
            return df, d_fmt
    except Exception as e:
        print(f"[Universe] 중앙 SQLite DB 로드 실패: {e}")
    return pd.DataFrame(), None


def fetch_stock_universe_from_naver(max_pages_per_market: int = 25) -> pd.DataFrame:
    """2순위: 네이버 증권 모바일 시가총액 API로 KOSPI/KOSDAQ 종목 리스트 수집 (해외 IP 차단 없음)."""
    headers = {"User-Agent": "Mozilla/5.0"}
    rows = []
    for market_code in ("KOSPI", "KOSDAQ"):
        for page in range(1, max_pages_per_market + 1):
            url = f"https://m.stock.naver.com/api/stocks/marketValue/{market_code}?page={page}&pageSize=100"
            try:
                r = requests.get(url, headers=headers, timeout=4.0)
                if r.status_code != 200:
                    break
                data = r.json()
                stocks = data.get("stocks", []) if isinstance(data, dict) else []
                if not stocks or not isinstance(stocks, list):
                    break
                for st_item in stocks:
                    if not isinstance(st_item, dict):
                        continue
                    code = str(st_item.get("itemCode", "")).strip().zfill(6)
                    name = str(st_item.get("stockName", "")).strip()
                    close_p = _parse_naver_num(st_item.get("closePrice"))
                    # 네이버 marketValue는 '억 원' 단위 문자열 -> 원(KRW)으로 환산
                    mcap_eok = _parse_naver_num(st_item.get("marketValue"))
                    vol = _parse_naver_num(st_item.get("accumulatedTradingVolume"))
                    # 네이버 accumulatedTradingValue는 '백만 원' 단위 -> 원(KRW)으로 환산
                    tval_mil = _parse_naver_num(st_item.get("accumulatedTradingValue"))
                    if code and name and close_p > 0:
                        rows.append({
                            "종목코드": code,
                            "종목명": name,
                            "시장": market_code,
                            "시가총액": mcap_eok * 1e8,
                            "현재가": close_p,
                            "거래량": vol,
                            "거래대금": tval_mil * 1e6 if tval_mil > 0 else close_p * vol,
                        })
                if len(stocks) < 100:
                    break
            except Exception:
                break
    if rows:
        df = pd.DataFrame(rows).drop_duplicates(subset=["종목코드"], keep="first")
        df = df.sort_values("시가총액", ascending=False).reset_index(drop=True)
        print(f"[Universe] 네이버 금융 API 로드 성공: {len(df):,}개 종목")
        return df
    return pd.DataFrame()


def fetch_stock_universe_from_fdr() -> pd.DataFrame:
    """3순위: FinanceDataReader KRX 전체 종목 리스트."""
    if fdr is None:
        return pd.DataFrame()
    try:
        df = fdr.StockListing("KRX")
        if df is not None and not df.empty:
            df = df[df["Market"].isin(["KOSPI", "KOSDAQ", "KOSDAQ GLOBAL"])].copy()
            df["시장"] = df["Market"].apply(lambda m: "KOSDAQ" if "KOSDAQ" in str(m) else "KOSPI")
            out = pd.DataFrame({
                "종목코드": df["Code"].astype(str).str.strip().str.zfill(6),
                "종목명": df["Name"].astype(str).str.strip(),
                "시장": df["시장"],
                "시가총액": pd.to_numeric(df.get("Marcap", 0), errors="coerce").fillna(0.0),
                "현재가": pd.to_numeric(df.get("Close", 0), errors="coerce").fillna(0.0),
                "거래량": pd.to_numeric(df.get("Volume", 0), errors="coerce").fillna(0.0),
                "거래대금": pd.to_numeric(df.get("Amount", 0), errors="coerce").fillna(0.0),
            })
            out = out[out["현재가"] > 0].sort_values("시가총액", ascending=False).reset_index(drop=True)
            print(f"[Universe] FDR KRX 로드 성공: {len(out):,}개 종목")
            return out
    except Exception as e:
        print(f"[Universe] FDR 로드 실패: {e}")
    return pd.DataFrame()


def fetch_stock_universe() -> tuple:
    """다중 계층 폴백으로 한국증시 전 종목 유니버스를 수집합니다."""
    df_db, db_date = fetch_stock_universe_from_db()
    if not df_db.empty and len(df_db) >= 500:
        return df_db, "중앙 SQLite DB", db_date

    df_naver = fetch_stock_universe_from_naver()
    if not df_naver.empty and len(df_naver) >= 200:
        return df_naver, "네이버 증권 API", None

    df_fdr = fetch_stock_universe_from_fdr()
    if not df_fdr.empty and len(df_fdr) >= 200:
        return df_fdr, "FinanceDataReader", None

    # 최후 폴백: 내장 대표 우량주
    df_fb = pd.DataFrame([
        {
            "종목코드": c,
            "종목명": n,
            "시장": m,
            "시가총액": 10_000_000_000_000.0,
            "현재가": 0.0,
            "거래량": 0.0,
            "거래대금": 0.0,
        }
        for c, n, m in FALLBACK_BLUECHIPS
    ])
    return df_fb, "내장 기본 우량주", None


def compute_9period_returns(series_close: pd.Series) -> dict:
    """
    시계열 종가(pd.Series, DatetimeIndex 정렬 완료)로부터 9대 기간 수익률(%) 계산:
    1D, 3D, 1W, 2W, 1M, 3M, 6M, YTD, 1Y
    """
    empty_res = {c: np.nan for c in RETURN_COLS}
    if series_close is None or len(series_close) < 2:
        return empty_res

    s = series_close.dropna()
    n = len(s)
    if n < 2:
        return empty_res

    p_curr = float(s.iloc[-1])
    if p_curr <= 0:
        return empty_res

    def _ret(offset: int):
        if n >= offset + 1:
            p_past = float(s.iloc[-(offset + 1)])
            if p_past > 0:
                return round(((p_curr / p_past) - 1.0) * 100.0, 2)
        return np.nan

    # YTD: 직전 연도 마지막 거래일 종가 대비 수익률
    ytd_val = np.nan
    try:
        curr_year = s.index[-1].year
        prev_year_s = s[s.index.year < curr_year]
        if not prev_year_s.empty:
            p_prev_yr = float(prev_year_s.iloc[-1])
            if p_prev_yr > 0:
                ytd_val = round(((p_curr / p_prev_yr) - 1.0) * 100.0, 2)
        else:
            # 올해 신규 상장 종목은 연초 첫 거래일 기준
            p_first = float(s.iloc[0])
            if p_first > 0 and n >= 2:
                ytd_val = round(((p_curr / p_first) - 1.0) * 100.0, 2)
    except Exception:
        ytd_val = np.nan

    return {
        "1D(%)": _ret(1),
        "3D(%)": _ret(3),
        "1W(%)": _ret(5),
        "2W(%)": _ret(10),
        "3W(%)": _ret(15),
        "1M(%)": _ret(21),
        "3M(%)": _ret(63),
        "6M(%)": _ret(126),
        "YTD(%)": ytd_val,
        "1Y(%)": _ret(252),
    }


def _load_db_close_map(cutoff_yyyymmdd: str) -> dict:
    """중앙 SQLite DB(stock_daily_market)의 최근 일별 종가를 {code: Series(Date->Close)} 딕셔너리로 일괄 로드 (0.1초)."""
    db_path = get_db_path()
    if not db_path:
        return {}
    try:
        conn = sqlite3.connect(db_path, timeout=3.0)
        df = pd.read_sql_query(
            "SELECT date, ticker, close FROM stock_daily_market WHERE market IN ('KOSPI', 'KOSDAQ') AND date <= ? AND close > 0 ORDER BY date ASC",
            conn,
            params=(cutoff_yyyymmdd,),
        )
        conn.close()
        if df.empty:
            return {}
        df["ticker"] = df["ticker"].astype(str).str.strip().str.zfill(6)
        df["Date"] = pd.to_datetime(df["date"].astype(str), format="%Y%m%d", errors="coerce")
        df = df.dropna(subset=["Date"])
        close_map = {}
        for code, grp in df.groupby("ticker", sort=False):
            s = grp.set_index("Date")["close"].astype(float)
            close_map[code] = s[~s.index.duplicated(keep="last")]
        return close_map
    except Exception as e:
        print(f"[build_master_data] DB 일별 델타 맵 로드 실패: {e}", flush=True)
        return {}


def _fetch_single_stock_returns(row_dict: dict, cutoff_ts: pd.Timestamp, hist_dir: str = None, db_close_map: dict = None) -> tuple:
    """
    개별 종목의 9대 기간 수익률을 하이브리드로 계산합니다.
    - 1순위: 로컬/서버 historical/{code}.parquet + 중앙 DB 델타 병합 (네트워크 0회, ~1ms)
    - 2순위: Parquet 미보유 종목은 네이버 fchart 일봉 조회
    반환값: (result_dict, used_parquet_bool)
    """
    code = row_dict["종목코드"]
    res = dict(row_dict)

    # 1순위: Parquet + DB 델타 하이브리드
    if hist_dir:
        df_pq = load_parquet_ohlcv(code, hist_dir=hist_dir)
        if df_pq is not None and not df_pq.empty and "Close" in df_pq.columns:
            s_close = df_pq["Close"].astype(float)
            s_close = s_close[s_close.index <= cutoff_ts]
            if db_close_map and code in db_close_map:
                s_db = db_close_map[code]
                if not s_close.empty:
                    s_db_new = s_db[(s_db.index > s_close.index[-1]) & (s_db.index <= cutoff_ts)]
                    if not s_db_new.empty:
                        s_close = pd.concat([s_close, s_db_new]).sort_index()
                else:
                    s_close = s_db[s_db.index <= cutoff_ts]
            # Parquet + DB 합산 후에도 최신 마감일과 갭이 있으면 네이버 최근 15일만 경량 보완
            if not s_close.empty and s_close.index[-1] < cutoff_ts:
                df_rec = fetch_kr_history_naver(code, count=15, timeout=3.0)
                if df_rec is not None and not df_rec.empty:
                    s_rec = df_rec["Close"][df_rec.index <= cutoff_ts]
                    if not s_rec.empty:
                        s_close = pd.concat([s_close, s_rec]).sort_index()
                        s_close = s_close[~s_close.index.duplicated(keep="last")]
            if len(s_close) >= 2:
                res.update(compute_9period_returns(s_close))
                if not res.get("현재가") or res["현재가"] <= 0:
                    res["현재가"] = float(s_close.iloc[-1])
                return res, True

    # 2순위: Parquet 미보유 종목 -> 네이버 fchart 조회
    df_h = fetch_kr_history_naver(code, count=300, timeout=4.0)
    if df_h is not None and not df_h.empty:
        df_closed = df_h[df_h.index <= cutoff_ts]
        if len(df_closed) >= 2:
            df_h = df_closed

        rets = compute_9period_returns(df_h["Close"])
        res.update(rets)

        latest_close = float(df_h["Close"].iloc[-1])
        latest_vol = float(df_h["Volume"].iloc[-1]) if "Volume" in df_h.columns else 0.0
        if not res.get("현재가") or res["현재가"] <= 0:
            res["현재가"] = latest_close
        if not res.get("거래량") or res["거래량"] <= 0:
            res["거래량"] = latest_vol
        if not res.get("거래대금") or res["거래대금"] <= 0:
            res["거래대금"] = latest_close * latest_vol
    else:
        for c in RETURN_COLS:
            res[c] = np.nan
    return res, False


def _compute_short_returns_from_db(df_uni: pd.DataFrame) -> pd.DataFrame:
    """중앙 SQLite DB의 최근 일별 종가로부터 전 종목의 단기 수익률(1D, 3D, 1W, 2W)을 0.2초 내 일괄 보완."""
    db_path = get_db_path()
    if not db_path or df_uni.empty:
        return df_uni
    try:
        conn = sqlite3.connect(db_path, timeout=3.0)
        df_hist = pd.read_sql_query(
            "SELECT date, ticker, close FROM stock_daily_market WHERE market IN ('KOSPI', 'KOSDAQ') AND close > 0 ORDER BY date ASC",
            conn,
        )
        conn.close()
        if df_hist.empty:
            return df_uni
        df_hist["ticker"] = df_hist["ticker"].astype(str).str.strip().str.zfill(6)
        piv = df_hist.pivot_table(index="date", columns="ticker", values="close", aggfunc="last").sort_index()
        if len(piv) < 2:
            return df_uni
        latest = piv.iloc[-1]
        short_map = {}
        for col_name, offset in [("1D(%)", 1), ("3D(%)", 3), ("1W(%)", 5), ("2W(%)", 10), ("3W(%)", 15)]:
            if len(piv) >= offset + 1:
                past = piv.iloc[-(offset + 1)]
                ret = ((latest / past) - 1.0) * 100.0
                short_map[col_name] = ret.round(2).to_dict()
        df_out = df_uni.copy()
        for col_name, rdict in short_map.items():
            mapped = df_out["종목코드"].map(rdict)
            if col_name not in df_out.columns:
                df_out[col_name] = mapped
            else:
                df_out[col_name] = df_out[col_name].fillna(mapped)
        return df_out
    except Exception as e:
        print(f"[build_master_data] DB 단기 수익률 보완 실패: {e}", flush=True)
        return df_uni


def main(top_n: int = None, target_date: str = None, max_workers: int = 40) -> bool:
    """
    한국증시 종목별 9대 기간 수익률 마스터 데이터를 구축합니다.
    - top_n: None이면 전 종목(KOSPI+KOSDAQ), 정수면 시가총액 상위 top_n개만 고속 갱신 후 나머지 종목과 병합
    """
    t0 = time.time()
    if not target_date:
        target_date = get_latest_business_date()

    df_uni, source_name, db_date = fetch_stock_universe()
    if df_uni.empty:
        print("[build_master_data] 종목 유니버스 수집 실패.", flush=True)
        return False

    effective_date = target_date
    cutoff_ts = pd.Timestamp(effective_date)
    hist_dir = get_parquet_dirs().get("historical")
    db_close_map = _load_db_close_map(effective_date.replace("-", "")) if hist_dir else {}

    df_target = df_uni.head(top_n).copy() if (top_n and top_n > 0) else df_uni.copy()
    pq_tag = f"Parquet({hist_dir}) + DB 델타 하이브리드" if hist_dir else "네이버 fchart"
    print(f"[build_master_data] 총 {len(df_target):,}개 종목 9대 기간 수익률 수집 시작 (기준일: {effective_date}, 방식: {pq_tag})...", flush=True)

    records = df_target.to_dict("records")
    enriched = []
    pq_hit_cnt = 0
    with ThreadPoolExecutor(max_workers=min(max_workers, max(len(records), 1))) as executor:
        futures = [
            executor.submit(_fetch_single_stock_returns, rec, cutoff_ts, hist_dir, db_close_map)
            for rec in records
        ]
        for idx, fut in enumerate(futures, 1):
            try:
                rec_out, used_pq = fut.result()
                enriched.append(rec_out)
                if used_pq:
                    pq_hit_cnt += 1
            except Exception:
                pass
            if idx % 200 == 0 or idx == len(records):
                print(f"  - 진행률: {idx:,} / {len(records):,} (Parquet 히트: {pq_hit_cnt:,}) [{time.time() - t0:.1f}s]", flush=True)

    df_new = pd.DataFrame(enriched)
    if df_new.empty:
        print("[build_master_data] 수익률 계산 결과가 비어 있습니다.", flush=True)
        return False

    # 부분 갱신(top_n 지정)인 경우: 기존 마스터 + DB 전체 유니버스(단기 수익률 보완)와 병합하여 전체 시장 커버
    if top_n:
        updated_codes = set(df_new["종목코드"].astype(str))
        df_rest_list = []
        if os.path.exists(MASTER_FILE):
            try:
                df_old = pd.read_csv(MASTER_FILE, dtype={"종목코드": str}, encoding="utf-8-sig")
                if not df_old.empty:
                    df_old["종목코드"] = df_old["종목코드"].astype(str).str.strip().str.zfill(6)
                    df_old_rest = df_old[~df_old["종목코드"].isin(updated_codes)]
                    if not df_old_rest.empty:
                        df_rest_list.append(df_old_rest)
                        updated_codes.update(df_old_rest["종목코드"])
            except Exception:
                pass
        df_uni_rem = df_uni[~df_uni["종목코드"].isin(updated_codes)].copy()
        if not df_uni_rem.empty:
            for c in RETURN_COLS:
                df_uni_rem[c] = np.nan
            df_uni_rem = _compute_short_returns_from_db(df_uni_rem)
            df_rest_list.append(df_uni_rem)
        if df_rest_list:
            df_new = pd.concat([df_new] + df_rest_list, ignore_index=True)

    # 시가총액 내림차순 정렬 및 컬럼 순서 표준화
    ordered_cols = ["종목코드", "종목명", "시장", "시가총액", "현재가", "거래량", "거래대금"] + RETURN_COLS
    for c in ordered_cols:
        if c not in df_new.columns:
            df_new[c] = np.nan
    df_new = df_new[ordered_cols].sort_values("시가총액", ascending=False).reset_index(drop=True)

    # 마스터 파일 및 일별 캐시 파일 저장
    df_new.to_csv(MASTER_FILE, index=False, encoding="utf-8-sig")
    today_clean = effective_date.replace("-", "")
    cache_path = os.path.join(CACHE_DIR, f"stock_returns_{today_clean}.csv")
    df_new.to_csv(cache_path, index=False, encoding="utf-8-sig")

    meta = {
        "target_date": effective_date,
        "updated_at": datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S KST"),
        "source": f"{source_name} + Parquet({pq_hit_cnt:,}종목)" if pq_hit_cnt > 0 else source_name,
        "parquet_hits": int(pq_hit_cnt),
        "total_stocks": int(len(df_new)),
        "kospi_count": int((df_new["시장"] == "KOSPI").sum()),
        "kosdaq_count": int((df_new["시장"] == "KOSDAQ").sum()),
        "elapsed_sec": round(time.time() - t0, 1),
    }
    with open(META_FILE, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    print(f"[build_master_data] 완료! {len(df_new):,}개 종목 저장 ({time.time() - t0:.1f}초 소요)")
    return True


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="한국증시 종목별 9대 기간 수익률 마스터 데이터 구축")
    parser.add_argument("pos_top_n", nargs="?", type=int, default=None, help="시총 상위 N개만 갱신 (생략 시 전체)")
    parser.add_argument("--top", type=int, default=None, help="시총 상위 N개만 갱신")
    parser.add_argument("--workers", type=int, default=20, help="병렬 스레드 수 (기본 20)")
    parser.add_argument("--cron", action="store_true", help="크론 자동 배치 모드 (휴장일 자동 스킵)")
    args = parser.parse_args()

    now_kst = datetime.datetime.now(KST)
    print(f"\n========== [build_master_data] 시작: {now_kst.strftime('%Y-%m-%d %H:%M:%S KST')} ==========", flush=True)

    if args.cron and not is_krx_trading_day(now_kst.date()):
        print(f"[CRON] {now_kst.strftime('%Y-%m-%d')}은 한국거래소 휴장일이므로 수집을 건너뜁니다.", flush=True)
        sys.exit(0)

    eff_top_n = args.top if args.top is not None else args.pos_top_n
    ok = main(top_n=eff_top_n, max_workers=args.workers)
    sys.exit(0 if ok else 1)
