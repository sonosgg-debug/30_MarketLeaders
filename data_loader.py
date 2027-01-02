"""
data_loader.py
한국증시(KOSPI/KOSDAQ) 종목별 수익률 비교 대시보드용 데이터 로더 모듈.
- 중앙 SQLite DB(krx_market_cache.db) / 네이버 금융 fchart API / FinanceDataReader 다중 폴백
- KST 타임존 및 KRX 휴장일 기반 최신 마감 영업일 산출
- 종목별 시계열 주가, 이동평균(20/60/120), 벤치마크(KOSPI/KOSDAQ) 비교, MDD 산출
- CSV(UTF-8 BOM) 및 서식 적용 엑셀(.xlsx) 다운로드 생성
"""

import sys
# Python 3.12+ 및 Streamlit Cloud 환경에서 pkg_resources 의존성 결함 방어용 Mock Shim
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
import io
import re
import json
import sqlite3
import threading
import importlib
import datetime
import xml.etree.ElementTree as et
from concurrent.futures import ThreadPoolExecutor

import requests
from requests.adapters import HTTPAdapter
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

_THREAD_LOCAL = threading.local()

def _get_http_session() -> requests.Session:
    sess = getattr(_THREAD_LOCAL, "session", None)
    if sess is None:
        sess = requests.Session()
        adapter = HTTPAdapter(pool_connections=16, pool_maxsize=16)
        sess.mount("https://", adapter)
        sess.mount("http://", adapter)
        sess.headers.update({"User-Agent": "Mozilla/5.0"})
        _THREAD_LOCAL.session = sess
    return sess

try:
    import FinanceDataReader as fdr
except Exception:
    fdr = None

KST = datetime.timezone(datetime.timedelta(hours=9))

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
CACHE_DIR = os.path.join(CURRENT_DIR, "cache")
os.makedirs(CACHE_DIR, exist_ok=True)
MASTER_FILE = os.path.join(CURRENT_DIR, "stock_master_data.csv")
META_FILE = os.path.join(CURRENT_DIR, "stock_master_meta.json")

RETURN_PERIODS = ["1D", "3D", "1W", "2W", "3W", "1M", "3M", "6M", "YTD", "1Y"]
RETURN_COLS = [f"{p}(%)" for p in RETURN_PERIODS]

# 한국거래소(KRX) 정규 휴장일 및 법정 공휴일 (2024~2027)
KRX_HOLIDAYS = {
    # 2024
    '20240101', '20240209', '20240212', '20240301', '20240410', '20240501', '20240506',
    '20240515', '20240606', '20240815', '20240916', '20240917', '20240918', '20241001',
    '20241003', '20241009', '20241225', '20241231',
    # 2025
    '20250101', '20250128', '20250129', '20250130', '20250303', '20250501', '20250505',
    '20250506', '20250606', '20250815', '20251003', '20251006', '20251007', '20251008',
    '20251009', '20251225', '20251231',
    # 2026
    '20260101', '20260216', '20260217', '20260218', '20260302', '20260501', '20260505',
    '20260525', '20260603', '20260606', '20260817', '20260924', '20260925', '20261005',
    '20261009', '20261225', '20261231',
    # 2027
    '20270101', '20270208', '20270209', '20270210', '20270301', '20270503', '20270505',
    '20270513', '20270607', '20270816', '20270914', '20270915', '20270916', '20271004',
    '20271011', '20271225', '20271231',
}

_CACHED_TRADING_DAYS = None


# ==========================================
# 1. 중앙 SQLite DB 및 KIS 토큰 상태 헬퍼
# ==========================================
def get_db_path():
    """로컬 및 오라클 서버 환경의 krx_market_cache.db 파일 경로를 탐색하여 반환합니다."""
    candidates = [
        os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "00 InvestingHub", "data", "krx_market_cache.db"),
        os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "00 Bookmarks", "data", "krx_market_cache.db"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "00 InvestingHub", "data", "krx_market_cache.db"),
        os.path.join("/home/ubuntu/apps", "data", "krx_market_cache.db"),
        r"D:\AI Investing\00 InvestingHub\data\krx_market_cache.db",
        r"D:\AI Investing\00 Bookmarks\data\krx_market_cache.db",
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None


def get_db_status():
    """중앙 SQLite DB 연결 상태 및 최신 수집 일자를 반환합니다."""
    db_path = get_db_path()
    if not db_path:
        return {"connected": False, "date": None, "path": None}
    try:
        conn = sqlite3.connect(db_path, timeout=3.0)
        c = conn.cursor()
        c.execute("SELECT MAX(date) FROM stock_daily_market;")
        row = c.fetchone()
        conn.close()
        if row and row[0]:
            d_str = str(row[0])
            d_fmt = f"{d_str[:4]}-{d_str[4:6]}-{d_str[6:]}" if len(d_str) == 8 else d_str
            return {"connected": True, "date": d_fmt, "path": db_path}
    except Exception as e:
        print(f"[data_loader] DB status error: {e}")
    return {"connected": False, "date": None, "path": db_path}


def get_kis_token_status():
    """로컬 및 서버의 KIS 공용 토큰 유효성을 확인합니다."""
    candidates = [
        os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "00 API Key", "kis_token.json"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "00 API Key", "kis_token.json"),
        os.path.join("/home/ubuntu/apps", "kis_token.json"),
        r"D:\AI Investing\00 API Key\kis_token.json",
    ]
    for p in candidates:
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    data = json.load(f)
                exp = data.get("expires_at")
                token = data.get("access_token")
                if token and exp and exp > datetime.datetime.now().timestamp():
                    exp_str = datetime.datetime.fromtimestamp(exp).strftime("%Y-%m-%d %H:%M")
                    return {"available": True, "expires_at_str": exp_str, "path": p}
            except Exception:
                pass
    return {"available": False, "expires_at_str": None, "path": None}


def get_parquet_dirs() -> dict:
    """로컬(99 InvestingwithAI) 및 오라클 서버(/home/ubuntu/apps/data)의 일봉·수급 Parquet 폴더 탐색."""
    parent_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    hist_candidates = [
        os.path.join(parent_dir, "99 InvestingwithAI", "data", "historical"),
        r"D:\AI Investing\99 InvestingwithAI\data\historical",
        "/home/ubuntu/apps/data/historical",
    ]
    flow_candidates = [
        os.path.join(parent_dir, "99 InvestingwithAI", "data", "investor_flow"),
        r"D:\AI Investing\99 InvestingwithAI\data\investor_flow",
        "/home/ubuntu/apps/data/investor_flow",
    ]
    hist_dir = next((p for p in hist_candidates if os.path.isdir(p)), None)
    flow_dir = next((p for p in flow_candidates if os.path.isdir(p)), None)
    return {"historical": hist_dir, "investor_flow": flow_dir}


def get_parquet_status() -> dict:
    """Parquet 일봉/수급 연동 상태 및 보유 종목 수를 반환합니다."""
    dirs = get_parquet_dirs()
    h_dir = dirs["historical"]
    f_dir = dirs["investor_flow"]
    h_cnt = sum(1 for f in os.listdir(h_dir) if f.endswith(".parquet")) if h_dir else 0
    f_cnt = sum(1 for f in os.listdir(f_dir) if f.endswith(".parquet")) if f_dir else 0
    return {
        "available": h_cnt > 0,
        "hist_count": h_cnt,
        "flow_count": f_cnt,
        "hist_dir": h_dir,
        "flow_dir": f_dir,
    }


def load_parquet_ohlcv(code: str, hist_dir: str = None) -> pd.DataFrame:
    """로컬/서버 historical/{code}.parquet 일봉 데이터를 고속 로드합니다."""
    if not hist_dir:
        hist_dir = get_parquet_dirs().get("historical")
    if not hist_dir:
        return pd.DataFrame()
    pq_path = os.path.join(hist_dir, f"{str(code).strip().zfill(6)}.parquet")
    if not os.path.exists(pq_path):
        return pd.DataFrame()
    try:
        df = pd.read_parquet(pq_path)
        if df is None or df.empty:
            return pd.DataFrame()
        if not isinstance(df.index, pd.DatetimeIndex):
            if "Date" in df.columns:
                df = df.set_index(pd.to_datetime(df["Date"]))
            else:
                df.index = pd.to_datetime(df.index)
        if df.index.tz is not None:
            df.index = df.index.tz_localize(None)
        df = df.sort_index()
        keep_cols = [c for c in ["Open", "High", "Low", "Close", "Volume"] if c in df.columns]
        return df[keep_cols][~df.index.duplicated(keep="last")]
    except Exception:
        return pd.DataFrame()


def load_db_stock_tail(code: str, after_date_yyyymmdd: str = None) -> pd.DataFrame:
    """중앙 SQLite DB(stock_daily_market)에서 특정 종목의 최신 일별 종가/거래량 델타를 로드합니다."""
    db_path = get_db_path()
    if not db_path:
        return pd.DataFrame()
    try:
        conn = sqlite3.connect(db_path, timeout=3.0)
        if after_date_yyyymmdd:
            q = "SELECT date, close, trading_volume FROM stock_daily_market WHERE ticker = ? AND date > ? AND close > 0 ORDER BY date ASC"
            df = pd.read_sql_query(q, conn, params=(str(code).zfill(6), after_date_yyyymmdd))
        else:
            q = "SELECT date, close, trading_volume FROM stock_daily_market WHERE ticker = ? AND close > 0 ORDER BY date ASC"
            df = pd.read_sql_query(q, conn, params=(str(code).zfill(6),))
        conn.close()
        if df.empty:
            return pd.DataFrame()
        df["Date"] = pd.to_datetime(df["date"].astype(str), format="%Y%m%d", errors="coerce")
        df = df.dropna(subset=["Date"]).set_index("Date").sort_index()
        out = pd.DataFrame({
            "Close": pd.to_numeric(df["close"], errors="coerce"),
            "Volume": pd.to_numeric(df["trading_volume"], errors="coerce").fillna(0.0),
        })
        return out.dropna(subset=["Close"])
    except Exception:
        return pd.DataFrame()


def load_investor_flow(code: str, months: int = 6, start_date: str = None, end_date: str = None, **kwargs) -> tuple:
    """
    investor_flow/{code}.parquet에서 투자자별 수급(외국인/기관/개인/연기금/사모) 로드.
    원본 단위(백만 원)를 억 원(/ 100.0)으로 변환하여 반환.
    start_date/end_date 지정 시 해당 구간으로 슬라이싱하여 누적 순매수 계산.
    반환값: (df_flow_eok, summary_dict)
    """
    f_dir = get_parquet_dirs().get("investor_flow")
    if not f_dir:
        return pd.DataFrame(), {}
    pq_path = os.path.join(f_dir, f"{str(code).strip().zfill(6)}.parquet")
    if not os.path.exists(pq_path):
        return pd.DataFrame(), {}
    try:
        df = pd.read_parquet(pq_path)
        if df is None or df.empty:
            return pd.DataFrame(), {}
        if not isinstance(df.index, pd.DatetimeIndex):
            df.index = pd.to_datetime(df.index)
        if df.index.tz is not None:
            df.index = df.index.tz_localize(None)
        df = df.sort_index()

        # 백만 원 -> 억 원 변환
        flow_cols = [c for c in ["frgn", "orgn", "ind", "penfnd", "samo"] if c in df.columns]
        df_eok = pd.DataFrame(index=df.index)
        for c in flow_cols:
            df_eok[c] = (pd.to_numeric(df[c], errors="coerce").fillna(0.0) / 100.0).round(2)

        # 최근 5일 / 20일 누적 순매수 요약 (전체 기준)
        tail5 = df_eok.tail(5)
        tail20 = df_eok.tail(20)
        summary = {
            "latest_date": df_eok.index[-1].strftime("%Y-%m-%d"),
            "frgn_5d": round(float(tail5["frgn"].sum()), 1) if "frgn" in tail5 else 0.0,
            "orgn_5d": round(float(tail5["orgn"].sum()), 1) if "orgn" in tail5 else 0.0,
            "ind_5d": round(float(tail5["ind"].sum()), 1) if "ind" in tail5 else 0.0,
            "frgn_20d": round(float(tail20["frgn"].sum()), 1) if "frgn" in tail20 else 0.0,
            "orgn_20d": round(float(tail20["orgn"].sum()), 1) if "orgn" in tail20 else 0.0,
            "penfnd_20d": round(float(tail20["penfnd"].sum()), 1) if "penfnd" in tail20 else 0.0,
            "samo_20d": round(float(tail20["samo"].sum()), 1) if "samo" in tail20 else 0.0,
        }

        if start_date and end_date:
            s_ts = pd.Timestamp(str(start_date))
            e_ts = pd.Timestamp(str(end_date))
            df_sliced = df_eok[(df_eok.index >= s_ts) & (df_eok.index <= e_ts)].copy()
        else:
            cutoff = pd.Timestamp((datetime.datetime.now(KST) - datetime.timedelta(days=int(months * 30.5))).strftime("%Y-%m-%d"))
            df_sliced = df_eok[df_eok.index >= cutoff].copy()
            if len(df_sliced) < 2:
                df_sliced = df_eok.tail(60).copy()

        if df_sliced.empty:
            return pd.DataFrame(), summary

        # 선택 기간 누적 순매수 계산
        for c in flow_cols:
            df_sliced[f"{c}_cum"] = df_sliced[c].cumsum().round(1)

        summary["period_frgn"] = round(float(df_sliced["frgn"].sum()), 1) if "frgn" in df_sliced else 0.0
        summary["period_orgn"] = round(float(df_sliced["orgn"].sum()), 1) if "orgn" in df_sliced else 0.0
        return df_sliced, summary
    except Exception as e:
        print(f"[data_loader] investor_flow {code} 로드 실패: {e}")
        return pd.DataFrame(), {}


def _load_db_range_map(start_yyyymmdd: str, end_yyyymmdd: str) -> dict:
    """중앙 SQLite DB(stock_daily_market)에서 지정 구간 일별 종가·거래대금 델타 맵 로드."""
    db_path = get_db_path()
    if not db_path:
        return {}
    try:
        conn = sqlite3.connect(db_path, timeout=3.0)
        df = pd.read_sql_query(
            "SELECT date, ticker, close, trading_volume, trading_value FROM stock_daily_market "
            "WHERE market IN ('KOSPI', 'KOSDAQ') AND date >= ? AND date <= ? AND close > 0 ORDER BY date ASC",
            conn,
            params=(start_yyyymmdd, end_yyyymmdd),
        )
        conn.close()
        if df.empty:
            return {}
        df["ticker"] = df["ticker"].astype(str).str.strip().str.zfill(6)
        df["Date"] = pd.to_datetime(df["date"].astype(str), format="%Y%m%d", errors="coerce")
        df = df.dropna(subset=["Date"])
        out = {}
        for code, grp in df.groupby("ticker", sort=False):
            g = grp.set_index("Date")[["close", "trading_volume", "trading_value"]].rename(
                columns={"close": "Close", "trading_volume": "Volume", "trading_value": "Amount"}
            )
            out[code] = g[~g.index.duplicated(keep="last")]
        return out
    except Exception:
        return {}


def compute_custom_period_returns(df_universe: pd.DataFrame, start_date: str, end_date: str, max_workers: int = 16, **kwargs) -> tuple:
    """
    사용자 지정 기간(start_date ~ end_date) 동안의 종목별 수익률·구간최고·구간MDD·일평균거래대금을
    Parquet 일봉 + 중앙 DB 델타 하이브리드로 고속 산출합니다 (~1.5~2.5초).
    반환값: (df_result, actual_start_str, actual_end_str, trading_days_cnt)
    """
    if df_universe is None or df_universe.empty:
        return pd.DataFrame(), start_date, end_date, 0

    s_ts = pd.Timestamp(str(start_date))
    e_ts = pd.Timestamp(str(end_date))
    if s_ts >= e_ts:
        return pd.DataFrame(), start_date, end_date, 0

    hist_dir = get_parquet_dirs().get("historical")
    db_map = _load_db_range_map(s_ts.strftime("%Y%m%d"), e_ts.strftime("%Y%m%d"))

    records = df_universe.to_dict("records")

    def _calc_one(rec):
        code = str(rec["종목코드"]).strip().zfill(6)
        df_s = load_parquet_ohlcv(code, hist_dir=hist_dir) if hist_dir else pd.DataFrame()
        if code in db_map:
            df_db = db_map[code]
            if df_s is not None and not df_s.empty:
                df_db_new = df_db[df_db.index > df_s.index[-1]]
                if not df_db_new.empty:
                    df_s = pd.concat([df_s, df_db_new], axis=0).sort_index()
            else:
                df_s = df_db

        if df_s is None or df_s.empty or "Close" not in df_s.columns:
            return None

        sub = df_s[(df_s.index >= s_ts) & (df_s.index <= e_ts)].dropna(subset=["Close"])
        if len(sub) < 2:
            return None

        closes = pd.to_numeric(sub["Close"], errors="coerce").dropna()
        if len(closes) < 2:
            return None

        p_start = float(closes.iloc[0])
        p_end = float(closes.iloc[-1])
        if p_start <= 0 or p_end <= 0:
            return None

        period_ret = round(((p_end / p_start) - 1.0) * 100.0, 2)
        peak_ret = round(((float(closes.max()) / p_start) - 1.0) * 100.0, 2)
        dd = ((closes - closes.cummax()) / closes.cummax()) * 100.0
        period_mdd = round(float(dd.min()), 2)

        # 구간 일평균 거래대금 (억 원)
        if "Amount" in sub.columns and sub["Amount"].notna().any():
            avg_tval_eok = round(float(pd.to_numeric(sub["Amount"], errors="coerce").dropna().mean()) / 1e8, 1)
        elif "Volume" in sub.columns:
            tval_s = pd.to_numeric(sub["Close"], errors="coerce") * pd.to_numeric(sub["Volume"], errors="coerce")
            avg_tval_eok = round(float(tval_s.dropna().mean()) / 1e8, 1)
        else:
            avg_tval_eok = float(rec.get("거래대금(억)", 0.0) or 0.0)

        out_rec = dict(rec)
        out_rec["시작가"] = round(p_start, 0)
        out_rec["종료가"] = round(p_end, 0)
        out_rec["지정기간(%)"] = period_ret
        out_rec["구간최고(%)"] = peak_ret
        out_rec["구간MDD(%)"] = period_mdd
        out_rec["일평균거래대금(억)"] = avg_tval_eok
        out_rec["_s_date"] = closes.index[0].strftime("%Y-%m-%d")
        out_rec["_e_date"] = closes.index[-1].strftime("%Y-%m-%d")
        out_rec["_n_days"] = int(len(closes))
        return out_rec

    results = []
    with ThreadPoolExecutor(max_workers=min(max_workers, max(len(records), 1))) as ex:
        for res in ex.map(_calc_one, records):
            if res is not None:
                results.append(res)

    if not results:
        return pd.DataFrame(), start_date, end_date, 0

    df_out = pd.DataFrame(results)
    actual_start = str(df_out["_s_date"].mode().iloc[0])
    actual_end = str(df_out["_e_date"].mode().iloc[0])
    trading_days = int(df_out["_n_days"].median())
    df_out = df_out.drop(columns=["_s_date", "_e_date", "_n_days"], errors="ignore")
    return df_out, actual_start, actual_end, trading_days


# ==========================================
# 2. KST 타임존 및 KRX 거래일 안전 판별
# ==========================================
def get_krx_trading_days(count: int = 120):
    """한국거래소(KRX) 실제 거래일 목록을 반환합니다."""
    global _CACHED_TRADING_DAYS
    if _CACHED_TRADING_DAYS is not None and len(_CACHED_TRADING_DAYS) >= count:
        return _CACHED_TRADING_DAYS

    days = []
    headers = {"User-Agent": "Mozilla/5.0"}
    pages_needed = (count + 59) // 60
    for page in range(1, pages_needed + 1):
        try:
            url = f"https://m.stock.naver.com/api/stock/005930/price?pageSize=60&page={page}"
            r = requests.get(url, headers=headers, timeout=3.0)
            if r.status_code == 200:
                items = r.json()
                if items and isinstance(items, list):
                    days.extend([
                        item["localTradedAt"].replace("-", "")
                        for item in items
                        if isinstance(item, dict) and "localTradedAt" in item
                    ])
                else:
                    break
        except Exception:
            break

    if days:
        _CACHED_TRADING_DAYS = sorted(list(set(days)))
        return _CACHED_TRADING_DAYS

    fallback_days = []
    now_kst = datetime.datetime.now(KST)
    d = now_kst
    for _ in range(count * 3):
        d_str = d.strftime("%Y%m%d")
        if d.weekday() < 5 and d_str not in KRX_HOLIDAYS:
            fallback_days.append(d_str)
            if len(fallback_days) >= count:
                break
        d -= datetime.timedelta(days=1)

    _CACHED_TRADING_DAYS = sorted(fallback_days)
    return _CACHED_TRADING_DAYS


def is_krx_trading_day(date_val) -> bool:
    """주어진 날짜(YYYYMMDD, YYYY-MM-DD, datetime.date)가 실제 KRX 개장 거래일인지 판별합니다."""
    if isinstance(date_val, (datetime.date, datetime.datetime)):
        clean_date = date_val.strftime("%Y%m%d")
    else:
        clean_date = str(date_val).replace("-", "").strip()[:8]
    try:
        dt = datetime.datetime.strptime(clean_date, "%Y%m%d")
        if dt.weekday() >= 5 or clean_date in KRX_HOLIDAYS:
            return False
        trading_days = get_krx_trading_days(120)
        if trading_days and clean_date <= trading_days[-1] and clean_date >= trading_days[0]:
            return clean_date in trading_days
        return True
    except Exception:
        return False


def is_krx_trading_hours() -> bool:
    """현재 시각(KST)이 한국 정규장 장중(평일 개장일 09:00 ~ 15:30)인지 판별합니다."""
    now_kst = datetime.datetime.now(KST)
    if not is_krx_trading_day(now_kst.date()):
        return False
    return (
        (now_kst.hour == 9 and now_kst.minute >= 0)
        or (9 < now_kst.hour < 15)
        or (now_kst.hour == 15 and now_kst.minute <= 30)
    )


def get_latest_business_date(target_date: str = None, market: str = "KRX", **kwargs) -> str:
    """
    한국거래소(KRX)의 가장 최근 거래 완료(종가 확정) 영업일 YYYY-MM-DD를 반환합니다.
    - 평일 개장일 15:45 KST 이후: 당일
    - 장전, 장중(15:45 이전), 새벽(00:00~08:59), 주말, 법정 공휴일: 직전 실제 개장 거래일
    """
    if "target_date" in kwargs:
        target_date = kwargs["target_date"]
    if "market" in kwargs:
        market = kwargs["market"]

    if target_date and any(m in str(target_date).upper() for m in ["KOSPI", "KOSDAQ", "KRX", "ALL", "ANY", "한국"]):
        market = target_date
        target_date = None

    now_kst = datetime.datetime.now(KST)
    today = now_kst.date()

    if target_date:
        if isinstance(target_date, datetime.date):
            dt = target_date
        else:
            clean = str(target_date).replace("-", "").strip()[:8]
            dt = datetime.datetime.strptime(clean, "%Y%m%d").date()
        for _ in range(60):
            if is_krx_trading_day(dt):
                return dt.strftime("%Y-%m-%d")
            dt -= datetime.timedelta(days=1)
        return today.strftime("%Y-%m-%d")

    # 오늘이 평일 개장일이고 15:45 이후면 오늘 종가 확정
    if now_kst.hour > 15 or (now_kst.hour == 15 and now_kst.minute >= 45):
        if is_krx_trading_day(today):
            return today.strftime("%Y-%m-%d")

    # 그 외(새벽, 장전, 장중, 주말, 공휴일): 직전 실제 개장 거래일로 역추적
    d = today - datetime.timedelta(days=1)
    for _ in range(60):
        if is_krx_trading_day(d):
            return d.strftime("%Y-%m-%d")
        d -= datetime.timedelta(days=1)

    return (today - datetime.timedelta(days=1)).strftime("%Y-%m-%d")


# ==========================================
# 3. 네이버 fchart 고속 시계열 수집 (주식 & 지수)
# ==========================================
def fetch_kr_history_naver(symbol: str, count: int = 300, timeout: float = 4.0) -> pd.DataFrame:
    """
    네이버 fchart API로 국내 주식(6자리 코드) 또는 지수('KOSPI', 'KOSDAQ')의 일별 OHLCV 시계열 수집.
    해외 IP 차단 없음, 수정주가(분할/증자 반영) 공식 종가 제공.
    """
    sym = str(symbol).strip()
    if sym.isdigit():
        sym = sym.zfill(6)
    url = f"https://fchart.stock.naver.com/sise.nhn?symbol={sym}&timeframe=day&count={count}&requestType=0"
    try:
        r = _get_http_session().get(url, timeout=timeout)
        if r.status_code != 200 or not r.text:
            return pd.DataFrame()
        root = et.fromstring(r.text)
        rows = []
        for item in root.findall(".//item"):
            parts = item.get("data", "").split("|")
            if len(parts) >= 5:
                d_str = parts[0]
                if len(d_str) != 8:
                    continue
                d_fmt = f"{d_str[:4]}-{d_str[4:6]}-{d_str[6:]}"
                try:
                    close_val = float(parts[4])
                    if close_val <= 0:
                        continue
                    rows.append({
                        "Date": pd.to_datetime(d_fmt),
                        "Open": float(parts[1]) if parts[1] != "null" else close_val,
                        "High": float(parts[2]) if parts[2] != "null" else close_val,
                        "Low": float(parts[3]) if parts[3] != "null" else close_val,
                        "Close": close_val,
                        "Volume": float(parts[5]) if len(parts) > 5 and parts[5] != "null" else 0.0,
                    })
                except ValueError:
                    continue
        if rows:
            df = pd.DataFrame(rows).set_index("Date").sort_index()
            if df.index.tz is not None:
                df.index = df.index.tz_localize(None)
            return df[~df.index.duplicated(keep="last")]
    except Exception:
        pass
    return pd.DataFrame()


# ==========================================
# 4. 캐시 및 마스터 데이터 관리
# ==========================================
def get_master_meta() -> dict:
    if os.path.exists(META_FILE):
        try:
            with open(META_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def get_fallback_data_date() -> str:
    meta = get_master_meta()
    if meta.get("target_date"):
        return meta["target_date"]
    if os.path.exists(CACHE_DIR):
        files = sorted(
            [f for f in os.listdir(CACHE_DIR) if f.startswith("stock_returns_") and f.endswith(".csv")],
            reverse=True,
        )
        if files:
            dt_str = files[0].replace("stock_returns_", "").replace(".csv", "")
            if len(dt_str) == 8:
                return f"{dt_str[:4]}-{dt_str[4:6]}-{dt_str[6:8]}"
    if os.path.exists(MASTER_FILE):
        mtime = os.path.getmtime(MASTER_FILE)
        return datetime.datetime.fromtimestamp(mtime).strftime("%Y-%m-%d")
    return "이전"


def cleanup_old_caches(keep_count: int = 5):
    try:
        if not os.path.exists(CACHE_DIR):
            return
        files = sorted(
            [f for f in os.listdir(CACHE_DIR) if f.startswith("stock_returns_") and f.endswith(".csv")],
            reverse=True,
        )
        for old_f in files[keep_count:]:
            try:
                os.remove(os.path.join(CACHE_DIR, old_f))
            except Exception:
                pass
    except Exception:
        pass


def _normalize_stock_df(df: pd.DataFrame) -> pd.DataFrame:
    """로드된 종목 수익률 데이터프레임의 타입과 필수 컬럼을 정규화합니다."""
    if df is None or df.empty:
        return pd.DataFrame()
    df = df.copy()
    if "종목코드" in df.columns:
        df["종목코드"] = df["종목코드"].astype(str).str.strip().str.zfill(6)
    num_cols = ["시가총액", "현재가", "거래량", "거래대금"] + RETURN_COLS
    for c in num_cols:
        if c not in df.columns:
            df[c] = np.nan
        else:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    # 시가총액(억), 거래대금(억) 보조 컬럼 생성
    df["시가총액(억)"] = (df["시가총액"] / 1e8).round(1)
    df["거래대금(억)"] = (df["거래대금"] / 1e8).round(1)
    return df


def load_stock_data(force_refresh: bool = False, top_n: int = None, **kwargs):
    """
    한국증시 종목별 수익률 마스터 데이터를 로드합니다.
    - 1순위: 최신 마감 영업일 캐시 파일 (0.05초 즉시 반환)
    - 2순위: 일반 부팅 시(force_refresh=False) 번들 마스터 파일(stock_master_data.csv) 즉시 반환 (Zero Network Startup)
    - 3순위: 사용자가 '🔄 Update'를 눌렀거나 로컬 파일이 없는 경우 build_master_data 실행
    - 4순위: 수집 실패 시 기존 마스터 파일 또는 내장 우량주 폴백 반환
    반환값: (df_all, data_date_str, is_fallback, meta_dict)
    """
    target_date = get_latest_business_date()
    today_clean = target_date.replace("-", "")
    cache_path = os.path.join(CACHE_DIR, f"stock_returns_{today_clean}.csv")

    # 1. 최신 영업일 캐시 확인
    if not force_refresh and os.path.exists(cache_path):
        try:
            df = pd.read_csv(cache_path, dtype={"종목코드": str}, encoding="utf-8-sig")
            if not df.empty and len(df) >= 50:
                meta = get_master_meta()
                return _normalize_stock_df(df), target_date, False, meta
        except Exception as e:
            print(f"[data_loader] 당일 캐시 로드 오류: {e}")

    # 2. 일반 부팅 시 번들 마스터 파일 즉시 반환 (클라우드 무한로딩 방지)
    if not force_refresh and os.path.exists(MASTER_FILE):
        try:
            df = pd.read_csv(MASTER_FILE, dtype={"종목코드": str}, encoding="utf-8-sig")
            if not df.empty and len(df) >= 50:
                meta = get_master_meta()
                master_date = get_fallback_data_date()
                is_fallback = (master_date != target_date)
                if not is_fallback and not os.path.exists(cache_path):
                    try:
                        df.to_csv(cache_path, index=False, encoding="utf-8-sig")
                    except Exception:
                        pass
                return _normalize_stock_df(df), master_date, is_fallback, meta
        except Exception as e:
            print(f"[data_loader] 마스터 파일 로드 오류: {e}")

    # 3. 수동 업데이트(force_refresh=True) 또는 마스터 파일 부재 시 수집 엔진 실행
    try:
        import build_master_data
        importlib.reload(build_master_data)
        build_master_data.main(top_n=top_n, target_date=target_date)
    except Exception as e:
        print(f"[data_loader] 데이터 수집 중 오류: {e}")

    if os.path.exists(cache_path):
        try:
            df = pd.read_csv(cache_path, dtype={"종목코드": str}, encoding="utf-8-sig")
            if not df.empty:
                cleanup_old_caches(keep_count=5)
                meta = get_master_meta()
                return _normalize_stock_df(df), target_date, False, meta
        except Exception:
            pass

    # 4. 수집 실패 시 기존 마스터 파일 폴백
    if os.path.exists(MASTER_FILE):
        try:
            df = pd.read_csv(MASTER_FILE, dtype={"종목코드": str}, encoding="utf-8-sig")
            if not df.empty:
                return _normalize_stock_df(df), get_fallback_data_date(), True, get_master_meta()
        except Exception:
            pass

    return pd.DataFrame(), target_date, True, {}


# ==========================================
# 5. 개별 종목 시계열 및 벤치마크(KOSPI/KOSDAQ) 분석
# ==========================================
def load_stock_history(code: str, market: str = "KOSPI", months: int = 12, start_date: str = None, end_date: str = None, **kwargs):
    """
    선택된 개별 종목의 시계열 주가(종가, MA20/60/120, 거래량)와
    벤치마크 지수(KOSPI 또는 KOSDAQ) 비교 수익률 및 MDD 산출.
    start_date / end_date 지정 시 해당 기간으로 정확히 슬라이싱.
    (한국 주식은 yfinance 사용 절대 금지 -> Parquet+DB 하이브리드 1순위, 네이버 fchart 2순위, FDR 3순위)
    반환값: (df_history, df_benchmark, mdd_percent, summary_stats)
    """
    clean_code = str(code).strip().zfill(6)
    is_kosdaq = "KOSDAQ" in str(market).upper() or "코스닥" in str(market)
    bm_symbol = "KOSDAQ" if is_kosdaq else "KOSPI"
    bm_name = "코스닥 (KOSDAQ)" if is_kosdaq else "코스피 (KOSPI)"

    custom_range = bool(start_date and end_date)
    if custom_range:
        s_ts = pd.Timestamp(str(start_date))
        e_ts = pd.Timestamp(str(end_date))
        days_back_from_now = max((pd.Timestamp(datetime.datetime.now(KST).date()) - s_ts).days, 60)
        trading_days_needed = int(days_back_from_now * 0.75) + 160
        start_date_full = (s_ts - datetime.timedelta(days=210)).strftime("%Y-%m-%d")
        cutoff_date = s_ts
    else:
        e_ts = None
        trading_days_needed = int(months * 22) + 140
        start_date_full = (datetime.datetime.now(KST) - datetime.timedelta(days=int(months * 31 + 210))).strftime("%Y-%m-%d")
        cutoff_date = pd.Timestamp((datetime.datetime.now(KST) - datetime.timedelta(days=int(months * 30.5))).strftime("%Y-%m-%d"))

    # 1. 개별 종목 주가 수집 (1순위: Parquet + 중앙 DB 델타 하이브리드, 2순위: 네이버 fchart, 3순위: FDR)
    df_hist = load_parquet_ohlcv(clean_code)
    if df_hist is not None and not df_hist.empty:
        last_pq_date = df_hist.index[-1].strftime("%Y%m%d")
        df_delta = load_db_stock_tail(clean_code, after_date_yyyymmdd=last_pq_date)
        if not df_delta.empty:
            df_hist = pd.concat([df_hist, df_delta], axis=0)
            df_hist = df_hist[~df_hist.index.duplicated(keep="last")].sort_index()
        # DB 이후에도 최신 마감일과 갭이 있으면 네이버 최근 15일만 경량 보완
        expected_biz = pd.Timestamp(get_latest_business_date())
        if df_hist.index[-1] < expected_biz:
            df_recent = fetch_kr_history_naver(clean_code, count=15)
            if df_recent is not None and not df_recent.empty:
                df_recent = df_recent[df_recent.index <= expected_biz]
                if not df_recent.empty:
                    df_hist = pd.concat([df_hist, df_recent], axis=0)
                    df_hist = df_hist[~df_hist.index.duplicated(keep="last")].sort_index()

    if df_hist is None or df_hist.empty or len(df_hist) < 5:
        df_hist = fetch_kr_history_naver(clean_code, count=trading_days_needed)
    if (df_hist is None or df_hist.empty or len(df_hist) < 5) and fdr is not None:
        try:
            df_fdr = fdr.DataReader(clean_code, start_date_full)
            if df_fdr is not None and not df_fdr.empty:
                df_fdr = df_fdr.dropna(subset=["Close"])
                if df_fdr.index.tz is not None:
                    df_fdr.index = df_fdr.index.tz_localize(None)
                df_hist = df_fdr
        except Exception as e:
            print(f"[data_loader] FDR {clean_code} 로드 실패: {e}")

    # 2. 벤치마크 지수 수집 (1순위: 네이버 fchart 지수 API, 2순위: FDR)
    df_bm = fetch_kr_history_naver(bm_symbol, count=trading_days_needed)
    if (df_bm is None or df_bm.empty or len(df_bm) < 5) and fdr is not None:
        try:
            fdr_bm_code = "KQ11" if is_kosdaq else "KS11"
            df_bm_fdr = fdr.DataReader(fdr_bm_code, start_date_full)
            if df_bm_fdr is not None and not df_bm_fdr.empty:
                if df_bm_fdr.index.tz is not None:
                    df_bm_fdr.index = df_bm_fdr.index.tz_localize(None)
                df_bm = df_bm_fdr
        except Exception as e:
            print(f"[data_loader] 벤치마크 {bm_symbol} 로드 실패: {e}")

    summary_stats = {
        "high_52w": np.nan,
        "low_52w": np.nan,
        "high_diff": np.nan,
        "low_diff": np.nan,
        "mdd": 0.0,
        "current_price": 0.0,
        "bm_name": bm_name,
        "cum_return": 0.0,
        "bm_cum_return": 0.0,
        "ma20_above": None,
        "ma60_above": None,
    }

    if df_hist is not None and not df_hist.empty and len(df_hist) >= 2:
        df_hist = df_hist.copy()
        df_hist["종가"] = pd.to_numeric(df_hist["Close"], errors="coerce")
        df_hist["거래량"] = pd.to_numeric(df_hist["Volume"], errors="coerce").fillna(0.0)
        df_hist = df_hist.dropna(subset=["종가"])

        # 이동평균선 (전체 버퍼에서 먼저 계산 후 기간 슬라이싱)
        df_hist["MA20"] = df_hist["종가"].rolling(window=20).mean()
        df_hist["MA60"] = df_hist["종가"].rolling(window=60).mean()
        df_hist["MA120"] = df_hist["종가"].rolling(window=120).mean()

        # 52주(최근 252거래일) 고점/저점
        hist_1y = df_hist.tail(252)
        h52 = float(hist_1y["종가"].max())
        l52 = float(hist_1y["종가"].min())
        curr_p = float(df_hist["종가"].iloc[-1])
        summary_stats["high_52w"] = h52
        summary_stats["low_52w"] = l52
        summary_stats["high_diff"] = round(((curr_p / h52) - 1.0) * 100.0, 2) if h52 > 0 else 0.0
        summary_stats["low_diff"] = round(((curr_p / l52) - 1.0) * 100.0, 2) if l52 > 0 else 0.0
        summary_stats["current_price"] = curr_p
        if pd.notna(df_hist["MA20"].iloc[-1]):
            summary_stats["ma20_above"] = curr_p >= float(df_hist["MA20"].iloc[-1])
        if pd.notna(df_hist["MA60"].iloc[-1]):
            summary_stats["ma60_above"] = curr_p >= float(df_hist["MA60"].iloc[-1])

        # 선택 기간으로 슬라이싱
        if custom_range and e_ts is not None:
            df_sliced = df_hist[(df_hist.index >= cutoff_date) & (df_hist.index <= e_ts)].copy()
        else:
            df_sliced = df_hist[df_hist.index >= cutoff_date].copy()
        if len(df_sliced) >= 2:
            df_hist = df_sliced

        p0 = float(df_hist["종가"].iloc[0])
        df_hist["누적수익률"] = (((df_hist["종가"] / p0) - 1.0) * 100.0).round(2)
        df_hist["고점"] = df_hist["종가"].cummax()
        df_hist["낙폭(Drawdown)"] = (((df_hist["종가"] - df_hist["고점"]) / df_hist["고점"]) * 100.0).round(2)
        summary_stats["mdd"] = round(float(df_hist["낙폭(Drawdown)"].min()), 2)
        summary_stats["cum_return"] = round(float(df_hist["누적수익률"].iloc[-1]), 2)

    if df_bm is not None and not df_bm.empty and len(df_bm) >= 2:
        df_bm = df_bm.copy()
        bm_start = df_hist.index[0] if (df_hist is not None and not df_hist.empty) else cutoff_date
        if custom_range and e_ts is not None:
            bm_end = df_hist.index[-1] if (df_hist is not None and not df_hist.empty) else e_ts
            df_bm_sliced = df_bm[(df_bm.index >= bm_start) & (df_bm.index <= bm_end)].copy()
        else:
            df_bm_sliced = df_bm[df_bm.index >= bm_start].copy()
        if len(df_bm_sliced) >= 2:
            df_bm = df_bm_sliced
        bm_close_col = "Close" if "Close" in df_bm.columns else df_bm.columns[0]
        bm_series = pd.to_numeric(df_bm[bm_close_col], errors="coerce").dropna()
        if len(bm_series) >= 2:
            bm_p0 = float(bm_series.iloc[0])
            df_bm = df_bm.loc[bm_series.index].copy()
            df_bm["누적수익률"] = (((bm_series / bm_p0) - 1.0) * 100.0).round(2)
            summary_stats["bm_cum_return"] = round(float(df_bm["누적수익률"].iloc[-1]), 2)

    return df_hist, df_bm, summary_stats["mdd"], summary_stats


# ==========================================
# 6. CSV / Excel 다운로드 파일 생성
# ==========================================
def create_csv_download(df_input: pd.DataFrame) -> bytes:
    """엑셀 한글 깨짐 방지를 위해 UTF-8-SIG(BOM) 인코딩 CSV 바이트를 생성합니다."""
    return df_input.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")


def create_excel_download(
    df_input: pd.DataFrame,
    market_label: str = "전체 (ALL)",
    period_label: str = "1M",
    sort_label: str = "상승률 상위",
    target_date: str = None,
) -> bytes:
    """
    openpyxl 서식이 적용된 전문 엑셀(.xlsx) 리포트 생성.
    - 다크 네이비 헤더 (#1E293B), 자동 필터(AutoFilter)
    - 시가총액/거래대금/현재가/거래량 통화·숫자 서식
    - 9대 기간 수익률 양수(빨간색) / 음수(파란색) 강조
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    clean_title = re.sub(r"[\\/*?:\[\]]", "", f"수익률_{period_label}")[:28]
    ws.title = clean_title

    headers = list(df_input.columns)
    last_col_letter = get_column_letter(max(len(headers), 1))

    # 1. 타이틀 행
    ws.merge_cells(f"A1:{last_col_letter}1")
    c_title = ws["A1"]
    c_title.value = f"한국증시 종목별 수익률 비교 리포트 [{market_label} | 기준: {period_label} {sort_label}]"
    c_title.font = Font(name="Malgun Gothic", size=14, bold=True, color="FFFFFF")
    c_title.fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    c_title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34

    # 2. 메타 정보 행
    ws.merge_cells(f"A2:{last_col_letter}2")
    c_meta = ws["A2"]
    dt_txt = target_date or get_latest_business_date()
    c_meta.value = f"기준 영업일: {dt_txt} (마감 종가 기준) | 생성 시각: {datetime.datetime.now(KST).strftime('%Y-%m-%d %H:%M KST')} | 시가총액·거래대금 단위: 억 원"
    c_meta.font = Font(name="Malgun Gothic", size=9, italic=True, color="475569")
    c_meta.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    c_meta.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 8

    # 3. 헤더 행
    ws.row_dimensions[4].height = 26
    header_font = Font(name="Malgun Gothic", size=10, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_side = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = border

    # 4. 데이터 행
    alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    reg_font = Font(name="Malgun Gothic", size=9, color="0F172A")
    bold_font = Font(name="Malgun Gothic", size=9, bold=True, color="0F172A")
    pos_font = Font(name="Malgun Gothic", size=9, bold=True, color="DC2626")
    neg_font = Font(name="Malgun Gothic", size=9, bold=True, color="2563EB")

    return_col_set = set(RETURN_COLS) | {"지정기간(%)", "구간최고(%)", "구간MDD(%)"}

    for row_idx, row_data in enumerate(df_input.itertuples(index=False), 5):
        ws.row_dimensions[row_idx].height = 21
        row_fill = alt_fill if row_idx % 2 == 0 else white_fill
        for col_idx, (col_name, val) in enumerate(zip(headers, row_data), 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = row_fill
            cell.border = border

            if pd.isna(val) or val is None:
                cell.value = "-"
                cell.font = reg_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                continue

            if col_name == "순위":
                cell.value = int(val)
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "#,##0"
            elif col_name in ("종목코드", "시장"):
                cell.value = str(val)
                cell.font = bold_font if col_name == "종목코드" else reg_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name == "종목명":
                cell.value = str(val)
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif col_name in ("현재가", "시작가", "종료가"):
                cell.value = float(val)
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = '#,##0"원"'
            elif col_name == "거래량":
                cell.value = int(val)
                cell.font = reg_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0"
            elif col_name in ("시가총액(억)", "거래대금(억)", "일평균거래대금(억)", "시가총액", "거래대금"):
                cell.value = float(val)
                cell.font = bold_font if "시가총액" in col_name else reg_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = '#,##0.0"억"' if "(억)" in col_name else "#,##0"
            elif col_name in return_col_set:
                num_val = float(val)
                cell.value = num_val / 100.0
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "+0.00%;-0.00%;0.00%"
                cell.font = pos_font if num_val > 0 else (neg_font if num_val < 0 else reg_font)
            else:
                cell.value = val
                cell.font = reg_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

    # 5. AutoFilter 및 열 너비 자동 조정
    last_row = len(df_input) + 4
    ws.auto_filter.ref = f"A4:{last_col_letter}{last_row}"
    ws.freeze_panes = "D5"

    for col_idx, h in enumerate(headers, 1):
        cl = get_column_letter(col_idx)
        if h in return_col_set:
            ws.column_dimensions[cl].width = 10
        elif h == "순위":
            ws.column_dimensions[cl].width = 7
        elif h == "종목코드":
            ws.column_dimensions[cl].width = 11
        elif h == "종목명":
            ws.column_dimensions[cl].width = 22
        elif h == "시장":
            ws.column_dimensions[cl].width = 10
        else:
            ws.column_dimensions[cl].width = 15

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
