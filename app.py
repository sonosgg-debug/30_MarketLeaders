"""
app.py
한국증시 종목별 수익률 비교 대시보드 (30 MarketLeaders)
- 시장 선택: 코스피 (KOSPI), 코스닥 (KOSDAQ), 전체 (ALL)
- 대상 범위(Scope): 시총 상위 200 (쾌속 모드) ~ 시장 전체 종목 (전체 모드)
- 최소 시가총액 필터 (0 ~ 1조 원) 및 스마트 필터 (기간/상승·하락률/TOP N/유동성/모멘텀)
- 9대 기간(1D, 3D, 1W, 2W, 1M, 3M, 6M, YTD, 1Y) 수익률 비교 테이블 + CSV/Excel 다운로드
- 시장 흐름 & 주도주 포착 차트 (TOP 랭킹, 단기·중기 모멘텀 맵, 다기간 수익률 히트맵)
- 개별 종목 상세 정보 및 4대 인터랙티브 차트 (이동평균, 9대 기간 수익률, 벤치마크 비교, MDD)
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
import streamlit as st

# ==========================================
# 1. 페이지 기본 설정 (Streamlit 명령 최우선 실행 보장)
# ==========================================
FAVICON_PATH = os.path.join(os.path.dirname(__file__), "favicon.png")

st.set_page_config(
    page_title="한국증시 종목별 수익률 비교",
    page_icon=FAVICON_PATH if os.path.exists(FAVICON_PATH) else "📈",
    layout="wide",
    initial_sidebar_state="expanded",
)

import datetime
import importlib
import pandas as pd
import numpy as np
import plotly.graph_objects as go
from plotly.subplots import make_subplots

# 보조 모듈 강제 리로드 (Streamlit Cloud sys.modules 캐시 불일치 방어)
try:
    import data_loader
    importlib.reload(data_loader)
except Exception as e:
    import traceback
    st.error(f"데이터 모듈 로드 중 오류가 발생했습니다: {e}")
    st.code(traceback.format_exc())
    st.stop()

# Plotly 고대비 Tailwind Slate 액자형 카드 표준 테마 (가이드 03)
STANDARD_CHART_THEME = {
    "paper_bgcolor": "#1E293B",   # Tailwind Slate-800 (외곽 카드 배경)
    "plot_bgcolor": "#0F172A",    # Tailwind Slate-900 (내부 딥 블랙 플롯)
    "text_main": "#F8FAFC",       # 타이틀/헤더 텍스트 (순백색)
    "text_body": "#E2E8F0",       # 본문 및 축 라벨
    "text_muted": "#CBD5E1",      # 축 눈금 수치 텍스트
    "grid_color": "#334155",      # 그리드 격자선
    "border_color": "#475569",    # 축 기준선
    "legend_bg": "rgba(30, 41, 59, 0.85)",
    "legend_border": "#334155",
    "hover_bg": "rgba(15, 23, 42, 0.92)",
    "hover_border": "#475569",
}

RETURN_PERIODS = ["1D", "3D", "1W", "2W", "3W", "1M", "3M", "6M", "YTD", "1Y"]
RETURN_COLS = [f"{p}(%)" for p in RETURN_PERIODS]

SCOPE_OPTIONS = {
    "시총 상위 200 (쾌속 모드)": 200,
    "시총 상위 500 (확장 모드)": 500,
    "코스피 200 / 코스닥 150": "INDEX_200_150",
    "시장 전체 종목 (전체 모드)": None,
}

RANK_OPTIONS = {
    "TOP 10": 10,
    "TOP 25": 25,
    "TOP 50": 50,
    "TOP 100": 100,
}

# ==========================================
# 2. 프리미엄 다크 테마 커스텀 CSS (가이드 01 & 02 표준)
# ==========================================
st.markdown(
    """
<style>
    .stApp {
        background-color: #0f172a;
        color: #f8fafc;
        font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Malgun Gothic", "맑은 고딕", sans-serif;
    }

    /* 상단 고정 헤더 배경 투명화 */
    header[data-testid="stHeader"] {
        background: transparent !important;
    }

    /* 화면 상단 패딩 표준화 (2.0rem) */
    .main .block-container,
    [data-testid="stMainBlockContainer"] {
        padding-top: 2.0rem !important;
        padding-bottom: 3.5rem !important;
        max-width: 98% !important;
    }

    /* 사이드바 다크 네이비 테마 & 테두리 */
    section[data-testid="stSidebar"], [data-testid="stSidebar"] {
        background-color: #1e293b !important;
        border-right: 1px solid #334155 !important;
    }

    /* 메인 H1 표준 */
    h1, .main h1, [data-testid="stHeadingWithActionElements"] h1 {
        color: #8AB4F8 !important;
        font-weight: 800 !important;
        font-size: 2.0rem !important;
    }

    /* 사이드바 텍스트 Pure White 강제 */
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3 {
        color: #f8fafc !important;
        -webkit-text-fill-color: #f8fafc !important;
    }

    /* 입력 위젯 */
    .stTextInput input, .stSelectbox select {
        background-color: #334155 !important;
        color: #f8fafc !important;
        border: 1px solid #475569 !important;
        border-radius: 6px !important;
    }

    /* Metric Cards */
    [data-testid="stMetricValue"] {
        font-size: 1.30rem !important;
        font-weight: 700 !important;
        color: #f8fafc !important;
    }
    [data-testid="stMetricValue"] > div {
        font-size: 1.30rem !important;
    }
    [data-testid="stMetricLabel"] {
        font-size: 0.82rem !important;
        color: #94a3b8 !important;
        font-weight: 500 !important;
    }
    div[data-testid="stHorizontalBlock"]:has(div[data-testid="column"]:nth-child(6)) [data-testid="stMetricValue"],
    div[data-testid="stHorizontalBlock"]:has(div[data-testid="column"]:nth-child(6)) [data-testid="stMetricValue"] > div {
        font-size: 1.12rem !important;
        font-weight: 700 !important;
    }

    /* Level 2 본문 메인 섹터 제목 */
    .section-header {
        font-size: 1.20rem;
        font-weight: 700;
        color: #8AB4F8;
        margin: 20px 0 10px 0;
        display: flex;
        align-items: center;
        gap: 8px;
    }

    /* Level 3 본문 서브 섹터 제목 */
    .subsection-header {
        font-size: 1.00rem;
        font-weight: 600;
        color: #E2E8F0;
        margin: 14px 0 6px 0;
        display: flex;
        align-items: center;
        gap: 6px;
    }

    /* 프라이머리 버튼 (파란색 표준) */
    .stButton button[kind="primary"] {
        background-color: #2563eb !important;
        color: #ffffff !important;
        border: none !important;
        font-weight: 600 !important;
        border-radius: 6px !important;
        transition: all 0.2s ease !important;
    }
    .stButton button[kind="primary"]:hover {
        background-color: #1d4ed8 !important;
        box-shadow: 0 0 10px rgba(37, 99, 235, 0.4) !important;
    }

    /* 파일 다운로드 버튼 통일 규격 */
    div[data-testid="stDownloadButton"] > button,
    .stDownloadButton > button {
        background-color: #334155 !important;
        color: #f8fafc !important;
        border: 1px solid #475569 !important;
        border-radius: 6px !important;
        font-size: 0.875rem !important;
        font-weight: 500 !important;
        height: 38px !important;
        min-height: 38px !important;
        max-height: 38px !important;
        padding: 0 16px !important;
        display: inline-flex !important;
        align-items: center !important;
        justify-content: center !important;
        transition: all 0.2s ease-in-out !important;
    }
    div[data-testid="stDownloadButton"] > button:hover,
    .stDownloadButton > button:hover {
        background-color: #475569 !important;
        border-color: #38bdf8 !important;
        color: #ffffff !important;
        box-shadow: 0 0 10px rgba(56, 189, 248, 0.25) !important;
    }

    /* 사이드바 접기(<<) / 펼치기(>>) 버튼 시인성 보강 */
    [data-testid="stSidebarCollapseButton"],
    [data-testid="stSidebarCollapsedControl"] {
        visibility: visible !important;
        opacity: 1 !important;
    }
    [data-testid="stSidebarCollapseButton"] button,
    [data-testid="stSidebarCollapsedControl"] button {
        background-color: #1e293b !important;
        border: 1.5px solid #38bdf8 !important;
        border-radius: 8px !important;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.4), 0 0 6px rgba(56, 189, 248, 0.2) !important;
    }
    [data-testid="stSidebarCollapseButton"] button *,
    [data-testid="stSidebarCollapsedControl"] button * {
        color: #38bdf8 !important;
        fill: #38bdf8 !important;
        opacity: 1 !important;
        visibility: visible !important;
    }
    [data-testid="stSidebarCollapseButton"] button:hover {
        background-color: #38bdf8 !important;
    }
    [data-testid="stSidebarCollapseButton"] button:hover * {
        color: #0f172a !important;
        fill: #0f172a !important;
    }

    /* 진단 배지 */
    .badge-bull {
        background-color: rgba(239, 68, 68, 0.18);
        color: #f87171;
        padding: 3px 8px;
        border-radius: 4px;
        font-size: 0.8rem;
        font-weight: 600;
        border: 1px solid rgba(239, 68, 68, 0.35);
    }
    .badge-bear {
        background-color: rgba(59, 130, 246, 0.18);
        color: #60a5fa;
        padding: 3px 8px;
        border-radius: 4px;
        font-size: 0.8rem;
        font-weight: 600;
        border: 1px solid rgba(59, 130, 246, 0.35);
    }
    .badge-neutral {
        background-color: rgba(16, 185, 129, 0.18);
        color: #34d399;
        padding: 3px 8px;
        border-radius: 4px;
        font-size: 0.8rem;
        font-weight: 600;
        border: 1px solid rgba(16, 185, 129, 0.35);
    }
    .badge-gold {
        background-color: rgba(245, 158, 11, 0.18);
        color: #fbbf24;
        padding: 3px 8px;
        border-radius: 4px;
        font-size: 0.8rem;
        font-weight: 600;
        border: 1px solid rgba(245, 158, 11, 0.35);
    }
</style>
""",
    unsafe_allow_html=True,
)


# ==========================================
# 3. 캐시 데이터 로더 래퍼
# ==========================================
@st.cache_data(ttl=3600, show_spinner=False)
def get_cached_stock_data(target_date_key: str, force_refresh: bool = False, top_n: int = None):
    res = data_loader.load_stock_data(force_refresh=force_refresh, top_n=top_n)
    if isinstance(res, tuple) and len(res) == 4:
        return res
    elif isinstance(res, tuple) and len(res) == 3:
        return res[0], res[1], res[2], {}
    return pd.DataFrame(), target_date_key, True, {}


@st.cache_data(ttl=600, show_spinner=False)
def get_cached_stock_history(code: str, market: str, months: int = 12, start_date: str = None, end_date: str = None):
    try:
        return data_loader.load_stock_history(code=code, market=market, months=months, start_date=start_date, end_date=end_date)
    except Exception as e:
        print(f"[app] get_cached_stock_history 오류: {e}")
        return pd.DataFrame(), pd.DataFrame(), 0.0, {}


@st.cache_data(ttl=600, show_spinner=False)
def get_cached_investor_flow(code: str, months: int = 6, start_date: str = None, end_date: str = None):
    try:
        fn = getattr(data_loader, "load_investor_flow", None)
        if fn:
            return fn(code=code, months=months, start_date=start_date, end_date=end_date)
    except Exception as e:
        print(f"[app] get_cached_investor_flow 오류: {e}")
    return pd.DataFrame(), {}


@st.cache_data(ttl=600, show_spinner=False)
def get_cached_custom_period_data(df_universe: pd.DataFrame, start_date: str, end_date: str):
    try:
        return data_loader.compute_custom_period_returns(df_universe, start_date=start_date, end_date=end_date)
    except Exception as e:
        print(f"[app] get_cached_custom_period_data 오류: {e}")
        return pd.DataFrame(), start_date, end_date, 0


# ==========================================
# 4. 세션 상태 초기화
# ==========================================
if "selected_stock_code" not in st.session_state:
    st.session_state.selected_stock_code = None
if "force_reload" not in st.session_state:
    st.session_state.force_reload = False
if "force_reload_top_n" not in st.session_state:
    st.session_state.force_reload_top_n = None
if "custom_start_date" not in st.session_state or "custom_end_date" not in st.session_state:
    _latest_dt = datetime.datetime.strptime(data_loader.get_latest_business_date(), "%Y-%m-%d").date()
    st.session_state.custom_end_date = _latest_dt
    st.session_state.custom_start_date = _latest_dt - datetime.timedelta(days=30)


# ==========================================
# 5. 왼쪽 사이드바 (단일 with st.sidebar 블록)
# ==========================================
with st.sidebar:
    # [1단계] 최상단 표준 헤더 카드
    st.markdown(
        """
        <div style='padding: 2px 0 12px 0;'>
            <div style='font-size: 1.25rem; font-weight: 700; color: #f8fafc; letter-spacing: -0.01em; display: flex; align-items: center; gap: 8px;'>
                <span>⚙️</span> 시장/필터 설정
            </div>
            <div style='font-size: 0.82rem; color: #94a3b8; margin-top: 4px; line-height: 1.4;'>
                한국증시 종목별 수익률 비교 및 주도주 스크리닝 조건을 설정합니다.
            </div>
        </div>
        <hr style='border: 0; height: 1px; background-color: #334155; margin: 10px 0 14px 0;'>
        """,
        unsafe_allow_html=True,
    )

    # 중앙 SQLite DB / Parquet / KIS 토큰 연동 상태 배지
    db_status = getattr(data_loader, "get_db_status", lambda: {"connected": False, "date": None})()
    pq_status = getattr(data_loader, "get_parquet_status", lambda: {"available": False, "hist_count": 0, "flow_count": 0})()
    kis_status = getattr(data_loader, "get_kis_token_status", lambda: {"available": False})()
    db_color = "#10b981" if db_status.get("connected") else "#64748b"
    db_text = "🟢 서버 캐시 DB 연동" if db_status.get("connected") else "⚪ 로컬 마스터 캐시 모드"
    db_date_str = f"| {db_status.get('date')}" if db_status.get("connected") and db_status.get("date") else ""
    pq_html = (
        f"<div style='font-size: 0.74rem; color: #a78bfa; margin-top: 3px;'>📦 Parquet 일봉({pq_status.get('hist_count', 0):,})·수급({pq_status.get('flow_count', 0):,}) 연동</div>"
        if pq_status.get("available")
        else ""
    )
    kis_html = "<div style='font-size: 0.74rem; color: #38bdf8; margin-top: 2px;'>🔑 KIS 공용 토큰 연동 활성</div>" if kis_status.get("available") else ""

    st.markdown(
        f"""
        <div style='background-color: #0f172a; border: 1px solid #334155; border-radius: 6px; padding: 8px 10px; margin-bottom: 14px;'>
            <div style='font-size: 0.78rem; font-weight: 600; color: {db_color}; display: flex; align-items: center; justify-content: space-between;'>
                <span>{db_text}</span>
                <span style='color: #94a3b8; font-size: 0.72rem;'>{db_date_str}</span>
            </div>
            {pq_html}
            {kis_html}
        </div>
        """,
        unsafe_allow_html=True,
    )

    # [2단계] 시장/필터 설정
    st.markdown("<div style='font-size: 0.95rem; font-weight: 700; color: #e2e8f0; margin-bottom: 6px;'>🏛️ 시장 선택</div>", unsafe_allow_html=True)
    market_choice = st.radio(
        "시장 선택",
        options=["코스피 (KOSPI)", "코스닥 (KOSDAQ)", "전체 (ALL)"],
        index=2,
        horizontal=True,
        label_visibility="collapsed",
        help="분석할 국내 증시 시장을 선택합니다.",
    )

    st.markdown("<div style='font-size: 0.95rem; font-weight: 700; color: #e2e8f0; margin-top: 12px; margin-bottom: 6px;'>🌐 대상 범위 (Scope)</div>", unsafe_allow_html=True)
    scope_label = st.selectbox(
        "대상 범위 (Scope)",
        options=list(SCOPE_OPTIONS.keys()),
        index=1,  # 기본값: 시총 상위 500 (확장 모드)
        label_visibility="collapsed",
        help="선택한 시장 내에서 시가총액 상위 종목 또는 코스피200/코스닥150 기준으로 분석 대상 범위를 지정합니다.",
    )
    scope_limit = SCOPE_OPTIONS[scope_label]

    st.markdown("<div style='font-size: 0.95rem; font-weight: 700; color: #e2e8f0; margin-top: 12px; margin-bottom: 4px;'>💰 최소 시가총액 (억 원)</div>", unsafe_allow_html=True)
    min_mcap_eok = st.slider(
        "최소 시가총액 (억 원)",
        min_value=0,
        max_value=10000,
        value=3000,  # 기본값: 3,000억 원
        step=100,
        label_visibility="collapsed",
        help="0원(전체) ~ 1조 원(10,000억 원) 사이의 최소 시가총액 하한을 설정합니다.",
    )
    if min_mcap_eok == 0:
        mcap_caption = "현재 설정: 제한 없음 (0원 이상)"
    elif min_mcap_eok >= 10000:
        mcap_caption = "현재 설정: 1조 원 이상 (대형주)"
    else:
        mcap_caption = f"현재 설정: {min_mcap_eok:,}억 원 이상"
    st.caption(mcap_caption)

    st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 14px 0;'>", unsafe_allow_html=True)

    # [3단계] 스마트 필터
    st.markdown("<div style='font-size: 0.95rem; font-weight: 700; color: #e2e8f0; margin-bottom: 8px;'>🎯 스마트 필터</div>", unsafe_allow_html=True)

    search_keyword = st.text_input(
        "종목명 / 종목코드 검색",
        placeholder="예: 005930, 삼성전자, 하이닉스...",
        help="종목명 또는 6자리 종목코드로 필터링합니다.",
    )

    query_mode = st.radio(
        "📅 조회 방식",
        options=["⚡ 최신 프리셋", "📆 지정 기간"],
        index=0,
        horizontal=True,
        help="최신 마감일 기준 10대 기간 프리셋 또는 원하는 시작일~종료일 구간 수익률 랭킹을 선택합니다.",
    )
    is_custom_mode = (query_mode == "📆 지정 기간")

    if not is_custom_mode:
        selected_period = st.selectbox(
            "📅 수익률 기준 기간",
            options=RETURN_PERIODS,
            index=2,  # 기본값: 1W
            help="랭킹 정렬 및 요약 지표의 기준이 되는 수익률 기간을 선택합니다.",
        )
        custom_start_date = st.session_state.custom_start_date
        custom_end_date = st.session_state.custom_end_date
    else:
        selected_period = "지정기간"
        _max_biz_dt = datetime.datetime.strptime(data_loader.get_latest_business_date(), "%Y-%m-%d").date()
        _min_dt = datetime.date(2015, 1, 2)

        dc1, dc2 = st.columns(2)
        with dc1:
            custom_start_date = st.date_input(
                "시작일",
                value=st.session_state.custom_start_date,
                min_value=_min_dt,
                max_value=_max_biz_dt,
            )
        with dc2:
            custom_end_date = st.date_input(
                "종료일",
                value=min(st.session_state.custom_end_date, _max_biz_dt),
                min_value=_min_dt,
                max_value=_max_biz_dt,
            )
        st.session_state.custom_start_date = custom_start_date
        st.session_state.custom_end_date = custom_end_date

        # 빠른 구간 프리셋
        qp1, qp2, qp3 = st.columns(3)
        with qp1:
            if st.button("최근 1M", use_container_width=True, help="최근 1개월 구간 설정"):
                st.session_state.custom_start_date = _max_biz_dt - datetime.timedelta(days=30)
                st.session_state.custom_end_date = _max_biz_dt
                st.rerun()
        with qp2:
            if st.button("전월", use_container_width=True, help="직전 달 1일~말일 구간 설정"):
                first_this_m = _max_biz_dt.replace(day=1)
                last_prev_m = first_this_m - datetime.timedelta(days=1)
                first_prev_m = last_prev_m.replace(day=1)
                st.session_state.custom_start_date = first_prev_m
                st.session_state.custom_end_date = last_prev_m
                st.rerun()
        with qp3:
            if st.button("전년 연간", use_container_width=True, help="직전 연도 1월~12월 구간 설정"):
                prev_yr = _max_biz_dt.year - 1
                st.session_state.custom_start_date = datetime.date(prev_yr, 1, 2)
                st.session_state.custom_end_date = datetime.date(prev_yr, 12, 30)
                st.rerun()

        st.caption("💡 지정 기간 모드는 Parquet 보유 주요 종목(시총 상위 약 1,073개)을 초고속 계산합니다.")

    sort_direction = st.radio(
        "↕️ 정렬 기준",
        options=["📈 상승률 상위", "📉 하락률 상위"],
        index=0,
        horizontal=True,
        help="선택한 기간 수익률 기준 상승률 상위(내림차순) 또는 하락률 상위(오름차순)를 선택합니다.",
    )

    rank_label = st.radio(
        "🏆 순위 기준",
        options=list(RANK_OPTIONS.keys()),
        index=2,  # 기본: TOP 50
        horizontal=True,
        help="테이블과 차트에 노출할 상위 종목 수를 선택합니다.",
    )
    rank_limit = RANK_OPTIONS[rank_label]

    with st.expander("🛠️ 추가 필터 (유동성 / 모멘텀)", expanded=False):
        min_tval_eok = st.slider(
            "최소 일일 거래대금 (억 원)",
            min_value=0,
            max_value=1000,
            value=0,
            step=10,
            help="거래가 한산한 저유동성 종목의 왜곡을 걸러냅니다.",
        )
        exclude_spac_reit = st.checkbox(
            "스팩(SPAC)·리츠·ETN 제외",
            value=True,
            help="테마 발굴에 불필요한 스팩/리츠/스팩합병 종목을 제외합니다.",
        )
        exclude_pref = st.checkbox(
            "우선주 제외",
            value=False,
            help="종목코드 끝자리가 5/7/9이거나 '우/우B'로 끝나는 우선주를 제외합니다.",
        )
        only_multi_momentum = st.checkbox(
            "단기·중기 동반 상승만 (1W·1M·3M > 0%)",
            value=False,
            help="단발성 급등이 아닌 추세적 주도주(1주·1개월·3개월 모두 플러스)만 필터링합니다.",
        )

    st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 16px 0;'>", unsafe_allow_html=True)

    # [4단계] 하단 액션 버튼 (Type A: 좌 Update / 우 조회)
    col_btn1, col_btn2 = st.columns(2)
    with col_btn1:
        btn_update = st.button(
            "🔄 Update",
            use_container_width=True,
            help="캐시를 초기화하고 최신 마감 영업일 기준으로 종목 수익률을 다시 수집합니다.",
        )
    with col_btn2:
        btn_search = st.button(
            "🔍 조회",
            type="primary",
            use_container_width=True,
            help="선택한 필터 조건으로 화면을 갱신합니다.",
        )

    if btn_update:
        st.cache_data.clear()
        st.session_state.force_reload = True
        st.session_state.force_reload_top_n = 500 if scope_limit == "INDEX_200_150" else scope_limit
        st.rerun()

    if btn_search:
        st.rerun()


# ==========================================
# 6. 데이터 로드 및 조건 필터링
# ==========================================
force_refresh = st.session_state.force_reload
reload_top_n = st.session_state.force_reload_top_n
st.session_state.force_reload = False
st.session_state.force_reload_top_n = None

target_business_date = data_loader.get_latest_business_date()

if force_refresh:
    scope_desc = f"시총 상위 {reload_top_n:,}개" if reload_top_n else "시장 전체 종목"
    spinner_msg = f"🔄 최신 영업일({target_business_date}) 기준 {scope_desc} 9대 기간 수익률을 수집하고 있습니다..."
else:
    spinner_msg = "한국증시 종목별 수익률 데이터를 불러오는 중입니다..."

with st.spinner(spinner_msg):
    res = get_cached_stock_data(target_business_date, force_refresh=force_refresh, top_n=reload_top_n)
    if isinstance(res, tuple) and len(res) == 4:
        df_raw, data_date, is_fallback, meta_info = res
    else:
        df_raw, data_date, is_fallback, meta_info = pd.DataFrame(), target_business_date, True, {}

if df_raw.empty:
    st.error("종목 수익률 데이터를 불러올 수 없습니다. 왼쪽 사이드바의 '🔄 Update' 버튼을 눌러 데이터를 수집해 주세요.")
    st.stop()

# 1) 시장 필터
df_work = df_raw.copy()
if market_choice == "코스피 (KOSPI)":
    df_work = df_work[df_work["시장"] == "KOSPI"].copy()
elif market_choice == "코스닥 (KOSDAQ)":
    df_work = df_work[df_work["시장"] == "KOSDAQ"].copy()

# 2) 대상 범위(Scope) 적용
df_work = df_work.sort_values("시가총액", ascending=False).reset_index(drop=True)
total_in_market = len(df_work)
if scope_limit == "INDEX_200_150":
    if market_choice == "코스피 (KOSPI)":
        df_work = df_work.head(200).copy()
    elif market_choice == "코스닥 (KOSDAQ)":
        df_work = df_work.head(150).copy()
    else:
        kp_200 = df_work[df_work["시장"] == "KOSPI"].head(200)
        kq_150 = df_work[df_work["시장"] == "KOSDAQ"].head(150)
        df_work = pd.concat([kp_200, kq_150], ignore_index=True).sort_values("시가총액", ascending=False).reset_index(drop=True)
elif isinstance(scope_limit, int):
    df_work = df_work.head(scope_limit).copy()
scope_universe_cnt = len(df_work)

# 3) 최소 시가총액 & 추가 필터
if min_mcap_eok > 0:
    df_work = df_work[df_work["시가총액(억)"] >= min_mcap_eok]

if min_tval_eok > 0:
    df_work = df_work[df_work["거래대금(억)"] >= min_tval_eok]

if exclude_spac_reit:
    spac_pattern = r"스팩|SPAC|리츠|REIT|인프라|맥쿼리인프라"
    df_work = df_work[~df_work["종목명"].astype(str).str.contains(spac_pattern, case=False, na=False)]

if exclude_pref:
    # 우선주 판별: 종목코드 끝자리 '0'이 아니거나 종목명이 우/우B/우(전환)으로 끝남
    is_pref_code = ~df_work["종목코드"].astype(str).str.endswith("0")
    is_pref_name = df_work["종목명"].astype(str).str.endswith(("우", "우B", "우C", "우(전환)"))
    df_work = df_work[~(is_pref_code | is_pref_name)]

if only_multi_momentum:
    df_work = df_work[
        (df_work["1W(%)"] > 0) & (df_work["1M(%)"] > 0) & (df_work["3M(%)"] > 0)
    ]

# 4) 키워드 검색
if search_keyword.strip():
    kw = search_keyword.strip().lower()
    df_work = df_work[
        df_work["종목명"].astype(str).str.lower().str.contains(kw, na=False)
        | df_work["종목코드"].astype(str).str.lower().str.contains(kw, na=False)
    ]

filtered_total_cnt = len(df_work)

# 5) 선택 기간 & 상승/하락률 정렬 및 TOP N 슬라이싱
sort_asc = "하락률" in sort_direction
actual_start_str = str(custom_start_date)
actual_end_str = str(custom_end_date)
custom_trading_days = 0

if is_custom_mode:
    if custom_start_date >= custom_end_date:
        st.warning("⚠️ **조회 기간 오류**: `시작일`은 `종료일`보다 이전 날짜로 선택해 주세요.")
        st.stop()
    with st.spinner(f"📆 지정 기간({custom_start_date} ~ {custom_end_date}) 종목별 수익률을 계산하고 있습니다..."):
        df_custom, actual_start_str, actual_end_str, custom_trading_days = get_cached_custom_period_data(
            df_work, str(custom_start_date), str(custom_end_date)
        )
    if df_custom.empty:
        st.warning(
            f"⚠️ 지정하신 기간({custom_start_date} ~ {custom_end_date})에 유효한 일봉 데이터가 있는 종목이 없습니다. "
            "휴장일 구간이 아닌지 또는 기간을 조금 넓혀서 다시 조회해 주세요."
        )
        st.stop()
    df_work = df_custom
    filtered_total_cnt = len(df_work)
    sort_col = "지정기간(%)"
else:
    sort_col = f"{selected_period}(%)"

df_sorted = df_work.dropna(subset=[sort_col]).sort_values(by=sort_col, ascending=sort_asc).reset_index(drop=True)

# 수익률이 NaN인 종목이 검색되었을 경우 하단에 보존
if search_keyword.strip() and len(df_sorted) < len(df_work):
    df_na = df_work[df_work[sort_col].isna()]
    df_sorted = pd.concat([df_sorted, df_na], ignore_index=True)

df_display = df_sorted.head(rank_limit).copy().reset_index(drop=True)
df_display.insert(0, "순위", range(1, len(df_display) + 1))


# ==========================================
# 7. 메인 타이틀 영역
# ==========================================
kst_tz = getattr(data_loader, "KST", datetime.timezone(datetime.timedelta(hours=9)))
now_kst = datetime.datetime.now(kst_tz)
is_open_today = getattr(data_loader, "is_krx_trading_day", lambda d: True)(now_kst.date())
is_trading_now = getattr(data_loader, "is_krx_trading_hours", lambda: False)()

if is_trading_now:
    mkt_status_tag = " <span style='color: #34d399; font-size: 0.8rem;'>(정규장 개장 중 · 전일 확정 종가 기준)</span>"
elif not is_open_today:
    mkt_status_tag = " <span style='color: #fbbf24; font-size: 0.8rem;'>(국내 증시 오늘 휴장)</span>"
else:
    mkt_status_tag = " <span style='color: #94a3b8; font-size: 0.8rem;'>(최신 마감 종가 기준)</span>"

source_txt = meta_info.get("source", "중앙 캐시 DB / 네이버 증권")

st.markdown(
    """
<div style='text-align: center; padding-top: 0.4rem;'>
    <h1 style='color: #8AB4F8; font-size: 2.0rem; font-weight: 800; margin-bottom: 6px; letter-spacing: -0.5px;'>
        한국증시 종목별 수익률 비교
    </h1>
    <p style='color: #94a3b8; font-size: 0.95rem; margin-bottom: 12px;'>
        최근 기간별 종목 상승률과 거래대금 흐름을 비교하여 시장 주도 섹터·테마 형성 및 매매 후보 종목을 발굴합니다.
    </p>
</div>
""",
    unsafe_allow_html=True,
)

if is_custom_mode:
    period_meta_html = (
        f"조회 구간: <span style='color: #38bdf8; font-weight: 700;'>{actual_start_str} ~ {actual_end_str}</span> "
        f"<span style='color: #94a3b8;'>({custom_trading_days}거래일)</span> &nbsp;|&nbsp; "
    )
    sort_badge_txt = f"지정기간 {sort_direction.split()[1]} {rank_label}"
else:
    period_meta_html = f"기준 영업일: <span style='color: #38bdf8; font-weight: 600;'>{data_date}</span>{mkt_status_tag} &nbsp;|&nbsp; "
    sort_badge_txt = f"{selected_period} {sort_direction.split()[1]} {rank_label}"

st.markdown(
    f"<div style='text-align: center; font-size: 0.85rem; color: #94a3b8; margin-bottom: 12px; line-height: 1.7;'>"
    f"{period_meta_html}"
    f"시장: <span style='color: #f8fafc; font-weight: 700;'>{market_choice}</span> &nbsp;|&nbsp; "
    f"범위: <span style='color: #fbbf24; font-weight: 600;'>{scope_label}</span> &nbsp;|&nbsp; "
    f"정렬: <span style='color: #f87171; font-weight: 700;'>{sort_badge_txt}</span> &nbsp;|&nbsp; "
    f"출처: <span style='color: #cbd5e1;'>{source_txt}</span>"
    f"</div>",
    unsafe_allow_html=True,
)

if is_fallback:
    st.warning(
        f"⚠️ **최신 영업일 안내**: 최신 마감 영업일({target_business_date}) 대신 기존 캐시({data_date} 기준)가 표시 중입니다. "
        f"최신 데이터 반영을 원하시면 왼쪽 사이드바의 **'🔄 Update'** 버튼을 클릭해 주세요."
    )

st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 8px 0 16px 0;'>", unsafe_allow_html=True)


# ==========================================
# 8. 핵심 요약 KPI 카드 (4열)
# ==========================================
col_k1, col_k2, col_k3, col_k4 = st.columns(4)

top_cnt = len(df_display)
valid_scope_rets = df_work[sort_col].dropna()
up_ratio = (valid_scope_rets > 0).mean() * 100.0 if len(valid_scope_rets) > 0 else 0.0
avg_top_ret = df_display[sort_col].dropna().mean() if top_cnt > 0 else 0.0
tval_kpi_col = "일평균거래대금(억)" if is_custom_mode else "거래대금(억)"
avg_top_tval_eok = df_display[tval_kpi_col].dropna().mean() if top_cnt > 0 else 0.0

if top_cnt > 0 and pd.notna(df_display[sort_col].iloc[0]):
    top1_name = str(df_display["종목명"].iloc[0])
    top1_ret = float(df_display[sort_col].iloc[0])
    top1_label = f"{top1_name[:11]} ({top1_ret:+.1f}%)"
else:
    top1_label = "-"

with col_k1:
    with st.container(border=True):
        st.metric(
            "📊 노출 / 조건 부합 종목",
            f"{top_cnt:,} / {filtered_total_cnt:,} 개",
            help=f"선택 시장 전체 {total_in_market:,}개 중 범위({scope_universe_cnt:,}개) → 필터 후 {filtered_total_cnt:,}개 → 상위 {top_cnt:,}개 노출",
        )

with col_k2:
    with st.container(border=True):
        st.metric(
            f"📈 {rank_label} 평균 {selected_period} 수익률",
            f"{avg_top_ret:+.2f} %",
            delta=f"필터 내 상승 비율 {up_ratio:.1f}%",
            delta_color="off",
            help=f"노출된 {rank_label} 종목의 {selected_period} 평균 수익률 및 조건 부합 종목 중 플러스(+) 비중",
        )

with col_k3:
    with st.container(border=True):
        st.metric(
            f"💰 {rank_label} 평균 일일 거래대금",
            f"{avg_top_tval_eok:,.1f} 억 원",
            help="상위 종목들의 평균 일일 거래대금 (자금 유입 강도 지표)",
        )

with col_k4:
    with st.container(border=True):
        dir_short = "상승 1위" if not sort_asc else "하락 1위"
        st.metric(
            f"🏆 {selected_period} {dir_short} 종목",
            top1_label,
            help=f"선택 조건에서 {selected_period} 수익률 1위 종목",
        )


# ==========================================
# 9. 메인 데이터 테이블 + CSV / Excel 다운로드
# ==========================================
col_tbl_hdr, col_dl_area = st.columns([6.5, 3.5], vertical_alignment="bottom")
with col_tbl_hdr:
    tbl_sub = (
        f"{market_choice} · {actual_start_str}~{actual_end_str} {sort_direction.split()[1]} {rank_label}"
        if is_custom_mode
        else f"{market_choice} · {selected_period} {sort_direction.split()[1]} {rank_label}"
    )
    st.markdown(
        f"<div class='section-header'>📋 종목별 수익률 비교 테이블 ({tbl_sub})</div>",
        unsafe_allow_html=True,
    )

# 테이블 표시 컬럼 정의
if is_custom_mode:
    table_cols = [
        "순위", "종목코드", "종목명", "시장",
        "시가총액(억)", "시작가", "종료가",
        "지정기간(%)", "구간최고(%)", "구간MDD(%)", "일평균거래대금(억)",
    ]
else:
    table_cols = [
        "순위", "종목코드", "종목명", "시장",
        "시가총액(억)", "현재가", "거래량", "거래대금(억)",
    ] + RETURN_COLS

df_table_view = df_display[table_cols].copy()

with col_dl_area:
    clean_date = str(data_date).replace("-", "")
    mkt_tag = "KOSPI" if "KOSPI" in market_choice else ("KOSDAQ" if "KOSDAQ" in market_choice else "ALL")
    dir_tag = "UP" if not sort_asc else "DOWN"
    if is_custom_mode:
        s_clean = actual_start_str.replace("-", "")
        e_clean = actual_end_str.replace("-", "")
        base_fname = f"KRX_Custom_{mkt_tag}_{s_clean}_{e_clean}_{dir_tag}_TOP{rank_limit}"
        xls_period_lbl = f"{actual_start_str}~{actual_end_str}"
    else:
        base_fname = f"KRX_Returns_{mkt_tag}_{selected_period}_{dir_tag}_TOP{rank_limit}_{clean_date}"
        xls_period_lbl = selected_period

    csv_bytes = data_loader.create_csv_download(df_table_view)
    excel_bytes = data_loader.create_excel_download(
        df_table_view,
        market_label=market_choice,
        period_label=xls_period_lbl,
        sort_label=sort_direction.split()[1],
        target_date=actual_end_str if is_custom_mode else data_date,
    )
    col_dl1, col_dl2 = st.columns(2)
    with col_dl1:
        st.download_button(
            label="📥 CSV 파일 다운로드",
            data=csv_bytes,
            file_name=f"{base_fname}.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with col_dl2:
        st.download_button(
            label="📥 엑셀 파일 다운로드",
            data=excel_bytes,
            file_name=f"{base_fname}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

if df_table_view.empty:
    st.info("현재 필터 조건에 부합하는 종목이 없습니다. 사이드바에서 시가총액·거래대금·추가 필터 조건을 완화해 보세요.")
    st.stop()

column_config = {
    "순위": st.column_config.NumberColumn("순위", width=52, format="%d", pinned=True),
    "종목코드": st.column_config.TextColumn("종목코드", width=78, pinned=True),
    "종목명": st.column_config.TextColumn("종목명", width="medium", pinned=True),
    "시장": st.column_config.TextColumn("시장", width=74),
    "시가총액(억)": st.column_config.NumberColumn("시가총액(억)", format="%,.0f 억", width=105),
    "현재가": st.column_config.NumberColumn("현재가", format="%,.0f 원", width=95),
    "거래량": st.column_config.NumberColumn("거래량", format="%,.0f", width=95),
    "거래대금(억)": st.column_config.NumberColumn("거래대금(억)", format="%,.1f 억", width=102),
    "시작가": st.column_config.NumberColumn("시작가", format="%,.0f 원", width=95),
    "종료가": st.column_config.NumberColumn("종료가", format="%,.0f 원", width=95),
    "지정기간(%)": st.column_config.NumberColumn("지정기간(%)", format="%+.2f%%", width=95),
    "구간최고(%)": st.column_config.NumberColumn("구간최고(%)", format="%+.2f%%", width=95),
    "구간MDD(%)": st.column_config.NumberColumn("구간MDD(%)", format="%+.2f%%", width=95),
    "일평균거래대금(억)": st.column_config.NumberColumn("일평균거래대금(억)", format="%,.1f 억", width=120),
}
for rc in RETURN_COLS:
    short_lbl = rc.replace("(%)", "")
    column_config[rc] = st.column_config.NumberColumn(
        f"{short_lbl}(%)",
        format="%+.2f%%",
        width=76,
    )

st.caption("💡 테이블의 종목 행을 클릭하면 하단의 상세 차트 및 전문가 진단이 해당 종목으로 즉시 전환됩니다. 컬럼 헤더를 클릭해 재정렬할 수도 있습니다.")

selection = st.dataframe(
    df_table_view,
    use_container_width=True,
    height=440,
    hide_index=True,
    column_config=column_config,
    on_select="rerun",
    selection_mode="single-row",
)

if selection and selection.get("selection", {}).get("rows"):
    sel_idx = selection["selection"]["rows"][0]
    if sel_idx < len(df_display):
        st.session_state.selected_stock_code = str(df_display.iloc[sel_idx]["종목코드"])
elif selection and selection.get("rows"):
    sel_idx = selection["rows"][0]
    if sel_idx < len(df_display):
        st.session_state.selected_stock_code = str(df_display.iloc[sel_idx]["종목코드"])


# ==========================================
# 10. 시각화 차트 영역 (Part 1: 시장 흐름 & 주도주 포착)
# ==========================================
st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 24px 0 16px 0;'>", unsafe_allow_html=True)
st.markdown("<div class='section-header'>🧭 시장 흐름 및 주도주·테마 포착 시각화</div>", unsafe_allow_html=True)

tab_overview, tab_heatmap = st.tabs([
    "🏆 TOP 수익률 랭킹 & 단기·중기 모멘텀 맵",
    "🔥 다기간 수익률 히트맵 (주도주 연속성 분석)",
])

with tab_overview:
    col_ov1, col_ov2 = st.columns([5, 5])

    # [차트 A] TOP 15 수평 바 차트
    with col_ov1:
        df_top15 = df_display.head(15).dropna(subset=[sort_col]).iloc[::-1]
        bar_colors = ["#ef4444" if v >= 0 else "#3b82f6" for v in df_top15[sort_col]]

        fig_rank = go.Figure()
        fig_rank.add_trace(
            go.Bar(
                y=df_top15["종목명"],
                x=df_top15[sort_col],
                orientation="h",
                marker=dict(color=bar_colors, line=dict(width=0.8, color="#475569")),
                text=[f"{v:+.2f}%" for v in df_top15[sort_col]],
                textposition="outside",
                customdata=np.stack(
                    [df_top15["종목코드"], df_top15["시장"], df_top15["시가총액(억)"], df_top15["거래대금(억)"]],
                    axis=-1,
                ),
                hovertemplate=(
                    "<b>%{y} (%{customdata[0]})</b> [%{customdata[1]}]<br>"
                    f"{selected_period} 수익률: <b>%{{x:+.2f}}%</b><br>"
                    "시가총액: %{customdata[2]:,.0f}억 | 거래대금: %{customdata[3]:,.1f}억<extra></extra>"
                ),
            )
        )
        fig_rank.update_layout(
            template="plotly_dark",
            paper_bgcolor=STANDARD_CHART_THEME["paper_bgcolor"],
            plot_bgcolor=STANDARD_CHART_THEME["plot_bgcolor"],
            title=dict(
                text=f"<b>🏆 {selected_period} {sort_direction.split()[1]} TOP {len(df_top15)}</b>",
                font=dict(color=STANDARD_CHART_THEME["text_main"], size=14),
                x=0.5,
                xanchor="center",
            ),
            hoverlabel=dict(
                bgcolor=STANDARD_CHART_THEME["hover_bg"],
                bordercolor=STANDARD_CHART_THEME["hover_border"],
                font=dict(color="#FFFFFF", size=12),
            ),
            margin=dict(l=20, r=55, t=55, b=35),
            height=430,
            xaxis=dict(
                title=f"{selected_period} 수익률 (%)",
                gridcolor=STANDARD_CHART_THEME["grid_color"],
                linecolor=STANDARD_CHART_THEME["border_color"],
                zeroline=True,
                zerolinecolor="#64748b",
                tickfont=dict(color=STANDARD_CHART_THEME["text_muted"], size=11),
            ),
            yaxis=dict(
                gridcolor=STANDARD_CHART_THEME["grid_color"],
                linecolor=STANDARD_CHART_THEME["border_color"],
                tickfont=dict(color=STANDARD_CHART_THEME["text_body"], size=11),
            ),
        )
        st.plotly_chart(fig_rank, use_container_width=True)

    # [차트 B] 모멘텀 포지션 맵 (프리셋: 단기 vs 중기 / 지정 기간: 구간 MDD vs 지정기간 수익률)
    with col_ov2:
        if is_custom_mode:
            x_col = "구간MDD(%)"
            y_col = "지정기간(%)"
            tval_col_bubble = "일평균거래대금(억)"
            chart_b_title = f"<b>🧭 리스크-리턴 맵 (구간 MDD vs 지정기간 수익률 · 버블=일평균거래대금)</b>"
            x_axis_title = "구간 최대낙폭 MDD (%)"
            y_axis_title = f"지정기간 수익률 ({actual_start_str}~{actual_end_str}, %)"
            caption_b = "우상단: 낮은 낙폭 + 높은 수익률(효율적 주도주) | 좌상단: 고변동성 급등주 | 좌하단: 변동성 큰 약세주"
        else:
            x_col = "3M(%)" if selected_period in ("3M", "6M", "YTD", "1Y") else "1M(%)"
            y_col = "1M(%)" if selected_period in ("3M", "6M", "YTD", "1Y") else "1W(%)"
            tval_col_bubble = "거래대금(억)"
            chart_b_title = f"<b>🧭 모멘텀 포지션 맵 ({x_col.replace('(%)','')} vs {y_col.replace('(%)','')} · 버블=거래대금)</b>"
            x_axis_title = f"중기 추세 {x_col}"
            y_axis_title = f"단기 탄력 {y_col}"
            caption_b = "우상단(1사분면): 중기+단기 동반 강세(주도주) | 좌상단(2사분면): 바닥 반등·신규 테마 초기 | 우하단(4사분면): 상승 후 숨고르기(눌림목)"

        df_scat = df_display.dropna(subset=[x_col, y_col]).copy()

        fig_mom = go.Figure()
        mkt_palette = {"KOSPI": "#38bdf8", "KOSDAQ": "#f59e0b"}

        for mkt_name in ["KOSPI", "KOSDAQ"]:
            sub = df_scat[df_scat["시장"] == mkt_name]
            if sub.empty:
                continue
            # 버블 크기 정규화 (9 ~ 33px)
            tval_sqrt = np.sqrt(sub[tval_col_bubble].clip(lower=1.0))
            max_s = max(float(tval_sqrt.max()), 1.0)
            sizes = 9 + (tval_sqrt / max_s) * 24

            fig_mom.add_trace(
                go.Scatter(
                    x=sub[x_col],
                    y=sub[y_col],
                    mode="markers+text",
                    name=mkt_name,
                    text=sub["종목명"].where(sub["순위"] <= 12, ""),
                    textposition="top center",
                    textfont=dict(size=10, color="#e2e8f0"),
                    marker=dict(
                        size=sizes,
                        color=mkt_palette[mkt_name],
                        opacity=0.78,
                        line=dict(width=1, color="#f8fafc"),
                    ),
                    customdata=np.stack(
                        [sub["종목코드"], sub["시가총액(억)"], sub[tval_col_bubble], sub[sort_col]],
                        axis=-1,
                    ),
                    hovertemplate=(
                        "<b>%{text}</b> (%{customdata[0]})<br>"
                        f"{x_col}: %{{x:+.2f}}% | {y_col}: %{{y:+.2f}}%<br>"
                        f"{sort_col}: <b>%{{customdata[3]:+.2f}}%</b><br>"
                        "시총: %{customdata[1]:,.0f}억 | 거래대금: %{customdata[2]:,.1f}억<extra></extra>"
                    ),
                )
            )

        fig_mom.add_hline(y=0, line_dash="dot", line_color="#64748b", line_width=1.2)
        fig_mom.add_vline(x=0, line_dash="dot", line_color="#64748b", line_width=1.2)

        fig_mom.update_layout(
            template="plotly_dark",
            paper_bgcolor=STANDARD_CHART_THEME["paper_bgcolor"],
            plot_bgcolor=STANDARD_CHART_THEME["plot_bgcolor"],
            title=dict(
                text=chart_b_title,
                font=dict(color=STANDARD_CHART_THEME["text_main"], size=14),
                x=0.5,
                xanchor="center",
                y=0.96,
                yanchor="top",
            ),
            hoverlabel=dict(
                bgcolor=STANDARD_CHART_THEME["hover_bg"],
                bordercolor=STANDARD_CHART_THEME["hover_border"],
                font=dict(color="#FFFFFF", size=12),
            ),
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="center",
                x=0.5,
                bgcolor=STANDARD_CHART_THEME["legend_bg"],
                bordercolor=STANDARD_CHART_THEME["legend_border"],
                borderwidth=1,
                font=dict(color=STANDARD_CHART_THEME["text_main"], size=11),
            ),
            margin=dict(l=45, r=25, t=84, b=40),
            height=430,
            xaxis=dict(
                title=x_axis_title,
                gridcolor=STANDARD_CHART_THEME["grid_color"],
                linecolor=STANDARD_CHART_THEME["border_color"],
                tickfont=dict(color=STANDARD_CHART_THEME["text_muted"], size=11),
            ),
            yaxis=dict(
                title=y_axis_title,
                gridcolor=STANDARD_CHART_THEME["grid_color"],
                linecolor=STANDARD_CHART_THEME["border_color"],
                tickfont=dict(color=STANDARD_CHART_THEME["text_muted"], size=11),
            ),
        )
        st.plotly_chart(fig_mom, use_container_width=True)
        st.caption(caption_b)

with tab_heatmap:
    df_hm = df_display.head(25).copy()
    z_matrix = df_hm[RETURN_COLS].values
    y_labels = [f"{r['순위']:02d}. {r['종목명']} ({r['시장']})" for _, r in df_hm.iterrows()]
    text_matrix = [[f"{v:+.1f}%" if pd.notna(v) else "-" for v in row] for row in z_matrix]

    fig_hm = go.Figure(
        data=go.Heatmap(
            z=z_matrix[::-1],
            x=RETURN_PERIODS,
            y=y_labels[::-1],
            text=text_matrix[::-1],
            texttemplate="%{text}",
            textfont=dict(size=10, color="#f8fafc"),
            colorscale=[
                [0.0, "#1d4ed8"],
                [0.35, "#1e3a8a"],
                [0.5, "#1e293b"],
                [0.65, "#991b1b"],
                [1.0, "#ef4444"],
            ],
            zmid=0,
            zmin=-30,
            zmax=30,
            colorbar=dict(title="수익률(%)", ticksuffix="%", tickfont=dict(color="#cbd5e1")),
            hovertemplate="<b>%{y}</b><br>기간: %{x}<br>수익률: %{text}<extra></extra>",
        )
    )
    fig_hm.update_layout(
        template="plotly_dark",
        paper_bgcolor=STANDARD_CHART_THEME["paper_bgcolor"],
        plot_bgcolor=STANDARD_CHART_THEME["plot_bgcolor"],
        title=dict(
            text=f"<b>🔥 상위 {len(df_hm)}개 종목 10대 기간 수익률 히트맵 (주도주 연속성 진단)</b>",
            font=dict(color=STANDARD_CHART_THEME["text_main"], size=14),
            x=0.5,
            xanchor="center",
        ),
        margin=dict(l=160, r=30, t=55, b=35),
        height=max(420, len(df_hm) * 23 + 100),
        xaxis=dict(side="top", tickfont=dict(color=STANDARD_CHART_THEME["text_main"], size=11)),
        yaxis=dict(tickfont=dict(color=STANDARD_CHART_THEME["text_body"], size=11)),
    )
    st.plotly_chart(fig_hm, use_container_width=True)


# ==========================================
# 11. 시각화 차트 영역 (Part 2: 선택 종목 상세 분석)
# ==========================================
st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 24px 0 16px 0;'>", unsafe_allow_html=True)
st.markdown("<div class='section-header'>📈 선택한 종목 상세 정보 및 4대 인터랙티브 차트</div>", unsafe_allow_html=True)

stock_option_map = {
    f"{row['종목명']} ({row['종목코드']} · {row['시장']})": str(row["종목코드"])
    for _, row in df_display.iterrows()
}
option_labels = list(stock_option_map.keys())
option_codes = list(stock_option_map.values())

default_idx = 0
if st.session_state.selected_stock_code in option_codes:
    default_idx = option_codes.index(st.session_state.selected_stock_code)

col_sel1, col_sel2 = st.columns([7, 5])
with col_sel1:
    chosen_label = st.selectbox(
        "분석할 종목 선택",
        options=option_labels,
        index=default_idx,
        help="상단 테이블에서 행을 클릭하거나 드롭다운에서 직접 종목을 선택할 수 있습니다.",
    )
    chosen_code = stock_option_map[chosen_label]
    st.session_state.selected_stock_code = chosen_code

with col_sel2:
    if is_custom_mode:
        chart_period_options = ["지정 기간", "3개월", "6개월", "1년", "3년"]
        default_chart_idx = 0
    else:
        chart_period_options = ["3개월", "6개월", "1년", "3년"]
        default_chart_idx = 2
    chart_period_label = st.radio(
        "차트 조회 기간",
        options=chart_period_options,
        index=default_chart_idx,
        horizontal=True,
        help="상세 시계열 차트 및 벤치마크 비교 기간을 설정합니다.",
    )
    use_custom_chart_window = (chart_period_label == "지정 기간")
    chart_months = {"지정 기간": 12, "3개월": 3, "6개월": 6, "1년": 12, "3년": 36}[chart_period_label]

target_row = df_display[df_display["종목코드"] == chosen_code].iloc[0]
chosen_name = str(target_row["종목명"])
chosen_market = str(target_row["시장"])

with st.spinner(f"'{chosen_name}({chosen_code})' 시계열 주가 및 벤치마크 비교 데이터를 불러오는 중..."):
    if use_custom_chart_window:
        df_hist, df_bm, mdd_val, stats = get_cached_stock_history(
            chosen_code, chosen_market, months=12, start_date=actual_start_str, end_date=actual_end_str
        )
        df_flow, flow_summary = get_cached_investor_flow(
            chosen_code, months=12, start_date=actual_start_str, end_date=actual_end_str
        )
    else:
        df_hist, df_bm, mdd_val, stats = get_cached_stock_history(chosen_code, chosen_market, months=chart_months)
        df_flow, flow_summary = get_cached_investor_flow(chosen_code, months=min(chart_months, 12))

# 6열 상세 지표 카드
with st.container(border=True):
    cm1, cm2, cm3, cm4, cm5, cm6 = st.columns(6)
    with cm1:
        st.metric("종목명 (코드)", chosen_name, help=f"종목코드: {chosen_code} | 시장: {chosen_market}")
    with cm2:
        st.metric("현재가 (확정종가)", f"{target_row['현재가']:,.0f}원")
    with cm3:
        mcap_eok = float(target_row["시가총액(억)"])
        mcap_disp = f"{mcap_eok / 10000:,.2f} 조원" if mcap_eok >= 10000 else f"{mcap_eok:,.0f} 억원"
        st.metric("시가총액", mcap_disp)
    with cm4:
        st.metric("일일 거래대금", f"{target_row['거래대금(억)']:,.1f} 억원", help=f"거래량: {target_row['거래량']:,.0f} 주")
    with cm5:
        sel_r = target_row[sort_col]
        st.metric(f"{selected_period} 수익률", f"{sel_r:+.2f}%" if pd.notna(sel_r) else "N/A")
    with cm6:
        h_diff = stats.get("high_diff", np.nan)
        h_str = f"{h_diff:+.1f}%" if pd.notna(h_diff) else "N/A"
        st.metric("52주 고점대비 / MDD", f"{h_str} ({mdd_val:.1f}%)", help=f"52주 고점 대비 괴리율 및 {chart_period_label} 최대낙폭(MDD)")

# 2x2 인터랙티브 차트
col_c1, col_c2 = st.columns(2)

# [차트 1] 주가 & 3대 이동평균선 + 거래량
with col_c1:
    fig1 = make_subplots(
        rows=2,
        cols=1,
        shared_xaxes=True,
        vertical_spacing=0.10,
        subplot_titles=["", "거래량"],
        row_heights=[0.74, 0.26],
    )
    if not df_hist.empty:
        d_strs = [d.strftime("%Y-%m-%d") for d in df_hist.index]
        fig1.add_trace(
            go.Scatter(
                x=d_strs,
                y=df_hist["종가"],
                mode="lines",
                name="종가",
                line=dict(color="#38bdf8", width=2.0),
                hovertemplate="%{y:,.0f}원",
            ),
            row=1,
            col=1,
        )
        for ma_col, ma_lbl, ma_clr, ma_dash in [
            ("MA20", "20일선", "#f59e0b", "dot"),
            ("MA60", "60일선", "#a855f7", "dash"),
            ("MA120", "120일선", "#10b981", "dashdot"),
        ]:
            if ma_col in df_hist.columns and df_hist[ma_col].notna().any():
                fig1.add_trace(
                    go.Scatter(
                        x=d_strs,
                        y=df_hist[ma_col],
                        mode="lines",
                        name=ma_lbl,
                        line=dict(color=ma_clr, width=1.4, dash=ma_dash),
                        hovertemplate="%{y:,.0f}원",
                    ),
                    row=1,
                    col=1,
                )

        vol_colors = [
            "#ef4444" if (i == 0 or df_hist["종가"].iloc[i] >= df_hist["종가"].iloc[i - 1]) else "#3b82f6"
            for i in range(len(df_hist))
        ]
        fig1.add_trace(
            go.Bar(
                x=d_strs,
                y=df_hist["거래량"],
                name="거래량",
                marker=dict(color=vol_colors, opacity=0.72),
                hovertemplate="%{y:,.0f}주",
            ),
            row=2,
            col=1,
        )

        # 주말·공휴일 공백 제거
        dt_all = pd.date_range(start=df_hist.index[0], end=df_hist.index[-1], freq="B")
        exist_set = set(pd.to_datetime(df_hist.index).normalize())
        holidays = [d.strftime("%Y-%m-%d") for d in dt_all if d.normalize() not in exist_set]
        rbreaks = [dict(bounds=["sat", "mon"])]
        if holidays:
            rbreaks.append(dict(values=holidays))
        fig1.update_xaxes(rangebreaks=rbreaks, tickformat="%Y-%m-%d", hoverformat="%Y-%m-%d")

    fig1.update_layout(
        template="plotly_dark",
        paper_bgcolor=STANDARD_CHART_THEME["paper_bgcolor"],
        plot_bgcolor=STANDARD_CHART_THEME["plot_bgcolor"],
        title=dict(
            text=f"<b>📊 {chosen_name} 주가 및 이동평균선 ({chart_period_label})</b>",
            font=dict(color=STANDARD_CHART_THEME["text_main"], size=14),
            x=0.5,
            xanchor="center",
            y=0.97,
            yanchor="top",
        ),
        hovermode="x unified",
        hoverlabel=dict(bgcolor=STANDARD_CHART_THEME["hover_bg"], bordercolor=STANDARD_CHART_THEME["hover_border"], font=dict(color="#FFFFFF", size=12)),
        margin=dict(l=45, r=20, t=84, b=30),
        height=410,
        showlegend=True,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="center",
            x=0.5,
            bgcolor=STANDARD_CHART_THEME["legend_bg"],
            bordercolor=STANDARD_CHART_THEME["legend_border"],
            borderwidth=1,
            font=dict(size=10),
        ),
        xaxis=dict(gridcolor=STANDARD_CHART_THEME["grid_color"], linecolor=STANDARD_CHART_THEME["border_color"]),
        yaxis=dict(gridcolor=STANDARD_CHART_THEME["grid_color"], linecolor=STANDARD_CHART_THEME["border_color"], tickformat=",.0f"),
        xaxis2=dict(gridcolor=STANDARD_CHART_THEME["grid_color"], linecolor=STANDARD_CHART_THEME["border_color"]),
        yaxis2=dict(gridcolor=STANDARD_CHART_THEME["grid_color"], linecolor=STANDARD_CHART_THEME["border_color"], tickformat=",.0f"),
    )
    st.plotly_chart(fig1, use_container_width=True)

# [차트 2] 9대 기간별 수익률 프로필 바 차트
with col_c2:
    raw_rets = [target_row[c] for c in RETURN_COLS]
    clean_rets = [round(float(v), 2) if pd.notna(v) else 0.0 for v in raw_rets]
    bar_clrs = ["#ef4444" if v >= 0 else "#3b82f6" for v in clean_rets]

    fig2 = go.Figure()
    fig2.add_trace(
        go.Bar(
            x=RETURN_PERIODS,
            y=clean_rets,
            text=[f"{v:+.1f}%" if pd.notna(r) else "N/A" for v, r in zip(clean_rets, raw_rets)],
            textposition="outside",
            marker=dict(color=bar_clrs, line=dict(width=1, color="#475569")),
            hovertemplate="<b>기간: %{x}</b><br>수익률: %{y:+.2f}%<extra></extra>",
        )
    )
    fig2.update_layout(
        template="plotly_dark",
        paper_bgcolor=STANDARD_CHART_THEME["paper_bgcolor"],
        plot_bgcolor=STANDARD_CHART_THEME["plot_bgcolor"],
        title=dict(
            text=f"<b>📈 10대 기간별 수익률 프로필 ({chosen_name})</b>",
            font=dict(color=STANDARD_CHART_THEME["text_main"], size=14),
            x=0.5,
            xanchor="center",
        ),
        hoverlabel=dict(bgcolor=STANDARD_CHART_THEME["hover_bg"], bordercolor=STANDARD_CHART_THEME["hover_border"], font=dict(color="#FFFFFF", size=12)),
        margin=dict(l=45, r=20, t=55, b=35),
        height=410,
        xaxis=dict(title="기간", showgrid=False, tickfont=dict(color=STANDARD_CHART_THEME["text_muted"], size=11)),
        yaxis=dict(
            title="수익률 (%)",
            gridcolor=STANDARD_CHART_THEME["grid_color"],
            linecolor=STANDARD_CHART_THEME["border_color"],
            zeroline=True,
            zerolinecolor="#64748b",
            zerolinewidth=1.4,
            tickfont=dict(color=STANDARD_CHART_THEME["text_muted"], size=11),
        ),
    )
    st.plotly_chart(fig2, use_container_width=True)

col_c3, col_c4 = st.columns(2)

# [차트 3] 벤치마크 지수(KOSPI/KOSDAQ) 대비 누적 수익률 비교
with col_c3:
    fig3 = go.Figure()
    bm_name = stats.get("bm_name", "코스피 (KOSPI)")
    if not df_hist.empty and "누적수익률" in df_hist.columns:
        fig3.add_trace(
            go.Scatter(
                x=[d.strftime("%Y-%m-%d") for d in df_hist.index],
                y=df_hist["누적수익률"],
                mode="lines",
                name=chosen_name,
                line=dict(color="#38bdf8", width=2.2),
                hovertemplate="%{y:+.2f}%",
            )
        )
    if not df_bm.empty and "누적수익률" in df_bm.columns:
        fig3.add_trace(
            go.Scatter(
                x=[d.strftime("%Y-%m-%d") for d in df_bm.index],
                y=df_bm["누적수익률"],
                mode="lines",
                name=bm_name,
                line=dict(color="#94a3b8", width=1.6, dash="dash"),
                hovertemplate="%{y:+.2f}%",
            )
        )

    alpha_val = stats.get("cum_return", 0.0) - stats.get("bm_cum_return", 0.0)
    fig3.update_layout(
        template="plotly_dark",
        paper_bgcolor=STANDARD_CHART_THEME["paper_bgcolor"],
        plot_bgcolor=STANDARD_CHART_THEME["plot_bgcolor"],
        title=dict(
            text=f"<b>⚖️ {bm_name} 대비 누적 수익률 ({chart_period_label} · 초과수익 {alpha_val:+.1f}%p)</b>",
            font=dict(color=STANDARD_CHART_THEME["text_main"], size=13),
            x=0.5,
            xanchor="center",
            y=0.96,
            yanchor="top",
        ),
        hovermode="x unified",
        hoverlabel=dict(bgcolor=STANDARD_CHART_THEME["hover_bg"], bordercolor=STANDARD_CHART_THEME["hover_border"], font=dict(color="#FFFFFF", size=12)),
        margin=dict(l=45, r=20, t=84, b=35),
        height=390,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="center",
            x=0.5,
            bgcolor=STANDARD_CHART_THEME["legend_bg"],
            bordercolor=STANDARD_CHART_THEME["legend_border"],
            borderwidth=1,
            font=dict(size=10),
        ),
        xaxis=dict(gridcolor=STANDARD_CHART_THEME["grid_color"], tickformat="%Y-%m-%d", hoverformat="%Y-%m-%d"),
        yaxis=dict(
            title="누적 수익률 (%)",
            gridcolor=STANDARD_CHART_THEME["grid_color"],
            zeroline=True,
            zerolinecolor="#64748b",
            tickformat="+.1f",
        ),
    )
    st.plotly_chart(fig3, use_container_width=True)

# [차트 4] 고점 대비 낙폭(Drawdown) 및 MDD 리스크 차트
with col_c4:
    fig4 = go.Figure()
    if not df_hist.empty and "낙폭(Drawdown)" in df_hist.columns:
        fig4.add_trace(
            go.Scatter(
                x=[d.strftime("%Y-%m-%d") for d in df_hist.index],
                y=df_hist["낙폭(Drawdown)"],
                mode="lines",
                name="고점 대비 낙폭",
                line=dict(color="#ef4444", width=1.6),
                fill="tozeroy",
                fillcolor="rgba(239, 68, 68, 0.24)",
                hovertemplate="%{y:.2f}%",
            )
        )
    fig4.update_layout(
        template="plotly_dark",
        paper_bgcolor=STANDARD_CHART_THEME["paper_bgcolor"],
        plot_bgcolor=STANDARD_CHART_THEME["plot_bgcolor"],
        title=dict(
            text=f"<b>⚠️ 고점 대비 낙폭(Drawdown) 및 MDD ({chart_period_label} · MDD {mdd_val:.2f}%)</b>",
            font=dict(color=STANDARD_CHART_THEME["text_main"], size=13),
            x=0.5,
            xanchor="center",
        ),
        hovermode="x unified",
        hoverlabel=dict(bgcolor=STANDARD_CHART_THEME["hover_bg"], bordercolor=STANDARD_CHART_THEME["hover_border"], font=dict(color="#FFFFFF", size=12)),
        margin=dict(l=45, r=20, t=55, b=35),
        height=390,
        showlegend=False,
        xaxis=dict(gridcolor=STANDARD_CHART_THEME["grid_color"], tickformat="%Y-%m-%d", hoverformat="%Y-%m-%d"),
        yaxis=dict(
            title="고점 대비 하락률 (%)",
            gridcolor=STANDARD_CHART_THEME["grid_color"],
            zeroline=True,
            zerolinecolor="#64748b",
            tickformat=".1f",
        ),
    )
    st.plotly_chart(fig4, use_container_width=True)

# [차트 5] 투자자별 누적 수급 추이 (Parquet 수급 데이터 보유 종목)
if not df_flow.empty and flow_summary:
    fig5 = go.Figure()
    flow_dates = [d.strftime("%Y-%m-%d") for d in df_flow.index]
    for col_key, label_txt, line_clr, line_w, line_dash in [
        ("frgn_cum", "외국인 누적", "#ef4444", 2.2, "solid"),
        ("orgn_cum", "기관 누적", "#f59e0b", 2.2, "solid"),
        ("ind_cum", "개인 누적", "#38bdf8", 1.6, "dot"),
        ("penfnd_cum", "연기금 누적", "#10b981", 1.5, "dash"),
        ("samo_cum", "사모펀드 누적", "#a855f7", 1.4, "dashdot"),
    ]:
        if col_key in df_flow.columns:
            fig5.add_trace(
                go.Scatter(
                    x=flow_dates,
                    y=df_flow[col_key],
                    mode="lines",
                    name=label_txt,
                    line=dict(color=line_clr, width=line_w, dash=line_dash),
                    hovertemplate="%{y:+,.1f}억",
                )
            )

    f5d = flow_summary.get("frgn_5d", 0.0)
    o5d = flow_summary.get("orgn_5d", 0.0)
    f20d = flow_summary.get("frgn_20d", 0.0)
    o20d = flow_summary.get("orgn_20d", 0.0)
    flow_dt = flow_summary.get("latest_date", "")

    fig5.update_layout(
        template="plotly_dark",
        paper_bgcolor=STANDARD_CHART_THEME["paper_bgcolor"],
        plot_bgcolor=STANDARD_CHART_THEME["plot_bgcolor"],
        title=dict(
            text=(
                f"<b>🏦 투자자별 누적 순매수 추이 ({chosen_name} · 기준일 {flow_dt})</b>"
                f"<br><span style='font-size:11px; color:#94a3b8;'>최근 5일: 외국인 {f5d:+,.1f}억 / 기관 {o5d:+,.1f}억 &nbsp;|&nbsp; 최근 20일: 외국인 {f20d:+,.1f}억 / 기관 {o20d:+,.1f}억</span>"
            ),
            font=dict(color=STANDARD_CHART_THEME["text_main"], size=13),
            x=0.5,
            xanchor="center",
            y=0.96,
            yanchor="top",
        ),
        hovermode="x unified",
        hoverlabel=dict(bgcolor=STANDARD_CHART_THEME["hover_bg"], bordercolor=STANDARD_CHART_THEME["hover_border"], font=dict(color="#FFFFFF", size=12)),
        margin=dict(l=50, r=25, t=106, b=35),
        height=380,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="center",
            x=0.5,
            bgcolor=STANDARD_CHART_THEME["legend_bg"],
            bordercolor=STANDARD_CHART_THEME["legend_border"],
            borderwidth=1,
            font=dict(size=11),
        ),
        xaxis=dict(gridcolor=STANDARD_CHART_THEME["grid_color"], tickformat="%Y-%m-%d", hoverformat="%Y-%m-%d"),
        yaxis=dict(
            title="누적 순매수 (억 원)",
            gridcolor=STANDARD_CHART_THEME["grid_color"],
            zeroline=True,
            zerolinecolor="#64748b",
            tickformat="+,.0f",
        ),
    )
    st.plotly_chart(fig5, use_container_width=True)


# ==========================================
# 12. 전문가 종합 종목 진단 카드 (3열)
# ==========================================
st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 20px 0 14px 0;'>", unsafe_allow_html=True)
st.markdown(f"<div class='section-header'>💡 전문가 종합 종목 진단 — {chosen_name} ({chosen_code})</div>", unsafe_allow_html=True)

col_d1, col_d2, col_d3 = st.columns(3)

r1w = target_row["1W(%)"]
r1m = target_row["1M(%)"]
r3m = target_row["3M(%)"]
tval_eok = float(target_row["거래대금(억)"])
mcap_eok = max(float(target_row["시가총액(억)"]), 1.0)
turnover_pct = (tval_eok / mcap_eok) * 100.0

with col_d1:
    with st.container(border=True):
        st.markdown("<div class='subsection-header'><span>⚡</span> 모멘텀 및 추세 구간 진단</div>", unsafe_allow_html=True)
        if pd.notna(r1w) and pd.notna(r1m) and pd.notna(r3m) and r1w > 0 and r1m > 5 and r3m > 10:
            st.markdown(
                "<span class='badge-bull'>강력 주도주 추세</span><br><br>"
                f"1주({r1w:+.1f}%), 1개월({r1m:+.1f}%), 3개월({r3m:+.1f}%) 수익률이 모두 우상향하는 **추세 가속 국면**입니다. "
                "시장 대비 초과수익(Alpha)이 발생 중이며, 단기 이평선 지지 여부를 활용한 추세 추종 전략이 유효합니다.",
                unsafe_allow_html=True,
            )
        elif pd.notna(r1w) and pd.notna(r1m) and r1w > 3 and r1m <= 0:
            st.markdown(
                "<span class='badge-gold'>신규 테마 / 단기 반등 초기</span><br><br>"
                f"중기 조정({r1m:+.1f}%) 이후 최근 1주간 **{r1w:+.1f}%** 강한 반등이 포착되었습니다. "
                "거래대금 동반 여부가 확인된다면 바닥 탈출 또는 신규 테마 형성 초기 신호로 주목할 구간입니다.",
                unsafe_allow_html=True,
            )
        elif pd.notna(r1w) and pd.notna(r1m) and r1w < 0 and r1m > 10:
            st.markdown(
                "<span class='badge-neutral'>상승 추세 중 눌림목</span><br><br>"
                f"1개월 기준 **{r1m:+.1f}%** 강세를 보였으나 최근 1주간 **{r1w:+.1f}%** 숨고르기를 진행 중입니다. "
                "20일 이동평균선 부근 지지 확인 시 분할 진입 후보로 검토할 수 있습니다.",
                unsafe_allow_html=True,
            )
        else:
            r1w_txt = f"{r1w:+.1f}%" if pd.notna(r1w) else "N/A"
            st.markdown(
                "<span class='badge-bear'>횡보 또는 약세 국면</span><br><br>"
                f"단기({r1w_txt}) 및 중기 흐름이 혼조·약세 구간입니다. "
                "추세 전환과 거래대금 유입이 확인될 때까지 보수적인 관망이 권장됩니다.",
                unsafe_allow_html=True,
            )

with col_d2:
    with st.container(border=True):
        st.markdown("<div class='subsection-header'><span>💧</span> 유동성 및 수급 활성도 진단</div>", unsafe_allow_html=True)
        if tval_eok >= 1000:
            liq_badge = "<span class='badge-bull'>초대형 시장 자금 집중</span>"
            liq_desc = f"일일 거래대금 **{tval_eok:,.1f}억 원** (회전율 **{turnover_pct:.2f}%**)으로 시장 주도 자금이 집중되고 있습니다."
        elif tval_eok >= 100:
            liq_badge = "<span class='badge-neutral'>우수한 매매 유동성</span>"
            liq_desc = f"일일 거래대금 **{tval_eok:,.1f}억 원** (회전율 **{turnover_pct:.2f}%**)으로 원활한 진입·청산이 가능합니다."
        else:
            liq_badge = "<span class='badge-gold'>중소형·저유동성 주의</span>"
            liq_desc = f"일일 거래대금 **{tval_eok:,.1f}억 원** (회전율 **{turnover_pct:.2f}%**)으로 지정가 분할 매매를 권장합니다."

        flow_extra = ""
        if flow_summary:
            f20 = flow_summary.get("frgn_20d", 0.0)
            o20 = flow_summary.get("orgn_20d", 0.0)
            if f20 > 0 and o20 > 0:
                flow_tag = "🔥 **외국인·기관 쌍끌이 매집**"
            elif f20 > 0 and o20 <= 0:
                flow_tag = "🌐 **외국인 중심 매집**"
            elif f20 <= 0 and o20 > 0:
                flow_tag = "🏛️ **기관 중심 매집**"
            else:
                flow_tag = "❄️ **외국인·기관 동반 순매도 주의**"
            flow_extra = f"<br><br>{flow_tag} (20일 누적: 외국인 `{f20:+,.1f}억` / 기관 `{o20:+,.1f}억`)"

        st.markdown(f"{liq_badge}<br><br>{liq_desc}{flow_extra}", unsafe_allow_html=True)

with col_d3:
    with st.container(border=True):
        st.markdown("<div class='subsection-header'><span>⚠️</span> 리스크 및 52주 위치 진단</div>", unsafe_allow_html=True)
        h_diff = stats.get("high_diff", np.nan)
        ma20_ok = stats.get("ma20_above")
        ma60_ok = stats.get("ma60_above")
        ma_txt = "20·60일선 상회(정배열)" if (ma20_ok and ma60_ok) else ("20일선 상회" if ma20_ok else "20일선 하회")
        if pd.notna(h_diff) and h_diff >= -5.0:
            risk_badge = "<span class='badge-bull'>52주 신고가 근접</span>"
            risk_desc = f"52주 고점 대비 **{h_diff:+.1f}%** 위치({ma_txt})이며 {chart_period_label} MDD는 **{mdd_val:.1f}%**입니다. 매물대 부담이 적은 돌파 구간이나 단기 추격 매수 시 변동성 관리가 필요합니다."
        elif pd.notna(h_diff) and h_diff >= -20.0:
            risk_badge = "<span class='badge-neutral'>안정적 추세 영역</span>"
            risk_desc = f"52주 고점 대비 **{h_diff:+.1f}%** 위치({ma_txt}), {chart_period_label} MDD **{mdd_val:.1f}%**로 과열 부담이 상대적으로 제한적인 구간입니다."
        else:
            risk_badge = "<span class='badge-bear'>고점 대비 큰 낙폭</span>"
            h_disp = f"{h_diff:+.1f}%" if pd.notna(h_diff) else "N/A"
            risk_desc = f"52주 고점 대비 **{h_disp}** ({ma_txt}), {chart_period_label} MDD **{mdd_val:.1f}%**로 상단 저항 매물이 두꺼울 수 있어 리스크 관리가 중요합니다."
        st.markdown(f"{risk_badge}<br><br>{risk_desc}", unsafe_allow_html=True)


# ==========================================
# 13. 하단 투자 유의사항 공통 푸터 (가이드 01)
# ==========================================
st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 30px 0 10px 0;'>", unsafe_allow_html=True)
st.markdown(
    "<div style='text-align: center; color: #64748b; font-size: 0.8rem; margin-top: 8px; margin-bottom: 24px; line-height: 1.6;'>"
    "⚠️ 본 서비스에서 제공하는 모든 정보는 투자 참고용이며, 투자의 최종 결정과 책임은 투자자 본인에게 있습니다."
    "</div>",
    unsafe_allow_html=True,
)
