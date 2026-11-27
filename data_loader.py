"""
data_loader.py
한국(K Market) 및 미국(US Market) 증시 ETF 데이터의 하이브리드 캐시 로딩,
시계열 주가 및 벤치마크/MDD 분석 지표 산출, 고품질 서식 적용 엑셀 다운로드를 제공하는 모듈.
"""

import os
import io
import re
import json
import sqlite3
import importlib
import datetime
import xml.etree.ElementTree as et
KST = datetime.timezone(datetime.timedelta(hours=9))
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import yfinance as yf
try:
    import FinanceDataReader as fdr
except Exception:
    fdr = None

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
CACHE_DIR = os.path.join(CURRENT_DIR, "cache")
os.makedirs(CACHE_DIR, exist_ok=True)
MASTER_FILE = os.path.join(CURRENT_DIR, "etf_master_data.csv")
META_FILE = os.path.join(CURRENT_DIR, "etf_master_meta.json")

import requests

# ==========================================
# 중앙 SQLite DB 및 KIS 토큰 연동 헬퍼
# ==========================================
def get_db_path():
    """로컬 및 오라클 서버 환경의 krx_market_cache.db 파일 경로를 탐색하여 반환합니다."""
    candidates = [
        os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "00 Bookmarks", "data", "krx_market_cache.db"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "00 Bookmarks", "data", "krx_market_cache.db"),
        os.path.join("/home/ubuntu/apps", "data", "krx_market_cache.db"),
        r"D:\AI Investing\00 Bookmarks\data\krx_market_cache.db"
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None

def get_db_status():
    """중앙 SQLite DB 연결 상태 및 최신 수집 일자를 반환합니다."""
    db_path = get_db_path()
    if not db_path:
        return {'connected': False, 'date': None, 'path': None}
    try:
        conn = sqlite3.connect(db_path)
        c = conn.cursor()
        c.execute("SELECT MAX(date) FROM stock_daily_market;")
        row = c.fetchone()
        conn.close()
        if row and row[0]:
            d_str = str(row[0])
            d_fmt = f"{d_str[:4]}-{d_str[4:6]}-{d_str[6:]}" if len(d_str) == 8 else d_str
            return {'connected': True, 'date': d_fmt, 'path': db_path}
    except Exception as e:
        print(f"DB status error: {e}")
    return {'connected': False, 'date': None, 'path': db_path}

def get_kis_token_status():
    """로컬 및 오라클 서버의 KIS 공용 토큰(kis_token.json) 유효성 및 만료 일시를 확인합니다."""
    candidates = [
        os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "00 API Key", "kis_token.json"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "00 API Key", "kis_token.json"),
        os.path.join("/home/ubuntu/apps", "kis_token.json"),
        r"D:\AI Investing\00 API Key\kis_token.json"
    ]
    for p in candidates:
        if os.path.exists(p):
            try:
                with open(p, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                exp = data.get('expires_at')
                token = data.get('access_token')
                if token and exp:
                    now_ts = datetime.datetime.now().timestamp()
                    if exp > now_ts:
                        exp_str = datetime.datetime.fromtimestamp(exp).strftime('%Y-%m-%d %H:%M')
                        return {'available': True, 'expires_at_str': exp_str, 'path': p}
            except Exception:
                pass
    return {'available': False, 'expires_at_str': None, 'path': None}

def fetch_kr_history_naver(code, count=300):
    """
    네이버 fchart API를 통해 국내 ETF의 일별 OHLCV 시계열을 수집 (인증/키 불필요, 0.1초 소요).
    """
    url = f"https://fchart.stock.naver.com/sise.nhn?symbol={str(code).zfill(6)}&timeframe=day&count={count}&requestType=0"
    try:
        r = requests.get(url, timeout=3)
        root = et.fromstring(r.text)
        rows = []
        for item in root.findall('.//item'):
            data = item.get('data', '').split('|')
            if len(data) >= 5:
                d_str = data[0]
                d_fmt = f"{d_str[:4]}-{d_str[4:6]}-{d_str[6:]}" if len(d_str) == 8 else d_str
                rows.append({
                    'Date': pd.to_datetime(d_fmt),
                    'Close': float(data[4]),
                    'Volume': float(data[5]) if len(data) > 5 else 0.0
                })
        if rows:
            return pd.DataFrame(rows).set_index('Date').sort_index()
    except Exception as e:
        print(f"[fetch_kr_history_naver] {code} 수집 실패: {e}")
    return pd.DataFrame()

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
    '20271011', '20271225', '20271231'
}

# 미국 증시(NYSE/NASDAQ) 정규 휴장일 (2024~2027)
US_HOLIDAYS = {
    # 2024
    '20240101', '20240115', '20240219', '20240329', '20240527', '20240619', '20240704', '20240902', '20241128', '20241225',
    # 2025
    '20250101', '20250120', '20250217', '20250418', '20250526', '20250619', '20250704', '20250901', '20251127', '20251225',
    # 2026
    '20260101', '20260119', '20260216', '20260403', '20260525', '20260619', '20260703', '20260907', '20261126', '20261225',
    # 2027
    '20270101', '20270118', '20270215', '20270326', '20270531', '20270618', '20270705', '20270906', '20271125', '20271224'
}

def is_us_trading_day(date_val) -> bool:
    """주어진 날짜가 미국 증시 정규 거래일인지 판별합니다."""
    clean_date = str(date_val).replace('-', '').strip()
    try:
        dt = datetime.datetime.strptime(clean_date, "%Y%m%d")
        return (dt.weekday() < 5) and (clean_date not in US_HOLIDAYS)
    except Exception:
        return False

def is_any_market_trading_day(date_val) -> bool:
    """한국거래소 또는 미국 증시 중 최소 한 곳이라도 정규 개장한 날인지 판별합니다."""
    return is_krx_trading_day(date_val) or is_us_trading_day(date_val)

_CACHED_TRADING_DAYS = None

def get_krx_trading_days(count=120):
    """
    한국거래소(KRX)의 실제 거래일(개장일) 목록을 반환합니다.
    1. 네이버 증시 API를 통해 실시간 실제 거래일 리스트를 우선 확보
    2. 실패 시 사전 정의된 휴장일 캘린더 및 주말 제외 알고리즘으로 폴백
    """
    global _CACHED_TRADING_DAYS
    if _CACHED_TRADING_DAYS is not None and len(_CACHED_TRADING_DAYS) >= count:
        return _CACHED_TRADING_DAYS
        
    days = []
    headers = {'User-Agent': 'Mozilla/5.0'}
    pages_needed = (count + 59) // 60
    for page in range(1, pages_needed + 1):
        try:
            url = f'https://m.stock.naver.com/api/stock/005930/price?pageSize=60&page={page}'
            r = requests.get(url, headers=headers, timeout=3)
            if r.status_code == 200:
                items = r.json()
                if items and isinstance(items, list):
                    days.extend([
                        item['localTradedAt'].replace('-', '')
                        for item in items
                        if isinstance(item, dict) and 'localTradedAt' in item
                    ])
                else:
                    break
        except Exception:
            pass
            
    if days:
        _CACHED_TRADING_DAYS = sorted(list(set(days)))
        return _CACHED_TRADING_DAYS
        
    fallback_days = []
    now_utc = datetime.datetime.now(datetime.timezone.utc)
    now_kst = now_utc + datetime.timedelta(hours=9)
    d = now_kst
    for _ in range(count * 3):
        d_str = d.strftime('%Y%m%d')
        if d.weekday() < 5 and d_str not in KRX_HOLIDAYS:
            fallback_days.append(d_str)
            if len(fallback_days) >= count:
                break
        d -= datetime.timedelta(days=1)
        
    _CACHED_TRADING_DAYS = sorted(fallback_days)
    return _CACHED_TRADING_DAYS

def is_krx_trading_day(date_str):
    """주어진 날짜(YYYYMMDD 또는 YYYY-MM-DD)가 실제 거래일인지 판별합니다."""
    clean_date = str(date_str).replace('-', '')
    trading_days = get_krx_trading_days(120)
    if clean_date in trading_days:
        return True
    try:
        dt = datetime.datetime.strptime(clean_date, "%Y%m%d")
        return (dt.weekday() < 5) and (clean_date not in KRX_HOLIDAYS)
    except:
        return False

def get_latest_business_date(target_date: str = None, market: str = 'ANY', **kwargs) -> str:
    """
    시장 구분('K Market'/'KRX', 'US Market'/'US', 'ANY')에 맞춰
    가장 최근 거래 완료된 실제 영업일 YYYY-MM-DD 반환.
    - target_date 지정 시: 해당 날짜 이하에서 해당 시장의 최신 거래일로 자동 보정
    - target_date 미지정 시:
        한국 시장: 16:00 KST 이후 당일 확정, 미도달/휴장 시 직전 영업일
        미국 시장: 06:00 KST 이후 익일 확정, 미도달/휴장 시 직전 영업일
        ANY: 양국 중 최소 한 곳 개장 마감일
    - kwargs 및 위치 인자 유연성 지원
    """
    if 'market' in kwargs:
        market = kwargs['market']
    if 'target_date' in kwargs:
        target_date = kwargs['target_date']

    # 첫 번째 위치 인자로 market 문자열('K Market', 'US Market', 'KRX' 등)이 넘어온 경우 자동 스왑
    if target_date and any(m in str(target_date).upper() for m in ['K MARKET', 'US MARKET', 'KRX', 'US', 'ANY', '한국', '미국', 'KOREA', 'AMERICA']):
        market = target_date
        target_date = None

    now_utc = datetime.datetime.now(datetime.timezone.utc)
    now_kst = now_utc + datetime.timedelta(hours=9)
    today = now_kst.date()

    norm_m = 'KRX' if any(k in str(market) for k in ['K Market', 'KRX', '한국']) else ('US' if any(u in str(market) for u in ['US Market', 'US', '미국']) else 'ANY')

    if target_date:
        if isinstance(target_date, str):
            clean_date = target_date.replace('-', '').strip()
            dt = datetime.datetime.strptime(clean_date, "%Y%m%d").date()
        elif isinstance(target_date, datetime.date):
            dt = target_date
        else:
            dt = today
        for _ in range(60):
            if norm_m == 'KRX' and is_krx_trading_day(dt):
                return dt.strftime("%Y-%m-%d")
            elif norm_m == 'US' and is_us_trading_day(dt):
                return dt.strftime("%Y-%m-%d")
            elif norm_m == 'ANY' and is_any_market_trading_day(dt):
                return dt.strftime("%Y-%m-%d")
            dt -= datetime.timedelta(days=1)
        return today.strftime("%Y-%m-%d")

    # 1. 한국 시장 당일 마감 확인
    if norm_m in ['KRX', 'ANY']:
        if now_kst.hour >= 16 and is_krx_trading_day(today):
            return today.strftime("%Y-%m-%d")

    # 2. 어제 및 그 이전 영업일 탐색
    d = today - datetime.timedelta(days=1)
    for _ in range(60):
        if norm_m == 'US':
            if is_us_trading_day(d):
                if d == (today - datetime.timedelta(days=1)) and now_kst.hour < 6:
                    d -= datetime.timedelta(days=1)
                    continue
                return d.strftime("%Y-%m-%d")
        elif norm_m == 'KRX':
            if is_krx_trading_day(d):
                return d.strftime("%Y-%m-%d")
        else: # 'ANY'
            if is_us_trading_day(d):
                if not (d == (today - datetime.timedelta(days=1)) and now_kst.hour < 6):
                    return d.strftime("%Y-%m-%d")
                elif is_krx_trading_day(d):
                    return d.strftime("%Y-%m-%d")
            elif is_krx_trading_day(d):
                return d.strftime("%Y-%m-%d")
        d -= datetime.timedelta(days=1)

    return (today - datetime.timedelta(days=1)).strftime("%Y-%m-%d")


def is_cache_available(target_date: str = None) -> bool:
    """지정된 영업일(기본: 최신 영업일)의 캐시 파일 또는 마스터 파일이 유효한지 확인"""
    if not target_date:
        target_date = get_latest_business_date()
    today_clean = target_date.replace('-', '')
    cache_path = os.path.join(CACHE_DIR, f"etf_summary_{today_clean}.csv")
    if os.path.exists(cache_path) and os.path.getsize(cache_path) > 10000:
        return True

    # 캐시 파일이 없더라도 번들된 마스터 파일과 메타데이터가 최신 영업일과 일치하면 캐시 유효로 판정
    if os.path.exists(MASTER_FILE) and os.path.getsize(MASTER_FILE) > 10000:
        meta_date = get_fallback_data_date()
        if meta_date == target_date:
            return True

    return False


def cleanup_old_caches(keep_count: int = 5):
    """디스크 공간 절약을 위해 최근 keep_count개 이외의 오래된 캐시 파일 자동 삭제"""
    try:
        if not os.path.exists(CACHE_DIR):
            return
        files = [f for f in os.listdir(CACHE_DIR) if f.startswith("etf_summary_") and f.endswith(".csv")]
        files.sort(reverse=True) # 최신순 정렬
        for old_f in files[keep_count:]:
            old_path = os.path.join(CACHE_DIR, old_f)
            try:
                os.remove(old_path)
            except Exception:
                pass
    except Exception as e:
        print(f"[data_loader] 구형 캐시 정리 실패: {e}")


def get_fallback_data_date(market: str = 'ANY') -> str:
    """캐시 또는 마스터 메타 파일로부터 실제 데이터의 기준 날짜를 정확히 추정"""
    try:
        # 1. 메타 파일이 존재하면 저장된 기준일 우선 반환
        if os.path.exists(META_FILE):
            try:
                with open(META_FILE, 'r', encoding='utf-8') as f:
                    meta = json.load(f)
                    if any(k in str(market) for k in ['K Market', 'KRX', '한국']) and meta.get("kr_target_date"):
                        return meta["kr_target_date"]
                    elif any(u in str(market) for u in ['US Market', 'US', '미국']) and meta.get("us_target_date"):
                        return meta["us_target_date"]
                    if meta.get("target_date"):
                        return meta["target_date"]
            except Exception:
                pass

        # 2. 캐시 디렉토리 내 최신 파일명에서 날짜 파싱
        if os.path.exists(CACHE_DIR):
            files = [f for f in os.listdir(CACHE_DIR) if f.startswith("etf_summary_") and f.endswith(".csv")]
            files.sort(reverse=True)
            if files:
                # etf_summary_YYYYMMDD.csv 에서 날짜 파싱
                dt_str = files[0].replace("etf_summary_", "").replace(".csv", "")
                if len(dt_str) == 8:
                    return f"{dt_str[:4]}-{dt_str[4:6]}-{dt_str[6:8]}"

        # 3. 최후의 수단: 파일 mtime
        if os.path.exists(MASTER_FILE):
            mtime = os.path.getmtime(MASTER_FILE)
            return datetime.datetime.fromtimestamp(mtime).strftime('%Y-%m-%d')
    except Exception:
        pass
    return "이전"


def _ensure_1d_col(df: pd.DataFrame) -> pd.DataFrame:
    if df is not None and not df.empty and '1D(%)' not in df.columns:
        if '거래대금' in df.columns:
            loc = df.columns.get_loc('거래대금') + 1
            df.insert(loc, '1D(%)', np.nan)
        else:
            df['1D(%)'] = np.nan
    return df


def load_etf_data(force_refresh=False):
    """
    K Market 및 US Market 전체 ETF 데이터를 로드합니다.
    - 1순위: 최신 영업일의 캐시 파일이 존재하면 0.1초 즉시 반환.
    - 2순위: 일반 부팅 시(force_refresh=False), 번들된 마스터 파일(etf_master_data.csv)이 존재하면
             웹 크롤링 블로킹 없이 0.1초 즉시 반환하여 무한 로딩/행(hang) 방지.
    - 3순위: 사용자가 사이드바의 '🔄 Update' 버튼을 명시적으로 눌렀을 경우(force_refresh=True)에만
             build_master_data 모듈을 호출하여 최신 데이터를 수집/구축 후 반환.
    - 4순위: 외부 통신 장애로 수집 실패 시 기존 마스터 파일을 Fallback으로 로드.
    반환값: (df_all, target_date_str, is_fallback)
    """
    target_date = get_latest_business_date()
    today_clean = target_date.replace('-', '')
    cache_path = os.path.join(CACHE_DIR, f"etf_summary_{today_clean}.csv")

    # 1. 최신 영업일 캐시 파일이 이미 존재하는 경우 -> 초고속 반환
    if not force_refresh and os.path.exists(cache_path):
        try:
            df = pd.read_csv(cache_path, dtype={'코드/티커': str}, encoding='utf-8-sig')
            if not df.empty and len(df) >= 100:
                return _ensure_1d_col(df), target_date, False
        except Exception as e:
            print(f"[data_loader] 당일 캐시 로드 오류: {e}")

    # 2. 일반 부팅 시(force_refresh=False): 번들된 마스터 파일(etf_master_data.csv)이 있으면 즉시 반환!
    #    (Streamlit Cloud 서버 재부팅 시 수 분간의 웹 스크래핑으로 인한 스피너 무한 대기 100% 방지)
    if not force_refresh and os.path.exists(MASTER_FILE):
        try:
            df = pd.read_csv(MASTER_FILE, dtype={'코드/티커': str}, encoding='utf-8-sig')
            if not df.empty and len(df) >= 100:
                master_date = get_fallback_data_date()
                is_fallback = (master_date != target_date)
                # 캐시 디렉토리에 복사해두어 이후 접근 가속화
                try:
                    if not os.path.exists(cache_path) and not is_fallback:
                        df.to_csv(cache_path, index=False, encoding='utf-8-sig')
                except Exception:
                    pass
                return _ensure_1d_col(df), master_date, is_fallback
        except Exception as e:
            print(f"[data_loader] 마스터 파일 로드 실패: {e}")

    # 3. 사용자가 사이드바의 '🔄 Update' 버튼을 명시적으로 눌렀거나 마스터 파일조차 없는 경우에만 수집 실행
    print(f"[data_loader] 최신 영업일({target_date}) 데이터 구축 엔진 가동 (force_refresh={force_refresh})...")
    build_success = False
    try:
        import build_master_data
        importlib.reload(build_master_data)
        build_success = build_master_data.main()
    except Exception as e:
        print(f"[data_loader] 최신 데이터 자동 수집 중 예외 발생: {e}")

    # 수집 완료 후 생성된 최신 캐시 로드
    if os.path.exists(cache_path):
        try:
            df = pd.read_csv(cache_path, dtype={'코드/티커': str}, encoding='utf-8-sig')
            if not df.empty and len(df) >= 100:
                cleanup_old_caches(keep_count=5)
                return _ensure_1d_col(df), target_date, False
        except Exception as e:
            print(f"[data_loader] 새로 생성된 캐시 로드 실패: {e}")

    # 4. 비상 대비 Fallback: 외부 API 차단/네트워크 단절 등으로 당일 수집 실패 시
    print("[data_loader] ⚠️ 최신 데이터 수집 실패로 기존 마스터 파일(Fallback) 로드를 시도합니다.")
    fallback_date = get_fallback_data_date()
    if os.path.exists(MASTER_FILE):
        try:
            df = pd.read_csv(MASTER_FILE, dtype={'코드/티커': str}, encoding='utf-8-sig')
            if not df.empty and len(df) >= 100:
                return _ensure_1d_col(df), fallback_date, True
        except Exception as e:
            print(f"[data_loader] Fallback 마스터 파일 로드 실패: {e}")

    return pd.DataFrame(), target_date, True


def load_etf_history(ticker: str, market: str, months: int = 12):
    """
    선택된 ETF의 시계열 주가(종가, MA20, MA60, MA120, 거래량)와
    벤치마크 지수(K Market: KODEX 200, US Market: SPY)의 비교 수익률 및 MDD 계산.
    반환값: (df_history, df_benchmark, mdd_percent, summary_stats)
    """
    days = int(months * 30.5 + 40)
    start_date = (datetime.datetime.now(KST) - datetime.timedelta(days=days)).strftime('%Y-%m-%d')
    end_date = (datetime.datetime.now(KST) + datetime.timedelta(days=1)).strftime('%Y-%m-%d')
    is_kr = any(k in str(market) for k in ['K Market', 'KRX', '한국'])
    bm_ticker = "069500" if is_kr else "SPY"
    bm_name = "코스피 200 (KODEX 200)" if is_kr else "S&P 500 (SPY)"

    df_hist = pd.DataFrame()
    df_bm = pd.DataFrame()

    # 1. 대상 ETF 주가 수집
    try:
        if is_kr:
            # 1순위: 네이버 fchart 직결 수집 (0.1초 고속 수집)
            count_days = int(months * 25 + 30)
            df_hist = fetch_kr_history_naver(ticker, count=count_days)
            if df_hist is None or df_hist.empty or len(df_hist) < 2:
                if fdr is not None:
                    df_hist = fdr.DataReader(ticker, start_date)
            if df_hist is None or df_hist.empty:
                # yfinance fallback
                t_ks = f"{ticker}.KS"
                df_hist = yf.download(t_ks, start=start_date, end=end_date, progress=False)
        else:
            df_hist = yf.download(ticker, start=start_date, end=end_date, progress=False)
            if isinstance(df_hist.columns, pd.MultiIndex):
                df_hist = df_hist.xs(ticker, axis=1, level=1) if ticker in df_hist.columns.levels[1] else df_hist
    except Exception as e:
        print(f"[data_loader] {ticker} 주가 로드 실패: {e}")

    # 2. 벤치마크 주가 수집
    try:
        if is_kr:
            count_days = int(months * 25 + 30)
            df_bm = fetch_kr_history_naver(bm_ticker, count=count_days)
            if df_bm is None or df_bm.empty or len(df_bm) < 2:
                if fdr is not None:
                    df_bm = fdr.DataReader(bm_ticker, start_date)
            if df_bm is None or df_bm.empty:
                df_bm = yf.download(f"{bm_ticker}.KS", start=start_date, end=end_date, progress=False)
        else:
            df_bm = yf.download(bm_ticker, start=start_date, end=end_date, progress=False)
            if isinstance(df_bm.columns, pd.MultiIndex):
                df_bm = df_bm.xs(bm_ticker, axis=1, level=1) if bm_ticker in df_bm.columns.levels[1] else df_bm
    except Exception as e:
        print(f"[data_loader] 벤치마크 {bm_ticker} 주가 로드 실패: {e}")

    # 3. 데이터 가공 및 기술적 지표 계산
    summary_stats = {
        'high_52w': np.nan,
        'low_52w': np.nan,
        'high_diff': np.nan,
        'low_diff': np.nan,
        'mdd': 0.0,
        'current_price': 0.0,
        'bm_name': bm_name,
        'cum_return': 0.0,
        'bm_cum_return': 0.0,
    }

    if df_hist is not None and not df_hist.empty and len(df_hist) >= 2:
        # 컬럼 표준화
        col_map = {c: c.capitalize() for c in df_hist.columns}
        df_hist = df_hist.rename(columns=col_map)
        if 'Close' in df_hist.columns:
            df_hist['종가'] = df_hist['Close'].astype(float)
        elif 'close' in df_hist.columns:
            df_hist['종가'] = df_hist['close'].astype(float)

        if 'Volume' in df_hist.columns:
            df_hist['거래량'] = df_hist['Volume'].astype(float)
        elif 'volume' in df_hist.columns:
            df_hist['거래량'] = df_hist['volume'].astype(float)

        # 이동평균선
        df_hist['MA20'] = df_hist['종가'].rolling(window=20).mean()
        df_hist['MA60'] = df_hist['종가'].rolling(window=60).mean()
        df_hist['MA120'] = df_hist['종가'].rolling(window=120).mean()

        # 누적 수익률 (%) - 소수점 2자리 반올림
        p0 = float(df_hist['종가'].iloc[0])
        df_hist['누적수익률'] = (((df_hist['종가'] / p0) - 1.0) * 100.0).round(2)

        # 고점 대비 낙폭(Drawdown) 및 MDD - 소수점 2자리 반올림
        df_hist['고점'] = df_hist['종가'].cummax()
        df_hist['낙폭(Drawdown)'] = (((df_hist['종가'] - df_hist['고점']) / df_hist['고점']) * 100.0).round(2)
        mdd_val = round(float(df_hist['낙폭(Drawdown)'].min()), 2)
        summary_stats['mdd'] = mdd_val

        # 52주(최근 252거래일) 고점/저점
        hist_1y = df_hist.tail(252)
        h52 = float(hist_1y['종가'].max())
        l52 = float(hist_1y['종가'].min())
        curr_p = float(df_hist['종가'].iloc[-1])
        summary_stats['high_52w'] = h52
        summary_stats['low_52w'] = l52
        summary_stats['high_diff'] = round(((curr_p / h52) - 1.0) * 100.0, 2) if h52 > 0 else 0.0
        summary_stats['low_diff'] = round(((curr_p / l52) - 1.0) * 100.0, 2) if l52 > 0 else 0.0
        summary_stats['current_price'] = curr_p
        summary_stats['cum_return'] = round(float(df_hist['누적수익률'].iloc[-1]), 2)

    if df_bm is not None and not df_bm.empty and len(df_bm) >= 2:
        col_map = {c: c.capitalize() for c in df_bm.columns}
        df_bm = df_bm.rename(columns=col_map)
        bm_close_col = 'Close' if 'Close' in df_bm.columns else df_bm.columns[0]
        bm_p0 = float(df_bm[bm_close_col].iloc[0])
        df_bm['누적수익률'] = (((df_bm[bm_close_col].astype(float) / bm_p0) - 1.0) * 100.0).round(2)
        summary_stats['bm_cum_return'] = round(float(df_bm['누적수익률'].iloc[-1]), 2)

    return df_hist, df_bm, summary_stats['mdd'], summary_stats


def create_excel_download(df_input: pd.DataFrame, market: str, leverage: str = "1X"):
    """
    openpyxl 서식이 적용된 전문 엑셀 파일(.xlsx) 바이너리 스트림 생성
    - 다크 네이비 헤더 (#1E293B)
    - 통화 서식 자동 적용 (한국 원화 ₩ / 미국 달러 $)
    - 7대 기간 수익률 양수(초록/적색) / 음수(파란색) 셀 색상 강조
    - 자동 열 너비 계산
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    clean_market_name = re.sub(r'[\\/*?:\[\]]', '', str(market)).strip()
    ws.title = f"{clean_market_name[:18]}_ETF_TOP100"

    is_korean = any(k in str(market) for k in ["한국", "KRX", "K Market"])
    if not is_korean and '시장' in df_input.columns and not df_input.empty:
        first_mkt = str(df_input['시장'].iloc[0])
        is_korean = any(k in first_mkt for k in ["한국", "KRX", "K Market"])

    # 1. 상단 타이틀 행 추가
    title_text = f"한국 및 미국 증시 ETF 수익률 비교 리포트 - [{market} | 배율: {leverage}]"
    ws.merge_cells("A1:P1")
    title_cell = ws["A1"]
    title_cell.value = title_text
    title_cell.font = Font(name="Malgun Gothic", size=14, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    # 2. 메타 정보 행 추가
    meta_text = f"생성일시: {datetime.datetime.now(KST).strftime('%Y-%m-%d %H:%M')} | 기준: 전일 종가 기준 | 정렬 디폴트: 거래대금 상위순"
    ws.merge_cells("A2:P2")
    meta_cell = ws["A2"]
    meta_cell.value = meta_text
    meta_cell.font = Font(name="Malgun Gothic", size=9, italic=True, color="64748B")
    meta_cell.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    meta_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 20

    # 3. 빈 행
    ws.row_dimensions[3].height = 10

    # 4. 헤더 행 작성
    headers = list(df_input.columns)
    ws.row_dimensions[4].height = 28

    header_font = Font(name="Malgun Gothic", size=10, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    thin_border_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(
        left=thin_border_side, right=thin_border_side,
        top=thin_border_side, bottom=thin_border_side
    )

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = cell_border

    # 5. 데이터 행 작성
    alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    regular_font = Font(name="Malgun Gothic", size=9, color="0F172A")
    bold_font = Font(name="Malgun Gothic", size=9, bold=True, color="0F172A")

    # 수익률 전용 폰트
    pos_font = Font(name="Malgun Gothic", size=9, color="DC2626") # 양수: 빨간색
    neg_font = Font(name="Malgun Gothic", size=9, color="2563EB") # 음수: 파란색

    return_cols = {'1D(%)', '1W(%)', '2W(%)', '1M(%)', '3M(%)', '6M(%)', '1Y(%)', '3Y(%)'}

    for row_idx, row_data in enumerate(df_input.itertuples(index=False), 5):
        ws.row_dimensions[row_idx].height = 22
        current_fill = alt_fill if row_idx % 2 == 0 else white_fill

        for col_idx, (col_name, val) in enumerate(zip(headers, row_data), 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = current_fill
            cell.border = cell_border

            # 값 처리 및 서식 지정
            if pd.isna(val) or val is None:
                cell.value = "-"
                cell.font = regular_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                continue

            if col_name == "순위":
                cell.value = int(val)
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "#,##0"

            elif col_name == "코드/티커":
                cell.value = str(val)
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

            elif col_name == "종목명":
                cell.value = str(val)
                cell.font = regular_font
                cell.alignment = Alignment(horizontal="left", vertical="center")

            elif col_name in ["시장", "배율"]:
                cell.value = str(val)
                cell.font = regular_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

            elif col_name == "현재가":
                cell.value = float(val)
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = '#,##0" 원"' if is_korean else "$#,##0.00"

            elif col_name == "거래량":
                cell.value = int(val)
                cell.font = regular_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0"

            elif col_name == "거래대금":
                cell.value = float(val)
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = '#,##0" 원"' if is_korean else "$#,##0"

            elif col_name in return_cols:
                num_val = float(val)
                cell.value = num_val / 100.0  # 엑셀 백분율을 위해 100으로 나눔
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "+0.00%;-0.00%;0.00%"
                if num_val > 0:
                    cell.font = pos_font
                elif num_val < 0:
                    cell.font = neg_font
                else:
                    cell.font = regular_font

            else:
                cell.value = val
                cell.font = regular_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

    # 6. 헤더 토글 필터 (AutoFilter) 적용 (오름차순/내림차순 및 값 필터 토글 단추)
    last_col_letter = get_column_letter(len(headers))
    last_row_num = len(df_input) + 4
    ws.auto_filter.ref = f"A4:{last_col_letter}{last_row_num}"

    # 7. 열 너비 자동 맞춤
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            # 1~3행은 타이틀이므로 제외
            if cell.row in [1, 2, 3]:
                continue
            if cell.value:
                val_str = str(cell.value)
                # 한글 문자 길이 1.8배 가중치
                korean_count = sum(1 for ch in val_str if ord(ch) > 127)
                effective_len = len(val_str) + (korean_count * 0.8)
                max_len = max(max_len, effective_len)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 11)

    # I열부터 P열(수익률 컬럼: 1D, 1W, 2W, 1M, 3M, 6M, 1Y, 3Y)의 열 너비를 9로 축소
    for cl in ['I', 'J', 'K', 'L', 'M', 'N', 'O', 'P']:
        ws.column_dimensions[cl].width = 9
    for col_idx, h in enumerate(headers, 1):
        if h in return_cols:
            ws.column_dimensions[get_column_letter(col_idx)].width = 9

    # 7. 바이너리 스트림 반환
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

def get_latest_expected_trading_day(target_date: str = None) -> str:
    """
    가장 최근 거래 완료된 실제 영업일 YYYY-MM-DD 반환.
    - target_date가 전달된 경우: 해당 날짜 기준 (또는 직전 영업일)
    - target_date가 없는 경우: KST 기준 15:45 이전이거나 오늘이 주말/새벽이면 직전 마감 거래일 반환
    """
    from datetime import datetime, timezone, timedelta
    now_kst = datetime.now(timezone(timedelta(hours=9)))
    if target_date:
        try:
            clean_date = str(target_date).replace('-', '')
            dt = datetime.strptime(clean_date, "%Y%m%d").replace(tzinfo=timezone(timedelta(hours=9)))
        except Exception:
            dt = now_kst
    else:
        dt = now_kst

    # 평일 15:45 이후에만 당일 종가 확정
    if dt.weekday() < 5 and (dt.hour > 15 or (dt.hour == 15 and dt.minute >= 45)):
        return dt.strftime("%Y-%m-%d")

    # 장전, 새벽, 주말: 직전 마감 거래일 산출
    if dt.weekday() == 0:    # 월요일 장전 -> 지난주 금요일 (3일 전)
        days_back = 3
    elif dt.weekday() == 6:  # 일요일 -> 지난주 금요일 (2일 전)
        days_back = 2
    elif dt.weekday() == 5:  # 토요일 -> 지난주 금요일 (1일 전)
        days_back = 1
    else:                    # 화~금 장전/새벽 -> 전일 (1일 전)
        days_back = 1

    return (dt - timedelta(days=days_back)).strftime("%Y-%m-%d")
