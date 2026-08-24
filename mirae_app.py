import streamlit as st
import pandas as pd
import requests
from bs4 import BeautifulSoup
from datetime import datetime, timedelta
import threading
import os
import io
import re
from collections import Counter
import plotly.express as px
import plotly.graph_objects as go
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ──────────────────────────────────────────
# [설정]
# ──────────────────────────────────────────
CLIENT_ID = "AvNig9fgyKtuz5gQ1ejx"
CLIENT_SECRET = "mPSQZav_Vx"
YOUTUBE_API_KEY = ""
FILE_PATH = "mirae_asset_data.csv"
BRAND_COLOR = "#F5A623"
BRAND_DARK  = "#C47D0E"
BG_MAIN     = "#12121f"
BG_CARD     = "#1c1c2e"
BG_SIDEBAR  = "#16162a"
TEXT_MUTED  = "#8888aa"

file_lock = threading.Lock()

st.set_page_config(
    page_title="네이버 콘텐츠 인텔리전스",
    layout="wide",
    initial_sidebar_state="expanded",
    page_icon="document"
)

# ──────────────────────────────────────────
# [전역 CSS — 다크 대시보드 테마]
# ──────────────────────────────────────────
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@300;400;500;700&display=swap');

/* 전체 배경 */
html, body, [data-testid="stAppViewContainer"] {{
    background-color: {BG_MAIN};
    font-family: 'Noto Sans KR', sans-serif;
    color: #e8e8f0;
}}
[data-testid="stHeader"] {{ background-color: {BG_MAIN}; }}

/* 사이드바 */
[data-testid="stSidebar"] {{
    background-color: {BG_SIDEBAR};
    border-right: 1px solid #2a2a42;
}}
[data-testid="stSidebar"] * {{ color: #c8c8e0 !important; }}
[data-testid="stSidebar"] .stButton > button {{
    background: {BRAND_COLOR};
    color: #12121f !important;
    font-weight: 700;
    border: none;
    border-radius: 8px;
    width: 100%;
    padding: 0.55rem 1rem;
    font-size: 0.9rem;
    transition: background 0.2s;
}}
[data-testid="stSidebar"] .stButton > button:hover {{
    background: {BRAND_DARK};
}}
[data-testid="stSidebar"] hr {{
    border-color: #2a2a42;
}}
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] .stMarkdown p {{
    font-size: 0.82rem;
    color: {TEXT_MUTED} !important;
}}
[data-testid="stSidebar"] h2, [data-testid="stSidebar"] h3 {{
    color: #e0e0f0 !important;
    font-size: 0.9rem;
    font-weight: 700;
    letter-spacing: 0.04em;
    text-transform: uppercase;
}}

/* 입력 요소 */
[data-testid="stTextInput"] input,
[data-testid="stDateInput"] input {{
    background-color: #22223a !important;
    border: 1px solid #33334d !important;
    border-radius: 6px !important;
    color: #e8e8f0 !important;
}}
[data-baseweb="select"] {{
    background-color: #22223a !important;
    border-color: #33334d !important;
}}
[data-baseweb="select"] * {{ color: #e8e8f0 !important; }}

/* 메인 탭 */
[data-testid="stTabs"] [data-baseweb="tab-list"] {{
    background-color: {BG_CARD};
    border-radius: 10px;
    padding: 4px;
    gap: 2px;
    border-bottom: none;
}}
[data-testid="stTabs"] [data-baseweb="tab"] {{
    background-color: transparent;
    color: {TEXT_MUTED};
    border-radius: 7px;
    font-size: 0.85rem;
    font-weight: 500;
    padding: 0.5rem 1.1rem;
    border: none;
}}
[data-testid="stTabs"] [aria-selected="true"] {{
    background-color: {BRAND_COLOR} !important;
    color: #12121f !important;
    font-weight: 700;
}}
[data-testid="stTabs"] [data-baseweb="tab-border"] {{ display: none; }}
[data-testid="stTabs"] [data-baseweb="tab-highlight"] {{ display: none; }}

/* 데이터프레임 */
[data-testid="stDataFrame"] {{
    background-color: {BG_CARD};
    border-radius: 10px;
}}
iframe {{ border-radius: 8px; }}

/* 다운로드 버튼 */
[data-testid="stDownloadButton"] > button {{
    background-color: #22223a;
    border: 1px solid #33334d;
    color: #e8e8f0;
    border-radius: 8px;
    font-size: 0.85rem;
}}
[data-testid="stDownloadButton"] > button:hover {{
    border-color: {BRAND_COLOR};
    color: {BRAND_COLOR};
}}

/* 스크롤바 */
::-webkit-scrollbar {{ width: 6px; height: 6px; }}
::-webkit-scrollbar-track {{ background: {BG_MAIN}; }}
::-webkit-scrollbar-thumb {{ background: #33334d; border-radius: 3px; }}
::-webkit-scrollbar-thumb:hover {{ background: {BRAND_COLOR}88; }}

/* 메인 버튼 (탭 내부) */
.stButton > button {{
    background-color: #22223a;
    border: 1px solid #33334d;
    color: #e8e8f0;
    border-radius: 8px;
    transition: all 0.2s;
}}
.stButton > button:hover {{
    border-color: {BRAND_COLOR};
    color: {BRAND_COLOR};
    background-color: {BRAND_COLOR}11;
}}

/* st.info / st.warning / st.success */
[data-testid="stAlert"] {{
    background-color: {BG_CARD};
    border-radius: 10px;
    border-left: 4px solid {BRAND_COLOR};
    color: #c8c8e0;
}}

/* 구분선 */
hr {{ border-color: #2a2a42; }}

/* caption */
.stCaption {{ color: {TEXT_MUTED} !important; font-size: 0.78rem; }}
</style>
""", unsafe_allow_html=True)


# ──────────────────────────────────────────
# [헬퍼: KPI 카드 HTML]
# ──────────────────────────────────────────
def kpi_card(title, value, sub="", color=BRAND_COLOR):
    return f"""
    <div style="
        background: {BG_CARD};
        border: 1px solid #2a2a42;
        border-top: 3px solid {color};
        border-radius: 12px;
        padding: 1.25rem 1.5rem;
        height: 110px;
        display: flex; flex-direction: column; justify-content: space-between;
    ">
        <div style="font-size:0.78rem; color:{TEXT_MUTED}; letter-spacing:0.06em; text-transform:uppercase; font-weight:600;">
            {title}
        </div>
        <div style="font-size:1.85rem; font-weight:700; color:#ffffff; line-height:1.1;">
            {value}
        </div>
        <div style="font-size:0.75rem; color:{TEXT_MUTED};">{sub}</div>
    </div>
    """

def section_header(title, desc=""):
    st.markdown(f"""
    <div style="margin: 1.6rem 0 0.8rem 0; border-left: 4px solid {BRAND_COLOR}; padding-left: 0.75rem;">
        <div style="font-size: 1rem; font-weight: 700; color: #e8e8f0;">{title}</div>
        <div style="font-size: 0.78rem; color: {TEXT_MUTED}; margin-top: 2px;">{desc}</div>
    </div>
    """, unsafe_allow_html=True)

def insight_card(text, label="참고"):
    st.markdown(f"""
    <div style="
        background: {BRAND_COLOR}14;
        border: 1px solid {BRAND_COLOR}44;
        border-radius: 10px;
        padding: 0.85rem 1.1rem;
        margin: 0.4rem 0;
        font-size: 0.85rem;
        color: #e8e8f0;
        line-height: 1.6;
    "><strong>{label}:</strong> {text}</div>
    """, unsafe_allow_html=True)

def tag_card(label):
    return f'<span style="display:inline-block; background:{BRAND_COLOR}22; border:1px solid {BRAND_COLOR}55; color:{BRAND_COLOR}; border-radius:6px; padding:3px 10px; font-size:0.8rem; margin:3px;">{label}</span>'


# ──────────────────────────────────────────
# [공통 Plotly 다크 레이아웃]
# ──────────────────────────────────────────
PLOTLY_LAYOUT = dict(
    paper_bgcolor="rgba(0,0,0,0)",
    plot_bgcolor="rgba(0,0,0,0)",
    font=dict(family="Noto Sans KR", color="#c8c8e0", size=12),
    xaxis=dict(gridcolor="#2a2a42", linecolor="#2a2a42", tickfont=dict(color="#8888aa")),
    yaxis=dict(gridcolor="#2a2a42", linecolor="#2a2a42", tickfont=dict(color="#8888aa")),
    margin=dict(l=10, r=10, t=40, b=10),
    legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color="#c8c8e0")),
    colorway=[BRAND_COLOR, "#5B8DEF", "#A67DF0", "#4CAF94", "#F06B6B", "#E0B64A"],
)


# ──────────────────────────────────────────
# [로직: 데이터 정제]
# ──────────────────────────────────────────
def clean_html(text):
    if not text: return ""
    return BeautifulSoup(text, "html.parser").get_text()

def format_to_standard_date(raw_date):
    d_str = str(raw_date).strip()
    if len(d_str) == 8 and d_str.isdigit():
        return f"{d_str[:4]}-{d_str[4:6]}-{d_str[6:]}"
    try:
        for fmt in ("%a, %d %b %Y %H:%M:%S %z", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
            try: return datetime.strptime(d_str, fmt).strftime("%Y-%m-%d")
            except: continue
    except: pass
    return d_str[:10] if len(d_str) >= 10 and d_str[4] == '-' else datetime.now().strftime("%Y-%m-%d")


# ──────────────────────────────────────────
# [로직: 수집 및 저장]
# ──────────────────────────────────────────
def fetch_naver_api(keyword, s_type):
    url = f"https://openapi.naver.com/v1/search/{s_type}.json"
    headers = {"X-Naver-Client-Id": CLIENT_ID, "X-Naver-Client-Secret": CLIENT_SECRET}
    params = {"query": keyword, "display": 100, "sort": "date"}
    try:
        res = requests.get(url, headers=headers, params=params, timeout=10)
        if res.status_code == 200: return res.json().get('items', [])
    except: pass
    return []

def fetch_youtube_api(keyword):
    if not YOUTUBE_API_KEY or YOUTUBE_API_KEY.strip() == "":
        return []
    url = "https://www.googleapis.com/youtube/v3/search"
    params = {
        "part": "snippet",
        "q": keyword,
        "type": "video",
        "maxResults": 50,
        "order": "date",
        "key": YOUTUBE_API_KEY
    }
    try:
        res = requests.get(url, params=params, timeout=10)
        if res.status_code == 200: return res.json().get('items', [])
    except: pass
    return []

def safe_read_csv():
    with file_lock:
        if not os.path.exists(FILE_PATH) or os.path.getsize(FILE_PATH) == 0:
            return pd.DataFrame()
        try:
            df = pd.read_csv(FILE_PATH)
            if not df.empty and '업로드 일자' in df.columns:
                df['업로드 일자'] = df['업로드 일자'].apply(format_to_standard_date)
            return df
        except: return pd.DataFrame()

def run_crawler(keywords):
    new_rows = []
    for kw in keywords:
        kw = kw.strip()
        if not kw: continue
        # 네이버 매체 수집
        for t in ['blog', 'news', 'kin', 'cafearticle']:
            items = fetch_naver_api(kw, t)
            for idx, item in enumerate(items):
                raw_date = item.get('postdate') or item.get('pubDate') or datetime.now().strftime("%Y-%m-%d")
                new_rows.append({
                    "수집 일자": datetime.now().strftime("%Y-%m-%d %H:%M"),
                    "키워드": kw, "유형": t, "순위": idx + 1,
                    "제목": clean_html(item['title']),
                    "URL": item['link'],
                    "설명": clean_html(item['description']),
                    "작성자": item.get('bloggername') or item.get('author') or item.get('cafename') or "알수없음",
                    "업로드 일자": format_to_standard_date(raw_date)
                })
        # 유튜브 매체 수집
        yt_items = fetch_youtube_api(kw)
        for idx, item in enumerate(yt_items):
            snippet = item.get('snippet', {})
            raw_date = snippet.get('publishedAt') or datetime.now().strftime("%Y-%m-%d")
            video_id = item.get('id', {}).get('videoId', '')
            if video_id:
                new_rows.append({
                    "수집 일자": datetime.now().strftime("%Y-%m-%d %H:%M"),
                    "키워드": kw, "유형": "youtube", "순위": idx + 1,
                    "제목": clean_html(snippet.get('title', '')),
                    "URL": f"https://www.youtube.com/watch?v={video_id}",
                    "설명": clean_html(snippet.get('description', '')),
                    "작성자": snippet.get('channelTitle') or "알수없음",
                    "업로드 일자": format_to_standard_date(raw_date)
                })
    if new_rows:
        new_df = pd.DataFrame(new_rows)
        old_df = safe_read_csv()
        with file_lock:
            combined_df = pd.concat([old_df, new_df], ignore_index=True) if not old_df.empty else new_df
            combined_df.drop_duplicates(subset=['URL'], keep='first', inplace=True)
            combined_df.to_csv(FILE_PATH, index=False, encoding='utf-8-sig')


# ──────────────────────────────────────────
# [로직: 엑셀 서식]
# ──────────────────────────────────────────
def to_formatted_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Monitoring_Data')
        ws = writer.sheets['Monitoring_Data']
        fill = PatternFill(start_color="F5A623", end_color="F5A623", fill_type="solid")
        for cell in ws[1]:
            cell.fill = fill
            cell.font = Font(bold=True, color="12121F")
            cell.alignment = Alignment(horizontal="center")
            cell.border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )
    return output.getvalue()


# ──────────────────────────────────────────
# [로직: 공통 텍스트 분석]
# ──────────────────────────────────────────
BASE_STOPWORDS = {
    '있다', '없다', '있는', '없는', '있습니다', '없습니다', '하는', '하고', '하여', '해서',
    '이런', '저런', '그런', '이번', '저번', '그번', '위해', '대해', '통해', '관련',
    '대한', '이후', '때문', '오늘', '어떻게', '방법', '정보', '내용', '경우', '때',
    '네이버', '블로그', '카페', '뉴스', '지식인', '포스팅', '글', '작성', '확인',
    '모든', '다른', '같은', '많은', '적은', '좋은', '나쁜', '좋은것', '더욱', '매우',
    '정말', '아주', '너무', '제일', '가장', '바로', '그냥', '이제', '아직', '여러',
}

def extract_words(series, extra_stop=None):
    stop = BASE_STOPWORDS.copy()
    if extra_stop:
        stop.update(extra_stop)
    words = []
    for text in series.fillna(''):
        cleaned = re.sub(r'[^가-힣a-zA-Z0-9\s]', ' ', str(text))
        for w in cleaned.split():
            wl = w.lower()
            if len(wl) >= 2 and wl not in stop:
                words.append(wl)
    return words

def extract_bigrams(series, extra_stop=None):
    stop = BASE_STOPWORDS.copy()
    if extra_stop:
        stop.update(extra_stop)
    bigrams = []
    for text in series.fillna(''):
        cleaned = re.sub(r'[^가-힣a-zA-Z0-9\s]', ' ', str(text))
        tokens = [w.lower() for w in cleaned.split() if len(w) >= 2 and w.lower() not in stop]
        for i in range(len(tokens) - 1):
            bigrams.append(f"{tokens[i]} + {tokens[i+1]}")
    return bigrams


# ──────────────────────────────────────────
# [UI: 사이드바]
# ──────────────────────────────────────────
with st.sidebar:
    st.markdown(f"""
    <div style="padding: 0.5rem 0 1.2rem 0;">
        <div style="font-size:1.1rem; font-weight:800; color:#ffffff; letter-spacing:-0.01em;">
            콘텐츠 인텔리전스
        </div>
        <div style="font-size:0.72rem; color:{TEXT_MUTED}; margin-top:2px; letter-spacing:0.06em; text-transform:uppercase;">
            Content Intelligence
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("### 신규 데이터 수집")
    new_kw_input = st.text_input(
        "수집 키워드", placeholder="주택담보대출, 개인연금 (쉼표 구분)", label_visibility="collapsed"
    )
    collect_btn = st.button("데이터 수집 시작", use_container_width=True)

    st.markdown("---")
    st.markdown("### 데이터 조회 필터")

    df_raw = safe_read_csv()

    if not df_raw.empty:
        avail_kw = list(df_raw['키워드'].unique())
        
        # 키워드 선택을 checkbox로 교체하여 네모 박스 칩 제거
        st.markdown("<div style='font-size:0.82rem;color:#8888aa;font-weight:600;margin-top:0.5rem;'>조회 키워드</div>", unsafe_allow_html=True)
        sel_kw = []
        for kw in avail_kw:
            if st.checkbox(kw, value=True, key=f"kw_{kw}"):
                sel_kw.append(kw)

        avail_types = list(df_raw['유형'].unique())
        type_label = {'blog': '블로그', 'news': '뉴스', 'kin': '지식인', 'cafearticle': '카페', 'youtube': '유튜브'}
        
        # 매체 선택도 checkbox로 교체하여 네모 박스 칩 제거
        st.markdown("<div style='font-size:0.82rem;color:#8888aa;font-weight:600;margin-top:0.8rem;'>매체 유형</div>", unsafe_allow_html=True)
        sel_types = []
        for t in avail_types:
            if st.checkbox(type_label.get(t, t), value=True, key=f"type_{t}"):
                sel_types.append(t)

        st.markdown("<div style='font-size:0.82rem;color:#8888aa;font-weight:600;margin-top:0.8rem;'>조회 기간</div>", unsafe_allow_html=True)
        df_dates = pd.to_datetime(df_raw['업로드 일자'], errors='coerce')
        min_d = df_dates.min().date() if not df_dates.isnull().all() else (datetime.now() - timedelta(days=30)).date()
        max_d = df_dates.max().date() if not df_dates.isnull().all() else datetime.now().date()
        date_range = st.date_input("조회 기간 설정", value=[min_d, max_d], label_visibility="collapsed")
    else:
        sel_kw, sel_types, date_range = [], [], []

# ──────────────────────────────────────────
# [수집 트리거]
# ──────────────────────────────────────────
if collect_btn:
    if new_kw_input.strip():
        kw_list = [k.strip() for k in new_kw_input.split(",") if k.strip()]
        with st.spinner(f"'{', '.join(kw_list)}' 데이터 수집 중..."):
            run_crawler(kw_list)
        st.success(f"수집 완료: {len(kw_list)}개 키워드")
        st.rerun()
    else:
        st.sidebar.error("키워드를 입력해 주세요.")

# ──────────────────────────────────────────
# [필터 적용]
# ──────────────────────────────────────────
if not df_raw.empty and sel_kw:
    f_df = df_raw[df_raw['키워드'].isin(sel_kw)].copy()
    if sel_types:
        f_df = f_df[f_df['유형'].isin(sel_types)]
    if len(date_range) == 2:
        f_df = f_df[(f_df['업로드 일자'] >= str(date_range[0])) & (f_df['업로드 일자'] <= str(date_range[1]))]
else:
    f_df = pd.DataFrame()

# ──────────────────────────────────────────
# [메인 페이지 타이틀]
# ──────────────────────────────────────────
st.markdown(f"""
<div style="display:flex; align-items:baseline; gap:0.6rem; padding: 0.4rem 0 1rem 0; border-bottom: 1px solid #2a2a42; margin-bottom:1.2rem;">
    <span style="font-size:1.5rem; font-weight:800; color:#ffffff;">네이버 콘텐츠 인텔리전스</span>
    <span style="font-size:0.78rem; color:{TEXT_MUTED}; letter-spacing:0.06em; text-transform:uppercase; margin-left:4px;">Brand Monitoring Dashboard</span>
</div>
""", unsafe_allow_html=True)

# ──────────────────────────────────────────
# [데이터 없음 상태]
# ──────────────────────────────────────────
if f_df.empty:
    st.markdown(f"""
    <div style="background:{BG_CARD}; border-radius:14px; border: 1px dashed #33334d;
                padding: 3rem; text-align:center; margin-top:2rem;">
        <div style="font-size:1rem; color:#e8e8f0; font-weight:600; margin-bottom:0.4rem;">
            수집된 데이터가 없습니다
        </div>
        <div style="font-size:0.85rem; color:{TEXT_MUTED};">
            좌측 사이드바에서 키워드를 입력하고 <strong style="color:{BRAND_COLOR};">데이터 수집 시작</strong>을 클릭해 주세요.
        </div>
    </div>
    """, unsafe_allow_html=True)
    st.stop()


# ──────────────────────────────────────────
# [KPI 카드 행]
# ──────────────────────────────────────────
today_str = datetime.now().strftime('%Y-%m-%d')
today_cnt = len(f_df[f_df['업로드 일자'] == today_str])
kw_cnt = f_df['키워드'].nunique()
blog_cnt = len(f_df[f_df['유형'] == 'blog'])
news_cnt = len(f_df[f_df['유형'] == 'news'])

k1, k2, k3, k4 = st.columns(4)
k1.markdown(kpi_card("누적 콘텐츠", f"{len(f_df):,}건", f"전체 매체 합산"), unsafe_allow_html=True)
k2.markdown(kpi_card("오늘 신규", f"{today_cnt:,}건", today_str, "#5B8DEF"), unsafe_allow_html=True)
k3.markdown(kpi_card("블로그 발행", f"{blog_cnt:,}건", f"전체의 {blog_cnt/len(f_df)*100:.0f}%", "#A67DF0"), unsafe_allow_html=True)
k4.markdown(kpi_card("뉴스 발행", f"{news_cnt:,}건", f"전체의 {news_cnt/len(f_df)*100:.0f}%", "#4CAF94"), unsafe_allow_html=True)

st.markdown("<div style='height:1.2rem'></div>", unsafe_allow_html=True)

# ──────────────────────────────────────────
# [탭 구성]
# ──────────────────────────────────────────
tab_overview, tab_search, tab_trend, tab_deep, tab_title, tab_sa, tab_heatmap, tab_cluster = st.tabs([
    "개요",
    "상세 검색",
    "트렌드",
    "심층 분석",
    "제목 패턴",
    "SA 광고 소재",
    "발행 타이밍 분석",
    "주제 클러스터 및 갭 분석",
])

# ─── 불용어 세트 (키워드 포함) ────────────────
kw_stop = {k.lower() for k in sel_kw}


# ════════════════════════════════════════════
# TAB 1: 개요
# ════════════════════════════════════════════
with tab_overview:
    c1, c2 = st.columns([1.4, 1])

    with c1:
        section_header("일별 발행 추이", "수집 기간 중 날짜별 콘텐츠 발행량 변화")
        trend_df = f_df.groupby('업로드 일자').size().reset_index(name='콘텐츠 수')
        fig_trend = go.Figure()
        fig_trend.add_trace(go.Scatter(
            x=trend_df['업로드 일자'], y=trend_df['콘텐츠 수'],
            mode='lines+markers',
            line=dict(color=BRAND_COLOR, width=2.5),
            marker=dict(size=6, color=BRAND_COLOR, line=dict(width=1.5, color=BG_CARD)),
            fill='tozeroy', fillcolor='rgba(245,166,35,0.09)',
        ))
        fig_trend.update_layout(**PLOTLY_LAYOUT, height=260)
        st.plotly_chart(fig_trend, use_container_width=True)

    with c2:
        section_header("매체별 점유율", "어느 플랫폼이 가장 활발한지")
        type_counts = f_df['유형'].map(type_label).value_counts().reset_index()
        type_counts.columns = ['매체', '건수']
        fig_pie = go.Figure(go.Pie(
            labels=type_counts['매체'], values=type_counts['건수'],
            hole=0.55,
            marker=dict(colors=[BRAND_COLOR, "#5B8DEF", "#A67DF0", "#4CAF94"],
                        line=dict(color=BG_MAIN, width=2)),
            textfont=dict(color="#e8e8f0", size=11),
        ))
        fig_pie.update_layout(**PLOTLY_LAYOUT, height=260, showlegend=True)
        st.plotly_chart(fig_pie, use_container_width=True)

    # 키워드별 비교
    if kw_cnt > 1:
        section_header("키워드별 수집 현황", "키워드마다 각 매체에서 수집된 건수 비교")
        kw_type_df = f_df.groupby(['키워드', '유형']).size().reset_index(name='건수')
        kw_type_df['유형'] = kw_type_df['유형'].map(type_label)
        fig_bar = px.bar(
            kw_type_df, x='키워드', y='건수', color='유형', barmode='group',
            color_discrete_sequence=[BRAND_COLOR, "#5B8DEF", "#A67DF0", "#4CAF94"]
        )
        fig_bar.update_layout(**PLOTLY_LAYOUT, height=280)
        st.plotly_chart(fig_bar, use_container_width=True)


# ════════════════════════════════════════════
# TAB 2: 상세 검색
# ════════════════════════════════════════════
with tab_search:
    section_header("맞춤형 콘텐츠 검색", "제목 또는 설명에서 특정 단어를 포함한 글을 검색")
    search_term = st.text_input("검색어", placeholder="예: 금리인하, 한도 조회, 이벤트 등", label_visibility="collapsed")
    search_df = f_df.copy()
    if search_term:
        mask = (
            search_df['제목'].str.contains(search_term, case=False, na=False) |
            search_df['설명'].str.contains(search_term, case=False, na=False)
        )
        search_df = search_df[mask]
        st.caption(f"'{search_term}' 포함 결과: **{len(search_df)}건**")

    st.dataframe(
        search_df.sort_values("업로드 일자", ascending=False)
                 .reset_index(drop=True),
        use_container_width=True, height=420
    )
    excel_data = to_formatted_excel(search_df)
    st.download_button(
        "현재 결과 엑셀 다운로드", data=excel_data,
        file_name=f"mirae_{datetime.now().strftime('%Y%m%d')}.xlsx"
    )


# ════════════════════════════════════════════
# TAB 3: 트렌드
# ════════════════════════════════════════════
with tab_trend:
    section_header("시계열 발행 트렌드", "날짜별 콘텐츠 발행량과 매체별 상세 추이")

    # 키워드 복수일 경우 라인 분리
    if kw_cnt > 1:
        trend2 = f_df.groupby(['업로드 일자', '키워드']).size().reset_index(name='건수')
        fig_ml = px.line(trend2, x='업로드 일자', y='건수', color='키워드',
                         markers=True,
                         color_discrete_sequence=[BRAND_COLOR, "#5B8DEF", "#A67DF0", "#4CAF94"])
        fig_ml.update_layout(**PLOTLY_LAYOUT, height=300)
        st.plotly_chart(fig_ml, use_container_width=True)
    else:
        fig_s = go.Figure()
        for t, col in zip(['blog', 'news', 'kin', 'cafearticle'],
                          [BRAND_COLOR, "#5B8DEF", "#A67DF0", "#4CAF94"]):
            sub = f_df[f_df['유형'] == t].groupby('업로드 일자').size().reset_index(name='건수')
            if not sub.empty:
                fig_s.add_trace(go.Scatter(
                    x=sub['업로드 일자'], y=sub['건수'],
                    mode='lines+markers', name=type_label.get(t, t),
                    line=dict(color=col, width=2), marker=dict(size=5, color=col)
                ))
        fig_s.update_layout(**PLOTLY_LAYOUT, height=300)
        st.plotly_chart(fig_s, use_container_width=True)

    # 광고 전문가 가이드
    peak_date = f_df.groupby('업로드 일자').size().idxmax() if not f_df.empty else "-"
    insight_card(f"<b>버즈 최고점:</b> {peak_date} — 이 날짜 전후로 광고 예산을 집중하면 ROAS가 극대화됩니다.")
    insight_card("<b>그래프 하락 구간</b>은 새로운 이벤트 고지 SA/DA 광고를 게재해 관심도를 재점화시킬 최적 시점입니다.")


# ════════════════════════════════════════════
# TAB 4: 심층 분석 (요일 + 감성)
# ════════════════════════════════════════════
with tab_deep:
    c_l, c_r = st.columns(2)

    with c_l:
        section_header("요일별 발행 패턴", "어느 요일에 콘텐츠가 집중 발행되는가")
        try:
            tmp = f_df.copy()
            tmp['요일'] = pd.to_datetime(tmp['업로드 일자']).dt.day_name()
            day_map = {'Monday':'월','Tuesday':'화','Wednesday':'수','Thursday':'목',
                       'Friday':'금','Saturday':'토','Sunday':'일'}
            tmp['요일한글'] = tmp['요일'].map(day_map)
            order = ['월','화','수','목','금','토','일']
            dc = tmp.groupby('요일한글').size().reindex(order).fillna(0).reset_index(name='발행수')
            colors = [BRAND_COLOR if dc['발행수'].max() == v else "#2a2a42" for v in dc['발행수']]
            fig_day = go.Figure(go.Bar(
                x=dc['요일한글'], y=dc['발행수'],
                marker_color=colors, text=dc['발행수'].astype(int), textposition='outside',
                textfont=dict(color="#e8e8f0")
            ))
            fig_day.update_layout(**PLOTLY_LAYOUT, height=280)
            st.plotly_chart(fig_day, use_container_width=True)
            peak_day = dc.loc[dc['발행수'].idxmax(), '요일한글'] if not dc.empty else "-"
            insight_card(f"<b>{peak_day}요일</b>에 발행량이 가장 많습니다. 블로그 포스팅 및 광고 노출 예산 집중을 추천합니다.")
        except Exception as e:
            st.error(f"요일 분석 오류: {e}")

    with c_r:
        section_header("감성 분포", "긍정/부정/중립 콘텐츠 비율")
        pos_w = ['인하','추천','우대','혜택','최저','인기','쉬운','만족','성공','상승',
                 '안심','돌파','편리','최고','강추','혜택','무료','절감','절약','유리']
        neg_w = ['부담','우려','규제','인상','위험','하락','어려운','중단','피해',
                 '경고','불안','위기','감소','침체','악화','오류','경계','금지','제한']

        def get_sent(text):
            p = sum(1 for w in pos_w if w in str(text))
            n = sum(1 for w in neg_w if w in str(text))
            return '긍정' if p > n else ('부정' if n > p else '중립')

        tmp2 = f_df.copy()
        tmp2['감성'] = (tmp2['제목'].fillna('') + tmp2['설명'].fillna('')).apply(get_sent)
        sc = tmp2['감성'].value_counts().reset_index()
        sc.columns = ['감성', '건수']
        cmap = {'긍정': '#4CAF94', '부정': '#F06B6B', '중립': '#8888aa'}
        fig_sent = go.Figure(go.Pie(
            labels=sc['감성'], values=sc['건수'], hole=0.58,
            marker=dict(colors=[cmap.get(s, BRAND_COLOR) for s in sc['감성']],
                        line=dict(color=BG_MAIN, width=2)),
            textfont=dict(color="#e8e8f0", size=11)
        ))
        fig_sent.update_layout(**PLOTLY_LAYOUT, height=280)
        st.plotly_chart(fig_sent, use_container_width=True)
        pos_pct = tmp2[tmp2['감성']=='긍정'].shape[0] / max(len(tmp2),1) * 100
        insight_card(f"긍정 콘텐츠 비율 <b>{pos_pct:.0f}%</b> — 긍정 비율이 높을수록 현재 시장의 관심이 우호적임을 의미합니다.")

    section_header("핵심 연관 단어 Top 15", "제목에서 가장 자주 등장하는 키워드")
    words = extract_words(f_df['제목'], kw_stop)
    if words:
        wc = Counter(words).most_common(15)
        wd = pd.DataFrame(wc, columns=['단어', '빈도']).sort_values('빈도', ascending=True)
        fig_w = go.Figure(go.Bar(
            y=wd['단어'], x=wd['빈도'], orientation='h',
            marker=dict(color=wd['빈도'], colorscale=[[0, '#1c1c2e'], [1, BRAND_COLOR]]),
            text=wd['빈도'], textposition='outside', textfont=dict(color="#e8e8f0")
        ))
        fig_w.update_layout(**PLOTLY_LAYOUT, height=400)
        st.plotly_chart(fig_w, use_container_width=True)


# ════════════════════════════════════════════
# TAB 5: 제목 패턴 & 블로그 소재 추천
# ════════════════════════════════════════════
with tab_title:
    section_header("제목 패턴 분석", "인기 블로그·지식인 제목의 구조적 패턴을 분류하여 블로그 포스팅 제목 공식을 도출합니다")

    blog_df = f_df[f_df['유형'].isin(['blog', 'kin'])].copy()

    # 패턴 분류
    def classify_title(t):
        t = str(t)
        if re.search(r'\d+\s*(가지|개|번|위|점|배|만|억|년|월|일|%|원)', t): return '숫자형'
        if re.search(r'(하는\s*법|방법|가이드|알아보기|정리)', t): return '정보·가이드형'
        if re.search(r'(후기|경험|실제로|해봤|사용해|써봤|신청했)', t): return '후기·경험형'
        if re.search(r'(vs\.?|비교|차이|다른\s*점|어느\s*게)', t): return '비교형'
        if re.search(r'(\?|인가요|할까요|뭔가요|있나요|될까요)', t): return '질문형'
        if re.search(r'(추천|베스트|TOP|best|인기|최고)', t, re.I): return '추천형'
        return '기타'

    blog_df['패턴'] = blog_df['제목'].apply(classify_title)
    pat_cnt = blog_df['패턴'].value_counts().reset_index()
    pat_cnt.columns = ['패턴', '건수']

    c1, c2 = st.columns([1, 1.5])
    with c1:
        fig_pat = go.Figure(go.Pie(
            labels=pat_cnt['패턴'], values=pat_cnt['건수'], hole=0.52,
            marker=dict(colors=[BRAND_COLOR,"#5B8DEF","#A67DF0","#4CAF94","#F06B6B","#E0B64A","#8888aa"],
                        line=dict(color=BG_MAIN, width=2)),
            textfont=dict(color="#e8e8f0", size=11)
        ))
        fig_pat.update_layout(**PLOTLY_LAYOUT, height=300, title="제목 유형 분포")
        st.plotly_chart(fig_pat, use_container_width=True)

    with c2:
        section_header("인기 제목 접미어 Top 10", "제목 끝에 자주 사용되는 표현")
        suffix_patterns = [
            '방법', '정리', '총정리', '완벽정리', '후기', '추천', '비교', '가이드',
            '꿀팁', '알아보기', '하는법', '해결', '이유', '종류', '특징', '장단점'
        ]
        suffix_cnt = {}
        for t in blog_df['제목'].fillna(''):
            for s in suffix_patterns:
                if s in t:
                    suffix_cnt[s] = suffix_cnt.get(s, 0) + 1
        if suffix_cnt:
            sf_df = pd.DataFrame(sorted(suffix_cnt.items(), key=lambda x:-x[1])[:10],
                                 columns=['표현', '빈도']).sort_values('빈도', ascending=True)
            fig_sf = go.Figure(go.Bar(
                y=sf_df['표현'], x=sf_df['빈도'], orientation='h',
                marker_color=BRAND_COLOR,
                text=sf_df['빈도'], textposition='outside', textfont=dict(color="#e8e8f0")
            ))
            fig_sf.update_layout(**PLOTLY_LAYOUT, height=300)
            st.plotly_chart(fig_sf, use_container_width=True)

    # 숫자형 vs 비숫자형
    has_num = blog_df['제목'].str.contains(r'\d', na=False).sum()
    no_num = len(blog_df) - has_num
    section_header("숫자 포함 제목 비율", "숫자가 있는 제목이 더 클릭율이 높은 경향이 있음")
    nc1, nc2 = st.columns(2)
    nc1.markdown(kpi_card("숫자 포함 제목", f"{has_num:,}건", f"전체의 {has_num/max(len(blog_df),1)*100:.0f}%"), unsafe_allow_html=True)
    nc2.markdown(kpi_card("숫자 미포함 제목", f"{no_num:,}건", f"전체의 {no_num/max(len(blog_df),1)*100:.0f}%", "#8888aa"), unsafe_allow_html=True)

    # 블로그 소재 추천
    section_header("블로그 포스팅 제목 추천", "수집 데이터 패턴 기반으로 자동 생성된 제목 템플릿")
    top_words = [w for w, _ in Counter(extract_words(blog_df['제목'], kw_stop)).most_common(6)]
    top_kw = sel_kw[0] if sel_kw else "해당 키워드"

    templates = [
        f"{top_kw} {top_words[0] if top_words else '완벽'} 총정리 (실제 경험 후기)",
        f"2024년 {top_kw} {top_words[1] if len(top_words)>1 else '추천'} TOP 5 비교",
        f"{top_kw} 하는 법 — {top_words[2] if len(top_words)>2 else '핵심'} 완벽 가이드",
        f"[실제 후기] {top_kw} 신청했더니 {top_words[3] if len(top_words)>3 else '이렇게'} 됐습니다",
        f"{top_kw} 전 꼭 알아야 할 {top_words[4] if len(top_words)>4 else '3'}가지 체크리스트",
    ]
    html_tags = "".join([tag_card(t) for t in templates])
    st.markdown(f"<div style='line-height:2.2; margin-top:0.5rem;'>{html_tags}</div>", unsafe_allow_html=True)
    insight_card("위 템플릿은 실제 수집된 콘텐츠의 고빈도 패턴 기반으로 자동 생성된 예시입니다. 실제 내용과 맞게 수정하여 사용하세요.")


# ════════════════════════════════════════════
# TAB 6: SA 광고 소재 키워드 인사이트
# ════════════════════════════════════════════
with tab_sa:
    section_header("SA 광고 소재 키워드 인사이트", "검색 광고에서 활용할 고수요 키워드 조합을 콘텐츠 데이터에서 도출합니다")

    c1, c2 = st.columns([1.3, 1])

    with c1:
        section_header("2-gram 키워드 조합 Top 15", "자주 함께 등장하는 단어 쌍 — SA 키워드 확장에 활용")
        bigrams = extract_bigrams(f_df['제목'], kw_stop)
        if bigrams:
            bg_cnt = Counter(bigrams).most_common(15)
            bg_df = pd.DataFrame(bg_cnt, columns=['조합', '빈도']).sort_values('빈도', ascending=True)
            fig_bg = go.Figure(go.Bar(
                y=bg_df['조합'], x=bg_df['빈도'], orientation='h',
                marker=dict(color=bg_df['빈도'],
                            colorscale=[[0,'#1c1c2e'],[0.5,'rgba(245,166,35,0.53)'],[1,BRAND_COLOR]]),
                text=bg_df['빈도'], textposition='outside', textfont=dict(color="#e8e8f0")
            ))
            fig_bg.update_layout(**PLOTLY_LAYOUT, height=420)
            st.plotly_chart(fig_bg, use_container_width=True)
        else:
            st.info("2-gram 분석을 위한 데이터가 부족합니다.")

    with c2:
        section_header("매체별 핵심 단어 비교", "블로그 vs 뉴스 — 어떤 단어에 주목하는가")
        media_compare = {}
        for t in ['blog', 'news', 'kin']:
            sub = f_df[f_df['유형'] == t]
            if not sub.empty:
                words_sub = extract_words(sub['제목'], kw_stop)
                media_compare[type_label.get(t, t)] = Counter(words_sub).most_common(5)

        for media, wds in media_compare.items():
            st.markdown(f"<div style='font-size:0.78rem; color:{TEXT_MUTED}; font-weight:700; margin-top:0.8rem;'>{media}</div>", unsafe_allow_html=True)
            tags_html = "".join([tag_card(f"{w} ({c})") for w, c in wds])
            st.markdown(f"<div style='line-height:2.2;'>{tags_html}</div>", unsafe_allow_html=True)

    # SA 헤드라인 추천
    section_header("SA 광고 헤드라인 추천 (15자 내외)", "수집된 키워드 패턴 기반 자동 생성")
    top_kw_sa = sel_kw[0] if sel_kw else "해당 키워드"
    top_w_sa = [w for w, _ in Counter(extract_words(f_df['제목'], kw_stop)).most_common(4)]

    def trunc(s, n=15): return s[:n] if len(s) > n else s

    sa_headlines = [
        trunc(f"{top_kw_sa} 최저금리 비교"),
        trunc(f"{top_kw_sa} 한도 즉시 확인"),
        trunc(f"{top_w_sa[0] if top_w_sa else top_kw_sa} 우대금리 혜택"),
        trunc(f"지금 바로 {top_kw_sa} 신청"),
        trunc(f"{top_kw_sa} {top_w_sa[1] if len(top_w_sa)>1 else '간편'} 조회"),
    ]

    st.markdown(f"""
    <div style="background:{BG_CARD}; border:1px solid #2a2a42; border-radius:12px; padding:1.2rem 1.5rem; margin-top:0.5rem;">
    {"".join([f'''
    <div style="display:flex; align-items:center; padding:0.5rem 0; border-bottom:1px solid #2a2a42;">
        <span style="background:{BRAND_COLOR}22; border:1px solid {BRAND_COLOR}44; color:{BRAND_COLOR};
                     border-radius:4px; padding:2px 8px; font-size:0.7rem; font-weight:700; margin-right:0.8rem; min-width:24px; text-align:center;">
            H{i+1}
        </span>
        <span style="font-size:0.92rem; color:#e8e8f0; font-weight:600;">{h}</span>
        <span style="margin-left:auto; font-size:0.72rem; color:{TEXT_MUTED};">{len(h)}자</span>
    </div>''' for i, h in enumerate(sa_headlines)])}
    </div>
    """, unsafe_allow_html=True)
    insight_card("SA 헤드라인은 15자 이내가 모바일 검색광고에서 잘림 없이 노출됩니다. 위 예시를 베이스로 A/B 테스트를 진행해 보세요.")


# ════════════════════════════════════════════
# TAB 7: 버즈 히트맵
# ════════════════════════════════════════════
with tab_heatmap:
    section_header("발행 타이밍 분석", "어느 달, 어느 요일에 콘텐츠가 집중 발행되는지 시각화합니다")

    try:
        hm_df = f_df.copy()
        hm_df['날짜'] = pd.to_datetime(hm_df['업로드 일자'], errors='coerce')
        hm_df = hm_df.dropna(subset=['날짜'])
        day_map_num = {0:'월',1:'화',2:'수',3:'목',4:'금',5:'토',6:'일'}
        hm_df['요일'] = hm_df['날짜'].dt.weekday.map(day_map_num)
        hm_df['월'] = hm_df['날짜'].dt.strftime('%Y-%m')

        pivot = hm_df.groupby(['요일', '월']).size().unstack(fill_value=0)
        day_order = ['월','화','수','목','금','토','일']
        pivot = pivot.reindex([d for d in day_order if d in pivot.index])

        fig_hm = go.Figure(go.Heatmap(
            z=pivot.values,
            x=pivot.columns.tolist(),
            y=pivot.index.tolist(),
            colorscale=[[0, BG_CARD], [0.5, 'rgba(245,166,35,0.53)'], [1, BRAND_COLOR]],
            showscale=True,
            hovertemplate="월: %{x}<br>요일: %{y}<br>발행수: %{z}<extra></extra>",
            text=pivot.values, texttemplate="%{text}",
            textfont=dict(color="#e8e8f0", size=11)
        ))
        fig_hm.update_layout(
            **{**PLOTLY_LAYOUT, 'xaxis': dict(showgrid=False, showline=False, tickfont=dict(color="#8888aa")),
               'yaxis': dict(showgrid=False, showline=False, tickfont=dict(color="#8888aa"))},
            height=340, title="월 × 요일 버즈 히트맵"
        )
        st.plotly_chart(fig_hm, use_container_width=True)

        # 매체별 월간 추이
        section_header("매체별 월간 발행 추이", "뉴스와 블로그는 발행 시즌이 다를 수 있습니다")
        monthly_media = hm_df.groupby(['월', '유형']).size().reset_index(name='건수')
        monthly_media['유형'] = monthly_media['유형'].map(type_label)
        fig_mm = px.line(
            monthly_media, x='월', y='건수', color='유형', markers=True,
            color_discrete_sequence=[BRAND_COLOR, "#5B8DEF", "#A67DF0", "#4CAF94"]
        )
        fig_mm.update_layout(**PLOTLY_LAYOUT, height=280)
        st.plotly_chart(fig_mm, use_container_width=True)

        # 인사이트 도출
        if not pivot.empty:
            max_day = pivot.sum(axis=1).idxmax()
            max_month = pivot.sum(axis=0).idxmax()
            insight_card(f"발행량이 가장 많은 요일은 <b>{max_day}요일</b>이며, 가장 버즈가 많은 월은 <b>{max_month}</b>입니다.")
            insight_card(f"<b>{max_month}</b> 전후로 광고 예산 집중 집행 및 블로그 발행 스케줄을 맞추면 최대 노출 효과를 기대할 수 있습니다.")

    except Exception as e:
        st.error(f"히트맵 생성 중 오류: {e}")


# ════════════════════════════════════════════
# TAB 8: 주제 클러스터 & 콘텐츠 갭
# ════════════════════════════════════════════
with tab_cluster:
    section_header("주제 클러스터 분석", "콘텐츠를 서브 주제 그룹으로 분류하여 콘텐츠 갭(기회)을 발굴합니다")

    # 클러스터 정의 (이모지 제거)
    clusters = {
        "금리·한도": ['금리','이자','한도','대출금리','최저금리','우대금리','고정','변동'],
        "신청·조건": ['신청','조건','자격','서류','절차','방법','필요','심사'],
        "비교·추천": ['비교','추천','차이','장단점','어느','선택','베스트'],
        "후기·경험": ['후기','경험','실제','했더니','써봤','사용했','신청했','결과'],
        "규제·주의": ['규제','주의','위험','부담','우려','한도초과','연체','경고'],
        "혜택·이벤트": ['혜택','이벤트','프로모션','캐시백','포인트','적립','무료','할인'],
        "부동산·시장": ['부동산','아파트','집값','전세','매매','시장','정책','정부'],
    }

    cluster_counts = {}
    cluster_examples = {}
    for cname, ckws in clusters.items():
        mask = f_df['제목'].fillna('').apply(lambda t: any(k in t for k in ckws))
        cluster_counts[cname] = mask.sum()
        cluster_examples[cname] = f_df[mask]['제목'].head(3).tolist()

    cl_df = pd.DataFrame.from_dict(cluster_counts, orient='index', columns=['건수']).sort_values('건수', ascending=False)
    cl_df['비중'] = (cl_df['건수'] / max(cl_df['건수'].sum(), 1) * 100).round(1)

    c1, c2 = st.columns([1, 1.2])

    with c1:
        fig_cl = go.Figure(go.Pie(
            labels=[c.split(' ',1)[1] if ' ' in c else c for c in cl_df.index],
            values=cl_df['건수'],
            hole=0.52,
            marker=dict(
                colors=[BRAND_COLOR,"#5B8DEF","#A67DF0","#4CAF94","#F06B6B","#E0B64A","#8888aa"],
                line=dict(color=BG_MAIN, width=2)
            ),
            textfont=dict(color="#e8e8f0", size=11)
        ))
        fig_cl.update_layout(**PLOTLY_LAYOUT, height=340, title="주제 클러스터 점유율")
        st.plotly_chart(fig_cl, use_container_width=True)

    with c2:
        section_header("클러스터별 상세 현황", "언급 비중이 낮은 클러스터 = 콘텐츠 갭")
        for cname, row in cl_df.iterrows():
            bar_width = int(row['비중'] * 2)
            gap_signal = "잠재적 기회" if row['비중'] < cl_df['비중'].median() else ""
            gap_html = f"&nbsp;<span style='font-size:0.7rem; background:#F5A62322; color:{BRAND_COLOR}; border-radius:4px; padding:1px 6px;'>{gap_signal}</span>" if gap_signal else ""
            
            html_content = (
                f'<div style="background:{BG_CARD}; border:1px solid #2a2a42; border-radius:8px; padding:0.6rem 1rem; margin-bottom:0.4rem;">'
                f'<div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:4px;">'
                f'<span style="font-size:0.85rem; color:#e8e8f0; font-weight:600;">{cname}</span>'
                f'<div><span style="font-size:0.78rem; color:{TEXT_MUTED};">{int(row["건수"])}건</span>{gap_html}</div>'
                f'</div>'
                f'<div style="background:#2a2a42; border-radius:3px; height:5px;">'
                f'<div style="background:{BRAND_COLOR}; width:{min(bar_width,100)}%; height:5px; border-radius:3px;"></div>'
                f'</div>'
                f'</div>'
            )
            st.markdown(html_content, unsafe_allow_html=True)

    # 클러스터별 포스팅 아이디어
    section_header("클러스터별 블로그·SA 콘텐츠 아이디어", "잠재적 기회 클러스터를 중심으로 제안")
    gap_clusters = cl_df[cl_df['비중'] < cl_df['비중'].median()].index.tolist()

    idea_map = {
        "금리·한도": ["현재 최저금리 비교 TOP5", "변동금리 vs 고정금리 비교"],
        "신청·조건": ["신청 조건 완벽 체크리스트", "1금융 vs 2금융 심사 조건 차이점 총정리"],
        "후기·경험": ["실제 신청 후기: 한도 결과", "은행별 금리 협상 성공 경험담"],
        "규제·주의": ["DSR 규제 변경 영향 분석", "대출 연체 방지 대처 방법 5가지"],
        "혜택·이벤트": ["우대금리 혜택 상품 리스트", "이번 달 금융 대출 이벤트 총정리"],
        "부동산·시장": ["부동산 정책 변화와 대출 영향", "집값 등락에 따른 대출 전략"],
        "비교·추천": ["은행별 대출 조건 한눈에 비교하기", "맞춤 상품 추천 기준 안내"],
    }

    if gap_clusters:
        for gc in gap_clusters[:3]:
            ideas = idea_map.get(gc, [])
            if ideas:
                st.markdown(f"<div style='font-size:0.82rem; color:{TEXT_MUTED}; font-weight:700; margin-top:0.8rem;'>{gc} — 추천 아이디어</div>", unsafe_allow_html=True)
                tags_html = "".join([tag_card(idea) for idea in ideas])
                st.markdown(f"<div style='line-height:2.2;'>{tags_html}</div>", unsafe_allow_html=True)
    else:
        insight_card("모든 클러스터가 균등하게 다뤄지고 있습니다. 새로운 키워드로 수집 범위를 넓혀보세요.")
