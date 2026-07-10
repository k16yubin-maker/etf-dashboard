"""
ETF 자금유입 현황 대시보드
실행: python -m streamlit run etf_inflow.py
"""

import json, os, re, requests
from datetime import datetime, timedelta
import pandas as pd
import streamlit as st
import plotly.graph_objects as go

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 로컬 실행: 아래 직접 입력
# Streamlit Cloud: secrets.toml에 입력 (코드에 키 넣지 말 것)
import streamlit as st
try:
    KRX_AUTH_KEY = st.secrets["KRX_AUTH_KEY"]
except Exception:
    KRX_AUTH_KEY = "여기에_KRX_인증키_입력"  # 로컬 실행 시 여기 입력

HISTORY_FILE = "etf_history.json"
KRX_API_URL  = "https://data-dbg.krx.co.kr/svc/apis/etp/etf_bydd_trd"
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

SEMI_LEV = {
    "0193T0": "KODEX SK하이닉스단일종목레버리지",
    "0193W0": "KODEX 삼성전자단일종목레버리지",
}
SEMI = {
    "395160": "KODEX AI반도체TOP2플러스",
    "0167A0": "SOL AI반도체TOP2플러스",
    "091160": "KODEX 반도체",
    "091230": "TIGER 반도체",
    "469150": "ACE AI반도체TOP3+",
    "395270": "HANARO Fn K-반도체",
    "396500": "TIGER 반도체TOP10",
}
NON_SEMI = {
    "229200": "KODEX 코스닥150",
    "487240": "KODEX AI전력핵심설비",
    "466920": "SOL 조선TOP3플러스",
    "462900": "KoAct 바이오헬스케어액티브",
    "364970": "TIGER 바이오TOP10",
    "0148J0": "TIGER 코리아휴머노이드로봇산업",
    "0204D0": "KODEX 현대차로보틱스밸류체인TOP3플러스",
}
ALL_TICKERS = {**SEMI_LEV, **SEMI, **NON_SEMI}

SHORT_NAME = {
    "0193T0": "KODEX SK하이닉스 레버리지",
    "0193W0": "KODEX 삼성전자 레버리지",
    "395160": "KODEX AI반도체TOP2+",
    "0167A0": "SOL AI반도체TOP2+",
    "091160": "KODEX 반도체",
    "091230": "TIGER 반도체",
    "469150": "ACE AI반도체TOP3+",
    "395270": "HANARO Fn K-반도체",
    "396500": "TIGER 반도체TOP10",
    "229200": "KODEX 코스닥150",
    "487240": "KODEX AI전력핵심설비",
    "466920": "SOL 조선TOP3+",
    "462900": "KoAct 바이오헬스(액티브)",
    "364970": "TIGER 바이오TOP10",
    "0148J0": "TIGER 코리아휴머노이드",
    "0204D0": "KODEX 현대차로보틱스TOP3+",
}

# ── KRX API ───────────────────────────────────────────────

def krx_api_available():
    return KRX_AUTH_KEY and KRX_AUTH_KEY != "여기에_KRX_인증키_입력"

def fetch_from_krx(date_yyyymmdd):
    try:
        r = requests.get(KRX_API_URL,
                         headers={"AUTH_KEY": KRX_AUTH_KEY},
                         params={"basDd": date_yyyymmdd},
                         timeout=10)
        if r.status_code != 200:
            return None, f"API 오류 ({r.status_code})"
        rows = r.json().get("OutBlock_1", [])
        if not rows:
            return None, "데이터 없음 (휴장일?)"
        snap = {}
        for row in rows:
            code = row.get("ISU_CD", "").strip()
            if code not in ALL_TICKERS:
                continue
            try:
                nav    = float(str(row.get("NAV", row.get("TDD_CLSPRC", 0))).replace(",", ""))
                shares = int(str(row.get("LIST_SHRS", row.get("LSTG_SHRS", 0))).replace(",", ""))
                snap[code] = {"nav": nav, "shares": shares}
            except:
                continue
        return snap, None
    except Exception as e:
        return None, str(e)

# ── 파일 파싱 ─────────────────────────────────────────────

def parse_xlsx(file, manual_date=None):
    name = getattr(file, "name", "")
    m8 = re.search(r"(20\d{6})", name)
    m4 = re.match(r"^(\d{4})\.xlsx$", name, re.IGNORECASE)

    if m8:
        d = m8.group(1)
        date_key = f"{d[:4]}-{d[4:6]}-{d[6:]}"
    elif m4:
        mmdd = m4.group(1)
        date_key = f"2026-{mmdd[:2]}-{mmdd[2:]}"
    elif manual_date:
        date_key = manual_date
    else:
        date_key = None

    df = pd.read_excel(file, header=0, dtype={"종목코드": str})
    df["종목코드"] = df["종목코드"].str.strip()
    snap = {}
    for _, row in df.iterrows():
        code = row["종목코드"]
        if code not in ALL_TICKERS:
            continue
        try:
            nav    = float(str(row["순자산가치(NAV)"]).replace(",", ""))
            shares = int(str(row["상장좌수"]).replace(",", ""))
            snap[code] = {"nav": nav, "shares": shares}
        except:
            continue
    return date_key, snap

# ── 히스토리 ──────────────────────────────────────────────

def load_history():
    if os.path.exists(HISTORY_FILE):
        with open(HISTORY_FILE) as f:
            return json.load(f)
    return {}

def save_history(history):
    keys = sorted(history.keys())
    for k in keys[:-60]:
        del history[k]
    with open(HISTORY_FILE, "w") as f:
        json.dump(history, f, ensure_ascii=False, indent=2)

def calc_inflows(history):
    dates = sorted(history.keys())
    result = {}
    for i, d in enumerate(dates):
        if i == 0:
            continue
        prev = dates[i - 1]
        day = {}
        for code in ALL_TICKERS:
            if code in history[d] and code in history[prev]:
                cur = history[d][code]
                prv = history[prev][code]
                val = round((cur["shares"] - prv["shares"]) * cur["nav"] / 1e8, 1)
                day[code] = val
        result[d] = day
    return result

# ── UI 설정 ───────────────────────────────────────────────

st.set_page_config(page_title="ETF 자금유입", page_icon="💰", layout="wide")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', 'Noto Sans KR', sans-serif;
    background-color: #FFFFFF !important;
    color: #1A1D23;
}
.main, .block-container { background-color: #FFFFFF !important; }
.block-container { padding: 1.5rem 2rem; max-width: 1400px; }

/* 사이드바 완전 화이트 */
section[data-testid="stSidebar"] { background-color: #FFFFFF !important; border-right: 1px solid #E5E7EB; }
section[data-testid="stSidebar"] > div { background-color: #FFFFFF !important; }
section[data-testid="stSidebar"] * { color: #1A1D23 !important; background-color: transparent; }
section[data-testid="stSidebar"] .stSelectbox > div > div { background-color: #F9FAFB !important; border: 1px solid #E5E7EB !important; color: #1A1D23 !important; }
section[data-testid="stSidebar"] .stDateInput > div > div { background-color: #F9FAFB !important; border: 1px solid #E5E7EB !important; }

/* 날짜 선택 드롭다운 */
.stSelectbox > div > div { background-color: #F9FAFB !important; color: #1A1D23 !important; border: 1px solid #E5E7EB !important; }
div[data-baseweb="select"] { background-color: #F9FAFB !important; }
div[data-baseweb="select"] * { background-color: #F9FAFB !important; color: #1A1D23 !important; }

/* 파일 업로더 */
[data-testid="stFileUploader"] { background-color: #F9FAFB !important; border: 1px dashed #D1D5DB !important; border-radius: 8px; }
[data-testid="stFileUploader"] * { color: #374151 !important; }

/* 데이터프레임 */
[data-testid="stDataFrame"] { background-color: #FFFFFF !important; }
iframe { background-color: #FFFFFF !important; }

.hdr {
    background: linear-gradient(135deg, #1E3A5F 0%, #0F2440 100%);
    border-radius: 12px; padding: 1.4rem 2rem; margin-bottom: 1.4rem;
}
.hdr-title { font-size: 1.5rem; font-weight: 700; color: #FFFFFF; letter-spacing: -0.3px; }
.hdr-sub   { font-size: 0.82rem; color: #94B4D4; margin-top: 4px; }

.card {
    background: #FFFFFF; border: 1px solid #E5E7EB;
    border-radius: 10px; padding: 1rem 1.3rem;
    box-shadow: 0 1px 4px rgba(0,0,0,0.06);
}
.card-label { font-size: 0.70rem; color: #6B7280; text-transform: uppercase; letter-spacing: 0.07em; font-weight: 600; }
.card-val   { font-family: 'JetBrains Mono', monospace; font-size: 1.65rem; font-weight: 600; margin-top: 5px; }
.card-sub   { font-size: 0.75rem; color: #9CA3AF; margin-top: 3px; }

.sec-title {
    font-size: 1.0rem; font-weight: 700; color: #111827;
    border-bottom: 2px solid #E5E7EB;
    padding-bottom: 8px; margin-bottom: 14px;
}

.api-badge-on  { background:#DCFCE7; color:#15803D; border:1px solid #86EFAC; padding:2px 10px; border-radius:20px; font-size:0.72rem; font-weight:600; }
.api-badge-off { background:#FEF3C7; color:#92400E; border:1px solid #FCD34D; padding:2px 10px; border-radius:20px; font-size:0.72rem; font-weight:600; }

/* 탭 스타일 */
.stTabs [data-baseweb="tab-list"] { background-color: #FFFFFF !important; }
.stTabs [data-baseweb="tab"] { background-color: #FFFFFF !important; color: #374151 !important; }
.stTabs [aria-selected="true"] { color: #111827 !important; }

/* 토글/슬라이더 */
[data-testid="stSlider"] * { color: #374151 !important; }
/* 토글 스위치 - 강제 표시 */
[data-testid="stToggle"] { background: transparent !important; }
[data-testid="stToggle"] p { color: #374151 !important; }
[data-testid="stToggle"] span { color: #374151 !important; }
[data-testid="stToggle"] label { color: #374151 !important; }
[data-testid="stToggle"] > label { display: flex !important; align-items: center !important; gap: 8px; }
.stCheckbox > label { color: #374151 !important; }
/* 토글 트랙 */
button[role="switch"] { background-color: #E5E7EB !important; border: 1px solid #D1D5DB !important; }
button[role="switch"][aria-checked="true"] { background-color: #DC2626 !important; }
button[role="switch"] > div { background-color: #FFFFFF !important; }
</style>
""", unsafe_allow_html=True)

# ── 사이드바 ──────────────────────────────────────────────

with st.sidebar:
    st.markdown("### 💰 ETF 자금유입")

    # API 상태
    if krx_api_available():
        st.markdown('<span class="api-badge-on">● KRX API 연결됨</span>', unsafe_allow_html=True)
    else:
        st.markdown('<span class="api-badge-off">○ KRX API 미연결</span>', unsafe_allow_html=True)
        st.caption("etf_inflow.py 상단에 KRX_AUTH_KEY 입력 시 자동 수집")

    st.divider()

    # KRX API 자동 수집
    if krx_api_available():
        st.markdown("**자동 데이터 수집**")

        today = datetime.today()
        if today.weekday() >= 5 or today.hour < 16:
            delta = 1
            while (today - timedelta(days=delta)).weekday() >= 5:
                delta += 1
            default_dt = today - timedelta(days=delta)
        else:
            default_dt = today

        # 단일 날짜 수집
        fetch_date = st.date_input("수집 기준일", value=default_dt.date())
        if st.button("🔄 오늘 데이터 수집", use_container_width=True, type="primary"):
            date_str = fetch_date.strftime("%Y%m%d")
            date_key = fetch_date.strftime("%Y-%m-%d")
            with st.spinner(f"{date_key} 수집 중..."):
                snap, err = fetch_from_krx(date_str)
            if snap:
                history = load_history()
                history[date_key] = snap
                save_history(history)
                st.success(f"✅ {date_key} 저장 ({len(snap)}종목)")
                st.rerun()
            else:
                st.error(f"❌ 실패: {err}")

        # 기간 일괄 수집
        st.markdown("**과거 기간 일괄 수집**")
        col_a, col_b = st.columns(2)
        with col_a:
            bulk_start = st.date_input("시작일", value=(default_dt - timedelta(days=30)).date(), key="bulk_s")
        with col_b:
            bulk_end   = st.date_input("종료일", value=default_dt.date(), key="bulk_e")

        if st.button("📦 기간 전체 수집", use_container_width=True):
            # 시작~종료 사이 영업일 계산
            business_days = []
            cur = bulk_start
            while cur <= bulk_end:
                if cur.weekday() < 5:
                    business_days.append(cur)
                cur += timedelta(days=1)

            if not business_days:
                st.warning("영업일이 없습니다.")
            else:
                history = load_history()
                progress = st.progress(0, text="수집 시작...")
                ok, fail = 0, 0
                for i, d in enumerate(business_days):
                    date_str = d.strftime("%Y%m%d")
                    date_key = d.strftime("%Y-%m-%d")
                    if date_key in history:
                        ok += 1
                    else:
                        snap, err = fetch_from_krx(date_str)
                        if snap:
                            history[date_key] = snap
                            ok += 1
                        else:
                            fail += 1
                    progress.progress((i+1)/len(business_days),
                                      text=f"{date_key} 수집 중... ({i+1}/{len(business_days)})")
                save_history(history)
                progress.empty()
                st.success(f"✅ 완료: {ok}일 수집 / {fail}일 실패(휴장일 포함)")
                st.rerun()

        st.divider()

    # 수동 파일 업로드
    st.markdown("**수동 파일 업로드**")
    st.caption("KRX에서 받은 xlsx 여러 개 동시 업로드 가능")
    uploaded_files = st.file_uploader(
        "xlsx 파일", type=["xlsx"],
        accept_multiple_files=True,
        label_visibility="collapsed"
    )

    if uploaded_files:
        unknown = [f for f in uploaded_files
                   if not re.search(r"(20\d{6})", getattr(f, "name", ""))
                   and not re.match(r"^\d{4}\.xlsx$", getattr(f, "name", ""), re.IGNORECASE)]
        manual_date = None
        if unknown:
            st.warning(f"날짜 인식 불가: {[f.name for f in unknown]}")
            pick = st.date_input("기준일 직접 선택", value=datetime.today().date(), key="manual_dt")
            manual_date = pick.strftime("%Y-%m-%d") if pick else None

        history = load_history()
        added = []
        for f in uploaded_files:
            is_unk = f in unknown
            date_key, snap = parse_xlsx(f, manual_date if is_unk else None)
            if date_key and snap:
                history[date_key] = snap
                added.append(date_key)
        save_history(history)
        if added:
            st.success(f"✅ 저장됨: {', '.join(sorted(set(added)))}")

    st.divider()
    st.markdown("**표시 설정**")
    show_lev = st.checkbox("레버리지 포함", value=True)
    n_days   = st.slider("트렌드 기간 (일)", 3, 30, 10)

# ── 데이터 로드 ───────────────────────────────────────────

history        = load_history()
inflow_by_date = calc_inflows(history)
avail_dates    = sorted(inflow_by_date.keys())

if len(avail_dates) == 0:
    st.markdown("""<div class="hdr">
      <div class="hdr-title">💰 ETF 자금유입 현황</div>
      <div class="hdr-sub">데이터가 아직 없습니다</div>
    </div>""", unsafe_allow_html=True)
    if krx_api_available():
        st.info("사이드바에서 **KRX에서 데이터 수집** 버튼을 눌러 이틀치 이상 수집하세요.")
    else:
        st.info("사이드바에서 날짜 다른 xlsx 파일 **2개 이상** 업로드하세요.\n\n"
                "예) 0708.xlsx + 0709.xlsx + 0710.xlsx 동시 업로드")
    st.stop()

# ── 날짜 선택 ─────────────────────────────────────────────

with st.sidebar:
    st.divider()
    st.markdown("**날짜 선택**")
    sel_date = st.selectbox(
        "기준일", options=avail_dates[::-1],
        format_func=lambda d: d[5:].replace("-", "/") + (" ◀ 최신" if d == avail_dates[-1] else ""),
        label_visibility="collapsed"
    )

sel_inflows   = inflow_by_date[sel_date]
trend_dates   = avail_dates[-n_days:]
semi_codes    = list(SEMI.keys()) + (list(SEMI_LEV.keys()) if show_lev else [])
nonsemi_codes = list(NON_SEMI.keys())

# ── 헤더 ─────────────────────────────────────────────────

st.markdown(f"""<div class="hdr">
  <div class="hdr-title">💰 ETF 자금유입 현황</div>
  <div class="hdr-sub">기준일: {sel_date} &nbsp;|&nbsp; 보유 데이터: {', '.join(d[5:].replace('-','/') for d in avail_dates)}</div>
</div>""", unsafe_allow_html=True)

# ── 메트릭 카드 ───────────────────────────────────────────

semi_total    = sum(sel_inflows.get(c, 0) for c in semi_codes if c in sel_inflows)
nonsemi_total = sum(sel_inflows.get(c, 0) for c in nonsemi_codes if c in sel_inflows)
total         = semi_total + nonsemi_total
valid         = {c: v for c, v in sel_inflows.items() if c in ALL_TICKERS}
top_code      = max(valid, key=lambda c: valid[c]) if valid else None

def card(label, val_str, sub, color):
    return f"""<div class="card">
      <div class="card-label">{label}</div>
      <div class="card-val" style="color:{color}">{val_str}</div>
      <div class="card-sub">{sub}</div>
    </div>"""

c1, c2, c3, c4 = st.columns(4)
with c1:
    st.markdown(card("전체 자금유입", f"{total:+,.0f}억", f"{sel_date} 기준",
                     "#DC2626" if total > 0 else "#16A34A"), unsafe_allow_html=True)
with c2:
    st.markdown(card("반도체 합계", f"{semi_total:+,.0f}억", f"{len(semi_codes)}개 종목",
                     "#DC2626" if semi_total > 0 else "#16A34A"), unsafe_allow_html=True)
with c3:
    st.markdown(card("비반도체 합계", f"{nonsemi_total:+,.0f}억", f"{len(nonsemi_codes)}개 종목",
                     "#DC2626" if nonsemi_total > 0 else "#16A34A"), unsafe_allow_html=True)
with c4:
    if top_code:
        st.markdown(card("당일 1위", f"{valid[top_code]:+,.0f}억",
                         SHORT_NAME.get(top_code, top_code), "#DC2626"), unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)

# ── 막대 차트 ─────────────────────────────────────────────

CHART_BG = "#FFFFFF"
GRID_COLOR = "#F3F4F6"

def bar_chart(codes, color_pos, color_neg):
    data = [(SHORT_NAME.get(c, c), sel_inflows[c])
            for c in codes if c in sel_inflows]
    if not data:
        st.info("데이터 없음 (전일 데이터와 비교 불가)")
        return None
    names  = [d[0] for d in data]
    values = [d[1] for d in data]
    colors = [color_pos if v >= 0 else color_neg for v in values]
    pad    = max(abs(v) for v in values) * 0.3 if values else 50

    fig = go.Figure(go.Bar(
        x=values, y=names, orientation="h",
        marker_color=colors,
        text=[f"{v:+,.1f}억" for v in values],
        textposition="outside",
        textfont=dict(color="#111827", size=11, family="JetBrains Mono"),
    ))
    fig.update_layout(
        plot_bgcolor=CHART_BG, paper_bgcolor=CHART_BG,
        font=dict(color="#374151", family="Inter"),
        height=max(45 * len(names) + 60, 180),
        margin=dict(l=10, r=90, t=10, b=10),
        xaxis=dict(showgrid=True, gridcolor=GRID_COLOR, zeroline=True,
                   zerolinecolor="#D1D5DB", zerolinewidth=1.5,
                   tickfont=dict(color="#6B7280"),
                   range=[min(values) - pad, max(values) + pad]),
        yaxis=dict(autorange="reversed", tickfont=dict(color="#111827", size=11)),
        showlegend=False,
    )
    return fig

col1, col2 = st.columns(2)
with col1:
    st.markdown('<div class="sec-title">📡 반도체 ETF 자금유입</div>', unsafe_allow_html=True)
    fig1 = bar_chart(semi_codes, "#DC2626", "#16A34A")
    if fig1:
        st.plotly_chart(fig1, use_container_width=True)
with col2:
    st.markdown('<div class="sec-title">🌐 비반도체 ETF 자금유입</div>', unsafe_allow_html=True)
    fig2 = bar_chart(nonsemi_codes, "#DC2626", "#16A34A")
    if fig2:
        st.plotly_chart(fig2, use_container_width=True)

# ── 트렌드 ───────────────────────────────────────────────

if len(trend_dates) >= 2:
    st.divider()
    st.markdown('<div class="sec-title">📈 자금유입 트렌드</div>', unsafe_allow_html=True)

    tab1, tab2, tab3 = st.tabs(["섹터 합계 비교", "반도체 개별", "비반도체 개별"])
    xlabels = [d[5:].replace("-", "/") for d in trend_dates]

    def trend_line(codes, palette):
        fig = go.Figure()
        for code, color in zip(codes, palette):
            vals = [inflow_by_date.get(d, {}).get(code) for d in trend_dates]
            fig.add_trace(go.Scatter(
                x=xlabels, y=vals, name=SHORT_NAME.get(code, code),
                line=dict(color=color, width=2), marker=dict(size=6),
                connectgaps=False,
            ))
        fig.add_hline(y=0, line_color="#D1D5DB", line_width=1.5)
        fig.update_layout(
            plot_bgcolor=CHART_BG, paper_bgcolor=CHART_BG,
            font=dict(color="#374151", family="Inter"), height=320,
            margin=dict(l=10, r=10, t=10, b=10),
            legend=dict(bgcolor="#FFFFFF", bordercolor="#E5E7EB", borderwidth=1, font=dict(size=10, color="#374151")),
            xaxis=dict(showgrid=True, gridcolor=GRID_COLOR, tickfont=dict(color="#6B7280")),
            yaxis=dict(showgrid=True, gridcolor=GRID_COLOR, tickfont=dict(color="#6B7280"), ticksuffix="억"),
        )
        return fig

    SEMI_PAL    = ["#DC2626","#EA580C","#D97706","#65A30D","#0891B2","#7C3AED","#DB2777","#9F1239","#1D4ED8"]
    NONSEMI_PAL = ["#DC2626","#16A34A","#EA580C","#D97706","#059669","#9F1239","#65A30D"]

    with tab1:
        s_vals = [sum(inflow_by_date.get(d, {}).get(c, 0) for c in semi_codes if c in inflow_by_date.get(d, {})) for d in trend_dates]
        n_vals = [sum(inflow_by_date.get(d, {}).get(c, 0) for c in nonsemi_codes if c in inflow_by_date.get(d, {})) for d in trend_dates]
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=xlabels, y=s_vals, name="🔴 반도체 합계",
                                  line=dict(color="#DC2626", width=2.5), marker=dict(size=7),
                                  fill="tozeroy", fillcolor="rgba(220,38,38,0.06)"))
        fig.add_trace(go.Scatter(x=xlabels, y=n_vals, name="🟢 비반도체 합계",
                                  line=dict(color="#16A34A", width=2.5), marker=dict(size=7),
                                  fill="tozeroy", fillcolor="rgba(22,163,74,0.06)"))
        fig.add_hline(y=0, line_color="#D1D5DB", line_width=1.5)
        fig.update_layout(plot_bgcolor=CHART_BG, paper_bgcolor=CHART_BG,
                          font=dict(color="#374151"), height=300,
                          margin=dict(l=10, r=10, t=10, b=10),
                          legend=dict(bgcolor="#FFFFFF", bordercolor="#E5E7EB", borderwidth=1,
                                      font=dict(size=12, color="#111827")),
                          xaxis=dict(showgrid=True, gridcolor=GRID_COLOR, tickfont=dict(color="#6B7280")),
                          yaxis=dict(showgrid=True, gridcolor=GRID_COLOR, tickfont=dict(color="#6B7280"), ticksuffix="억"))
        st.plotly_chart(fig, use_container_width=True)

    with tab2:
        st.plotly_chart(trend_line(semi_codes, SEMI_PAL), use_container_width=True)
    with tab3:
        st.plotly_chart(trend_line(nonsemi_codes, NONSEMI_PAL), use_container_width=True)

# ── 테이블 ───────────────────────────────────────────────

st.divider()
st.markdown('<div class="sec-title">📋 전체 상세</div>', unsafe_allow_html=True)

# 선택 날짜 기준 최근 5일 + 역순 (최신 왼쪽)
sel_idx      = avail_dates.index(sel_date)
show_dates   = avail_dates[max(0, sel_idx - 4): sel_idx + 1]
show_dates_r = list(reversed(show_dates))  # 최신이 왼쪽

def style_cell(val):
    if val == "-":
        return "color: #D1D5DB; background-color: #FFFFFF"
    try:
        num = float(str(val).replace(",", "").replace("+", ""))
        if num > 0:
            return "color: #111827; font-weight: 600; background-color: #FFFFFF"
        elif num < 0:
            return "color: #6B7280; background-color: #FFFFFF"
        return "color: #9CA3AF; background-color: #FFFFFF"
    except:
        return "background-color: #FFFFFF"

def make_section(title, codes, bg_header):
    rows = []
    for code in codes:
        name = ALL_TICKERS[code]
        row  = {"종목명": name}
        week_sum = 0.0
        has_data = False
        for d in show_dates_r:
            label = d[5:].replace("-", "/")
            val   = inflow_by_date.get(d, {}).get(code)
            row[label] = f"{val:+,.1f}" if val is not None else "-"
            if val is not None:
                week_sum += val
                has_data = True
        row["📅 5일 합계"] = f"{week_sum:+,.1f}" if has_data else "-"
        rows.append(row)

    df_sec = pd.DataFrame(rows)
    date_cols = [c for c in df_sec.columns if c not in ["종목명"]]

    try:
        styled = df_sec.style.map(style_cell, subset=date_cols)
    except AttributeError:
        styled = df_sec.style.applymap(style_cell, subset=date_cols)

    styled = styled.set_properties(
        **{"background-color": "#FFFFFF", "color": "#111827"}, subset=["종목명"]
    ).set_table_styles([
        {"selector": "thead th", "props": [
            ("background-color", bg_header),
            ("color", "#374151"),
            ("font-weight", "700"),
            ("font-size", "0.78rem"),
            ("border-bottom", "2px solid #E5E7EB"),
            ("padding", "8px 12px"),
        ]},
        {"selector": "thead th:first-child", "props": [
            ("background-color", bg_header),
            ("min-width", "220px"),
        ]},
        {"selector": "td", "props": [
            ("border-bottom", "1px solid #F3F4F6"),
            ("padding", "7px 12px"),
        ]},
        {"selector": "tbody tr:last-child td", "props": [
            ("border-bottom", "2px solid #E5E7EB"),
        ]},
    ])

    st.markdown(f"<div style='font-size:0.85rem;font-weight:700;color:#374151;margin-bottom:6px'>{title}</div>",
                unsafe_allow_html=True)
    st.dataframe(styled, use_container_width=True,
                 height=min(38 * len(rows) + 50, 380), hide_index=True)

# 반도체 섹션
semi_codes_tbl = []
if show_lev:
    semi_codes_tbl += list(SEMI_LEV.keys())
semi_codes_tbl += list(SEMI.keys())
make_section("📡 반도체 ETF", semi_codes_tbl, "#FFF5F5")

st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)

# 비반도체 섹션
make_section("🌐 비반도체 ETF", list(NON_SEMI.keys()), "#F0F7FF")

st.markdown(
    f"<div style='text-align:right;color:#9CA3AF;font-size:0.72rem;margin-top:6px'>"
    f"단위: 억원 &nbsp;|&nbsp; 자금유입 = (오늘 상장좌수 - 전일 상장좌수) × 오늘 NAV"
    f"&nbsp;|&nbsp; {datetime.now().strftime('%H:%M:%S')}</div>",
    unsafe_allow_html=True
)
