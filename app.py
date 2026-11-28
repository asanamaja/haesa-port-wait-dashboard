"""항구별 선박 대기시간 대시보드 (Streamlit + pandas)
실행: streamlit run app.py
"""
from pathlib import Path

import pandas as pd
import streamlit as st

import analysis
from generate_data import generate

st.set_page_config(page_title="항구별 선박 대기시간 대시보드", page_icon="⚓", layout="wide")
st.title("⚓ 항구별 선박 대기시간 대시보드")
st.caption("가상 입항 데이터 기반 · 대기시간 = 선석 접안시각 − 묘박지 도착시각")

DATA = Path(__file__).parent / "data" / "vessel_calls.csv"


@st.cache_data
def get_data(uploaded) -> pd.DataFrame:
    if uploaded is not None:
        return analysis.load(uploaded)
    if not DATA.exists():
        DATA.parent.mkdir(exist_ok=True)
        generate().to_csv(DATA, index=False, encoding="utf-8-sig")
    return analysis.load(DATA)


# ---- 사이드바 ----
st.sidebar.header("필터")
up = st.sidebar.file_uploader("CSV 직접 업로드 (선택)", type="csv")
df = get_data(up)
ports = st.sidebar.multiselect("항구", sorted(df["port"].unique()), default=sorted(df["port"].unique()))
types = st.sidebar.multiselect("선종", sorted(df["vessel_type"].unique()), default=sorted(df["vessel_type"].unique()))
dmin, dmax = df["date"].min().date(), df["date"].max().date()
period = st.sidebar.date_input("기간", (dmin, dmax), min_value=dmin, max_value=dmax)
threshold = st.sidebar.slider("장기 대기 기준 (시간)", 12, 72, 24, step=6)

f = df[df["port"].isin(ports) & df["vessel_type"].isin(types)]
if len(period) == 2:
    f = f[(f["date"].dt.date >= period[0]) & (f["date"].dt.date <= period[1])]
if f.empty:
    st.warning("조건에 맞는 데이터가 없습니다.")
    st.stop()

# ---- KPI ----
c1, c2, c3, c4 = st.columns(4)
c1.metric("입항 건수", f"{len(f):,}")
c2.metric("평균 대기", f"{f['wait_hours'].mean():.1f} h")
c3.metric("P90 대기", f"{f['wait_hours'].quantile(0.9):.1f} h")
c4.metric(f"{threshold}h 이상 대기", f"{(f['wait_hours'] >= threshold).sum():,}척")

tab1, tab2, tab3, tab4 = st.tabs(["항구별 비교", "일별 추이", "선종 × 항구", "장기 대기 선박"])
with tab1:
    s = analysis.port_summary(f)
    st.bar_chart(s["평균 대기(h)"])
    st.dataframe(s, width="stretch")
with tab2:
    st.line_chart(analysis.daily_wait(f).rolling(3, min_periods=1).mean())
    st.caption("3일 이동평균")
with tab3:
    st.dataframe(analysis.type_wait(f).style.background_gradient(cmap="Blues"), width="stretch")
with tab4:
    lw = analysis.long_wait(f, threshold)
    st.write(f"{threshold}시간 이상 대기한 선박: **{len(lw)}척**")
    st.dataframe(lw, width="stretch", hide_index=True)
    st.download_button("CSV 다운로드", lw.to_csv(index=False).encode("utf-8-sig"), "long_wait.csv", "text/csv")
