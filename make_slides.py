"""15주차 발표자료(pptx) 생성: python make_slides.py"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

import analysis

plt.rcParams["font.family"] = "Malgun Gothic"
plt.rcParams["axes.unicode_minus"] = False
NAVY, TEAL, GRAY = RGBColor(0x0B, 0x2A, 0x4A), RGBColor(0x1B, 0x8A, 0x9E), RGBColor(0x55, 0x5F, 0x6B)
C = "#1B8A9E"

df = analysis.load("data/vessel_calls.csv")
s = analysis.port_summary(df)

# ---- 차트 ----
fig, ax = plt.subplots(figsize=(7, 4))
ax.barh(s.index[::-1], s["평균 대기(h)"][::-1], color=C)
for i, v in enumerate(s["평균 대기(h)"][::-1]):
    ax.text(v + 0.2, i, f"{v}h", va="center")
ax.set_xlabel("평균 대기시간 (h)"); ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout(); fig.savefig("slides/c_port.png", dpi=160); plt.close()

fig, ax = plt.subplots(figsize=(7, 4))
d = analysis.daily_wait(df).rolling(7, min_periods=1).mean()
for p in d.columns: ax.plot(d.index, d[p], label=p, lw=1.8)
ax.set_ylabel("대기시간 7일 이동평균 (h)"); ax.legend(fontsize=8, ncol=2); ax.spines[["top", "right"]].set_visible(False)
fig.autofmt_xdate(); fig.tight_layout(); fig.savefig("slides/c_daily.png", dpi=160); plt.close()

fig, ax = plt.subplots(figsize=(7, 4))
t = analysis.type_wait(df)
im = ax.imshow(t.values, cmap="Blues")
ax.set_xticks(range(len(t.columns)), t.columns); ax.set_yticks(range(len(t.index)), t.index)
for i in range(t.shape[0]):
    for j in range(t.shape[1]): ax.text(j, i, t.values[i, j], ha="center", va="center", fontsize=9)
fig.tight_layout(); fig.savefig("slides/c_heat.png", dpi=160); plt.close()

# ---- 슬라이드 ----
prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
blank = prs.slide_layouts[6]


def tx(sl, text, x, y, w, h, size=20, bold=False, color=GRAY):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = tb.text_frame; tf.word_wrap = True
    for i, line in enumerate(text if isinstance(text, list) else [text]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line; p.font.size = Pt(size); p.font.bold = bold; p.font.color.rgb = color; p.space_after = Pt(8)


def slide(title):
    sl = prs.slides.add_slide(blank)
    bar = sl.shapes.add_shape(1, 0, 0, Inches(0.25), prs.slide_height); bar.fill.solid(); bar.fill.fore_color.rgb = TEAL; bar.line.fill.background()
    tx(sl, title, 0.7, 0.4, 12, 1, 34, True, NAVY)
    return sl


sl = prs.slides.add_slide(blank)
bg = sl.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height); bg.fill.solid(); bg.fill.fore_color.rgb = NAVY; bg.line.fill.background()
tx(sl, "항구별 선박 대기시간 대시보드", 0.9, 2.3, 11.5, 1.2, 46, True, RGBColor(255, 255, 255))
tx(sl, "해사소프트웨어 · Mini Project 15주차 발표 (주제 1-20, Streamlit + pandas)", 0.9, 3.7, 11.5, 0.6, 22, False, RGBColor(0xBF, 0xE3, 0xEA))
tx(sl, "1반 · 20230580 · 최재윤", 0.9, 5.6, 11, 0.6, 20, False, RGBColor(255, 255, 255))

sl = slide("1. 프로젝트 소개")
tx(sl, ["■ 문제: 항구 혼잡으로 선박이 선석을 받기 전 묘박지에서 오래 대기 → 운항 지연·비용 증가",
        "■ 목표: 항구·선종·기간별 대기시간을 한눈에 비교하고 장기 대기 선박을 찾아내는 대시보드",
        "■ 대기시간 정의: 선석 접안시각 − 묘박지 도착시각",
        "■ 기술: Streamlit + pandas (외부 API·다운로드 없이 가상 데이터 사용)"], 0.8, 1.7, 11.8, 4.5, 24)

sl = slide("2. 데이터 (Claude 생성 가상 데이터)")
tx(sl, [f"■ 5개 항구 × 90일, 총 {len(df):,}건의 입항 기록 (generate_data.py)",
        "■ 컬럼: call_id, vessel_name, vessel_type, port, arrival_time, berth_time, departure_time",
        "■ 현실감을 위한 규칙: 항구별 혼잡도 차이, 선종별 대기 배수(유조선·벌크선 길게),",
        "    주말 입항 증가, 태풍 등 이벤트일 대기 급증(약 4%), 로그정규 분포 + 상한 120h"], 0.8, 1.7, 11.8, 4.5, 22)

sl = slide("3. 구현 구조")
tx(sl, ["generate_data.py  →  data/vessel_calls.csv  →  analysis.py  →  app.py (Streamlit)",
        "",
        "• analysis.py: load(대기시간 계산) · port_summary · daily_wait · type_wait · long_wait",
        "• app.py: 사이드바 필터(항구·선종·기간·기준시간) + KPI 4개 + 탭 4개",
        "• CSV 직접 업로드 지원 · 장기 대기 선박 CSV 다운로드"], 0.8, 1.7, 11.8, 4.5, 22)

sl = slide("4. 결과 ① 항구별 평균 대기시간")
sl.shapes.add_picture("slides/c_port.png", Inches(0.7), Inches(1.6), width=Inches(7.2))
top, low = s.index[0], s.index[-1]
tx(sl, [f"• 가장 긴 항구: {top} {s['평균 대기(h)'].iloc[0]}h", f"• 가장 짧은 항구: {low} {s['평균 대기(h)'].iloc[-1]}h",
        f"• P90 기준 {top}은 {s['P90(h)'].iloc[0]}h → 10척 중 1척은 이보다 오래 대기",
        "• 입항 건수가 가장 많은 부산항보다 울산항의 대기가 더 길다 (건수 ≠ 대기)"], 8.2, 2.0, 4.8, 4.5, 18)

sl = slide("5. 결과 ② 일별 추이 (7일 이동평균)")
sl.shapes.add_picture("slides/c_daily.png", Inches(0.7), Inches(1.6), width=Inches(7.2))
tx(sl, ["• 태풍 등 이벤트일에 대기시간이 급등하고 며칠간 이어짐", "• 항구별 혼잡 시기를 비교해 지연 구간 파악 가능", "• 앱에서는 3일 이동평균 라인차트로 제공"], 8.2, 2.0, 4.8, 4.5, 18)

sl = slide("6. 결과 ③ 선종 × 항구 히트맵")
sl.shapes.add_picture("slides/c_heat.png", Inches(0.7), Inches(1.6), width=Inches(7.2))
tx(sl, ["• 유조선·벌크선이 컨테이너선·자동차운반선보다 대기가 길다", "• 같은 선종도 항구에 따라 2배 이상 차이", "• 앱 탭 3: 표 + 색상 그라데이션"], 8.2, 2.0, 4.8, 4.5, 18)

n = (df["wait_hours"] >= 24).sum()
sl = slide("7. 결과 ④ 장기 대기 선박 탐지")
tx(sl, [f"■ 기준 24h 이상 대기: {n}척 (전체의 {n/len(df)*100:.1f}%)",
        "■ 슬라이더로 기준(12~72h) 조절 → 표가 즉시 갱신",
        "■ 해당 선박 목록을 CSV로 다운로드 (대기 순 정렬)",
        "■ 활용: 항만 운영자의 혼잡 대응, 선사의 입항 일정·항구 선택 참고"], 0.8, 1.7, 11.8, 4.5, 24)

sl = slide("8. 진행 과정 (13~15주차)")
tx(sl, ["• 13주차: 주제 확정(1-20), 가상 데이터 생성, 대기시간 계산·항구별 집계, 기본 표/그래프",
        "• 14주차: 필터(항구·선종·기간), 기준시간 슬라이더, 탭 구성, CSV 업로드/다운로드",
        "• 15주차: 동작 검증(Streamlit AppTest 예외 0건), README·발표자료 정리, GitHub 업로드",
        "• Claude 활용: 데이터 생성 규칙 설계, 코드 초안 작성 → 직접 실행·결과 확인"], 0.8, 1.7, 11.8, 4.5, 22)

sl = slide("9. 한계 및 향후 개선")
tx(sl, ["• 가상 데이터라 실제 항만 통계와 수치가 다름 → 실제 PA-MIS/항만공사 공개 데이터 연동 시 검증 필요",
        "• 선석 수·접안 용량 등 원인 변수는 반영하지 않음 (결과 비교 위주)",
        "• 개선: 요일·시간대별 혼잡 분석, 대기시간 예측(단순 회귀), 지도 시각화"], 0.8, 1.7, 11.8, 4.5, 22)

sl = slide("10. 실행 방법 및 결론")
tx(sl, ["pip install -r requirements.txt", "streamlit run app.py", "",
        "■ 결론: 항구·선종별 대기시간 차이를 정량화하고, 장기 대기 선박을 즉시 찾는 대시보드를 완성",
        "■ 감사합니다."], 0.8, 1.7, 11.8, 4.5, 24)

prs.save("slides/15주차_발표자료_항구별선박대기시간대시보드.pptx")
print("saved")
