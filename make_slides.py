"""15주차 발표자료(pptx) 생성 - Canva 'Final Project Presentation' 템플릿 스타일(13장)
실행: python make_slides.py
"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.dml.color import RGBColor as RGB
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

import analysis

BG, INK, TAN, MUTE = RGB(0xFA, 0xF6, 0xEF), RGB(0x2E, 0x1A, 0x0F), RGB(0x8F, 0x7A, 0x55), RGB(0x55, 0x45, 0x38)
WHITE, PANEL = RGB(255, 255, 255), RGB(0xEF, 0xE8, 0xDA)
CHEV = [RGB(0x8F, 0x7A, 0x55), RGB(0xA8, 0x97, 0x7A), RGB(0xBB, 0xAD, 0x95), RGB(0xD1, 0xC9, 0xB8)]
FONT = "Malgun Gothic"
plt.rcParams.update({"font.family": FONT, "axes.unicode_minus": False, "text.color": "#2E1A0F",
                     "axes.labelcolor": "#2E1A0F", "xtick.color": "#2E1A0F", "ytick.color": "#2E1A0F"})
HEX = "#8F7A55"

df = analysis.load("data/vessel_calls.csv")
s = analysis.port_summary(df)
N = len(df)
top, low = s.index[0], s.index[-1]
busan_n = int(s.loc["부산항", "입항 건수"])
n24 = int((df["wait_hours"] >= 24).sum())
tw = df.groupby("vessel_type")["wait_hours"].mean()
long_t, short_t = tw.idxmax(), tw.idxmin()
top_h, low_h = s["평균 대기(h)"].iloc[0], s["평균 대기(h)"].iloc[-1]


def fig_style(ax, fig):
    fig.patch.set_facecolor("#FAF6EF")
    ax.set_facecolor("#FAF6EF")
    ax.spines[["top", "right"]].set_visible(False)


# ---- 차트 (템플릿 색상) ----
fig, ax = plt.subplots(figsize=(6, 4)); fig_style(ax, fig)
ax.barh(s.index[::-1], s["평균 대기(h)"][::-1], color=HEX)
for i, v in enumerate(s["평균 대기(h)"][::-1]):
    ax.text(v + 0.2, i, f"{v}h", va="center")
ax.set_xlabel("평균 대기시간 (h)"); fig.tight_layout(); fig.savefig("slides/c_port.png", dpi=170); plt.close()

fig, ax = plt.subplots(figsize=(6, 4)); fig_style(ax, fig)
d = analysis.daily_wait(df).rolling(7, min_periods=1).mean()
for p, c in zip(d.columns, ["#2E1A0F", "#8F7A55", "#B5651D", "#A8977A", "#6B8E7F"]):
    ax.plot(d.index, d[p], label=p, lw=1.8, color=c)
ax.set_ylabel("대기시간 7일 이동평균 (h)"); ax.legend(fontsize=8, ncol=2, frameon=False)
fig.autofmt_xdate(); fig.tight_layout(); fig.savefig("slides/c_daily.png", dpi=170); plt.close()

fig, ax = plt.subplots(figsize=(6, 4)); fig_style(ax, fig)
t = analysis.type_wait(df)
ax.imshow(t.values, cmap="YlOrBr", vmin=0)
ax.set_xticks(range(len(t.columns)), t.columns, fontsize=8); ax.set_yticks(range(len(t.index)), t.index)
for i in range(t.shape[0]):
    for j in range(t.shape[1]):
        ax.text(j, i, t.values[i, j], ha="center", va="center", fontsize=9)
ax.spines[:].set_visible(False); fig.tight_layout(); fig.savefig("slides/c_heat.png", dpi=170); plt.close()

# ---- pptx 헬퍼 ----
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
page = [0]


def tx(sl, text, x, y, w, h, size=16, color=INK, bold=False, italic=False, align=None, bullet=False, sp=6):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    for i, line in enumerate(text if isinstance(text, list) else [text]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = ("• " + line) if bullet else line
        f = p.font; f.size, f.bold, f.italic, f.name = Pt(size), bold, italic, FONT
        f.color.rgb = color; p.space_after = Pt(sp)
        if align:
            p.alignment = align
    return tb


def rect(sl, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
    r = sl.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    r.fill.solid(); r.fill.fore_color.rgb = color; r.line.fill.background()
    return r


def base(section, title, right_panel=False):
    page[0] += 1
    sl = prs.slides.add_slide(BLANK)
    sl.background.fill.solid(); sl.background.fill.fore_color.rgb = BG
    if right_panel:
        rect(sl, 6.9, 0, 6.433, 7.5, PANEL)
    tx(sl, section, 0.55, 0.45, 6, 0.4, 11, TAN, True)
    if not right_panel:
        tx(sl, "1반 · 최재윤", 9.8, 0.45, 3, 0.4, 11, TAN, True, align=PP_ALIGN.RIGHT)
        tx(sl, str(page[0]), 12.4, 6.9, 0.5, 0.4, 10, MUTE, align=PP_ALIGN.RIGHT)
    if title:
        tx(sl, title, 0.55, 0.95, 8, 1, 32, INK)
    return sl


def col(sl, x, w, head, body, y=2.3, hs=18, bs=15, bullet=False):
    tx(sl, head, x, y, w, 0.5, hs, TAN)
    tx(sl, body, x, y + 0.6, w, 3, bs, INK, bullet=bullet)


# 1 표지
sl = base("해사소프트웨어 · MINI PROJECT", None)
tx(sl, ["항구별 선박", "대기시간 대시보드"], 0.55, 2.0, 9, 3, 56, INK, sp=0)
tx(sl, "15주차 발표", 8.2, 5.3, 4.6, 0.5, 14, TAN, True, align=PP_ALIGN.RIGHT)
tx(sl, ["1반", "20230580 최재윤", "주제 1-20 · Streamlit + pandas"], 8.2, 5.75, 4.6, 1.2, 12, INK,
   align=PP_ALIGN.RIGHT, sp=2)

# 2 프로젝트 개요
sl = base("소개", "프로젝트 개요")
col(sl, 0.55, 3.7, "문제", "항구가 혼잡하면 선박은 선석을 배정받기 전까지 묘박지에서 오래 기다립니다. 운항 지연과 비용 증가로 이어지지만 항구별 비교는 한눈에 보기 어렵습니다.")
col(sl, 4.8, 3.7, "해결", "항구·선종·기간별 대기시간을 비교하고 장기 대기 선박을 바로 찾을 수 있는 Streamlit + pandas 대시보드를 만들었습니다.")
col(sl, 9.05, 3.7, "의미", "대기시간을 숫자와 그래프로 보여 주어 항만 혼잡 파악과 선사의 입항 일정·항구 선택 판단에 참고할 수 있습니다.")

# 3 프로젝트 목표
sl = base("소개", "프로젝트 목표", right_panel=True)
tx(sl, "핵심 목표", 0.55, 2.2, 5.5, 0.5, 18, TAN)
tx(sl, "가상 입항 데이터로 항구별 선박 대기시간을 계산·비교하고, 한 화면에서 확인할 수 있는 대시보드를 완성한다.", 0.55, 2.75, 5.4, 1.4, 15)
tx(sl, "세부 목표", 0.55, 4.2, 5.5, 0.5, 18, TAN)
tx(sl, ["대기시간 = 선석 접안시각 − 묘박지 도착시각으로 계산", "항구·선종·기간 필터와 기준시간 슬라이더 제공",
        "외부 API·다운로드 없이 가상 데이터만 사용"], 0.55, 4.75, 5.4, 2, 14, bullet=True, sp=3)
sl.shapes.add_picture("slides/c_port.png", Inches(7.1), Inches(1.8), width=Inches(6.0))

# 4 발견한 것
sl = base("분석 결과 요약", "발견한 것")
rect(sl, 0, 2.2, 13.333, 5.3, WHITE)
items = [(f"{top} {top_h}h", f"평균 대기가 가장 긴 항구. 가장 짧은 {low}({low_h}h)의 약 {top_h / low_h:.1f}배"),
         (f"{long_t} > {short_t}", f"선종별 평균 대기: {long_t} {tw.max():.1f}h, {short_t} {tw.min():.1f}h"),
         (f"{n24}척 ({n24 / N * 100:.1f}%)", "24시간 이상 대기한 장기 대기 선박 (기준은 슬라이더로 조절)")]
for k, (h, b) in enumerate(items):
    x = 0.55 + k * 4.25
    tx(sl, str(k + 1), x, 2.35, 3.8, 0.6, 28, TAN, align=PP_ALIGN.CENTER)
    tx(sl, h, x, 3.0, 3.8, 0.6, 20, INK, True, align=PP_ALIGN.CENTER)
    tx(sl, b, x, 3.7, 3.8, 1.5, 14, INK, align=PP_ALIGN.CENTER)
tx(sl, "핵심 인사이트", 0, 5.5, 13.333, 0.5, 16, TAN, italic=True, align=PP_ALIGN.CENTER)
tx(sl, f"입항 건수가 가장 많은 부산항({busan_n}건)이 아니라 {top}의 대기가 가장 길다 - 건수와 대기시간은 다르다",
   0, 6.05, 13.333, 0.5, 14, INK, italic=True, align=PP_ALIGN.CENTER)

# 5 활용 대상
sl = base("활용 대상", "누구를 위한 대시보드인가")
col(sl, 0.55, 5.6, "주요 사용자", "항만 운영 담당자와 선사 운항 담당자, 그리고 항만 혼잡을 분석하려는 학생·연구자.", hs=20, bs=16)
col(sl, 6.9, 5.8, "겪는 어려움", ["항구별 대기 현황을 한눈에 비교하기 어렵다", "어느 선박이 유독 오래 기다렸는지 찾기 번거롭다",
                                  "선종·시기에 따른 차이를 표로만 보면 놓치기 쉽다"], hs=20, bs=16, bullet=True)

# 6 개발 단계 (쉐브론)
sl = base("개발 과정", "13~15주차 진행")
heads = ["주제 선정", "데이터·분석", "화면 구현", "최종 정리"]
for k, h in enumerate(heads):
    rect(sl, k * 3.4, 2.5, 3.9 if k < 3 else 3.4, 1.0, CHEV[k], MSO_SHAPE.CHEVRON if k else MSO_SHAPE.PENTAGON)
    tx(sl, h, 0.9 + k * 3.4, 2.78, 2.6, 0.5, 15, WHITE if k < 2 else INK)
bodies = [["주제 1-20(해양, S) 선정", "필요한 컬럼과 대기시간 정의 설계"], ["5개 항구 × 90일 가상 데이터 생성", "항구·선종별 평균/P90 집계 함수"],
          ["사이드바 필터와 KPI 4개", "탭 4개, 기준시간 슬라이더"], ["Streamlit 테스트로 오류 0건 확인", "README·발표자료·GitHub 업로드"]]
for k, b in enumerate(bodies):
    tx(sl, b, 0.55 + k * 3.2, 4.2, 3.0, 2.2, 13, bullet=True)

# 7 방법론 (타임라인)
sl = base("개발 과정", "방법론")
rect(sl, 0.55, 4.2, 12.0, 0.04, TAN)
rect(sl, 12.5, 4.1, 0.25, 0.24, TAN, MSO_SHAPE.ISOSCELES_TRIANGLE).rotation = 90
steps = [("데이터 생성", "Claude로 생성 규칙 설계|항구·선종·요일·이벤트 반영", True), ("대기시간 계산", "접안시각 − 도착시각|시간(h) 단위로 변환", False),
         ("집계", "pandas groupby / pivot|평균·중앙값·P90", True), ("시각화", "Streamlit 차트·표|필터와 슬라이더 연동", False),
         ("검증·배포", "AppTest 실행|GitHub 업로드", True)]
for k, (h, b, up) in enumerate(steps):
    x = 0.55 + k * 2.45
    rect(sl, x, 3.0 if up else 4.2, 0.02, 1.2, TAN)
    y = 2.0 if up else 4.6
    tx(sl, h, x + 0.1, y, 2.3, 0.4, 15, TAN, bold=(k == 4))
    tx(sl, b.split("|"), x + 0.1, y + 0.45, 2.3, 1.2, 12, INK, sp=1)

# 8 솔루션 개요
sl = base("결과물", "솔루션 개요")
col(sl, 0.55, 3.7, "만든 것", "5개 항구의 선박 입항 데이터를 분석해 대기시간을 보여 주는 Streamlit 웹 대시보드입니다.")
col(sl, 4.8, 3.7, "기능", ["항구·선종·기간 필터", "평균·P90 대기 KPI", "일별 추이와 선종×항구 표", "장기 대기 선박 목록"], bs=14, bullet=True)
col(sl, 9.05, 3.7, "특징", ["CSV 직접 업로드 지원", "장기 대기 목록 CSV 다운로드", "가상 데이터라 별도 API 불필요"], bs=14, bullet=True)

# 9 주요 기능
sl = base("주요 기능", "주요 기능", right_panel=True)
tx(sl, "화면은 사이드바 필터, 상단 KPI 4개, 하단 탭 4개로 구성했습니다. 항구별 비교 탭은 평균 대기 막대그래프와 요약표(건수·평균·중앙값·P90·최대)를, 일별 추이 탭은 3일 이동평균 라인차트를 보여 줍니다. 장기 대기 탭은 슬라이더 기준(12~72h)을 넘긴 선박을 대기 순으로 정렬하고 CSV로 내려받을 수 있습니다.",
   0.55, 2.6, 5.7, 4, 15)
sl.shapes.add_picture("slides/c_daily.png", Inches(7.1), Inches(1.8), width=Inches(6.0))

# 10 결과 화면
sl = base("결과 화면", "분석 결과")
for k, (p, c) in enumerate([("slides/c_port.png", "항구별 평균 대기시간"), ("slides/c_daily.png", "일별 추이 (7일 이동평균)"),
                            ("slides/c_heat.png", "선종 × 항구 평균 대기 (h)")]):
    x = 0.55 + k * 4.2
    sl.shapes.add_picture(p, Inches(x), Inches(2.3), width=Inches(3.95))
    tx(sl, c, x, 5.2, 3.95, 0.5, 13, INK)

# 11 어려웠던 점
sl = base("어려웠던 점", None)
tx(sl, "어려움 1", 0.55, 2.0, 5.5, 0.5, 24)
col(sl, 0.55, 5.6, "현실감 있는 가상 데이터", "단순 난수로는 항구 간 차이가 드러나지 않아, 항구별 혼잡도·선종 배수·주말 효과·태풍 이벤트를 넣고 대기시간은 로그정규 분포(상한 120h)로 생성했습니다.", y=3.2)
tx(sl, "어려움 2", 6.9, 2.0, 5.5, 0.5, 24)
col(sl, 6.9, 5.6, "기준에 따라 달라지는 해석", "평균만 보면 일부 장기 대기가 가려졌습니다. 중앙값·P90과 기준시간 슬라이더를 추가해 분포를 함께 볼 수 있게 했습니다.", y=3.2)

# 12 배운 점
sl = base("돌아보기", "배운 점")
tx(sl, "배운 점", 0.55, 0.95, 3.4, 1, 32, INK)
col(sl, 4.0, 4.2, "pandas 집계", "groupby·pivot_table·quantile로 지표를 만들며 데이터 가공 흐름을 익혔습니다.", y=2.0, hs=16, bs=14)
col(sl, 8.5, 4.2, "Streamlit 화면 구성", "필터 → 계산 → 시각화가 바로 이어지는 구조의 대시보드 제작 방법을 배웠습니다.", y=2.0, hs=16, bs=14)
col(sl, 4.0, 4.2, "검증 습관", "AppTest로 앱을 실행해 예외가 없는지 확인하고 수치를 슬라이드와 맞춰 보았습니다.", y=4.2, hs=16, bs=14)
col(sl, 8.5, 4.2, "한계와 개선", "실제 항만 데이터 연동, 선석 용량 반영, 대기시간 예측은 후속 과제로 남깁니다.", y=4.2, hs=16, bs=14)

# 13 마무리
page[0] += 1
sl = prs.slides.add_slide(BLANK)
sl.background.fill.solid(); sl.background.fill.fore_color.rgb = BG
tx(sl, "해사소프트웨어 · MINI PROJECT", 0.55, 0.45, 6, 0.4, 11, TAN, True)
tx(sl, "감사합니다", 0.55, 2.6, 9, 1.5, 56, INK)
tx(sl, "github.com/asanamaja/haesa-port-wait-dashboard", 0.55, 4.2, 9, 0.5, 14, TAN)
tx(sl, ["1반", "20230580 최재윤"], 8.2, 5.9, 4.6, 1, 12, INK, align=PP_ALIGN.RIGHT, sp=2)

prs.save("slides/15주차_발표자료_항구별선박대기시간대시보드.pptx")
print("saved", len(prs.slides._sldIdLst), "slides")
