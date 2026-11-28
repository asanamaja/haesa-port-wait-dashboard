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
col(sl, 0.55, 3.7, "문제", "항구가 붐비면 배는 부두(선석)에 들어가기 전까지 바깥 바다(묘박지)에서 한참 기다려야 합니다. 그만큼 운항이 늦어지고 비용도 늘지만, 항구끼리 비교해 보기는 쉽지 않습니다.")
col(sl, 4.8, 3.7, "해결", "항구·선종·기간별로 대기시간을 비교하고, 오래 기다린 배를 바로 찾아볼 수 있는 대시보드를 Streamlit과 pandas로 만들었습니다.")
col(sl, 9.05, 3.7, "의미", "대기시간을 숫자와 그래프로 보면 어느 항구가 막히는지 알 수 있고, 선사가 입항 일정이나 항구를 고를 때 참고할 수 있습니다.")

# 3 프로젝트 목표
sl = base("소개", "프로젝트 목표", right_panel=True)
tx(sl, "핵심 목표", 0.55, 2.2, 5.5, 0.5, 18, TAN)
tx(sl, "가상 입항 데이터로 항구별 대기시간을 계산해 비교하고, 한 화면에서 볼 수 있는 대시보드를 만드는 것이 목표입니다.", 0.55, 2.75, 5.4, 1.4, 15)
tx(sl, "세부 목표", 0.55, 4.2, 5.5, 0.5, 18, TAN)
tx(sl, ["대기시간 = 부두 접안 시각 − 바깥 바다 도착 시각", "항구·선종·기간 필터와 기준시간 슬라이더 넣기",
        "외부 API나 내려받은 데이터 없이 가상 데이터만 쓰기"], 0.55, 4.75, 5.4, 2, 14, bullet=True, sp=3)
sl.shapes.add_picture("slides/c_port.png", Inches(7.1), Inches(1.8), width=Inches(6.0))

# 4 발견한 것
sl = base("분석 결과 요약", "발견한 것")
rect(sl, 0, 2.2, 13.333, 5.3, WHITE)
items = [(f"{top} {top_h}h", f"평균 대기가 가장 긴 항구입니다. 가장 짧은 {low}({low_h}h)보다 약 {top_h / low_h:.1f}배 깁니다"),
         (f"{long_t} > {short_t}", f"선종별 평균 대기는 {long_t} {tw.max():.1f}h, {short_t} {tw.min():.1f}h입니다"),
         (f"{n24}척 ({n24 / N * 100:.1f}%)", "24시간 넘게 기다린 장기 대기 선박입니다 (기준은 슬라이더로 바꿀 수 있어요)")]
for k, (h, b) in enumerate(items):
    x = 0.55 + k * 4.25
    tx(sl, str(k + 1), x, 2.35, 3.8, 0.6, 28, TAN, align=PP_ALIGN.CENTER)
    tx(sl, h, x, 3.0, 3.8, 0.6, 20, INK, True, align=PP_ALIGN.CENTER)
    tx(sl, b, x, 3.7, 3.8, 1.5, 14, INK, align=PP_ALIGN.CENTER)
tx(sl, "정리하면", 0, 5.5, 13.333, 0.5, 16, TAN, italic=True, align=PP_ALIGN.CENTER)
tx(sl, f"입항이 가장 많은 곳은 부산항({busan_n}건)인데, 가장 오래 기다리는 곳은 {top}입니다. 배가 많다고 대기가 긴 건 아닙니다.",
   0, 6.05, 13.333, 0.5, 14, INK, italic=True, align=PP_ALIGN.CENTER)

# 5 활용 대상
sl = base("활용 대상", "누구를 위한 대시보드인가")
col(sl, 0.55, 5.6, "주요 사용자", "항만 운영 담당자, 선사 운항 담당자, 그리고 항만 혼잡을 분석해 보려는 학생·연구자입니다.", hs=20, bs=16)
col(sl, 6.9, 5.8, "겪는 어려움", ["항구별 대기 현황을 한눈에 비교하기 어렵다", "오래 기다린 배를 일일이 찾아야 한다",
                                  "선종이나 시기에 따른 차이가 표만 봐서는 잘 안 보인다"], hs=20, bs=16, bullet=True)

# 6 개발 단계 (쉐브론)
sl = base("개발 과정", "13~15주차 진행")
heads = ["주제 선정", "데이터·분석", "화면 구현", "최종 정리"]
for k, h in enumerate(heads):
    rect(sl, k * 3.4, 2.5, 3.9 if k < 3 else 3.4, 1.0, CHEV[k], MSO_SHAPE.CHEVRON if k else MSO_SHAPE.PENTAGON)
    tx(sl, h, 0.9 + k * 3.4, 2.78, 2.6, 0.5, 15, WHITE if k < 2 else INK)
bodies = [["주제 1-20(해양) 선택", "필요한 데이터 항목과 대기시간 정의"], ["5개 항구 × 90일 가상 데이터 생성", "항구·선종별 평균, P90 계산"],
          ["사이드바 필터, KPI 4개", "탭 4개와 기준시간 슬라이더"], ["앱 실행 테스트 (오류 없음)", "README, 발표자료, GitHub 업로드"]]
for k, b in enumerate(bodies):
    tx(sl, b, 0.55 + k * 3.2, 4.2, 3.0, 2.2, 13, bullet=True)

# 7 방법론 (타임라인)
sl = base("개발 과정", "방법론")
rect(sl, 0.55, 4.2, 12.0, 0.04, TAN)
rect(sl, 12.5, 4.1, 0.25, 0.24, TAN, MSO_SHAPE.ISOSCELES_TRIANGLE).rotation = 90
steps = [("데이터 생성", "Claude와 규칙 설계|항구·선종·요일·태풍 반영", True), ("대기시간 계산", "접안 시각 − 도착 시각|시간 단위로 변환", False),
         ("집계", "pandas groupby, pivot|평균·중앙값·P90", True), ("시각화", "Streamlit 차트와 표|필터·슬라이더와 연결", False),
         ("검증·배포", "AppTest로 실행 확인|GitHub 업로드", True)]
for k, (h, b, up) in enumerate(steps):
    x = 0.55 + k * 2.45
    rect(sl, x, 3.0 if up else 4.2, 0.02, 1.2, TAN)
    y = 2.0 if up else 4.6
    tx(sl, h, x + 0.1, y, 2.3, 0.4, 15, TAN, bold=(k == 4))
    tx(sl, b.split("|"), x + 0.1, y + 0.45, 2.3, 1.2, 12, INK, sp=1)

# 8 솔루션 개요
sl = base("결과물", "솔루션 개요")
col(sl, 0.55, 3.7, "만든 것", "5개 항구의 입항 데이터로 대기시간을 보여 주는 Streamlit 웹 대시보드입니다.")
col(sl, 4.8, 3.7, "기능", ["항구·선종·기간 필터", "평균·P90 대기 KPI", "일별 추이, 선종×항구 표", "장기 대기 선박 목록"], bs=14, bullet=True)
col(sl, 9.05, 3.7, "특징", ["CSV 파일 직접 업로드", "장기 대기 목록 CSV 저장", "가상 데이터라 API가 필요 없음"], bs=14, bullet=True)

# 9 주요 기능
sl = base("주요 기능", "주요 기능", right_panel=True)
tx(sl, "화면은 왼쪽 필터, 위쪽 KPI 4개, 아래쪽 탭 4개로 나뉩니다. 항구별 비교 탭에서는 평균 대기 막대그래프와 요약표(건수·평균·중앙값·P90·최대)를 볼 수 있습니다. 일별 추이 탭은 3일 이동평균 선그래프입니다. 장기 대기 탭은 슬라이더로 정한 기준(12~72시간)을 넘긴 배를 대기시간 순으로 보여 주고, CSV로 저장할 수 있습니다.",
   0.55, 2.6, 5.7, 4, 15)
sl.shapes.add_picture("slides/c_daily.png", Inches(7.1), Inches(1.8), width=Inches(6.0))

# 실행 화면 (실제 앱 스크린샷)
sl = base("실행 화면", "실제 실행 화면")
pic = sl.shapes.add_picture("slides/app_screenshot.png", Inches(0.55), Inches(1.9), width=Inches(8.4))
pic.line.color.rgb = CHEV[2]
pic.line.width = Pt(1)
tx(sl, ["내 컴퓨터(localhost)에서 Streamlit으로 직접 실행한 화면입니다.",
        "왼쪽 필터를 바꾸면 KPI와 표가 바로 바뀝니다.",
        "이 화면은 장기 대기 기준을 18시간으로 맞춘 상태라, 18시간 넘게 기다린 배가 560척으로 나옵니다."],
   9.35, 2.3, 3.5, 4, 14, bullet=True, sp=12)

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
col(sl, 0.55, 5.6, "현실처럼 보이는 가상 데이터", "난수만 쓰면 항구마다 차이가 나지 않았습니다. 그래서 항구별 혼잡도, 선종별 차이, 주말 효과, 태풍 같은 이벤트를 넣고 대기시간은 로그정규분포(최대 120h)로 만들었습니다.", y=3.2)
tx(sl, "어려움 2", 6.9, 2.0, 5.5, 0.5, 24)
col(sl, 6.9, 5.6, "평균만 보면 놓치는 것", "평균만 보니 오래 기다린 일부 배가 묻혔습니다. 중앙값, P90, 기준시간 슬라이더를 더해 분포도 같이 보게 했습니다.", y=3.2)

# 12 배운 점
sl = base("돌아보기", "배운 점")
tx(sl, "배운 점", 0.55, 0.95, 3.4, 1, 32, INK)
col(sl, 4.0, 4.2, "pandas 집계", "groupby, pivot_table, quantile로 지표를 만들면서 데이터를 다루는 흐름을 익혔습니다.", y=2.0, hs=16, bs=14)
col(sl, 8.5, 4.2, "Streamlit 화면 만들기", "필터, 계산, 그래프가 바로 이어지는 대시보드를 만드는 방법을 알게 됐습니다.", y=2.0, hs=16, bs=14)
col(sl, 4.0, 4.2, "확인하는 습관", "앱을 실제로 실행해 오류가 없는지 보고, 슬라이드 숫자도 데이터와 맞춰 봤습니다.", y=4.2, hs=16, bs=14)
col(sl, 8.5, 4.2, "아쉬운 점", "실제 항만 데이터 연동, 선석 수 반영, 대기시간 예측은 다음에 해 보고 싶습니다.", y=4.2, hs=16, bs=14)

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
