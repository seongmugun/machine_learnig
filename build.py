from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── 색상 팔레트 ──────────────────────────────────────────
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
BLACK      = RGBColor(0x1A, 0x1A, 0x2E)
ACCENT     = RGBColor(0x27, 0x6E, 0xF7)   # 파란 포인트
LIGHT_GRAY = RGBColor(0xF4, 0xF6, 0xF9)
MID_GRAY   = RGBColor(0x8A, 0x8A, 0x9A)
RED        = RGBColor(0xE7, 0x3C, 0x3C)
GREEN      = RGBColor(0x2E, 0xA0, 0x65)
CODE_BG    = RGBColor(0xF0, 0xF0, 0xF5)
CODE_FG    = RGBColor(0x1E, 0x40, 0x7C)

W = Inches(13.33)   # 와이드 슬라이드
H = Inches(7.5)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H
blank = prs.slide_layouts[6]   # 완전 빈 레이아웃


# ── 헬퍼 함수 ────────────────────────────────────────────
def add_rect(slide, x, y, w, h, fill=WHITE, alpha=None):
    shape = slide.shapes.add_shape(1, x, y, w, h)
    shape.line.fill.background()
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    return shape

def add_text(slide, text, x, y, w, h,
             size=18, bold=False, color=BLACK,
             align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.color.rgb = color
    return tb

def add_code(slide, code, x, y, w, h, size=11):
    bg = add_rect(slide, x, y, w, h, fill=CODE_BG)
    tb = slide.shapes.add_textbox(x + Inches(0.15), y + Inches(0.1),
                                   w - Inches(0.3), h - Inches(0.2))
    tf = tb.text_frame
    tf.word_wrap = False
    first = True
    for line in code.strip().split('\n'):
        if first:
            p = tf.paragraphs[0]; first = False
        else:
            p = tf.add_paragraph()
        run = p.add_run()
        run.text = line
        run.font.name  = 'Courier New'
        run.font.size  = Pt(size)
        run.font.color.rgb = CODE_FG
    return tb

def add_divider(slide, y, color=ACCENT):
    bar = add_rect(slide, Inches(0.5), y, Inches(12.33), Inches(0.04), fill=color)
    return bar

def title_bar(slide, title, subtitle=None):
    """상단 파란 타이틀 바"""
    add_rect(slide, 0, 0, W, Inches(1.2), fill=ACCENT)
    add_text(slide, title,
             Inches(0.5), Inches(0.15), Inches(10), Inches(0.75),
             size=28, bold=True, color=WHITE)
    if subtitle:
        add_text(slide, subtitle,
                 Inches(0.5), Inches(0.82), Inches(10), Inches(0.35),
                 size=14, color=RGBColor(0xCC, 0xDD, 0xFF))

def slide_number(slide, n, total):
    add_text(slide, f"{n} / {total}",
             Inches(12.3), Inches(7.15), Inches(0.8), Inches(0.3),
             size=10, color=MID_GRAY, align=PP_ALIGN.RIGHT)


TOTAL = 10

# ════════════════════════════════════════════════════════
# Slide 1 — 표지
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
add_rect(s, 0, 0, W, H, fill=ACCENT)
add_rect(s, Inches(0.6), Inches(2.1), Inches(12.13), Inches(3.5), fill=WHITE)

add_text(s, "시계열 데이터의 결측치 처리",
         Inches(0.9), Inches(2.35), Inches(11.5), Inches(1.0),
         size=36, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)

add_text(s, "일반 Imputation의 한계와 로봇 엔코더 Path Planning 사례",
         Inches(0.9), Inches(3.3), Inches(11.5), Inches(0.6),
         size=18, color=BLACK, align=PP_ALIGN.CENTER)

add_text(s, "기계학습 프로젝트 1  |  2025",
         Inches(0.9), Inches(4.7), Inches(11.5), Inches(0.4),
         size=13, color=MID_GRAY, align=PP_ALIGN.CENTER)

add_divider(s, Inches(4.55), color=LIGHT_GRAY)
slide_number(s, 1, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 2 — 핵심 주제
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
title_bar(s, "핵심 주제", "이 영상이 전달하려는 단 한 가지 메시지")

add_rect(s, Inches(0.5), Inches(1.5), Inches(12.33), Inches(2.0),
         fill=RGBColor(0xEA, 0xF1, 0xFF))
add_text(s,
         '"결측치 처리는 데이터의 물리적 의미를 이해하고 선택해야 한다"',
         Inches(0.8), Inches(1.65), Inches(11.8), Inches(1.5),
         size=22, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)

items = [
    ("수업에서 배운 방법",   "fillna / SimpleImputer / IterativeImputer",   ACCENT),
    ("전제 조건",            "행의 순서가 무의미한 정형 데이터 한정",         MID_GRAY),
    ("반례",                 "로봇 엔코더 — 시간 순서와 물리적 연속성이 핵심", RED),
    ("올바른 접근",          "Linear → Spline → Hermite → PCHIP → Kalman",  GREEN),
]
for i, (label, desc, col) in enumerate(items):
    y = Inches(3.7 + i * 0.7)
    add_rect(s, Inches(0.5), y, Inches(0.08), Inches(0.45), fill=col)
    add_text(s, label, Inches(0.7),  y, Inches(2.2), Inches(0.45),
             size=14, bold=True, color=col)
    add_text(s, desc,  Inches(2.95), y, Inches(9.9), Inches(0.45),
             size=14, color=BLACK)

slide_number(s, 2, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 3 — 수업에서 배운 결측치 처리
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
title_bar(s, "수업에서 배운 결측치 처리 방법", "pandas / sklearn 기반")

methods = [
    ("fillna(mean)",      "전체 열의 평균으로 단순 대체\n빠르고 직관적, 가장 많이 쓰임"),
    ("SimpleImputer",     "feature 단위 통계값(mean/median/most_frequent)\nsklearn 파이프라인과 통합 가능"),
    ("IterativeImputer",  "다른 feature들을 이용한 회귀 기반 대체\n상관관계가 높은 feature가 있을 때 정확"),
]
for i, (name, desc) in enumerate(methods):
    x = Inches(0.5 + i * 4.28)
    add_rect(s, x, Inches(1.4), Inches(3.9), Inches(3.8), fill=LIGHT_GRAY)
    add_rect(s, x, Inches(1.4), Inches(3.9), Inches(0.55), fill=ACCENT)
    add_text(s, name, x + Inches(0.15), Inches(1.45),
             Inches(3.6), Inches(0.5),
             size=16, bold=True, color=WHITE)
    add_text(s, desc, x + Inches(0.2), Inches(2.1),
             Inches(3.5), Inches(1.5),
             size=13, color=BLACK)

add_divider(s, Inches(5.4))
add_rect(s, Inches(0.5), Inches(5.55), Inches(12.33), Inches(1.6),
         fill=RGBColor(0xFF, 0xF3, 0xE0))
add_text(s, "⚠  공통 전제  —  행(row)의 순서가 결과에 영향을 주지 않는다",
         Inches(0.8), Inches(5.6), Inches(11.8), Inches(0.5),
         size=15, bold=True, color=RGBColor(0xB8, 0x5C, 0x00))
add_text(s,
         "키·몸무게·나이 테이블처럼, 행을 섞어도 imputation 결과가 동일한 데이터가 전제",
         Inches(0.8), Inches(6.1), Inches(11.8), Inches(0.8),
         size=13, color=BLACK)

slide_number(s, 3, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 4 — 로봇 엔코더란?
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
title_bar(s, "로봇 엔코더(Encoder)란?", "시계열 데이터의 대표 사례")

add_text(s, "엔코더: 로봇 관절의 각도·위치를 일정 시간 간격으로 기록하는 센서",
         Inches(0.5), Inches(1.35), Inches(12.0), Inches(0.5),
         size=15, color=BLACK)

add_code(s,
"""시간(ms)  | Joint1(°) | Joint2(°) | Joint3(°)   ← 3개 관절 동시 기록
----------|-----------|-----------|----------
t = 0     |   0.0     |   0.0     |   0.0
t = 10    |   5.2     |   3.1     |   1.0
t = 20    |   NaN     |   NaN     |   NaN       ← 패킷 손실 / 통신 지연
t = 30    |  15.8     |   9.4     |   3.1
t = 40    |  80.0     |  47.0     |  15.5
t = 50    | 100.0     |  59.2     |  19.8""",
         Inches(0.5), Inches(1.95), Inches(12.33), Inches(2.7), size=12)

nan_causes = ["패킷 손실 (네트워크 지연)", "센서 노이즈 초과", "전원 순간 차단"]
add_text(s, "NaN 발생 원인", Inches(0.5), Inches(4.85), Inches(3.0), Inches(0.4),
         size=14, bold=True, color=ACCENT)
for i, c in enumerate(nan_causes):
    add_rect(s, Inches(0.5 + i * 4.1), Inches(5.3), Inches(3.7), Inches(0.55),
             fill=LIGHT_GRAY)
    add_rect(s, Inches(0.5 + i * 4.1), Inches(5.3), Inches(0.07), Inches(0.55),
             fill=ACCENT)
    add_text(s, c, Inches(0.7 + i * 4.1), Inches(5.35), Inches(3.3), Inches(0.45),
             size=13, color=BLACK)

add_text(s, "Path Planning: 이 시계열 궤적을 따라 로봇이 정확히 이동해야 함 → NaN 처리가 안전과 직결",
         Inches(0.5), Inches(6.2), Inches(12.33), Inches(0.5),
         size=13, color=RED, bold=True)

slide_number(s, 4, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 5 — Mean Imputation 적용하면?
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
title_bar(s, "Mean Imputation 적용하면?", "치명적인 논리 함정")

add_code(s,
"""from sklearn.impute import SimpleImputer
imputer = SimpleImputer(strategy='mean')
joint_data = imputer.fit_transform(encoder_df)

# 전체 평균 계산:
# (0.0 + 5.2 + 15.8 + 80.0 + 100.0) / 5 = 40.2°
# → t=20ms 에 40.2° 삽입""",
         Inches(0.5), Inches(1.35), Inches(7.0), Inches(2.5), size=11)

add_text(s, "결과 궤적", Inches(7.7), Inches(1.35), Inches(5.0), Inches(0.4),
         size=14, bold=True, color=ACCENT)

traj = [("t=0ms",  "0.0°",  GREEN,  False),
        ("t=10ms", "5.2°",  GREEN,  False),
        ("t=20ms", "40.2°", RED,    True),
        ("t=30ms", "15.8°", RED,    True),
        ("t=40ms", "80.0°", GREEN,  False),
        ("t=50ms", "100.0°",GREEN,  False)]
for i, (t, val, col, err) in enumerate(traj):
    x = Inches(7.7 + (i % 3) * 1.85)
    y = Inches(1.85 + (i // 3) * 0.75)
    bg = RGBColor(0xFF, 0xEB, 0xEB) if err else LIGHT_GRAY
    add_rect(s, x, y, Inches(1.6), Inches(0.6), fill=bg)
    add_text(s, t,   x + Inches(0.08), y + Inches(0.02),
             Inches(1.4), Inches(0.28), size=10, color=MID_GRAY)
    add_text(s, val, x + Inches(0.08), y + Inches(0.28),
             Inches(1.4), Inches(0.28), size=14, bold=True, color=col)

add_divider(s, Inches(4.1))

problems = [
    ("Case 1\n변곡점 근처 결측",
     "5.2° → [40.2°] → 15.8°\n앞값보다 35° 급등 후 역행\n→ 물리적으로 불가능한 순간이동"),
    ("Case 2\n연속 결측 (다중 NaN)",
     "t=20,30,40 모두 NaN\n→ 세 구간 전부 40.2°로 동일\n→ 40.2°에서 정지 후 갑자기 점프"),
    ("Case 3\n다관절 동기화 파괴",
     "각 관절을 독립적으로 채움\n→ 개별 값은 그럴듯해 보여도\n→ 끝단(end-effector) 위치 완전히 틀어짐"),
]
for i, (title, body) in enumerate(problems):
    x = Inches(0.5 + i * 4.28)
    add_rect(s, x, Inches(4.25), Inches(3.9), Inches(0.55), fill=RED)
    add_text(s, title, x + Inches(0.15), Inches(4.28),
             Inches(3.6), Inches(0.5), size=13, bold=True, color=WHITE)
    add_text(s, body,  x + Inches(0.15), Inches(4.85),
             Inches(3.6), Inches(1.8), size=12, color=BLACK)

slide_number(s, 5, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 6 — Level 1 & 2
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
title_bar(s, "올바른 방법 — Level 1 & 2", "위치 정보 기반 보간")

for col_i, (level, name, col, code, pros, cons) in enumerate([
    ("Level 1", "Linear Interpolation",
     ACCENT,
     "df.interpolate(method='linear')\n# 앞뒤 두 점을 직선으로 연결\n# 등속(constant velocity) 가정",
     "단순·빠름 / 짧은 결측 구간에 실용적",
     "가속도 불연속 → 관절에 미세 충격 발생"),
    ("Level 2", "Cubic Spline",
     GREEN,
     "df.interpolate(method='cubic')\n# 주변 여러 점을 동시에 고려\n# 3차 곡선으로 부드럽게 연결",
     "속도 + 가속도 연속 → Path planning 기본 표준",
     "데이터 범위를 살짝 벗어나는 overshoot 가능"),
]):
    x = Inches(0.4 + col_i * 6.5)
    add_rect(s, x, Inches(1.35), Inches(6.1), Inches(0.5), fill=col)
    add_text(s, f"{level}  ·  {name}",
             x + Inches(0.15), Inches(1.38), Inches(5.8), Inches(0.45),
             size=15, bold=True, color=WHITE)
    add_code(s, code, x, Inches(1.9), Inches(6.1), Inches(1.6), size=11)
    add_text(s, "✔  " + pros, x + Inches(0.1), Inches(3.6),
             Inches(5.9), Inches(0.55), size=13, color=GREEN)
    add_text(s, "✘  " + cons, x + Inches(0.1), Inches(4.2),
             Inches(5.9), Inches(0.65), size=13, color=RED)

add_divider(s, Inches(5.05))
add_text(s,
         "차이 핵심:  Linear = 두 점 사이 직선 (가속도 꺾임)  |  Cubic Spline = 여러 점 고려한 곡선 (가속도 매끄러움)",
         Inches(0.5), Inches(5.15), Inches(12.33), Inches(0.5),
         size=13, color=MID_GRAY, align=PP_ALIGN.CENTER)

slide_number(s, 6, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 7 — Level 3 (Hermite)
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
title_bar(s, "올바른 방법 — Level 3", "Hermite Interpolation  ·  위치 + 속도 동시 활용")

add_text(s,
         "엔코더가 각도(위치)와 함께 각속도(ω)까지 기록할 때 사용 가능한 가장 정확한 보간",
         Inches(0.5), Inches(1.35), Inches(12.33), Inches(0.45),
         size=14, color=BLACK)

add_code(s,
"""from scipy.interpolate import CubicHermiteSpline

# 알고 있는 시점의 위치(pos)와 속도(vel)를 함께 입력
t_known   = [0,   10,   30,   40,   50  ]   # ms
pos_known = [0.0,  5.2, 15.8, 80.0, 100.0]  # 각도 (°)
vel_known = [0.3,  0.8,  2.1,  5.0,   4.2]  # 각속도 (°/ms)

spline = CubicHermiteSpline(t_known, pos_known, vel_known)
estimated = spline(20)   # t=20ms 추정값 → 물리적으로 타당한 값""",
         Inches(0.5), Inches(1.9), Inches(12.33), Inches(2.8), size=12)

add_text(s, "왜 더 정확한가?", Inches(0.5), Inches(4.9), Inches(4.0), Inches(0.45),
         size=15, bold=True, color=ACCENT)

points = [
    "위치뿐 아니라 '어떤 방향으로, 얼마나 빠르게 움직이고 있었는지'까지 반영",
    "단순 위치 기반 보간은 결측 직전·직후 속도를 무시 → Hermite는 이를 제약 조건으로 사용",
    "Path planning에서 속도 제어가 필요한 경우(충돌 회피, 부드러운 감속) 필수",
]
for i, pt in enumerate(points):
    add_rect(s, Inches(0.5), Inches(5.45 + i * 0.6), Inches(0.07), Inches(0.42),
             fill=ACCENT)
    add_text(s, pt, Inches(0.7), Inches(5.45 + i * 0.6),
             Inches(12.0), Inches(0.42), size=13, color=BLACK)

slide_number(s, 7, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 8 — Level 4 & 5
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
title_bar(s, "올바른 방법 — Level 4 & 5", "PCHIP  &  Kalman Filter")

for col_i, (level, name, col, code, desc) in enumerate([
    ("Level 4", "PCHIP",
     RGBColor(0x8B, 0x44, 0xD4),
     "df.interpolate(method='pchip')\n# Piecewise Cubic Hermite\n# Interpolating Polynomial",
     "관절이 한 방향으로만 움직이는 구간에서\nCubic Spline의 overshoot를 방지.\n\n"
     "추정값이 항상 앞뒤 값 사이에 존재\n→ 안전한 관절 가동 범위 보장"),
    ("Level 5", "Kalman Filter",
     RGBColor(0xD4, 0x6B, 0x08),
     "# 동역학 모델(예측) + 측정값(보정)\n# NaN = '측정값 없음'\n# → 모델 기반으로 상태 추정",
     "로봇 물리 모델로 다음 상태를 예측하고\n측정값이 있을 때만 보정.\n\n"
     "센서 노이즈까지 통계적으로 처리\n→ 산업용 로봇·드론·자율주행 표준"),
]):
    x = Inches(0.4 + col_i * 6.5)
    add_rect(s, x, Inches(1.35), Inches(6.1), Inches(0.5), fill=col)
    add_text(s, f"{level}  ·  {name}",
             x + Inches(0.15), Inches(1.38), Inches(5.8), Inches(0.45),
             size=15, bold=True, color=WHITE)
    add_code(s, code, x, Inches(1.9), Inches(6.1), Inches(1.55), size=12)
    add_text(s, desc, x + Inches(0.15), Inches(3.55),
             Inches(5.8), Inches(2.5), size=13, color=BLACK)

slide_number(s, 8, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 9 — 비교 요약표
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
title_bar(s, "방법 비교 요약", "어떤 상황에서 무엇을 선택해야 하는가")

headers = ["방법", "사용 정보", "속도 연속", "가속도 연속", "적용 수준"]
col_w   = [Inches(2.8), Inches(2.8), Inches(1.5), Inches(1.8), Inches(3.8)]
rows = [
    ["Mean Imputation",    "전체 평균",           "✘", "✘", "시계열 사용 금지"],
    ["Linear",            "앞뒤 위치 2점",        "✔", "✘", "단순 / 느린 동작"],
    ["Cubic Spline",      "주변 위치 다수",        "✔", "✔", "Path planning 기본"],
    ["Hermite",           "위치 + 속도",          "✔", "✔", "속도 데이터 있을 때"],
    ["PCHIP",             "위치 + 단조성",        "✔", "✔", "관절 범위 제한 있을 때"],
    ["Kalman Filter",     "동역학 모델",          "✔", "✔", "산업용 표준"],
]
row_colors = [
    RGBColor(0xFF, 0xE8, 0xE8),
    LIGHT_GRAY, LIGHT_GRAY,
    RGBColor(0xE8, 0xF4, 0xEB),
    RGBColor(0xE8, 0xF4, 0xEB),
    RGBColor(0xE8, 0xF4, 0xEB),
]

# 헤더
x_offset = Inches(0.35)
y_header = Inches(1.35)
cx = x_offset
for j, (h, cw) in enumerate(zip(headers, col_w)):
    add_rect(s, cx, y_header, cw - Inches(0.05), Inches(0.5), fill=ACCENT)
    add_text(s, h, cx + Inches(0.1), y_header,
             cw - Inches(0.15), Inches(0.5),
             size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    cx += cw

# 데이터 행
for i, (row, bg) in enumerate(zip(rows, row_colors)):
    y = Inches(1.9 + i * 0.72)
    cx = x_offset
    for j, (cell, cw) in enumerate(zip(row, col_w)):
        add_rect(s, cx, y, cw - Inches(0.05), Inches(0.65), fill=bg)
        color = BLACK
        if cell == "✘": color = RED
        elif cell == "✔": color = GREEN
        elif i == 0 and j == 4: color = RED
        bold = (j == 0)
        add_text(s, cell, cx + Inches(0.1), y,
                 cw - Inches(0.15), Inches(0.65),
                 size=12, bold=bold, color=color,
                 align=PP_ALIGN.CENTER if j >= 2 else PP_ALIGN.LEFT)
        cx += cw

slide_number(s, 9, TOTAL)


# ════════════════════════════════════════════════════════
# Slide 10 — 핵심 메시지
# ════════════════════════════════════════════════════════
s = prs.slides.add_slide(blank)
add_rect(s, 0, 0, W, H, fill=RGBColor(0xF7, 0xF9, 0xFF))
title_bar(s, "핵심 메시지", "결측치 처리 방법을 고르기 전에")

questions = [
    ("Q1", "이 데이터는 순서(시간)를 가지는가?",
     "Yes → 행 독립 imputation 즉시 배제"),
    ("Q2", "물리적 연속성(속도·가속도)이 요구되는가?",
     "Yes → Linear 이상의 방법 필요"),
    ("Q3", "속도·가속도 정보를 함께 사용할 수 있는가?",
     "Yes → Hermite / Kalman 고려"),
]
for i, (q, title, sub) in enumerate(questions):
    x = Inches(0.5 + i * 4.28)
    add_rect(s, x, Inches(1.55), Inches(3.9), Inches(2.5),
             fill=RGBColor(0xEA, 0xF1, 0xFF))
    add_rect(s, x, Inches(1.55), Inches(0.6), Inches(2.5), fill=ACCENT)
    add_text(s, q, x + Inches(0.1), Inches(1.6),
             Inches(0.5), Inches(0.45), size=18, bold=True, color=WHITE)
    add_text(s, title, x + Inches(0.1), Inches(2.1),
             Inches(3.7), Inches(1.0), size=13, bold=True, color=BLACK)
    add_text(s, sub,   x + Inches(0.1), Inches(3.0),
             Inches(3.7), Inches(0.8), size=12, color=MID_GRAY)

add_divider(s, Inches(4.35))
add_rect(s, Inches(0.5), Inches(4.5), Inches(12.33), Inches(2.0),
         fill=ACCENT)
add_text(s,
         '"같은 NaN이라도, 데이터의 성질이 다르면 답이 완전히 달라진다."',
         Inches(0.8), Inches(4.65), Inches(11.8), Inches(0.8),
         size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s,
         "데이터를 먼저 이해하고, 그에 맞는 방법을 선택하는 것이 기계학습의 출발점",
         Inches(0.8), Inches(5.45), Inches(11.8), Inches(0.6),
         size=14, color=RGBColor(0xCC, 0xDD, 0xFF), align=PP_ALIGN.CENTER)

slide_number(s, 10, TOTAL)


# ── 저장 ─────────────────────────────────────────────────
import os
os.makedirs(r"C:\Users\Mars\Desktop\기계학습", exist_ok=True)
out = r"C:\Users\Mars\Desktop\기계학습\시계열_결측치처리_발표.pptx"
prs.save(out)
print(f"저장 완료: {out}")
