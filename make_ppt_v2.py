from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)

# ── 팔레트 ──────────────────────────────────────
MINT    = RGBColor(0xC0, 0xE1, 0xD2)   # #C0E1D2 민트 그린 (강조/버튼)
SAGE    = RGBColor(0xE5, 0xEE, 0xE4)   # #E5EEE4 연한 세이지 (배경2)
CREAM   = RGBColor(0xF6, 0xF4, 0xE8)   # #F6F4E8 크림 베이지 (메인 배경)
ROSE    = RGBColor(0xDC, 0x9B, 0x9B)   # #DC9B9B 더스티 로즈 (포인트)
DARK    = RGBColor(0x3D, 0x4A, 0x44)   # 어두운 그린 (텍스트)
DGRAY   = RGBColor(0x6B, 0x7B, 0x74)   # 중간 회색 (서브텍스트)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
CODE_BG = RGBColor(0xE8, 0xF4, 0xEF)   # 코드 배경 (민트 연하게)
CODE_TXT= RGBColor(0x2A, 0x5C, 0x45)   # 코드 텍스트 (짙은 민트)

def set_bg(slide, color=CREAM):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_textbox(slide, text, left, top, width, height,
                font_size=24, bold=False, color=DARK,
                align=PP_ALIGN.LEFT, font_name="Malgun Gothic", italic=False):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox

def add_rect(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(
        1, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_code_box(slide, code, left, top, width, height):
    add_rect(slide, left, top, width, height, CODE_BG)
    # 왼쪽 액센트 바
    add_rect(slide, left, top, 0.06, height, MINT)
    txBox = slide.shapes.add_textbox(
        Inches(left+0.18), Inches(top+0.15), Inches(width-0.3), Inches(height-0.3)
    )
    tf = txBox.text_frame
    tf.word_wrap = False
    lines = code.strip().split('\n')
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = p.add_run()
        run.text = line
        run.font.size = Pt(15)
        run.font.name = "Courier New"
        run.font.color.rgb = CODE_TXT

def add_tag(slide, text, left, top, bg=MINT, fg=DARK):
    """작은 태그/뱃지"""
    add_rect(slide, left, top, len(text)*0.12+0.3, 0.42, bg)
    add_textbox(slide, text, left+0.12, top+0.05, len(text)*0.12+0.2, 0.35,
                font_size=14, bold=True, color=fg, align=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════
# 슬라이드 1 — 타이틀
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)

# 상단 민트 배너
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "파이썬 기초 강의", 0, 0.05, 13.33, 0.5,
            font_size=18, bold=True, color=DARK, align=PP_ALIGN.CENTER)

# 중앙 타이틀 카드
add_rect(slide, 1.2, 1.1, 10.93, 4.5, SAGE)
add_textbox(slide, "🐍", 5.8, 1.3, 1.8, 1.2, font_size=60, align=PP_ALIGN.CENTER)
add_textbox(slide, "가위바위보 게임 만들기", 1.4, 2.7, 10.53, 1.1,
            font_size=40, bold=True, color=DARK, align=PP_ALIGN.CENTER)
add_textbox(slide, "코딩, 처음이어도 괜찮아요 😊", 1.4, 3.8, 10.53, 0.7,
            font_size=22, color=DGRAY, align=PP_ALIGN.CENTER, italic=True)

# 하단 장식
add_rect(slide, 0, 6.8, 13.33, 0.7, ROSE)
add_textbox(slide, "Python Basics  ·  2시간", 0, 6.87, 13.33, 0.5,
            font_size=16, color=WHITE, align=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════
# 슬라이드 2 — 오늘의 목표
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "오늘의 목표", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "오늘 배울 것들", 0.6, 0.8, 8, 0.75,
            font_size=30, bold=True, color=DARK)
add_rect(slide, 0.6, 1.52, 4, 0.06, ROSE)

items = [
    ("1", "print()", "화면에 출력하기", MINT),
    ("2", "변수 + input()", "정보 저장하고 입력받기", SAGE),
    ("3", "if / else", "조건에 따라 다르게 동작하기", MINT),
    ("4", "random", "랜덤하게 뽑기", SAGE),
]
for i, (num, kw, desc, bg) in enumerate(items):
    y = 1.7 + i * 1.12
    add_rect(slide, 0.6, y, 11.8, 0.95, bg)
    add_rect(slide, 0.6, y, 0.6, 0.95, ROSE)
    add_textbox(slide, num, 0.6, y+0.2, 0.6, 0.55,
                font_size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_textbox(slide, kw, 1.4, y+0.1, 3, 0.75,
                font_size=20, bold=True, color=DARK, font_name="Courier New")
    add_textbox(slide, "→  " + desc, 4.5, y+0.1, 7.5, 0.75,
                font_size=19, color=DGRAY)

add_rect(slide, 0.6, 6.2, 11.8, 0.85, ROSE)
add_textbox(slide, "🏆  최종 목표: 가위바위보 게임 완성!", 0.8, 6.27, 11.5, 0.7,
            font_size=22, bold=True, color=WHITE)

# ══════════════════════════════════════════════
# 슬라이드 3 — Intro
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "Intro  ·  10분", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "컴퓨터는 왜 멍청한가?", 0.6, 0.8, 12, 0.9,
            font_size=34, bold=True, color=DARK)
add_rect(slide, 0.6, 1.65, 3, 0.06, ROSE)

add_rect(slide, 0.6, 1.9, 12, 1.1, SAGE)
add_textbox(slide, "📺  영상 시청", 0.8, 1.98, 4, 0.5,
            font_size=20, bold=True, color=DARK)
add_textbox(slide, "https://youtube.com/shorts/vYuER_3og_M", 0.8, 2.45, 11.5, 0.45,
            font_size=15, color=DGRAY, italic=True)

add_rect(slide, 0.6, 3.2, 12, 2.8, CODE_BG)
add_rect(slide, 0.6, 3.2, 0.1, 2.8, ROSE)
add_textbox(slide,
    "\"친구한테 '라면 끓여줘'라고 하면 알아서 다 해줘요.\n\n"
    " 컴퓨터는 달라요. 냄비 꺼내고, 물 몇 ml 넣고, 몇 도까지 끓이고...\n"
    " 모든 단계를 정확하게 말해줘야 해요.\n\n"
    " 그게 바로 프로그래밍이에요!\"",
    0.9, 3.35, 11.8, 2.5, font_size=20, color=DARK, italic=True)

# ══════════════════════════════════════════════
# 슬라이드 4 — 프로그래밍이란?
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "Intro  ·  10분", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "프로그래밍 = 컴퓨터에게 정확히 말하는 기술", 0.6, 0.75, 12.5, 0.85,
            font_size=28, bold=True, color=DARK)
add_rect(slide, 0.6, 1.55, 5.5, 0.06, ROSE)

# 왼쪽
add_rect(slide, 0.5, 1.75, 5.9, 4.9, SAGE)
add_textbox(slide, "🧑  친구한테", 0.7, 1.9, 5.5, 0.6, font_size=20, bold=True, color=DARK)
add_rect(slide, 0.7, 2.5, 5.5, 0.6, MINT)
add_textbox(slide, '"라면 끓여줘"', 0.7, 2.55, 5.5, 0.5,
            font_size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER, font_name="Courier New")
add_textbox(slide, "→ 알아서 다 해줌 👍", 0.7, 3.25, 5.5, 0.55, font_size=19, color=DGRAY)

# 오른쪽
add_rect(slide, 6.9, 1.75, 5.9, 4.9, CODE_BG)
add_textbox(slide, "💻  컴퓨터한테", 7.1, 1.9, 5.5, 0.6, font_size=20, bold=True, color=DARK)
steps = ["1. 냄비를 꺼낸다", "2. 물 550ml를 넣는다", "3. 100도까지 끓인다",
         "4. 스프를 넣는다", "5. 면을 넣는다", "6. 4분 기다린다"]
for i, s in enumerate(steps):
    add_textbox(slide, s, 7.1, 2.55 + i*0.48, 5.5, 0.45, font_size=17, color=CODE_TXT)

add_textbox(slide, "→ 단계별로 정확히!", 7.1, 5.6, 5.5, 0.55, font_size=19, color=ROSE, bold=True)

# ══════════════════════════════════════════════
# 슬라이드 5 — 1강 print()
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "1강  ·  20분", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "print() — 컴퓨터에게 '출력해'라고 명령하기", 0.6, 0.75, 12.5, 0.85,
            font_size=28, bold=True, color=DARK)
add_rect(slide, 0.6, 1.55, 6, 0.06, ROSE)

add_rect(slide, 0.6, 1.75, 5.8, 1.5, SAGE)
add_textbox(slide, "💡  함수 = 이름 붙여놓은 동작", 0.8, 1.83, 5.4, 0.55,
            font_size=18, bold=True, color=DARK)
add_textbox(slide, "TV 리모컨 전원 버튼처럼\n이름을 부르면 그 동작을 해줘요", 0.8, 2.35, 5.4, 0.85,
            font_size=16, color=DGRAY)

add_code_box(slide, 'print("안녕하세요!")\nprint("저는 파이썬입니다.")\nprint("오늘 날씨 좋죠?")',
             0.6, 3.4, 7.5, 1.8)

add_rect(slide, 8.6, 1.75, 4.5, 4.9, ROSE)
add_textbox(slide, "✏️  미션", 8.8, 1.9, 4.1, 0.55, font_size=18, bold=True, color=WHITE)
add_rect(slide, 8.8, 2.42, 4.1, 0.06, WHITE)
missions = ["자기 이름을 출력해보세요!", "좋아하는 음식 3가지를\n각각 한 줄씩 출력해보세요!",
            "자기소개 3줄 출력해보세요!"]
for i, m in enumerate(missions):
    add_textbox(slide, f"{i+1}.  {m}", 8.8, 2.6 + i*1.3, 4.1, 1.1, font_size=15, color=WHITE)

# ══════════════════════════════════════════════
# 슬라이드 6 — 2강 변수
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "2강  ·  20분", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "변수 + input() — 정보 저장하고 입력받기", 0.6, 0.75, 12.5, 0.85,
            font_size=28, bold=True, color=DARK)
add_rect(slide, 0.6, 1.55, 6.5, 0.06, ROSE)

add_rect(slide, 0.6, 1.75, 5.8, 1.8, SAGE)
add_textbox(slide, "📱  변수 = 컴퓨터의 메모장", 0.8, 1.83, 5.4, 0.55,
            font_size=18, bold=True, color=DARK)
add_textbox(slide, "스마트폰 연락처처럼\n'이름표'를 붙여서 값을 저장해요", 0.8, 2.35, 5.4, 1.1,
            font_size=16, color=DGRAY)

add_code_box(slide, 'name = "현중"\nprint(name)', 0.6, 3.7, 5.8, 1.2)

add_textbox(slide, "input() = 사용자한테 물어보기", 7.0, 1.75, 6, 0.6,
            font_size=18, bold=True, color=DARK)
add_code_box(slide, 'name = input("이름이 뭐야? ")\nprint("안녕, " + name + "!")',
             7.0, 2.45, 6, 1.2)

add_rect(slide, 7.0, 3.85, 6, 2.8, ROSE)
add_textbox(slide, "✏️  미션", 7.2, 3.98, 5.6, 0.5, font_size=18, bold=True, color=WHITE)
add_rect(slide, 7.2, 4.45, 5.6, 0.05, WHITE)
add_textbox(slide, "좋아하는 음식을 입력받아서\n\"나는 {음식}을 좋아해!\" 출력하기",
            7.2, 4.58, 5.6, 1, font_size=15, color=WHITE)
add_textbox(slide, "이름 + 나이 입력받아서\n\"나는 {name}이고 {age}살이야!\" 출력하기",
            7.2, 5.65, 5.6, 1, font_size=15, color=WHITE)

# ══════════════════════════════════════════════
# 슬라이드 7 — 3강 조건문
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "3강  ·  25분", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "if / else — 컴퓨터가 결정하는 법", 0.6, 0.75, 12.5, 0.85,
            font_size=30, bold=True, color=DARK)
add_rect(slide, 0.6, 1.55, 5.5, 0.06, ROSE)

add_rect(slide, 0.6, 1.75, 5.8, 1.5, SAGE)
add_textbox(slide, "🚦  신호등처럼", 0.8, 1.83, 5.4, 0.5, font_size=18, bold=True, color=DARK)
add_textbox(slide, "빨간불 → 멈춰\n초록불 → 가\n\n만약 ~라면 A, 아니면 B",
            0.8, 2.32, 5.4, 1, font_size=16, color=DGRAY)

add_code_box(slide,
    'score = int(input("점수: "))\n\nif score >= 60:\n    print("합격! 🎉")\nelse:\n    print("불합격...")',
    0.6, 3.4, 5.8, 2.7)

add_rect(slide, 6.9, 1.75, 6, 1.5, CODE_BG)
add_textbox(slide, "⚠️  들여쓰기 필수!", 7.1, 1.83, 5.6, 0.5,
            font_size=17, bold=True, color=ROSE)
add_textbox(slide, "스페이스 4칸 = 'if 안에 있어요'라는 표시\n파이썬의 규칙이에요!",
            7.1, 2.3, 5.6, 0.9, font_size=15, color=DGRAY)

add_rect(slide, 6.9, 3.4, 6, 2.7, ROSE)
add_textbox(slide, "✏️  미션", 7.1, 3.55, 5.6, 0.5, font_size=18, bold=True, color=WHITE)
add_rect(slide, 7.1, 4.02, 5.6, 0.05, WHITE)
add_textbox(slide,
    "숫자를 입력받아서\n양수 / 음수 / 0 판별하기\n\n힌트: elif를 사용하세요!\n  if 조건1: ...\n  elif 조건2: ...\n  else: ...",
    7.1, 4.15, 5.6, 1.9, font_size=15, color=WHITE)

# ══════════════════════════════════════════════
# 슬라이드 8 — 4강 random
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "4강  ·  35분", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "random — 랜덤하게 뽑기", 0.6, 0.75, 12.5, 0.85,
            font_size=32, bold=True, color=DARK)
add_rect(slide, 0.6, 1.55, 4.5, 0.06, ROSE)

add_rect(slide, 0.6, 1.75, 12, 1.3, SAGE)
add_textbox(slide, "🎲  컴퓨터는 원래 랜덤을 못 해요.", 0.8, 1.83, 11.6, 0.5,
            font_size=20, bold=True, color=DARK)
add_textbox(slide, "random 도구 상자를 빌려와야 해요!   →   import random",
            0.8, 2.3, 11.6, 0.65, font_size=18, color=DGRAY, font_name="Courier New")

add_code_box(slide,
    'import random  # 도구 상자 가져오기\n\nchoices = ["가위", "바위", "보"]\ncomputer = random.choice(choices)\nprint("컴퓨터:", computer)',
    0.6, 3.2, 7.8, 2.8)

add_rect(slide, 8.8, 3.2, 4.2, 2.8, CODE_BG)
add_textbox(slide, "핵심 개념", 9.0, 3.3, 3.8, 0.5, font_size=16, bold=True, color=ROSE)
add_textbox(slide, "import\n→ 도구 상자 가져오기\n\nrandom.choice()\n→ 리스트에서 랜덤으로\n   1개 뽑기",
            9.0, 3.85, 3.8, 2.0, font_size=16, color=CODE_TXT)

# ══════════════════════════════════════════════
# 슬라이드 9 — 가위바위보 단계별
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "4강  ·  가위바위보 만들기", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "🏆 단계별로 같이 만들어봐요", 0.6, 0.75, 12.5, 0.85,
            font_size=30, bold=True, color=DARK)
add_rect(slide, 0.6, 1.55, 5, 0.06, ROSE)

steps = [
    ("1단계", "import random + choices 리스트 만들기", MINT),
    ("2단계", "사용자 입력 받기  →  input()", SAGE),
    ("3단계", "컴퓨터 선택  →  random.choice()", MINT),
    ("4단계", "if/elif/else로 승패 판별", SAGE),
    ("5단계", "테스트하고 버그 잡기  🐛", ROSE),
]
for i, (step, desc, bg) in enumerate(steps):
    y = 1.75 + i * 1.02
    add_rect(slide, 0.6, y, 11.9, 0.88, bg)
    add_rect(slide, 0.6, y, 1.8, 0.88, ROSE if bg != ROSE else MINT)
    tc = WHITE if bg == ROSE else DARK
    add_textbox(slide, step, 0.65, y+0.15, 1.7, 0.6,
                font_size=16, bold=True, color=WHITE if bg != ROSE else DARK,
                align=PP_ALIGN.CENTER)
    add_textbox(slide, desc, 2.6, y+0.15, 9.7, 0.6, font_size=19,
                color=WHITE if bg == ROSE else DARK)

# ══════════════════════════════════════════════
# 슬라이드 10 — 완성 코드
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide, SAGE)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "완성 코드", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "✅ 가위바위보 — 완성!", 0.6, 0.72, 10, 0.75,
            font_size=28, bold=True, color=DARK)
add_rect(slide, 0.6, 1.42, 3.5, 0.06, ROSE)

code = '''import random

choices = ["가위", "바위", "보"]
user = input("가위, 바위, 보: ")
computer = random.choice(choices)

print("나:", user)
print("컴퓨터:", computer)

if user == computer:
    print("비겼습니다! 🤝")
elif user == "가위" and computer == "보":
    print("이겼습니다! 🎉")
elif user == "바위" and computer == "가위":
    print("이겼습니다! 🎉")
elif user == "보" and computer == "바위":
    print("이겼습니다! 🎉")
else:
    print("졌습니다... 😢")'''

add_code_box(slide, code, 0.6, 1.6, 12.2, 5.65)

# ══════════════════════════════════════════════
# 슬라이드 11 — 마무리
# ══════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.55, MINT)
add_textbox(slide, "마무리", 0, 0.08, 13.33, 0.45,
            font_size=17, bold=True, color=DARK, align=PP_ALIGN.CENTER)

add_textbox(slide, "🎉 오늘 배운 것!", 0.6, 0.75, 12, 0.85,
            font_size=32, bold=True, color=DARK, align=PP_ALIGN.CENTER)
add_rect(slide, 2.5, 1.55, 8.5, 0.06, ROSE)

summary = [
    ("print()", "화면에 출력", MINT),
    ("변수", "정보를 저장하는 상자", SAGE),
    ("input()", "사용자 입력 받기", MINT),
    ("if / else", "조건에 따라 다르게 동작", SAGE),
    ("import random", "랜덤하게 뽑기", MINT),
]
for i, (kw, desc, bg) in enumerate(summary):
    y = 1.75 + i * 0.95
    add_rect(slide, 0.6, y, 12, 0.82, bg)
    add_textbox(slide, kw, 0.8, y+0.1, 3.5, 0.62,
                font_size=18, bold=True, color=DARK, font_name="Courier New")
    add_textbox(slide, "—  " + desc, 4.5, y+0.1, 8, 0.62, font_size=18, color=DGRAY)

add_rect(slide, 0.6, 6.55, 12, 0.75, ROSE)
add_textbox(slide, "🚀  다음에 배울 것: 반복문(for/while) → 3판 2선승제 만들기!",
            0.8, 6.62, 11.7, 0.6, font_size=17, color=WHITE, align=PP_ALIGN.CENTER)

# ── 저장 ──────────────────────────────────────
output = "/home/yeonhj0507/.openclaw/workspace/파이썬강의/05_강의슬라이드_v2.pptx"
prs.save(output)
print(f"저장 완료: {output}")
