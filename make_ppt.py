from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)

# 색상 팔레트
DARK_BG = RGBColor(0x1E, 0x1E, 0x2E)      # 배경 (다크)
ACCENT = RGBColor(0x89, 0xB4, 0xFA)        # 파란색 강조
GREEN = RGBColor(0xA6, 0xE3, 0xA1)         # 초록
YELLOW = RGBColor(0xF9, 0xE2, 0xAF)        # 노랑
RED = RGBColor(0xF3, 0x8B, 0xA8)           # 빨강
WHITE = RGBColor(0xFF, 0xFF, 0xFF)          # 흰색
GRAY = RGBColor(0xCD, 0xD6, 0xF4)          # 연회색
CODE_BG = RGBColor(0x31, 0x32, 0x44)       # 코드 배경

def set_bg(slide, color=DARK_BG):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_textbox(slide, text, left, top, width, height,
                font_size=24, bold=False, color=WHITE,
                align=PP_ALIGN.LEFT, font_name="Malgun Gothic"):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox

def add_rect(slide, left, top, width, height, color, transparency=0):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_code_box(slide, code, left, top, width, height):
    rect = add_rect(slide, left, top, width, height, CODE_BG)
    txBox = slide.shapes.add_textbox(Inches(left+0.2), Inches(top+0.15), Inches(width-0.4), Inches(height-0.3))
    tf = txBox.text_frame
    tf.word_wrap = False
    lines = code.strip().split('\n')
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        run = p.add_run()
        run.text = line
        run.font.size = Pt(16)
        run.font.name = "Courier New"
        run.font.color.rgb = GREEN

# ─────────────────────────────────────────────
# 슬라이드 1: 타이틀
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_rect(slide, 0, 2.8, 13.33, 0.08, ACCENT)
add_textbox(slide, "🐍 파이썬 기초 강의", 1, 1.2, 11, 1.5,
            font_size=54, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
add_textbox(slide, "가위바위보 게임 만들기", 1, 2.9, 11, 1,
            font_size=30, color=GRAY, align=PP_ALIGN.CENTER)
add_textbox(slide, "코딩, 처음이어도 괜찮아요 😊", 1, 4.2, 11, 0.8,
            font_size=22, color=YELLOW, align=PP_ALIGN.CENTER)

# ─────────────────────────────────────────────
# 슬라이드 2: 오늘의 목표
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "📌 오늘의 목표", 0.5, 0.3, 12, 0.9,
            font_size=36, bold=True, color=ACCENT)
add_rect(slide, 0.5, 1.1, 12, 0.05, ACCENT)

items = [
    ("✅", "print() — 화면에 출력하기"),
    ("✅", "변수 + input() — 정보 저장하고 입력받기"),
    ("✅", "if / else — 조건에 따라 다르게 동작하기"),
    ("✅", "random — 랜덤하게 뽑기"),
    ("🏆", "가위바위보 게임 완성!"),
]
for i, (icon, text) in enumerate(items):
    add_textbox(slide, icon, 0.7, 1.4 + i * 0.9, 0.6, 0.8, font_size=26)
    color = YELLOW if icon == "🏆" else WHITE
    add_textbox(slide, text, 1.4, 1.4 + i * 0.9, 11, 0.8, font_size=26, color=color)

# ─────────────────────────────────────────────
# 슬라이드 3: Intro - 컴퓨터는 왜 멍청한가?
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "🎬 Intro", 0.5, 0.3, 12, 0.7, font_size=20, color=ACCENT)
add_textbox(slide, "컴퓨터는 왜 멍청한가?", 0.5, 0.9, 12, 1,
            font_size=38, bold=True, color=WHITE)
add_rect(slide, 0.5, 1.85, 12, 0.05, ACCENT)

add_textbox(slide, "📺  영상 시청 먼저!", 0.7, 2.1, 11, 0.7,
            font_size=24, color=YELLOW, bold=True)
add_textbox(slide, "https://youtube.com/shorts/vYuER_3og_M", 0.7, 2.7, 11, 0.6,
            font_size=18, color=GRAY)

add_textbox(slide, "💬  \"컴퓨터는 정확한 명령만 이해해요.\n   친구한테 '라면 끓여줘'는 되지만,\n   컴퓨터한테는 모든 단계를 말해줘야 해요.\"",
            0.7, 3.5, 11.5, 2.5, font_size=22, color=WHITE)

# ─────────────────────────────────────────────
# 슬라이드 4: 프로그래밍이란?
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "프로그래밍 = 컴퓨터에게 정확히 말하는 기술", 0.5, 0.3, 12, 0.9,
            font_size=30, bold=True, color=ACCENT)
add_rect(slide, 0.5, 1.15, 12, 0.05, ACCENT)

# 왼쪽 박스
add_rect(slide, 0.5, 1.4, 5.8, 4.5, RGBColor(0x31, 0x32, 0x44))
add_textbox(slide, "🧑 사람한테 말할 때", 0.7, 1.5, 5.4, 0.6, font_size=22, bold=True, color=YELLOW)
add_textbox(slide, "\"라면 끓여줘\"", 0.7, 2.2, 5.4, 0.7, font_size=24, color=WHITE)
add_textbox(slide, "→ 알아서 다 해줌 👍", 0.7, 3.0, 5.4, 0.6, font_size=20, color=GREEN)

# 오른쪽 박스
add_rect(slide, 7.0, 1.4, 5.8, 4.5, RGBColor(0x31, 0x32, 0x44))
add_textbox(slide, "💻 컴퓨터한테 말할 때", 7.2, 1.5, 5.4, 0.6, font_size=22, bold=True, color=YELLOW)
steps = ["1. 냄비를 꺼낸다", "2. 물 550ml를 넣는다", "3. 100도까지 끓인다", "4. 스프를 넣는다", "5. 면을 넣는다", "6. 4분 기다린다"]
for i, s in enumerate(steps):
    add_textbox(slide, s, 7.2, 2.1 + i*0.45, 5.4, 0.45, font_size=17, color=WHITE)

# ─────────────────────────────────────────────
# 슬라이드 5: 1강 - print()
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "1강", 0.5, 0.2, 2, 0.6, font_size=18, color=ACCENT)
add_textbox(slide, "print() — 컴퓨터에게 '말해'라고 명령하기", 0.5, 0.7, 12, 0.9,
            font_size=32, bold=True, color=WHITE)
add_rect(slide, 0.5, 1.55, 12, 0.05, ACCENT)

add_textbox(slide, "📌 함수 = 이름 붙여놓은 동작", 0.7, 1.8, 11, 0.6,
            font_size=22, color=YELLOW, bold=True)
add_textbox(slide, "TV 리모컨의 '전원 버튼' → 누르면 TV가 켜지거나 꺼짐\nprint() → 부르면 화면에 출력해줌",
            0.7, 2.4, 11, 1, font_size=20, color=GRAY)

add_code_box(slide, 'print("안녕하세요!")\nprint("저는 파이썬입니다.")\nprint("오늘 날씨 좋죠?")', 0.7, 3.5, 7, 1.8)

add_textbox(slide, "✏️ 미션\n자기 이름을 출력해보세요!\n좋아하는 음식 3가지를 출력해보세요!",
            8.0, 3.5, 5, 2.5, font_size=19, color=GREEN)

# ─────────────────────────────────────────────
# 슬라이드 6: 2강 - 변수
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "2강", 0.5, 0.2, 2, 0.6, font_size=18, color=ACCENT)
add_textbox(slide, "변수 — 컴퓨터의 메모장", 0.5, 0.7, 12, 0.9,
            font_size=36, bold=True, color=WHITE)
add_rect(slide, 0.5, 1.55, 12, 0.05, ACCENT)

add_textbox(slide, "📱 스마트폰 연락처처럼\n'엄마' = 010-xxxx-xxxx\n변수 이름 = 저장할 값",
            0.7, 1.8, 5.5, 2, font_size=20, color=WHITE)

add_code_box(slide, 'name = "현중"\nprint(name)', 0.7, 3.7, 5.5, 1.3)

add_textbox(slide, "input() = 사용자한테 물어보기", 6.7, 1.8, 6, 0.6,
            font_size=22, bold=True, color=YELLOW)
add_code_box(slide, 'name = input("이름이 뭐야? ")\nprint("안녕, " + name + "!")', 6.7, 2.5, 6, 1.3)

add_textbox(slide, "✏️ 미션\n좋아하는 음식을 입력받아서\n\"나는 {음식}을 좋아해!\" 출력하기",
            6.7, 4.2, 6, 2, font_size=19, color=GREEN)

# ─────────────────────────────────────────────
# 슬라이드 7: 3강 - 조건문
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "3강", 0.5, 0.2, 2, 0.6, font_size=18, color=ACCENT)
add_textbox(slide, "if / else — 컴퓨터가 결정하는 법", 0.5, 0.7, 12, 0.9,
            font_size=34, bold=True, color=WHITE)
add_rect(slide, 0.5, 1.55, 12, 0.05, ACCENT)

add_textbox(slide, "🚦 신호등처럼\n빨간불 → 멈춰\n초록불 → 가", 0.7, 1.8, 4.5, 1.8,
            font_size=22, color=WHITE)

add_code_box(slide, 'score = int(input("점수: "))\n\nif score >= 60:\n    print("합격! 🎉")\nelse:\n    print("불합격...")',
            0.7, 3.6, 6.5, 2.5)

add_textbox(slide, "⚠️ 들여쓰기 중요!\n스페이스 4칸 = '이 줄은 if 안에 있어요'", 7.5, 1.8, 5.5, 1.5,
            font_size=19, color=YELLOW)
add_textbox(slide, "✏️ 미션\n숫자 입력받아서\n양수 / 음수 / 0 판별하기\n\n힌트: elif 사용!",
            7.5, 3.6, 5.5, 2.5, font_size=19, color=GREEN)

# ─────────────────────────────────────────────
# 슬라이드 8: 4강 - random
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "4강", 0.5, 0.2, 2, 0.6, font_size=18, color=ACCENT)
add_textbox(slide, "random — 랜덤하게 뽑기", 0.5, 0.7, 12, 0.9,
            font_size=36, bold=True, color=WHITE)
add_rect(slide, 0.5, 1.55, 12, 0.05, ACCENT)

add_textbox(slide, "🎲 컴퓨터는 원래 랜덤을 못 해요.\nrandom 도구 상자를 빌려와야 해요!",
            0.7, 1.8, 12, 1, font_size=22, color=WHITE)

add_code_box(slide, 'import random  # 도구 상자 빌려오기\n\nchoices = ["가위", "바위", "보"]\ncomputer = random.choice(choices)\nprint("컴퓨터:", computer)',
            0.7, 3.0, 8, 2.5)

add_textbox(slide, "import = 도구 상자 가져오기\nrandom.choice() = 리스트에서 랜덤 1개 뽑기",
            9.0, 3.2, 4, 2, font_size=18, color=YELLOW)

# ─────────────────────────────────────────────
# 슬라이드 9: 가위바위보 단계별
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "🏆 가위바위보 게임 만들기", 0.5, 0.3, 12, 0.9,
            font_size=34, bold=True, color=ACCENT)
add_rect(slide, 0.5, 1.15, 12, 0.05, ACCENT)

steps_text = [
    ("단계 1", "import random + choices 리스트 만들기"),
    ("단계 2", "사용자 입력 받기 (input)"),
    ("단계 3", "컴퓨터 선택 (random.choice)"),
    ("단계 4", "if/elif/else로 승패 판별"),
    ("단계 5", "테스트 & 버그 잡기"),
]
for i, (step, desc) in enumerate(steps_text):
    add_rect(slide, 0.5, 1.4 + i * 1.05, 2.2, 0.8, ACCENT)
    add_textbox(slide, step, 0.55, 1.45 + i * 1.05, 2.1, 0.7,
                font_size=18, bold=True, color=DARK_BG, align=PP_ALIGN.CENTER)
    add_textbox(slide, desc, 3.0, 1.45 + i * 1.05, 10, 0.7, font_size=20, color=WHITE)

# ─────────────────────────────────────────────
# 슬라이드 10: 완성 코드
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "✅ 완성 코드", 0.5, 0.2, 12, 0.7,
            font_size=30, bold=True, color=GREEN)
add_rect(slide, 0.5, 0.9, 12, 0.05, GREEN)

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

add_code_box(slide, code, 0.5, 1.1, 12.3, 5.8)

# ─────────────────────────────────────────────
# 슬라이드 11: 오늘 배운 것 & 마무리
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide)
add_textbox(slide, "🎉 오늘 배운 것!", 0.5, 0.3, 12, 0.9,
            font_size=38, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
add_rect(slide, 0.5, 1.15, 12, 0.05, ACCENT)

summary = [
    ("print()", "화면에 출력"),
    ("변수", "정보를 저장하는 상자"),
    ("input()", "사용자 입력 받기"),
    ("if / else", "조건에 따라 다르게 동작"),
    ("import random", "랜덤하게 뽑기"),
]
for i, (keyword, desc) in enumerate(summary):
    add_rect(slide, 0.5, 1.4 + i * 1.0, 3.5, 0.75, RGBColor(0x31, 0x32, 0x44))
    add_textbox(slide, keyword, 0.6, 1.45 + i * 1.0, 3.3, 0.65,
                font_size=20, bold=True, color=YELLOW, font_name="Courier New")
    add_textbox(slide, "→  " + desc, 4.3, 1.45 + i * 1.0, 8.5, 0.65, font_size=20, color=WHITE)

add_textbox(slide, "🚀 다음에 배울 것: 반복문(for/while) → 3판 2선승제 만들기!",
            0.5, 6.7, 12.3, 0.6, font_size=18, color=GRAY, align=PP_ALIGN.CENTER)

# 저장
output_path = "/home/yeonhj0507/.openclaw/workspace/파이썬강의/05_강의슬라이드.pptx"
prs.save(output_path)
print(f"저장 완료: {output_path}")
