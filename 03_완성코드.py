import random

# 선택지 목록
choices = ["가위", "바위", "보"]

print("=== 가위바위보 게임 ===")

# 사용자 입력
user = input("가위, 바위, 보 중 하나를 입력하세요: ")

# 입력값 검증
if user not in choices:
    print("올바른 입력이 아닙니다. (가위, 바위, 보 중 하나를 입력하세요)")
else:
    # 컴퓨터 선택
    computer = random.choice(choices)

    print()
    print("나:", user)
    print("컴퓨터:", computer)
    print()

    # 승패 판별
    if user == computer:
        print("비겼습니다! 🤝")
    elif user == "가위" and computer == "보":
        print("이겼습니다! 🎉")
    elif user == "바위" and computer == "가위":
        print("이겼습니다! 🎉")
    elif user == "보" and computer == "바위":
        print("이겼습니다! 🎉")
    else:
        print("졌습니다... 😢")
