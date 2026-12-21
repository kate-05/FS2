"""
카카오톡 PC 버전 오픈채팅방에 텍스트 파일 내용을 보내는 스크립트 (Windows 전용)

※ 카카오는 오픈채팅방에 메시지를 보내는 공식 API를 제공하지 않습니다.
   그래서 PC 카톡 창을 직접 조작하는 방식(비공식)을 씁니다.
   - 카톡 PC 버전에 로그인되어 있어야 하고
   - 보낼 채팅방 창이 미리 열려 있어야 합니다 (최소화는 OK)
   - 카톡 업데이트로 동작이 바뀔 수 있습니다

설치:  pip install pywin32
사용:  python kakao_send.py --room "직장인 주식착착" --file drafts/2026-12-21.txt
       python kakao_send.py --room "직장인 주식착착" --file drafts/2026-12-21.txt --dry-run
"""
import argparse
import sys
import time
from datetime import date
from pathlib import Path

try:
    import win32api
    import win32con
    import win32gui
except ImportError:
    sys.exit("pywin32가 필요합니다: pip install pywin32 (Windows에서만 동작)")


def find_chat_window(room_name: str) -> int:
    """채팅방 이름과 같은 제목의 창 핸들을 찾는다."""
    hwnd = win32gui.FindWindow(None, room_name)
    if not hwnd:
        sys.exit(f"'{room_name}' 창을 찾지 못했습니다. 카톡에서 그 방을 먼저 열어 두세요.")
    return hwnd


def send_text(hwnd: int, text: str) -> None:
    # 입력창은 RICHEDIT50W 클래스의 자식 창
    edit = win32gui.FindWindowEx(hwnd, None, "RICHEDIT50W", None)
    if not edit:
        sys.exit("입력창을 찾지 못했습니다. 카톡 버전이 달라졌을 수 있습니다.")
    text = text.replace("\r\n", "\n").replace("\n", "\r\n")
    win32api.SendMessage(edit, win32con.WM_SETTEXT, 0, text)
    time.sleep(0.3)
    win32api.PostMessage(edit, win32con.WM_KEYDOWN, win32con.VK_RETURN, 0)
    time.sleep(0.05)
    win32api.PostMessage(edit, win32con.WM_KEYUP, win32con.VK_RETURN, 0)


def main() -> None:
    p = argparse.ArgumentParser()
    p.add_argument("--room", required=True, help="채팅방 이름(창 제목과 정확히 일치)")
    p.add_argument("--file", help="보낼 텍스트 파일 (기본: drafts/오늘날짜.txt)")
    p.add_argument("--dry-run", action="store_true", help="보내지 않고 내용만 출력")
    p.add_argument("-y", "--yes", action="store_true", help="전송 확인 질문 생략")
    args = p.parse_args()

    path = Path(args.file) if args.file else Path("drafts") / f"{date.today()}.txt"
    if not path.exists():
        sys.exit(f"초안 파일이 없습니다: {path}")
    text = path.read_text(encoding="utf-8").strip()
    if not text:
        sys.exit("초안이 비어 있습니다.")

    if "xx" in text.lower() and not args.dry_run:
        sys.exit("초안에 'xx' 자리표시자가 남아 있습니다. 숫자를 채운 뒤 다시 실행하세요.")

    print("-" * 40, f"\n[{args.room}] 에 보낼 내용:\n\n{text}\n" + "-" * 40)
    if args.dry_run:
        print("dry-run: 전송하지 않았습니다.")
        return
    if not args.yes and input("전송할까요? (y/N) ").strip().lower() != "y":
        sys.exit("취소했습니다.")

    send_text(find_chat_window(args.room), text)
    print("전송 완료")


if __name__ == "__main__":
    main()
