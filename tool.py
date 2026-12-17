"""참가자 명단 · 수료증 도구 (메뉴)

사용법
  python3 tool.py

번호를 고르면 그 기능의 미리보기를 먼저 보여 주고, 'y'를 입력해야 실제로 실행한다.
  1. 신청서 취합       → merge.py            (미리보기: merge.py --preview)
  2. 수료증 만들기     → make_docs.py        (미리보기: make_docs.py --preview)
  3. 수료증 PDF 합치기 → pdf_tools.py merge  (미리보기: pdf_tools.py merge --preview)
  4. 중복 파일 찾기    → find_duplicates.py  (검사할 폴더를 물은 뒤 미리보기, 실행: --run)
  5. 공유용 PDF 만들기 → pdf_tools.py share  (미리보기: pdf_tools.py share, 실행: --run)
"""

import re
import shutil
import subprocess
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
APPLY_DIR = BASE_DIR / "신청서"
ROSTER = BASE_DIR / "참가자명단.xlsx"
TEMPLATE = BASE_DIR / "templates" / "수료증_템플릿.docx"
CERT_DIR = BASE_DIR / "output" / "수료증"
CERT_MERGED = BASE_DIR / "output" / "수료증_전체.pdf"
DUP_DEFAULT = BASE_DIR / "내자료"
SHARE_FILES = [BASE_DIR / "output" / "수료증_전체_쪽번호.pdf", BASE_DIR / "output" / "수료증_전체_사본.pdf"]

YES = {"y", "yes", "예", "네", "응", "ㅇ", "ㅛ"}   # ㅛ: 한글 자판 상태에서 y 를 누른 경우
LINE = "═" * 56


def nfc(text) -> str:
    return unicodedata.normalize("NFC", str(text))


def when(path: Path) -> str:
    return datetime.fromtimestamp(path.stat().st_mtime).strftime("%m/%d %H:%M")


def apply_files():
    if not APPLY_DIR.is_dir():
        return []
    return [p for p in APPLY_DIR.glob("*.xlsx") if not p.name.startswith(("~$", "."))]


# ── 기능 정의 ───────────────────────────────────────────
def check_merge():
    """실행 전에 필요한 것이 있는지. 문제가 있으면 안내 문장, 없으면 None."""
    if not apply_files():
        return f"'{APPLY_DIR.name}/' 폴더에 엑셀 신청서가 없습니다. 신청서 파일(.xlsx)을 그 폴더에 넣어 주세요."
    return None


def check_docs():
    if not ROSTER.exists():
        return f"{ROSTER.name} 이(가) 아직 없습니다. 먼저 1번(신청서 취합)을 실행해 주세요."
    if not TEMPLATE.exists():
        return f"수료증 템플릿이 없습니다: {TEMPLATE.relative_to(BASE_DIR)}"
    return None


def cert_docs():
    return list(CERT_DIR.glob("*.docx")) if CERT_DIR.is_dir() else []


def check_pdf():
    if not cert_docs():
        return "Word 수료증이 아직 없습니다. 먼저 2번(수료증 만들기)을 실행해 주세요."
    if not shutil.which("swift"):
        return "PDF 변환에 macOS 기본 도구(swift)가 필요한데 찾지 못했습니다. Mac에서 실행해 주세요."
    return None


def status_merge():
    n = len(apply_files())
    return f"신청서 {n}개 있음" if n else "신청서 없음"


def status_docs():
    if not ROSTER.exists():
        return f"{ROSTER.name} 없음 → 먼저 1번"
    text = f"{ROSTER.name} 있음 ({when(ROSTER)} 만듦)"
    newest = max((p.stat().st_mtime for p in apply_files()), default=0)
    if newest > ROSTER.stat().st_mtime:
        text += "  ※ 신청서가 명단보다 나중에 바뀜 → 1번을 먼저 하면 최신 명단으로 만듭니다"
    return text


def status_pdf():
    docs = cert_docs()
    if not docs:
        return "Word 수료증 없음 → 먼저 2번"
    text = f"Word 수료증 {len(docs)}개 있음"
    if CERT_MERGED.exists():
        text += f", 합친 PDF 있음 ({when(CERT_MERGED)} 만듦)"
        if max(p.stat().st_mtime for p in docs) > CERT_MERGED.stat().st_mtime:
            text += "  ※ 수료증이 합친 PDF보다 나중에 바뀜 → 다시 합치면 최신으로 바뀝니다"
    return text


def check_share():
    if not CERT_MERGED.exists():
        return "합친 수료증 PDF가 아직 없습니다. 먼저 3번(수료증 PDF 합치기)을 실행해 주세요."
    if not shutil.which("swift"):
        return "PDF 처리에 macOS 기본 도구(swift)가 필요한데 찾지 못했습니다. Mac에서 실행해 주세요."
    return None


def status_share():
    if not CERT_MERGED.exists():
        return "합친 PDF 없음 → 먼저 3번"
    made = [p for p in SHARE_FILES if p.exists()]
    if not made:
        return "합친 PDF 있음, 공유용은 아직 없음"
    text = f"공유용 {len(made)}개 있음 ({when(min(made, key=lambda p: p.stat().st_mtime))} 만듦)"
    if CERT_MERGED.stat().st_mtime > min(p.stat().st_mtime for p in made):
        text += "  ※ 합친 PDF가 공유용보다 나중에 바뀜 → 다시 만들면 최신으로 바뀝니다"
    return text


def status_dupes():
    if not DUP_DEFAULT.is_dir():
        return f"기본 폴더 {DUP_DEFAULT.name}/ 없음 → 고른 뒤 검사할 폴더를 직접 입력"
    n = sum(1 for p in DUP_DEFAULT.rglob("*")
            if p.is_file() and not any(part.startswith(".") for part in p.relative_to(DUP_DEFAULT).parts))
    return f"고른 뒤 검사할 폴더를 입력 (그냥 Enter: {DUP_DEFAULT.name}/, 파일 {n}개)"


def ask_folder():
    """중복 파일 찾기에서 검사할 폴더를 묻는다. 잘못 입력하면 None."""
    print(f"검사할 폴더를 입력하세요. 그냥 Enter 를 누르면 {DUP_DEFAULT.name}/ 를 검사합니다.")
    print("(Finder 에서 폴더를 이 창으로 끌어다 놓아도 됩니다)")
    raw = nfc(input("폴더 > ")).strip()
    if not raw:
        folder = DUP_DEFAULT
    else:
        raw = re.sub(r"\\(.)", r"\1", raw.strip("'\""))  # 끌어다 놓을 때 붙는 따옴표와 \ 를 뗀다
        folder = Path(raw).expanduser()
        if not folder.is_absolute():
            folder = BASE_DIR / folder
    if not folder.is_dir():
        print(f"폴더를 찾을 수 없습니다: {folder}")
        return None
    return [str(folder)]


FEATURES = {
    "1": {
        "title": "신청서 취합",
        "what": f"{APPLY_DIR.name}/ 폴더의 엑셀 신청서를 하나로 합칩니다.",
        "makes": "참가자명단.xlsx, 참가자명단_공유용.xlsx (이름·연락처 가린 공유용)",
        "script": "merge.py", "preview": ["--preview"], "run": [],
        "check": check_merge, "status": status_merge,
    },
    "2": {
        "title": "수료증 만들기",
        "what": "참가자명단.xlsx 의 모든 사람에게 수료증 Word 파일을 만듭니다.",
        "makes": "output/수료증/수료증_이름.docx, 수료증_발급대장.xlsx (누구에게 몇 번을 발급했는지)",
        "script": "make_docs.py", "preview": ["--preview"], "run": [],
        "check": check_docs, "status": status_docs,
    },
    "3": {
        "title": "수료증 PDF 합치기",
        "what": "output/수료증/ 의 Word 수료증을 PDF로 바꾸고, 이름 가나다순으로 한 파일에 합칩니다.",
        "makes": "output/수료증/수료증_이름.pdf, output/수료증_전체.pdf (한 쪽에 한 명)",
        "script": "pdf_tools.py", "preview": ["merge", "--preview"], "run": ["merge"],
        "check": check_pdf, "status": status_pdf,
    },
    "4": {
        "title": "중복 파일 찾기",
        "what": "폴더 안에서 이름이 달라도 내용이 같은 파일을 찾아 묶어 보여 줍니다. 파일은 지우지 않습니다.",
        "makes": "output/중복목록.csv (묶음 번호, 파일 경로, 파일 크기)",
        "script": "find_duplicates.py", "preview": [], "run": ["--run"],
        "check": lambda: None, "status": status_dupes, "ask": ask_folder,
    },
    "5": {
        "title": "공유용 PDF 만들기",
        "what": "합친 수료증 PDF로 외부에 보여 줄 새 파일 두 개를 만듭니다. 원본은 그대로 둡니다.",
        "makes": "output/수료증_전체_쪽번호.pdf (아래 가운데 '1 / 50'), "
                 "output/수료증_전체_사본.pdf (연한 회색 '사본', 비스듬히)",
        "script": "pdf_tools.py", "preview": ["share"], "run": ["share", "--run"],
        "check": check_share, "status": status_share,
    },
}


# ── 화면 ────────────────────────────────────────────────
def ask(prompt: str) -> str:
    return nfc(input(prompt)).strip().lower()


def pause():
    ask("\nEnter 를 누르면 메뉴로 돌아갑니다.")


def show_menu():
    print()
    print(LINE)
    print("  참가자 명단 · 수료증 도구")
    print(LINE)
    print("행사 신청서를 모아 참가자 명단을 만들고, 그 명단으로 수료증을 한꺼번에 만든 뒤")
    print("인쇄하기 좋게 PDF 하나로 합칩니다.")
    print("처음이라면 1번 → 2번 → 3번 순서로 실행하세요. 외부에 보여 줄 PDF가 필요하면 이어서 5번.")
    print("4번(중복 파일 찾기)은 따로 쓰는 기능입니다.")
    print("어느 기능이든 먼저 '미리보기'를 보여 주고, y 를 입력해야 실제로 파일을 만듭니다.")
    print("원본 신청서와 템플릿은 바뀌지 않습니다.")
    print()
    for key, f in FEATURES.items():
        print(f"  {key}. {f['title']}")
        print(f"     {f['what']}")
        print(f"     만드는 파일: {f['makes']}")
        print(f"     지금 상태: {f['status']()}")
        print()
    print("  0. 끝내기")
    print()


def run_script(f, args) -> bool:
    sys.stdout.flush()  # 안내 문구가 스크립트 출력보다 먼저 보이도록
    result = subprocess.run([sys.executable, str(BASE_DIR / f["script"]), *args], cwd=BASE_DIR)
    return result.returncode == 0


def run_feature(f):
    print(f"\n{LINE}\n  {f['title']}\n{LINE}")
    problem = f["check"]()
    if problem:
        print(f"시작할 수 없습니다: {problem}")
        pause()
        return

    extra = []
    if f.get("ask"):  # 실행 전에 더 물어볼 것 (예: 검사할 폴더)
        extra = f["ask"]()
        if extra is None:
            pause()
            return

    print("── 미리보기 (아직 아무 파일도 만들거나 바꾸지 않습니다) ──\n")
    if not run_script(f, f["preview"] + extra):
        print("\n미리보기 중 오류가 나서 멈췄습니다. 위 메시지를 확인해 주세요. 파일은 바뀌지 않았습니다.")
        pause()
        return

    print(f"\n── 확인 ──")
    print(f"위 미리보기대로 실제로 만들면: {f['makes']}")
    answer = ask("진행할까요? (y: 실행 / n 또는 Enter: 취소) > ")
    if answer not in YES:
        print("취소했습니다. 아무 파일도 바뀌지 않았습니다.")
        pause()
        return

    print("\n── 실행 ──\n")
    if run_script(f, f["run"] + extra):
        print(f"\n'{f['title']}'을(를) 마쳤습니다.")
    else:
        print(f"\n실행 중 오류가 났습니다. 위 메시지를 확인해 주세요.")
    pause()


def main():
    try:
        while True:
            show_menu()
            choice = ask(f"번호를 입력하고 Enter 를 누르세요 (0~{len(FEATURES)}) > ").removesuffix("번")
            if choice in ("0", "q", "quit", "exit"):
                print("도구를 끝냅니다.")
                return
            if choice == "":
                continue
            if choice not in FEATURES:
                print(f"\n'{choice}' 은(는) 없는 번호입니다. "
                      f"{', '.join(FEATURES)} 또는 0(끝내기) 중에서 골라 주세요.")
                continue
            run_feature(FEATURES[choice])
    except (KeyboardInterrupt, EOFError):
        print("\n도구를 끝냅니다.")


if __name__ == "__main__":
    main()
