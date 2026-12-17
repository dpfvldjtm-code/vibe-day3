"""폴더 안에서 이름이 달라도 내용이 같은 파일을 찾아 묶어서 보여 준다. 파일은 지우지 않는다.

사용법
  python3 find_duplicates.py [폴더]          # 미리보기: 폴더 구조와 중복 묶음만 보여 준다 (파일을 만들지 않음)
  python3 find_duplicates.py [폴더] --run    # 중복 묶음을 output/중복목록.csv 로 저장한다
  폴더를 주지 않으면 내자료/ 를 본다.

규칙
  - 내용(바이트)이 완전히 같은 파일끼리 묶는다. 크기가 같은 파일만 SHA-256 으로 비교한다.
  - 이름은 보지 않는다. 이름이 같아도 내용이 다르면 중복이 아니다 (참고로 따로 알려 준다).
  - 숨김 파일·폴더(.DS_Store, .git 등), 오피스 임시 파일(~$...), 바로 가기(심볼릭 링크)는 보지 않는다.
  - 크기가 0인 빈 파일은 모두 같다고 나오므로 묶음에서 빼고 따로 알려 준다.
  - 파일을 지우거나 옮기지 않는다. 묶음마다 무엇을 남길지는 사람이 CSV를 보고 정한다.
  - CSV는 엑셀에서 한글이 깨지지 않도록 UTF-8(BOM)으로 저장한다.

CSV 열: 묶음 번호, 파일 경로, 파일 크기(바이트), 수정한 날짜
"""

import csv
import hashlib
import os
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_DIR = BASE_DIR / "내자료"
OUT = BASE_DIR / "output" / "중복목록.csv"
CSV_HEADER = ["묶음 번호", "파일 경로", "파일 크기(바이트)", "수정한 날짜"]


def nfc(text) -> str:
    return unicodedata.normalize("NFC", str(text))


def show_path(path: Path) -> str:
    """day3 안이면 day3 기준 상대 경로, 밖이면 전체 경로."""
    try:
        return nfc(path.relative_to(BASE_DIR))
    except ValueError:
        return nfc(path)


def pad(text: str, width: int) -> str:
    """한글처럼 두 칸을 차지하는 글자를 고려해 오른쪽을 공백으로 채운다."""
    used = sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in text)
    return text + " " * max(width - used, 1)


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def scan(folder: Path):
    """보는 파일 목록, 폴더별 개수, 건너뛴 개수"""
    files, per_dir, skipped = [], {}, 0
    for root, dirs, names in os.walk(folder):
        dirs[:] = sorted(d for d in dirs if not d.startswith("."))
        root = Path(root)
        count = 0
        for name in sorted(names, key=nfc):
            p = root / name
            if name.startswith((".", "~$")) or p.is_symlink() or not p.is_file():
                skipped += 1
                continue
            files.append(p)
            count += 1
        per_dir[root] = count
    return files, per_dir, skipped


def find_groups(files):
    """내용이 같은 파일 묶음 (2개 이상), 빈 파일 목록"""
    by_size = {}
    for p in files:
        by_size.setdefault(p.stat().st_size, []).append(p)
    empty = by_size.pop(0, [])
    groups = []
    for size, same_size in by_size.items():
        if len(same_size) < 2:
            continue
        by_hash = {}
        for p in same_size:
            by_hash.setdefault(sha256(p), []).append(p)
        groups += [sorted(g, key=lambda p: nfc(p)) for g in by_hash.values() if len(g) > 1]
    groups.sort(key=lambda g: nfc(g[0]))
    return groups, empty


def modified(p: Path) -> str:
    return datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M")


def main():
    args = [a for a in sys.argv[1:] if a != "--run"]
    run = "--run" in sys.argv[1:]
    folder = Path(args[0]).expanduser() if args else DEFAULT_DIR
    if not folder.is_absolute():
        folder = (Path.cwd() / folder).resolve()
    if not folder.is_dir():
        raise SystemExit(f"폴더를 찾을 수 없습니다: {folder}")

    files, per_dir, skipped = scan(folder)
    print(f"검사할 폴더: {show_path(folder)}/")
    print("\n[폴더 구조]")
    for d, n in per_dir.items():
        print(f"  {pad(show_path(d) + '/', 32)}파일 {n}개")
    print(f"  합계 파일 {len(files)}개" + (f" (숨김·임시 파일 {skipped}개는 보지 않음)" if skipped else ""))

    groups, empty = find_groups(files)
    extra = sum(len(g) - 1 for g in groups)
    extra_bytes = sum(g[0].stat().st_size * (len(g) - 1) for g in groups)
    print(f"\n[내용이 같은 파일] {len(groups)}묶음, 파일 {sum(len(g) for g in groups)}개 "
          f"(한 묶음에 하나씩만 남기면 여분 {extra}개, {extra_bytes:,}바이트)")
    for no, g in enumerate(groups, start=1):
        print(f"  묶음 {no}  ({g[0].stat().st_size:,}바이트 × {len(g)}개)")
        for p in g:
            print(f"      {pad(show_path(p), 40)}수정 {modified(p)}")
    if not groups:
        print("  없음")

    # 참고: 이름은 같은데 내용이 다른 파일 (중복 아님)
    by_name = {}
    for p in files:
        by_name.setdefault(nfc(p.name), []).append(p)
    same_name = {n: ps for n, ps in by_name.items()
                 if len(ps) > 1 and len({(p.stat().st_size, sha256(p)) for p in ps}) > 1}
    if same_name:
        print("\n[참고] 이름은 같지만 내용이 다른 파일 (중복 아님):")
        for n, ps in same_name.items():
            print(f"  {n}: " + ", ".join(show_path(p) for p in ps))
    if empty:
        print(f"\n[참고] 크기가 0인 빈 파일 {len(empty)}개 (묶음에서 뺌): " + ", ".join(show_path(p) for p in empty))

    unique = len(files) - len(empty) - extra
    print(f"\n확인: 파일 {len(files)}개 = 서로 다른 내용 {unique}가지 + 여분 {extra}개"
          + (f" + 빈 파일 {len(empty)}개" if empty else ""))

    if not run:
        note = " (기존 파일은 새로 덮어씀)" if OUT.exists() else ""
        print(f"\n미리보기라서 파일을 만들지 않았습니다. 아무 파일도 지우거나 옮기지 않았습니다.")
        print(f"저장하면: {show_path(OUT)}{note}")
        return

    rows = [[no, show_path(p), p.stat().st_size, modified(p)] for no, g in enumerate(groups, start=1) for p in g]
    OUT.parent.mkdir(parents=True, exist_ok=True)
    with open(OUT, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(CSV_HEADER)
        writer.writerows(rows)

    with open(OUT, encoding="utf-8-sig", newline="") as f:
        saved = list(csv.reader(f))[1:]
    ok = len(saved) == len(rows) and len({r[0] for r in saved}) == len(groups)
    print(f"\n저장: {show_path(OUT)} ({len(saved)}행, {len(groups)}묶음) → 다시 읽어 확인: {'맞음' if ok else '안 맞음!'}")
    print("파일은 지우지 않았습니다. 묶음마다 남길 파일을 직접 골라 주세요.")


if __name__ == "__main__":
    main()
